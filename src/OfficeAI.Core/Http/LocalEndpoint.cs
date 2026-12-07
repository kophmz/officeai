using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Threading;

namespace OfficeAI.Core.Http;

/// <summary>一条请求。<see cref="Authorized"/> 由端点层判好，宿主不用再解析 token。</summary>
public sealed record EndpointRequest(
    string Method,
    string Path,
    Dictionary<string, string> Headers,
    byte[] Body,
    bool Authorized);

/// <summary>
/// 加载项进程内的本地诊断端点：只绑 127.0.0.1、要 token、裸 TcpListener。
///
/// 它**不是**通信通道（页面↔加载项走 WebMessage），只是"验收和外部调用"的入口：
/// 没有它，写操作对不对只能靠人点界面 + 肉眼看，而工具自称成功不算数。
///
/// 为什么不用 HttpListener：Windows 上 http.sys 要 URL 保留（管理员配 urlacl），
/// 普通用户第一次监听必 0x80070005。裸 TcpListener 没有这个要求。
///
/// 两个宿主共用这一份（以前 Excel / Word 各抄了一遍，一百多行 HTTP 解析迟早漂）。
/// 宿主只提供三样：端口默认值、token 文件名、端点处理函数。
/// </summary>
public sealed class LocalEndpoint
{
    private readonly string _name;
    private readonly int _defaultPort;
    private readonly string _portEnv;
    private readonly string _tokenFile;
    private readonly Action<string, JsonObject> _log;

    private readonly object _sync = new object();
    private TcpListener? _listener;
    private Thread? _worker;
    private volatile bool _running;

    public LocalEndpoint(string name, int defaultPort, string portEnv, string tokenFile,
        Action<string, JsonObject> log)
    {
        _name = name;
        _defaultPort = defaultPort;
        _portEnv = portEnv;
        _tokenFile = tokenFile;
        _log = log;
    }

    public int Port { get; private set; }

    public string Token { get; private set; } = string.Empty;

    public string TokenPath => Path.Combine(AppPaths.DataDir, _tokenFile);

    public void Start(Func<EndpointRequest, JsonNode?> handle)
    {
        lock (_sync)
        {
            if (_running) return;

            Port = ResolvePort();
            Token = LoadOrCreateToken(Port);

            try
            {
                _listener = new TcpListener(IPAddress.Loopback, Port);
                _listener.Start();
            }
            catch (SocketException ex)
            {
                Log("endpoint_listen_failed", row =>
                {
                    row["port"] = Port;
                    row["message"] = ex.Message;
                });
                return;
            }

            _running = true;
            _worker = new Thread(() => Loop(handle)) { IsBackground = true, Name = "OfficeAI-" + _name };
            _worker.Start();

            Log("endpoint_start", row => row["port"] = Port);
        }
    }

    public void Stop()
    {
        lock (_sync)
        {
            _running = false;

            try { _listener?.Stop(); }
            catch (SocketException) { }

            _listener = null;
        }
    }

    private int ResolvePort()
    {
        var env = Environment.GetEnvironmentVariable(_portEnv);
        return int.TryParse(env, NumberStyles.Integer, CultureInfo.InvariantCulture, out var port) && port > 0
            ? port
            : _defaultPort;
    }

    private string LoadOrCreateToken(int port)
    {
        var path = TokenPath;

        try
        {
            if (File.Exists(path))
            {
                var existing = JsonNode.Parse(File.ReadAllText(path)) as JsonObject;
                var token = existing?["token"]?.ToString();
                if (!string.IsNullOrWhiteSpace(token))
                {
                    // 端口可能被环境变量改过，写回最新的
                    existing!["port"] = port;
                    File.WriteAllText(path, existing.ToJsonString(CoreJson.Options), new UTF8Encoding(false));
                    return token!;
                }
            }
        }
        catch (Exception ex)
        {
            _log("endpoint_token_read", new JsonObject { ["message"] = ex.Message });
        }

        var fresh = Guid.NewGuid().ToString("N");
        var payload = new JsonObject { ["port"] = port, ["token"] = fresh };

        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            File.WriteAllText(path, payload.ToJsonString(CoreJson.Options), new UTF8Encoding(false));
        }
        catch (Exception ex)
        {
            _log("endpoint_token_write", new JsonObject { ["message"] = ex.Message });
        }

        return fresh;
    }

    private void Loop(Func<EndpointRequest, JsonNode?> handle)
    {
        while (_running)
        {
            TcpClient client;

            try
            {
                client = _listener!.AcceptTcpClient();
            }
            catch (SocketException) { break; }
            catch (ObjectDisposedException) { break; }
            catch (InvalidOperationException) { break; }

            // 一个请求一个线程：请求都很小，不值得上线程池排队
            ThreadPool.QueueUserWorkItem(_ => Handle(client, handle));
        }
    }

    private void Handle(TcpClient client, Func<EndpointRequest, JsonNode?> handle)
    {
        using (client)
        {
            try
            {
                client.ReceiveTimeout = 30000;
                var stream = client.GetStream();

                var request = ReadRequest(stream);
                if (request is null) return;

                var authorized = Authorized(request.Value.Headers);
                var envelope = new EndpointRequest(
                    request.Value.Method, request.Value.Path, request.Value.Headers, request.Value.Body, authorized);

                JsonNode? response;

                try
                {
                    response = handle(envelope);
                }
                catch (Exception ex)
                {
                    _log("endpoint_handler_error", new JsonObject
                    {
                        ["path"] = envelope.Path,
                        ["message"] = ex.Message,
                    });

                    response = new JsonObject
                    {
                        ["ok"] = false,
                        ["code"] = "internal",
                        ["message"] = "端点处理失败：" + ex.Message,
                    };
                }

                if (response is null)
                {
                    WriteJson(stream, 404, new JsonObject
                    {
                        ["ok"] = false,
                        ["code"] = "not_found",
                        ["message"] = "没有这个端点：" + request.Value.Method + " " + request.Value.Path,
                    });
                    return;
                }

                WriteJson(stream, 200, response);
            }
            catch (Exception ex)
            {
                _log("endpoint_handle_error", new JsonObject { ["message"] = ex.Message });
            }
        }
    }

    private static bool Authorized(Dictionary<string, string> headers, string token)
    {
        if (string.IsNullOrEmpty(token)) return false;

        foreach (var pair in headers)
        {
            if (string.Equals(pair.Key, "x-officeai-token", StringComparison.OrdinalIgnoreCase))
            {
                return string.Equals(pair.Value, token, StringComparison.Ordinal);
            }
        }

        return false;
    }

    private bool Authorized(Dictionary<string, string> headers) => Authorized(headers, Token);

    private void Log(string en, Action<JsonObject> fill)
    {
        try
        {
            var row = new JsonObject();
            fill(row);
            _log(en, row);
        }
        catch (Exception)
        {
            // 日志不能把端点带崩
        }
    }

    // ── 极简 HTTP ──────────────────────────────────────────

    private static (string Method, string Path, Dictionary<string, string> Headers, byte[] Body)? ReadRequest(
        NetworkStream stream)
    {
        var buffer = new MemoryStream();
        var chunk = new byte[4096];
        var headerEnd = -1;

        // 先把头读完（\r\n\r\n 为止），再多读一点可能已经带上的 body
        while (headerEnd < 0)
        {
            var read = stream.Read(chunk, 0, chunk.Length);
            if (read <= 0) return null;

            buffer.Write(chunk, 0, read);
            headerEnd = IndexOfHeaderEnd(buffer.GetBuffer(), (int)buffer.Length);
        }

        var headerText = Encoding.UTF8.GetString(buffer.GetBuffer(), 0, headerEnd);
        var lines = headerText.Split(new[] { "\r\n" }, StringSplitOptions.None);
        if (lines.Length == 0) return null;

        var requestLine = lines[0].Split(' ');
        if (requestLine.Length < 2) return null;

        var method = requestLine[0].ToUpperInvariant();
        var path = requestLine[1];

        var queryAt = path.IndexOf('?');
        if (queryAt >= 0) path = path.Substring(0, queryAt);

        var headers = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        for (var i = 1; i < lines.Length; i++)
        {
            var colon = lines[i].IndexOf(':');
            if (colon <= 0) continue;
            headers[lines[i].Substring(0, colon).Trim()] = lines[i].Substring(colon + 1).Trim();
        }

        var bodyStart = headerEnd + 4;
        var bodyLength = 0;

        if (headers.TryGetValue("content-length", out var lengthText))
        {
            int.TryParse(lengthText, NumberStyles.Integer, CultureInfo.InvariantCulture, out bodyLength);
        }

        var body = new byte[bodyLength];
        var alreadyRead = (int)buffer.Length - bodyStart;
        if (alreadyRead > 0) Array.Copy(buffer.GetBuffer(), bodyStart, body, 0, Math.Min(alreadyRead, bodyLength));

        var remaining = bodyLength - Math.Max(0, alreadyRead);
        var offset = Math.Max(0, alreadyRead);
        while (remaining > 0)
        {
            var read = stream.Read(body, offset, remaining);
            if (read <= 0) break;
            offset += read;
            remaining -= read;
        }

        return (method, path, headers, body);
    }

    private static int IndexOfHeaderEnd(byte[] buffer, int length)
    {
        for (var i = 0; i + 3 < length; i++)
        {
            if (buffer[i] == 13 && buffer[i + 1] == 10 && buffer[i + 2] == 13 && buffer[i + 3] == 10)
            {
                return i;
            }
        }

        return -1;
    }

    private static void WriteJson(NetworkStream stream, int status, JsonNode payload)
    {
        var body = Encoding.UTF8.GetBytes(payload.ToJsonString(CoreJson.Options));
        var head = "HTTP/1.1 " + status + " " + (status == 200 ? "OK" : "Error") + "\r\n"
            + "Content-Type: application/json; charset=utf-8\r\n"
            + "Content-Length: " + body.Length + "\r\n"
            + "Connection: close\r\n\r\n";

        var headBytes = Encoding.ASCII.GetBytes(head);
        stream.Write(headBytes, 0, headBytes.Length);
        stream.Write(body, 0, body.Length);
        stream.Flush();
    }

    /// <summary>给宿主用的 401 信封，两家文案一致。</summary>
    public JsonObject Unauthorized() => new JsonObject
    {
        ["ok"] = false,
        ["code"] = "unauthorized",
        ["message"] = "缺少或错误的 X-OfficeAI-Token，见 " + TokenPath,
    };
}
