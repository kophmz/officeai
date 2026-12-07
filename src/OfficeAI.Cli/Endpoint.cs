using System;
using System.IO;
using System.Net;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using OfficeAI.Contracts;
using OfficeAI.Core;

namespace OfficeAI.Cli
{
    /// <summary>
    /// 和加载项里那个<b>诊断端点</b>的握手。端口和 token 都从 <c>users/bridge.json</c> 读——
    /// 加载项启动时生成，两边共用一份，不用手工配。
    ///
    /// 名字原本叫 Bridge：那是 ADR-024 之前"独立进程 + HTTPS + SSE"那套的遗留叫法。
    /// 现在它只是 TCP 客户端，对端是加载项进程内的 <c>ExcelDiagEndpoint</c> / <c>WordDiagEndpoint</c>。
    /// **文件名 bridge.json 不改**（ADR-031）：脚本与两个宿主都按这个名字读，改名是破坏性变更且无收益。
    /// </summary>
    internal sealed class Endpoint
    {
        internal int Port { get; private set; }

        internal string Token { get; private set; }

        private static string ConfigPath => Path.Combine(AppPaths.DataDir, "bridge.json");

        /// <summary>读配置。文件不在就说明加载项没启动过。</summary>
        internal static Endpoint Load()
        {
            if (!File.Exists(ConfigPath))
            {
                throw new EndpointUnavailable(
                    "找不到 " + ConfigPath + "：Excel 里的 OfficeAI 还没启动过。"
                    + "先在 Excel 里打开一次（加载项会自动起接口），再重试。");
            }

            var json = JsonNode.Parse(File.ReadAllText(ConfigPath)) as JsonObject;
            var port = json?["port"]?.GetValue<int>() ?? 0;
            var token = json?["token"]?.ToString();

            if (port <= 0 || string.IsNullOrWhiteSpace(token))
            {
                throw new EndpointUnavailable("bridge.json 里没有可用的 port/token，删掉它让加载项重新生成");
            }

            return new Endpoint { Port = port, Token = token! };
        }

        internal JsonNode Get(string path) => Send("GET", path, null);

        internal JsonNode Post(string path, JsonNode body) => Send("POST", path, body);

        /// <summary>
        /// 调用一个工具，返回**工具信封**原样（ok/code/message/detail）。
        /// 不在这里把失败变成异常：调用方要能区分"工具报错"和"连不上"。
        /// </summary>
        internal JsonNode CallTool(string name, JsonNode args)
        {
            var payload = new JsonObject
            {
                ["name"] = name,
                ["args"] = args ?? new JsonObject(),
            };

            return Post("/tool", payload);
        }

        private JsonNode Send(string method, string path, JsonNode body)
        {
            var url = "http://127.0.0.1:" + Port + path;
            var request = (HttpWebRequest)WebRequest.Create(url);

            request.Method = method;
            request.Timeout = 90000;
            request.ReadWriteTimeout = 90000;
            request.Headers["X-OfficeAI-Token"] = Token;
            request.Accept = "application/json";

            if (body is not null)
            {
                var bytes = Encoding.UTF8.GetBytes(body.ToJsonString(JsonConfig.Options));
                request.ContentType = "application/json; charset=utf-8";
                request.ContentLength = bytes.Length;

                using var stream = request.GetRequestStream();
                stream.Write(bytes, 0, bytes.Length);
            }

            try
            {
                using var response = (HttpWebResponse)request.GetResponse();
                return ReadJson(response);
            }
            catch (WebException ex)
            {
                // 401/500 也有 body，里面才是真正的原因，别把 body 丢了
                if (ex.Response is HttpWebResponse error)
                {
                    var payload = ReadJson(error);
                    if (payload is not null) return payload;
                }

                throw new EndpointUnavailable("连不上 http://127.0.0.1:" + Port + "：" + ex.Message
                    + "。确认 Excel 开着、OfficeAI.xll 已加载（=OA_INFO() 能返回文字）");
            }
        }

        private static JsonNode ReadJson(HttpWebResponse response)
        {
            using var stream = response.GetResponseStream();
            if (stream is null) return null;

            using var reader = new StreamReader(stream, Encoding.UTF8);
            var text = reader.ReadToEnd();

            if (string.IsNullOrWhiteSpace(text)) return null;

            try
            {
                return JsonNode.Parse(text);
            }
            catch (JsonException)
            {
                return new JsonObject { ["ok"] = false, ["message"] = text };
            }
        }
    }

    /// <summary>加载项不在 / 握不上手。和"工具执行失败"分开，退出码也不同。</summary>
    internal sealed class EndpointUnavailable : Exception
    {
        internal EndpointUnavailable(string message) : base(message)
        {
        }
    }
}
