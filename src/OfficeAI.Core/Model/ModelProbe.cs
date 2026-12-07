using System.Diagnostics;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text.Json.Nodes;

namespace OfficeAI.Core.Model;

/// <summary>
/// 模型端点连通性测试。用 <c>GET {base}/models</c> 而不是发一次对话：
/// 0 token、几百毫秒、还能顺带把模型清单拉回来给窗格当候选。
///
/// 404 时退回一次极小的 chat 补测：有些兼容端点不实现 <c>/models</c>，
/// 但它其实是能用的——不能因为少一个可选接口就判"配错了"。
/// </summary>
public static class ModelProbe
{
    private static readonly TimeSpan Timeout = TimeSpan.FromSeconds(20);

    public static async Task<JsonObject> TestAsync(ModelConfig config, CancellationToken ct)
    {
        var watch = Stopwatch.StartNew();
        var result = new JsonObject
        {
            ["type"] = "model_test",
            ["ok"] = false,
            ["key_length"] = config.ApiKey?.Length ?? 0,
            ["key_tail"] = Tail(config.ApiKey),
        };

        if (string.IsNullOrWhiteSpace(config.BaseUrl))
        {
            result["message"] = "还没填 Base URL";
            return result;
        }

        // net472 默认不一定启用 TLS 1.2；不显式打开会得到"未能创建 SSL/TLS 安全通道"，
        // 那句报错完全指不到真正原因。
        CoreNet.EnsureTls();

        var url = config.BaseUrl.TrimEnd('/') + "/models";

        using (var http = new HttpClient { Timeout = Timeout })
        using (var request = new HttpRequestMessage(HttpMethod.Get, url))
        {
            if (config.HasKey)
            {
                request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", config.ApiKey);
            }

            try
            {
                using (var response = await http.SendAsync(request, ct).ConfigureAwait(false))
                {
                    var body = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                    watch.Stop();

                    result["status"] = (int)response.StatusCode;
                    result["elapsed_ms"] = watch.ElapsedMilliseconds;

                    var models = ParseModels(body);

                    if (response.IsSuccessStatusCode)
                    {
                        result["ok"] = true;
                        result["models"] = ToArray(models);
                        result["message"] = models.Length > 0
                            ? "连通"
                            : "连通，但这家没返回模型清单（手填模型名也行）";
                        return result;
                    }

                    if ((int)response.StatusCode == 404)
                    {
                        // 端点没有 /models：可能只是没实现，不代表 key 不能用
                        var fallback = await ProbeChatAsync(config, ct).ConfigureAwait(false);
                        if (fallback.Ok)
                        {
                            result["ok"] = true;
                            result["models"] = new JsonArray();
                            result["message"] = "连通（这家没有 /models，已用一次极小的对话确认）";
                            result["elapsed_ms"] = watch.ElapsedMilliseconds + fallback.ElapsedMs;
                            return result;
                        }

                        result["message"] = $"HTTP 404，且补测对话也失败：{fallback.Message}";
                        return result;
                    }

                    result["message"] = $"HTTP {(int)response.StatusCode}：{Snippet(body)}";
                    return result;
                }
            }
            catch (TaskCanceledException)
            {
                watch.Stop();
                result["elapsed_ms"] = watch.ElapsedMilliseconds;
                result["message"] = $"超时（{Timeout.TotalSeconds:0} 秒没响应）：检查 Base URL 或网络";
                return result;
            }
            catch (Exception ex)
            {
                watch.Stop();
                result["elapsed_ms"] = watch.ElapsedMilliseconds;
                result["message"] = "连不上：" + ex.Message;
                return result;
            }
        }
    }

    /// <summary>顺手拉到的模型清单。没拉到就返回空数组，不报错。</summary>
    public static string[] ParseModels(string body)
    {
        try
        {
            if (JsonNode.Parse(body)?["data"] is not JsonArray data) return [];

            var list = new List<string>();
            foreach (var item in data)
            {
                var id = item?["id"]?.GetValue<string>();
                if (!string.IsNullOrWhiteSpace(id)) list.Add(id!);
            }

            list.Sort(StringComparer.OrdinalIgnoreCase);
            return list.ToArray();
        }
        catch (Exception)
        {
            return [];
        }
    }

    /// <summary>补测：发一条 1 token 的对话，验证鉴权和端点真的能用。</summary>
    private static async Task<(bool Ok, long ElapsedMs, string Message)> ProbeChatAsync(
        ModelConfig config, CancellationToken ct)
    {
        var watch = Stopwatch.StartNew();

        var payload = new JsonObject
        {
            ["model"] = config.Model,
            ["messages"] = new JsonArray(new JsonObject { ["role"] = "user", ["content"] = "hi" }),
            ["max_tokens"] = 1,
            ["temperature"] = 0,
        };

        using (var http = new HttpClient { Timeout = Timeout })
        using (var request = new HttpRequestMessage(HttpMethod.Post, config.BaseUrl.TrimEnd('/') + "/chat/completions"))
        {
            request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", config.ApiKey);
            request.Content = new StringContent(
                payload.ToJsonString(), System.Text.Encoding.UTF8, "application/json");

            try
            {
                using (var response = await http.SendAsync(request, ct).ConfigureAwait(false))
                {
                    var body = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                    watch.Stop();

                    return response.IsSuccessStatusCode
                        ? (true, watch.ElapsedMilliseconds, "ok")
                        : (false, watch.ElapsedMilliseconds, $"HTTP {(int)response.StatusCode}：{Snippet(body)}");
                }
            }
            catch (Exception ex)
            {
                watch.Stop();
                return (false, watch.ElapsedMilliseconds, ex.Message);
            }
        }
    }

    private static JsonArray ToArray(string[] items)
    {
        var array = new JsonArray();
        foreach (var item in items) array.Add(JsonValue.Create(item));
        return array;
    }

    private static string Tail(string? key) =>
        string.IsNullOrWhiteSpace(key) || key!.Length <= 4 ? string.Empty : key.Substring(key.Length - 4);

    /// <summary>错误响应体可能很长（带 HTML）。窗格里只有一个状态行，取前 200 字够判断。</summary>
    private static string Snippet(string body)
    {
        var flat = (body ?? string.Empty).Replace("\r", " ").Replace("\n", " ").Trim();
        return flat.Length <= 200 ? flat : flat.Substring(0, 200) + "…";
    }
}
