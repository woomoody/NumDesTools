using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Threading;
using System.Threading.Tasks;

namespace NumDesTools.AI;

/// <summary>
/// TypeSafe System One 客户端（HTTP API：POST /v1/systemone）。
/// 把 state + 一组类型化问题（Choice/Score/Noul）发给 jev 模型，
/// 返回带校准概率的结构化答案，代码直接消费。
/// 文档: https://docs.typesafe.ai/api.md
/// </summary>
public static class TypeSafeClient
{
    private const string DefaultEndpoint = "https://api.typesafe.ai/v1/systemone";
    private const string DefaultModel = "jev-latest";

    private static readonly HttpClient Client = new(
        new SocketsHttpHandler { PooledConnectionLifetime = TimeSpan.FromMinutes(1) }
    )
    {
        Timeout = TimeSpan.FromSeconds(30),
    };

    private static readonly JsonSerializerOptions JsonOpts = new()
    {
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
        Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
    };

    // ── 请求 DTO ────────────────────────────────────────────────────────────

    public sealed class TypeSafeQuestion
    {
        [JsonPropertyName("type")] public string Type { get; init; } = "noul"; // choice|score|noul
        [JsonPropertyName("instructions")] public object? Instructions { get; init; }
        [JsonPropertyName("options")] public string[]? Options { get; init; }   // choice
        [JsonPropertyName("criteria")] public object? Criteria { get; init; }   // score / noul
    }

    public sealed class TypeSafeRequest
    {
        [JsonPropertyName("state")] public object? State { get; init; }
        [JsonPropertyName("model")] public string Model { get; init; } = DefaultModel;
        [JsonPropertyName("questions")] public Dictionary<string, TypeSafeQuestion> Questions { get; init; } = new();
    }

    // ── 响应 DTO ────────────────────────────────────────────────────────────

    public sealed class TypeSafeAnswer
    {
        [JsonPropertyName("type")] public string Type { get; set; } = "";
        [JsonPropertyName("choice")] public string? Choice { get; set; }
        [JsonPropertyName("probabilities")]
        public Dictionary<string, double>? Probabilities { get; set; }
        [JsonPropertyName("confidence")] public double? Confidence { get; set; }
        [JsonPropertyName("score")] public double? Score { get; set; }
        [JsonPropertyName("noul")] public double? Noul { get; set; }
    }

    public sealed class TypeSafeResponse
    {
        [JsonPropertyName("model")] public string Model { get; set; } = "";
        [JsonPropertyName("answers")]
        public Dictionary<string, TypeSafeAnswer> Answers { get; set; } = new();
    }

    // ── 调用 ────────────────────────────────────────────────────────────────

    /// <summary>发送一次评估请求。apiKey 为空或调用失败抛异常；answers 按 question id 取。</summary>
    public static async Task<TypeSafeResponse> EvaluateAsync(
        TypeSafeRequest request,
        string apiKey,
        string? endpoint = null,
        CancellationToken ct = default)
    {
        if (string.IsNullOrWhiteSpace(apiKey))
            throw new InvalidOperationException("未配置 TypeSafe API Key（默认配置 → TypeSafeApiKey）");

        using var msg = new HttpRequestMessage(HttpMethod.Post, endpoint ?? DefaultEndpoint);
        msg.Headers.Authorization = new AuthenticationHeaderValue("Bearer", apiKey);
        msg.Content = new StringContent(JsonSerializer.Serialize(request, JsonOpts), Encoding.UTF8, "application/json");

        using var resp = await Client.SendAsync(msg, ct);
        var body = await resp.Content.ReadAsStringAsync(ct);
        if (!resp.IsSuccessStatusCode)
            throw new InvalidOperationException($"TypeSafe API {(int)resp.StatusCode}: {Trunc(body, 200)}");

        var parsed = JsonSerializer.Deserialize<TypeSafeResponse>(body, JsonOpts);
        return parsed ?? throw new InvalidOperationException("TypeSafe 响应解析为空");
    }

    private static string Trunc(string s, int n) => s.Length <= n ? s : s[..n] + "…";
}
