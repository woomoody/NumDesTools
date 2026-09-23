using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Text.Json.Serialization;
using System.Threading;
using System.Threading.Tasks;

namespace NumDesTools.AI;

/// <summary>
/// 结构化判定客户端（Structured Judge）。
/// 设计理念来自 TypeSafe System One：把 AI 判断变成"类型化问题"（Choice/Score/Noul），
/// 返回结构化答案+概率，代码直接消费——但引擎走用户已有的 LiteLLM 网关
/// （chat/completions + JSON 输出），分发用户只需配自己的 LLM key，无需新账号。
/// state + questions 组装成判定 prompt，强制 JSON 回包解析为 TypedAnswer。
/// </summary>
public static class TypeSafeClient
{
    private const string DefaultModel = "deepseek-v4-flash";

    private static readonly HttpClient Client = new(
        new SocketsHttpHandler { PooledConnectionLifetime = TimeSpan.FromMinutes(1) }
    )
    {
        Timeout = TimeSpan.FromSeconds(60),
    };

    private static readonly JsonSerializerOptions JsonOpts = new()
    {
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
        Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
    };

    // ── 请求 DTO（判定语义，与引擎无关）─────────────────────────────────────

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
        [JsonPropertyName("answers")] public Dictionary<string, TypeSafeAnswer> Answers { get; set; } = new();
    }

    // ── 引擎调用（LiteLLM chat/completions → JSON 判定回包）─────────────────

    public static async Task<TypeSafeResponse> EvaluateAsync(
        TypeSafeRequest request,
        string apiKey,
        string? endpoint = null,
        CancellationToken ct = default)
    {
        if (string.IsNullOrWhiteSpace(endpoint))
            throw new InvalidOperationException("缺少 LLM 端点（TypeSafeApiEndpoint 未配置）");

        var prompt = BuildJudgePrompt(request);

        var payload = JsonSerializer.Serialize(new
        {
            model = request.Model,
            messages = new[] { new { role = "user", content = prompt } },
            max_tokens = 4000,
            response_format = new { type = "json_object" },
            temperature = 0,
        }, JsonOpts);

        var req = BuildHttpRequest(endpoint, payload, apiKey);

        // 偶发空回包/网关闪断：整体重试一次
        for (var attempt = 1; ; attempt++)
        {
            using var resp = await Client.SendAsync(req, ct);
            var body = await resp.Content.ReadAsStringAsync(ct);
            if (!resp.IsSuccessStatusCode)
                throw new HttpRequestException($"LLM 判定请求失败 ({(int)resp.StatusCode}): {Truncate(body, 300)}");

            try
            {
                return ParseAnswers(body, request);
            }
            catch (InvalidOperationException) when (attempt == 1)
            {
                // 回包缺 JSON：重建消息再试一次（SendAsync 后 req.Content 可能被释放，重建请求）
                req.Dispose();
                req = BuildHttpRequest(endpoint, payload, apiKey);
            }
        }
    }

    private static HttpRequestMessage BuildHttpRequest(string endpoint, string jsonPayload, string apiKey)
    {
        var req = new HttpRequestMessage(HttpMethod.Post, endpoint);
        req.Content = new StringContent(jsonPayload, Encoding.UTF8, "application/json");
        req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", apiKey);
        return req;
    }

    /// <summary>组装判定 prompt：state + questions → 强制 JSON 回包。</summary>
    private static string BuildJudgePrompt(TypeSafeRequest request)
    {
        var sb = new StringBuilder();
        sb.AppendLine("你是软件系统里的结构化判定器（judge）。根据下面的 state 回答全部 questions。");
        sb.AppendLine("只输出一个 JSON 对象，不要任何解释、Markdown 或代码块围栏。格式：");
        sb.AppendLine("{ \"<question_id>\": { \"choice\": \"...\", \"probabilities\": {...}, \"confidence\": 0..1, \"score\": 数值, \"noul\": 0..1 } }");
        sb.AppendLine("规则：");
        sb.AppendLine("- choice 类：choice 必须是 options 之一；probabilities 给出每个 option 的概率（0..1，总和≈1）；confidence 为整体把握（0..1）。");
        sb.AppendLine("- noul 类：noul 为「state 满足所述命题」的概率（0..1）。");
        sb.AppendLine("- score 类：score 为按 criteria 打的分（数值）。");
        sb.AppendLine("- 无法判断时概率均匀分布、confidence 给低值。");
        sb.AppendLine();
        sb.AppendLine("state =");
        sb.AppendLine(JsonSerializer.Serialize(request.State, JsonOpts));
        sb.AppendLine();
        sb.AppendLine("questions =");
        sb.AppendLine(JsonSerializer.Serialize(request.Questions, JsonOpts));
        return sb.ToString();
    }

    /// <summary>解析 chat/completions 回包 → TypedResponse；JSON 坏/缺答时抛异常（上层降级）。</summary>
    private static TypeSafeResponse ParseAnswers(string httpBody, TypeSafeRequest request)
    {
        using var httpDoc = JsonDocument.Parse(httpBody);
        var msgEl = httpDoc.RootElement.GetProperty("choices")[0].GetProperty("message");
        var content = msgEl.TryGetProperty("content", out var cEl) ? cEl.GetString() : null;
        if (string.IsNullOrWhiteSpace(content))
        {
            // reasoning 模型偶发把 JSON 写进 reasoning_content 而 content 为空：
            // 先抽取 {..}，抽取失败则正则直接抓 choice/confidence 字段
            if (msgEl.TryGetProperty("reasoning_content", out var rEl))
            {
                var reasoning = rEl.GetString() ?? "";
                var start = reasoning.IndexOf('{');
                var end = reasoning.LastIndexOf('}');
                var extracted = start >= 0 && end > start ? reasoning[start..(end + 1)] : "";
                if (extracted.Length > 0 && TryDeserializeAnswers(extracted, request, out var resp1))
                    return resp1;

                try
                {
                    return ExtractByRegex(reasoning, request);
                }
                catch
                {
                    // continue
                }
            }
        }
        if (string.IsNullOrWhiteSpace(content))
            throw new InvalidOperationException("LLM 回包 content 为空（模型未输出 JSON）");

        // 容错：剥掉偶发的 ``` 围栏
        content = content.Trim();
        if (content.StartsWith("```"))
            content = content.Trim('`').TrimStart('\n', 'r', 'j', 's', 'o', 'n', 't', 'e', 'x', 'p', 'l', 'a', 'i');

        // 严格解析失败（截断/夹文本）→ 宽松正则提取 choice/confidence
        if (TryDeserializeAnswers(content, request, out var lenient))
            return lenient;

        return ExtractByRegex(content, request);
    }

    /// <summary>最后兜底：从任意脏文本里正则抓 choice/confidence。</summary>
    private static TypeSafeResponse ExtractByRegex(string text, TypeSafeRequest request)
    {
        var response = new TypeSafeResponse { Model = request.Model };
        var choiceRx = new Regex(@"""choice""\s*:\s*""([^""]+)""");
        var confRx = new Regex(@"""confidence""\s*:\s*([0-9.]+)");
        var conf = confRx.Match(text);
        foreach (var qid in request.Questions.Keys)
        {
            var m = choiceRx.Match(text);
            if (m.Success)
                response.Answers[qid] = new TypeSafeAnswer
                {
                    Choice = m.Groups[1].Value,
                    Confidence = conf.Success ? double.Parse(conf.Groups[1].Value) : null,
                };
        }
        if (response.Answers.Count == 0)
            throw new InvalidOperationException("LLM 判定回包缺少全部问题答案");
        return response;
    }

    private static bool TryDeserializeAnswers(
        string json, TypeSafeRequest request, out TypeSafeResponse response)
    {
        try
        {
            var answers = JsonSerializer.Deserialize<Dictionary<string, TypeSafeAnswer>>(json, JsonOpts);
            if (answers == null || answers.Count == 0)
            {
                response = new TypeSafeResponse();
                return false;
            }
            response = new TypeSafeResponse { Model = request.Model };
            foreach (var qid in request.Questions.Keys)
                if (answers.TryGetValue(qid, out var a))
                    response.Answers[qid] = a;
            return response.Answers.Count > 0;
        }
        catch
        {
            response = new TypeSafeResponse();
            return false;
        }
    }

    private static string Truncate(string s, int n) => s.Length <= n ? s : s[..n] + "…";
}
