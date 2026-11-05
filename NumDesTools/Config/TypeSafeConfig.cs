using NumDesTools.AI;

namespace NumDesTools.Config;

/// <summary>
/// 结构化判定（TypeSafe 理念）配置：
/// 引擎复用用户已有的 LiteLLM 网关（Llm.ApiKey / Llm.ApiUrl），分发用户零新增账号。
/// TypeSafeApiKey / TypeSafeApiEndpoint 仍可显式覆盖（如指向真正的 TypeSafe API）。
/// </summary>
public static class TypeSafeConfig
{
    /// <summary>判定引擎 API Key：优先显式 TypeSafeApiKey，否则复用 LLM key。</summary>
    public static string ApiKey
    {
        get
        {
            var store = AppServices.GlobalValue ?? new GlobalVariable();

            return store.Value.GetValueOrDefault("TypeSafeApiKey", "") is { Length: > 0 } k
                ? k
                : AppServices.Config?.Llm.ApiKey
                    ?? store.Value.GetValueOrDefault("LiteLLMApiKey", "");
        }
    }

    /// <summary>判定引擎端点：优先显式 TypeSafeApiEndpoint，否则 LLM 网关的 chat/completions。</summary>
    public static string? Endpoint
    {
        get
        {
            var store = AppServices.GlobalValue ?? new GlobalVariable();

            var explicitEp = store.Value.GetValueOrDefault("TypeSafeApiEndpoint", "");
            if (!string.IsNullOrWhiteSpace(explicitEp))
                return explicitEp;
            var baseUrl =
                AppServices.Config?.Llm.ApiUrl
                ?? store.Value.GetValueOrDefault("LiteLLMApiUrl", "");
            return string.IsNullOrWhiteSpace(baseUrl) ? null : baseUrl;
        }
    }

    /// <summary>已配置判定引擎（显式 key 或复用 LLM key）才启用，否则全部走旧逻辑。</summary>
    public static bool Enabled =>
        AiFeatureAvailability.IsEnabled
        && !string.IsNullOrWhiteSpace(ApiKey)
        && !string.IsNullOrWhiteSpace(Endpoint);
}
