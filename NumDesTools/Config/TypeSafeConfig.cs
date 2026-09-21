namespace NumDesTools.Config;

/// <summary>
/// TypeSafe API 配置（NumDesGlobalKey.json 的 TypeSafeApiKey / TypeSafeApiEndpoint）。
/// 客户端本体在 NumDesTools.Core/AI/TypeSafeClient.cs（参数化，Core/插件共用）。
/// </summary>
public static class TypeSafeConfig
{
    public static string ApiKey =>
        AppServices.GlobalValue.Value.GetValueOrDefault("TypeSafeApiKey", "");

    public static string? Endpoint =>
        AppServices.GlobalValue.Value.GetValueOrDefault("TypeSafeApiEndpoint", "") is { Length: > 0 } s
            ? s
            : null;

    /// <summary>已配置 key 才启用 TypeSafe 增强功能，否则全部走旧逻辑。</summary>
    public static bool Enabled => !string.IsNullOrWhiteSpace(ApiKey);
}
