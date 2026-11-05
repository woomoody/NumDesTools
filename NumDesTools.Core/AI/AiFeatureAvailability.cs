namespace NumDesTools.AI;

/// <summary>
/// AI 暂停开关：LiteLLM 凭据不可用期间保留原实现，但禁止自动恢复与任何模型请求。
/// 恢复服务时统一修改此处，并重新验证各 AI 入口；不通过旧配置或环境变量自动开启。
/// </summary>
public static class AiFeatureAvailability
{
    public static bool IsEnabled => false;

    public const string DisabledMessage =
        "AI 功能已暂停：LiteLLM 服务当前不可用，恢复前不会发送模型请求。";

    public static void ThrowIfDisabled()
    {
        if (!IsEnabled)
            throw new InvalidOperationException(DisabledMessage);
    }
}
