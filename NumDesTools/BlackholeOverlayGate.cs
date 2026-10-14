using System.Threading;

namespace NumDesTools;

/// <summary>
/// 黑洞 overlay 门禁：C++ 黑洞渲染器（blackhole.exe --break）启动时先抢命名互斥锁再干活，
/// 抢不到即秒退。因此"互斥锁存在"= 屏幕上真有全屏 overlay（无论插件自己启动的还是
/// .local/bin 托盘黑洞的孤儿渲染进程）。
/// 背景：45min 计数是纯墙钟，曾出现 overlay 在展、用户空闲时面板照弹（plugin.log 15:41:08）。
/// Tick 触发阈值前先探本门禁：overlay 在展 → 冻结计数、不弹面板。
/// </summary>
internal static class BlackholeOverlayGate
{
    /// <summary>与 tools/lazyblackhole-cpp/src/renderer_instance.cpp 的 RendererMutexName 保持一致</summary>
    internal static readonly string RendererMutexName = @"Local\BlakholeRendererPrimary";

    /// <summary>overlay 在展时压制面板（返回 false = 不弹）</summary>
    internal static bool ShouldPrompt(bool overlayPresent) => !overlayPresent;

    /// <summary>
    /// 探测真实 overlay 是否在展。无法打开（不存在/持有者已退出）= 无 overlay；
    /// 打开被拒（权限/完整性级别差异）按"在展"处理——宁可少弹面板，不叠两套休息界面。
    /// </summary>
    internal static bool IsOverlayPresent()
    {
        try
        {
            using var _ = Mutex.OpenExisting(RendererMutexName);
            return true;
        }
        catch (WaitHandleCannotBeOpenedException)
        {
            return false;
        }
        catch (UnauthorizedAccessException)
        {
            return true;
        }
        catch (System.Security.SecurityException)
        {
            return true;
        }
    }
}
