using NumDesTools;

namespace NumDesTools.Tests;

// 黑洞 overlay 门禁：真实 overlay（含 .local/bin 托盘孤儿进程）在展时压制休息提醒面板
public class BlackholeOverlayGateTests
{
    [Fact]
    public void MutexName_MatchesCppRendererContract()
    {
        // C++ 端 renderer_instance.cpp: "Local\\BlakholeRendererPrimary"，改名即断链
        Assert.Equal(@"Local\BlakholeRendererPrimary", BlackholeOverlayGate.RendererMutexName);
    }

    [Theory]
    [InlineData(true, false)]
    [InlineData(false, true)]
    public void ShouldPrompt_OnlyWhenOverlayAbsent(bool overlayPresent, bool expected)
    {
        Assert.Equal(expected, BlackholeOverlayGate.ShouldPrompt(overlayPresent));
    }

    [Fact]
    public void IsOverlayPresent_True_WhileMutexHeldByTestProcess()
    {
        using var held = new Mutex(true, BlackholeOverlayGate.RendererMutexName, out _);
        Assert.True(BlackholeOverlayGate.IsOverlayPresent());
    }

    [Fact]
    public void IsOverlayPresent_False_WhenNoHolder()
    {
        // 前置：确保测试进程自己不持有（上一个测试已释放）；
        // 若恰好被其他进程持有（真有 overlay 在展）→ 本机无法稳定构造"无持有"场景，跳过断言
        if (Mutex.TryOpenExisting(BlackholeOverlayGate.RendererMutexName, out var foreign))
        {
            using (foreign)
            {
                return;
            }
        }
        Assert.False(BlackholeOverlayGate.IsOverlayPresent());
    }
}
