namespace NumDesTools.ExcelIndex;

/// <summary>
/// 大内存操作（LTE 导出、Lua 导出）进行中的标记。索引重建看到它就先等；
/// 重建途中有大操作开始，<see cref="Token"/> 被取消，重建中止、稍后重来。
/// 避免两边同时占内存把 Excel 进程顶到 OOM（2026-09-29 19:04 LTE 更新导出与索引重建撞车）。
/// </summary>
internal static class HeavyWork
{
    private static readonly object Gate = new();
    private static int _count;
    private static CancellationTokenSource _started = new();

    public static bool IsBusy => Volatile.Read(ref _count) > 0;

    /// <summary>下一次有大操作开始时被取消。</summary>
    public static CancellationToken Token
    {
        get
        {
            lock (Gate)
                return _started.Token;
        }
    }

    public static IDisposable Begin()
    {
        lock (Gate)
        {
            if (_count++ == 0)
            {
                _started.Cancel();
                _started = new CancellationTokenSource();
            }
        }
        return new Scope();
    }

    private sealed class Scope : IDisposable
    {
        private int _disposed;

        public void Dispose()
        {
            if (Interlocked.Exchange(ref _disposed, 1) == 0)
                lock (Gate)
                    _count--;
        }
    }
}
