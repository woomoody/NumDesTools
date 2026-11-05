namespace NumDesTools.Core.Editing;

public sealed class BatchReplaceWriteCursor(
    IReadOnlyList<BatchReplaceWrite> plan,
    CancellationToken cancellationToken = default
)
{
    private int _next;
    private bool _invalidated;
    public long WrittenCells { get; private set; }
    public bool IsComplete => _next == plan.Count;

    public void Drain(int maxWrites, Func<bool> isTargetCurrent, Action<BatchReplaceWrite> write)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxWrites);
        cancellationToken.ThrowIfCancellationRequested();
        for (var written = 0; written < maxWrites && _next < plan.Count; written++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (_invalidated || !isTargetCurrent())
            {
                _invalidated = true;
                throw new InvalidOperationException("工作簿/工作表目标已失效，剩余替换已停止。");
            }
            var run = plan[_next];
            write(run);
            WrittenCells += run.Values.Length;
            _next++;
        }
    }
}
