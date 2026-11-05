using System.Windows.Threading;
using NumDesTools.UI;

public class BatchReplaceMacroQueueTests
{
    [Fact]
    public void NextMacro_IsNotAddedToTheRunningExcelDnaDrain_UntilDispatcherYields()
    {
        ThemeLifetimeTests.OnSta(() =>
        {
            var excelQueue = new Queue<Action>();
            var dispatcher = Dispatcher.CurrentDispatcher;
            var scheduler = new BatchReplaceMacroQueue(dispatcher, excelQueue.Enqueue);
            var ran = 0;
            scheduler.Enqueue(() => ran++, ex => throw ex);
            Assert.Empty(excelQueue); // Excel-DNA drains newly queued macros in the same loop.
            var frame = new DispatcherFrame();
            dispatcher.BeginInvoke(
                DispatcherPriority.ApplicationIdle,
                new Action(() => frame.Continue = false)
            );
            Dispatcher.PushFrame(frame);
            Assert.Single(excelQueue);
            excelQueue.Dequeue()();
            Assert.Equal(1, ran);
        });
    }
}
