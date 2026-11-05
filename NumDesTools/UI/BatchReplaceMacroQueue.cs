using System;
using System.Windows.Threading;
using Action = System.Action;

namespace NumDesTools.UI;

internal sealed class BatchReplaceMacroQueue(Dispatcher dispatcher, Action<Action> postMacro)
{
    // Excel-DNA drains macros queued by another macro in the same loop. Defer the enqueue
    // until the dispatcher has yielded so input/cancellation can run between write batches.
    internal void Enqueue(Action macro, Action<Exception> failed) =>
        dispatcher.InvokeAsync(
            () =>
            {
                try
                {
                    postMacro(macro);
                }
                catch (Exception ex)
                {
                    failed(ex);
                }
            },
            DispatcherPriority.Background
        );
}
