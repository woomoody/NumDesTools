using Xunit.Abstractions;
using Xunit.Sdk;

[assembly: TestFramework("NumDesTools.Ui.Tests.EditorWpfTestFramework", "NumDesTools.Ui.Tests")]

namespace NumDesTools.Ui.Tests;

/// <summary>
/// WPF Application.Shutdown disables XAML resource loading process-wide, including unrelated
/// no-window classes on other STAs. Dispose the Editor's plain Application and dispatcher only
/// after the entire xUnit framework run, not when the Editor test class happens to finish.
/// </summary>
public sealed class EditorWpfTestFramework : XunitTestFramework
{
    public EditorWpfTestFramework(IMessageSink diagnosticMessageSink)
        : base(diagnosticMessageSink)
    {
        DisposalTracker.Add(new EditorStaShutdown());
    }

    private sealed class EditorStaShutdown : IDisposable
    {
        public void Dispose() => EditorSaveCommitSta.EndAssembly();
    }
}
