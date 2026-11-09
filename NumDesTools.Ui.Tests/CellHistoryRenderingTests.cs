using System.Runtime.ExceptionServices;
using System.Windows.Documents;
using NumDesTools;
using NumDesTools.UI;

public sealed class CellHistoryRenderingTests
{
    [Fact]
    public void ReplacementWithSameCount_DropsPreviousGenerationText()
    {
        OnSta(() =>
        {
            var renderer = new CellHistoryDocument();
            renderer.SetEntries([Entry(0), Entry(1)]);
            renderer.SetEntries([Entry(9), Entry(8)]);
            var text = new TextRange(
                renderer.Document.ContentStart,
                renderer.Document.ContentEnd
            ).Text;
            Assert.DoesNotContain("message0", text);
            Assert.Contains("message9", text);
            Assert.Equal(6, renderer.Document.Blocks.Count);
        });
    }

    [Fact]
    public void CumulativeUpdates_AppendOnlyNewBlocks_KeepExistingDocumentAndText()
    {
        OnSta(() =>
        {
            var renderer = new CellHistoryDocument();
            var first = Entry(0);
            renderer.SetEntries([first]);
            var doc = renderer.Document;
            Assert.Equal(3, doc.Blocks.Count);
            var block = doc.Blocks.FirstBlock;
            renderer.SetEntries([first, Entry(1), Entry(2)]);
            Assert.Same(doc, renderer.Document);
            Assert.Same(block, doc.Blocks.FirstBlock);
            Assert.Equal(9, doc.Blocks.Count);
            var text = new TextRange(doc.ContentStart, doc.ContentEnd).Text;
            Assert.Contains("[1] date  author", text);
            Assert.Contains("[3] date  author", text);
            Assert.Contains("旧值: old  →  新值: new", text);
            renderer.SetEntries([first, Entry(1), Entry(2)]);
            Assert.Equal(9, doc.Blocks.Count);
            renderer.Clear();
            Assert.Empty(doc.Blocks);
            renderer.SetEntries([Entry(9)]);
            Assert.Equal(3, doc.Blocks.Count);
        });
    }

    internal static CellHistoryEntry Entry(int i) =>
        new("12345678" + i, "date", "author", "message" + i, "old", "new");

    internal static void OnSta(System.Action action)
    {
        Exception? error = null;
        var thread = new Thread(() =>
        {
            try
            {
                action();
            }
            catch (Exception ex)
            {
                error = ex;
            }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        Assert.True(thread.Join(10000));
        if (error != null)
            ExceptionDispatchInfo.Capture(error).Throw();
    }
}
