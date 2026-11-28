extern alias EditorHost;

using System.IO;
using System.IO.Compression;
using System.Text;
using System.Collections;
using System.Reflection;
using System.Windows.Controls;
using OfficeOpenXml;
using OfficeOpenXml.Drawing.Chart;

namespace NumDesTools.Ui.Tests;

public sealed partial class EditorSaveCommitTests
{
    private static byte[] StoredWorkbook(byte[] source, bool changeValue)
    {
        using var input = new MemoryStream(source);
        using var oldZip = new ZipArchive(input, ZipArchiveMode.Read);
        using var output = new MemoryStream();
        var changed = 0;
        using (var newZip = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true))
        foreach (var entry in oldZip.Entries)
        {
            var dest = newZip.CreateEntry(entry.FullName, System.IO.Compression.CompressionLevel.NoCompression);
            dest.LastWriteTime = entry.LastWriteTime;
            using var stream = entry.Open();
            using var buffer = new MemoryStream();
            stream.CopyTo(buffer);
            var bytes = buffer.ToArray();
            if (changeValue && entry.FullName == "xl/sharedStrings.xml")
            {
                var needle = Encoding.UTF8.GetBytes("Sheet1-r5-c3");
                var at = bytes.AsSpan().IndexOf(needle);
                Assert.True(at >= 0, "Expected shared string must exist in the original package.");
                bytes[at] = (byte)'X';
                changed++;
            }
            using var target = dest.Open();
            target.Write(bytes);
        }
        if (changeValue) Assert.Equal(1, changed);
        return output.ToArray();
    }

    [Fact]
    public Task ActualLoad_ExternalCellEditSameLengthAndTime_PreservesBothSides() => sta.Run(async () =>
    {
        using var host = new SaveHost();
        var initial = StoredWorkbook(File.ReadAllBytes(host.Path), false);
        var external = StoredWorkbook(initial, true);
        Assert.Equal(initial.Length, external.Length);
        File.WriteAllBytes(host.Path, initial);
        const BindingFlags flags = BindingFlags.Instance | BindingFlags.NonPublic;
        var type = host.Window.GetType();
        object Field(string name) => type.GetField(name, flags)!.GetValue(host.Window)!;
        var tabs = (TabControl)host.Window.FindName("Tabs");
        tabs.Items.Clear();
        ((IDictionary)Field("_sheets")).Clear();
        ((IDictionary)Field("_fileVersions")).Clear();
        host.DirtyFiles.Clear();
        type.GetProperty("FreezeLookup", flags)!.SetValue(host.Window,
            (Func<string, string, (int, int)>)((_, _) => (0, 0)));
        type.GetMethod("LoadFile", flags)!.Invoke(host.Window, [host.Path]);
        for (var i = 0; i < 300 && !tabs.IsEnabled; i++) await Task.Delay(10);
        Assert.True(tabs.IsEnabled, host.Status.Text);
        var states = (IDictionary)Field("_sheets");
        Assert.Equal(2, states.Count);
        var state = states.Values.Cast<object>().Single(s =>
            (string)s.GetType().GetProperty("SheetName")!.GetValue(s)! == "Sheet1");
        var store = (EditorHost::NumDesTools.XlsxEditor.ColumnStore)state.GetType().GetProperty("Store")!.GetValue(state)!;
        var grid = (DataGrid)state.GetType().GetProperty("MainGrid")!.GetValue(state)!;
        host.Edit(grid, 4, "user-pending");
        var timestamp = File.GetLastWriteTimeUtc(host.Path);
        File.WriteAllBytes(host.Path, external);
        File.SetLastWriteTimeUtc(host.Path, timestamp);
        Assert.Equal(initial.Length, new FileInfo(host.Path).Length);
        Assert.Equal(timestamp, File.GetLastWriteTimeUtc(host.Path));
        host.AssertDiskCell("Sheet1", 5, "Xheet1-r5-c3");
        Assert.False(await host.Save());
        Assert.Equal(external, File.ReadAllBytes(host.Path));
        Assert.Equal(timestamp, File.GetLastWriteTimeUtc(host.Path));
        host.AssertDiskCell("Sheet1", 5, "Xheet1-r5-c3");
        Assert.Equal("user-pending", store.GetCell(4, 2));
        Assert.Contains((4, 2), store.DirtyCells);
        Assert.Contains(host.Path, host.DirtyFiles);
    });

    [Fact]
    public Task ActualLoad_ReopenAndRepeatedSaves_UsesOneSharedVersion() =>
        sta.Run(async () =>
        {
            using var host = new SaveHost();
            const BindingFlags flags = BindingFlags.Instance | BindingFlags.NonPublic;
            var type = host.Window.GetType();
            object Field(string name) => type.GetField(name, flags)!.GetValue(host.Window)!;
            var tabs = (TabControl)host.Window.FindName("Tabs");
            tabs.Items.Clear();
            ((IDictionary)Field("_sheets")).Clear();
            ((IDictionary)Field("_fileVersions")).Clear();
            host.DirtyFiles.Clear();
            type.GetProperty("FreezeLookup", flags)!.SetValue(host.Window,
                (Func<string, string, (int, int)>)((_, _) => (0, 0)));
            var load = type.GetMethod("LoadFile", flags)!;
            load.Invoke(host.Window, [host.Path]);
            for (var i = 0; i < 200 && !tabs.IsEnabled; i++)
                await Task.Delay(10);
            Assert.True(tabs.IsEnabled, host.Status.Text);
            Assert.Single(tabs.Items);
            var states = (IDictionary)Field("_sheets");
            Assert.Equal(2, states.Count);
            var values = states.Values.Cast<object>().ToArray();
            var stateType = values[0].GetType();
            var stores = values.Select(s =>
                (EditorHost::NumDesTools.XlsxEditor.ColumnStore)stateType.GetProperty("Store")!.GetValue(s)!).ToArray();
            stores[0].SetCell(4, 2, "first-save");
            Assert.True(await host.Save(), string.Join("; ", host.Errors));
            host.AssertDiskCell("Sheet1", 5, "first-save");
            stores[1].SetCell(4, 2, "second-save");
            Assert.True(await host.Save(), string.Join("; ", host.Errors));
            host.AssertDiskCell("Sheet2", 5, "second-save");

            // Reopening after an external change must not adopt that newer baseline.
            var changed = File.ReadAllBytes(host.Path);
            var timestamp = File.GetLastWriteTimeUtc(host.Path);
            var central = -1;
            for (var i = 0; i < changed.Length - 16; i++)
                if (changed[i] == 0x50 && changed[i + 1] == 0x4b && changed[i + 2] == 1 && changed[i + 3] == 2)
                { central = i; break; }
            Assert.True(central >= 0);
            changed[central + 12] ^= 1;
            File.WriteAllBytes(host.Path, changed);
            File.SetLastWriteTimeUtc(host.Path, timestamp);
            load.Invoke(host.Window, [host.Path]);
            Assert.Single(tabs.Items);
            Assert.Equal(2, states.Count);
            stores[1].SetCell(4, 2, "stale-save");
            host.DirtyFiles.Add(host.Path);
            Assert.False(await host.Save());
            Assert.Equal(changed, File.ReadAllBytes(host.Path));
            host.AssertDiskCell("Sheet2", 5, "second-save");
            Assert.False(host.Window.IsVisible);
        });

    [Fact]
    public Task Save_FallbackWithoutFormulasOrDrawings_RemainsSupported() =>
        sta.Run(async () =>
        {
            using var host = new SaveHost();
            var store = host.Sheets[0].Store;
            store.InsertRow(6);
            store.SetCell(6, 2, "new-row");
            Assert.True(await host.Save(), string.Join("; ", host.Errors));
            host.AssertDiskCell("Sheet1", 7, "new-row");
        });

    [Fact]
    public Task Save_ExternalEqualLengthAndTimestampChange_RefusesWithoutOverwriting() =>
        sta.Run(async () =>
        {
            using var host = new SaveHost();
            host.Sheets[0].Store.SetCell(4, 2, "editor-value");
            var bytes = File.ReadAllBytes(host.Path);
            var timestamp = File.GetLastWriteTimeUtc(host.Path);
            // Modify only a central-directory DOS time field; length and workbook contents stay valid.
            var index = -1;
            for (var i = 0; i < bytes.Length - 16; i++)
                if (bytes[i] == 0x50 && bytes[i + 1] == 0x4b && bytes[i + 2] == 1 && bytes[i + 3] == 2)
                { index = i; break; }
            Assert.True(index >= 0);
            bytes[index + 12] ^= 1;
            File.WriteAllBytes(host.Path, bytes);
            File.SetLastWriteTimeUtc(host.Path, timestamp);
            Assert.Equal(timestamp, File.GetLastWriteTimeUtc(host.Path));
            host.AssertDiskCell("Sheet1", 5, "Sheet1-r5-c3");

            Assert.False(await host.Save());
            Assert.Equal(bytes, File.ReadAllBytes(host.Path));
            Assert.Contains(host.Path, host.DirtyFiles);
            Assert.Contains(host.Errors, e => e.Message.Contains("改变"));
            host.AssertDiskCell("Sheet1", 5, "Sheet1-r5-c3");
        });

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public Task Save_FallbackWithFormulaOrChart_RefusesWithoutLosingBytes(bool chart) =>
        sta.Run(async () =>
        {
            using var host = new SaveHost(package =>
            {
                var sheet = package.Workbook.Worksheets["Sheet1"];
                if (chart)
                    sheet.Drawings.AddChart("sample", eChartType.ColumnClustered);
                else
                    sheet.Cells[2, 2].Formula = "1+1";
            });
            host.Sheets[1].Store.SetCell(4, 2, "editor-value");
            var before = File.ReadAllBytes(host.Path);

            Assert.False(await host.Save());
            Assert.Equal(before, File.ReadAllBytes(host.Path));
            Assert.Contains(host.Path, host.DirtyFiles);
            Assert.Contains(host.Errors, e => e.Message.Contains("公式") || e.Message.Contains("图"));
            using var reopened = new ExcelPackage(new FileInfo(host.Path));
            if (chart)
                Assert.Single(reopened.Workbook.Worksheets["Sheet1"].Drawings);
            else
                Assert.Equal("1+1", reopened.Workbook.Worksheets["Sheet1"].Cells[2, 2].Formula);
        });
}
