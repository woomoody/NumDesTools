using System.Diagnostics;
using System.Reflection;
using NumDesTools.XlsxEditor;
using OfficeOpenXml;
using Xunit.Abstractions;

namespace NumDesTools.Tests;

public sealed class MultiSheetEditorPerformanceTests(ITestOutputHelper output)
{
    [Fact]
    public void LoadAll_CompletesAllSheets_WithExistingFilteringAndColumnStoreSemantics()
    {
        var path = MakeWorkbook(5, 450, 9);
        var expected = OldLoad(path);
        var actual = LoadAll(path);
        Assert.Equal(expected.Select(s => s.Name), actual.Select(s => s.Name));
        for (var i = 0; i < expected.Count; i++)
        {
            var a = actual[i].Store;
            var e = expected[i].Store;
            Assert.Equal(e.ColumnNames, a.ColumnNames);
            Assert.Equal(e.RowCount, a.RowCount);
            Assert.False(a.StructureChanged);
            Assert.Empty(a.DirtyCells);
            for (var r = 0; r < e.RowCount; r++)
            for (var c = 0; c < e.ColumnCount; c++)
                Assert.Equal(e.GetCell(r, c), a.GetCell(r, c));
        }
        Assert.True(actual.All(s => s.Store.RowCount > 200)); // Full completion, not first-screen.
    }

    [Fact]
    public void LoadAll_HiddenSheetAndMalformedLaterSheet_KeepErrorsInsteadOfPartialSuccess()
    {
        var path = MakeWorkbook(2, 6, 6);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        using (var p = new ExcelPackage(new FileInfo(path)))
        {
            p.Workbook.Worksheets["Data1"].Hidden = eWorkSheetHidden.Hidden;
            p.Save();
        }
        var oldHidden = Record.Exception(() => OldLoad(path));
        var newHidden = Record.Exception(() => LoadAll(path));
        Assert.NotNull(oldHidden);
        Assert.Equal(oldHidden.GetType(), newHidden?.GetType());
        path = MakeWorkbook(2, 6, 6);
        using (
            var z = System.IO.Compression.ZipFile.Open(
                path,
                System.IO.Compression.ZipArchiveMode.Update
            )
        )
        {
            var entry = z.GetEntry("xl/worksheets/sheet3.xml")!;
            entry.Delete();
            using var stream = z.CreateEntry("xl/worksheets/sheet3.xml").Open();
            stream.Write(System.Text.Encoding.UTF8.GetBytes("<worksheet><broken"));
        }
        Assert.NotNull(Record.Exception(() => OldLoad(path)));
        Assert.NotNull(Record.Exception(() => LoadAll(path)));
        output.WriteLine(
            "Hidden-sheet not-found and malformed later-sheet errors preserved; no partial result."
        );
    }

    internal static List<(string Name, ColumnStore Store)> LoadAll(string path)
    {
        var method = typeof(ColumnStoreExcelLoader).GetMethod("LoadAll", [typeof(string)]);
        Assert.NotNull(method);
        try
        {
            return (
                (IEnumerable<(string Name, ColumnStore Store)>)method.Invoke(null, [path])!
            ).ToList();
        }
        catch (TargetInvocationException e)
        {
            System
                .Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(e.InnerException!)
                .Throw();
            throw;
        }
    }

    internal static List<(string Name, ColumnStore Store)> OldLoad(string path)
    {
        var result = new List<(string, ColumnStore)>();
        var sheetNames =
            (IEnumerable<string>)
                typeof(ColumnStoreExcelLoader)
                    .Assembly.GetType("NumDesTools.XlsxEditor.OoxmlLazyReader")!
                    .GetMethod("ReadSheetNames")!
                    .Invoke(null, [path])!;
        foreach (var name in sheetNames)
        {
            if (name.StartsWith('#'))
                continue;
            var store = ColumnStoreExcelLoader.Load(path, name);
            if (store.RowCount != 0 && store.ColumnCount != 0)
                result.Add((name, store));
        }
        return result;
    }

    internal static string MakeWorkbook(int sheets, int rows, int columns)
    {
        var path = TestEnvironment.UniquePath("editor-fixture.xlsx");
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        using var p = new ExcelPackage();
        p.Workbook.Worksheets.Add("#metadata").Cells[1, 1].Value = "excluded";
        for (var i = 0; i < sheets; i++)
        {
            var s = p.Workbook.Worksheets.Add("Data" + i);
            for (var r = 1; r <= rows; r++)
            for (var c = 1; c <= columns; c++)
                if ((r + c) % 11 != 0)
                    s.Cells[r, c].Value = c % 3 == 0 ? r * c : "中文 & repeat " + (r % 31);
            s.Cells[rows, columns].Value = "last";
        }
        p.Workbook.Worksheets.Add("Empty");
        p.SaveAs(new FileInfo(path));
        return path;
    }
}
