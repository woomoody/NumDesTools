using System.Reflection;
using NumDesTools.ConflictResolver;
using NumDesTools.Sync;
using OfficeOpenXml;

namespace NumDesTools.Tests;

public sealed class InteractionInsertionTests
{
    [Fact]
    public void CrossSync_DeleteBeforeGroup_UsesSurvivingRowsForAnchorsAndUpdates()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        using var from = Package("1000011", "1000012", "1000013", "2000011", "2000012", "3000011");
        using var to = Package("1000011", "1000019", "2000011", "2000019", "4000011");
        var src = from.Workbook.Worksheets[0];
        var dst = to.Workbook.Worksheets[0];
        src.Cells[5, 1].Value = "删除";
        src.Cells[8, 3].Value = "updated";
        dst.Cells[9, 4].Formula = "B7+B9";
        var preview = XlsxCrossSync.ExecuteSync(src, dst, "id", 6, ["value"], true);
        Assert.Equal((1, 4, 1), preview);
        Assert.Equal(preview, XlsxCrossSync.ExecuteSync(src, dst, "id", 6, ["value"], false));
        Assert.Equal(
            new[]
            {
                "1000019",
                "1000012",
                "1000013",
                "2000011",
                "2000019",
                "2000012",
                "4000011",
                "3000011",
            },
            Keys(dst)
        );
        Assert.Equal("updated", dst.Cells[8, 3].Text);
        Assert.Equal("B8+B11", dst.Cells[11, 4].Formula);
    }

    [Fact]
    public void ConflictRun_InheritsPreviousInsertedRowsNormalizedStyle()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        using var pkg = Package("10", "20");
        var sheet = pkg.Workbook.Worksheets[0];
        sheet.Cells[5, 3].Style.Numberformat.Format = "0.00";
        sheet.Cells[6, 4].Formula = "B5+B6";
        var rows = new List<RowConflict>
        {
            new()
            {
                RowKey = "10",
                DiffType = RowDiffType.Same,
                TheirsRowIndex = 0,
            },
            new()
            {
                RowKey = "11",
                DiffType = RowDiffType.OnlyTheirs,
                TheirsRowIndex = 1,
                DefaultRowChoice = ConflictChoice.Theirs,
                TheirsFullRow = new Dictionary<string, object?>()
                {
                    ["id"] = "11",
                    ["value"] = "123",
                },
            },
            new()
            {
                RowKey = "12",
                DiffType = RowDiffType.OnlyTheirs,
                TheirsRowIndex = 2,
                DefaultRowChoice = ConflictChoice.Theirs,
                TheirsFullRow = new Dictionary<string, object?>()
                {
                    ["id"] = "12",
                    ["value"] = "text",
                },
            },
            new()
            {
                RowKey = "20",
                DiffType = RowDiffType.Same,
                TheirsRowIndex = 3,
            },
        };
        var map = new Dictionary<string, int> { ["10"] = 5, ["20"] = 6 };
        typeof(ConflictApplier)
            .GetMethod("InsertTheirsRowsInOrder", BindingFlags.Static | BindingFlags.NonPublic)!
            .Invoke(
                null,
                [
                    sheet,
                    new SheetDiff("data", rows),
                    map,
                    new List<string> { "#note", "id", "value", "formula" },
                ]
            );
        Assert.Equal(new[] { "10", "11", "12", "20" }, Keys(sheet));
        Assert.Equal("0", sheet.Cells[6, 3].Style.Numberformat.Format);
        Assert.Equal("0", sheet.Cells[7, 3].Style.Numberformat.Format);
        Assert.Equal("B5+B8", sheet.Cells[8, 4].Formula);
        Assert.Equal(8, map["20"]);
    }

    [Fact]
    public void ReorderedPredecessors_AndSkippedIncomingRows_MatchSequentialInsertion()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        using var expected = Package("10", "30", "50", "70", "90");
        using var actual = Package("10", "30", "50", "70", "90");
        var oldSheet = expected.Workbook.Worksheets[0];
        var sheet = actual.Workbook.Worksheets[0];
        foreach (var ws in new[] { oldSheet, sheet })
            for (var r = 4; r <= 9; r++)
            {
                ws.Cells[r, 3].Style.Numberformat.Format = r % 2 == 0 ? "0.00" : "General";
                ws.Cells[r, 4].Formula = $"B{r}+$B$7+SUM(B5:B9)";
            }
        var rows = new List<RowConflict>();
        RowConflict Add(string key, bool shared = false, bool accept = true)
        {
            var row = new RowConflict
            {
                RowKey = key,
                TheirsRowIndex = rows.Count,
                DiffType = shared ? RowDiffType.Same : RowDiffType.OnlyTheirs,
                DefaultRowChoice = accept ? ConflictChoice.Theirs : ConflictChoice.Ours,
                TheirsFullRow = new Dictionary<string, object?>
                {
                    ["id"] = key,
                    ["value"] = key.EndsWith('1') ? "123" : "text",
                },
            };
            rows.Add(row);
            return row;
        }
        Add("1");
        Add("2");
        Add("70", true);
        Add("71");
        Add("72");
        Add("30", true);
        Add("31");
        Add("32", accept: false);
        Add("33");
        Add("10", true);
        Add("11");
        Add("90", true);
        Add("91");
        var oldMap = new Dictionary<string, int>
        {
            ["10"] = 5,
            ["30"] = 6,
            ["50"] = 7,
            ["70"] = 8,
            ["90"] = 9,
        };
        var map = new Dictionary<string, int>(oldMap);
        var cursor = 4;
        foreach (var row in rows)
        {
            if (row.DiffType == RowDiffType.Same)
            {
                cursor = oldMap[row.RowKey];
                continue;
            }
            if (row.RowChoice != ConflictChoice.Theirs)
                continue;
            var at = cursor + 1;
            oldSheet.InsertRow(at, 1);
            for (var col = 1; col <= 4; col++)
                oldSheet.Cells[at, col].StyleID = oldSheet.Cells[at - 1, col].StyleID;
            CellValueNormalizer.ApplyTo(oldSheet.Cells[at, 2], row.RowKey);
            CellValueNormalizer.ApplyTo(
                oldSheet.Cells[at, 3],
                row.TheirsFullRow!["value"]!.ToString()
            );
            foreach (var key in oldMap.Keys.ToArray())
                if (oldMap[key] >= at)
                    oldMap[key]++;
            cursor = at;
        }
        typeof(ConflictApplier)
            .GetMethod("InsertTheirsRowsInOrder", BindingFlags.Static | BindingFlags.NonPublic)!
            .Invoke(
                null,
                [
                    sheet,
                    new SheetDiff("data", rows),
                    map,
                    new List<string> { "#note", "id", "value", "formula" },
                ]
            );
        Assert.Equal(Keys(oldSheet), Keys(sheet));
        Assert.Equal(oldMap.OrderBy(p => p.Key), map.OrderBy(p => p.Key));
        for (var r = 1; r <= oldSheet.Dimension.End.Row; r++)
        for (var c = 1; c <= 4; c++)
        {
            Assert.Equal(oldSheet.Cells[r, c].Value, sheet.Cells[r, c].Value);
            Assert.Equal(oldSheet.Cells[r, c].Formula, sheet.Cells[r, c].Formula);
            Assert.Equal(
                oldSheet.Cells[r, c].Style.Numberformat.Format,
                sheet.Cells[r, c].Style.Numberformat.Format
            );
        }
    }

    [Fact]
    public void CrossSync_ManySameGroupRows_KeepSourceOrder()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var keys = Enumerable.Range(2, 40).Select(i => "100001" + i.ToString("D2")).ToArray();
        using var source = Package(keys);
        using var target = Package("10000101", "20000101");
        XlsxCrossSync.ExecuteSync(
            source.Workbook.Worksheets[0],
            target.Workbook.Worksheets[0],
            "id",
            6,
            ["value"],
            false
        );
        Assert.Equal(
            new[] { "10000101" }.Concat(keys).Append("20000101"),
            Keys(target.Workbook.Worksheets[0])
        );
    }

    [Fact]
    public void HeaderOnlyTarget_CanInsertFirstDataRunAtRowFive()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        using var pkg = Package();
        var sheet = pkg.Workbook.Worksheets[0];
        var row = new RowConflict
        {
            RowKey = "42",
            DiffType = RowDiffType.OnlyTheirs,
            TheirsRowIndex = 0,
            DefaultRowChoice = ConflictChoice.Theirs,
            TheirsFullRow = new Dictionary<string, object?> { ["id"] = "42", ["value"] = "first" },
        };
        typeof(ConflictApplier)
            .GetMethod("InsertTheirsRowsInOrder", BindingFlags.Static | BindingFlags.NonPublic)!
            .Invoke(
                null,
                [
                    sheet,
                    new SheetDiff("data", [row]),
                    new Dictionary<string, int>(),
                    new List<string> { "#note", "id", "value", "formula" },
                ]
            );
        Assert.Equal("42", sheet.Cells[5, 2].Text);
        Assert.Equal("first", sheet.Cells[5, 3].Text);
    }

    internal static ExcelPackage Package(params string[] keys)
    {
        var pkg = new ExcelPackage();
        var ws = pkg.Workbook.Worksheets.Add("data");
        ws.Cells[2, 1].Value = "#note";
        ws.Cells[2, 2].Value = "id";
        ws.Cells[2, 3].Value = "value";
        ws.Cells[2, 4].Value = "formula";
        for (var i = 0; i < keys.Length; i++)
        {
            ws.Cells[i + 5, 2].Value = keys[i];
            ws.Cells[i + 5, 3].Value = "v" + keys[i];
        }
        return pkg;
    }

    internal static string[] Keys(ExcelWorksheet sheet) =>
        Enumerable
            .Range(5, sheet.Dimension.End.Row - 4)
            .Select(row => sheet.Cells[row, 2].Text)
            .ToArray();
}
