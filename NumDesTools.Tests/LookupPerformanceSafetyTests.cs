using NPOI.XSSF.UserModel;
using OfficeOpenXml;

namespace NumDesTools.Tests;

public class LookupPerformanceSafetyTests
{
    private static void Edit(string path, string text, string sheet = "First")
    {
        using var package = new ExcelPackage(new FileInfo(path));
        package.Workbook.Worksheets[sheet].Cells[2, 2].Value = text;
        package.Save();
        File.SetLastWriteTimeUtc(path, DateTime.UtcNow.AddSeconds(5));
    }

    // A returned string, including "Error未找到", is a hit. Make a real miss by
    // changing every duplicate search key rather than disguising a hit as a miss.
    private static void SetKeyPresent(string path, bool present)
    {
        using var package = new ExcelPackage(new FileInfo(path));
        var sheet = package.Workbook.Worksheets["First"];
        for (var row = 1; row <= sheet.Dimension.End.Row; row++)
        {
            var cell = sheet.Cells[row, 1];
            if (cell.Text == (present ? "missing-key-0" : "key-0"))
                cell.Value = present ? "key-0" : "missing-key-0";
        }
        package.Save();
        File.SetLastWriteTimeUtc(path, DateTime.UtcNow.AddSeconds(5));
    }

    [Fact]
    public void FileEditsSheetColumnsAndProjectRootsCannotReuseWrongData()
    {
        LookupQueryCache.Clear();
        var path = LookupPerformanceTests.Fixture();
        var root = Path.GetDirectoryName(path)!;
        var anotherRoot = Path.GetDirectoryName(LookupPerformanceTests.Fixture())!;
        Assert.Equal(
            "value-0",
            LookupQueryCache.FindKeyRowToCol(root, path, 0, 1, "key-0", "First")
        );
        var loads = LookupQueryCache.WorkbookLoadCount;
        Assert.Equal(
            "value-1",
            LookupQueryCache.FindKeyRowToCol(root, path, 0, 1, "key-1", "First")
        );
        Assert.Equal(loads, LookupQueryCache.WorkbookLoadCount);
        Assert.Equal(
            "other-sheet",
            LookupQueryCache.FindKeyRowToCol(root, path, 0, 1, "key-0", "Other")
        );
        Assert.Equal("", LookupQueryCache.FindKeyRowToCol(root, path, 0, 9, "key-0", "First"));
        Assert.Equal(
            "key-0",
            LookupQueryCache.FindKeyRowToCol(root, path, 1, 0, "value-0", "First")
        );
        loads = LookupQueryCache.WorkbookLoadCount;
        Assert.Equal(
            "value-0",
            LookupQueryCache.FindKeyRowToCol(anotherRoot, path, 0, 1, "key-0", "First")
        );
        Assert.Equal(loads + 1, LookupQueryCache.WorkbookLoadCount);
        Edit(path, "edited-value");
        Assert.Equal(
            "edited-value",
            LookupQueryCache.FindKeyRowToCol(root, path, 0, 1, "key-0", "First")
        );
        Assert.Equal(
            "edited-value",
            LookupQueryCache.FindKeyRowToCol(anotherRoot, path, 0, 1, "key-0", "First")
        );
        File.Delete(path);
        Assert.Throws<FileNotFoundException>(() =>
            LookupQueryCache.FindKeyRow(root, path, 0, "key-0", "First")
        );
    }

    [Fact]
    public void FailedReadIsReportedAndDoesNotPoisonAnotherProject()
    {
        LookupQueryCache.Clear();
        var path = LookupPerformanceTests.Fixture();
        var root = Path.GetDirectoryName(path)!;
        using (
            var locked = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None)
        )
            Assert.Throws<IOException>(() =>
                LookupQueryCache.FindKeyRow(root, path, 0, "key-0", "First")
            );
        Assert.Equal(0, LookupQueryCache.EntryCount);
        Assert.Equal("value-0", LookupPerformanceTests.Lookup(path, "key-0"));
        var broken = TestEnvironment.UniquePath("Fixture.xlsx");
        File.WriteAllText(broken, "not a workbook");
        // Corrupt candidates are failures, not authoritative misses eligible for backup.
        Assert.Throws<ICSharpCode.SharpZipLib.Zip.ZipException>(() =>
            LookupPerformanceTests.Lookup(broken, "key-0")
        );
        File.Copy(path, broken, true);
        Assert.Equal("value-0", LookupPerformanceTests.Lookup(broken, "key-0"));
    }

    [Fact]
    public void LiveAndNearbyStillBeatWarmBackupsAfterEdits()
    {
        LookupQueryCache.Clear();
        var live = LookupPerformanceTests.Fixture(name: "Icon.xlsx");
        var near = LookupPerformanceTests.Fixture(name: "Icon.xlsx");
        var newest = LookupPerformanceTests.Fixture(name: "new.xlsx");
        var oldest = LookupPerformanceTests.Fixture(name: "old.xlsx");
        SetKeyPresent(live, false);
        SetKeyPresent(near, false);
        Edit(newest, "new-backup");
        Edit(oldest, "old-backup");
        string Query() =>
            FormalTableLookupFallback.FindKeyRowToCol(
                Path.GetDirectoryName(near)!,
                "Icon.xlsx",
                0,
                1,
                "key-0",
                "First",
                () => (Path.GetDirectoryName(newest)!, Path.GetDirectoryName(live)!),
                (_, _) => live,
                (_, _) => new[] { newest, oldest }
            );
        Assert.Equal("new-backup", Query());
        SetKeyPresent(newest, false);
        Assert.Equal("old-backup", Query());
        Edit(near, "nearby-now-wins");
        SetKeyPresent(near, true);
        Assert.Equal("nearby-now-wins", Query());
        Edit(live, "live-now-wins");
        SetKeyPresent(live, true);
        Assert.Equal("live-now-wins", Query());
    }

    [Fact]
    public void DefaultBackupCandidatesRemainFreshAndUseRealModificationOrder()
    {
        LookupQueryCache.Clear();
        var nearby = LookupPerformanceTests.Fixture(name: "Icon.xlsx");
        SetKeyPresent(nearby, false);
        var backupRoot = Path.GetDirectoryName(LookupPerformanceTests.Fixture(name: "seed.xlsx"))!;
        var old = Path.Combine(backupRoot, "Icon_backup_2026-1-1.xlsx");
        File.Copy(LookupPerformanceTests.Fixture(), old);
        Edit(old, "old-backup");
        File.SetLastWriteTimeUtc(old, DateTime.UtcNow.AddMinutes(-10));
        string Query() =>
            FormalTableLookupFallback.FindKeyRowToCol(
                Path.GetDirectoryName(nearby)!,
                "Icon.xlsx",
                0,
                1,
                "key-0",
                "First",
                () => (backupRoot, "")
            );
        Assert.Equal("old-backup", Query());
        var newer = Path.Combine(backupRoot, "Icon_backup_2026-02-02.xlsx");
        File.Copy(LookupPerformanceTests.Fixture(), newer);
        Edit(newer, "new-backup");
        Assert.Equal("new-backup", Query());
        File.SetLastWriteTimeUtc(old, DateTime.UtcNow.AddMinutes(10));
        Assert.Equal("old-backup", Query());
    }

    [Fact]
    public void AggregateRetentionIsBoundedEvictsAndClearReleasesEveryEntry()
    {
        LookupQueryCache.Clear();
        var path = LookupPerformanceTests.Fixture(2600);
        var root = Path.GetDirectoryName(path)!;
        var before = LookupQueryCache.WorkbookLoadCount;
        for (var col = 1; col <= 12; col++)
        {
            Assert.Equal(
                col == 1 ? "value-0" : "",
                LookupQueryCache.FindKeyRowToCol(root, path, 0, col, "key-0", "First")
            );
            Assert.InRange(LookupQueryCache.RetainedBytes, 1, 8L * 1024 * 1024);
        }
        Assert.InRange(LookupQueryCache.EntryCount, 1, 11);
        Assert.Equal(before + 12, LookupQueryCache.WorkbookLoadCount);
        Assert.Equal(
            "value-0",
            LookupQueryCache.FindKeyRowToCol(root, path, 0, 1, "key-0", "First")
        );
        Assert.Equal(before + 13, LookupQueryCache.WorkbookLoadCount);
        LookupQueryCache.Clear();
        Assert.Equal(0, LookupQueryCache.EntryCount);
        Assert.Equal(0, LookupQueryCache.RetainedBytes);
    }

    [Fact]
    public void OversizedNarrowIndexIsNotRetained()
    {
        LookupQueryCache.Clear();
        var path = LookupPerformanceTests.Fixture(300);
        using (var package = new ExcelPackage(new FileInfo(path)))
        {
            var sheet = package.Workbook.Worksheets["First"];
            var text = new string('x', 16000);
            for (var row = 2; row <= 301; row++)
                sheet.Cells[row, 2].Value = text + row;
            package.Save();
        }
        Assert.EndsWith("2", LookupPerformanceTests.Lookup(path, "key-0"));
        Assert.Equal(0, LookupQueryCache.EntryCount);
        Assert.Equal(0, LookupQueryCache.RetainedBytes);
    }

    [Fact]
    public async Task ConcurrentSameShapeHasOneLoadAndNoSharedMutableWorkbook()
    {
        LookupQueryCache.Clear();
        var path = LookupPerformanceTests.Fixture(256);
        var before = LookupQueryCache.WorkbookLoadCount;
        var results = await Task.WhenAll(
            Enumerable
                .Range(0, 6)
                .Select(i => Task.Run(() => LookupPerformanceTests.Lookup(path, $"key-{i}")))
        );
        Assert.Equal(Enumerable.Range(0, 6).Select(i => $"value-{i}"), results);
        Assert.Equal(before + 1, LookupQueryCache.WorkbookLoadCount);
    }

    [Fact]
    public void InvalidAndNullSearchesPreserveExactNpoiExceptionBehavior()
    {
        LookupQueryCache.Clear();
        var path = LookupPerformanceTests.Fixture();
        var root = Path.GetDirectoryName(path)!;
        using var stream = File.OpenRead(path);
        using var workbook = new XSSFWorkbook(stream);
        var sheet = workbook.GetSheet("First");
        // A missing output row is an empty success, not a miss.
        Assert.Equal("", LookupQueryCache.FindKeyColToRow(root, path, 0, 500, "name", "First"));
        Assert.Equal(0, LookupQueryCache.FindKeyCol(root, path, 0, "id", "First"));
        var expected = sheet.GetRow(0).GetCell(2)?.ToString();
        Assert.Null(expected);
        Assert.Equal(0, LookupQueryCache.FindKeyRow(root, path, 2, null!, "First"));
        var exception = Record.Exception(() => sheet.GetRow(-1));
        var actual = Record.Exception(() =>
            LookupQueryCache.FindKeyCol(root, path, -1, "id", "First")
        );
        Assert.Equal(exception?.GetType(), actual?.GetType());
    }
}
