using OfficeOpenXml;
using NumDesTools.Activity;

namespace NumDesTools.Tests;

[CollectionDefinition("UdfBackupRootExclusive", DisableParallelization = true)]
public sealed class UdfBackupRootExclusiveCollection { }

[Collection("UdfBackupRootExclusive")]
public class UdfBackupRootSafetyTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "udf-backup-root-" + Guid.NewGuid().ToString("N"));

    public UdfBackupRootSafetyTests()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
        Directory.CreateDirectory(_root);
        using var package = new ExcelPackage();
        var sheet = package.Workbook.Worksheets.Add("Sheet1");
        sheet.Cells[1, 1].Value = "id";
        sheet.Cells[2, 1].Value = "other";
        sheet.Cells[2, 2].Value = "primary";
        package.SaveAs(new FileInfo(Path.Combine(_root, "Icon.xlsx")));
    }

    [Fact]
    public void BackupRootWhichIsAFileMustNotBeReportedAsNotFound()
    {
        var backupRoot = Path.Combine(_root, "configured-backup-root");
        File.WriteAllText(backupRoot, "not a directory");
        Assert.Throws<IOException>(() => FormalTableLookupFallback.FindKeyRowToCol(
            _root, "Icon.xlsx", 0, 1, "wanted", rootsProvider: () => (backupRoot, "")));
    }

    [Fact]
    public void DeniedBackupRootMustNotBeReportedAsNotFound()
    {
        var deniedRoot = Path.Combine(_root, "denied-backup");
        Directory.CreateDirectory(deniedRoot);
        foreach (var failure in new Exception[] {
            new UnauthorizedAccessException("controlled backup attribute denial"),
            new IOException("controlled backup device failure")
        })
        {
            var actual = Record.Exception(() =>
                FormalTableLookupFallback.FindKeyRowToCol(
                    _root, "Icon.xlsx", 0, 1, "wanted",
                    rootsProvider: () => (deniedRoot, ""),
                    backupCandidatesProvider: (root, name) =>
                        ActivityDataBackupTool.FindAllBackupsForLookup(root, name, _ => throw failure)));
            Assert.Same(failure, actual);
        }
    }

    [Fact]
    public void MissingOrEmptyBackupRootPreservesNotFound()
    {
        var empty = Directory.CreateDirectory(Path.Combine(_root, "empty-backup")).FullName;
        foreach (var backupRoot in new[] { "", Path.Combine(_root, "missing"), empty })
            Assert.Equal("Error未找到", FormalTableLookupFallback.FindKeyRowToCol(
                _root, "Icon.xlsx", 0, 1, "wanted", rootsProvider: () => (backupRoot, "")));
    }

    [Fact]
    public void ConfiguredRootsUseBackupOrderLiteralSentinelAndRejectLockedBackup()
    {
        var backup = Directory.CreateDirectory(Path.Combine(_root, "custom-backups")).FullName;
        var live = Directory.CreateDirectory(Path.Combine(_root, "custom-live")).FullName;
        var newer = Path.Combine(backup, "Icon_backup_2026-2-2.xlsx");
        var older = Path.Combine(backup, "Icon_backup_2026-1-1.xlsx");
        void CreateBackup(string path, string key, string value)
        {
            using var package = new ExcelPackage();
            var sheet = package.Workbook.Worksheets.Add("Sheet1");
            sheet.Cells[1, 1].Value = "id";
            sheet.Cells[2, 1].Value = key;
            sheet.Cells[2, 2].Value = value;
            package.SaveAs(new FileInfo(path));
        }
        CreateBackup(newer, "wanted", "Error未找到");
        CreateBackup(older, "wanted", "older");
        File.SetLastWriteTimeUtc(older, DateTime.UtcNow.AddMinutes(-10));
        File.SetLastWriteTimeUtc(newer, DateTime.UtcNow.AddMinutes(-5));
        var previousApp = AppServices.App;
        var previousStore = AppServices.GlobalValue;
        var previousConfig = AppServices.Config;
        var store = new NumDesTools.Config.GlobalVariable(Path.Combine(_root, "config.json"));
        store.Value["ActivityLiveRoot"] = live;
        store.Value["ActivityBackupRoot"] = backup;
        AppServices.Init(null!, store, new AppConfig(store));
        try
        {
            string Query() => FormalTableLookupFallback.FindKeyRowToCol(_root, "Icon.xlsx", 0, 1, "wanted");
            Assert.Equal("Error未找到", Query()); // A real value, not permission to try the older backup.
            using (var locked = new FileStream(newer, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                Assert.Throws<IOException>(() => Query());
            using (var package = new ExcelPackage(new FileInfo(newer)))
            {
                package.Workbook.Worksheets["Sheet1"].Cells[2, 1].Value = "other";
                package.Save();
            }
            Assert.Equal("older", Query());
        }
        finally
        {
            AppServices.Init(previousApp, previousStore, previousConfig);
            LookupQueryCache.Clear();
        }
    }

    public void Dispose() => Directory.Delete(_root, true);
}
