using System.Reflection;
using NumDesTools.Activity;
using NumDesTools.Config;
using OfficeOpenXml;

namespace NumDesTools.Tests;

[CollectionDefinition("RestoreBackupProbeExclusive", DisableParallelization = true)]
public sealed class RestoreBackupProbeExclusiveCollection { }

[Collection("RestoreBackupProbeExclusive")]
public sealed class RestoreBackupRootProbeTests : IDisposable
{
    private readonly string root = Path.Combine(Path.GetTempPath(), "restore-backup-probe-" + Guid.NewGuid().ToString("N"));
    private readonly string live;
    private readonly string backup;
    private readonly string workbook;
    private readonly string older;
    private readonly string newer;
    private readonly byte[] original;
    private readonly byte[] originalOlder;
    private readonly byte[] originalNewer;
    private readonly Microsoft.Office.Interop.Excel.Application oldApp = AppServices.App;
    private readonly GlobalVariable oldStore = AppServices.GlobalValue;
    private readonly AppConfig oldConfig = AppServices.Config;
    private readonly GlobalVariable store;

    public RestoreBackupRootProbeTests()
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
        live = Directory.CreateDirectory(Path.Combine(root, "live")).FullName;
        backup = Directory.CreateDirectory(Path.Combine(root, "backup")).FullName;
        workbook = Path.Combine(live, "Icon.xlsx");
        older = Path.Combine(backup, "Icon_backup_2026-1-1.xlsx");
        newer = Path.Combine(backup, "Icon_backup_2026-2-2.xlsx");
        CreateWorkbook(workbook, "live");
        CreateWorkbook(older, "older");
        CreateWorkbook(newer, "newer");
        File.SetLastWriteTimeUtc(older, DateTime.UtcNow.AddMinutes(-10));
        File.SetLastWriteTimeUtc(newer, DateTime.UtcNow.AddMinutes(-5));
        original = File.ReadAllBytes(workbook);
        originalOlder = File.ReadAllBytes(older);
        originalNewer = File.ReadAllBytes(newer);
        store = new GlobalVariable(Path.Combine(root, "config.json"));
        store.Value["ActivityLiveRoot"] = live;
        store.Value["ActivityBackupRoot"] = backup;
        AppServices.Init(null!, store, new AppConfig(store));
        RestoreBackupProbe.Reset();
    }

    private static void CreateWorkbook(string path, string value)
    {
        using var pkg = new ExcelPackage();
        var sheet = pkg.Workbook.Worksheets.Add("Sheet1");
        sheet.Cells[2, 1].Value = "#";
        sheet.Cells[2, 2].Value = "id";
        sheet.Cells[2, 3].Value = "name";
        sheet.Cells[5, 2].Value = "11010001";
        sheet.Cells[5, 3].Value = value;
        pkg.SaveAs(new FileInfo(path));
    }

    private Exception? InvokeRestore(List<ActivityDataBackupTool.Activity>? activities = null)
    {
        var activity = new ActivityDataBackupTool.Activity(5, "1101", "test", new() { ["Icon.xlsx"] = ("11010001", "11010001") });
        var method = typeof(ActivityDataBackupTool).GetMethod("Run", BindingFlags.NonPublic | BindingFlags.Static)!;
        try { method.Invoke(null, new object[] { false, activities ?? new List<ActivityDataBackupTool.Activity> { activity } }); return null; }
        catch (TargetInvocationException ex) { return ex.InnerException; }
    }

    private void ConfirmNoWrites()
    {
        Assert.Equal(original, File.ReadAllBytes(workbook));
        Assert.Equal(originalOlder, File.ReadAllBytes(older));
        Assert.Equal(originalNewer, File.ReadAllBytes(newer));
    }

    [Fact]
    public void ControlledDenialPropagatesBeforeConfirmationAndDoesNotWrite()
    {
        var failure = new UnauthorizedAccessException("controlled attribute denial");
        RestoreBackupProbe.Attributes = _ => throw failure;
        Assert.Null(InvokeRestore());
        Assert.Contains("备份根目录读取失败，未开始还原", RestoreBackupProbe.Message);
        Assert.Contains(failure.Message, RestoreBackupProbe.Message);
        Assert.Equal(1, RestoreBackupProbe.AttributeCalls);
        Assert.Null(RestoreBackupProbe.Confirmation);
        Assert.Null(RestoreBackupProbe.Status);
        ConfirmNoWrites();
    }

    [Fact]
    public void ControlledDenialMustNotBePresentedAsMissingBackup_RED()
    {
        RestoreBackupProbe.Attributes = _ => throw new UnauthorizedAccessException("controlled attribute denial");
        var error = InvokeRestore();
        Assert.Equal(1, RestoreBackupProbe.AttributeCalls);
        ConfirmNoWrites();
        Assert.True(error is not null || (RestoreBackupProbe.Message is not null && !RestoreBackupProbe.Message.Contains("没找到对应备份文件")),
            "Access failure returned normally and presenter falsely says no backup was found");
    }

    [Fact]
    public void ControlledEnumerationDenialPropagatesAndDoesNotWrite()
    {
        var failure = new UnauthorizedAccessException("controlled enumeration denial");
        RestoreBackupProbe.Enumeration = (_, _, _) => throw failure;
        Assert.Null(InvokeRestore());
        Assert.Contains("备份根目录读取失败，未开始还原", RestoreBackupProbe.Message);
        Assert.Contains(failure.Message, RestoreBackupProbe.Message);
        Assert.Null(RestoreBackupProbe.Confirmation);
        ConfirmNoWrites();
    }

    [Fact]
    public void ActuallyMissingBackupRootPreservesSkipAndDoesNotWrite()
    {
        store.Value["ActivityBackupRoot"] = Path.Combine(root, "does-not-exist");
        Assert.Null(InvokeRestore());
        Assert.Contains("没找到对应备份文件", RestoreBackupProbe.Message);
        Assert.Null(RestoreBackupProbe.Confirmation);
        ConfirmNoWrites();
    }

    [Fact]
    public void OrderedBackupCandidatesAndCancelledPreviewPreserveTarget()
    {
        Assert.Equal(new[] { newer, older }, ActivityDataBackupTool.FindAllBackups(backup, "Icon.xlsx"));
        Assert.Null(InvokeRestore());
        Assert.Null(RestoreBackupProbe.Message);
        Assert.Contains("从 2 份备份里按新到旧匹配", RestoreBackupProbe.Confirmation);
        Assert.Null(RestoreBackupProbe.Status);
        Assert.Null(RestoreBackupProbe.Result);
        ConfirmNoWrites();
    }

    [Fact]
    public void TransientDeniedProbeAbortsAllBeforePreviewOrWrite()
    {
        var typePath = Path.Combine(live, "Type.xlsx");
        CreateWorkbook(typePath, "type-live");
        CreateWorkbook(Path.Combine(backup, "Type_backup_2026-2-2.xlsx"), "type-backup");
        var typeBytes = File.ReadAllBytes(typePath);
        var activityForType = new ActivityDataBackupTool.Activity(5, "type", "type", new() { ["Type.xlsx"] = ("11010001", "11010001") });
        var activityForIcon = new ActivityDataBackupTool.Activity(6, "icon", "icon", new() { ["Icon.xlsx"] = ("11010001", "11010001") });
        var failure = new UnauthorizedAccessException("controlled first-root denial");
        RestoreBackupProbe.Attributes = path => RestoreBackupProbe.AttributeCalls == 1
            ? throw failure : File.GetAttributes(path);
        RestoreBackupProbe.ConfirmResult = true;
        Assert.Null(InvokeRestore(new() { activityForType, activityForIcon }));
        Assert.Contains("备份根目录读取失败，未开始还原", RestoreBackupProbe.Message);
        Assert.Null(RestoreBackupProbe.Confirmation);
        Assert.Null(RestoreBackupProbe.Status);
        Assert.Equal(typeBytes, File.ReadAllBytes(typePath));
        ConfirmNoWrites();
    }

    [Fact]
    public void MissingBackupTableMustNotMarkItsActivityRestored_RED()
    {
        var typePath = Path.Combine(live, "Type.xlsx");
        CreateWorkbook(typePath, "type-live");
        var typeBytes = File.ReadAllBytes(typePath);
        var type = new ActivityDataBackupTool.Activity(5, "type", "type", new() { ["Type.xlsx"] = ("11010001", "11010001") });
        var icon = new ActivityDataBackupTool.Activity(6, "icon", "icon", new() { ["Icon.xlsx"] = ("11010001", "11010001") });
        RestoreBackupProbe.ConfirmResult = true;
        Assert.Null(InvokeRestore(new() { type, icon }));
        Assert.Contains("[Type.xlsx]", RestoreBackupProbe.Confirmation);
        Assert.Equal(typeBytes, File.ReadAllBytes(typePath));
        using (var pkg = new ExcelPackage(new FileInfo(workbook)))
            Assert.Equal("newer", pkg.Workbook.Worksheets["Sheet1"].Cells[5, 3].Text);
        Assert.Equal("已还原", RestoreBackupProbe.Status);
        Assert.Equal(new[] { "icon" }, RestoreBackupProbe.StatusActivityIds);
    }

    [Fact]
    public void InvalidBackupRootFileIsExplicitFailureBeforeConfirmation()
    {
        var badRoot = Path.Combine(root, "not-directory");
        File.WriteAllText(badRoot, "x");
        store.Value["ActivityBackupRoot"] = badRoot;
        Assert.Null(InvokeRestore());
        Assert.Contains("备份根目录读取失败，未开始还原", RestoreBackupProbe.Message);
        Assert.Null(RestoreBackupProbe.Confirmation);
        Assert.Null(RestoreBackupProbe.Status);
        ConfirmNoWrites();
    }

    [Fact]
    public void MissingRangeWithinBackupIsNotMarkedRestored()
    {
        var found = new ActivityDataBackupTool.Activity(5, "found", "found", new() { ["Icon.xlsx"] = ("11010001", "11010001") });
        var missing = new ActivityDataBackupTool.Activity(6, "missing", "missing", new() { ["Icon.xlsx"] = ("99999999", "99999999") });
        RestoreBackupProbe.ConfirmResult = true;
        Assert.Null(InvokeRestore(new() { found, missing }));
        Assert.Equal(new[] { "found" }, RestoreBackupProbe.StatusActivityIds);
        Assert.Contains("未标记已还原", RestoreBackupProbe.Result);
        Assert.Contains("missing", RestoreBackupProbe.Result);
        using var pkg = new ExcelPackage(new FileInfo(workbook));
        Assert.Equal("newer", pkg.Workbook.Worksheets["Sheet1"].Cells[5, 3].Text);
    }

    [Fact]
    public void LaterLockedBackupReportsFailureButMarksOnlyPreviouslySavedActivity()
    {
        var typePath = Path.Combine(live, "Type.xlsx");
        CreateWorkbook(typePath, "type-live");
        CreateWorkbook(Path.Combine(backup, "Type_backup_2026-2-2.xlsx"), "type-backup");
        var type = new ActivityDataBackupTool.Activity(5, "type", "type", new() { ["Type.xlsx"] = ("11010001", "11010001") });
        var icon = new ActivityDataBackupTool.Activity(6, "icon", "icon", new() { ["Icon.xlsx"] = ("11010001", "11010001") });
        RestoreBackupProbe.ConfirmResult = true;
        Exception? error;
        using (var locked = new FileStream(newer, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            error = InvokeRestore(new() { type, icon });
        Assert.NotNull(error);
        Assert.Contains("可能已", error.Message);
        Assert.Equal(new[] { "type" }, RestoreBackupProbe.StatusActivityIds);
        Assert.Null(RestoreBackupProbe.Result);
        ConfirmNoWrites();
        using var pkg = new ExcelPackage(new FileInfo(typePath));
        Assert.Equal("type-backup", pkg.Workbook.Worksheets["Sheet1"].Cells[5, 3].Text);
    }

    [Fact]
    public void StatusWriteFailureIsReportedAfterSavedFileWithoutCompletionNotice()
    {
        var failure = new InvalidOperationException("controlled status write failure");
        RestoreBackupProbe.StatusFailure = failure;
        RestoreBackupProbe.ConfirmResult = true;
        var error = InvokeRestore();
        Assert.NotNull(error);
        Assert.Contains("状态", error.Message);
        Assert.Same(failure, error.InnerException);
        Assert.Null(RestoreBackupProbe.Result);
        using var pkg = new ExcelPackage(new FileInfo(workbook));
        Assert.Equal("newer", pkg.Workbook.Worksheets["Sheet1"].Cells[5, 3].Text);
    }

    [Fact]
    public void SameActivityWithMissingSecondTableIsNotMarkedEvenIfOneWasSaved()
    {
        var typePath = Path.Combine(live, "Type.xlsx");
        CreateWorkbook(typePath, "type-live");
        var before = File.ReadAllBytes(typePath);
        var both = new ActivityDataBackupTool.Activity(5, "both", "both", new() {
            ["Type.xlsx"] = ("11010001", "11010001"),
            ["Icon.xlsx"] = ("11010001", "11010001")
        });
        RestoreBackupProbe.ConfirmResult = true;
        Assert.Null(InvokeRestore(new() { both }));
        Assert.Null(RestoreBackupProbe.Status);
        Assert.Equal(before, File.ReadAllBytes(typePath));
        using var pkg = new ExcelPackage(new FileInfo(workbook));
        Assert.Equal("newer", pkg.Workbook.Worksheets["Sheet1"].Cells[5, 3].Text);
    }

    [Fact]
    public void FriendlySaveFailureDoesNotMarkFailedFileButOtherFileRemainsRestored()
    {
        var typePath = Path.Combine(live, "Type.xlsx");
        CreateWorkbook(typePath, "type-live");
        CreateWorkbook(Path.Combine(backup, "Type_backup_2026-2-2.xlsx"), "type-backup");
        var type = new ActivityDataBackupTool.Activity(5, "type", "type", new() { ["Type.xlsx"] = ("11010001", "11010001") });
        var icon = new ActivityDataBackupTool.Activity(6, "icon", "icon", new() { ["Icon.xlsx"] = ("11010001", "11010001") });
        RestoreBackupProbe.ConfirmResult = true;
        RestoreBackupProbe.FailSave = true;
        Assert.Null(InvokeRestore(new() { type, icon }));
        Assert.Equal(new[] { "type" }, RestoreBackupProbe.StatusActivityIds);
        Assert.Contains("[Icon.xlsx] 保存失败", RestoreBackupProbe.Result);
        Assert.Contains("还原结果", RestoreBackupProbe.Result);
        ConfirmNoWrites();
        using var pkg = new ExcelPackage(new FileInfo(typePath));
        Assert.Equal("type-backup", pkg.Workbook.Worksheets["Sheet1"].Cells[5, 3].Text);
    }

    [Fact]
    public void FileFailureAndStatusFailureBothRemainObservable()
    {
        var typePath = Path.Combine(live, "Type.xlsx");
        CreateWorkbook(typePath, "type-live");
        CreateWorkbook(Path.Combine(backup, "Type_backup_2026-2-2.xlsx"), "type-backup");
        var type = new ActivityDataBackupTool.Activity(5, "type", "type", new() { ["Type.xlsx"] = ("11010001", "11010001") });
        var icon = new ActivityDataBackupTool.Activity(6, "icon", "icon", new() { ["Icon.xlsx"] = ("11010001", "11010001") });
        var statusFailure = new InvalidOperationException("controlled status failure");
        RestoreBackupProbe.StatusFailure = statusFailure;
        RestoreBackupProbe.ConfirmResult = true;
        Exception? error;
        using (var locked = new FileStream(newer, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            error = InvokeRestore(new() { type, icon });
        var aggregate = Assert.IsType<AggregateException>(error);
        Assert.Equal(2, aggregate.InnerExceptions.Count);
        Assert.Same(statusFailure, aggregate.InnerExceptions[1]);
        Assert.Null(RestoreBackupProbe.Result);
        ConfirmNoWrites();
        using var pkg = new ExcelPackage(new FileInfo(typePath));
        Assert.Equal("type-backup", pkg.Workbook.Worksheets["Sheet1"].Cells[5, 3].Text);
    }

    [Fact]
    public void ItemActivityIsNotMarkedWhenExistingTypePlanOmittedItsRange()
    {
        var typePath = Path.Combine(live, "Type.xlsx");
        var itemPath = Path.Combine(live, "Item.xlsx");
        CreateWorkbook(typePath, "type-live");
        CreateWorkbook(itemPath, "item-live");
        CreateWorkbook(Path.Combine(backup, "Type_backup_2026-2-2.xlsx"), "type-backup");
        CreateWorkbook(Path.Combine(backup, "Item_backup_2026-2-2.xlsx"), "item-backup");
        var type = new ActivityDataBackupTool.Activity(5, "type", "type", new() { ["Type.xlsx"] = ("11010001", "11010001") });
        var item = new ActivityDataBackupTool.Activity(6, "item", "item", new() { ["Item.xlsx"] = ("11010001", "11010001") });
        RestoreBackupProbe.ConfirmResult = true;
        Assert.Null(InvokeRestore(new() { type, item }));
        Assert.Equal(new[] { "type" }, RestoreBackupProbe.StatusActivityIds);
        using var package = new ExcelPackage(new FileInfo(itemPath));
        Assert.Equal("item-backup", package.Workbook.Worksheets["Sheet1"].Cells[5, 3].Text);
    }

    [Fact]
    public void StatusFailureAfterFirstWriteReportsPossiblePartialState()
    {
        var first = new ActivityDataBackupTool.Activity(5, "first", "first", new() { ["Icon.xlsx"] = ("11010001", "11010001") });
        var second = new ActivityDataBackupTool.Activity(6, "second", "second", new() { ["Icon.xlsx"] = ("11010001", "11010001") });
        RestoreBackupProbe.ConfirmResult = true;
        RestoreBackupProbe.StatusFailure = new InvalidOperationException("controlled second status failure");
        var error = InvokeRestore(new() { first, second });
        Assert.NotNull(error);
        Assert.Contains("状态", error.Message);
        Assert.Contains("部分写回", error.Message);
        Assert.Equal(new[] { "first", "second" }, RestoreBackupProbe.StatusActivityIds);
        Assert.Equal(new[] { "first" }, RestoreBackupProbe.StatusWrittenIds);
        Assert.Null(RestoreBackupProbe.Result);
    }

    [Fact]
    public void NewestMissFallsBackToOlderBackupAndMarksActivity()
    {
        using (var package = new ExcelPackage(new FileInfo(newer)))
        {
            package.Workbook.Worksheets["Sheet1"].Cells[5, 2].Value = "other";
            package.Save();
        }
        File.SetLastWriteTimeUtc(newer, DateTime.UtcNow.AddMinutes(-1));
        RestoreBackupProbe.ConfirmResult = true;
        Assert.Null(InvokeRestore());
        Assert.Equal(new[] { "1101" }, RestoreBackupProbe.StatusActivityIds);
        Assert.Contains("用了较旧的备份", RestoreBackupProbe.Result);
        using var result = new ExcelPackage(new FileInfo(workbook));
        Assert.Equal("older", result.Workbook.Worksheets["Sheet1"].Cells[5, 3].Text);
    }

    [Fact]
    public void EmptyConfiguredRootReportsSettingsWithoutWriting()
    {
        store.Value["ActivityBackupRoot"] = "";
        Assert.Null(InvokeRestore());
        Assert.Contains("还没有配置", RestoreBackupProbe.Message);
        Assert.Null(RestoreBackupProbe.Confirmation);
        Assert.Null(RestoreBackupProbe.Status);
        ConfirmNoWrites();
    }

    [Fact]
    public void DeniedBackupRootIsReportedEvenWhenNoLiveTablesExist()
    {
        File.Delete(workbook);
        RestoreBackupProbe.Attributes = _ => throw new UnauthorizedAccessException("controlled root denial");
        Assert.Null(InvokeRestore());
        Assert.Contains("备份根目录读取失败，未开始还原", RestoreBackupProbe.Message);
        Assert.Null(RestoreBackupProbe.Confirmation);
        Assert.Null(RestoreBackupProbe.Status);
        Assert.Equal(originalOlder, File.ReadAllBytes(older));
        Assert.Equal(originalNewer, File.ReadAllBytes(newer));
    }

    [Fact]
    public void LaterRootFailureAfterOnePlanStillAbortsBeforeAnyConfirmationOrWrite()
    {
        var typePath = Path.Combine(live, "Type.xlsx");
        var typeBackup = Path.Combine(backup, "Type_backup_2026-2-2.xlsx");
        CreateWorkbook(typePath, "type-live");
        CreateWorkbook(typeBackup, "type-backup");
        var typeBytes = File.ReadAllBytes(typePath);
        var backupBytes = File.ReadAllBytes(typeBackup);
        var type = new ActivityDataBackupTool.Activity(5, "type", "type", new() { ["Type.xlsx"] = ("11010001", "11010001") });
        var icon = new ActivityDataBackupTool.Activity(6, "icon", "icon", new() { ["Icon.xlsx"] = ("11010001", "11010001") });
        RestoreBackupProbe.Attributes = path => RestoreBackupProbe.AttributeCalls == 3
            ? throw new IOException("controlled later root failure") : File.GetAttributes(path);
        RestoreBackupProbe.ConfirmResult = true;
        Assert.Null(InvokeRestore(new() { type, icon }));
        Assert.Equal(3, RestoreBackupProbe.AttributeCalls);
        Assert.Contains("备份根目录读取失败，未开始还原", RestoreBackupProbe.Message);
        Assert.Null(RestoreBackupProbe.Confirmation);
        Assert.Null(RestoreBackupProbe.Status);
        Assert.Equal(typeBytes, File.ReadAllBytes(typePath));
        Assert.Equal(backupBytes, File.ReadAllBytes(typeBackup));
        ConfirmNoWrites();
    }

    [Fact]
    public void ParallelFilePlansRecordOnlyTheirOwnCompletedActivities()
    {
        var typePath = Path.Combine(live, "Type.xlsx");
        CreateWorkbook(typePath, "type-live");
        CreateWorkbook(Path.Combine(backup, "Type_backup_2026-2-2.xlsx"), "type-backup");
        var activities = new List<ActivityDataBackupTool.Activity>();
        for (var i = 0; i < 11; i++)
        {
            activities.Add(new ActivityDataBackupTool.Activity(10+i, $"type-{i}", "type", new() { ["Type.xlsx"] = ("11010001", "11010001") }));
            activities.Add(new ActivityDataBackupTool.Activity(30+i, $"icon-{i}", "icon", new() { ["Icon.xlsx"] = ("11010001", "11010001") }));
        }
        RestoreBackupProbe.ConfirmResult = true;
        Assert.Null(InvokeRestore(activities));
        Assert.Equal(activities.Select(a => a.Id), RestoreBackupProbe.StatusActivityIds);
        using var typePackage = new ExcelPackage(new FileInfo(typePath));
        using var iconPackage = new ExcelPackage(new FileInfo(workbook));
        Assert.Equal("type-backup", typePackage.Workbook.Worksheets["Sheet1"].Cells[5, 3].Text);
        Assert.Equal("newer", iconPackage.Workbook.Worksheets["Sheet1"].Cells[5, 3].Text);
    }

    public void Dispose()
    {
        RestoreBackupProbe.Reset();
        AppServices.Init(oldApp, oldStore, oldConfig);
        Directory.Delete(root, true);
    }
}
