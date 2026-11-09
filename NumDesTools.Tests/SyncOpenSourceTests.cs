using System.Reflection;
using System.Runtime.ExceptionServices;
using NumDesTools.ConflictResolver;
using NumDesTools.Sync;
using OfficeOpenXml;
using Xunit.Abstractions;

namespace NumDesTools.Tests;

/// <summary>Real Windows sharing on disposable XLSX files; never starts Excel/COM/UI.</summary>
public sealed class SyncOpenSourceTests : IDisposable
{
    private readonly string _root = Path.Combine(
        TestEnvironment.Root,
        "SyncOpenSource-" + Guid.NewGuid().ToString("N")
    );
    private readonly ITestOutputHelper _output;

    public SyncOpenSourceTests(ITestOutputHelper output)
    {
        Assert.True(OperatingSystem.IsWindows(), "This regression requires Windows file sharing.");
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
        _output = output;
    }

    [Fact]
    public void AutoSync_ReadsSavedSourceWhileExcelStyleReadWriteHandleIsOpen()
    {
        var source = Workbook("source.xlsx", "saved-source");
        var target = Workbook("target.xlsx", "old-target");
        var sourceBytes = File.ReadAllBytes(source);
        var previewed = false;

        // Excel's existing handle permits readers, but our new reader must also share its writer.
        using (var excelHandle = OpenExcelStyle(source))
        {
            var strictFailure = Assert.Throws<IOException>(() =>
                FileVersionSnapshot.Capture(source)
            );
            Assert.Equal(32, strictFailure.HResult & 0xFFFF); // ERROR_SHARING_VIOLATION
            using (var reader = OpenSharedSource(source))
            {
                Assert.True(reader.CanRead);
                Assert.False(reader.CanWrite);
                Assert.Equal(sourceBytes.Length, reader.Length);
            }

            InvokeAutoSync(
                source,
                target,
                false,
                _ =>
                {
                    previewed = true;
                    return true;
                }
            );
        }

        Assert.True(previewed);
        Assert.Equal("saved-source", Cell(target, 3));
        Assert.Equal(sourceBytes, File.ReadAllBytes(source));
    }

    [Fact]
    public void AutoSync_SourceChangesBeforeConfirmation_RejectsWithoutShowingStalePreview()
    {
        var source = Workbook("source.xlsx", "saved-source");
        var target = Workbook("target.xlsx", "old-target", extraColumn: true);
        var changedBytes = File.ReadAllBytes(Workbook("changed.xlsx", "changed-source"));
        var targetBytes = File.ReadAllBytes(target);
        var notified = false;
        var previewed = false;
        using var excelHandle = OpenExcelStyle(source);

        var error = Assert.Throws<InvalidOperationException>(() =>
            InvokeAutoSync(
                source,
                target,
                false,
                _ =>
                {
                    previewed = true;
                    return true;
                },
                _ =>
                {
                    // The existing b-only-column notice runs after packages load, before preview.
                    notified = true;
                    Rewrite(excelHandle, changedBytes);
                }
            )
        );

        Assert.True(notified);
        Assert.Contains("来源文件已改变", error.Message);
        Assert.Equal(targetBytes, File.ReadAllBytes(target));
        Assert.False(previewed);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AutoSync_UnsavedSourceEditsStayInMemory_PreviewExplainsSavedDiskContract(
        bool reverse
    )
    {
        var source = Workbook("source.xlsx", "saved-source", extraColumn: reverse);
        var target = Workbook("target.xlsx", "old-target");
        var sourceBytes = File.ReadAllBytes(source);
        var previewed = false;
        using (var excelHandle = OpenExcelStyle(source))
        using (var stream = OpenSharedSource(source))
        using (var unsavedEditor = new ExcelPackage(stream))
        {
            // Stand in for dirty host memory, without Excel/COM: deliberately never save it.
            unsavedEditor.Workbook.Worksheets[0].Cells[5, reverse ? 4 : 3].Value = "UNSAVED";
            InvokeAutoSync(
                source,
                target,
                reverse,
                text =>
                {
                    previewed = true;
                    Assert.Contains("已保存到磁盘", text);
                    Assert.Contains("未保存", text);
                    Assert.Contains("取消", text);
                    return true;
                }
            );
            Assert.Equal(
                "UNSAVED",
                unsavedEditor.Workbook.Worksheets[0].Cells[5, reverse ? 4 : 3].Text
            );
        }

        Assert.True(previewed);
        Assert.Equal(reverse ? "saved-extra" : "saved-source", Cell(target, reverse ? 4 : 3));
        Assert.Equal(sourceBytes, File.ReadAllBytes(source));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AutoSync_SourceChangesAfterPreview_RejectsAndPreservesExactTargetBytes(bool reverse)
    {
        var source = Workbook("source.xlsx", "saved-source", extraColumn: reverse);
        var target = Workbook("target.xlsx", "old-target");
        var changedBytes = File.ReadAllBytes(
            Workbook("changed.xlsx", "changed-source", extraColumn: reverse)
        );
        var targetBytes = File.ReadAllBytes(target);
        var previewed = false;
        var notifications = new List<string>();
        using var excelHandle = OpenExcelStyle(source);

        var error = Assert.Throws<InvalidOperationException>(() =>
            InvokeAutoSync(
                source,
                target,
                reverse,
                _ =>
                {
                    previewed = true;
                    Rewrite(excelHandle, changedBytes);
                    return true;
                },
                notifications.Add
            )
        );

        Assert.True(previewed);
        Assert.Contains("来源文件已改变", error.Message);
        Assert.Equal(targetBytes, File.ReadAllBytes(target));
        Assert.DoesNotContain(notifications, n => n.Contains("同步完成"));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AutoSync_ExclusivelyLockedSource_RejectsBeforePreview(bool reverse)
    {
        var source = Workbook("source.xlsx", "saved-source", extraColumn: reverse);
        var target = Workbook("target.xlsx", "old-target");
        var sourceBytes = File.ReadAllBytes(source);
        var targetBytes = File.ReadAllBytes(target);
        var previewed = false;
        using (
            var exclusive = new FileStream(
                source,
                FileMode.Open,
                FileAccess.ReadWrite,
                FileShare.None
            )
        )
        {
            var error = Assert.Throws<IOException>(() =>
                InvokeAutoSync(source, target, reverse, _ => previewed = true)
            );
            Assert.Equal(32, error.HResult & 0xFFFF);
        }
        Assert.False(previewed);
        Assert.Equal(sourceBytes, File.ReadAllBytes(source));
        Assert.Equal(targetBytes, File.ReadAllBytes(target));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AutoSync_SourceBecomesExclusivelyLockedAfterPreview_Rejects(bool reverse)
    {
        var source = Workbook("source.xlsx", "saved-source", extraColumn: reverse);
        var target = Workbook("target.xlsx", "old-target");
        var targetBytes = File.ReadAllBytes(target);
        var acquired = false;
        FileStream? exclusive = null;
        using var excelHandle = OpenExcelStyle(source);
        try
        {
            var error = Assert.Throws<IOException>(() =>
                InvokeAutoSync(
                    source,
                    target,
                    reverse,
                    _ =>
                    {
                        excelHandle.Dispose();
                        exclusive = new FileStream(
                            source,
                            FileMode.Open,
                            FileAccess.ReadWrite,
                            FileShare.None
                        );
                        acquired = true;
                        return true;
                    }
                )
            );
            Assert.True(acquired);
            Assert.Equal(32, error.HResult & 0xFFFF);
            Assert.Equal(targetBytes, File.ReadAllBytes(target));
        }
        finally
        {
            exclusive?.Dispose();
        }
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void AutoSync_TargetHasExcelStyleWriter_StillRejects(bool reverse, bool lockAfterPreview)
    {
        var source = Workbook("source.xlsx", "saved-source", extraColumn: reverse);
        var target = Workbook("target.xlsx", "old-target");
        var targetBytes = File.ReadAllBytes(target);
        var previewed = false;
        FileStream? targetHandle = lockAfterPreview ? null : OpenExcelStyle(target);
        using var excelHandle = OpenExcelStyle(source);
        try
        {
            var error = Assert.Throws<IOException>(() =>
                InvokeAutoSync(
                    source,
                    target,
                    reverse,
                    _ =>
                    {
                        previewed = true;
                        targetHandle = OpenExcelStyle(target);
                        return true;
                    }
                )
            );
            Assert.Equal(32, error.HResult & 0xFFFF);
            Assert.Equal(lockAfterPreview, previewed);
            using var reader = OpenSharedSource(target);
            using var bytes = new MemoryStream();
            reader.CopyTo(bytes);
            Assert.Equal(targetBytes, bytes.ToArray());
        }
        finally
        {
            targetHandle?.Dispose();
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AutoSync_TargetChangesAfterPreview_StillRejects(bool reverse)
    {
        var source = Workbook("source.xlsx", "saved-source", extraColumn: reverse);
        var target = Workbook("target.xlsx", "old-target");
        byte[]? changedBytes = null;
        using var excelHandle = OpenExcelStyle(source);
        var error = Assert.Throws<InvalidOperationException>(() =>
            InvokeAutoSync(
                source,
                target,
                reverse,
                _ =>
                {
                    Workbook("target.xlsx", "external-target");
                    changedBytes = File.ReadAllBytes(target);
                    return true;
                }
            )
        );
        Assert.NotNull(changedBytes);
        Assert.Contains("目标文件已改变", error.Message);
        Assert.Equal(changedBytes, File.ReadAllBytes(target));
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void AutoSync_AtomicTargetReplaceDenied_LeavesOriginalBytes(bool reverse, bool readOnly)
    {
        var source = Workbook("source.xlsx", "saved-source", extraColumn: reverse);
        var target = Workbook("target.xlsx", "old-target");
        var targetBytes = File.ReadAllBytes(target);
        var previewed = false;
        FileStream? denyDelete = null;
        using var excelHandle = OpenExcelStyle(source);
        try
        {
            var error = Assert.Throws<InvalidOperationException>(() =>
                InvokeAutoSync(
                    source,
                    target,
                    reverse,
                    _ =>
                    {
                        previewed = true;
                        if (readOnly)
                            File.SetAttributes(target, FileAttributes.ReadOnly);
                        else
                            // Strict read snapshots still succeed; only atomic publication is denied.
                            denyDelete = new FileStream(
                                target,
                                FileMode.Open,
                                FileAccess.Read,
                                FileShare.Read
                            );
                        return true;
                    }
                )
            );
            Assert.True(previewed);
            Assert.Contains("目标文件未替换", error.Message);
            Assert.NotNull(error.InnerException);
            Assert.True(error.InnerException is IOException or UnauthorizedAccessException);
            Assert.Equal(targetBytes, File.ReadAllBytes(target));
            Assert.Single(Directory.EnumerateFiles(_root, "target.xlsx.*.tmp"));
        }
        finally
        {
            denyDelete?.Dispose();
            File.SetAttributes(target, FileAttributes.Normal);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AutoSync_CancelFromOpenSource_PreservesBothFiles(bool reverse)
    {
        var source = Workbook("source.xlsx", "saved-source", extraColumn: reverse);
        var target = Workbook("target.xlsx", "old-target");
        var sourceBytes = File.ReadAllBytes(source);
        var targetBytes = File.ReadAllBytes(target);
        var previewed = false;
        using (var excelHandle = OpenExcelStyle(source))
            InvokeAutoSync(
                source,
                target,
                reverse,
                _ =>
                {
                    previewed = true;
                    return false;
                }
            );
        Assert.True(previewed);
        Assert.Equal(sourceBytes, File.ReadAllBytes(source));
        Assert.Equal(targetBytes, File.ReadAllBytes(target));
        Assert.Empty(Directory.EnumerateFiles(_root, "*.tmp"));
    }

    [Fact]
    public void AutoSync_OpenSourceWithDeleteUpdateAndGroupedInserts_PublishesExpectedRowsAndFormula()
    {
        var source = Path.Combine(_root, "source.xlsx");
        var target = Path.Combine(_root, "target.xlsx");
        using (
            var from = InteractionInsertionTests.Package(
                "1000011",
                "1000012",
                "1000013",
                "2000011",
                "2000012",
                "3000011"
            )
        )
        {
            from.Workbook.Worksheets[0].Cells[5, 1].Value = "删除";
            from.Workbook.Worksheets[0].Cells[8, 3].Value = "updated";
            from.SaveAs(new FileInfo(source));
        }
        using (
            var to = InteractionInsertionTests.Package(
                "1000011",
                "1000019",
                "2000011",
                "2000019",
                "4000011"
            )
        )
        {
            to.Workbook.Worksheets[0].Cells[9, 4].Formula = "B7+B9";
            to.SaveAs(new FileInfo(target));
        }
        var sourceBytes = File.ReadAllBytes(source);
        using (var excelHandle = OpenExcelStyle(source))
            InvokeAutoSync(
                source,
                target,
                false,
                text =>
                {
                    Assert.Contains("更新1 / 新增4 / 删除1", text);
                    return true;
                }
            );

        using var result = new ExcelPackage(new FileInfo(target));
        var sheet = result.Workbook.Worksheets[0];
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
            InteractionInsertionTests.Keys(sheet)
        );
        Assert.Equal("updated", sheet.Cells[8, 3].Text);
        Assert.Equal("B8+B11", sheet.Cells[11, 4].Formula);
        Assert.Equal(sourceBytes, File.ReadAllBytes(source));
    }

    [Fact]
    public void SourceSnapshot_SharedModeDoesNotRelaxDefaultCaptureOrItsRevalidation()
    {
        var source = Workbook("source.xlsx", "saved-source");
        var strict = FileVersionSnapshot.Capture(source);
        using var excelHandle = OpenExcelStyle(source);
        var readOnlySource = FileVersionSnapshot.CaptureReadOnlySource(source);
        readOnlySource.EnsureUnchanged("来源");
        Assert.Equal(readOnlySource, FileVersionSnapshot.CaptureReadOnlySource(source));
        Assert.NotEqual(strict, readOnlySource);
        Assert.Equal(
            32,
            Assert.Throws<IOException>(() => FileVersionSnapshot.Capture(source)).HResult & 0xFFFF
        );
        Assert.Equal(
            32,
            Assert.Throws<IOException>(() => strict.EnsureUnchanged("目标")).HResult & 0xFFFF
        );
    }

    [Fact]
    public void SourceSnapshot_SameLengthAndRestoredTimestampStillRejectsChangedBytes()
    {
        var source = Workbook("source.xlsx", "saved-source");
        var stamp = File.GetLastWriteTimeUtc(source);
        var length = new FileInfo(source).Length;
        using var excelHandle = OpenExcelStyle(source);
        var snapshot = FileVersionSnapshot.CaptureReadOnlySource(source);
        excelHandle.Position = 128;
        var original = excelHandle.ReadByte();
        Assert.NotEqual(-1, original);
        excelHandle.Position = 128;
        excelHandle.WriteByte((byte)(original ^ 1));
        excelHandle.Flush(flushToDisk: true);
        File.SetLastWriteTimeUtc(source, stamp);
        Assert.Equal(length, new FileInfo(source).Length);
        Assert.Equal(stamp, File.GetLastWriteTimeUtc(source));
        var error = Assert.Throws<InvalidOperationException>(() =>
            snapshot.EnsureUnchanged("来源")
        );
        Assert.Contains("来源文件已改变", error.Message);
    }

    [Fact]
    public void SourceSnapshot_AbsentPolicyIsStableAndRejectsLaterCreation()
    {
        var source = Path.Combine(_root, "source.xlsx");
        var snapshot = FileVersionSnapshot.CaptureReadOnlySource(source);
        Assert.False(snapshot.Exists);
        snapshot.EnsureUnchanged("来源");
        Workbook("source.xlsx", "saved-source");
        using var excelHandle = OpenExcelStyle(source);
        Assert.Throws<InvalidOperationException>(() => snapshot.EnsureUnchanged("来源"));
        var strictAbsent = FileVersionSnapshot.Capture(Path.Combine(_root, "absent.xlsx"));
        Assert.Equal(
            FileVersionSnapshot.ExpectAbsent(Path.Combine(_root, "absent.xlsx")),
            strictAbsent
        );
        strictAbsent.EnsureUnchanged("目标");
    }

    [Fact]
    public void AutoSync_ReadOnlySourceNeedsNoWriteAccess()
    {
        var source = Workbook("source.xlsx", "saved-source");
        var target = Workbook("target.xlsx", "old-target");
        File.SetAttributes(source, FileAttributes.ReadOnly);
        try
        {
            using var reader = OpenSharedSource(source);
            FileVersionSnapshot.CaptureReadOnlySource(source).EnsureUnchanged("来源");
            InvokeAutoSync(source, target, false, _ => true);
            Assert.Equal("saved-source", Cell(target, 3));
        }
        finally
        {
            File.SetAttributes(source, FileAttributes.Normal);
        }
    }

    [Fact]
    public void EpplusSource_FileInfoAndExplicitReadOnlySharedStreamBothReadSavedBytes()
    {
        var source = Workbook("source.xlsx", "saved-source");
        using var excelHandle = OpenExcelStyle(source);
        var pathFailure = Record.Exception(() =>
        {
            using var package = new ExcelPackage(new FileInfo(source));
            Assert.Equal("saved-source", package.Workbook.Worksheets[0].Cells[5, 3].Text);
        });
        _output.WriteLine("EPPlus 8.2 FileInfo open: " + (pathFailure?.ToString() ?? "succeeded"));
        Assert.Null(pathFailure);

        using var stream = OpenSharedSource(source);
        using var fromPackage = new ExcelPackage(stream);
        Assert.Equal("saved-source", fromPackage.Workbook.Worksheets[0].Cells[5, 3].Text);
        Assert.False(stream.CanWrite);
    }

    private static void Rewrite(FileStream writer, byte[] bytes)
    {
        writer.Position = 0;
        writer.Write(bytes);
        writer.SetLength(bytes.Length);
        writer.Flush(flushToDisk: true);
    }

    private static FileStream OpenExcelStyle(string path) =>
        new(path, FileMode.Open, FileAccess.ReadWrite, FileShare.Read);

    private static FileStream OpenSharedSource(string path) =>
        new(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);

    private static void InvokeAutoSync(
        string source,
        string target,
        bool reverse,
        Func<string, bool> confirm,
        Action<string>? notify = null
    )
    {
        var method = typeof(XlsxCrossSync).GetMethod(
            "ExecuteAutoSync",
            BindingFlags.Static | BindingFlags.NonPublic
        )!;
        var scope = Activator.CreateInstance(method.GetParameters()[3].ParameterType);
        try
        {
            method.Invoke(null, [source, target, reverse, scope, confirm, notify ?? (_ => { })]);
        }
        catch (TargetInvocationException ex) when (ex.InnerException is not null)
        {
            ExceptionDispatchInfo.Capture(ex.InnerException).Throw();
        }
    }

    private string Workbook(string name, string value, bool extraColumn = false)
    {
        var path = Path.Combine(_root, name);
        using var package = new ExcelPackage();
        var sheet = package.Workbook.Worksheets.Add("data");
        sheet.Cells[2, 1].Value = "#note";
        sheet.Cells[2, 2].Value = "id";
        sheet.Cells[2, 3].Value = "value";
        sheet.Cells[3, 2].Value = "string";
        sheet.Cells[3, 3].Value = "string";
        sheet.Cells[5, 2].Value = "10000101";
        sheet.Cells[5, 3].Value = value;
        if (extraColumn)
        {
            sheet.Cells[2, 4].Value = "extra";
            sheet.Cells[3, 4].Value = "string";
            sheet.Cells[5, 4].Value = "saved-extra";
        }
        package.SaveAs(new FileInfo(path));
        return path;
    }

    private static string Cell(string path, int column)
    {
        using var package = new ExcelPackage(new FileInfo(path));
        return package.Workbook.Worksheets[0].Cells[5, column].Text;
    }

    public void Dispose() => Directory.Delete(_root, recursive: true);
}
