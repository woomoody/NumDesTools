using System.Diagnostics;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.AccessControl;
using System.Security.Principal;
using Newtonsoft.Json;
using NumDesTools.Scanner;
using OfficeOpenXml;
using Xunit;

namespace NumDesTools.Tests;

[Collection("ActivityWriterRace")]
public sealed class ActivityWriterRaceTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "activity-race-" + Guid.NewGuid().ToString("N"));
    private readonly string _path;
    private readonly string _external;
    private readonly string _plan;

    public ActivityWriterRaceTests()
    {
        Directory.CreateDirectory(_root);
        _path = Path.Combine(_root, "target.xlsx");
        _external = Path.Combine(_root, "external.xlsx");
        _plan = Path.Combine(_root, "plan.json");
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        using (var pkg = new ExcelPackage())
        {
            var ws = pkg.Workbook.Worksheets.Add("table");
            ws.Cells[1, 1].Value = "#";
            ws.Cells[2, 2].Value = "id";
            ws.Cells[2, 3].Value = "value";
            ws.Cells[5, 2].Value = "seed";
            ws.Cells[5, 3].Value = "original";
            pkg.SaveAs(new FileInfo(_path));
        }
        File.Copy(_path, _external);
        using (var pkg = new ExcelPackage(new FileInfo(_external)))
        {
            pkg.Workbook.Worksheets[0].Cells[5, 3].Value = "external";
            pkg.Save();
        }
        File.WriteAllText(_plan, JsonConvert.SerializeObject(new WritePlan
        {
            Operations = [new WriteOperation { ExcelFile = _path, RefId = "seed", NewId = "new", Overrides = new() { ["id"] = "new" } }],
        }));
    }

    [Theory]
    [InlineData("AfterPackageOpen")]
    [InlineData("AfterStage")]
    // The transaction-held boundary has a separate real-writer test in ActivityWriterTxSafetyTests.
    public async Task Dispatch_ExternalProcessEditAtBoundary_RefusesAndPreservesExternalBytes(string boundary)
    {
        byte[]? externalBytes = null;
        var hits = 0;
        ActivityWriter.TestBoundary = (point, path) =>
        {
            if (point != boundary) return;
            hits++;
            ReplaceFromOtherProcess(_external, path);
            externalBytes = File.ReadAllBytes(path);
        };
        try
        {
            var exit = await Dispatch(_plan);
            Assert.Equal(1, hits);
            Assert.NotNull(externalBytes);
            var bytes = File.ReadAllBytes(_path);
            using var disk = new ExcelPackage(new FileInfo(_path));
            var actualValue = disk.Workbook.Worksheets[0].Cells[5, 3].Value;
            Assert.True(exit != 0, $"exit={exit}; value={actualValue}; externalBytesPreserved={bytes.SequenceEqual(externalBytes!)}");
            Assert.Equal(externalBytes, bytes);
            Assert.Equal("external", actualValue);
        }
        finally { ActivityWriter.TestBoundary = null; }
    }

    [Theory]
    [InlineData("AfterStage", "overwrite")]
    [InlineData("AfterStage", "truncate")]
    [InlineData("AfterVersionCheck", "overwrite")]
    [InlineData("AfterVersionCheck", "truncate")]
    [InlineData("AfterVersionCheck", "replace")]
    public async Task Dispatch_ForeignSiblingInterference_IsNotPublishedOrDestroyed(string boundary, string action)
    {
        var foreignSource = Path.Combine(_root, "foreign-for-stage.xlsx");
        File.Copy(_external, foreignSource);
        var foreignBytes = action == "truncate" ? new byte[] { 0x54, 0x41, 0x4d, 0x50 } : File.ReadAllBytes(foreignSource);
        string sibling = _path + ".foreign.xlsx";
        bool attackerCompleted = false;
        ActivityWriter.TestBoundary = (point, _) =>
        {
            if (point != boundary) return;
            // The old disk stage no longer exists. Verify a real external actor's
            // stage-named sibling cannot be published or cleaned up as our own.
            Assert.Empty(Directory.GetFiles(_root, Path.GetFileName(_path) + ".*.xlsx"));
            File.WriteAllBytes(sibling, [0x00]);
            if (action == "replace") ReplaceStageInOtherProcess(foreignSource, sibling);
            else if (action == "overwrite") ReplaceFromOtherProcess(foreignSource, sibling);
            else TruncateStageInOtherProcess(sibling);
            Assert.Equal(foreignBytes, File.ReadAllBytes(sibling));
            attackerCompleted = true;
        };
        var exit = await Dispatch(_plan);
        Assert.True(attackerCompleted, "independent tampering did not complete");
        Assert.Equal(0, exit);
        Assert.True(File.Exists(sibling), "foreign sibling was removed");
        Assert.Equal(foreignBytes, File.ReadAllBytes(sibling));
        using var disk = new ExcelPackage(new FileInfo(_path));
        Assert.Equal("original", disk.Workbook.Worksheets[0].Cells[5, 3].Value);
        Assert.Equal("new", disk.Workbook.Worksheets[0].Cells[6, 2].Value);
    }

    private static void TruncateStageInOtherProcess(string target)
    {
        var info = new ProcessStartInfo(Path.Combine(Environment.SystemDirectory, "WindowsPowerShell", "v1.0", "powershell.exe"))
        {
            UseShellExecute = false, RedirectStandardOutput = true, RedirectStandardError = true, CreateNoWindow = true,
        };
        info.ArgumentList.Add("-NoProfile");
        info.ArgumentList.Add("-NonInteractive");
        info.ArgumentList.Add("-Command");
        info.ArgumentList.Add("$ErrorActionPreference='Stop'; [IO.File]::WriteAllBytes($env:AW_TARGET, [byte[]](0x54,0x41,0x4d,0x50))");
        info.Environment["AW_TARGET"] = target;
        using var process = Process.Start(info)!;
        try
        {
            Assert.True(process.WaitForExit(10000), "independent truncate timed out");
            var stdout = process.StandardOutput.ReadToEnd();
            var stderr = process.StandardError.ReadToEnd();
            Assert.True(process.ExitCode == 0, $"independent truncate failed: {stdout} {stderr}");
        }
        finally { if (!process.HasExited) { process.Kill(true); process.WaitForExit(10000); } }
    }

    [Fact]
    public void ScratchProbe_GuardedStageSupportsEpplusStream()
    {
        var stage = Path.Combine(_root, "guarded.xlsx");
        using var guard = new FileStream(stage, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None);
        using var package = new ExcelPackage(new FileInfo(_path));
        package.SaveAs(guard);
        Assert.True(guard.CanRead);
        guard.Position = 0;
        using var zip = new System.IO.Compression.ZipArchive(guard, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true);
        Assert.NotNull(zip.GetEntry("xl/styles.xml"));
    }

    [Fact]
    public async Task Dispatch_RolledBackTransaction_DoesNotDeleteForeignSibling()
    {
        var original = File.ReadAllBytes(_path);
        var foreignSource = Path.Combine(_root, "foreign-stage.xlsx");
        File.Copy(_external, foreignSource);
        var foreignBytes = File.ReadAllBytes(foreignSource);
        string sibling = _path + ".foreign.xlsx";
        var replacementCompleted = false;
        ActivityWriter.TestBoundary = (point, _) =>
        {
            if (point != "TxAfterPartialWrite") return;
            Assert.True(ActivityWriterPerformancePersistence.TestPartialWriteDiffers);
            File.WriteAllBytes(sibling, [0x00]);
            ReplaceStageInOtherProcess(foreignSource, sibling);
            Assert.Equal(foreignBytes, File.ReadAllBytes(sibling));
            replacementCompleted = true;
            throw new IOException("stop after foreign sibling replacement and partial transaction write");
        };
        var exit = await Dispatch(_plan);
        Assert.NotEqual(0, exit);
        Assert.True(replacementCompleted, "independent replacement did not complete");
        Assert.Equal(original, File.ReadAllBytes(_path));
        Assert.True(File.Exists(sibling), "rollback deleted the other process's sibling");
        Assert.Equal(foreignBytes, File.ReadAllBytes(sibling));
        ActivityWriter.TestBoundary = null;
        Assert.Equal(0, await Dispatch(_plan));
        Assert.Equal(foreignBytes, File.ReadAllBytes(sibling));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Dispatch_TargetMissingOrForeignBeforeTransaction_PreservesEvidence(bool foreignTarget)
    {
        var original = File.ReadAllBytes(_path);
        var foreign = File.ReadAllBytes(_external);
        var backup = Path.Combine(_root, "original-evidence.xlsx");
        bool moved = false;
        FileStream? foreignLock = null;
        ActivityWriter.TestBoundary = (point, _) =>
        {
            if (point != "AfterStage") return;
            File.Move(_path, backup);
            if (foreignTarget)
            {
                File.Copy(_external, _path);
                foreignLock = new FileStream(_path, FileMode.Open, FileAccess.ReadWrite, FileShare.Read);
            }
            moved = true;
        };
        int exit;
        try { exit = await Dispatch(_plan); }
        finally { foreignLock?.Dispose(); }
        Assert.NotEqual(0, exit);
        Assert.True(moved);
        Assert.Equal(original, File.ReadAllBytes(backup));
        if (foreignTarget) Assert.Equal(foreign, File.ReadAllBytes(_path));
        else Assert.False(File.Exists(_path));
        Assert.Empty(Directory.GetFiles(_root, Path.GetFileName(_path) + ".*.xlsx"));
    }

    // The four ReplaceFileW partial-state cases are preserved verbatim in
    // C:/Users/cent/Documents/NumDesOutput/analysis/scanner-txf-regression-20261127/legacy-evidence/ActivityWriterRaceTests.before-txf-migration.cs.txt.
    // Their replacement exercises real TxF commit/rollback followed by simulated
    // lost outcomes in ActivityWriterTxSafetyTests.RealTransactionOutcome_ThenSimulatedLostResult_StopsAndWarns.
    // This does not claim to reproduce actual OS commit/rollback failure.

    [Fact]
    public async Task Dispatch_ReadOnlyTargetLock_RefusesAndCanRecover()
    {
        var original = File.ReadAllBytes(_path);
        FileStream? held = null;
        ActivityWriter.TestBoundary = (point, _) =>
        {
            if (point == "AfterStage") held = new FileStream(_path, FileMode.Open, FileAccess.Read, FileShare.Read);
        };
        try { Assert.NotEqual(0, await Dispatch(_plan)); }
        finally { held?.Dispose(); }
        Assert.NotNull(held);
        Assert.Equal(original, File.ReadAllBytes(_path));
        Assert.Empty(Directory.GetFiles(_root, Path.GetFileName(_path) + ".*.xlsx"));
        ActivityWriter.TestBoundary = null;
        Assert.Equal(0, await Dispatch(_plan));
        using var disk = new ExcelPackage(new FileInfo(_path));
        Assert.Equal("new", disk.Workbook.Worksheets[0].Cells[6, 2].Value);
    }

    [Fact]
    public async Task Dispatch_Success_RemovesStage()
    {
        Assert.Equal(0, await Dispatch(_plan));
        Assert.Empty(Directory.GetFiles(_root, Path.GetFileName(_path) + ".*.xlsx"));
        using var disk = new ExcelPackage(new FileInfo(_path));
        Assert.Equal("new", disk.Workbook.Worksheets[0].Cells[6, 2].Value);
    }

    [Fact]
    public async Task Dispatch_Success_ReopensValuesStylesMetadataAclAndAlternateStream()
    {
        using (var pkg = new ExcelPackage(new FileInfo(_path)))
        {
            pkg.Workbook.Properties.Title = "scratch-metadata";
            var sheet = pkg.Workbook.Worksheets[0];
            sheet.Cells[5, 3].Style.Font.Bold = true;
            sheet.Cells[5, 3].Style.Numberformat.Format = "@";
            sheet.Cells[5, 4].Formula = "1+2";
            pkg.Save();
        }
        File.WriteAllText(_path + ":activity-fixture", "scratch-stream");
        var beforeAcl = new FileInfo(_path).GetAccessControl()
            .GetSecurityDescriptorSddlForm(AccessControlSections.Access);
        Assert.Equal(0, await Dispatch(_plan));
        var afterAcl = new FileInfo(_path).GetAccessControl()
            .GetSecurityDescriptorSddlForm(AccessControlSections.Access);
        Assert.Equal("scratch-stream", File.ReadAllText(_path + ":activity-fixture"));
        using var disk = new ExcelPackage(new FileInfo(_path));
        var ws = disk.Workbook.Worksheets[0];
        Assert.Equal("scratch-metadata", disk.Workbook.Properties.Title);
        Assert.Equal("original", Assert.IsType<string>(ws.Cells[5, 3].Value));
        Assert.Equal("new", Assert.IsType<string>(ws.Cells[6, 2].Value));
        Assert.Equal("original", Assert.IsType<string>(ws.Cells[6, 3].Value));
        Assert.True(ws.Cells[5, 3].Style.Font.Bold);
        Assert.True(ws.Cells[6, 3].Style.Font.Bold);
        Assert.Equal("@", ws.Cells[6, 3].Style.Numberformat.Format);
        Assert.Equal("1+2", ws.Cells[5, 4].Formula);
        Assert.True(beforeAcl == afterAcl, $"before={beforeAcl}; after={afterAcl}");
    }

    [Fact]
    public async Task Dispatch_FailedPartialTransaction_RestoresTargetAndCanRecover()
    {
        var original = File.ReadAllBytes(_path);
        bool partial = false;
        ActivityWriter.TestBoundary = (point, _) =>
        {
            if (point != "TxAfterPartialWrite") return;
            partial = ActivityWriterPerformancePersistence.TestPartialWriteDiffers;
            throw new IOException("controlled failure after partial transaction write");
        };
        Assert.NotEqual(0, await Dispatch(_plan));
        Assert.True(partial);
        Assert.Equal(original, File.ReadAllBytes(_path));
        Assert.Empty(Directory.GetFiles(_root, Path.GetFileName(_path) + ".*.xlsx"));
        ActivityWriter.TestBoundary = null;
        Assert.Equal(0, await Dispatch(_plan));
        using var disk = new ExcelPackage(new FileInfo(_path));
        Assert.Equal("new", disk.Workbook.Worksheets[0].Cells[6, 2].Value);
    }

    [Fact]
    public async Task Dispatch_WriterLocksTransactionTarget_RejectsWithoutChangingTarget()
    {
        var original = File.ReadAllBytes(_path);
        FileStream? held = null;
        try
        {
            ActivityWriter.TestBoundary = (point, _) =>
            {
                if (point == "AfterStage") held = new FileStream(_path, FileMode.Open, FileAccess.ReadWrite, FileShare.Read);
            };
            Assert.NotEqual(0, await Dispatch(_plan));
            Assert.NotNull(held);
        }
        finally { held?.Dispose(); }
        Assert.Equal(original, File.ReadAllBytes(_path));
        Assert.Empty(Directory.GetFiles(_root, Path.GetFileName(_path) + ".*.xlsx"));
        ActivityWriter.TestBoundary = null;
        Assert.Equal(0, await Dispatch(_plan));
        using var disk = new ExcelPackage(new FileInfo(_path));
        Assert.Equal("new", disk.Workbook.Worksheets[0].Cells[6, 2].Value);
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern bool CreateHardLinkW(string newName, string existingName, IntPtr security);

    [Fact]
    public async Task Dispatch_ReadDenied_RefusesAndRestoresScratchAcl()
    {
        var before = File.ReadAllBytes(_path);
        var file = new FileInfo(_path);
        var originalAcl = file.GetAccessControl();
        try
        {
            var acl = file.GetAccessControl();
            using var identity = WindowsIdentity.GetCurrent();
            acl.AddAccessRule(new FileSystemAccessRule(identity.User!, FileSystemRights.ReadData, AccessControlType.Deny));
            file.SetAccessControl(acl);
            Assert.Throws<UnauthorizedAccessException>(() => File.OpenRead(_path).Dispose());
            Assert.NotEqual(0, await Dispatch(_plan));
        }
        finally
        {
            var restore = new FileSecurity();
            restore.SetSecurityDescriptorSddlForm(originalAcl.GetSecurityDescriptorSddlForm(AccessControlSections.Access), AccessControlSections.Access);
            file.SetAccessControl(restore);
        }
        Assert.Equal(before, File.ReadAllBytes(_path));
    }

    [Fact]
    public async Task Dispatch_UnavailableFileIdentity_RefusesWithoutChangingTarget()
    {
        var original = File.ReadAllBytes(_path);
        try
        {
            ActivityWriterFileIdentity.TestMetadataUnavailable = true;
            Assert.NotEqual(0, await Dispatch(_plan));
        }
        finally { ActivityWriterFileIdentity.TestMetadataUnavailable = false; }
        Assert.Equal(original, File.ReadAllBytes(_path));
        Assert.Empty(Directory.GetFiles(_root, Path.GetFileName(_path) + ".*.xlsx"));
    }

    [Fact]
    public async Task Dispatch_ExistingHardLinks_RejectsBeforeWritingEitherPath()
    {
        var alias = Path.Combine(_root, "alias.xlsx");
        Assert.True(CreateHardLinkW(alias, _path, IntPtr.Zero));
        var before = File.ReadAllBytes(_path);
        Assert.NotEqual(0, await Dispatch(_plan));
        Assert.Equal(before, File.ReadAllBytes(_path));
        Assert.Equal(before, File.ReadAllBytes(alias));
        Assert.Empty(Directory.GetFiles(_root, Path.GetFileName(_path) + ".*.xlsx"));
    }

    [Fact]
    public async Task Dispatch_HardLinkAddedAfterFinalCheck_MustNotSplitPaths()
    {
        var alias = Path.Combine(_root, "late-alias.xlsx");
        var original = File.ReadAllBytes(_path);
        var control = Path.Combine(_root, "hardlink-control.xlsx");
        Assert.True(CreateHardLinkW(control, _external, IntPtr.Zero));
        File.Delete(control);
        var created = false;
        var attempted = false;
        ActivityWriter.TestBoundary = (point, path) =>
        {
            if (point != "AfterVersionCheck") return;
            var info = new ProcessStartInfo(Path.Combine(Environment.SystemDirectory, "fsutil.exe"))
            {
                UseShellExecute = false, CreateNoWindow = true,
                RedirectStandardOutput = true, RedirectStandardError = true,
            };
            info.ArgumentList.Add("hardlink");
            info.ArgumentList.Add("create");
            info.ArgumentList.Add(alias);
            info.ArgumentList.Add(path);
            using var child = Process.Start(info)!;
            try
            {
                Assert.True(child.WaitForExit(10000), "independent hard-link creation timed out");
                var diagnostic = child.StandardOutput.ReadToEnd() + child.StandardError.ReadToEnd();
                attempted = true;
                created = child.ExitCode == 0;
                if (created) Assert.Equal(original, File.ReadAllBytes(alias));
                else Assert.False(File.Exists(alias), diagnostic);
            }
            finally { if (!child.HasExited) { child.Kill(true); child.WaitForExit(10000); } }
        };
        var exit = await Dispatch(_plan);
        Assert.True(attempted, "independent hard-link creation did not run");
        if (!created)
        {
            Assert.Equal(0, exit);
            using var committed = new ExcelPackage(new FileInfo(_path));
            Assert.Equal("new", committed.Workbook.Worksheets[0].Cells[6, 2].Value);
            return;
        }
        var targetBytes = File.ReadAllBytes(_path);
        var aliasBytes = File.ReadAllBytes(alias);
        Assert.True(exit != 0 || targetBytes.SequenceEqual(aliasBytes),
            $"exit={exit}; targetAliasEqual={targetBytes.SequenceEqual(aliasBytes)}; aliasOriginal={aliasBytes.SequenceEqual(original)}");
        if (exit != 0)
        {
            Assert.Equal(original, targetBytes);
            Assert.Equal(original, aliasBytes);
        }
        else
        {
            using var disk = new ExcelPackage(new FileInfo(alias));
            Assert.Equal("new", disk.Workbook.Worksheets[0].Cells[6, 2].Value);
        }
    }

    [Fact]
    public async Task ConcurrentHardLinkAliases_AreBothRejectedWithoutChangingEitherPath()
    {
        var alias = Path.Combine(_root, "alias.xlsx");
        Assert.True(CreateHardLinkW(alias, _path, IntPtr.Zero), $"CreateHardLinkW failed: {Marshal.GetLastWin32Error()}");
        var before = File.ReadAllBytes(_path);
        var childOp = Op("seed", "child");
        childOp.ExcelFile = alias;
        var childPlan = Path.Combine(_root, "alias-plan.json");
        File.WriteAllText(childPlan, JsonConvert.SerializeObject(new WritePlan { Operations = [childOp] }));
        var info = new ProcessStartInfo("dotnet")
        {
            UseShellExecute = false, CreateNoWindow = true,
            RedirectStandardOutput = true, RedirectStandardError = true, WorkingDirectory = _root,
        };
        info.ArgumentList.Add(typeof(ActivityWriterRaceTests).Assembly.Location);
        info.ArgumentList.Add(childPlan);
        using var child = Process.Start(info)!;
        var parentExit = await Dispatch(_plan);
        Assert.True(child.WaitForExit(20000));
        var output = child.StandardOutput.ReadToEnd() + child.StandardError.ReadToEnd();
        Assert.NotEqual(0, child.ExitCode);
        Assert.Contains("[FAIL]", output);
        Assert.NotEqual(0, parentExit);
        Assert.Equal(before, File.ReadAllBytes(_path));
        Assert.Equal(before, File.ReadAllBytes(alias));
    }

    [Fact]
    public async Task ConcurrentDispatches_MustNotLoseCommittedRows()
    {
        var childPlan = Path.Combine(_root, "child-plan.json");
        File.WriteAllText(childPlan, JsonConvert.SerializeObject(new WritePlan { Operations = [Op("seed", "child")] }));
        var childExit = -1;
        byte[]? beforeChild = null;
        byte[]? afterChild = null;
        ActivityWriter.TestBoundary = (point, _) =>
        {
            if (point != "AfterVersionCheck") return;
            beforeChild = ReadTransactionVisible(_path);
            var info = new ProcessStartInfo("dotnet")
            {
                UseShellExecute = false, CreateNoWindow = true,
                RedirectStandardOutput = true, RedirectStandardError = true,
                WorkingDirectory = _root,
            };
            info.ArgumentList.Add(typeof(ActivityWriterRaceTests).Assembly.Location);
            info.ArgumentList.Add(childPlan);
            using var child = Process.Start(info)!;
            try
            {
                Assert.True(child.WaitForExit(20000), "competing Scanner dispatch timed out");
                var output = child.StandardOutput.ReadToEnd() + child.StandardError.ReadToEnd();
                childExit = child.ExitCode;
                Assert.Contains("[FAIL]", output);
                Assert.DoesNotContain("[OK]", output);
                afterChild = ReadTransactionVisible(_path);
            }
            finally { if (!child.HasExited) { child.Kill(true); child.WaitForExit(10000); } }
        };
        var parentExit = await Dispatch(_plan);
        Assert.NotEqual(0, childExit);
        Assert.NotNull(beforeChild);
        Assert.Equal(beforeChild, afterChild);
        Assert.Equal(0, parentExit);
        using var disk = new ExcelPackage(new FileInfo(_path));
        Assert.Equal("new", disk.Workbook.Worksheets[0].Cells[6, 2].Value);
    }

    [Fact]
    public async Task Dispatch_SuccessSkipAndFailure_PreserveEarlierCommitAndReturnNonzero()
    {
        var operations = new[]
        {
            Op("seed", "one"), Op("one", "two"), Op("absent", "one"),
        };
        operations[1].Overrides["missing"] = "error";
        WritePlan(operations);
        byte[]? afterFirst = null;
        var opens = 0;
        ActivityWriter.TestBoundary = (point, path) =>
        {
            if (point == "AfterPackageOpen" && ++opens == 2)
                afterFirst = File.ReadAllBytes(path);
        };
        var exit = await Dispatch(_plan);
        Assert.NotEqual(0, exit);
        Assert.NotNull(afterFirst);
        Assert.Equal(afterFirst, File.ReadAllBytes(_path));
        using var disk = new ExcelPackage(new FileInfo(_path));
        var ws = disk.Workbook.Worksheets[0];
        Assert.Equal(new[] { "seed", "one" }, Enumerable.Range(5, 2).Select(r => ws.Cells[r, 2].Value));
        Assert.Equal("original", ws.Cells[6, 3].Value);
    }

    [Fact]
    public async Task Dispatch_AfterFirstCommit_ExternalChangeDuringSecondStagePreservesBoth()
    {
        WritePlan(Op("seed", "one"), Op("one", "two"));
        byte[]? externalBytes = null;
        var stages = 0;
        ActivityWriter.TestBoundary = (point, path) =>
        {
            if (point != "AfterStage" || ++stages != 2) return;
            var outside = Path.Combine(_root, "external-after-first.xlsx");
            File.Copy(path, outside);
            using (var pkg = new ExcelPackage(new FileInfo(outside)))
            {
                var sheet = pkg.Workbook.Worksheets[0];
                Assert.Equal("one", sheet.Cells[6, 2].Value);
                sheet.Cells[5, 3].Value = "external-second";
                pkg.Save();
            }
            ReplaceFromOtherProcess(outside, path);
            externalBytes = File.ReadAllBytes(path);
        };
        Assert.NotEqual(0, await Dispatch(_plan));
        Assert.Equal(2, stages);
        Assert.NotNull(externalBytes);
        Assert.Equal(externalBytes, File.ReadAllBytes(_path));
        using var disk = new ExcelPackage(new FileInfo(_path));
        Assert.Equal("external-second", disk.Workbook.Worksheets[0].Cells[5, 3].Value);
        Assert.Equal("one", disk.Workbook.Worksheets[0].Cells[6, 2].Value);
        Assert.Equal(6, disk.Workbook.Worksheets[0].Dimension.End.Row);
    }

    [Fact]
    public async Task Dispatch_ExclusiveLock_FailsWithoutModifyingFile()
    {
        var before = File.ReadAllBytes(_path);
        using (new FileStream(_path, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            Assert.NotEqual(0, await Dispatch(_plan));
        Assert.Equal(before, File.ReadAllBytes(_path));
    }

    [Fact]
    public async Task Dispatch_ExcelLikeWriterHandle_RejectsReplacementWithoutModifyingFile()
    {
        var before = File.ReadAllBytes(_path);
        using (new FileStream(_path, FileMode.Open, FileAccess.ReadWrite, FileShare.Read))
        {
            using (var oracle = new ExcelPackage(new FileInfo(_path)))
                Assert.Equal("seed", oracle.Workbook.Worksheets[0].Cells[5, 2].Value);
            Assert.NotEqual(0, await Dispatch(_plan));
        }
        Assert.Equal(before, File.ReadAllBytes(_path));
        // There is no disk candidate. Releasing the writer must make a safe retry possible.
        Assert.Empty(Directory.GetFiles(_root, Path.GetFileName(_path) + ".*.xlsx"));
        Assert.Equal(0, await Dispatch(_plan));
        using var reopened = new ExcelPackage(new FileInfo(_path));
        Assert.Equal("new", reopened.Workbook.Worksheets[0].Cells[6, 2].Value);
    }

    [Fact]
    public async Task Dispatch_NumericAndStringTypesAndPrecision_ArePreserved()
    {
        var safe = Op("seed", "123456789012345");
        safe.Overrides["id"] = 123456789012345L;
        safe.Overrides["value"] = "0000123";
        WritePlan(safe);
        Assert.Equal(0, await Dispatch(_plan));
        using (var disk = new ExcelPackage(new FileInfo(_path)))
        {
            var sheet = disk.Workbook.Worksheets[0];
            Assert.Equal(123456789012345d, Assert.IsType<double>(sheet.Cells[6, 2].Value));
            Assert.Equal("0000123", Assert.IsType<string>(sheet.Cells[6, 3].Value));
        }
        var before = File.ReadAllBytes(_path);
        var unsafeId = Op("seed", "9007199254740993");
        unsafeId.Overrides["id"] = 9007199254740993L;
        WritePlan(unsafeId);
        Assert.NotEqual(0, await Dispatch(_plan));
        Assert.Equal(before, File.ReadAllBytes(_path));
    }

    [Fact]
    public async Task Dispatch_SuccessThenDuplicateSkip_PreservesRowValuesAndBytes()
    {
        WritePlan(Op("seed", "one"));
        Assert.Equal(0, await Dispatch(_plan));
        using (var disk = new ExcelPackage(new FileInfo(_path)))
        {
            var ws = disk.Workbook.Worksheets[0];
            Assert.Equal("one", Assert.IsType<string>(ws.Cells[6, 2].Value));
            Assert.Equal("original", Assert.IsType<string>(ws.Cells[6, 3].Value));
        }
        var committed = File.ReadAllBytes(_path);
        WritePlan(Op("absent", "one"));
        Assert.Equal(0, await Dispatch(_plan));
        Assert.Equal(committed, File.ReadAllBytes(_path));
    }

    private static byte[] ReadTransactionVisible(string path)
    {
        using var input = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        using var data = new MemoryStream(); input.CopyTo(data); return data.ToArray();
    }

    private WriteOperation Op(string from, string id) => new()
    {
        ExcelFile = _path, RefId = from, NewId = id,
        Overrides = new() { ["id"] = id },
    };

    private void WritePlan(params WriteOperation[] operations) =>
        File.WriteAllText(_plan, JsonConvert.SerializeObject(new WritePlan { Operations = [.. operations] }));

    private static async Task<int> Dispatch(string path)
    {
        var program = typeof(GitUserAuth).Assembly.GetType("NumDesTools.Scanner.Program")!;
        var method = program.GetMethod("Dispatch", BindingFlags.NonPublic | BindingFlags.Static)!;
        return await (Task<int>)method.Invoke(null, [new[] { "--write-activity", path, "--non-interactive" }, false, (Func<bool, bool>)(_ => true)])!;
    }

    private static void ReplaceStageInOtherProcess(string source, string target) =>
        ReplaceFromOtherProcess(source, target, replace: true);

    private static void ReplaceFromOtherProcess(string source, string target, bool replace = false)
    {
        var info = new ProcessStartInfo(Path.Combine(Environment.SystemDirectory, "WindowsPowerShell", "v1.0", "powershell.exe"))
        {
            UseShellExecute = false,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            CreateNoWindow = true,
        };
        info.ArgumentList.Add("-NoProfile");
        info.ArgumentList.Add("-NonInteractive");
        info.ArgumentList.Add("-Command");
        info.ArgumentList.Add(replace
            ? "$ErrorActionPreference='Stop'; [IO.File]::Delete($env:AW_TARGET); [IO.File]::Move($env:AW_SOURCE, $env:AW_TARGET)"
            : "$ErrorActionPreference='Stop'; [IO.File]::Copy($env:AW_SOURCE, $env:AW_TARGET, $true)");
        info.Environment["AW_SOURCE"] = source;
        info.Environment["AW_TARGET"] = target;
        using var process = Process.Start(info)!;
        try
        {
            Assert.True(process.WaitForExit(10000), "independent writer timed out");
            var stdout = process.StandardOutput.ReadToEnd();
            var stderr = process.StandardError.ReadToEnd();
            Assert.True(process.ExitCode == 0, $"independent writer failed: {stdout} {stderr}");
        }
        finally { if (!process.HasExited) { process.Kill(true); process.WaitForExit(10000); } }
    }

    public void Dispose()
    {
        ActivityWriter.TestBoundary = null;
        Directory.Delete(_root, true);
    }
}

[CollectionDefinition("ActivityWriterRace", DisableParallelization = true)]
public sealed class ActivityWriterRaceCollection { }
