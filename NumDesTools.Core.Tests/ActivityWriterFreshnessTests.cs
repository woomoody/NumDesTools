using System.Runtime.Versioning;
using System.Security.AccessControl;
using System.Security.Cryptography;
using System.Security.Principal;
using System.Text;
using NumDesTools.Scanner;
using OfficeOpenXml;
using Xunit.Abstractions;

namespace NumDesTools.Core.Tests;

/// <summary>Real, owned XLSX files: a warm package must not replace newer saved-disk bytes.</summary>
[Collection(nameof(ActivityWriterFreshnessTests))]
public sealed class ActivityWriterFreshnessTests : IDisposable
{
    private readonly string _root = Path.Combine(
        Path.GetTempPath(),
        nameof(ActivityWriterFreshnessTests),
        Guid.NewGuid().ToString("N")
    );
    private readonly ITestOutputHelper _output;
    private static readonly DateTime FixedTime = new(2020, 1, 2, 3, 4, 5, DateTimeKind.Utc);

    public ActivityWriterFreshnessTests(ITestOutputHelper output)
    {
        _output = output;
        Directory.CreateDirectory(_root);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
    }

    [Fact]
    public void SameMetadataExternalEditBetweenSuccessfulSaves_IsReopenedBeforeCopy()
    {
        var path = Fixture();
        var metrics = new ActivityWriterPerformanceMetrics();
        var lines = new List<string>();
        var edited = false;
        var saves = 0;
        ActivityWriter.Run(
            new() { Operations = [Op(path, "seed", "one"), Op(path, "seed", "two")] },
            metrics,
            package =>
            {
                package.Save();
                PadAndRestoreTime(path);
                saves++;
                using var saved = new ExcelPackage(new FileInfo(path));
                Assert.Equal(5 + saves, saved.Workbook.Worksheets[0].Dimension.End.Row);
            },
            line =>
            {
                lines.Add(line);
                if (edited || !line.Contains("[OK]"))
                    return;
                edited = true;
                var before = (File.GetLastWriteTimeUtc(path), new FileInfo(path).Length);
                var beforeHash = Hash(path);
                ExternalEdit(path);
                Assert.Equal(before, (File.GetLastWriteTimeUtc(path), new FileInfo(path).Length));
                Assert.NotEqual(beforeHash, Hash(path));
                _output.WriteLine(
                    $"equal_metadata={before}; before={beforeHash}; external={Hash(path)}"
                );
            }
        );

        foreach (var line in lines)
            _output.WriteLine(line);
        Assert.True(edited);
        Assert.Equal(2, saves);
        Assert.Equal(2, metrics.Saves);
        Assert.Contains("成功 2，失败 0", lines[^1]);
        Assert.DoesNotContain(lines, line => line.Contains("[FAIL]"));
        using var disk = new ExcelPackage(new FileInfo(path));
        var sheet = disk.Workbook.Worksheets[0];
        Assert.Equal("NEW", sheet.Cells[5, 3].Value);
        Assert.Equal("OLD", sheet.Cells[6, 3].Value);
        Assert.Equal("NEW", sheet.Cells[7, 3].Value);
        Assert.Equal("external-unrelated", disk.Workbook.Worksheets[1].Cells[1, 1].Value);
        Assert.Equal(
            new[] { "seed", "one", "two" },
            Enumerable.Range(5, 3).Select(r => sheet.Cells[r, 2].Value)
        );
        Assert.Equal(2, metrics.PackageOpens);
    }

    [Fact]
    public void SameMetadataExternalEditDuringOperation_RefusesSaveAndResetsToDisk()
    {
        var path = Fixture();
        var second = Op(path, "one", "two");
        second.Overrides["missing-field"] = "warn-before-save";
        var lines = new List<string>();
        var metrics = new ActivityWriterPerformanceMetrics();
        byte[]? externallySaved = null;
        var saveCalls = 0;
        ActivityWriter.Run(
            new() { Operations = [Op(path, "seed", "one"), second, Op(path, "seed", "three")] },
            metrics,
            package =>
            {
                saveCalls++;
                package.Save();
                PadAndRestoreTime(path);
            },
            line =>
            {
                lines.Add(line);
                if (line.Contains("[WARN]"))
                {
                    ExternalEdit(path);
                    externallySaved = File.ReadAllBytes(path);
                }
                if (line.Contains("[FAIL]"))
                    Assert.Equal(externallySaved, File.ReadAllBytes(path));
            }
        );

        foreach (var line in lines)
            _output.WriteLine(line);
        Assert.NotNull(externallySaved);
        Assert.Single(lines, line => line.Contains("[FAIL]") && line.Contains("refId=one"));
        Assert.Contains("成功 2，失败 1", lines[^1]);
        Assert.Equal(2, saveCalls);
        Assert.Equal(2, metrics.Saves);
        using var disk = new ExcelPackage(new FileInfo(path));
        var sheet = disk.Workbook.Worksheets[0];
        Assert.Equal(
            new[] { "seed", "one", "three" },
            Enumerable.Range(5, 3).Select(r => sheet.Cells[r, 2].Value)
        );
        Assert.Equal("NEW", sheet.Cells[5, 3].Value);
        Assert.Equal("NEW", sheet.Cells[7, 3].Value);
        Assert.Equal("external-unrelated", disk.Workbook.Worksheets[1].Cells[1, 1].Value);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    [SupportedOSPlatform("windows")]
    public void WarmDuplicateCheck_WhenReadBecomesUnavailable_FailsThenReopensAfterRecovery(
        bool denyRead
    )
    {
        var path = Fixture();
        var lines = new List<string>();
        var metrics = new ActivityWriterPerformanceMetrics();
        byte[]? lastSaved = null;
        FileStream? exclusive = null;
        FileSecurity? originalAcl = null;
        var file = new FileInfo(path);
        void Release()
        {
            exclusive?.Dispose();
            exclusive = null;
            if (originalAcl != null)
            {
                var restored = new FileSecurity();
                restored.SetSecurityDescriptorSddlForm(
                    originalAcl.GetSecurityDescriptorSddlForm(AccessControlSections.Access),
                    AccessControlSections.Access
                );
                file.SetAccessControl(restored);
                originalAcl = null;
            }
        }
        try
        {
            ActivityWriter.Run(
                new()
                {
                    Operations =
                    [
                        Op(path, "seed", "one"),
                        Op(path, "seed", "one"),
                        Op(path, "seed", "one"),
                    ],
                },
                metrics,
                package => package.Save(),
                line =>
                {
                    lines.Add(line);
                    if (line.Contains("[OK]"))
                    {
                        lastSaved = File.ReadAllBytes(path);
                        if (denyRead)
                        {
                            originalAcl = file.GetAccessControl();
                            var denied = file.GetAccessControl();
                            using var identity = WindowsIdentity.GetCurrent();
                            denied.AddAccessRule(
                                new FileSystemAccessRule(
                                    identity.User!,
                                    FileSystemRights.ReadData,
                                    AccessControlType.Deny
                                )
                            );
                            file.SetAccessControl(denied);
                            Assert.Throws<UnauthorizedAccessException>(() =>
                                File.OpenRead(path).Dispose()
                            );
                        }
                        else
                            exclusive = new FileStream(
                                path,
                                FileMode.Open,
                                FileAccess.ReadWrite,
                                FileShare.None
                            );
                        // The actual per-operation path constructor also refuses this boundary.
                        Assert.ThrowsAny<Exception>(() =>
                            new ExcelPackage(new FileInfo(path)).Dispose()
                        );
                    }
                    if (line.Contains("[FAIL]"))
                        Release();
                }
            );
        }
        finally
        {
            Release();
        }

        foreach (var line in lines)
            _output.WriteLine(line);
        Assert.Single(lines, line => line.Contains("[FAIL]"));
        Assert.Single(lines, line => line.Contains("[SKIP]"));
        Assert.Contains("成功 2，失败 1", lines[^1]);
        Assert.Equal(1, metrics.Saves);
        Assert.Equal(2, metrics.PackageOpens);
        Assert.Equal(lastSaved, File.ReadAllBytes(path));
    }

    [Fact]
    public void WarmRead_PreservesEpplusExistingWriterSharingBoundary()
    {
        var path = Fixture();
        var lines = new List<string>();
        FileStream? writer = null;
        try
        {
            ActivityWriter.Run(
                new() { Operations = [Op(path, "seed", "one"), Op(path, "seed", "one")] },
                new(),
                package => package.Save(),
                line =>
                {
                    lines.Add(line);
                    if (!line.Contains("[OK]"))
                        return;
                    writer = new FileStream(
                        path,
                        FileMode.Open,
                        FileAccess.ReadWrite,
                        FileShare.Read
                    );
                    using var legacyReader = new ExcelPackage(new FileInfo(path));
                    Assert.Equal("one", legacyReader.Workbook.Worksheets[0].Cells[6, 2].Value);
                }
            );
        }
        finally
        {
            writer?.Dispose();
        }
        Assert.Single(lines, line => line.Contains("[SKIP]"));
        Assert.DoesNotContain(lines, line => line.Contains("[FAIL]"));
        Assert.Contains("成功 2，失败 0", lines[^1]);
    }

    [Fact]
    public void EqualMetadataExternalEdit_MatchesFrozenReopenOracleCellsTypesOrderAndLogs()
    {
        var candidatePath = Fixture();
        var oraclePath = Path.Combine(_root, "oracle.xlsx");
        File.Copy(candidatePath, oraclePath);
        WritePlan Plan(string path)
        {
            var second = Op(path, "seed", "two");
            second.Overrides["missing-field"] = "retain-warning";
            return new()
            {
                Operations =
                [
                    Op(path, "seed", "one"),
                    second,
                    Op(path, "one", "three"),
                    Op(path, "absent", "three"),
                ],
            };
        }
        var oracleLines = new List<string>();
        var oracleSaves = 0;
        var originalOutput = Console.Out;
        try
        {
            Console.SetOut(
                new LineWriter(line =>
                {
                    oracleLines.Add(line.Replace(oraclePath, "<workbook>"));
                    if (!line.Contains("[OK]"))
                        return;
                    PadAndRestoreTime(oraclePath);
                    if (++oracleSaves == 1)
                        ExternalEdit(oraclePath);
                })
            );
            ActivityWriterPerformanceOracle.Run(Plan(oraclePath));
        }
        finally
        {
            Console.SetOut(originalOutput);
        }

        var candidateLines = new List<string>();
        var candidateSaves = 0;
        var metrics = new ActivityWriterPerformanceMetrics();
        ActivityWriter.Run(
            Plan(candidatePath),
            metrics,
            package =>
            {
                package.Save();
                PadAndRestoreTime(candidatePath);
                using var persisted = new ExcelPackage(new FileInfo(candidatePath));
                Assert.Equal(
                    5 + ++candidateSaves,
                    persisted.Workbook.Worksheets[0].Dimension.End.Row
                );
            },
            line =>
            {
                candidateLines.Add(line.Replace(candidatePath, "<workbook>"));
                if (line.Contains("[OK]") && candidateSaves == 1)
                    ExternalEdit(candidatePath);
            }
        );
        Assert.Equal(3, oracleSaves);
        Assert.Equal(3, candidateSaves);
        Assert.Equal(3, metrics.Saves);
        Assert.Equal(oracleLines, candidateLines);
        Assert.Contains("成功 4，失败 0", candidateLines[^1]);
        using var oracle = new ExcelPackage(new FileInfo(oraclePath));
        using var candidate = new ExcelPackage(new FileInfo(candidatePath));
        Assert.Equal(oracle.Workbook.Worksheets.Count, candidate.Workbook.Worksheets.Count);
        foreach (var expected in oracle.Workbook.Worksheets)
        {
            var actual = candidate.Workbook.Worksheets[expected.Name];
            Assert.Equal(expected.Dimension.Address, actual.Dimension.Address);
            for (var row = 1; row <= expected.Dimension.End.Row; row++)
            for (var column = 1; column <= expected.Dimension.End.Column; column++)
            {
                Assert.Equal(expected.Cells[row, column].Value, actual.Cells[row, column].Value);
                Assert.Equal(
                    expected.Cells[row, column].Value?.GetType(),
                    actual.Cells[row, column].Value?.GetType()
                );
                Assert.Equal(
                    expected.Cells[row, column].Formula,
                    actual.Cells[row, column].Formula
                );
                Assert.Equal(
                    expected.Cells[row, column].StyleID,
                    actual.Cells[row, column].StyleID
                );
            }
        }
        foreach (var line in candidateLines)
            _output.WriteLine(line);
    }

    private sealed class LineWriter(Action<string> writeLine) : TextWriter
    {
        public override Encoding Encoding => Encoding.UTF8;

        public override void WriteLine(string? value) => writeLine(value ?? "");
    }

    private string Fixture()
    {
        var path = Path.Combine(_root, "writer.xlsx");
        using var package = new ExcelPackage();
        var sheet = package.Workbook.Worksheets.Add("c_data");
        sheet.Cells[1, 1].Value = "#";
        sheet.Cells[2, 2].Value = "id";
        sheet.Cells[2, 3].Value = "value";
        sheet.Cells[5, 2].Value = "seed";
        sheet.Cells[5, 3].Value = "OLD";
        package.Workbook.Worksheets.Add("#unrelated").Cells[1, 1].Value = "original-unrelated";
        package.SaveAs(new FileInfo(path));
        PadAndRestoreTime(path);
        return path;
    }

    private static WriteOperation Op(string path, string from, string to) =>
        new()
        {
            ExcelFile = path,
            RefId = from,
            NewId = to,
            Overrides = new() { ["id"] = to },
        };

    private static void ExternalEdit(string path)
    {
        using (var external = new ExcelPackage(new FileInfo(path)))
        {
            external.Workbook.Worksheets[0].Cells[5, 3].Value = "NEW";
            external.Workbook.Worksheets[1].Cells[1, 1].Value = "external-unrelated";
            external.Save();
        }
        PadAndRestoreTime(path);
    }

    private static void PadAndRestoreTime(string path)
    {
        using (var stream = new FileStream(path, FileMode.Open, FileAccess.Write, FileShare.Read))
        {
            Assert.True(stream.Length < 65_536);
            stream.SetLength(65_536);
        }
        File.SetLastWriteTimeUtc(path, FixedTime);
    }

    private static string Hash(string path)
    {
        using var stream = File.OpenRead(path);
        return Convert.ToHexString(SHA256.HashData(stream));
    }

    public void Dispose() => Directory.Delete(_root, true);
}

[CollectionDefinition(nameof(ActivityWriterFreshnessTests), DisableParallelization = true)]
public sealed class ActivityWriterFreshnessCollection { }
