using System.Globalization;
using System.IO.Compression;
using System.Reflection;
using System.Text;
using NumDesTools.Scanner;
using OfficeOpenXml;

namespace NumDesTools.Core.Tests;

// Normal comparisons delegate both operations to EqualityComparer<T>.Default;
// one separate test deliberately injects an exception to exercise lock release.
// The barrier widens a Dictionary interleaving without changing key identity or
// hashes. Do not run any other collection concurrently.
[CollectionDefinition(Name, DisableParallelization = true)]
public sealed class ScannerExcelReaderConcurrencyCollection
{
    public const string Name = "Scanner ExcelReader concurrency";
}

[Collection(ScannerExcelReaderConcurrencyCollection.Name)]
public sealed class ScannerExcelReaderConcurrencyTests : IDisposable
{
    private readonly string dir = Path.Combine(
        Path.GetTempPath(),
        "scanner-controlled-" + Guid.NewGuid().ToString("N")
    );
    private readonly string a,
        b;
    private readonly object dictionary;
    private readonly FieldInfo comparerField;
    private readonly object? originalComparer;
    private readonly GateComparer comparer = new();
    private readonly CultureInfo culture = CultureInfo.GetCultureInfo("en-US");
    private readonly CultureInfo originalCulture = CultureInfo.CurrentCulture;
    private readonly List<Task> workers = [];

    public ScannerExcelReaderConcurrencyTests()
    {
        Directory.CreateDirectory(dir);
        a = Path.Combine(dir, "a.xlsx");
        b = Path.Combine(dir, "b.xlsx");
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        using (var p = new ExcelPackage())
        {
            var first = p.Workbook.Worksheets.Add("first");
            first.Cells[1, 1].Value = "#";
            first.Cells[2, 2].Value = "id";
            first.Cells[5, 2].Value = "0";
            first.Cells[2, 3].Value = "amount";
            first.Cells[5, 3].Value = 1234.5;
            first.Cells[5, 3].Style.Numberformat.Format = "0.00";
            var second = p.Workbook.Worksheets.Add("second");
            second.Cells[1, 1].Value = "#";
            second.Cells[2, 2].Value = "id";
            second.Cells[5, 2].Value = "1";
            p.SaveAs(new FileInfo(a));
        }
        ReplaceSharedString(a, "0", "0");
        File.Copy(a, b);
        ExcelReader.ClearCache();
        dictionary = typeof(ExcelReader)
            .GetField("_cache", BindingFlags.Static | BindingFlags.NonPublic)!
            .GetValue(null)!;
        comparerField = dictionary
            .GetType()
            .GetField("_comparer", BindingFlags.Instance | BindingFlags.NonPublic)!;
        originalComparer = comparerField.GetValue(dictionary);
        comparerField.SetValue(dictionary, comparer);
        CultureInfo.CurrentCulture = culture;
    }

    private static void ReplaceSharedString(string path, string before, string after)
    {
        using var zip = ZipFile.Open(path, ZipArchiveMode.Update);
        var entry = zip.GetEntry("xl/sharedStrings.xml")!;
        string xml;
        using (var r = new StreamReader(entry.Open(), Encoding.UTF8))
            xml = r.ReadToEnd();
        Assert.Contains(">" + before + "<", xml);
        xml = xml.Replace(">" + before + "<", ">" + after + "<", StringComparison.Ordinal);
        entry.Delete();
        using var w = new StreamWriter(
            zip.CreateEntry(
                    "xl/sharedStrings.xml",
                    System.IO.Compression.CompressionLevel.NoCompression
                )
                .Open(),
            new UTF8Encoding(false)
        );
        w.Write(xml);
    }

    private sealed class GateComparer : IEqualityComparer<(string Path, string? Sheet)>
    {
        [ThreadStatic]
        public static bool Enabled;

        [ThreadStatic]
        public static bool ThrowOnce;
        public readonly ManualResetEventSlim Entered = new(false),
            Release = new(false);
        private static readonly EqualityComparer<(string, string?)> Normal = EqualityComparer<(
            string,
            string?
        )>.Default;

        public int GetHashCode((string Path, string? Sheet) x) => Normal.GetHashCode(x);

        public bool Equals((string Path, string? Sheet) x, (string Path, string? Sheet) y)
        {
            bool result = Normal.Equals(x, y);
            if (ThrowOnce && result)
            {
                ThrowOnce = false;
                throw new InvalidOperationException("Injected cache comparison failure");
            }
            if (Enabled && result)
            {
                Enabled = false;
                Entered.Set();
                if (!Release.Wait(TimeSpan.FromSeconds(15)))
                    throw new TimeoutException("gate release");
            }
            return result;
        }
    }

    private Task<T> Start<T>(Func<T> action)
    {
        var task = Task.Factory.StartNew(
            action,
            CancellationToken.None,
            TaskCreationOptions.LongRunning,
            TaskScheduler.Default
        );
        workers.Add(task);
        return task;
    }

    private Task<T> StartBlocked<T>(Func<T> read) =>
        Start(() =>
        {
            CultureInfo.CurrentCulture = culture;
            GateComparer.Enabled = true;
            return read();
        });

    private async Task<(
        T Result,
        (List<string> Fields, List<(int Row, Dictionary<string, string> Data)> Rows) Replacement,
        bool WriterWasBlocked
    )> Overlap<T>(Func<T> read, string replacementPath, string? warmSheet = "first")
    {
        ExcelReader.Read(a, warmSheet);
        var reader = StartBlocked(read);
        Assert.True(
            comparer.Entered.Wait(TimeSpan.FromSeconds(10)),
            "reader did not enter actual Dictionary comparer"
        );
        using var writerStarted = new ManualResetEventSlim();
        var writer = Start(() =>
        {
            CultureInfo.CurrentCulture = culture;
            writerStarted.Set();
            ExcelReader.ClearCache();
            return ExcelReader.Read(replacementPath, "second");
        });
        bool completedWhileBlocked;
        try
        {
            Assert.True(writerStarted.Wait(TimeSpan.FromSeconds(10)), "writer did not start");
            completedWhileBlocked =
                await Task.WhenAny(writer, Task.Delay(TimeSpan.FromSeconds(2))) == writer;
        }
        finally
        {
            comparer.Release.Set();
        }
        var result = await reader.WaitAsync(TimeSpan.FromSeconds(15));
        var replacement = await writer.WaitAsync(TimeSpan.FromSeconds(15));
        return (result, replacement, !completedWhileBlocked);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Read_ClearAndReplace_OtherSheetOrFileCannotReturnOtherIdentity(
        bool differentFile
    )
    {
        var result = await Overlap(() => ExcelReader.Read(a, "first"), differentFile ? b : a);
        Assert.Equal("0", result.Result.Rows[0].Data["id"]);
        Assert.Equal("1", result.Replacement.Rows[0].Data["id"]);
        Assert.NotSame(result.Result.Rows, result.Replacement.Rows);
        Assert.True(result.WriterWasBlocked, "ClearCache must not overlap a dictionary lookup");
    }

    [Fact]
    public async Task ReadKeySet_ClearAndReplace_CannotReturnOtherSheetValues()
    {
        var result = await Overlap(() => ExcelReader.ReadKeySet(a, "id", "first"), a);
        Assert.Equal(new[] { "0" }, result.Result.Order().ToArray());
        Assert.Equal("1", result.Replacement.Rows[0].Data["id"]);
        Assert.True(result.WriterWasBlocked);
    }

    [Fact]
    public async Task Validator_ClearAndReplace_CannotLoseInvalidIdIssue()
    {
        var def = new TableDef { ExcelFile = "a.xlsx" };
        var result = await Overlap(() => L1_TableValidator.Validate(a, def, "first"), a);
        Assert.Contains(result.Result.Issues, i => i.Field == "id" && i.Level == Severity.Error);
        Assert.True(result.WriterWasBlocked);
    }

    [Fact]
    public async Task RefValidator_ClearAndReplace_CannotHideMissingReference()
    {
        using (var p = new ExcelPackage(new FileInfo(b)))
        {
            p.Workbook.Worksheets["first"].Cells[5, 2].Value = "1";
            p.Save();
        }
        var def = new TableDef
        {
            ExcelFile = "b.xlsx",
            Fields = [new FieldDef { Name = "id", RefTable = "Tables.Target" }],
        };
        var rules = new ActivityTableRules
        {
            Tables =
            [
                new TableDef
                {
                    ExcelFile = "a.xlsx",
                    LuaKey = "Tables.Target",
                    KeyField = "id",
                },
            ],
        };
        var result = await Overlap(() => L2_RefValidator.Validate(dir, def, rules), a, null);
        Assert.Contains(result.Result.Issues, i => i.Field == "id" && i.Level == Severity.Error);
        Assert.True(result.WriterWasBlocked);
    }

    [Fact]
    public async Task ConcurrentChangedSecondFile_EqualSizeAndTimestampGetsFreshCompleteOutput()
    {
        var expectedFirst = ExcelReader.Read(a, "first");
        var oldSecond = ExcelReader.Read(b, "first");
        var timestamp = File.GetLastWriteTimeUtc(b);
        var length = new FileInfo(b).Length;
        var worker = StartBlocked(() => ExcelReader.Read(a, "first"));
        Assert.True(comparer.Entered.Wait(TimeSpan.FromSeconds(10)));
        try
        {
            ReplaceSharedString(b, "0", "2");
            File.SetLastWriteTimeUtc(b, timestamp);
            Assert.Equal(length, new FileInfo(b).Length);
            Assert.Equal(timestamp, File.GetLastWriteTimeUtc(b));
            var next = Start(() =>
            {
                CultureInfo.CurrentCulture = culture;
                return ExcelReader.Read(b, "first");
            });
            comparer.Release.Set();
            var firstResult = await worker.WaitAsync(TimeSpan.FromSeconds(15));
            var nextResult = await next.WaitAsync(TimeSpan.FromSeconds(15));
            Assert.Same(expectedFirst.Rows, firstResult.Rows);
            Assert.NotSame(oldSecond.Rows, nextResult.Rows);
            Assert.Equal(new[] { "id", "amount" }, nextResult.Fields);
            Assert.Single(nextResult.Rows);
            Assert.Equal(5, nextResult.Rows[0].Row);
            Assert.Equal("2", nextResult.Rows[0].Data["id"]);
            Assert.Equal(expectedFirst.Rows[0].Data["amount"], nextResult.Rows[0].Data["amount"]);
            Assert.Equal(new[] { "2" }, ExcelReader.ReadKeySet(b, "id", "first").ToArray());
        }
        finally
        {
            comparer.Release.Set();
        }
    }

    [Fact]
    public async Task ConcurrentSameFileChange_AfterOldFingerprintLaterReadGetsNewBytes()
    {
        var old = ExcelReader.Read(a, "first");
        var timestamp = File.GetLastWriteTimeUtc(a);
        var length = new FileInfo(a).Length;
        var reader = StartBlocked(() => ExcelReader.Read(a, "first"));
        Assert.True(comparer.Entered.Wait(TimeSpan.FromSeconds(10)));
        try
        {
            ReplaceSharedString(a, "0", "2");
            File.SetLastWriteTimeUtc(a, timestamp);
            Assert.Equal(length, new FileInfo(a).Length);
            Assert.Equal(timestamp, File.GetLastWriteTimeUtc(a));
            var newer = Start(() =>
            {
                CultureInfo.CurrentCulture = culture;
                return ExcelReader.ReadKeySet(a, "id", "first");
            });
            comparer.Release.Set();
            var oldResult = await reader.WaitAsync(TimeSpan.FromSeconds(15));
            var newResult = await newer.WaitAsync(TimeSpan.FromSeconds(15));
            Assert.Same(old.Rows, oldResult.Rows);
            Assert.Equal("0", oldResult.Rows[0].Data["id"]);
            Assert.Equal(new[] { "2" }, newResult.ToArray());
            var final = ExcelReader.Read(a, "first");
            Assert.Equal("2", final.Rows[0].Data["id"]);
            Assert.NotSame(old.Rows, final.Rows);
        }
        finally
        {
            comparer.Release.Set();
        }
    }

    [Fact]
    public async Task ConcurrentSameNamedDifferentCultures_KeepDistinctFormattedValues()
    {
        var first = (CultureInfo)CultureInfo.GetCultureInfo("en-US").Clone();
        var second = (CultureInfo)first.Clone();
        second.NumberFormat.NumberDecimalSeparator = ",";
        first = CultureInfo.ReadOnly(first);
        second = CultureInfo.ReadOnly(second);
        CultureInfo.CurrentCulture = first;
        var cached = ExcelReader.Read(a, "first");
        var firstText = cached.Rows[0].Data["amount"];
        CultureInfo.CurrentCulture = second;
        string secondText;
        using (var p = new ExcelPackage(new FileInfo(a)))
            secondText = p.Workbook.Worksheets["first"].Cells[5, 3].Text.Trim();
        Assert.NotEqual(firstText, secondText);
        var reader = Start(() =>
        {
            CultureInfo.CurrentCulture = first;
            GateComparer.Enabled = true;
            return ExcelReader.Read(a, "first");
        });
        Assert.True(comparer.Entered.Wait(TimeSpan.FromSeconds(10)));
        using var otherStarted = new ManualResetEventSlim();
        var other = Start(() =>
        {
            CultureInfo.CurrentCulture = second;
            otherStarted.Set();
            return ExcelReader.Read(a, "first");
        });
        try
        {
            Assert.True(otherStarted.Wait(TimeSpan.FromSeconds(10)));
            await Task.WhenAny(other, Task.Delay(TimeSpan.FromSeconds(2)));
        }
        finally
        {
            comparer.Release.Set();
        }
        var firstResult = await reader.WaitAsync(TimeSpan.FromSeconds(15));
        var secondResult = await other.WaitAsync(TimeSpan.FromSeconds(15));
        Assert.Same(cached.Rows, firstResult.Rows);
        Assert.Equal(firstText, firstResult.Rows[0].Data["amount"]);
        Assert.Equal(secondText, secondResult.Rows[0].Data["amount"]);
        Assert.NotSame(firstResult.Rows, secondResult.Rows);
        CultureInfo.CurrentCulture = second;
        Assert.Same(secondResult.Rows, ExcelReader.Read(a, "first").Rows);
    }

    [ScannerWindowsFact]
    public async Task LockedConcurrentReadFailsAndDoesNotReplaceExistingCacheIdentity()
    {
        var original = ExcelReader.Read(a, "first");
        var worker = StartBlocked(() => ExcelReader.Read(a, "first"));
        Assert.True(comparer.Entered.Wait(TimeSpan.FromSeconds(10)));
        try
        {
            using (new FileStream(a, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                Assert.ThrowsAny<IOException>(() => ExcelReader.ReadKeySet(a, "id", "first"));
        }
        finally
        {
            comparer.Release.Set();
        }
        var result = await worker.WaitAsync(TimeSpan.FromSeconds(10));
        Assert.Same(original.Rows, result.Rows);
        Assert.Same(original.Rows, ExcelReader.Read(a, "first").Rows);
    }

    [Fact]
    public async Task ComparisonException_ReleasesLockAndLeavesCachedRowsIntact()
    {
        var cached = ExcelReader.Read(a, "first");
        var failing = Start(() =>
        {
            CultureInfo.CurrentCulture = culture;
            GateComparer.ThrowOnce = true;
            return ExcelReader.Read(a, "first");
        });
        var error = await Assert.ThrowsAsync<InvalidOperationException>(async () =>
            await failing.WaitAsync(TimeSpan.FromSeconds(10))
        );
        Assert.Equal("Injected cache comparison failure", error.Message);
        var recovered = await Start(() =>
            {
                CultureInfo.CurrentCulture = culture;
                return ExcelReader.Read(a, "first");
            })
            .WaitAsync(TimeSpan.FromSeconds(10));
        Assert.Same(cached.Rows, recovered.Rows);
        Assert.Equal("0", recovered.Rows[0].Data["id"]);
    }

    [ScannerWindowsFact]
    public async Task FingerprintFailure_DoesNotWaitForCacheLock()
    {
        var cacheLock = typeof(ExcelReader)
            .GetField("CacheLock", BindingFlags.Static | BindingFlags.NonPublic)!
            .GetValue(null)!;
        using var acquired = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        var holder = Start(() =>
        {
            lock (cacheLock)
            {
                acquired.Set();
                if (!release.Wait(TimeSpan.FromSeconds(15)))
                    throw new TimeoutException();
            }
            return true;
        });
        try
        {
            Assert.True(acquired.Wait(TimeSpan.FromSeconds(10)));
            using var fileLock = new FileStream(
                a,
                FileMode.Open,
                FileAccess.ReadWrite,
                FileShare.None
            );
            var read = Start(() =>
                Record.Exception(() => ExcelReader.ReadKeySet(a, "id", "first"))
            );
            var error = await read.WaitAsync(TimeSpan.FromSeconds(5));
            Assert.IsAssignableFrom<IOException>(error);
        }
        finally
        {
            release.Set();
        }
        Assert.True(await holder.WaitAsync(TimeSpan.FromSeconds(10)));
        Assert.Equal("0", ExcelReader.Read(a, "first").Rows[0].Data["id"]);
    }

    [Fact]
    public async Task InvalidPackageRead_DoesNotWaitForCacheLock()
    {
        File.WriteAllBytes(b, new byte[256]);
        var cacheLock = typeof(ExcelReader)
            .GetField("CacheLock", BindingFlags.Static | BindingFlags.NonPublic)!
            .GetValue(null)!;
        using var acquired = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        var holder = Start(() =>
        {
            lock (cacheLock)
            {
                acquired.Set();
                if (!release.Wait(TimeSpan.FromSeconds(15)))
                    throw new TimeoutException();
            }
            return true;
        });
        try
        {
            Assert.True(acquired.Wait(TimeSpan.FromSeconds(10)));
            // Mutable cultures bypass lookup/publication, so the invalid EPPlus open itself
            // must run while the other thread owns the cache lock.
            var read = Start(() =>
            {
                CultureInfo.CurrentCulture = (CultureInfo)culture.Clone();
                return Record.Exception(() => ExcelReader.Read(b));
            });
            Assert.NotNull(await read.WaitAsync(TimeSpan.FromSeconds(5)));
        }
        finally
        {
            release.Set();
        }
        Assert.True(await holder.WaitAsync(TimeSpan.FromSeconds(10)));
        Assert.Equal("0", ExcelReader.Read(a, "first").Rows[0].Data["id"]);
    }

    public void Dispose()
    {
        comparer.Release.Set();
        try
        {
            Task.WhenAll(workers).WaitAsync(TimeSpan.FromSeconds(20)).GetAwaiter().GetResult();
        }
        catch
        {
            if (workers.Any(t => !t.IsCompleted))
                throw;
        }
        try
        {
            ExcelReader.ClearCache();
            comparerField.SetValue(dictionary, originalComparer);
        }
        finally
        {
            CultureInfo.CurrentCulture = originalCulture;
            comparer.Entered.Dispose();
            comparer.Release.Dispose();
            Directory.Delete(dir, true);
        }
    }
}
