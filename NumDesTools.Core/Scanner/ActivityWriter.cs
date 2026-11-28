using System.Security.Cryptography;
using Newtonsoft.Json;
using OfficeOpenXml;

namespace NumDesTools.Scanner;

/// <summary>
/// 将活动配置写入 xlsx。
/// 操作模型：找到参考行 → 全列复制（含 # 注释列保留格式）→ 覆盖指定字段 → 追加末尾。
/// </summary>
public static class ActivityWriter
{
    private const string TablesRoot = @"C:\M1Work\public\Excels\Tables\";

    // Deterministic process-interleaving probe; unset in production.
    internal static Action<string, string>? TestBoundary;
    // Controlled lifecycle fault seam; unset in production.
    internal static Action<string>? TestLifecycle;

    // ── 公共入口 ──────────────────────────────────────────────────────────────

    public static ActivityWriteResult RunFromFile(string jsonPath)
    {
        WritePlan? plan;
        try
        {
            if (!File.Exists(jsonPath))
                throw new FileNotFoundException($"写入指令文件不存在：{jsonPath}");
            plan = JsonConvert.DeserializeObject<WritePlan>(File.ReadAllText(jsonPath));
            if (plan?.Operations == null || plan.Operations.Any(op => op == null || op.Overrides == null || op.StringReplacements == null))
                throw new InvalidDataException("解析写入指令失败：计划或操作字段为空");
        }
        catch (Exception ex) when (ex is IOException or InvalidDataException or UnauthorizedAccessException or JsonException or ArgumentException or NotSupportedException)
        {
            Console.WriteLine($"[ERROR] {ex.Message}");
            return new ActivityWriteResult(0, 0, 0, ex.Message);
        }
        return Run(plan);
    }

    public static ActivityWriteResult Run(WritePlan plan) =>
        Run(
            plan,
            new ActivityWriterPerformanceMetrics(),
            ActivityWriterPerformancePersistence.Save,
            Console.WriteLine,
            publishAtomically: true
        );

    internal static ActivityWriteResult Run(
        WritePlan plan,
        ActivityWriterPerformanceMetrics metrics,
        Action<ExcelPackage> save,
        Action<string> output,
        Action<WriteOperation>? beforeVersionCheck = null,
        bool publishAtomically = false
    )
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        output($"[INFO] 开始写入，共 {plan.Operations.Count} 个操作\n");

        int ok = 0,
            fail = 0,
            skipped = 0;
        bool committedAny = false, uncertainResult = false;
        string? lifecycleError = null;
        void Emit(string message)
        {
            try { output(message); }
            catch (Exception) when (committedAny || uncertainResult)
            {
                string warning = uncertainResult
                    ? (committedAny
                        ? "  [WARN] 至少一条写入已保存；当前事务或清理状态不确定，可能已提交；后续操作已停止，请核查文件，勿盲目重试。"
                        : "  [WARN] 事务结果不确定，可能已提交；后续操作已停止，请核查文件，勿盲目重试。")
                    : "  [WARN] 至少一条写入已提交，但输出失败；请核查文件，请勿重试已提交的写入。";
                try { output(warning); }
                catch (Exception) { try { Console.Error.WriteLine(warning); } catch (Exception) { } }
            }
        }
        var session = new WriterSession(metrics);
        Exception? ResetSession()
        {
            try { session.Reset(); return null; }
            catch (Exception ex) { return ex; }
        }
        try
        {
            foreach (var op in plan.Operations)
            {
                try
                {
                    if (!ExecuteOperation(op, session, metrics, save, Emit, beforeVersionCheck, publishAtomically, () => committedAny = true))
                        skipped++;
                    ok++;
                }
                catch (ActivityWriterCleanupException ex)
                {
                    uncertainResult = true;
                    var resetError = ResetSession();
                    lifecycleError = "清理资源失败";
                    if (ex.Committed) ok++; else fail++;
                    string state = ex.Committed ? "该操作已保存" : "该操作结果可能已提交";
                    string reset = resetError is null ? "" : $"；后续清理也失败：{resetError.Message}";
                    Emit($"  [WARN] {op.ExcelFile} refId={op.RefId}：{state}，清理资源失败：{ex.Message}{reset}；已停止后续操作，请核查文件，勿盲目重试。");
                    break;
                }
                catch (ActivityWriterTransactionUncertainException ex)
                {
                    uncertainResult = true;
                    var resetError = ResetSession();
                    if (resetError is not null) lifecycleError = "清理资源失败";
                    string reset = resetError is null ? "" : $"；清理资源也失败：{resetError.Message}";
                    Emit($"  [FAIL] {op.ExcelFile} refId={op.RefId} → {ex.Message}{reset}；可能已提交，已停止后续操作，请核查文件，勿盲目重试。");
                    fail++;
                    break;
                }
                catch (Exception ex)
                {
                    // Never reuse a package containing a partial operation. If cleanup
                    // fails, its state is uncertain: preserve the original error and stop.
                    var resetError = ResetSession();
                    fail++;
                    if (resetError is not null)
                    {
                        uncertainResult = true;
                        lifecycleError = "清理资源失败";
                        Emit($"  [FAIL] {op.ExcelFile} refId={op.RefId} → {ex.Message}；清理资源也失败：{resetError.Message}；已停止后续操作，请核查文件，勿盲目重试。");
                        break;
                    }
                    Emit($"  [FAIL] {op.ExcelFile} refId={op.RefId} → {ex.Message}");
                }
            }
        }
        finally
        {
            try { session.Dispose(); }
            catch (Exception ex)
            {
                uncertainResult = true;
                lifecycleError = "清理资源失败";
                string state = committedAny ? "已有操作已保存" : "操作状态需核查";
                Emit($"  [WARN] {state}，最终清理资源失败：{ex.Message}；已停止后续操作，请核查文件，勿盲目重试。");
            }
        }
        Emit($"\n[INFO] 完成：成功 {ok}，失败 {fail}" + (lifecycleError is null ? "" : "；另有清理错误"));
        return new ActivityWriteResult(ok, fail, skipped, lifecycleError);
    }

    // ── 单条操作 ──────────────────────────────────────────────────────────────

    private static bool ExecuteOperation(
        WriteOperation op,
        WriterSession session,
        ActivityWriterPerformanceMetrics metrics,
        Action<ExcelPackage> save,
        Action<string> output,
        Action<WriteOperation>? beforeVersionCheck,
        bool publishAtomically,
        Action onCommitted
    )
    {
        var filePath = Path.IsPathRooted(op.ExcelFile)
            ? op.ExcelFile
            : Path.Combine(TablesRoot, op.ExcelFile);

        if (!File.Exists(filePath))
            throw new FileNotFoundException($"文件不存在：{filePath}");

        ActivityWriterFileIdentity.VerifyUnique(filePath);
        var writeLease = WriterLease.Acquire(filePath);
        Exception? primary = null;
        bool operationCommitted = false;
        try
        {
            return ExecuteLeasedOperation(op, filePath, session, metrics, save, output, beforeVersionCheck,
                publishAtomically, () => { operationCommitted = true; onCommitted(); });
        }
        catch (Exception ex) { primary = ex; throw; }
        finally
        {
            try { writeLease.Dispose(); }
            catch (Exception cleanup) { throw new ActivityWriterCleanupException(operationCommitted, primary, cleanup); }
        }
    }

    private static bool ExecuteLeasedOperation(
        WriteOperation op, string filePath, WriterSession session, ActivityWriterPerformanceMetrics metrics,
        Action<ExcelPackage> save, Action<string> output, Action<WriteOperation>? beforeVersionCheck,
        bool publishAtomically, Action onCommitted)
    {
        var pkg = session.Open(filePath);
        var ws = string.IsNullOrEmpty(op.SheetName)
            ? pkg.Workbook.Worksheets[0]
            : pkg.Workbook.Worksheets[op.SheetName];

        if (ws == null)
            throw new InvalidOperationException("工作表不存在");

        // 找 id 列（Row2 = 字段名行）
        int totalCols = ws.Dimension?.Columns ?? 0;
        int totalRows = ws.Dimension?.Rows ?? 0;

        // 建立 fieldName → colIndex 的映射（全列，含 # 列）
        var index = session.Index(ws, totalCols, totalRows);
        var allCols = index.Columns;

        // A missing ID used to disable or weaken duplicate checking. Refuse it rather
        // than append an unidentifiable row or silently treat an empty ID as a skip.
        if (string.IsNullOrWhiteSpace(op.NewId))
            throw new InvalidOperationException("new_id 必须是非空白的目标 ID");

        // 检查新 id 是否已存在
        if (op.NewId is not null && index.Ids.ContainsKey(op.NewId))
        {
            output($"  [SKIP] {op.ExcelFile}  id={op.NewId} 已存在，跳过");
            return false;
        }

        // 找参考行
        int refRow =
            op.RefId is not null && index.Ids.TryGetValue(op.RefId, out var found) ? found : -1;
        if (refRow < 0)
            throw new InvalidOperationException($"参考行 id={op.RefId} 未找到");

        // 追加新行
        int newRow = totalRows + 1;
        CopyRow(ws, refRow, newRow, totalCols);

        // 覆盖指定字段
        foreach (var (field, value) in op.Overrides)
        {
            if (!allCols.TryGetValue(field, out int col))
            {
                throw new InvalidOperationException($"字段 '{field}' 在 {op.ExcelFile} 中未找到");
            }
            // 数字字段保持数字类型，字符串字段保持字符串
            ws.Cells[newRow, col].Value = CoerceValue(value);
        }

        // 字符串替换（用于数组字段如 rewardGroupIds）
        foreach (var rep in op.StringReplacements)
        {
            if (!allCols.TryGetValue(rep.Field, out int col))
                throw new InvalidOperationException($"字段 '{rep.Field}' 在 {op.ExcelFile} 中未找到");
            var cell = ws.Cells[newRow, col];
            var text = CellText(cell);
            cell.Value = text.Replace(rep.From, rep.To);
        }

        if (!allCols.TryGetValue("id", out var finalIdColumn)
            || !string.Equals(CellText(ws.Cells[newRow, finalIdColumn]), op.NewId, StringComparison.Ordinal))
            throw new InvalidOperationException($"最终 id 与 newId={op.NewId} 不一致");

        var finalId = ws.Cells[newRow, finalIdColumn].Value;
        // Excel reloads numeric cells as double; refuse IDs outside the exact integer range
        // and types whose persisted representation we cannot prove stable.
        const long maxExactInteger = 9_007_199_254_740_991;
        bool safeId = finalId switch
        {
            string => true,
            byte or sbyte or short or ushort or int or uint => true,
            long n => n >= -maxExactInteger && n <= maxExactInteger,
            ulong n => n <= (ulong)maxExactInteger,
            double n => double.IsFinite(n) && Math.Abs(n) <= maxExactInteger && Math.Truncate(n) == n,
            _ => false,
        };
        if (!safeId)
            throw new InvalidOperationException($"id={op.NewId} 无法保证精确持久化");

        beforeVersionCheck?.Invoke(op); // internal deterministic seam for concurrent-edit tests
        if (publishAtomically)
        {
            ActivityWriterPerformancePersistence.Publish(pkg, filePath, session.BaselineHash, session.BaselineIdentity, session.BaselineIdentityHandle, session.EnsureUnchanged,
                () => TestBoundary?.Invoke("AfterStage", filePath),
                () => TestBoundary?.Invoke("AfterVersionCheck", filePath), output);
            onCommitted();
            metrics.Saves++;
            // Reopen from the published target on the next operation, preserving the
            // historical persisted-value conversion boundary.
            try { session.Reset(); }
            catch (Exception ex) { throw new ActivityWriterCleanupException(true, null, ex); }
            output($"  [OK] {op.ExcelFile}  refId={op.RefId} → newId={op.NewId}  row {newRow}");
            return true;
        }
        session.EnsureUnchanged();
        TestBoundary?.Invoke("AfterVersionCheck", filePath);
        save(pkg);
        metrics.Saves++;
        session.MarkSaved();
        if (!CanReusePersistedRow(ws, newRow, totalCols))
            session.Reset(); // EPPlus reopening can round/coerce values; preserve that boundary.
        else if (newRow > totalRows && ws.Dimension is { Start: { Row: 1, Column: 1 } })
        {
            // NewId is only the duplicate-check key; the actual id comes from the final cell.
            if (allCols.TryGetValue("id", out var idCol))
                index.Ids.TryAdd(CellText(ws.Cells[newRow, idCol]), newRow);
        }
        else
            session.Invalidate(ws); // preserve legacy Dimension.Rows behavior on unusual layouts
        output($"  [OK] {op.ExcelFile}  refId={op.RefId} → newId={op.NewId}  row {newRow}");
        return true;
    }

    private sealed class ActivityWriterCleanupException(bool committed, Exception? primary, Exception cleanup)
        : IOException($"{cleanup.Message}" + (primary is null ? "" : $"；原始错误：{primary.Message}"),
            primary is null ? cleanup : new AggregateException(primary, cleanup))
    {
        public bool Committed { get; } = committed || (primary is ActivityWriterCleanupException previous && previous.Committed);
    }

    // ── 辅助方法 ──────────────────────────────────────────────────────────────

    private static bool CanReusePersistedRow(ExcelWorksheet sheet, int row, int columns)
    {
        for (int column = 1; column <= columns; column++)
        {
            // Excel reloads numeric cells as double. Small integral values have identical text
            // and serialization; unusual types/large integers must pass through the real reader.
            bool stable = sheet.Cells[row, column].Value switch
            {
                null or string or bool or byte or sbyte or short or ushort or int or uint => true,
                double number => double.IsFinite(number),
                long number => number is >= -9_007_199_254_740_991 and <= 9_007_199_254_740_991,
                ulong number => number <= 9_007_199_254_740_991,
                _ => false,
            };
            if (!stable)
                return false;
        }
        return true;
    }

    /// <summary>建立 fieldName → colIndex(1-based) 映射，包含 # 开头的注释列。</summary>
    private static Dictionary<string, int> BuildColMap(ExcelWorksheet ws, int totalCols)
    {
        var map = new Dictionary<string, int>(StringComparer.Ordinal);
        for (int c = 1; c <= totalCols; c++)
        {
            var name = ws.Cells[ExcelReader.HeaderRow, c].Text?.Trim() ?? "";
            if (!string.IsNullOrEmpty(name))
                map.TryAdd(name, c); // 同名列取第一个
        }
        return map;
    }

    // Serializes only cooperating Scanner writers using the same normalized pathname.
    // This cannot protect against arbitrary external writers, hard-link aliases or ACL differences.
    private sealed class WriterLease(Mutex mutex) : IDisposable
    {
        public static WriterLease Acquire(string path)
        {
            var full = Path.GetFullPath(path);
            if (OperatingSystem.IsWindows()) full = full.ToUpperInvariant();
            var hash = Convert.ToHexString(SHA256.HashData(System.Text.Encoding.UTF8.GetBytes(full)));
            var prefix = OperatingSystem.IsWindows() ? @"Global\" : "";
            var mutex = new Mutex(false, prefix + "NumDesTools.ActivityWriter." + hash);
            try
            {
                bool acquired;
                try { acquired = mutex.WaitOne(0); }
                catch (AbandonedMutexException) { acquired = true; }
                if (!acquired)
                    throw new IOException($"另一 Scanner 正在写入：{path}");
                return new WriterLease(mutex);
            }
            catch
            {
                mutex.Dispose();
                throw;
            }
        }

        public void Dispose()
        {
            List<Exception> errors = [];
            try { TestLifecycle?.Invoke("LeaseRelease"); } catch (Exception ex) { errors.Add(ex); }
            try { mutex.ReleaseMutex(); } catch (Exception ex) { errors.Add(ex); }
            try { TestLifecycle?.Invoke("LeaseDispose"); } catch (Exception ex) { errors.Add(ex); }
            try { mutex.Dispose(); } catch (Exception ex) { errors.Add(ex); }
            if (errors.Count != 0) throw new AggregateException("写入锁释放失败", errors);
        }
    }

    private sealed record SheetIndex(Dictionary<string, int> Columns, Dictionary<string, int> Ids);

    // A single active workbook bounds retained memory; switching files never reorders operations.
    private sealed class WriterSession(ActivityWriterPerformanceMetrics metrics) : IDisposable
    {
        private ExcelPackage? _package;
        private MemoryStream? _snapshot;
        private string? _path;
        private (DateTime Modified, long Length, string Hash) _version;
        private (uint Volume, uint High, uint Low) _identity;
        private Microsoft.Win32.SafeHandles.SafeFileHandle? _identityPin;
        private readonly Dictionary<string, SheetIndex> _sheets = new(StringComparer.Ordinal);

        public ExcelPackage Open(string path)
        {
            path = Path.GetFullPath(path);
            if (
                _package is not null
                && string.Equals(path, _path, StringComparison.OrdinalIgnoreCase)
                && Version(path) == _version
            )
                return _package;
            Reset();
            (DateTime Modified, long Length, string Hash) beforeOpen;
            // Deny pathname replacement while the version and package are loaded.
            // The metadata pin remains open with delete sharing so later external saves can proceed.
            using (var guard = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                _identity = ActivityWriterFileIdentity.ReadIdentity(guard.SafeFileHandle);
                var pin = ActivityWriterFileIdentity.PinTarget(path);
                try
                {
                    if (ActivityWriterFileIdentity.ReadIdentity(pin) != _identity)
                        throw new IOException("文件身份在读取期间发生变化，已阻止保存");
                    _identityPin = pin;
                }
                catch { pin.Dispose(); throw; }
                // Hash and EPPlus both consume the identical immutable byte snapshot.
                // Hashing one path read then reopening the path permits A→B→A.
                _snapshot = new MemoryStream();
                guard.CopyTo(_snapshot);
                beforeOpen = (File.GetLastWriteTimeUtc(path), _snapshot.Length,
                    Convert.ToHexString(SHA256.HashData(_snapshot.GetBuffer().AsSpan(0, checked((int)_snapshot.Length)))));
                TestBoundary?.Invoke("AfterBaselineHash", path);
                _snapshot.Position = 0;
                _package = new ExcelPackage(_snapshot) { File = new FileInfo(path) };
            }
            TestBoundary?.Invoke("AfterPackageOpen", path);
            _path = path;
            _version = beforeOpen;
            EnsureUnchanged();
            metrics.PackageOpens++;
            return _package;
        }

        public SheetIndex Index(ExcelWorksheet sheet, int columns, int rows)
        {
            if (_sheets.TryGetValue(sheet.Name, out var index))
                return index;
            var fields = BuildColMap(sheet, columns);
            metrics.FieldScans++;
            var ids = new Dictionary<string, int>(StringComparer.Ordinal);
            if (fields.TryGetValue("id", out var col))
            {
                metrics.IdScans++;
                for (int row = ExcelReader.DataStartRow; row <= rows; row++)
                {
                    metrics.IdCellsVisited++;
                    ids.TryAdd(CellText(sheet.Cells[row, col]), row);
                }
            }
            return _sheets[sheet.Name] = new SheetIndex(fields, ids);
        }

        public void Invalidate(ExcelWorksheet sheet) => _sheets.Remove(sheet.Name);

        private static (DateTime, long, string) Version(string path)
        {
            // Match EPPlus's path reader: require read access, allow an existing writer,
            // and do not add delete sharing. Warm hits must exercise this boundary too.
            using var stream = new FileStream(
                path,
                FileMode.Open,
                FileAccess.Read,
                FileShare.ReadWrite,
                65536,
                FileOptions.SequentialScan
            );
            var hash = Convert.ToHexString(SHA256.HashData(stream));
            var file = new FileInfo(path);
            return (file.LastWriteTimeUtc, stream.Length, hash);
        }

        public void EnsureUnchanged()
        {
            ActivityWriterFileIdentity.VerifyUnique(_path!);
            // Detect edits observed before invoking the existing save policy. This is not
            // a cross-process transaction: a writer can still race the check and the save.
            if (Version(_path!) != _version)
                throw new IOException($"文件在写入期间发生变化，已阻止保存：{_path}");
        }

        public void MarkSaved() => _version = Version(_path!);

        public string BaselineHash => _version.Hash;
        public (uint Volume, uint High, uint Low) BaselineIdentity => _identity;
        public Microsoft.Win32.SafeHandles.SafeFileHandle BaselineIdentityHandle =>
            _identityPin ?? throw new IOException("缺少原文件身份句柄，已拒绝写入");

        public void Reset()
        {
            List<Exception> errors = [];
            void Release(IDisposable? resource, string point)
            {
                if (resource is null) return;
                try { TestLifecycle?.Invoke(point); } catch (Exception ex) { errors.Add(ex); }
                try { resource.Dispose(); } catch (Exception ex) { errors.Add(ex); }
            }
            if (_package is not null)
                try { TestLifecycle?.Invoke("SessionReset"); } catch (Exception ex) { errors.Add(ex); }
            _sheets.Clear();
            _path = null;
            _identity = default;
            Release(_identityPin, "SessionIdentityDispose");
            _identityPin = null;
            Release(_package, "SessionPackageDispose");
            _package = null;
            Release(_snapshot, "SessionSnapshotDispose");
            _snapshot = null;
            if (errors.Count != 0) throw new AggregateException("工作簿资源清理失败", errors);
        }

        public void Dispose() => Reset();
    }

    /// <summary>统一取单元格文本：优先 Value.ToString()，避免 .Text 因格式返回千分位或空串。</summary>
    private static string CellText(ExcelRange cell) => cell.Value?.ToString()?.Trim() ?? "";

    /// <summary>JSON 反序列化的数字会是 long/double，保留原类型写入 Excel 避免字符串化。</summary>
    private static object? CoerceValue(object? v) =>
        v switch
        {
            Newtonsoft.Json.Linq.JValue jv => jv.Value,
            _ => v,
        };

    private static void CopyRow(ExcelWorksheet ws, int srcRow, int dstRow, int totalCols)
    {
        for (int c = 1; c <= totalCols; c++)
        {
            var src = ws.Cells[srcRow, c];
            var dst = ws.Cells[dstRow, c];
            dst.Value = src.Value;
            dst.StyleID = src.StyleID;
        }
    }
}

// ── 写入指令模型 ──────────────────────────────────────────────────────────────

/// <summary>成功数含既有 ID 的跳过；Skipped 是其中跳过的数量。Error 表示计划读取或资源清理失败。</summary>
public sealed record ActivityWriteResult(int Succeeded, int Failed, int Skipped, string? Error)
{
    public bool IsSuccess => Error == null && Failed == 0;
}

public class WritePlan
{
    [JsonProperty("operations")]
    public List<WriteOperation> Operations { get; set; } = [];
}

public class WriteOperation
{
    [JsonProperty("excel_file")]
    public string ExcelFile { get; set; } = "";

    [JsonProperty("sheet_name")]
    public string SheetName { get; set; } = "";

    [JsonProperty("ref_id")]
    public string RefId { get; set; } = "";

    /// <summary>目标 ID；必须为非空白值，并与最终写入的 id 一致。旧版允许省略，现为安全起见拒绝。</summary>
    [JsonProperty("new_id")]
    public string NewId { get; set; } = "";

    /// <summary>字段名 → 新值（直接覆盖）</summary>
    [JsonProperty("overrides")]
    public Dictionary<string, object?> Overrides { get; set; } = [];

    /// <summary>数组字段的字符串替换规则</summary>
    [JsonProperty("string_replacements")]
    public List<StringReplacement> StringReplacements { get; set; } = [];
}

public class StringReplacement
{
    [JsonProperty("field")]
    public string Field { get; set; } = "";

    [JsonProperty("from")]
    public string From { get; set; } = "";

    [JsonProperty("to")]
    public string To { get; set; } = "";
}
