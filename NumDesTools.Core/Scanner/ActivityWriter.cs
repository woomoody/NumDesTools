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

    // ── 公共入口 ──────────────────────────────────────────────────────────────

    public static void RunFromFile(string jsonPath)
    {
        if (!File.Exists(jsonPath))
        {
            Console.WriteLine($"[ERROR] 写入指令文件不存在：{jsonPath}");
            return;
        }

        var plan = JsonConvert.DeserializeObject<WritePlan>(File.ReadAllText(jsonPath));
        if (plan == null)
        {
            Console.WriteLine("[ERROR] 解析写入指令失败");
            return;
        }

        Run(plan);
    }

    public static void Run(WritePlan plan) =>
        Run(
            plan,
            new ActivityWriterPerformanceMetrics(),
            ActivityWriterPerformancePersistence.Save,
            Console.WriteLine
        );

    internal static void Run(
        WritePlan plan,
        ActivityWriterPerformanceMetrics metrics,
        Action<ExcelPackage> save,
        Action<string> output
    )
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        output($"[INFO] 开始写入，共 {plan.Operations.Count} 个操作\n");

        int ok = 0,
            fail = 0;
        using var session = new WriterSession(metrics);
        foreach (var op in plan.Operations)
        {
            try
            {
                ExecuteOperation(op, session, metrics, save, output);
                ok++;
            }
            catch (Exception ex)
            {
                // Never reuse a package that may contain an unsaved partial operation.
                // The next operation opens the last successfully persisted workbook.
                session.Reset();
                output($"  [FAIL] {op.ExcelFile} refId={op.RefId} → {ex.Message}");
                fail++;
            }
        }
        output($"\n[INFO] 完成：成功 {ok}，失败 {fail}");
    }

    // ── 单条操作 ──────────────────────────────────────────────────────────────

    private static void ExecuteOperation(
        WriteOperation op,
        WriterSession session,
        ActivityWriterPerformanceMetrics metrics,
        Action<ExcelPackage> save,
        Action<string> output
    )
    {
        var filePath = Path.IsPathRooted(op.ExcelFile)
            ? op.ExcelFile
            : Path.Combine(TablesRoot, op.ExcelFile);

        if (!File.Exists(filePath))
            throw new FileNotFoundException($"文件不存在：{filePath}");

        var pkg = session.Open(filePath);
        var ws = string.IsNullOrEmpty(op.SheetName)
            ? pkg.Workbook.Worksheets[0]
            : (pkg.Workbook.Worksheets[op.SheetName] ?? pkg.Workbook.Worksheets[0]);

        if (ws == null)
            throw new InvalidOperationException("工作表不存在");

        // 找 id 列（Row2 = 字段名行）
        int totalCols = ws.Dimension?.Columns ?? 0;
        int totalRows = ws.Dimension?.Rows ?? 0;

        // 建立 fieldName → colIndex 的映射（全列，含 # 列）
        var index = session.Index(ws, totalCols, totalRows);
        var allCols = index.Columns;

        // 检查新 id 是否已存在
        if (op.NewId is not null && index.Ids.ContainsKey(op.NewId))
        {
            output($"  [SKIP] {op.ExcelFile}  id={op.NewId} 已存在，跳过");
            return;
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
                output($"  [WARN] 字段 '{field}' 在 {op.ExcelFile} 中未找到，跳过");
                continue;
            }
            // 数字字段保持数字类型，字符串字段保持字符串
            ws.Cells[newRow, col].Value = CoerceValue(value);
        }

        // 字符串替换（用于数组字段如 rewardGroupIds）
        foreach (var rep in op.StringReplacements)
        {
            if (!allCols.TryGetValue(rep.Field, out int col))
                continue;
            var cell = ws.Cells[newRow, col];
            var text = CellText(cell);
            cell.Value = text.Replace(rep.From, rep.To);
        }

        session.EnsureUnchanged();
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

    private sealed record SheetIndex(Dictionary<string, int> Columns, Dictionary<string, int> Ids);

    // A single active workbook bounds retained memory; switching files never reorders operations.
    private sealed class WriterSession(ActivityWriterPerformanceMetrics metrics) : IDisposable
    {
        private ExcelPackage? _package;
        private string? _path;
        private (DateTime Modified, long Length, string Hash) _version;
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
            _package = new ExcelPackage(new FileInfo(path));
            _path = path;
            _version = Version(path);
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
            // Detect edits observed before invoking the existing save policy. This is not
            // a cross-process transaction: a writer can still race the check and the save.
            if (Version(_path!) != _version)
                throw new IOException($"文件在写入期间发生变化，已阻止保存：{_path}");
        }

        public void MarkSaved() => _version = Version(_path!);

        public void Reset()
        {
            _sheets.Clear();
            _path = null;
            var package = _package;
            _package = null;
            package?.Dispose();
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
