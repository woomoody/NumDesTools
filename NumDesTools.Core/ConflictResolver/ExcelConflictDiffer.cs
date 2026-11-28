using System.IO.Compression;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using OfficeOpenXml;
using CompressionLevel = System.IO.Compression.CompressionLevel;

namespace NumDesTools.ConflictResolver;

/// <summary>
/// 比较两个 xlsx 文件，返回单元格粒度的差异模型。
/// 与 CompareExcel.cs 对齐：非 $ 开头的文件只比 Sheet1，$ 开头比所有非 # Sheet；
/// 行对齐以第 2 列（index=1）为 Key。
/// </summary>
public static class ExcelConflictDiffer
{
    /// <summary>
    /// 判断 SOURCE 相对 BASE 的语义变化是否已经完整存在于 TARGET。
    /// 只比较配置表语义，不比较 OOXML 包的序列化、样式或压缩差异。
    /// </summary>
    public static bool IsSemanticNoOp(string basePath, string sourcePath, string targetPath)
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var baseBundle = ReadSemanticBundle(basePath);
        var sourceBundle = ReadSemanticBundle(sourcePath);
        var targetBundle = ReadSemanticBundle(targetPath);
        if (FindInconsistentKeyHeaders(baseBundle, sourceBundle, targetBundle).Any())
            return false;
        var baseAtoms = ReadSemanticAtoms(baseBundle, basePath);
        var sourceAtoms = ReadSemanticAtoms(sourceBundle, sourcePath);
        var targetAtoms = ReadSemanticAtoms(targetBundle, targetPath);
        if (baseAtoms == null || sourceAtoms == null || targetAtoms == null)
            return false;

        foreach (var key in baseAtoms.Keys.Union(sourceAtoms.Keys).Distinct(StringComparer.Ordinal))
        {
            baseAtoms.TryGetValue(key, out var baseValue);
            sourceAtoms.TryGetValue(key, out var sourceValue);
            targetAtoms.TryGetValue(key, out var targetValue);

            if (
                !string.Equals(baseValue, sourceValue, StringComparison.Ordinal)
                && !string.Equals(sourceValue, targetValue, StringComparison.Ordinal)
            )
                return false;
        }

        return true;
    }

    /// <param name="basePath">merge-base 版本的 xlsx 路径，有值时对 Modified 行做三方预选</param>
    public static FileDiff Diff(
        string oursPath,
        string theirsPath,
        string? basePath = null,
        bool requireManual = false,
        string? logicalFileName = null,
        Func<string, string, string, string, bool>? theirsHistoryProbe = null,
        string? targetPath = null
    )
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        var targetVersion = FileVersionSnapshot.Capture(targetPath ?? oursPath);
        var sourceVersions = new List<FileVersionSnapshot> { FileVersionSnapshot.Capture(oursPath), FileVersionSnapshot.Capture(theirsPath) };
        var baseVersion = basePath == null ? null : FileVersionSnapshot.Capture(basePath);
        if (baseVersion != null) sourceVersions.Add(baseVersion);
        var safeOurs = EnsureXmlNamespace(oursPath);
        var safeTheirs = EnsureXmlNamespace(theirsPath);
        var safeBase = basePath != null ? EnsureXmlNamespace(basePath) : null;

        var fileName = logicalFileName ?? Path.GetFileName(oursPath);

        // 三方 sheet 名单（并集）：用于检测 sheet 级增删。
        // 只读 workbook.xml，不整本打开（Item.xlsx 整本打开约 6s，这里要读三份）
        var oursAllSheets = ReadSheetNames(safeOurs).Where(IsConflictSheet).ToList();
        var sheetNames = oursAllSheets.ToList();
        if (!fileName.Contains('$'))
        {
            var s1 = sheetNames.FirstOrDefault(s => s == "Sheet1") ?? sheetNames.FirstOrDefault();
            sheetNames = s1 != null ? [s1] : sheetNames;
        }

        // 对方/base 有而我方没有的 sheet（新增/删除检测需要）
        var theirsAllSheets = ReadSheetNames(safeTheirs).Where(IsConflictSheet).ToList();
        var baseAllSheets = safeBase != null ? ReadSheetNames(safeBase).Where(IsConflictSheet).ToList() : [];

        // Sheet 结构只对实际配置表比较；非 $ 表维持原来的 Sheet1 约定。
        // 没有共同祖先时不能判断 sheet 是新增还是删除：保持原有逐行比较语义。
        var relevant =
            safeBase == null ? new List<string>()
            : fileName.Contains('$')
                ? oursAllSheets.Concat(theirsAllSheets).Concat(baseAllSheets).Distinct().ToList()
            : new List<string>
            {
                oursAllSheets.FirstOrDefault(s => s == "Sheet1")
                    ?? baseAllSheets.FirstOrDefault(s => s == "Sheet1")
                    ?? theirsAllSheets.FirstOrDefault(s => s == "Sheet1")
                    ?? oursAllSheets.FirstOrDefault()
                    ?? "Sheet1",
            };
        var sheetChanges = new List<SheetChange>();
        foreach (var s in relevant)
        {
            var inOurs = oursAllSheets.Contains(s);
            var inTheirs = theirsAllSheets.Contains(s);
            var inBase = baseAllSheets.Contains(s);
            if (!inOurs && !inTheirs)
                continue;

            SheetChange? change = null;
            if (!inBase && inOurs && !inTheirs)
                change = new SheetChange
                {
                    SheetName = s,
                    Kind = SheetChangeKind.AddedByOurs,
                    Decision = SheetDecision.KeepOurs,
                    Reason = "我方单边新增",
                };
            else if (!inBase && !inOurs && inTheirs)
                change = new SheetChange
                {
                    SheetName = s,
                    Kind = SheetChangeKind.AddedByTheirs,
                    Decision = SheetDecision.KeepTheirs,
                    Reason = "对方单边新增",
                };
            else if (!inBase && inOurs && inTheirs)
            {
                // 两边同名新增不能单靠 sheet 名称判定相同内容。
                if (!SheetContentEquals(safeOurs, safeTheirs, s))
                    change = new SheetChange
                    {
                        SheetName = s,
                        Kind = SheetChangeKind.BothAddedDifferently,
                        Decision = SheetDecision.Unresolved,
                        Reason = "两边新增同名配置，内容不同",
                    };
            }
            else if (inBase && !inOurs && inTheirs)
            {
                var theirsChanged = !SheetContentEquals(safeBase!, safeTheirs, s);
                change = new SheetChange
                {
                    SheetName = s,
                    Kind = SheetChangeKind.RemovedByOurs,
                    Decision = theirsChanged ? SheetDecision.Unresolved : SheetDecision.Delete,
                    Reason = theirsChanged ? "我方删除、对方修改：需要人工决定" : "我方单边删除",
                };
            }
            else if (inBase && inOurs && !inTheirs)
            {
                var oursChanged = !SheetContentEquals(safeBase!, safeOurs, s);
                change = new SheetChange
                {
                    SheetName = s,
                    Kind = SheetChangeKind.RemovedByTheirs,
                    Decision = oursChanged ? SheetDecision.Unresolved : SheetDecision.Delete,
                    Reason = oursChanged ? "对方删除、我方修改：需要人工决定" : "对方单边删除",
                };
            }
            if (change != null)
                sheetChanges.Add(change);
        }

        // 整表增删在 Applier 单独处理，不将它的行假装成普通行冲突。
        sheetNames = sheetNames.Where(s => sheetChanges.All(c => c.SheetName != s)).ToList();

        SheetBundle oursBundle = new() { Sheets = new() };
        SheetBundle theirsBundle = new() { Sheets = new() };
        SheetBundle baseBundle = new() { Sheets = new() };

        // Whole-workbook publication requires checking structure even in sheets not shown in
        // the row diff (including copied/removed sheets). Only read base sheets that exist.
        // A selected sheet missing from theirs still raises the original read error.
        if (safeBase != null)
        {
            Parallel.Invoke(
                () => oursBundle = ReadAllSheets(safeOurs, oursAllSheets, readMeta: true),
                () => theirsBundle = ReadAllSheets(safeTheirs, theirsAllSheets.Union(sheetNames).ToList(), readMeta: true),
                () => baseBundle = ReadAllSheets(safeBase, baseAllSheets, readMeta: false)
            );
        }
        else
        {
            Parallel.Invoke(
                () => oursBundle = ReadAllSheets(safeOurs, oursAllSheets, readMeta: true),
                () => theirsBundle = ReadAllSheets(safeTheirs, theirsAllSheets.Union(sheetNames).ToList(), readMeta: true)
            );
        }

        var sheetDiffs = new List<SheetDiff>(sheetNames.Count);
        foreach (var sheet in sheetNames)
        {
            var oursData = oursBundle.Sheets.TryGetValue(sheet, out var od) ? od : new SheetData();
            var theirsData = theirsBundle.Sheets.TryGetValue(sheet, out var td)
                ? td
                : new SheetData();
            SheetData? baseData =
                safeBase != null && baseBundle.Sheets.TryGetValue(sheet, out var bd) ? bd : null;
            sheetDiffs.Add(
                DiffSheets(requireManual, sheet, oursData, theirsData, baseData, theirsHistoryProbe)
            );
        }

        if (safeOurs != oursPath)
            TryDelete(safeOurs);
        if (safeTheirs != theirsPath)
            TryDelete(safeTheirs);
        if (safeBase != null && safeBase != basePath)
            TryDelete(safeBase);

        foreach (var version in sourceVersions) version.EnsureUnchanged("来源");
        targetVersion.EnsureUnchanged("目标");
        return new FileDiff(oursPath, theirsPath, sheetDiffs)
        {
            SourceVersions = sourceVersions.ToArray(),
            TargetVersion = targetVersion,
            SheetChanges = sheetChanges,
            StructuralConflicts = FindDuplicateKeys(oursBundle, "ours")
                .Concat(FindDuplicateKeys(theirsBundle, "theirs"))
                .Concat(FindDuplicateKeys(baseBundle, "base"))
                .Concat(FindInconsistentKeyHeaders(oursBundle, theirsBundle, baseBundle)).ToArray(),
        };
    }

    /// <summary>按 workbook.xml 里 &lt;sheet&gt; 的顺序返回全部 sheet 名，与 EPPlus Workbook.Worksheets 一致。</summary>
    internal static List<string> ReadSheetNames(string xlsxPath)
    {
        using var zip = ZipFile.OpenRead(xlsxPath);
        var workbookPath = ResolveWorkbookPath(zip);
        var entry =
            zip.GetEntry(workbookPath)
            ?? throw new InvalidDataException($"{Path.GetFileName(xlsxPath)} 缺少 {workbookPath}");
        using var stream = entry.Open();
        using var reader = System.Xml.XmlReader.Create(stream);
        var names = new List<string>();
        while (reader.Read())
        {
            if (reader.NodeType == System.Xml.XmlNodeType.Element && reader.LocalName == "sheet")
            {
                var name = reader.GetAttribute("name");
                if (name != null)
                    names.Add(name);
            }
        }
        return names;
    }

    // workbook 部件一般是 xl/workbook.xml，但规范上以 _rels/.rels 的 officeDocument 关系为准
    private static string ResolveWorkbookPath(ZipArchive zip)
    {
        var rels = zip.GetEntry("_rels/.rels");
        if (rels == null)
            return "xl/workbook.xml";
        using var stream = rels.Open();
        using var reader = System.Xml.XmlReader.Create(stream);
        while (reader.Read())
        {
            if (
                reader.NodeType != System.Xml.XmlNodeType.Element
                || reader.LocalName != "Relationship"
            )
                continue;
            var type = reader.GetAttribute("Type") ?? "";
            var target = reader.GetAttribute("Target");
            if (
                type.EndsWith("/officeDocument", StringComparison.Ordinal)
                && !string.IsNullOrEmpty(target)
            )
                return target.TrimStart('/');
        }
        return "xl/workbook.xml";
    }

    private static bool SheetContentEquals(string leftPath, string rightPath, string sheetName)
    {
        var left = ReadAllSheets(leftPath, [sheetName], readMeta: true).Sheets[sheetName];
        var right = ReadAllSheets(rightPath, [sheetName], readMeta: true).Sheets[sheetName];
        if (
            !left.Columns.SequenceEqual(right.Columns, StringComparer.Ordinal)
            || !(left.TypeRow ?? new())
                .OrderBy(x => x.Key)
                .SequenceEqual((right.TypeRow ?? new()).OrderBy(x => x.Key))
            || !(left.LabelRow ?? new())
                .OrderBy(x => x.Key)
                .SequenceEqual((right.LabelRow ?? new()).OrderBy(x => x.Key))
        )
            return false;
        if (left.Rows.Count != right.Rows.Count)
            return false;
        return left
            .Rows.Zip(right.Rows)
            .All(pair => pair.First.SequenceEqual(pair.Second, StringComparer.Ordinal));
    }

    // ── 数据结构 ──────────────────────────────────────────────────────────────

    private struct SheetBundle
    {
        public Dictionary<string, SheetData> Sheets;
    }

    private struct SheetData
    {
        public int PhysicalKeyIndex;
        public List<string> Columns;
        public List<string[]> Rows; // 每行按 Columns 顺序存字符串，避免字典开销
        public Dictionary<string, string> TypeRow;
        public Dictionary<string, string> LabelRow;
    }

    // ── 读取 ──────────────────────────────────────────────────────────────────

    private static SheetBundle ReadAllSheets(string path, List<string> sheetNames, bool readMeta)
    {
        var bundle = new SheetBundle
        {
            Sheets = new Dictionary<string, SheetData>(sheetNames.Count),
        };

        var sheetRows = LoadSheetRows(path, sheetNames);
        foreach (var sheetName in sheetNames)
        {
            var allRows = sheetRows[sheetName];

            if (allRows.Count < 2)
            {
                bundle.Sheets[sheetName] = new SheetData
                {
                    Columns = [],
                    Rows = [],
                    TypeRow = new(),
                    LabelRow = new(),
                };
                continue;
            }

            // 行2（index 1）= 列名；行3（index 2）= type；行4（index 3）= label；行5+（index 4+）= 数据
            var row2 = allRows[1];
            var row3 = allRows.Count > 2 ? allRows[2] : null;
            var row4 = allRows.Count > 3 ? allRows[3] : null;

            // 按列字母排序构建有序列表（A,B,...,Z,AA,AB,...）
            var colEntries = row2.Where(kv => !string.IsNullOrEmpty(kv.Value?.ToString()))
                .Select(kv => (letter: kv.Key, name: CanonicalHeader(kv.Value!.ToString()!)))
                .OrderBy(x => x.letter.Length)
                .ThenBy(x => x.letter)
                .ToList();

            var columns = colEntries.Select(x => x.name).ToList();
            var typeRow = new Dictionary<string, string>(
                readMeta ? columns.Count : 0,
                StringComparer.Ordinal
            );
            var labelRow = new Dictionary<string, string>(
                readMeta ? columns.Count : 0,
                StringComparer.Ordinal
            );

            if (readMeta)
            {
                foreach (var (letter, name) in colEntries)
                {
                    typeRow[name] =
                        row3 != null && row3.TryGetValue(letter, out var t)
                            ? t?.ToString() ?? string.Empty
                            : string.Empty;
                    labelRow[name] =
                        row4 != null && row4.TryGetValue(letter, out var l)
                            ? l?.ToString() ?? string.Empty
                            : string.Empty;
                }
            }

            // 数据从第5行起（allRows index 4+）
            var rows = new List<string[]>(Math.Max(0, allRows.Count - 4));
            for (int i = 4; i < allRows.Count; i++)
            {
                var raw = allRows[i];
                var row = new string[colEntries.Count];
                for (int j = 0; j < colEntries.Count; j++)
                {
                    var letter = colEntries[j].letter;
                    row[j] = raw.TryGetValue(letter, out var v)
                        ? v?.ToString() ?? string.Empty
                        : string.Empty;
                }
                rows.Add(row);
            }

            bundle.Sheets[sheetName] = new SheetData
            {
                PhysicalKeyIndex = ConflictKeyColumn.FindIndex(colEntries),
                Columns = columns,
                Rows = rows,
                TypeRow = typeRow,
                LabelRow = labelRow,
            };
        }
        return bundle;
    }

    /// <summary>
    /// 读出各 sheet 的行（第 i 项 = 第 i+1 行，key 为列字母，只含非空格）。
    /// 优先 XmlReader 单遍读（FastIndexScan，Item.xlsx 约 0.6s，与 MiniExcel 取值逐格一致，
    /// 而 MiniExcel 与 EPPlus 已对 475 张真实表对拍一致）；遇到它没把握的结构整文件回退 EPPlus（约 6s）。
    /// </summary>
    private static Dictionary<string, List<IDictionary<string, object>>> LoadSheetRows(
        string path,
        List<string> sheetNames
    )
    {
        var sheetLabel = string.Join(",", sheetNames);
        try
        {
            var available = ReadSheetNames(path);
            var missing = sheetNames.FirstOrDefault(s => !available.Contains(s));
            if (missing != null)
            {
                sheetLabel = missing;
                throw new InvalidOperationException($"缺少 Sheet '{missing}'");
            }

            var wanted = new HashSet<string>(sheetNames, StringComparer.Ordinal);
            var result = sheetNames.ToDictionary(
                s => s,
                _ => new List<IDictionary<string, object>>(),
                StringComparer.Ordinal
            );
            var letters = new List<string>();
            try
            {
                ExcelIndex.FastIndexScan.Scan(
                    path,
                    wanted.Contains,
                    (sheet, value, row, col) =>
                    {
                        var rows = result[sheet];
                        while (rows.Count < row)
                            rows.Add(new Dictionary<string, object>(StringComparer.Ordinal));
                        while (letters.Count < col)
                            letters.Add(ExcelCellAddress.GetColumnLetter(letters.Count + 1));
                        rows[row - 1][letters[col - 1]] = value;
                    }
                );
                return result;
            }
            catch (NotSupportedException)
            {
                using var pkg = OpenPackage(path);
                return sheetNames.ToDictionary(
                    s => s,
                    s => ReadRows(pkg.Workbook.Worksheets[s]!),
                    StringComparer.Ordinal
                );
            }
        }
        catch (Exception ex)
        {
            throw new InvalidDataException(
                $"读取 Excel 文件 '{path}' 的 Sheet '{sheetLabel}' 失败。",
                ex
            );
        }
    }

    private static ExcelPackage OpenPackage(string path)
    {
        try
        {
            return new ExcelPackage(new FileInfo(path));
        }
        catch (Exception ex)
        {
            throw new InvalidDataException($"读取 Excel 文件 '{path}' 失败。", ex);
        }
    }

    // 产出与旧 MiniExcel.Query(useHeaderRow:false) 同形的数据：第 i 项 = 第 i+1 行，key 为列字母，跳过空格
    private static List<IDictionary<string, object>> ReadRows(ExcelWorksheet ws)
    {
        var rows = new List<IDictionary<string, object>>();
        if (ws.Dimension == null)
            return rows;
        var endRow = ws.Dimension.End.Row;
        var endCol = ws.Dimension.End.Column;
        var raw = ws.Cells[1, 1, endRow, endCol].Value;
        var values =
            raw as object?[,]
            ?? new[,]
            {
                { raw },
            }; // 1×1 区域 EPPlus 返回标量
        var letters = new string[endCol];
        for (var c = 0; c < endCol; c++)
            letters[c] = ExcelCellAddress.GetColumnLetter(c + 1);
        for (var r = 0; r < values.GetLength(0); r++)
        {
            var row = new Dictionary<string, object>(StringComparer.Ordinal);
            for (var c = 0; c < values.GetLength(1); c++)
            {
                if (values[r, c] is { } v)
                    row[letters[c]] = v;
            }
            rows.Add(row);
        }
        return rows;
    }

    public static IReadOnlyList<string> GetStructuralConflicts(string path)
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        return FindDuplicateKeys(ReadAllSheets(path, ReadSheetNames(path).Where(IsConflictSheet).ToList(), readMeta: false), Path.GetFileName(path)).ToArray();
    }

    internal static string CanonicalHeader(string name) =>
        string.Equals(name.Trim(), "id", StringComparison.OrdinalIgnoreCase) ? "id" : name;

    internal static bool IsConflictSheet(string name) => !name.StartsWith('#');

    private static IEnumerable<string> FindDuplicateKeys(SheetBundle bundle, string side)
    {
        foreach (var (name, sheet) in bundle.Sheets)
        {
            if (sheet.PhysicalKeyIndex < 0 && (sheet.Columns.Count > 0 || sheet.Rows.Count > 0))
                yield return $"{side} / {name}: 缺少可识别的主键表头";
            if ((sheet.Columns?.Count(column => column == "id") ?? 0) > 1)
                yield return $"{side} / {name}: 存在多个大小写等价的 id 表头";
            if (sheet.Columns != null && sheet.PhysicalKeyIndex >= 0
                && sheet.PhysicalKeyIndex < sheet.Columns.Count)
            {
                var keyHeader = sheet.Columns[sheet.PhysicalKeyIndex];
                if (sheet.Columns.Where((_, index) => index != sheet.PhysicalKeyIndex)
                    .Any(column => string.Equals(column, keyHeader, StringComparison.OrdinalIgnoreCase)))
                    yield return $"{side} / {name}: 主键表头「{keyHeader}」与其他表头大小写等价";
            }
            BuildKeyIndex(sheet.Rows, sheet.PhysicalKeyIndex, out var duplicates);
            foreach (var key in duplicates)
                yield return $"{side} / {name}: 重复 key「{key}」";
        }
    }

    private static IEnumerable<string> FindInconsistentKeyHeaders(params SheetBundle[] bundles)
    {
        var names = bundles.SelectMany(bundle => bundle.Sheets.Keys).Distinct(StringComparer.Ordinal);
        foreach (var name in names)
        {
            var headers = new List<string>();
            foreach (var bundle in bundles)
            {
                if (!bundle.Sheets.TryGetValue(name, out var sheet) || sheet.Columns == null
                    || sheet.PhysicalKeyIndex < 0 || sheet.PhysicalKeyIndex >= sheet.Columns.Count)
                    continue;
                headers.Add(sheet.Columns[sheet.PhysicalKeyIndex]);
            }
            if (headers.Distinct(StringComparer.OrdinalIgnoreCase).Skip(1).Any())
                yield return $"{name}: 三方主键表头不一致：{string.Join(" / ", headers)}";
        }
    }

    private static SheetBundle ReadSemanticBundle(string path)
    {
        using var package = new ExcelPackage(new FileInfo(path));
        var sheetNames = package.Workbook.Worksheets.Select(sheet => sheet.Name).Where(IsConflictSheet).ToList();
        return ReadAllSheets(path, sheetNames, readMeta: true);
    }

    private static Dictionary<string, string>? ReadSemanticAtoms(SheetBundle bundle, string path)
    {
        var sheetNames = bundle.Sheets.Keys;
        if (FindDuplicateKeys(bundle, Path.GetFileName(path)).Any())
            return null;
        var atoms = new Dictionary<string, string>(StringComparer.Ordinal);

        foreach (var sheetName in sheetNames)
        {
            var sheet = bundle.Sheets[sheetName];
            AddAtom(atoms, "sheet", sheetName, "present");
            AddAtom(atoms, "columns", sheetName, JsonSerializer.Serialize(sheet.Columns ?? []));

            foreach (var column in sheet.Columns ?? [])
            {
                AddAtom(
                    atoms,
                    "type",
                    sheetName,
                    column,
                    sheet.TypeRow?.GetValueOrDefault(column, string.Empty) ?? string.Empty
                );
                AddAtom(
                    atoms,
                    "label",
                    sheetName,
                    column,
                    sheet.LabelRow?.GetValueOrDefault(column, string.Empty) ?? string.Empty
                );
            }

            var keyIndex = sheet.PhysicalKeyIndex;
            for (var rowIndex = 0; rowIndex < (sheet.Rows?.Count ?? 0); rowIndex++)
            {
                var row = sheet.Rows![rowIndex];
                var rowKey =
                    keyIndex >= 0 && keyIndex < row.Length && !string.IsNullOrEmpty(row[keyIndex])
                        ? row[keyIndex]
                        : $"#row:{rowIndex}";
                AddAtom(atoms, "row", sheetName, rowKey, "present");
                for (var columnIndex = 0; columnIndex < (sheet.Columns?.Count ?? 0); columnIndex++)
                {
                    AddAtom(
                        atoms,
                        "cell",
                        sheetName,
                        rowKey,
                        sheet.Columns![columnIndex],
                        columnIndex < row.Length ? row[columnIndex] : string.Empty
                    );
                }
            }
        }

        return atoms;
    }

    private static void AddAtom(Dictionary<string, string> atoms, params string[] parts)
    {
        var key = JsonSerializer.Serialize(parts[..^1]);
        atoms[key] = parts[^1];
    }

    // ── Diff ──────────────────────────────────────────────────────────────────

    private static SheetDiff DiffSheets(
        bool requireManual,
        string sheetName,
        SheetData ours,
        SheetData theirs,
        SheetData? baseData,
        Func<string, string, string, string, bool>? theirsHistoryProbe
    )
    {
        var oursColumns = (ours.Columns ?? []).ToList();
        var theirsColumns = (theirs.Columns ?? []).ToList();

        if (oursColumns.Count == 0 && theirsColumns.Count == 0)
            return new SheetDiff(sheetName, [])
            {
                TypeRow = ours.TypeRow ?? new(),
                LabelRow = ours.LabelRow ?? new(),
                AllColumns = [],
            };

        var oursKeyCol =
            ours.PhysicalKeyIndex >= 0 && ours.PhysicalKeyIndex < oursColumns.Count
                ? oursColumns[ours.PhysicalKeyIndex]
                : null;
        var theirsKeyCol =
            theirs.PhysicalKeyIndex >= 0 && theirs.PhysicalKeyIndex < theirsColumns.Count
                ? theirsColumns[theirs.PhysicalKeyIndex]
                : null;
        if (oursKeyCol != null && theirsKeyCol != null
            && string.Equals(oursKeyCol, theirsKeyCol, StringComparison.OrdinalIgnoreCase))
            theirsColumns[theirs.PhysicalKeyIndex] = oursKeyCol;
        var allCols = MergeColumnOrder(oursColumns, theirsColumns);
        var keyCol = oursKeyCol ?? theirsKeyCol ?? (allCols.Count > 1 ? allCols[1] : allCols[0]);

        int oursKeyIdx = ours.PhysicalKeyIndex;
        int theirsKeyIdx = theirs.PhysicalKeyIndex;

        var oursColIdxMap = BuildColIndexMap(allCols, oursColumns);
        var theirsColIdxMap = BuildColIndexMap(allCols, theirsColumns);

        var oursDict = BuildKeyIndex(ours.Rows, oursKeyIdx, out var oursDuplicates);
        var theirsDict = BuildKeyIndex(theirs.Rows, theirsKeyIdx, out var theirsDuplicates);

        // base 数据（三方对比用）
        Dictionary<string, int>? baseDict = null;
        List<string> baseDuplicates = [];
        int[] baseColIdxMap = [];
        var baseColumns = baseData?.Columns?.ToList() ?? [];
        if (baseData is { Rows: { Count: > 0 } } bd)
        {
            var baseKeyIdx = bd.PhysicalKeyIndex;
            if (baseKeyIdx >= 0 && baseKeyIdx < baseColumns.Count
                && string.Equals(baseColumns[baseKeyIdx], keyCol, StringComparison.OrdinalIgnoreCase))
                baseColumns[baseKeyIdx] = keyCol;
            baseDict = BuildKeyIndex(bd.Rows, baseKeyIdx, out baseDuplicates);
            baseColIdxMap = BuildColIndexMap(allCols, baseColumns);
        }

        var rows = new List<RowConflict>(oursDict.Count + theirsDict.Count / 4);
        var duplicateKeys = oursDuplicates
            .Concat(theirsDuplicates)
            .Concat(baseDuplicates)
            .Distinct(StringComparer.Ordinal)
            .OrderBy(x => x)
            .ToList();

        foreach (var (key, oursRowIdx) in oursDict)
        {
            var oursRow = ours.Rows[oursRowIdx];

            if (theirsDict.TryGetValue(key, out int theirsRowIdx))
            {
                var theirsRow = theirs.Rows[theirsRowIdx];
                var cells = DiffRow(oursRow, theirsRow, allCols, oursColIdxMap, theirsColIdxMap);

                if (cells.Count == 0)
                {
                    var rowDict = MakeRowDict(oursRow, oursColumns);
                    rows.Add(
                        new RowConflict
                        {
                            SheetName = sheetName,
                            RowKey = key,
                            DiffType = RowDiffType.Same,
                            AllColumns = allCols,
                            OursFullRow = rowDict,
                            TheirsFullRow = rowDict,
                            OursRowIndex = oursRowIdx,
                            TheirsRowIndex = theirsRowIdx,
                        }
                    );
                }
                else
                {
                    // 三方对比：有 base 行时对每个冲突格预选
                    string[]? baseRow = null;
                    if (baseDict != null && baseDict.TryGetValue(key, out int baseRowIdx))
                        baseRow = baseData!.Value.Rows[baseRowIdx];

                    ApplyBasePreselect(
                        cells,
                        oursRow,
                        theirsRow,
                        baseRow,
                        oursColIdxMap,
                        theirsColIdxMap,
                        baseColIdxMap,
                        allCols,
                        requireManual,
                        sheetName,
                        key,
                        theirsHistoryProbe
                    );

                    rows.Add(
                        new RowConflict
                        {
                            SheetName = sheetName,
                            RowKey = key,
                            DiffType = RowDiffType.Modified,
                            AllColumns = allCols,
                            OursFullRow = MakeRowDict(oursRow, oursColumns),
                            TheirsFullRow = MakeRowDict(theirsRow, theirsColumns),
                            OursRowIndex = oursRowIdx,
                            TheirsRowIndex = theirsRowIdx,
                        }.WithCells(cells)
                    );
                }
            }
            else
            {
                // 三方推断：base 里有这行 → B 删除；没有 → A 新增
                var oursOnlyOrigin =
                    baseDict != null && baseDict.ContainsKey(key)
                        ? RowOrigin.DeletedByTheirs
                        : RowOrigin.AddedByOurs;
                // B 删除 → 默认接受删除（THEIRS）；A 新增 → 默认保留（OURS）
                var oursOnlyDefault =
                    oursOnlyOrigin == RowOrigin.DeletedByTheirs
                        ? ConflictChoice.Theirs
                        : ConflictChoice.Ours;

                rows.Add(
                    new RowConflict
                    {
                        SheetName = sheetName,
                        RowKey = key,
                        DiffType = RowDiffType.OnlyOurs,
                        AllColumns = allCols,
                        OursFullRow = MakeRowDict(oursRow, oursColumns),
                        TheirsFullRow = null,
                        DefaultRowChoice = oursOnlyDefault,
                        RequireExplicitRowChoice = oursOnlyOrigin == RowOrigin.DeletedByTheirs
                            && baseDict != null && baseDict.TryGetValue(key, out var baseIndex)
                            && !RowsEqual(oursRow, oursColumns, baseData!.Value.Rows[baseIndex], baseColumns),
                        OursRowIndex = oursRowIdx,
                        TheirsRowIndex = -1,
                        Origin = oursOnlyOrigin,
                    }
                );
            }
        }

        foreach (var (key, theirsRowIdx) in theirsDict)
        {
            if (oursDict.ContainsKey(key))
                continue;
            var theirsRow = theirs.Rows[theirsRowIdx];
            // 三方推断：base 里有这行 → A 删除；没有 → B 新增
            var theirsOnlyOrigin =
                baseDict != null && baseDict.ContainsKey(key)
                    ? RowOrigin.DeletedByOurs
                    : RowOrigin.AddedByTheirs;
            // A 删除 → 默认接受删除（OURS，不包含此行）；B 新增 → 默认保留（THEIRS）
            var theirsOnlyDefault =
                theirsOnlyOrigin == RowOrigin.DeletedByOurs
                    ? ConflictChoice.Ours
                    : ConflictChoice.Theirs;

            rows.Add(
                new RowConflict
                {
                    SheetName = sheetName,
                    RowKey = key,
                    DiffType = RowDiffType.OnlyTheirs,
                    AllColumns = allCols,
                    OursFullRow = null,
                    TheirsFullRow = MakeRowDict(theirsRow, theirsColumns),
                    DefaultRowChoice = theirsOnlyDefault,
                    RequireExplicitRowChoice = theirsOnlyOrigin == RowOrigin.DeletedByOurs
                        && baseDict != null && baseDict.TryGetValue(key, out var baseIndex)
                        && !RowsEqual(theirsRow, theirsColumns, baseData!.Value.Rows[baseIndex], baseColumns),
                    OursRowIndex = -1,
                    TheirsRowIndex = theirsRowIdx,
                    Origin = theirsOnlyOrigin,
                }
            );
        }

        // TypeRow / LabelRow：THEIRS 优先填充（新列），OURS 覆盖（已有列）
        // 这样 Apply 阶段 EnsureNewColsMeta 能正确填入 THEIRS 新增列的 type/label
        var mergedType = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var kv in theirs.TypeRow ?? new())
            mergedType[kv.Key] = kv.Value;
        foreach (var kv in ours.TypeRow ?? new())
            mergedType[kv.Key] = kv.Value;

        var mergedLabel = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var kv in theirs.LabelRow ?? new())
            mergedLabel[kv.Key] = kv.Value;
        foreach (var kv in ours.LabelRow ?? new())
            mergedLabel[kv.Key] = kv.Value;

        return new SheetDiff(sheetName, rows)
        {
            TypeRow = mergedType,
            LabelRow = mergedLabel,
            AllColumns = allCols,
            DuplicateKeys = duplicateKeys,
        };
    }

    private static bool RowsEqual(string[] left, List<string> leftColumns, string[] right, List<string> rightColumns)
    {
        var columns = leftColumns.Union(rightColumns, StringComparer.Ordinal).ToList();
        var leftMap = BuildColIndexMap(columns, leftColumns);
        var rightMap = BuildColIndexMap(columns, rightColumns);
        return DiffRow(left, right, columns, leftMap, rightMap).Count == 0;
    }

    // 三方对比：根据 base 行对 cells 中的每个格预选——
    // 只有 ours 改了 → 选 Ours；只有 theirs 改了 → 选 Theirs；双方都改了 → 不标 IsExplicit
    private static void ApplyBasePreselect(
        List<CellConflict> cells,
        string[] oursRow,
        string[] theirsRow,
        string[]? baseRow,
        int[] oursColIdxMap,
        int[] theirsColIdxMap,
        int[] baseColIdxMap,
        List<string> allCols,
        bool requireManual,
        string sheetName,
        string rowKey,
        Func<string, string, string, string, bool>? theirsHistoryProbe
    )
    {
        if (baseRow == null)
            return;

        // 建立 colName → allCols 下标映射，避免每次线性搜索
        var colPosMap = new Dictionary<string, int>(allCols.Count, StringComparer.Ordinal);
        for (int i = 0; i < allCols.Count; i++)
            colPosMap[allCols[i]] = i;

        foreach (var cell in cells)
        {
            if (!colPosMap.TryGetValue(cell.ColName, out int ai))
                continue;

            int oi = oursColIdxMap[ai];
            int ti = theirsColIdxMap[ai];
            int bi = baseColIdxMap.Length > ai ? baseColIdxMap[ai] : -1;

            var oursVal = oi >= 0 && oi < oursRow.Length ? oursRow[oi] : string.Empty;
            var theirsVal = ti >= 0 && ti < theirsRow.Length ? theirsRow[ti] : string.Empty;
            var baseVal = bi >= 0 && bi < baseRow.Length ? baseRow[bi] : string.Empty;

            bool oursChanged = !string.Equals(oursVal, baseVal, StringComparison.Ordinal);
            bool theirsChanged = !string.Equals(theirsVal, baseVal, StringComparison.Ordinal);

            // 合并方向是 theirs → ours。正常单边修改直接采纳改动侧；
            // 仅当对侧实际历史证明“曾变更又回到 base”时暂停，避免 ItemBuild 式意图吞没。
            if (oursChanged && !theirsChanged)
            {
                cell.Choice = ConflictChoice.Ours;
                cell.BaseValue = baseVal;
                cell.IsRevertSuspect =
                    theirsHistoryProbe?.Invoke(sheetName, rowKey, cell.ColName, baseVal) == true;
                cell.IsExplicit = !cell.IsRevertSuspect;
            }
            else if (theirsChanged && !oursChanged)
            {
                cell.Choice = ConflictChoice.Theirs;
                cell.IsExplicit = true;
            }
            // 双方都改了：保持默认（Choice=Ours, IsExplicit=false），让用户手动处理
        }
    }

    private static Dictionary<string, int> BuildKeyIndex(
        List<string[]> rows,
        int keyColIdx,
        out List<string> duplicates
    )
    {
        var dict = new Dictionary<string, int>(rows.Count, StringComparer.Ordinal);
        var duplicateSet = new HashSet<string>(StringComparer.Ordinal);
        if (keyColIdx < 0)
        {
            duplicates = [];
            return dict;
        }
        for (int i = 0; i < rows.Count; i++)
        {
            var key = keyColIdx < rows[i].Length ? rows[i][keyColIdx] : string.Empty;
            if (string.IsNullOrEmpty(key))
                continue;
            if (!dict.TryAdd(key, i))
                duplicateSet.Add(key);
        }
        duplicates = duplicateSet.ToList();
        return dict;
    }

    private static IDictionary<string, object?> MakeRowDict(string[] row, List<string> columns)
    {
        var dict = new Dictionary<string, object?>(columns.Count, StringComparer.Ordinal);
        for (int i = 0; i < columns.Count; i++)
            dict[columns[i]] = i < row.Length ? (object?)row[i] : null;
        return dict;
    }

    // 预建 allCols[i] → source 列下标的映射数组（-1 表示 source 中不存在该列）
    private static int[] BuildColIndexMap(List<string> allCols, List<string> sourceCols)
    {
        var map = new int[allCols.Count];
        // sourceCols 建反向字典，O(1) 查找
        var srcIdx = new Dictionary<string, int>(sourceCols.Count, StringComparer.Ordinal);
        for (int i = 0; i < sourceCols.Count; i++)
            srcIdx[sourceCols[i]] = i;
        for (int i = 0; i < allCols.Count; i++)
            map[i] = srcIdx.TryGetValue(allCols[i], out var idx) ? idx : -1;
        return map;
    }

    private static List<CellConflict> DiffRow(
        string[] oursRow,
        string[] theirsRow,
        List<string> allCols,
        int[] oursColIdxMap,
        int[] theirsColIdxMap
    )
    {
        var result = new List<CellConflict>();
        for (int i = 0; i < allCols.Count; i++)
        {
            int oi = oursColIdxMap[i];
            int ti = theirsColIdxMap[i];

            var oursStr = oi >= 0 && oi < oursRow.Length ? oursRow[oi] : string.Empty;
            var theirsStr = ti >= 0 && ti < theirsRow.Length ? theirsRow[ti] : string.Empty;

            if (string.Equals(oursStr, theirsStr, StringComparison.Ordinal))
                continue;

            result.Add(
                new CellConflict
                {
                    ColName = allCols[i],
                    OursValue = oursStr.Length > 0 ? oursStr : null,
                    TheirsValue = theirsStr.Length > 0 ? theirsStr : null,
                    Choice = ConflictChoice.Ours,
                }
            );
        }
        return result;
    }

    private static List<string> MergeColumnOrder(List<string> oursKeys, List<string> theirsKeys)
    {
        if (theirsKeys.Count == 0)
            return oursKeys.ToList();
        if (oursKeys.Count == 0)
            return theirsKeys.ToList();

        var result = oursKeys.ToList();
        var oursSet = new HashSet<string>(oursKeys, StringComparer.Ordinal);
        var insertPos = 0;

        for (int ti = 0; ti < theirsKeys.Count; ti++)
        {
            var col = theirsKeys[ti];
            if (oursSet.Contains(col))
            {
                insertPos = result.IndexOf(col) + 1;
            }
            else
            {
                result.Insert(insertPos, col);
                oursSet.Add(col);
                insertPos++;
            }
        }
        return result;
    }

    // ── XML 修复 ──────────────────────────────────────────────────────────────

    private static string EnsureXmlNamespace(string path)
    {
        const string rNs =
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";
        const string rPrefix = "r:";

        bool needsFix = false;
        using (var zip = ZipFile.OpenRead(path))
        {
            foreach (var entry in zip.Entries)
            {
                if (
                    !entry.FullName.StartsWith("xl/worksheets/") || !entry.FullName.EndsWith(".xml")
                )
                    continue;
                using var stream = entry.Open();
                using var reader = new StreamReader(stream, Encoding.UTF8);
                // sheet XML 往往整个文件就一行，ReadLine 会把大表几百 MB 读成一个字符串；根标签一定在开头
                var head = new char[8192];
                var firstLine = new string(head, 0, reader.ReadBlock(head, 0, head.Length));
                if (firstLine.Contains(rPrefix) && !firstLine.Contains(rNs))
                {
                    needsFix = true;
                    break;
                }
            }
        }

        if (!needsFix)
            return path;

        var tmpPath = Path.Combine(
            Path.GetTempPath(),
            "NumDesExcelDiff",
            Path.GetFileNameWithoutExtension(path) + "_fixed_" + Path.GetRandomFileName() + ".xlsx"
        );
        Directory.CreateDirectory(Path.GetDirectoryName(tmpPath)!);
        File.Copy(path, tmpPath, overwrite: true);

        using (var zip = ZipFile.Open(tmpPath, ZipArchiveMode.Update))
        {
            foreach (var entry in zip.Entries.ToList())
            {
                if (
                    !entry.FullName.StartsWith("xl/worksheets/") || !entry.FullName.EndsWith(".xml")
                )
                    continue;
                string xml;
                using (var stream = entry.Open())
                using (var reader = new StreamReader(stream, Encoding.UTF8))
                    xml = reader.ReadToEnd();

                if (!xml.Contains(rNs) && xml.Contains(rPrefix))
                    xml = Regex.Replace(xml, @"(<worksheet\b)", $"$1 {rNs}", RegexOptions.None);

                entry.Delete();
                var newEntry = zip.CreateEntry(entry.FullName, CompressionLevel.Fastest);
                using var writeStream = newEntry.Open();
                var bytes = Encoding.UTF8.GetBytes(xml);
                writeStream.Write(bytes, 0, bytes.Length);
            }
        }

        return tmpPath;
    }

    private static void TryDelete(string path)
    {
        try
        {
            File.Delete(path);
        }
        catch (Exception ex)
        {
            PluginLog.Write($"[ExcelConflictDiffer] 删除临时文件失败（非致命）: {ex.Message}");
        }
    }
}

file static class RowConflictExt
{
    internal static RowConflict WithCells(this RowConflict row, List<CellConflict> cells)
    {
        foreach (var c in cells)
            row.Cells.Add(c);
        return row;
    }
}
