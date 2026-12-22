using static NumDesTools.AutoInsert.ActivityServerTemplates;
using Excel = Microsoft.Office.Interop.Excel;

namespace NumDesTools.AutoInsert;

internal static class ActivityServerSync
{
    private const string SheetName = "_活动模板同步_v1";
    private const string Marker = "NumDesTools.ActivityServer.v1:";
    private const string CsvName = "活动版本速览.csv";

    private static string Text(object? value) =>
        Convert.ToString(value, CultureInfo.InvariantCulture) ?? "";

    internal static Dictionary<string, List<string>> Defaults(Excel.Workbook book)
    {
        Excel.Worksheet sheet = book.Worksheets["活动枚举"];
        var table = sheet.ListObjects["活动枚举"];
        var header = table.HeaderRowRange;
        int first = header.Row + 1;
        int last = sheet.Cells[sheet.Rows.Count, header.Column].End[Excel.XlDirection.xlUp].Row;
        if (last < first)
            throw new InvalidDataException("活动枚举为空");
        Excel.Range range = sheet.Cells[first, header.Column];
        return ActivityDataUpdateHelper.BuildActivityEnumDefaults(
            (object[,])header.Value2,
            (object[,])range.Resize[last - first + 1, header.Columns.Count].Value2
        );
    }

    internal static string Run(Excel.Workbook book)
    {
        if (
            book.ReadOnly
            || string.IsNullOrEmpty(book.Path)
            || book.Name.EndsWith("-旧.xlsm", StringComparison.OrdinalIgnoreCase)
        )
            throw new InvalidOperationException("请打开可编辑的新版活动服务端表");
        Excel.Worksheet sheet = book.Worksheets["活动模板"];
        var table = sheet.ListObjects["活动模板"];
        if (
            table.Range.Row != 1
            || table.Range.Column != 1
            || table.ShowTotals
            || table.Range.Columns.Count is not (9 or 15)
        )
            throw new InvalidDataException("活动模板须从 A1 开始，9 或 15 列且无汇总行");
        // The physical sheet may extend past the ListObject (including manually appended rows).
        int last = sheet.UsedRange.Row + sheet.UsedRange.Rows.Count - 1;
        Excel.Range area = sheet.Range["A1", "O" + last];
        object[,] data = area.Value2;
        object[,] formulas = area.Formula;
        var formulaColumns = new Dictionary<string, HashSet<int>>();
        bool extend = Enumerable.Range(10, 6).All(i => data[1, i] == null);
        for (int j = 1; j <= (extend ? 9 : 15); j++)
            if (Text(data[1, j]) != Headers[j - 1])
                throw new InvalidDataException("活动模板列不符：" + Headers[j - 1]);
        var existing = new Dictionary<string, string[]>();
        var locations = new Dictionary<string, int>();
        for (int i = 2; i <= last; i++)
        {
            var row = Enumerable.Range(1, 15).Select(j => Text(data[i, j])).ToArray();
            if (row[0] == "" || extend && row.Skip(9).Any(x => x != ""))
                throw new InvalidDataException($"活动模板第{i}行缺 ID 或扩展区域有数据");
            existing.Add(row[0], row);
            locations.Add(row[0], i);
            for (int j = 1; j <= 15; j++)
            {
                if (formulas[i, j] is not string text || !text.StartsWith('='))
                    continue;
                if (!formulaColumns.TryGetValue(row[0], out var columns))
                    formulaColumns[row[0]] = columns = new();
                columns.Add(j - 1);
            }
        }
        Excel.Worksheet? ledger = null;
        foreach (Excel.Worksheet ws in book.Worksheets)
            if (ws.Name == SheetName)
                ledger = ws;
        var csvPath = Path.Combine(book.Path, CsvName);
        bool useCsv = File.Exists(csvPath);
        string marker = Marker + (useCsv ? "csv" : "local");
        var previous = new Dictionary<string, Baseline>();
        if (ledger != null)
        {
            object[,] values = ledger
                .Range["A1", "A" + Math.Max(2, ledger.UsedRange.Rows.Count)]
                .Value2;
            if (Text(values[1, 1]) == Marker + "csv" && !useCsv)
                marker = Marker + "csv"; // Retain the last snapshot's provenance offline.
            if (Text(values[1, 1]) != marker && Text(values[1, 1]) != Marker + "local")
                throw new InvalidDataException("同步表标记不符");
            previous = Deserialize(
                Enumerable
                    .Range(2, values.GetLength(0) - 1)
                    .Select(i => Text(values[i, 1]))
                    .Where(x => x != "")
            );
        }
        using var reader = useCsv ? File.OpenText(csvPath) : null;
        var snapshot = reader == null ? null : ReadSnapshot(reader);
        var plan = Catalog.Load(book.Path).Plan(existing, Defaults(book), snapshot);
        var batch = Compare(
            existing,
            plan.Rows,
            previous,
            partialSnapshot: useCsv,
            formulaColumns: formulaColumns
        );
        var append = batch
            .Changes.Where(x => !existing.ContainsKey(x.Key) && x.Value.Values.Length != 0)
            .ToArray();
        var edits = batch
            .Changes.Where(x => existing.ContainsKey(x.Key))
            .SelectMany(x =>
                Enumerable
                    .Range(0, 15)
                    .Where(j => existing[x.Key][j] != x.Value.Values[j])
                    .Select(j => (Row: locations[x.Key], Column: j + 1, Value: x.Value.Values[j]))
            )
            .ToArray();
        foreach (var edit in edits)
            if (sheet.Cells[edit.Row, edit.Column].HasFormula)
                throw new InvalidDataException($"第{edit.Row}行含人工公式，未写入");
        var summary = string.Join(
            "，",
            batch.Changes.Values.GroupBy(x => x.Status).Select(g => $"{g.Key} {g.Count()}")
        );
        var issues = batch
            .Changes.Where(x => x.Value.Status.Contains("冲突") || x.Value.Status == "来源移除")
            .Select(x => x.Key + " " + x.Value.Status)
            .Concat(plan.Warnings);
        var report =
            $"追加 {append.Length} 行，修改 {edits.Length} 格。{summary}\n"
            + string.Join("\n", issues);
        var app = book.Application;
        var events = app.EnableEvents;
        try
        {
            app.EnableEvents = false;
            batch.Apply(
                () =>
                {
                    if (extend)
                        sheet.Range["J1", "O1"].Value2 = Matrix([Headers.Skip(9).ToArray()]);
                    int end = last + append.Length;
                    if (table.Range.Rows.Count != end || table.Range.Columns.Count != 15)
                        table.Resize(sheet.Range["A1", "O" + end]);
                    if (append.Length > 0)
                    {
                        var target = sheet.Range["A" + (last + 1), "O" + end];
                        target.NumberFormat = "@";
                        target.Value2 = Matrix(append.Select(x => x.Value.Values).ToArray());
                    }
                    foreach (var edit in edits)
                    {
                        Excel.Range cell = sheet.Cells[edit.Row, edit.Column];
                        cell.NumberFormat = "@";
                        cell.Value2 = edit.Value;
                    }
                    object[,] actual = sheet.Range["A1", "O" + end].Value2;
                    for (int i = 1; i <= end; i++)
                    {
                        var expected =
                            i == 1 ? Headers
                            : i > last ? append[i - last - 1].Value.Values
                            : batch.Changes.GetValueOrDefault(Text(data[i, 1]))?.Values
                                ?? existing[Text(data[i, 1])];
                        for (int j = 1; j <= 15; j++)
                            if (Text(actual[i, j]) != expected[j - 1])
                                throw new IOException($"活动模板第{i}行第{j}列读回不符");
                    }
                },
                payload =>
                {
                    // Same workbook/save boundary: no external checkpoint can get ahead of the saved data.
                    if (ledger == null)
                    {
                        ledger = book.Worksheets.Add(After: book.Worksheets[book.Worksheets.Count]);
                        ledger.Name = SheetName;
                        ledger.Visible = Excel.XlSheetVisibility.xlSheetVeryHidden;
                    }
                    var lines = payload.Prepend(marker).ToArray();
                    var target = ledger.Range["A1", "A" + lines.Length];
                    if (
                        lines.Length > 1
                        && ((object[,])target.Value2)
                            .Cast<object>()
                            .Select(Text)
                            .SequenceEqual(lines)
                    )
                        return;
                    var before = target.Value2;
                    try
                    {
                        target.NumberFormat = "@";
                        target.Value2 = Matrix(lines.Select(x => new[] { x }).ToArray());
                        if (
                            lines.Length > 1
                            && !((object[,])target.Value2)
                                .Cast<object>()
                                .Select(Text)
                                .SequenceEqual(lines)
                        )
                            throw new IOException("基线读回不符");
                    }
                    catch
                    {
                        target.Value2 = before;
                        throw;
                    }
                }
            );
        }
        finally
        {
            app.EnableEvents = events;
        }
        return "请保存工作簿，数据和基线一起生效。\n" + report;
    }

    private static object[,] Matrix(string[][] rows)
    {
        var data = new object[rows.Length, rows[0].Length];
        for (int i = 0; i < rows.Length; i++)
        for (int j = 0; j < rows[i].Length; j++)
            data[i, j] = rows[i][j];
        return data;
    }
}
