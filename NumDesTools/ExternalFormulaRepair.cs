namespace NumDesTools;

internal interface IFormulaEditSeries
{
    string Formula { get; set; }
}

internal interface IFormulaEditSheet
{
    string Name { get; }
    bool IsCurrent { get; }
    ExcelEditBlock UsedBounds { get; }
    IEnumerable<ExcelEditBlock> FormulaAreas();
    object[,] ReadFormulas(ExcelEditBlock block);
    bool CanBatchFormula(ExcelEditBlock block);
    void WriteFormulas(ExcelEditBlock block, object[,] formulas);
    void WriteFormulaCell(
        ExcelEditBlock cell,
        string original,
        string replacement,
        ExternalFormulaRules rules
    );
    IEnumerable<IFormulaEditSeries> ChartSeries();
}

internal sealed class ExternalFormulaRules
{
    private readonly IReadOnlyList<string> _old,
        _next;
    private readonly HashSet<string> _paths;

    internal ExternalFormulaRules(
        IReadOnlyList<string> old,
        IReadOnlyList<string> next,
        IEnumerable<string> paths
    )
    {
        _old = old;
        _next = next;
        _paths = new HashSet<string>(paths, StringComparer.Ordinal);
    }

    private (string Old, string Next, string OldPath, string NextPath)[] _validated;

    internal void Validate()
    {
        if (_validated != null)
            return;
        if (_old == null || _next == null || _old.Count != _next.Count)
            throw new ArgumentException("替换规则数量不一致，执行失败");
        var validated = new (string, string, string, string)[_old.Count];
        for (int i = 0; i < _old.Count; i++)
        {
            if (string.IsNullOrEmpty(_old[i]) || _next[i] == null)
                throw new ArgumentException("替换规则为空，执行失败");
            string nextPath = _next[i].Replace("[", "").Replace("]", "");
            if (!_paths.Contains(nextPath))
                throw new ArgumentException("修改的公式也是错误的，执行失败");
            validated[i] = (_old[i], _next[i], _old[i].Replace("[", "").Replace("]", ""), nextPath);
        }
        _validated = validated;
    }

    internal string RewriteCell(string formula)
    {
        Validate();
        foreach (var rule in _validated)
            formula = formula.Replace(rule.Old, rule.Next).Replace(rule.OldPath, rule.NextPath);
        return formula;
    }

    internal string RewriteChart(string formula)
    {
        Validate();
        // The legacy chart path replaces bracketed references only.
        foreach (var rule in _validated)
            formula = formula.Replace(rule.Old, rule.Next);
        return formula;
    }
}

internal static class ExternalFormulaRepair
{
    internal static (string[] Paths, string[] Broken) Prepare(
        Func<string[]> links,
        Func<IEnumerable<string>> paths
    )
    {
        var sources = links();
        if (sources == null || sources.Length == 0)
            return (Array.Empty<string>(), Array.Empty<string>());
        var files = paths().ToArray();
        var existing = new HashSet<string>(files, StringComparer.Ordinal);
        return (
            files,
            sources
                .Where(link => !existing.Contains(link))
                .Select(link =>
                {
                    string directory = Path.GetDirectoryName(link);
                    if (!string.IsNullOrEmpty(directory) && !directory.EndsWith(@"\"))
                        directory += @"\";
                    return directory + "[" + Path.GetFileName(link) + "]";
                })
                .ToArray()
        );
    }

    internal static void Execute(IEnumerable<IFormulaEditSheet> sheets, ExternalFormulaRules rules)
    {
        rules.Validate(); // Validate every rule before obtaining the first sheet/range.
        foreach (var sheet in sheets)
        {
            if (sheet.Name.Contains("【外源数据】"))
                continue;
            EnsureCurrent(sheet);
            foreach (var area in sheet.FormulaAreas())
            foreach (var block in Blocks(area))
            {
                EnsureCurrent(sheet);
                object[,] original = sheet.ReadFormulas(block);
                for (int row = 0; row < block.Rows; row++)
                {
                    var changed = new string[block.Columns];
                    for (int col = 0; col < block.Columns; col++)
                    {
                        if (original[row, col] is not string formula || !formula.StartsWith('='))
                            continue;
                        string next = rules.RewriteCell(formula);
                        if (next != formula)
                            changed[col] = next;
                    }
                    for (int col = 0; col < block.Columns; col++)
                    {
                        if (changed[col] == null)
                            continue;
                        int start = col;
                        while (col + 1 < block.Columns && changed[col + 1] != null)
                            col++;
                        var run = new ExcelEditBlock(
                            block.Row + row,
                            block.Column + start,
                            1,
                            col - start + 1
                        );
                        var next = new object[1, run.Columns];
                        EnsureCurrent(sheet);
                        object[,] current = sheet.ReadFormulas(run);
                        bool anyPending = false,
                            anySettled = false;
                        for (int c = 0; c < run.Columns; c++)
                        {
                            string desired = changed[start + c];
                            if (Equals(current[0, c], desired))
                            {
                                anySettled = true;
                                continue;
                            }
                            if (!Equals(original[row, start + c], current[0, c]))
                                throw new InvalidOperationException(
                                    "目标公式已变化，取消外链替换。"
                                );
                            next[0, c] = desired;
                            anyPending = true;
                        }
                        // A conservative array-anchor write can already have repaired later
                        // cells. Do not rewrite those cells or relax checks for any other edit.
                        if (!anyPending)
                            continue;
                        EnsureCurrent(sheet);
                        if (!anySettled && sheet.CanBatchFormula(run))
                            sheet.WriteFormulas(run, next);
                        else
                            for (int c = 0; c < run.Columns; c++)
                            {
                                if (next[0, c] == null)
                                    continue;
                                EnsureCurrent(sheet);
                                sheet.WriteFormulaCell(
                                    new ExcelEditBlock(run.Row, run.Column + c, 1, 1),
                                    (string)current[0, c],
                                    (string)next[0, c],
                                    rules
                                );
                            }
                    }
                }
            }
            foreach (var series in sheet.ChartSeries())
            {
                EnsureCurrent(sheet);
                string original = series.Formula,
                    next = rules.RewriteChart(original);
                if (next == original)
                    continue;
                EnsureCurrent(sheet);
                if (series.Formula != original)
                    throw new InvalidOperationException("图表公式已变化，取消外链替换。");
                series.Formula = next;
            }
        }
    }

    private static void EnsureCurrent(IFormulaEditSheet sheet)
    {
        if (!sheet.IsCurrent)
            throw new InvalidOperationException("原工作簿或工作表已失效，取消外链替换。");
    }

    internal static IEnumerable<ExcelEditBlock> Blocks(ExcelEditBlock area)
    {
        int width = Math.Min(area.Columns, RibbonTextEdit.BlockCells);
        if (width <= 0 || area.Rows <= 0)
            yield break;
        int height = Math.Max(1, RibbonTextEdit.BlockCells / width);
        for (int row = 0; row < area.Rows; row += height)
        for (int col = 0; col < area.Columns; col += width)
            yield return new ExcelEditBlock(
                area.Row + row,
                area.Column + col,
                Math.Min(height, area.Rows - row),
                Math.Min(width, area.Columns - col)
            );
    }
}
