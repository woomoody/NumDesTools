using System.Runtime.InteropServices;

namespace NumDesTools;

/// <summary>
/// Excel/STA adapter shared by the two synchronous Ribbon operations. Every address is
/// resolved on the captured sheet; active-sheet changes never redirect a read or write.
/// </summary>
internal sealed class ExcelComEditGrid : ITextEditGrid, IFormulaEditSheet
{
    private readonly dynamic _app,
        _workbook,
        _sheet;
    private readonly string _fullName,
        _sheetName;
    private readonly int _ownerThread = Environment.CurrentManagedThreadId;
    private readonly Action<string> _log;

    internal ExcelComEditGrid(object app, object workbook, object sheet, Action<string> log)
    {
        _app = app;
        _workbook = workbook;
        _sheet = sheet;
        _log = log;
        _fullName = (string)_workbook.FullName;
        _sheetName = (string)_sheet.Name;
    }

    public string Name => _sheetName;
    public bool IsCurrent
    {
        get
        {
            EnsureOwner();
            try
            {
                return Equals((object)_app.ActiveWorkbook, (object)_workbook)
                    && string.Equals(
                        (string)_workbook.FullName,
                        _fullName,
                        StringComparison.Ordinal
                    )
                    && string.Equals((string)_sheet.Name, _sheetName, StringComparison.Ordinal)
                    && Equals((object)_workbook.Worksheets[_sheetName], (object)_sheet);
            }
            catch (COMException)
            {
                return false;
            }
        }
    }
    public ExcelEditBlock UsedBounds
    {
        get
        {
            EnsureOwner();
            dynamic used = _sheet.UsedRange;
            try
            {
                return Bounds(used);
            }
            finally
            {
                Release(used);
            }
        }
    }

    public object[,] ReadValues(ExcelEditBlock block) => Read(block, false);

    public object[,] ReadFormulas(ExcelEditBlock block) => Read(block, true);

    private object[,] Read(ExcelEditBlock block, bool formula)
    {
        EnsureOwner();
        if (block.Count > RibbonTextEdit.BlockCells)
            throw new ArgumentOutOfRangeException(nameof(block));
        dynamic range = _sheet.Range[Address(block)];
        try
        {
            return Normalize(
                formula ? (object)range.Formula : (object)range.Value2,
                block.Rows,
                block.Columns
            );
        }
        finally
        {
            Release(range);
        }
    }

    public void WriteValues(ExcelEditBlock block, object[,] values)
    {
        RequireCurrent();
        dynamic range = _sheet.Range[Address(block)];
        try
        {
            range.Value2 = values;
        }
        finally
        {
            Release(range);
        }
    }

    public void WriteFormulas(ExcelEditBlock block, object[,] formulas)
    {
        RequireCurrent();
        dynamic range = _sheet.Range[Address(block)];
        try
        {
            // Equal Formula/Formula2 reads do not make the Formula setter safe: a
            // blocked SEQUENCE can read identically yet gain @ on Formula write-back.
            // CanBatchFormula already requires Formula2 support and excludes CSE/spills.
            range.Formula2 = formulas;
        }
        finally
        {
            Release(range);
        }
    }

    public IEnumerable<ExcelEditBlock> FormulaAreas()
    {
        RequireCurrent();
        dynamic used = _sheet.UsedRange;
        dynamic formulas = null,
            areas = null;
        try
        {
            // Mixed formula/constant ranges return null; only an explicit false is empty.
            if ((object)used.HasFormula is bool has && !has)
                yield break;
            formulas = used.SpecialCells(-4123); // xlCellTypeFormulas
            areas = formulas.Areas;
            int count = (int)areas.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic area = areas[i];
                try
                {
                    yield return Bounds(area);
                }
                finally
                {
                    Release(area);
                }
            }
        }
        finally
        {
            Release(areas);
            Release(formulas);
            Release(used);
        }
    }

    public bool CanBatchFormula(ExcelEditBlock block)
    {
        RequireCurrent();
        dynamic range = _sheet.Range[Address(block)];
        try
        {
            if ((object)range.HasArray is not false)
                return false;
            // Missing HasSpill/Formula2 (older Excel), mixed/null, arrays, and a
            // Formula/Formula2 difference all require the conservative cell path.
            try
            {
                if ((object)range.HasSpill is not false)
                    return false;
                object[,] formula = Normalize((object)range.Formula, block.Rows, block.Columns);
                object[,] formula2 = Normalize((object)range.Formula2, block.Rows, block.Columns);
                for (int r = 0; r < block.Rows; r++)
                for (int c = 0; c < block.Columns; c++)
                    if (!Equals(formula[r, c], formula2[r, c]))
                        return false;
                return true;
            }
            catch (COMException)
            {
                return false;
            }
            catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
            {
                return false;
            }
        }
        finally
        {
            Release(range);
        }
    }

    public void WriteFormulaCell(
        ExcelEditBlock cell,
        string original,
        string replacement,
        ExternalFormulaRules rules
    )
    {
        RequireCurrent();
        dynamic range = _sheet.Range[Address(cell)];
        try
        {
            string current = (string)range.Formula;
            if (current == replacement)
                return; // An earlier cell may have repaired this array.
            if (current != original)
                throw new InvalidOperationException("目标公式已变化，取消外链替换。");
            if ((object)range.HasArray is true)
            {
                dynamic array = range.CurrentArray;
                try
                {
                    string before = (string)array.FormulaArray;
                    string after = rules.RewriteCell(before);
                    if (before == after)
                        return;
                    // FormulaArray's legacy setter cannot safely accept >255 characters.
                    if (after.Length > 255)
                    {
                        string message =
                            $"[外链公式] 数组公式超过安全写回长度，已保留原公式并停止：{_sheetName}!{Address(cell)}";
                        _log(message);
                        throw new NotSupportedException(message);
                    }
                    RequireCurrent();
                    if ((string)array.FormulaArray != before)
                        throw new InvalidOperationException("数组公式已变化，取消替换。");
                    array.FormulaArray = after; // Keep the original entire array identity/dimensions.
                }
                finally
                {
                    Release(array);
                }
                return;
            }

            bool hasSpill = false;
            try
            {
                hasSpill = (object)range.HasSpill is true;
            }
            catch (COMException) { }
            catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { }
            if (hasSpill)
            {
                dynamic parent = range.SpillParent;
                try
                {
                    // Never overwrite a spill child as a scalar value/formula.
                    if ((int)parent.Row != cell.Row || (int)parent.Column != cell.Column)
                        return;
                    RewriteFormula2(parent, rules);
                }
                finally
                {
                    Release(parent);
                }
                return;
            }
            // Even a currently blocked/non-spilling dynamic formula can differ from
            // Formula (implicit intersection). Always preserve Formula2 when available.
            try
            {
                RewriteFormula2(range, rules);
                return;
            }
            catch (COMException ex)
                when (ex.HResult == unchecked((int)0x80020003)
                    || ex.HResult == unchecked((int)0x80020006)
                ) { }
            catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { }
            RequireCurrent();
            if ((string)range.Formula != original)
                throw new InvalidOperationException("目标公式已变化，取消外链替换。");
            range.Formula = replacement;
        }
        finally
        {
            Release(range);
        }
    }

    private void RewriteFormula2(dynamic range, ExternalFormulaRules rules)
    {
        string before = (string)range.Formula2;
        string after = rules.RewriteCell(before);
        if (before == after)
            return;
        RequireCurrent();
        if ((string)range.Formula2 != before)
            throw new InvalidOperationException("动态数组公式已变化，取消替换。");
        range.Formula2 = after;
    }

    public IEnumerable<IFormulaEditSeries> ChartSeries()
    {
        RequireCurrent();
        dynamic charts = _sheet.ChartObjects();
        try
        {
            int count = (int)charts.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic chartObject = charts.Item(i),
                    chart = null,
                    series = null;
                try
                {
                    chart = chartObject.Chart;
                    series = chart.SeriesCollection();
                    int seriesCount = (int)series.Count;
                    for (int j = 1; j <= seriesCount; j++)
                    {
                        dynamic item = series.Item(j);
                        try
                        {
                            yield return new ComSeries(this, item);
                        }
                        finally
                        {
                            Release(item);
                        }
                    }
                }
                finally
                {
                    Release(series);
                    Release(chart);
                    Release(chartObject);
                }
            }
        }
        finally
        {
            Release(charts);
        }
    }

    private sealed class ComSeries(ExcelComEditGrid owner, object series) : IFormulaEditSeries
    {
        private readonly dynamic _series = series;
        public string Formula
        {
            get
            {
                owner.RequireCurrent();
                return (string)_series.Formula;
            }
            set
            {
                owner.RequireCurrent();
                _series.Formula = value;
            }
        }
    }

    private void EnsureOwner()
    {
        if (Environment.CurrentManagedThreadId != _ownerThread)
            throw new InvalidOperationException("Excel COM只能由捕获目标的宿主线程访问。");
    }

    private void RequireCurrent()
    {
        if (!IsCurrent)
            throw new InvalidOperationException("原工作簿或工作表身份已失效，取消写回。");
    }

    private static ExcelEditBlock Bounds(dynamic range) =>
        new((int)range.Row, (int)range.Column, (int)range.Rows.Count, (int)range.Columns.Count);

    internal static object[,] Normalize(object value, int rows, int columns)
    {
        var result = new object[rows, columns];
        if (value is Array array && array.Rank == 2)
        {
            int rowBase = array.GetLowerBound(0),
                colBase = array.GetLowerBound(1);
            for (int r = 0; r < rows; r++)
            for (int c = 0; c < columns; c++)
                result[r, c] = array.GetValue(rowBase + r, colBase + c);
        }
        else
            for (int r = 0; r < rows; r++)
            for (int c = 0; c < columns; c++)
                result[r, c] = value;
        return result;
    }

    private static string Address(ExcelEditBlock b) =>
        $"{Column(b.Column)}{b.Row}:{Column(b.Column + b.Columns - 1)}{b.Row + b.Rows - 1}";

    private static string Column(int index)
    {
        string result = "";
        while (index > 0)
        {
            index--;
            result = (char)('A' + index % 26) + result;
            index /= 26;
        }
        return result;
    }

    private static void Release(object value)
    {
        if (value != null && Marshal.IsComObject(value))
            Marshal.ReleaseComObject(value);
    }
}

internal sealed class ExcelComGlobalState(object app) : IExcelEditGlobalState
{
    private readonly dynamic _app = app;
    public int Calculation
    {
        get => (int)_app.Calculation;
        set => _app.Calculation = (Microsoft.Office.Interop.Excel.XlCalculation)value;
    }
    public bool ScreenUpdating
    {
        get => (bool)_app.ScreenUpdating;
        set => _app.ScreenUpdating = value;
    }
    public bool EnableEvents
    {
        get => (bool)_app.EnableEvents;
        set => _app.EnableEvents = value;
    }
}
