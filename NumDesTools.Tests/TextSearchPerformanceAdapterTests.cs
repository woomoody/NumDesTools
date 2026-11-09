namespace NumDesTools.Tests;

/// <summary>Exercises the real synchronous adapter with managed IDispatch-shaped objects;
/// no Excel process, window, application object or COM activation is used.</summary>
public sealed class TextSearchPerformanceAdapterTests
{
    private const string Old = @"C:\old\[b.xlsx]";
    private const string Next = @"C:\new\[b.xlsx]";

    private static ExternalFormulaRules Rules() =>
        new(new[] { Old }, new[] { Next }, new[] { @"C:\new\b.xlsx" });

    [Fact]
    public void Adapter_NormalizesOneBasedComArrayAndScalar()
    {
        var source = Array.CreateInstance(typeof(object), new[] { 2, 1 }, new[] { 1, 1 });
        source.SetValue("first", 1, 1);
        source.SetValue("second", 2, 1);
        var result = ExcelComEditGrid.Normalize(source, 2, 1);
        Assert.Equal("first", result[0, 0]);
        Assert.Equal("second", result[1, 0]);
        Assert.Equal("scalar", ExcelComEditGrid.Normalize("scalar", 1, 1)[0, 0]);
    }

    [Fact]
    public void Adapter_SameNameReplacementSheetIsNotOriginalTarget()
    {
        var (adapter, app, book, sheet) = Create(new FakeRange());
        book.Worksheets["Sheet1"] = new FakeSheet();
        Assert.False(adapter.IsCurrent);
        Assert.Throws<InvalidOperationException>(() =>
            adapter.WriteValues(
                new(1, 1, 1, 1),
                new object[,]
                {
                    { "x" },
                }
            )
        );
        Assert.Equal(0, sheet.Writes);
        app.ActiveWorkbook = new FakeWorkbook { FullName = book.FullName };
        Assert.False(adapter.IsCurrent);
    }

    [Fact]
    public async Task Adapter_RejectsAnotherThreadBeforeTouchingHostObjects()
    {
        var (adapter, _, _, _) = Create(new FakeRange());
        await Task.Run(() =>
            Assert.Throws<InvalidOperationException>(() => adapter.ReadValues(new(1, 1, 1, 1)))
        );
    }

    [Fact]
    public void Adapter_LegacyArrayUsesOriginalWholeArraySetter_NotScalarOrBulk()
    {
        var range = new FakeRange { Formula = "=" + Old, HasArray = true };
        range.CurrentArray = range;
        var (adapter, _, _, _) = Create(range);
        Assert.False(adapter.CanBatchFormula(new(1, 1, 1, 1)));
        adapter.WriteFormulaCell(new(1, 1, 1, 1), "=" + Old, "=" + Next, Rules());
        Assert.Equal(1, range.ArrayWrites);
        Assert.Equal("=" + Next, range.FormulaArray);
        Assert.Equal(0, range.Formula2Writes);
    }

    [Fact]
    public void Adapter_DynamicArrayUsesFormula2AtAnchor_LeavesSpillChildAlone()
    {
        var parent = new FakeRange
        {
            Formula = "=" + Old,
            Formula2 = "=FILTER(" + Old + ",1)",
            HasSpill = true,
        };
        parent.SpillParent = parent;
        parent.ResetWrites();
        var (adapter, _, _, sheet) = Create(parent);
        adapter.WriteFormulaCell(new(1, 1, 1, 1), "=" + Old, "=" + Next, Rules());
        Assert.Equal("=FILTER(" + Next + ",1)", parent.Formula2);
        Assert.Equal(1, parent.Formula2Writes);
        var child = new FakeRange
        {
            Row = 2,
            Formula = "=" + Old,
            HasSpill = true,
            SpillParent = parent,
        };
        sheet.Range["A2:A2"] = child;
        adapter.WriteFormulaCell(new(2, 1, 1, 1), "=" + Old, "=" + Next, Rules());
        Assert.Equal(0, child.Formula2Writes);
        Assert.Equal("=" + Old, child.Formula);
    }

    [Fact]
    public void Adapter_NonSpillingDynamicFormulaStillPreservesFormula2Semantics()
    {
        var range = new FakeRange
        {
            Formula = "=@FILTER(" + Old + ",1)",
            Formula2 = "=FILTER(" + Old + ",1)",
            HasSpill = false,
        };
        range.ResetWrites();
        var (adapter, _, _, _) = Create(range);
        Assert.False(adapter.CanBatchFormula(new(1, 1, 1, 1)));
        adapter.WriteFormulaCell(
            new(1, 1, 1, 1),
            range.Formula,
            range.Formula.Replace(Old, Next),
            Rules()
        );
        Assert.Equal("=FILTER(" + Next + ",1)", range.Formula2);
        Assert.Equal(1, range.Formula2Writes);
    }

    [Fact]
    public void Adapter_PreDynamicExcelUsesConservativeScalarFallback()
    {
        var range = new LegacyRange { Formula = "=" + Old };
        var (adapter, _, _, _) = Create(range);
        Assert.False(adapter.CanBatchFormula(new(1, 1, 1, 1)));
        adapter.WriteFormulaCell(new(1, 1, 1, 1), "=" + Old, "=" + Next, Rules());
        Assert.Equal("=" + Next, range.Formula);
    }

    [Fact]
    public void Adapter_OverlongLegacyArrayFormulaIsNotPartiallyOverwritten()
    {
        string before = "=" + Old + new string('x', 260);
        var range = new FakeRange { Formula = before, HasArray = true };
        range.CurrentArray = range;
        var (adapter, _, _, _) = Create(range);
        Assert.Throws<NotSupportedException>(() =>
            adapter.WriteFormulaCell(new(1, 1, 1, 1), before, before.Replace(Old, Next), Rules())
        );
        Assert.Equal(before, range.FormulaArray);
        Assert.Equal(0, range.ArrayWrites);
    }

    private static (ExcelComEditGrid, FakeApp, FakeWorkbook, FakeSheet) Create(object range)
    {
        var book = new FakeWorkbook();
        var sheet = new FakeSheet();
        sheet.Range["A1:A1"] = range;
        book.Worksheets["Sheet1"] = sheet;
        var app = new FakeApp { ActiveWorkbook = book };
        return (new ExcelComEditGrid(app, book, sheet, _ => { }), app, book, sheet);
    }

    public sealed class FakeApp
    {
        public object ActiveWorkbook { get; set; } = null!;
    }

    public sealed class FakeWorkbook
    {
        public string FullName { get; set; } = @"C:\scratch\fixture.xlsx";
        public Dictionary<string, object> Worksheets { get; } = new();
    }

    public sealed class FakeSheet
    {
        public string Name { get; } = "Sheet1";
        public Dictionary<string, object> Range { get; } = new();
        public int Writes { get; set; }
    }

    public sealed class LegacyRange
    {
        public bool HasArray => false;
        public string Formula { get; set; } = "";
    }

    public sealed class FakeRange
    {
        public int Row { get; set; } = 1;
        public int Column { get; set; } = 1;
        public object HasArray { get; set; } = false;
        public object HasSpill { get; set; } = false;
        public FakeRange CurrentArray { get; set; } = null!;
        public FakeRange SpillParent { get; set; } = null!;
        public string Formula { get; set; } = "";
        private string _formula2 = "";
        public string Formula2
        {
            get => _formula2;
            set
            {
                _formula2 = value;
                Formula2Writes++;
            }
        }
        public string FormulaArray
        {
            get => Formula;
            set
            {
                Formula = value;
                ArrayWrites++;
            }
        }
        public int Formula2Writes { get; private set; }
        public int ArrayWrites { get; private set; }

        public void ResetWrites()
        {
            Formula2Writes = 0;
            ArrayWrites = 0;
        }
    }
}
