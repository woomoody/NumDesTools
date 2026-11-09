using System.Reflection;
using System.Reflection.Emit;
using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Excel;
using Xunit.Abstractions;

namespace NumDesTools.Tests;

/// <summary>
/// Runs the production COM adapter and repair orchestrator against controlled dispatch-shaped
/// objects. The Formula setter models the implicit-intersection translation observed in A3;
/// this is headless adapter evidence, not an Excel-host execution.
/// </summary>
public sealed class BlockedFormula2RepairTests(ITestOutputHelper output)
{
    private const string Old = @"C:\old\[S.xlsx]";
    private const string Next = @"C:\new\[S.xlsx]";
    private const string DynamicFormula = "=SEQUENCE(3,1,1,1)+'" + Old + "Data'!$A$2";

    private static ExternalFormulaRules Rules() =>
        new(new[] { Old }, new[] { Next }, new[] { @"C:\new\S.xlsx" });

    [Fact]
    public void EqualFormulaSnapshots_BlockedSequenceRoundTripsFormula2WithoutIntersection()
    {
        var host = new ControlledHost(new ExcelEditBlock(2, 10, 1, 1));
        var blocked = host.Add(2, 10, DynamicFormula, DynamicFormula, requiresFormula2: true);
        host.Add(3, 10, "BLOCK", "BLOCK");
        host.Add(4, 10, "", "");
        Assert.False(blocked.HasSpill);
        Assert.Equal(blocked.Formula, blocked.Formula2);

        ExternalFormulaRepair.Execute(new[] { host.Grid }, Rules());

        output.WriteLine(
            $"Controlled adapter: HasSpill={blocked.HasSpill}; setter={string.Join(',', host.Sheet.Writes.Select(w => w.Property))}; Formula2={blocked.Formula2}"
        );
        Assert.Equal(DynamicFormula.Replace(Old, Next), blocked.Formula2);
        Assert.DoesNotContain("@", blocked.Formula2);
        Assert.False(blocked.HasSpill);
        Assert.Equal("BLOCK", host.Sheet.Cells[(3, 10)].Formula2);
        Assert.Equal("", host.Sheet.Cells[(4, 10)].Formula2);
        var write = Assert.Single(host.Sheet.Writes);
        Assert.Equal("Formula2", write.Property);
        Assert.Equal(new ExcelEditBlock(2, 10, 1, 1), write.Block);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DifferentSnapshots_WithHasSpillFalse_RejectBatchAndRewriteOriginalFormula2(
        bool adjacentScalar
    )
    {
        int width = adjacentScalar ? 2 : 1;
        var host = new ControlledHost(new ExcelEditBlock(2, 9, 1, width));
        string formula2 = "=FILTER('" + Old + "Data'!$A$1:$A$3,1)";
        string formula = formula2.Replace("=FILTER(", "=@FILTER(");
        var blocked = host.Add(2, 9, formula, formula2, requiresFormula2: true);
        if (adjacentScalar)
            host.Add(2, 10, "='" + Old + "Data'!$A$2", "='" + Old + "Data'!$A$2");
        Assert.False(blocked.HasSpill);
        Assert.NotEqual(blocked.Formula, blocked.Formula2);
        Assert.False(host.Grid.CanBatchFormula(new(2, 9, 1, width)));

        ExternalFormulaRepair.Execute(new[] { host.Grid }, Rules());

        Assert.Equal(formula2.Replace(Old, Next), blocked.Formula2);
        Assert.DoesNotContain("@", blocked.Formula2);
        Assert.Equal(width, host.Sheet.Writes.Count);
        Assert.All(
            host.Sheet.Writes,
            write =>
            {
                Assert.Equal("Formula2", write.Property);
                Assert.Equal(1, write.Block.Count);
            }
        );
        output.WriteLine(
            $"HasSpill=false, Formula!=Formula2: batch rejected; cell writes={host.Sheet.Writes.Count}; Formula2={blocked.Formula2}"
        );
    }

    [Fact]
    public void ScalarFormulas_KeepBoundedSnapshotsAndOneBatchPerChangedSegment()
    {
        int columns = RibbonTextEdit.BlockCells * 2 + 1;
        var host = new ControlledHost(new ExcelEditBlock(2, 1, 1, columns));
        string scalar = "='" + Old + "Data'!$A$2";
        for (int column = 1; column <= columns; column++)
            host.Add(2, column, scalar, scalar);

        ExternalFormulaRepair.Execute(new[] { host.Grid }, Rules());

        int batches = (columns + RibbonTextEdit.BlockCells - 1) / RibbonTextEdit.BlockCells;
        Assert.Equal(batches, host.Sheet.Writes.Count);
        Assert.Equal(batches * 4, host.Sheet.Reads.Count);
        Assert.All(
            host.Sheet.Reads,
            read => Assert.InRange(read.Block.Count, 1, RibbonTextEdit.BlockCells)
        );
        Assert.All(
            host.Sheet.Writes,
            write =>
            {
                Assert.Equal("Formula2", write.Property);
                Assert.InRange(write.Block.Count, 1, RibbonTextEdit.BlockCells);
            }
        );
        Assert.All(
            host.Sheet.Cells.Values,
            cell => Assert.Equal(scalar.Replace(Old, Next), cell.Formula2)
        );
        output.WriteLine(
            $"Scalar formulas={columns}; batch writes={batches}; snapshots={host.Sheet.Reads.Count}; max snapshot={host.Sheet.Reads.Max(read => read.Block.Count)}"
        );
    }

    [Fact]
    public void WholeCseArray_IsRepairedOnceWithoutScalarOverwriteOrStaleChildFailure()
    {
        var array = new ExcelEditBlock(2, 6, 3, 1);
        var host = new ControlledHost(array);
        string formula = "='" + Old + "Data'!$A$1:$A$3*2";
        for (int row = 2; row <= 4; row++)
        {
            var cell = host.Add(row, 6, formula, formula);
            cell.HasArray = true;
            cell.ArrayBlock = array;
        }

        ExternalFormulaRepair.Execute(new[] { host.Grid }, Rules());

        var write = Assert.Single(host.Sheet.Writes);
        Assert.Equal("FormulaArray", write.Property);
        Assert.Equal(array, write.Block);
        Assert.All(
            host.Sheet.Cells.Values,
            cell =>
            {
                Assert.True(cell.HasArray);
                Assert.Equal(array, cell.ArrayBlock);
                Assert.Equal(formula.Replace(Old, Next), cell.Formula2);
            }
        );
    }

    [Fact]
    public void SpillingSequence_UsesFormula2OnlyAtAnchorAndNeverWritesChildren()
    {
        var anchor = new ExcelEditBlock(2, 8, 1, 1);
        var host = new ControlledHost(new ExcelEditBlock(2, 8, 3, 1));
        for (int row = 2; row <= 4; row++)
        {
            string formula = row == 2 ? DynamicFormula : "";
            var cell = host.Add(row, 8, formula, formula, requiresFormula2: true);
            cell.HasSpill = true;
            cell.SpillAnchor = anchor;
        }

        ExternalFormulaRepair.Execute(new[] { host.Grid }, Rules());
        // Also exercise the adapter's explicit child guard, independently of SpecialCells.
        host.Grid.WriteFormulaCell(new(3, 8, 1, 1), "", "=" + Next, Rules());

        var write = Assert.Single(host.Sheet.Writes);
        Assert.Equal("Formula2", write.Property);
        Assert.Equal(anchor, write.Block);
        Assert.Equal(DynamicFormula.Replace(Old, Next), host.Sheet.Cells[(2, 8)].Formula2);
        Assert.Equal("", host.Sheet.Cells[(3, 8)].Formula2);
        Assert.Equal("", host.Sheet.Cells[(4, 8)].Formula2);
        Assert.All(host.Sheet.Cells.Values, cell => Assert.True(cell.HasSpill));
    }

    [Fact]
    public void ChangedFormulaSnapshot_RejectsWriteAndPreservesNewerFormula()
    {
        var host = new ControlledHost(new ExcelEditBlock(2, 10, 1, 1));
        var cell = host.Add(2, 10, DynamicFormula, DynamicFormula, requiresFormula2: true);
        host.Sheet.BeforeRead = (property, _) =>
        {
            if (
                property == "Formula"
                && host.Sheet.Reads.Count(read => read.Property == property) == 2
            )
                cell.Formula = cell.Formula2 = "=user_edit";
        };

        Assert.Throws<InvalidOperationException>(() =>
            ExternalFormulaRepair.Execute(new[] { host.Grid }, Rules())
        );

        Assert.Empty(host.Sheet.Writes);
        Assert.Equal("=user_edit", cell.Formula2);
    }

    [Fact]
    public void Formula2OnlyChangeDuringFallback_RejectsWriteAndPreservesNewerFormula2()
    {
        var host = new ControlledHost(new ExcelEditBlock(2, 10, 1, 1));
        var cell = host.Add(
            2,
            10,
            DynamicFormula.Replace("=SEQUENCE(", "=@SEQUENCE("),
            DynamicFormula,
            requiresFormula2: true
        );
        host.Sheet.BeforeRead = (property, _) =>
        {
            // CanBatch comparison, RewriteFormula2 snapshot, then its pre-write guard.
            if (
                property == "Formula2"
                && host.Sheet.Reads.Count(read => read.Property == property) == 3
            )
                cell.Formula2 = "=user_formula2_edit";
        };

        Assert.Throws<InvalidOperationException>(() =>
            ExternalFormulaRepair.Execute(new[] { host.Grid }, Rules())
        );

        Assert.Empty(host.Sheet.Writes);
        Assert.Equal("=user_formula2_edit", cell.Formula2);
    }

    [Theory]
    [InlineData("workbook")]
    [InlineData("sheet")]
    [InlineData("rename")]
    public void TargetIdentityChangesAfterBatchCheck_NeverRedirectOrWrite(string replacement)
    {
        var host = new ControlledHost(new ExcelEditBlock(2, 10, 1, 1));
        var cell = host.Add(2, 10, DynamicFormula, DynamicFormula, requiresFormula2: true);
        host.Sheet.BeforeRead = (property, _) =>
        {
            if (property != "Formula2")
                return;
            switch (replacement)
            {
                case "workbook":
                    host.App.ActiveWorkbook = new ControlledBook { FullName = host.Book.FullName };
                    break;
                case "sheet":
                    host.Book.Worksheets[host.Sheet.Name] = new ControlledSheet([]);
                    break;
                case "rename":
                    host.Sheet.Name = "renamed";
                    break;
            }
        };

        Assert.Throws<InvalidOperationException>(() =>
            ExternalFormulaRepair.Execute(new[] { host.Grid }, Rules())
        );

        Assert.Empty(host.Sheet.Writes);
        Assert.Equal(DynamicFormula, cell.Formula2);
    }

    [Theory]
    [InlineData(-4105, true, false, false)]
    [InlineData(-4105, true, false, true)]
    [InlineData(-4135, false, true, false)]
    [InlineData(-4135, false, true, true)]
    public void ControlledAdapterRepair_RestoresExactGlobalStateOnSuccessAndSetterFailure(
        int calculation,
        bool screenUpdating,
        bool enableEvents,
        bool failSetter
    )
    {
        var host = new ControlledHost(new ExcelEditBlock(2, 10, 1, 1));
        var cell = host.Add(2, 10, DynamicFormula, DynamicFormula, requiresFormula2: true);
        host.App.Calculation = (XlCalculation)calculation;
        host.App.ScreenUpdating = screenUpdating;
        host.App.EnableEvents = enableEvents;
        host.Sheet.BeforeWrite = (_, _) =>
        {
            Assert.Equal(XlCalculation.xlCalculationManual, host.App.Calculation);
            Assert.False(host.App.ScreenUpdating);
            Assert.False(host.App.EnableEvents);
            if (failSetter)
                throw new InvalidOperationException("controlled setter failure");
        };
        var logs = new List<string>();
        void Repair()
        {
            using var scope = new ExcelEditStateScope(new ExcelComGlobalState(host.App), logs.Add);
            ExternalFormulaRepair.Execute(new[] { host.Grid }, Rules());
        }

        if (failSetter)
            Assert.Equal(
                "controlled setter failure",
                Assert.Throws<InvalidOperationException>(Repair).Message
            );
        else
            Repair();

        Assert.Equal((XlCalculation)calculation, host.App.Calculation);
        Assert.Equal(screenUpdating, host.App.ScreenUpdating);
        Assert.Equal(enableEvents, host.App.EnableEvents);
        Assert.Equal(
            failSetter ? DynamicFormula : DynamicFormula.Replace(Old, Next),
            cell.Formula2
        );
        Assert.Empty(logs);
    }

    [Fact]
    public void CompiledRibbonRoute_UsesRealAdapterAndFormula2BatchSetter()
    {
        var button = typeof(NumDesAddIn).GetMethod(nameof(NumDesAddIn.FormularBaseCheck_Click))!;
        var entry = typeof(PubMetToExcelFunc).GetMethod(
            nameof(PubMetToExcelFunc.FormularBaseCheck)
        )!;
        var repair = typeof(ExcelComEditCommands).GetMethod(
            "RepairLinks",
            BindingFlags.NonPublic | BindingFlags.Static
        )!;
        Assert.Contains(entry, CalledMembers(button).Members);
        Assert.Contains(repair, CalledMembers(entry).Members);
        var bridge = CalledMembers(repair).Members;
        Assert.Contains(
            bridge,
            member => member.DeclaringType == typeof(ExcelEditStateScope) && member.Name == ".ctor"
        );
        Assert.Contains(
            bridge,
            member => member.DeclaringType == typeof(ExcelComGlobalState) && member.Name == ".ctor"
        );
        Assert.Contains(
            bridge,
            member =>
                member.DeclaringType == typeof(ExternalFormulaRepair) && member.Name == "Execute"
        );

        var sheets = typeof(ExcelComEditCommands).GetMethod(
            "Sheets",
            BindingFlags.NonPublic | BindingFlags.Static
        )!;
        Assert.Contains(sheets, bridge);
        var iterator = sheets.GetCustomAttribute<IteratorStateMachineAttribute>()!.StateMachineType;
        var moveNext = iterator.GetMethod(
            "MoveNext",
            BindingFlags.NonPublic | BindingFlags.Instance
        )!;
        Assert.Contains(
            CalledMembers(moveNext).Members,
            member => member.DeclaringType == typeof(ExcelComEditGrid) && member.Name == ".ctor"
        );
        var execute = typeof(ExternalFormulaRepair).GetMethod(
            "Execute",
            BindingFlags.NonPublic | BindingFlags.Static
        )!;
        var calls = CalledMembers(execute).Members;
        foreach (string method in new[] { "CanBatchFormula", "WriteFormulas", "WriteFormulaCell" })
            Assert.Contains(
                calls,
                member => member.DeclaringType == typeof(IFormulaEditSheet) && member.Name == method
            );

        var batch = CalledMembers(typeof(ExcelComEditGrid).GetMethod("WriteFormulas")!);
        Assert.Contains("Formula2", batch.Strings);
        Assert.DoesNotContain("Formula", batch.Strings);
        Assert.Contains(
            batch.Members,
            member =>
                member.DeclaringType == typeof(Microsoft.CSharp.RuntimeBinder.Binder)
                && member.Name == "SetMember"
        );
        output.WriteLine(
            "Compiled route: Ribbon -> FormularBaseCheck -> RepairLinks/state scope -> Sheets/ExcelComEditGrid -> Execute -> Formula2 batch binder."
        );
    }

    private static (List<MethodBase> Members, List<string> Strings) CalledMembers(MethodBase method)
    {
        var codes = typeof(OpCodes)
            .GetFields(BindingFlags.Public | BindingFlags.Static)
            .Where(field => field.FieldType == typeof(OpCode))
            .Select(field => (OpCode)field.GetValue(null)!)
            .ToDictionary(code => unchecked((ushort)code.Value));
        var bytes = method.GetMethodBody()!.GetILAsByteArray()!;
        var members = new List<MethodBase>();
        var strings = new List<string>();
        for (int index = 0; index < bytes.Length; )
        {
            byte first = bytes[index++];
            var code = codes[first == 0xfe ? (ushort)(0xfe00 | bytes[index++]) : first];
            if (code.OperandType == OperandType.InlineMethod)
                members.Add(method.Module.ResolveMethod(BitConverter.ToInt32(bytes, index))!);
            else if (code.OperandType == OperandType.InlineString)
                strings.Add(method.Module.ResolveString(BitConverter.ToInt32(bytes, index)));
            index += code.OperandType switch
            {
                OperandType.InlineNone => 0,
                OperandType.ShortInlineBrTarget
                or OperandType.ShortInlineI
                or OperandType.ShortInlineVar => 1,
                OperandType.InlineVar => 2,
                OperandType.InlineI8 or OperandType.InlineR => 8,
                OperandType.InlineSwitch => 4 + BitConverter.ToInt32(bytes, index) * 4,
                _ => 4,
            };
        }
        return (members, strings);
    }

    public sealed class ControlledHost
    {
        internal ControlledHost(params ExcelEditBlock[] formulaAreas)
        {
            Sheet = new ControlledSheet(formulaAreas);
            Book.Worksheets[Sheet.Name] = Sheet;
            App.ActiveWorkbook = Book;
            Grid = new ExcelComEditGrid(App, Book, Sheet, _ => { });
        }

        public ControlledApp App { get; } = new();
        public ControlledBook Book { get; } = new();
        public ControlledSheet Sheet { get; }
        internal ExcelComEditGrid Grid { get; }

        public ControlledCell Add(
            int row,
            int column,
            string formula,
            string formula2,
            bool requiresFormula2 = false
        )
        {
            var cell = new ControlledCell
            {
                Formula = formula,
                Formula2 = formula2,
                RequiresFormula2 = requiresFormula2,
            };
            Sheet.Cells[(row, column)] = cell;
            return cell;
        }
    }

    public sealed class ControlledApp
    {
        public object ActiveWorkbook { get; set; } = null!;
        public XlCalculation Calculation { get; set; } = XlCalculation.xlCalculationAutomatic;
        public bool ScreenUpdating { get; set; } = true;
        public bool EnableEvents { get; set; } = true;
    }

    public sealed class ControlledBook
    {
        public string FullName { get; set; } = @"C:\scratch\Repair.xlsx";
        public Dictionary<string, object> Worksheets { get; } = new();
    }

    public sealed class ControlledCell
    {
        public string Formula { get; set; } = "";
        public string Formula2 { get; set; } = "";
        public bool RequiresFormula2 { get; set; }
        public bool HasArray { get; set; }
        public bool HasSpill { get; set; }
        internal ExcelEditBlock? ArrayBlock { get; set; }
        internal ExcelEditBlock? SpillAnchor { get; set; }
    }

    public sealed class ControlledSheet
    {
        internal ControlledSheet(ExcelEditBlock[] formulaAreas)
        {
            FormulaAreas = formulaAreas;
            Range = new ControlledRanges(this);
        }

        public string Name { get; set; } = "Sheet1";
        public ControlledRanges Range { get; }
        public ControlledRange UsedRange => new(this, FormulaAreas[0]);
        internal ExcelEditBlock[] FormulaAreas { get; }
        public Dictionary<(int Row, int Column), ControlledCell> Cells { get; } = new();
        internal List<(string Property, ExcelEditBlock Block)> Writes { get; } = new();
        internal List<(string Property, ExcelEditBlock Block)> Reads { get; } = new();
        internal Action<string, ExcelEditBlock>? BeforeRead { get; set; }
        internal Action<string, ExcelEditBlock>? BeforeWrite { get; set; }

        public ControlledAreas ChartObjects() => new([]);
    }

    public sealed class ControlledRanges(ControlledSheet sheet)
    {
        public ControlledRange this[string address]
        {
            get
            {
                var ends = address.Split(':').Select(Parse).ToArray();
                return new ControlledRange(
                    sheet,
                    new(
                        ends[0].Row,
                        ends[0].Column,
                        ends[1].Row - ends[0].Row + 1,
                        ends[1].Column - ends[0].Column + 1
                    )
                );
            }
        }

        private static (int Row, int Column) Parse(string address)
        {
            var match = Regex.Match(address, @"^([A-Z]+)([0-9]+)$");
            Assert.True(match.Success, address);
            int column = 0;
            foreach (char letter in match.Groups[1].Value)
                column = column * 26 + letter - 'A' + 1;
            return (int.Parse(match.Groups[2].Value), column);
        }
    }

    public sealed class ControlledAreas(ControlledRange[] ranges)
    {
        public int Count => ranges.Length;
        public ControlledRange this[int index] => ranges[index - 1];
        public ControlledAreas Areas => this;
    }

    public sealed class ControlledCount(int count)
    {
        public int Count => count;
    }

    public sealed class ControlledRange
    {
        private readonly ControlledSheet _sheet;
        private readonly ExcelEditBlock _block;

        internal ControlledRange(ControlledSheet sheet, ExcelEditBlock block)
        {
            _sheet = sheet;
            _block = block;
        }

        public int Row => _block.Row;
        public int Column => _block.Column;
        public ControlledCount Rows => new(_block.Rows);
        public ControlledCount Columns => new(_block.Columns);
        public bool HasFormula => true;
        public object? HasArray => Uniform(cell => cell.HasArray);
        public object? HasSpill => Uniform(cell => cell.HasSpill);
        public ControlledRange CurrentArray => new(_sheet, Cells().Single().ArrayBlock!.Value);
        public ControlledRange SpillParent => new(_sheet, Cells().Single().SpillAnchor!.Value);

        public ControlledAreas SpecialCells(int type)
        {
            Assert.Equal(-4123, type);
            return new(_sheet.FormulaAreas.Select(b => new ControlledRange(_sheet, b)).ToArray());
        }

        public object Formula
        {
            get => Read("Formula", cell => cell.Formula);
            set => Write("Formula", value);
        }
        public object Formula2
        {
            get => Read("Formula2", cell => cell.Formula2);
            set => Write("Formula2", value);
        }
        public string FormulaArray
        {
            get => Cells().First().Formula;
            set => Write("FormulaArray", value);
        }

        private IEnumerable<ControlledCell> Cells()
        {
            for (int row = 0; row < _block.Rows; row++)
            for (int column = 0; column < _block.Columns; column++)
                yield return _sheet.Cells[(_block.Row + row, _block.Column + column)];
        }

        private object? Uniform(Func<ControlledCell, bool> read)
        {
            var values = Cells().Select(read).Distinct().ToArray();
            return values.Length == 1 ? values[0] : null;
        }

        private object Read(string property, Func<ControlledCell, string> read)
        {
            _sheet.Reads.Add((property, _block));
            _sheet.BeforeRead?.Invoke(property, _block);
            if (_block.Count == 1)
                return read(Cells().Single());
            var values = Array.CreateInstance(
                typeof(object),
                [_block.Rows, _block.Columns],
                [1, 1]
            );
            for (int row = 0; row < _block.Rows; row++)
            for (int column = 0; column < _block.Columns; column++)
                values.SetValue(
                    read(_sheet.Cells[(_block.Row + row, _block.Column + column)]),
                    row + 1,
                    column + 1
                );
            return values;
        }

        private void Write(string property, object value)
        {
            _sheet.BeforeWrite?.Invoke(property, _block);
            _sheet.Writes.Add((property, _block));
            var values = ExcelComEditGrid.Normalize(value, _block.Rows, _block.Columns);
            for (int row = 0; row < _block.Rows; row++)
            for (int column = 0; column < _block.Columns; column++)
            {
                var cell = _sheet.Cells[(_block.Row + row, _block.Column + column)];
                string formula = (string)values[row, column];
                // In the captured real host Formula reads omit @ both before and after;
                // assigning Formula nevertheless changes Formula2/evaluation semantics.
                cell.Formula = formula.Replace("=@SEQUENCE(", "=SEQUENCE(");
                cell.Formula2 =
                    property == "Formula" && cell.RequiresFormula2
                        ? formula.Replace("=SEQUENCE(", "=@SEQUENCE(")
                        : formula;
            }
        }
    }
}
