using System.Globalization;
using System.Runtime.InteropServices;

namespace NumDesTools.Tests;

public sealed class PerformanceCompatibilityTests
{
    [Fact]
    public void ReadOnlyCulturesWithSameName_DoNotShareFormattedLookupValues()
    {
        LookupQueryCache.Clear();
        var path = LookupPerformanceTests.Fixture();
        OfficeOpenXml.ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        using (var book = new OfficeOpenXml.ExcelPackage(new FileInfo(path)))
        {
            book.Workbook.Worksheets["First"].Cells[2, 2].Value = 1.5;
            book.Save();
        }
        var previous = CultureInfo.CurrentCulture;
        try
        {
            var dot = (CultureInfo)new CultureInfo("en-US", false).Clone();
            var comma = (CultureInfo)dot.Clone();
            comma.NumberFormat.NumberDecimalSeparator = ",";
            CultureInfo.CurrentCulture = CultureInfo.ReadOnly(dot);
            Assert.Equal("1.5", LookupPerformanceTests.Lookup(path, "key-0"));
            CultureInfo.CurrentCulture = CultureInfo.ReadOnly(comma);
            Assert.Equal("1,5", LookupPerformanceTests.Lookup(path, "key-0"));
        }
        finally
        {
            CultureInfo.CurrentCulture = previous;
            LookupQueryCache.Clear();
        }
    }

    [Fact]
    public void AutomaticDependentFormula_ReReadsAfterEarlierWrite_LikeLegacyLoop()
    {
        var expected = new OrderedGrid(array: false);
        var actual = new OrderedGrid(array: false);
        var legacy = Legacy(expected);
        var optimized = RibbonTextEdit.Execute(actual, 6, 7, "a", true);
        Assert.Equal(legacy, optimized);
        Assert.Equal(expected.Inner.Formulas[5, 6], actual.Inner.Formulas[5, 6]);
        Assert.Equal(expected.Inner.Values[5, 6], actual.Inner.Values[5, 6]);
    }

    [Fact]
    public void MultiCellLegacyArray_StillRejectsPartialReplacement_InsteadOfBulkConstantizing()
    {
        var expected = new OrderedGrid(array: true);
        var actual = new OrderedGrid(array: true);
        Assert.Throws<COMException>(() => Legacy(expected));
        Assert.Throws<COMException>(() => RibbonTextEdit.Execute(actual, 6, 7, "a", true));
        Assert.Equal(expected.Inner.Values.Cast<object>(), actual.Inner.Values.Cast<object>());
        Assert.Equal(expected.Inner.Formulas.Cast<object>(), actual.Inner.Formulas.Cast<object>());
    }

    private static List<(string, int, int)> Legacy(OrderedGrid grid)
    {
        var hits = new List<(string, int, int)>();
        for (var row = 5; row <= 6; row++)
        {
            var block = new ExcelEditBlock(row, 7, 1, 1);
            var text = grid.ReadValues(block)[0, 0]?.ToString() ?? "";
            if (!text.Contains('a'))
                continue;
            hits.Add((text, row, 7));
            grid.WriteValues(
                block,
                new object[,]
                {
                    { text.Replace("a", "") },
                }
            );
        }
        return hits;
    }

    private sealed class OrderedGrid : ITextEditGrid
    {
        internal readonly TextSearchPerformanceEditTests.MemoryGrid Inner = new(6, 7);
        private readonly bool _array;

        internal OrderedGrid(bool array)
        {
            _array = array;
            Inner.Values[4, 6] = array ? "ax" : "a";
            Inner.Values[5, 6] = array ? "ay" : "ax";
            Inner.Formulas[4, 6] = array ? "={\"ax\";\"ay\"}" : null!;
            Inner.Formulas[5, 6] = array ? "={\"ax\";\"ay\"}" : "=G5&\"x\"";
        }

        public bool IsCurrent => true;

        public object[,] ReadValues(ExcelEditBlock block) => Inner.ReadValues(block);

        public object[,] ReadFormulas(ExcelEditBlock block) => Inner.ReadFormulas(block);

        public void WriteValues(ExcelEditBlock block, object[,] values)
        {
            if (_array && block.Rows == 1)
                throw new COMException(
                    "Cannot change part of an array.",
                    unchecked((int)0x800A03EC)
                );
            Inner.WriteValues(block, values);
            if (!_array && block.Row == 5 && Inner.Formulas[5, 6] != null)
                Inner.Values[5, 6] = (Inner.Values[4, 6]?.ToString() ?? "") + "x";
        }
    }
}
