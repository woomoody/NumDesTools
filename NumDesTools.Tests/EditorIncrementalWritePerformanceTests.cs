using System.IO.Compression;
using System.Text;
using NumDesTools.XlsxEditor;
using OfficeOpenXml;
using OfficeOpenXml.Style;
using Xunit.Abstractions;

namespace NumDesTools.Tests;

public sealed class EditorIncrementalWritePerformanceTests(ITestOutputHelper output)
{
    [Fact]
    public void DirtySharedStrings_PreserveTypesNullEmptyAndStyles_ComparedCellForCellWithEpplus()
    {
        var path = MultiSheetEditorPerformanceTests.MakeWorkbook(2, 12, 6);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        using (var p = new ExcelPackage(new FileInfo(path)))
        {
            var s = p.Workbook.Worksheets["Data0"];
            s.Cells[1, 1, 1, 6].Style.Font.Bold = true;
            s.Cells[1, 1, 1, 6].Style.Numberformat.Format = "0000";
            s.Cells[1, 1, 1, 6].Style.Fill.PatternType = ExcelFillStyle.Solid;
            s.Cells[1, 1, 1, 6].Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.Aqua);
            p.Save();
        }
        SheetWritePlan[] plans =
        [
            new(
                "Data0",
                false,
                12,
                6,
                null,
                [
                    (0, 0, "0012"),
                    (0, 1, " =not formula & <中文> "),
                    (0, 2, null),
                    (0, 3, ""),
                    (0, 4, "12.5"),
                    (0, 5, " space \n "),
                ]
            ),
        ];
        var actual = TestEnvironment.UniquePath("actual.xlsx");
        var expected = TestEnvironment.UniquePath("expected.xlsx");
        Assert.True(IncrementalOoxmlWriteBack.TryWrite(path, actual, plans));
        ExcelWriteBack.Write(path, expected, plans);
        AssertWorkbooksEqual(expected, actual);
        // A second incremental save exercises existing inline strings, not just shared strings.
        var second = TestEnvironment.UniquePath("second.xlsx");
        Assert.True(IncrementalOoxmlWriteBack.TryWrite(actual, second, plans));
        AssertWorkbooksEqual(expected, second);
        output.WriteLine(
            "EPPlus typed values/formula/text/style parity and second inline-string save passed."
        );
    }

    [Fact]
    public void TextEscapesAndControlCharacters_MatchEpplusWithoutOoxmlEscapeCorruption()
    {
        var path = MultiSheetEditorPerformanceTests.MakeWorkbook(1, 2, 6);
        SheetWritePlan[] plans =
        [
            new(
                "Data0",
                false,
                2,
                6,
                null,
                [
                    (0, 0, "literal _x0041_ _x005F_"),
                    (0, 1, "a\u0001b"),
                    (0, 2, "\r\n\t"),
                    (0, 3, "😀 中文"),
                ]
            ),
        ];
        var actual = TestEnvironment.UniquePath("escapes.xlsx");
        var expected = TestEnvironment.UniquePath("expected-escapes.xlsx");
        ExcelWriteBack.Write(path, expected, plans);
        Assert.True(IncrementalOoxmlWriteBack.TryWrite(path, actual, plans));
        AssertWorkbooksEqual(expected, actual);
    }

    [Fact]
    public void UnchangedEntries_KeepCompressedPayloadBytes_NotInflateRecompress()
    {
        var path = MultiSheetEditorPerformanceTests.MakeWorkbook(2, 12, 6);
        using (var z = ZipFile.Open(path, ZipArchiveMode.Update))
        {
            var entry = z.CreateEntry(
                "customXml/opaque.bin",
                System.IO.Compression.CompressionLevel.NoCompression
            );
            using var s = entry.Open();
            s.Write(Enumerable.Repeat((byte)65, 40000).ToArray());
        }
        var target = TestEnvironment.UniquePath("raw-copy.xlsx");
        Assert.True(
            IncrementalOoxmlWriteBack.TryWrite(
                path,
                target,
                [new("Data0", false, 12, 6, null, [(0, 0, "changed")])]
            )
        );
        using var original = new ICSharpCode.SharpZipLib.Zip.ZipFile(path);
        foreach (ICSharpCode.SharpZipLib.Zip.ZipEntry entry in original)
            if (entry.Name != "xl/worksheets/sheet2.xml")
                Assert.Equal(RawPayload(path, entry.Name), RawPayload(target, entry.Name));
    }

    [Fact]
    public void PrefixedXmlAndReorderedStyledEmptyCell_MatchEpplus()
    {
        var source = MultiSheetEditorPerformanceTests.MakeWorkbook(1, 6, 6);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        using (var p = new ExcelPackage(new FileInfo(source)))
        {
            var cell = p.Workbook.Worksheets["Data0"].Cells[1, 1];
            cell.Value = null;
            cell.Style.Font.Bold = true;
            p.Workbook.Worksheets["Data0"].Cells[2, 3].Value = true;
            p.Save();
        }
        using (var zip = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            var entry = zip.GetEntry("xl/worksheets/sheet2.xml")!;
            System.Xml.Linq.XDocument xml;
            using (var s = entry.Open())
                xml = System.Xml.Linq.XDocument.Load(s);
            var ns = xml.Root!.Name.Namespace;
            xml.Root.Attribute("xmlns")?.Remove();
            xml.Root.Add(
                new System.Xml.Linq.XAttribute(
                    System.Xml.Linq.XNamespace.Xmlns + "s",
                    ns.NamespaceName
                )
            );
            foreach (var cell in xml.Descendants(ns + "c"))
            {
                var reference = cell.Attribute("r");
                reference?.Remove();
                if (reference is not null)
                    cell.Add(reference); // r is deliberately not the first attribute.
            }
            entry.Delete();
            using var rewritten = zip.CreateEntry("xl/worksheets/sheet2.xml").Open();
            xml.Save(rewritten);
        }
        SheetWritePlan[] plans = [new("Data0", false, 6, 6, null, [(0, 0, "styled sparse")])];
        var actual = TestEnvironment.UniquePath("prefixed.xlsx");
        var expected = TestEnvironment.UniquePath("prefixed-expected.xlsx");
        ExcelWriteBack.Write(source, expected, plans);
        Assert.True(IncrementalOoxmlWriteBack.TryWrite(source, actual, plans));
        AssertWorkbooksEqual(expected, actual);
    }

    [Theory]
    [InlineData("formula")]
    [InlineData("dirty-formula")]
    [InlineData("shared-formula")]
    [InlineData("array-formula")]
    [InlineData("untouched-formula")]
    [InlineData("drawing")]
    [InlineData("sparse")]
    [InlineData("structure")]
    public void UnsupportedPlans_LeaveExactTargetBytes_AndPreserveExistingFallbackOutcome(
        string kind
    )
    {
        var source = MultiSheetEditorPerformanceTests.MakeWorkbook(2, 6, 6);
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        using (var p = new ExcelPackage(new FileInfo(source)))
        {
            if (kind is "formula" or "dirty-formula" or "untouched-formula")
            {
                var sheet = p.Workbook.Worksheets[kind == "untouched-formula" ? "Data1" : "Data0"];
                sheet.Cells[2, 2].Formula = "1+2";
                sheet.Calculate();
            }
            if (kind is "shared-formula" or "array-formula")
            {
                var sheet = p.Workbook.Worksheets["Data0"];
                if (kind == "shared-formula")
                    sheet.Cells[2, 2, 3, 2].Formula = "1+2";
                else
                    sheet.Cells[2, 2, 3, 2].CreateArrayFormula("1+2", false);
                sheet.Calculate();
            }
            if (kind == "drawing")
                p.Workbook.Worksheets["Data0"]
                    .Drawings.AddChart(
                        "chart",
                        OfficeOpenXml.Drawing.Chart.eChartType.ColumnClustered
                    );
            p.Save();
        }
        SheetWritePlan[] plans =
            kind == "structure"
                ?
                [
                    new(
                        "Data0",
                        true,
                        1,
                        2,
                        new[,]
                        {
                            { "new", "shape" },
                        },
                        []
                    ),
                ]
                :
                [
                    new(
                        "Data0",
                        false,
                        6,
                        6,
                        null,
                        kind == "sparse" ? [(99, 3, "new sparse")]
                            : kind == "dirty-formula" ? [(1, 1, "edited")]
                            : [(0, 0, "edited")]
                    ),
                    new("Data1", false, 6, 6, null, []),
                ];
        var target = TestEnvironment.UniquePath("target.xlsx");
        File.Copy(source, target);
        var before = File.ReadAllBytes(target);
        Assert.False(IncrementalOoxmlWriteBack.TryWrite(source, target, plans));
        Assert.Equal(before, File.ReadAllBytes(target));
        var expected = TestEnvironment.UniquePath("expected-fallback.xlsx");
        if (kind == "array-formula")
        {
            // Existing ExcelWriteBack cannot clear one cell of a multi-cell array formula.
            // Preserve that explicit failure, never publish partial output or silently retain formulas.
            var direct = Assert.Throws<InvalidOperationException>(() =>
                ExcelWriteBack.Write(source, expected, plans)
            );
            Assert.Contains("array-formula", direct.Message);
            var failed = AtomicFileWriter.Write(
                target,
                temp =>
                {
                    if (!IncrementalOoxmlWriteBack.TryWrite(source, temp, plans))
                        ExcelWriteBack.Write(source, temp, plans);
                }
            );
            Assert.False(failed.Succeeded);
            Assert.IsType<InvalidOperationException>(failed.Error);
            Assert.Equal(before, File.ReadAllBytes(target));
            output.WriteLine(
                "Known pre-existing EPPlus array-formula clearing limitation: explicit failure, exact target bytes retained."
            );
            return;
        }
        ExcelWriteBack.Write(source, expected, plans);
        var result = AtomicFileWriter.Write(
            target,
            temp =>
            {
                if (!IncrementalOoxmlWriteBack.TryWrite(source, temp, plans))
                    ExcelWriteBack.Write(source, temp, plans);
            }
        );
        Assert.True(result.Succeeded, result.Error?.ToString());
        AssertWorkbooksEqual(expected, target);
    }

    [Fact]
    public void MalformedSecondSheetAndLockedPublish_LeaveExistingTargetAndTemplateBytesUntouched()
    {
        var source = MultiSheetEditorPerformanceTests.MakeWorkbook(2, 6, 6);
        var target = TestEnvironment.UniquePath("existing.xlsx");
        File.Copy(source, target);
        var before = File.ReadAllBytes(target);
        using (var zip = ZipFile.Open(source, ZipArchiveMode.Update))
        {
            zip.GetEntry("xl/worksheets/sheet3.xml")!.Delete();
            using var s = zip.CreateEntry("xl/worksheets/sheet3.xml").Open();
            s.Write(Encoding.UTF8.GetBytes("<worksheet><broken"));
        }
        var templateBytes = File.ReadAllBytes(source);
        Assert.False(
            IncrementalOoxmlWriteBack.TryWrite(
                source,
                target,
                [
                    new("Data0", false, 6, 6, null, [(0, 0, "changed")]),
                    new("Data1", false, 6, 6, null, [(0, 0, "changed")]),
                ]
            )
        );
        Assert.Equal(before, File.ReadAllBytes(target));
        Assert.Equal(templateBytes, File.ReadAllBytes(source));
        source = MultiSheetEditorPerformanceTests.MakeWorkbook(1, 6, 6);
        using (var locked = new FileStream(target, FileMode.Open, FileAccess.Read, FileShare.Read))
            Assert.False(
                IncrementalOoxmlWriteBack.TryWrite(
                    source,
                    target,
                    [new("Data0", false, 6, 6, null, [(0, 0, "changed")])]
                )
            );
        Assert.Equal(before, File.ReadAllBytes(target));
    }

    [Fact]
    public void NoChangesAreByteIdentical_AndSamePathPublicationIsSupported()
    {
        var source = MultiSheetEditorPerformanceTests.MakeWorkbook(1, 6, 6);
        var before = File.ReadAllBytes(source);
        Assert.True(
            IncrementalOoxmlWriteBack.TryWrite(
                source,
                source,
                [new("Data0", false, 6, 6, null, [])]
            )
        );
        Assert.Equal(before, File.ReadAllBytes(source));
        Assert.True(
            IncrementalOoxmlWriteBack.TryWrite(
                source,
                source,
                [new("Data0", false, 6, 6, null, [(0, 0, "same path")])]
            )
        );
        using var result = new ExcelPackage(new FileInfo(source));
        Assert.Equal("same path", result.Workbook.Worksheets["Data0"].Cells[1, 1].Value);
    }

    [Fact]
    public void UnchangedPlannedSheets_AreValidatedWithoutAllocatingCellCopies()
    {
        var source = MultiSheetEditorPerformanceTests.MakeWorkbook(6, 1000, 8);
        var plans = Enumerable
            .Range(0, 6)
            .Select(i => new SheetWritePlan(
                "Data" + i,
                false,
                1000,
                8,
                null,
                i == 0 ? [(0, 0, "changed")] : []
            ))
            .ToArray();
        var target = TestEnvironment.UniquePath("allocation.xlsx");
        Assert.True(IncrementalOoxmlWriteBack.TryWrite(source, target, plans)); // Warm codec/JIT.
        var start = GC.GetAllocatedBytesForCurrentThread();
        Assert.True(IncrementalOoxmlWriteBack.TryWrite(source, target, plans));
        var allocated = GC.GetAllocatedBytesForCurrentThread() - start;
        output.WriteLine($"48,000 planned cells; 1 dirty cell; allocated={allocated}");
        Assert.True(
            allocated < 2_000_000,
            $"Unchanged-sheet validation copied cell content: {allocated} allocated bytes"
        );
    }

    internal static byte[] RawPayload(string path, string entryName)
    {
        using var zip = new ICSharpCode.SharpZipLib.Zip.ZipFile(path);
        var entry = zip.GetEntry(entryName);
        Assert.NotNull(entry);
        using var file = File.OpenRead(path);
        using var reader = new BinaryReader(file);
        file.Position = entry.Offset + 26;
        var names = reader.ReadUInt16();
        var extra = reader.ReadUInt16();
        file.Position += names + extra;
        return reader.ReadBytes(checked((int)entry.CompressedSize));
    }

    internal static void AssertWorkbooksEqual(string expected, string actual)
    {
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
        using var e = new ExcelPackage(new FileInfo(expected));
        using var a = new ExcelPackage(new FileInfo(actual));
        Assert.Equal(
            e.Workbook.Worksheets.Select(s => s.Name),
            a.Workbook.Worksheets.Select(s => s.Name)
        );
        foreach (var es in e.Workbook.Worksheets)
        {
            var s = a.Workbook.Worksheets[es.Name];
            Assert.Equal(es.Dimension?.Address, s.Dimension?.Address);
            if (es.Dimension is null)
                continue;
            for (var r = 1; r <= es.Dimension.End.Row; r++)
            for (var c = 1; c <= es.Dimension.End.Column; c++)
            {
                var ec = es.Cells[r, c];
                var ac = s.Cells[r, c];
                Assert.Equal(ec.Value, ac.Value);
                Assert.Equal(ec.Formula, ac.Formula);
                Assert.Equal(ec.Text, ac.Text);
                Assert.Equal(ec.Style.Numberformat.Format, ac.Style.Numberformat.Format);
                Assert.Equal(ec.Style.Font.Bold, ac.Style.Font.Bold);
                Assert.Equal(ec.Style.Fill.PatternType, ac.Style.Fill.PatternType);
                Assert.Equal(ec.Style.Fill.BackgroundColor.Rgb, ac.Style.Fill.BackgroundColor.Rgb);
            }
        }
    }
}
