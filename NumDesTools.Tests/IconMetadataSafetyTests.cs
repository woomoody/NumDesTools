using NumDesTools;

namespace NumDesTools.Tests;

public sealed class IconMetadataSafetyTests
{
    [Fact]
    public void NullOptionalMetadata_PreservesHitAndFollowingRequestedCard()
    {
        IDictionary<string, object>[] rows =
        [
            new Dictionary<string, object>
            {
                ["B"] = "123456",
                ["C"] = null!,
                ["F"] = "icons",
                ["G"] = "missing-image",
            },
            new Dictionary<string, object>
            {
                ["B"] = "234567",
                ["C"] = "valid note",
                ["F"] = "icons",
                ["G"] = "valid-image",
            },
        ];

        var hits = MultiIdSheetSearch.Search(
            ["c_icons"],
            ["123456", "234567"],
            ["C", "F", "G"],
            "B",
            _ => rows
        );

        Assert.Equal(new[] { "123456", "234567" }, hits.Keys);
        Assert.Equal(new[] { "", "icons", "missing-image" }, hits["123456"]);
        Assert.Equal(new[] { "valid note", "icons", "valid-image" }, hits["234567"]);
    }

    [Fact]
    public void ActualMiniExcelBlankMetadata_PreservesAllThreeOptionalFields()
    {
        var root = Path.Combine(Path.GetTempPath(), "NumDesTools-IconSafety-" + Guid.NewGuid());
        Directory.CreateDirectory(root);
        try
        {
            OfficeOpenXml.ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");
            var path = Path.Combine(root, "icons.xlsx");
            using (var book = new OfficeOpenXml.ExcelPackage())
            {
                var sheet = book.Workbook.Worksheets.Add("c_icons");
                sheet.Cells[5, 2].Value = "123456";
                sheet.Cells[6, 2].Value = "234567";
                sheet.Cells[6, 3].Value = "valid note";
                sheet.Cells[6, 6].Value = "icons";
                sheet.Cells[6, 7].Value = "valid-image";
                book.SaveAs(new FileInfo(path));
            }

            var hits = MultiIdSheetSearch.Search(
                ["c_icons"],
                ["123456", "234567"],
                ["C", "F", "G"],
                "B",
                sheet =>
                    MiniExcelLibs
                        .MiniExcel.Query(path, sheetName: sheet)
                        .Cast<IDictionary<string, object>>()
            );

            Assert.Equal(new[] { "123456", "234567" }, hits.Keys);
            Assert.Equal(new[] { "", "", "" }, hits["123456"]);
            Assert.Equal(new[] { "valid note", "icons", "valid-image" }, hits["234567"]);
        }
        finally
        {
            Directory.Delete(root, true);
        }
    }

    [Fact]
    public void MissingRequestedColumn_IsStillAnExplicitSchemaError()
    {
        IDictionary<string, object>[] rows =
        [
            new Dictionary<string, object> { ["B"] = "123456", ["C"] = "note" },
        ];

        Assert.Throws<KeyNotFoundException>(() =>
            MultiIdSheetSearch.Search(["c_icons"], ["123456"], ["C", "F", "G"], "B", _ => rows)
        );
    }

    [Fact]
    public void LaterSheetEmptyMetadata_OverridesEarlierHitWithoutLosingRequestOrder()
    {
        var earlier = new Dictionary<string, object>
        {
            ["B"] = "123456",
            ["C"] = "earlier",
            ["F"] = "icons",
            ["G"] = "old-image",
        };
        var later = new Dictionary<string, object>
        {
            ["B"] = "123456",
            ["C"] = null!,
            ["F"] = null!,
            ["G"] = null!,
        };
        var hits = MultiIdSheetSearch.Search(
            ["c_first", "c_second"],
            ["123456"],
            ["C", "F", "G"],
            "B",
            sheet => [sheet == "c_first" ? earlier : later]
        );

        Assert.Equal(new[] { "", "", "" }, hits["123456"]);
    }
}
