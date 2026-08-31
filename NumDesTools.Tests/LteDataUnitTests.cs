using System.Collections.Generic;
using NumDesTools.Battle;
using Xunit;

namespace NumDesTools.Tests;

public class LteDataUnitTests
{
    // baseDic 辅助：按 LTE【基础】列顺序构造一行数据
    // [0]=数据编号, [1]=资源编号, [2]=图片编号, [3]=首次出现,
    // [4]=唯一代号, [5]=代号, [6]=当前包装, [7]=级别, [8]=类型
    private static List<string> MakeBaseRow(
        string id,
        string prefabId = "",
        string iconId = "",
        string firstMap = "",
        string onlyName = "",
        string name = "",
        string package = "",
        string level = "",
        string type = ""
    ) => new() { id, prefabId, iconId, firstMap, onlyName, name, package, level, type };

    // -------- FixFieldData --------

    [Fact]
    public void FixFieldData_FindByName_地标路径_返回正确fixData()
    {
        var baseDic = new Dictionary<string, List<string>>
        {
            ["100010001"] = MakeBaseRow("100010001", name: "A1", package: "pkgA", type: "地标"),
        };

        var (fixData, findData, id) = LteData.FixFieldData("A1", "2", "地标", baseDic);

        Assert.Equal("100010001", id);
        Assert.Equal("100010001", findData);
        Assert.Contains("14,100010001", fixData);
    }

    [Fact]
    public void FixFieldData_NameEmpty_唯一代号回退_返回正确id()
    {
        // name列（[5]）为空，唯一代号列（[4]）有值 "1L-A3"
        var baseDic = new Dictionary<string, List<string>>
        {
            ["100010003"] = MakeBaseRow(
                "100010003",
                onlyName: "1L-A3",
                name: "",
                package: "pkgA",
                type: "链"
            ),
        };

        var (fixData, _, id) = LteData.FixFieldData("1L-A3", "", "链", baseDic);

        Assert.Equal("100010003", id);
    }

    [Fact]
    public void FixFieldData_链类型_返回正确fixData()
    {
        var baseDic = new Dictionary<string, List<string>>
        {
            ["100010001"] = MakeBaseRow("100010001", name: "链A", package: "pkgB", type: "链"),
        };

        var (fixData, _, id) = LteData.FixFieldData("链A", "", "链", baseDic);

        Assert.Equal("100010001", id);
        Assert.Contains("7,100010001", fixData);
    }

    // -------- SetDic / GetDic 联合测试 --------

    [Fact]
    public void SetDic_ThenGetDic_返回存入的链列表()
    {
        // dep="100010001" → Set(dep, 2, "00") = "100010000"（key in strDic）
        // idList 含 100010001..100010003，其中 +1=100010001, +2=100010002, +3=100010003
        var exportWildcardDyData = new Dictionary<string, string>
        {
            ["dep"] = "100010001",
            ["链长"] = "3",
        };
        var strDic = new Dictionary<string, Dictionary<string, List<string>>>();
        var idList = new List<string> { "100010001", "100010002", "100010003" };

        LteCore.SetDic(exportWildcardDyData, strDic, "myDic", "dep", "2", "00", "链长", idList);

        Assert.True(strDic.ContainsKey("myDic"));

        // GetDic：itemKey = 某个在 linkList 里的 id，val 必须在 dependsValueList 中
        // linkList 包含 100010001（i=0, fixWildcardValue+1=100010001，在 idList 里）
        var dy2 = new Dictionary<string, string> { ["itemKey"] = "100010001" };
        var res = LteCore.GetDic(strDic, dy2, "myDic", "itemKey", "2", "00");
        Assert.False(string.IsNullOrEmpty(res));
    }

    // -------- DescribeCommandError --------
    // 真实复现"文件被占用"场景：用FileStream独占锁住一个xlsx，再让EPPlus往同一路径SaveAs，
    // 验证EPPlus真实抛出的异常链结构跟plugin.log里记录的一致，且DescribeCommandError能正确识别
    [Fact]
    public void DescribeCommandError_文件被占用_识别出友好提示()
    {
        OfficeOpenXml.ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
        var path = Path.Combine(Path.GetTempPath(), $"lte_lock_test_{Guid.NewGuid():N}.xlsx");
        try
        {
            using (var pkg = new OfficeOpenXml.ExcelPackage())
            {
                pkg.Workbook.Worksheets.Add("Sheet1");
                pkg.SaveAs(new FileInfo(path));
            }

            using var lockStream = new FileStream(
                path,
                FileMode.Open,
                FileAccess.ReadWrite,
                FileShare.None
            );

            Exception? caught = null;
            try
            {
                using var pkg2 = new OfficeOpenXml.ExcelPackage(new FileInfo(path));
                pkg2.Workbook.Worksheets.Add("Sheet2");
                pkg2.Save();
            }
            catch (Exception ex)
            {
                caught = ex;
            }

            Assert.NotNull(caught);
            var message = LteData.DescribeCommandError(caught);
            Assert.Contains("请先关闭该文件后重试", message);
        }
        finally
        {
            if (File.Exists(path))
                File.Delete(path);
        }
    }

    // -------- SetExcelObjectEpPlus 缓存 --------
    // 验证同一个文件路径在同一次导出里被多个模版条目引用时，只真正open一次——
    // 不缓存的话每次都是 new ExcelPackage(...)，这正是导致自锁的根因
    [Fact]
    public void SetExcelObjectEpPlus_传入共享缓存_同路径只打开一次()
    {
        OfficeOpenXml.ExcelPackage.License.SetNonCommercialPersonal("NumDesTools.Tests");
        var dir = Path.Combine(Path.GetTempPath(), $"lte_cache_test_{Guid.NewGuid():N}");
        Directory.CreateDirectory(dir);
        var fileName = "Help.xlsx";
        var path = Path.Combine(dir, fileName);
        try
        {
            using (var pkg = new OfficeOpenXml.ExcelPackage())
            {
                pkg.Workbook.Worksheets.Add("Help");
                pkg.Workbook.Worksheets.Add("HelpChildPrefab");
                pkg.SaveAs(new FileInfo(path));
            }

            var packageCache = new Dictionary<string, OfficeOpenXml.ExcelPackage>();

            PubMetToExcel.SetExcelObjectEpPlus(
                dir,
                "Help.xlsx#Help",
                out _,
                out var excel1,
                packageCache
            );
            PubMetToExcel.SetExcelObjectEpPlus(
                dir,
                "Help.xlsx#HelpChildPrefab",
                out _,
                out var excel2,
                packageCache
            );

            Assert.Same(excel1, excel2);
            Assert.Single(packageCache);

            excel1.Dispose();
        }
        finally
        {
            if (Directory.Exists(dir))
                Directory.Delete(dir, recursive: true);
        }
    }
}
