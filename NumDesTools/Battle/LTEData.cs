using System.Runtime.Versioning;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Documents;
using Microsoft.VisualBasic;
using NumDesTools.UI;
using OfficeOpenXml;

namespace NumDesTools.Battle;

[SupportedOSPlatform("windows")]
public partial class LteData
{
    // Introduce optional Excel host for easier testing; fall back to NumDesAddIn if not provided
    public static IExcelHost ExcelHostInstance { get; set; }

    private static Workbook Wk =>
        (ExcelHostInstance?.GetActiveWorkbook() as Workbook) ?? AppServices.App.ActiveWorkbook;

    private static string WkPath => Wk.Path;

    private static readonly Regex _digitsRegex = new(@"\d+", RegexOptions.Compiled);

    private static readonly Dictionary<string, (string id, string idType)> _sheetTypeMap = new(
        StringComparer.Ordinal
    )
    {
        ["LTE【基础】"] = ("数据编号", "类型"),
        ["LTE【任务】"] = ("任务编号", "类型"),
        ["LTE【寻找】"] = ("寻找编号", "类型"),
        ["LTE【地组】"] = ("地组编号", "类型"),
        ["LTE【通用】"] = ("数据编号", "类型"),
    };

    private const int BaseDataTagCol = 0;
    private const int BaseDataStartCol = 1;
    private const int FindDataTagCol = 0;
    private const int FindDataStartCol = 1;
    private const int FindDataEndCol = 9;
    private const int TaskDataTagCol = 15;
    private const int TaskDataStartCol = 16;
    private const int TaskDataEndCol = 27;
    private const int FieldDataTagCol = 13;
    private const int FieldDataStartCol = 14;
    private const int FieldDataEndCol = 23;

    // baseDic 原始列索引（与 LTE【基础】表列顺序对应）
    private const int BaseDicColPrefabId = 1;
    private const int BaseDicColIconId = 2;
    private const int BaseDicColFirstMap = 3;
    private const int BaseDicColOnlyName = 4;
    private const int BaseDicColName = 5;
    private const int BaseDicColPackage = 6;
    private const int BaseDicColLevel = 7;
    private const int BaseDicColType = 8;

    // baseDic 计算列索引（由 BaseData() 按顺序 .Add() 追加，原始列之后）
    private const int BaseDicCalcFindType = 9;
    private const int BaseDicCalcFindDetailType = 10;
    private const int BaseDicCalcLinkMax = 11;
    private const int BaseDicCalcFiveMergeTip = 12;

    // WriteExcelDataC 的"清空到末行"哨兵值
    private const int ClearToLastRow = 10000;

    // 活动编号除数（设计表 B1 存储的是 activityId * 10000）
    private const int ActivityIdDivisor = 10000;

    // LTE 任务/地组 寻找关系格式串片段
    private const string FindLinkMapEntrance = "{20,\"UILteMapEntrance\",";
    private const string FindLinkEndNormal = "},{8,9999}";
    private const string FindLinkEndPortal = "},{8,9993}";

    private static readonly List<object> _taskTitleArray = new List<object>()
    {
        "任务编号",
        "任务描述",
        "类型",
        "任务目标",
        "触发对话",
        "类型ID",
        "任务目标ID",
        "解锁任务",
        "所在地图",
        "寻找关系",
        "任务时间",
        "目标等级",
    };

    private const string ActivityIdIndex = "B1";
    private const string ActivityDataMinIndex = "C1";
    private const string ActivityDataMaxIndex = "D1";
    private const string ActivityNameMinIndex = "E1";
    private const string ActivityFieldIndex = "G1";

    private static Dictionary<string, string> OutputWildcardPubDic
    {
        get
        {
            var sheet = Wk.Worksheets["LTE【设计】"];
            return new Dictionary<string, string>
            {
                ["活动编号"] = (
                    sheet.Range[ActivityIdIndex].Value2 / ActivityIdDivisor
                )?.ToString(),
                ["活动备注"] = sheet.Range[ActivityNameMinIndex].Value2?.ToString(),
                ["活动地组"] = sheet.Range[ActivityFieldIndex].Value2?.ToString(),
            };
        }
    }
    public static (string? Name, string? Email) GitConfig = SvnGitTools.GetGitUserInfo();

    private static void RunLteCommand(
        CommandBarButton ctrl,
        ref bool cancelDefault,
        string commandName,
        System.Action body
    )
    {
        cancelDefault = true;
        // 大表读写期间让后台索引重建让路，避免两边同时占内存
        using var heavy = ExcelIndex.HeavyWork.Begin();
        try
        {
            body();
        }
        catch (Exception ex)
        {
            PluginLog.Write($"[LTEData] {commandName} CRASH: {ex}");
            MessageBox.Show(
                DescribeCommandError(ex),
                "错误",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error
            );
        }
    }

    // 文件被占用等常见异常藏在InnerException深处，ex.Message只会显示最外层"Error saving file"这种没用的话，
    // 走一遍InnerException链把真正原因（如“正被其他程序占用”）提到最前面，用户才知道该怎么办
    internal static string DescribeCommandError(Exception ex)
    {
        for (var cur = ex; cur != null; cur = cur.InnerException)
        {
            if (
                cur is IOException { Message: var msg }
                && msg.Contains("being used by another process")
            )
                return $"文件正被其他程序（可能是Excel自己）占用，请先关闭该文件后重试。\n{msg}";
        }
        return $"操作失败，已记录日志。\n{ex.Message}";
    }

    // 读取当前工作簿中指定 sheet 的 ListObject；找不到时弹提示并返回 null
    private static ListObject RequireListObject(string sheetName, string tableName)
    {
        var list = PubMetToExcel.GetExcelListObjects(sheetName, tableName);
        if (list == null)
            MessageBox.Show($"「{sheetName}」中找不到名称为「{tableName}」的表格，请检查");
        return list;
    }
}
