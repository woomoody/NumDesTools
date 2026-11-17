using System.Text.RegularExpressions;
using ExcelDna.Integration;

namespace NumDesTools;

public partial class ExcelUdf
{
    /// <summary>
    /// 按两个同形状 Range 的位置一一配对，依次对输入字符串执行正则替换。
    /// 例如：ReplaceKeys(A1, B1:B3, C1:C3) 会依次执行 B1→C1、B2→C2、B3→C3。
    /// </summary>
    [ExcelFunction(
        Category = "UDF-查找值",
        IsVolatile = true,
        IsMacroType = true,
        Description = "按位置一一对应执行多组正则替换"
    )]
    public static string ReplaceKeys(
        [ExcelArgument(AllowReference = true, Description = "输入字符串", Name = "单元格")]
            string inputRange,
        [ExcelArgument(AllowReference = true, Description = "正则方案 Range", Name = "正则方案 Range")]
            object[,] regexMethods,
        [ExcelArgument(AllowReference = true, Description = "替换值 Range", Name = "替换值 Range")]
            object[,] replaceValues
    )
    {
        if (
            regexMethods.GetLength(0) != replaceValues.GetLength(0)
            || regexMethods.GetLength(1) != replaceValues.GetLength(1)
        )
            return "正则范围与替换范围尺寸不一致";

        var result = inputRange ?? string.Empty;
        for (var row = 0; row < regexMethods.GetLength(0); row++)
        for (var col = 0; col < regexMethods.GetLength(1); col++)
        {
            var regexValue = regexMethods[row, col];
            var replacementValue = replaceValues[row, col];
            var regexBlank = IsExcelBlank(regexValue);
            var replacementBlank = IsExcelBlank(replacementValue);

            if (regexBlank && replacementBlank)
                continue;
            if (regexBlank || replacementBlank)
                return $"正则范围与替换范围第{row + 1}行第{col + 1}列必须同时填写";

            try
            {
                result = Regex.Replace(
                    result,
                    ConvertCellToString(regexValue),
                    ConvertCellToString(replacementValue)
                );
            }
            catch (ArgumentException ex)
            {
                return $"正则表达式错误：{ex.Message}";
            }
        }

        return result;
    }

    private static bool IsExcelBlank(object? value) => value is null or ExcelEmpty;

    private static string ConvertCellToString(object value) => value.ToString() ?? string.Empty;
}
