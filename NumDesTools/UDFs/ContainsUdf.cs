using ExcelDna.Integration;

namespace NumDesTools;

public partial class ExcelUdf
{
    [ExcelFunction(Category = "UDF-字符串", Description = "判断文本是否包含指定内容，不区分大小写")]
    public static object Contains(
        [ExcelArgument(Name = "文本", Description = "要检查的文本或单元格")] object text,
        [ExcelArgument(Name = "查找内容", Description = "要查找的内容")] object search
    )
    {
        if (text is ExcelError textError)
            return textError;
        if (search is ExcelError searchError)
            return searchError;
        if (text is object[,] || search is object[,])
            return ExcelError.ExcelErrorValue;

        var textValue =
            text is null or ExcelEmpty or ExcelMissing ? string.Empty : text.ToString() ?? string.Empty;
        var searchValue =
            search is null or ExcelEmpty or ExcelMissing
                ? string.Empty
                : search.ToString() ?? string.Empty;
        return textValue.Contains(searchValue, StringComparison.OrdinalIgnoreCase);
    }
}
