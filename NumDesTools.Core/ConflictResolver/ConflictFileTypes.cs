namespace NumDesTools.ConflictResolver;

/// <summary>
/// 能走单元格级三方比对的表格类型。xlsm 与 xlsx 同为 OOXML，读写机制一致，宏(vbaProject.bin)写回时原样保留；
/// xlsb / xls 是二进制格式，EPPlus 和 MiniExcel 都读不了，不纳入。
/// </summary>
public static class ConflictFileTypes
{
    public static bool IsDiffableTable(string path) =>
        path.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)
        || path.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase);

    public const string DialogFilter = "Excel 文件|*.xlsx;*.xlsm";
}
