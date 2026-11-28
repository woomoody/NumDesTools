using System.IO;
using OfficeOpenXml;

namespace NumDesTools.XlsxEditor;

/// <summary>
/// 单个 sheet 的写回计划（纯数据，UI 线程从 ColumnStore 组装，后台线程消费——不持有 ColumnStore 引用，
/// 避免跨线程访问）。<see cref="Full"/>=true 时整表重写（结构变更后行号已相对原文件移位，无法逐格增量）；
/// =false 时只写 <see cref="DirtyCells"/> 里的格子（增量）。
/// </summary>
public sealed record SheetWritePlan(
    string SheetName,
    bool Full,
    int RowCount,
    int ColCount,
    string[,]? FullData,
    IReadOnlyList<(int Row, int Col, string? Value)> DirtyCells
);

/// <summary>
/// P4 写回优化：以原文件为模板（保留样式/列宽/行高/条件格式/数据验证），
/// 如果包含公式或绘图则拒绝回退保存，避免丢失数据。
/// 支持"只写脏格"（增量）与"整表重写"（结构变更后 fallback）两种。
/// <para>
/// 纯 IO（不依赖 WPF/DataGrid），可单测。原子写由调用方用 <see cref="AtomicFileWriter"/> 包裹：
/// 本类只负责"以 templatePath 为模板 → 写到 outputPath"，不做 File.Replace。
/// </para>
/// </summary>
public static class ExcelWriteBack
{
    /// <summary>
    /// 以 <paramref name="templatePath"/> 为模板打开，安全检查后按 <paramref name="plans"/> 写回值，
    /// 保存到 <paramref name="outputPath"/>。EPPlus 入口设非商用 License（仓库铁律）。
    /// </summary>
    public static void Write(
        string templatePath,
        string outputPath,
        IReadOnlyList<SheetWritePlan> plans
    )
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(templatePath);
        ArgumentException.ThrowIfNullOrWhiteSpace(outputPath);
        ArgumentNullException.ThrowIfNull(plans);

        // 仓库铁律：每个 EPPlus 入口都必须设非商用 License（幂等，重复设无害）。
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");

        using var package = new ExcelPackage(new FileInfo(templatePath));
        // The fallback rewrites the package and full plans replace all cell values. Never
        // silently destroy formulas or drawings in any sheet, including hidden sheets.
        foreach (var sheet in package.Workbook.Worksheets)
            EnsureNoFormulaOrDrawing(sheet);
        foreach (var plan in plans)
        {
            var sheet = package.Workbook.Worksheets[plan.SheetName];
            if (sheet is null)
            {
                continue;
            }

            if (plan.Full)
            {
                WriteFull(sheet, plan);
            }
            else
            {
                WriteDirtyOnly(sheet, plan);
            }
        }

        package.SaveAs(new FileInfo(outputPath));
    }

    /// <summary>Reject fallback before mutating any workbook that contains drawings or formulas.</summary>
    private static void EnsureNoFormulaOrDrawing(OfficeOpenXml.ExcelWorksheet sheet)
    {
        if (sheet.Drawings.Count > 0)
            throw new InvalidOperationException($"工作表 {sheet.Name} 包含图表或绘图对象，当前保存方式无法保证保留，已阻止保存；原文件未修改。");

        var dim = sheet.Dimension;
        if (dim is null)
            return;

        for (var r = dim.Start.Row; r <= dim.End.Row; r++)
        for (var c = dim.Start.Column; c <= dim.End.Column; c++)
        {
            var cell = sheet.Cells[r, c];
            if (!string.IsNullOrEmpty(cell.Formula) || !string.IsNullOrEmpty(cell.FormulaR1C1))
                throw new InvalidOperationException($"工作表 {sheet.Name} 包含公式，当前保存方式无法保证保留，已阻止保存；原文件未修改。");
        }
    }

    /// <summary>整表重写：删除模板多余行/列后，批量 range SetValue（结构变更 fallback）。</summary>
    private static void WriteFull(OfficeOpenXml.ExcelWorksheet sheet, SheetWritePlan plan)
    {
        var existingRows = sheet.Dimension?.End.Row ?? 0;
        var existingCols = sheet.Dimension?.End.Column ?? 0;

        if (plan.RowCount < existingRows)
        {
            sheet.DeleteRow(plan.RowCount + 1, existingRows - plan.RowCount);
        }

        if (plan.ColCount < existingCols)
        {
            sheet.DeleteColumn(plan.ColCount + 1, existingCols - plan.ColCount);
        }

        if (plan.RowCount > 0 && plan.ColCount > 0 && plan.FullData is not null)
        {
            sheet.Cells[1, 1, plan.RowCount, plan.ColCount].Value = plan.FullData;
        }
    }

    /// <summary>增量写：只把脏格（0-based row/col）逐个写到模板对应单元格（1-based）。</summary>
    private static void WriteDirtyOnly(OfficeOpenXml.ExcelWorksheet sheet, SheetWritePlan plan)
    {
        foreach (var (row, col, value) in plan.DirtyCells)
        {
            // ColumnStore 0-based → EPPlus 1-based
            sheet.Cells[row + 1, col + 1].Value = value;
        }
    }
}
