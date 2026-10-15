//! 视图导出（T2.5）：把「当前视图」（排序/筛选后）导出为 TSV 文本或文件。
//!
//! 设计约定：
//! - 导出的是**视图顺序**（`data_row_at(0..visible_row_count)`），不重复导出冻结行；
//! - 懒加载大表只导出**已物化**的行，摘要里的行数即真实导出行数；
//! - 单元格内的制表符/换行会破坏 TSV 结构，统一替换为空格；
//! - 文件写 UTF-8 **带 BOM**，Excel 打开中文表头不会乱码。

use crate::app::App;
use crate::model::CellAddress;
use std::io::Write;
use std::path::{Path, PathBuf};

/// 导出结果摘要。
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ExportSummary {
    pub rows: usize,
    pub cols: usize,
    pub path: PathBuf,
    pub bytes: usize,
}

/// 清洗单元格文本：TSV 分隔符与换行替换为空格。
fn sanitize(value: &str) -> String {
    value.replace(['\t', '\n', '\r'], " ")
}

/// 当前视图 -> TSV 文本（制表符分隔，`\n` 结尾）。返回 (文本, 行数, 列数)。
pub fn view_to_tsv(app: &App) -> (String, usize, usize) {
    let Some(sheet) = app.workbook.sheet(app.sheet_index) else {
        return (String::new(), 0, 0);
    };
    let rows = app.visible_row_count();
    // 导出当前视图的列：隐藏的列不导出，顺序按可见列序列
    let visible_cols = app.visible_col_count();
    let columns: Vec<usize> = (0..visible_cols)
        .map(|seq| app.data_col_at(seq).unwrap_or(seq))
        .collect();
    let mut out = String::new();
    for visual in 0..rows {
        let data_row = app.data_row_at(visual);
        for (position, col) in columns.iter().enumerate() {
            if position > 0 {
                out.push('\t');
            }
            let raw = sheet
                .get(CellAddress {
                    row: data_row,
                    col: *col,
                })
                .unwrap_or("");
            // 导出「所见即所得」：日期/百分比用显示文本（数据本体不变）
            let value = app.display_text(data_row, *col, raw);
            out.push_str(&sanitize(&value));
        }
        out.push('\n');
    }
    (out, rows, columns.len())
}

/// 默认导出路径：与源文件同目录，命名 `<原文件名>.view.tsv`。
pub fn default_export_path(source: &Path) -> PathBuf {
    let stem = source
        .file_stem()
        .and_then(|stem| stem.to_str())
        .unwrap_or("export");
    let name = format!("{stem}.view.tsv");
    match source.parent() {
        Some(dir) => dir.join(name),
        None => PathBuf::from(name),
    }
}

/// 写出 TSV 内容（UTF-8 + BOM），返回写入字节数。BOM 让 Excel 正确识别中文。
pub fn write_tsv_file(content: &str, path: &Path) -> std::io::Result<usize> {
    let mut bytes = Vec::with_capacity(content.len() + 3);
    bytes.extend_from_slice(&[0xEF, 0xBB, 0xBF]);
    bytes.extend_from_slice(content.as_bytes());
    let mut file = std::fs::File::create(path)?;
    file.write_all(&bytes)?;
    file.flush()?;
    Ok(bytes.len())
}

/// 写出当前视图。返回摘要，包含实际导出的行列数。
pub fn export_view_tsv(app: &App, path: &Path) -> std::io::Result<ExportSummary> {
    let (content, rows, cols) = view_to_tsv(app);
    let bytes = write_tsv_file(&content, path)?;
    Ok(ExportSummary {
        rows,
        cols,
        path: path.to_path_buf(),
        bytes,
    })
}
