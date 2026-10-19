//! 流式 worksheet 读取：用 quick-xml 顺序扫描工作表 XML，按需回调行数据。
//!
//! 相比 calamine 的全量物化（Item.xlsx 77k×85 需 ~80s 且吃掉 GB 级内存），
//! 流式读取可以在毫秒级给出前若干行（首屏），并可随时停止（取消）。

use crate::io::io_xml::parse_dimension_ref;
use crate::io::{read_sheet_paths, XlsxError};
use crate::model::CellAddress;
use quick_xml::events::Event;
use quick_xml::Reader;
use std::ffi::OsStr;
use std::fs;
use std::io::{BufReader, Cursor, Read};
use std::path::Path;
use zip::ZipArchive;

/// 流式读取选项。
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct StreamOptions {
    /// 最多发出多少行（None = 不限）。
    pub max_rows: Option<usize>,
    /// 每行最多保留多少列（None = 依 dimension / 实际最大列）。
    pub max_cols: Option<usize>,
}

/// 流式读取结果。
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct StreamStats {
    pub rows_emitted: usize,
    /// 因 max_rows 提前停止。
    pub truncated: bool,
}

/// 流式读取过程中顺带收集的旁路信息。
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct StreamCaptures {
    /// 含公式的单元格（行, 列）
    pub formulas: Vec<(usize, usize)>,
    /// 需要按 numFmt 改写显示的单元格：((行, 列), 显示文本)
    pub displays: Vec<((usize, usize), String)>,
}

/// 顺序扫描单个 sheet，对每一行调用 `on_row(row_index, cells)`；返回 false 立即停止。
pub fn stream_sheet_rows<F>(
    path: &Path,
    sheet_name: &str,
    options: &StreamOptions,
    on_row: F,
) -> Result<StreamStats, XlsxError>
where
    F: FnMut(usize, Vec<String>) -> bool,
{
    let mut captures = StreamCaptures::default();
    stream_sheet_rows_ex(path, sheet_name, options, None, &mut captures, on_row)
}

/// 同 `stream_sheet_rows`，但把公式单元格（行, 列）收集到 `formula_cells`。
pub fn stream_sheet_rows_with_formulas<F>(
    path: &Path,
    sheet_name: &str,
    options: &StreamOptions,
    formula_cells: &mut Vec<(usize, usize)>,
    on_row: F,
) -> Result<StreamStats, XlsxError>
where
    F: FnMut(usize, Vec<String>) -> bool,
{
    let mut captures = StreamCaptures::default();
    let stats = stream_sheet_rows_ex(path, sheet_name, options, None, &mut captures, on_row)?;
    formula_cells.extend(captures.formulas);
    Ok(stats)
}

/// 同 `stream_sheet_rows`，但把公式与 numFmt 显示覆盖收集到 `captures`；
/// 传 `Some(formats)` 时按 `xl/styles.xml` 的格式改写日期/百分比的显示值。
pub fn stream_sheet_rows_ex<F>(
    path: &Path,
    sheet_name: &str,
    options: &StreamOptions,
    formats: Option<&crate::numfmt::NumberFormats>,
    captures: &mut StreamCaptures,
    mut on_row: F,
) -> Result<StreamStats, XlsxError>
where
    F: FnMut(usize, Vec<String>) -> bool,
{
    let source_bytes = fs::read(path)?;
    let sheet_paths = read_sheet_paths(&source_bytes)?;
    let sheet_path = sheet_paths
        .iter()
        .find(|(name, _)| name == sheet_name)
        .map(|(_, p)| p.clone())
        .ok_or_else(|| XlsxError::MissingWorksheetXml(sheet_name.to_string()))?;

    let mut archive = ZipArchive::new(Cursor::new(source_bytes))?;

    // sharedStrings 仅在确实引用到共享字符串时才会用到；先按需解析（成本一次性）。
    let shared_strings = load_shared_strings(&mut archive)?;

    let entry = archive.by_name(&sheet_path)?;
    let mut reader = Reader::from_reader(BufReader::new(entry));
    reader.trim_text(false);

    let mut buf = Vec::new();
    let mut state = RowState::default();
    let mut stats = StreamStats::default();
    let mut next_row_to_emit = 0usize;

    loop {
        let event = reader.read_event_into(&mut buf)?;
        match event {
            Event::Start(ref e) | Event::Empty(ref e) => {
                let name = e.name();
                match name.as_ref() {
                    b"row" => {
                        state.begin_row(attr_value(e, b"r").and_then(|v| parse_index(&v)));
                    }
                    b"c" => {
                        state.begin_cell(
                            attr_value(e, b"r"),
                            attr_value(e, b"t"),
                            attr_value(e, b"s").and_then(|v| v.trim().parse().ok()),
                        );
                    }
                    b"f" => state.has_formula = true,
                    b"v" => state.in_value = true,
                    b"t" => state.in_value = true,
                    _ => {}
                }
            }
            Event::Text(ref t) => {
                if state.in_value {
                    state.text.push_str(&t.unescape().unwrap_or_default());
                }
            }
            Event::End(ref e) => {
                let name = e.name();
                match name.as_ref() {
                    b"v" | b"t" => state.in_value = false,
                    b"c" => state.end_cell(&shared_strings, options.max_cols, formats),
                    b"row" => {
                        let Some(row_index) = state.row_index else {
                            continue;
                        };
                        // 稀疏行：补齐中间空缺行，保持行号对齐
                        while next_row_to_emit < row_index {
                            if !emit_row(
                                next_row_to_emit,
                                Vec::new(),
                                options,
                                &mut on_row,
                                &mut stats,
                            ) {
                                return Ok(stats);
                            }
                            next_row_to_emit += 1;
                        }
                        let cells = state.take_cells();
                        for col in state.take_formula_cols() {
                            captures.formulas.push((row_index, col));
                        }
                        for (col, text) in state.take_displays() {
                            captures.displays.push(((row_index, col), text));
                        }
                        if !emit_row(row_index, cells, options, &mut on_row, &mut stats) {
                            return Ok(stats);
                        }
                        next_row_to_emit = row_index + 1;
                    }
                    _ => {}
                }
            }
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }

    Ok(stats)
}

fn emit_row<F>(
    row_index: usize,
    cells: Vec<String>,
    options: &StreamOptions,
    on_row: &mut F,
    stats: &mut StreamStats,
) -> bool
where
    F: FnMut(usize, Vec<String>) -> bool,
{
    if let Some(limit) = options.max_rows {
        if row_index >= limit {
            stats.truncated = true;
            return false;
        }
    }
    stats.rows_emitted += 1;
    on_row(row_index, cells)
}

/// 工作表头部元数据（dimension + 视图状态）。
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct SheetHeadMeta {
    pub rows: Option<usize>,
    pub cols: Option<usize>,
    pub active_cell: Option<CellAddress>,
    pub top_left_cell: Option<CellAddress>,
    pub tab_selected: bool,
}

/// 流式读取 worksheet 头部元数据：最多扫描 `budget_bytes` 字节，遇到 `<sheetData>` 提前结束。
///
/// 不能用 xmltree 那种整文件 DOM 解析：Item.xlsx 的 sheet1 解压后 260MB，
/// DOM 解析会吃掉数 GB 内存并把首屏拖到几十秒（实测）。
pub fn read_sheet_head<R: Read>(
    reader: R,
    budget_bytes: usize,
) -> Result<SheetHeadMeta, XlsxError> {
    let mut xml = Reader::from_reader(BufReader::new(reader));
    xml.trim_text(false);
    let mut buf = Vec::new();
    let mut meta = SheetHeadMeta::default();
    loop {
        if xml.buffer_position() > budget_bytes {
            break;
        }
        match xml.read_event_into(&mut buf)? {
            Event::Start(ref e) | Event::Empty(ref e) => {
                let name = e.name();
                match name.as_ref() {
                    b"dimension" => {
                        if let Some(reference) = attr_value(e, b"ref") {
                            if let Some((rows, cols)) = parse_dimension_ref(&reference) {
                                meta.rows = Some(rows);
                                meta.cols = Some(cols);
                            }
                        }
                    }
                    b"sheetView" => {
                        if attr_value(e, b"tabSelected").as_deref() == Some("1") {
                            meta.tab_selected = true;
                        }
                        if let Some(cell) = attr_value(e, b"topLeftCell")
                            .and_then(|value| CellAddress::from_a1(&value))
                        {
                            meta.top_left_cell = Some(cell);
                        }
                    }
                    b"selection" => {
                        if let Some(cell) = attr_value(e, b"activeCell")
                            .and_then(|value| CellAddress::from_a1(&value))
                        {
                            meta.active_cell = Some(cell);
                        }
                    }
                    b"pane" => {
                        if let Some(cell) = attr_value(e, b"topLeftCell")
                            .and_then(|value| CellAddress::from_a1(&value))
                        {
                            meta.top_left_cell = Some(cell);
                        }
                    }
                    b"sheetData" => break,
                    _ => {}
                }
            }
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }
    Ok(meta)
}

/// 直接从 xlsx 文件流式读取指定 sheet 的头部元数据（不整读 ZIP entry、不做 DOM 解析）。
pub fn read_sheet_head_from_file(
    path: &Path,
    sheet_name: &str,
    budget_bytes: usize,
) -> Result<SheetHeadMeta, XlsxError> {
    let file = fs::File::open(path)?;
    let mut archive = ZipArchive::new(BufReader::new(file))?;
    let workbook_xml = read_zip_entry(&mut archive, "xl/workbook.xml", XlsxError::MissingWorkbook)?;
    let rels_xml = read_zip_entry(
        &mut archive,
        "xl/_rels/workbook.xml.rels",
        XlsxError::MissingWorkbookRels,
    )?;
    let sheet_paths = crate::io::io_xml::parse_sheet_paths(&workbook_xml, &rels_xml)?;
    let target = sheet_paths
        .iter()
        .find(|(name, _)| name == sheet_name)
        .map(|(_, path)| path.clone())
        .ok_or_else(|| XlsxError::MissingWorksheetXml(sheet_name.to_string()))?;
    let entry = archive.by_name(&target)?;
    read_sheet_head(entry, budget_bytes)
}

fn read_zip_entry<R: Read + std::io::Seek>(
    archive: &mut ZipArchive<R>,
    name: &str,
    not_found: XlsxError,
) -> Result<Vec<u8>, XlsxError> {
    match archive.by_name(name) {
        Ok(mut entry) => {
            let mut bytes = Vec::new();
            entry.read_to_end(&mut bytes)?;
            Ok(bytes)
        }
        Err(zip::result::ZipError::FileNotFound) => Err(not_found),
        Err(err) => Err(XlsxError::Zip(err)),
    }
}

#[derive(Default)]
struct RowState {
    row_index: Option<usize>,
    cells: Vec<String>,
    cell_col: Option<usize>,
    cell_type: Option<String>,
    in_value: bool,
    text: String,
    /// 当前单元格的样式索引（`s=`），用于 numFmt 显示
    cell_style: Option<usize>,
    /// 本行需要按 numFmt 改写显示的单元格：(列, 显示文本)
    displays: Vec<(usize, String)>,
    /// 当前单元格是否含 <f> 公式
    has_formula: bool,
    /// 本行公式所在列
    formula_cols: Vec<usize>,
}

impl RowState {
    fn begin_row(&mut self, index: Option<usize>) {
        self.row_index = index;
        self.cells.clear();
        self.cell_col = None;
        self.cell_type = None;
        self.in_value = false;
        self.text.clear();
        self.has_formula = false;
        self.formula_cols.clear();
        self.displays.clear();
    }

    fn begin_cell(
        &mut self,
        reference: Option<String>,
        cell_type: Option<String>,
        cell_style: Option<usize>,
    ) {
        self.cell_col = reference.as_deref().and_then(column_from_ref);
        self.cell_type = cell_type;
        self.cell_style = cell_style;
        self.text.clear();
        self.in_value = false;
        self.has_formula = false;
    }

    fn end_cell(
        &mut self,
        shared_strings: &[String],
        max_cols: Option<usize>,
        formats: Option<&crate::numfmt::NumberFormats>,
    ) {
        let Some(col) = self.cell_col else {
            return;
        };
        if let Some(limit) = max_cols {
            if col >= limit {
                self.text.clear();
                return;
            }
        }
        if self.has_formula {
            self.formula_cols.push(col);
        }
        let raw = std::mem::take(&mut self.text);
        let is_numeric = matches!(self.cell_type.as_deref(), None | Some("n"));
        if let (Some(formats), true) = (formats, is_numeric) {
            if let Some(text) = formats.display(self.cell_style, raw.trim()) {
                self.displays.push((col, text));
            }
        }
        let value = match self.cell_type.as_deref() {
            Some("s") => raw
                .trim()
                .parse::<usize>()
                .ok()
                .and_then(|index| shared_strings.get(index).cloned())
                .unwrap_or_default(),
            Some("b") => match raw.trim() {
                "1" => String::from("true"),
                "0" => String::from("false"),
                other => other.to_string(),
            },
            Some("e") => format!("#ERR:{}", raw.trim()),
            _ => format_number(raw.trim()),
        };
        if self.cells.len() <= col {
            self.cells.resize(col + 1, String::new());
        }
        self.cells[col] = value;
    }

    fn take_cells(&mut self) -> Vec<String> {
        std::mem::take(&mut self.cells)
    }

    fn take_formula_cols(&mut self) -> Vec<usize> {
        std::mem::take(&mut self.formula_cols)
    }

    fn take_displays(&mut self) -> Vec<(usize, String)> {
        std::mem::take(&mut self.displays)
    }
}

fn format_number(raw: &str) -> String {
    if raw.is_empty() {
        return String::new();
    }
    match raw.parse::<f64>() {
        Ok(value) if value.fract() == 0.0 && value.abs() < 1e15 => (value as i64).to_string(),
        Ok(value) => value.to_string(),
        Err(_) => raw.to_string(),
    }
}

fn column_from_ref(reference: &str) -> Option<usize> {
    CellAddress::from_a1(reference).map(|addr| addr.col)
}

fn parse_index(raw: &str) -> Option<usize> {
    raw.trim()
        .parse::<usize>()
        .ok()
        .map(|value| value.saturating_sub(1))
}

fn attr_value(element: &quick_xml::events::BytesStart<'_>, key: &[u8]) -> Option<String> {
    element
        .attributes()
        .flatten()
        .find(|attr| attr.key.as_ref() == key)
        .and_then(|attr| String::from_utf8(attr.value.to_vec()).ok())
}

fn load_shared_strings<R: Read + std::io::Seek>(
    archive: &mut ZipArchive<R>,
) -> Result<Vec<String>, XlsxError> {
    let name = OsStr::new("xl/sharedStrings.xml");
    let entry = match archive.by_name(&name.to_string_lossy()) {
        Ok(entry) => entry,
        Err(zip::result::ZipError::FileNotFound) => return Ok(Vec::new()),
        Err(err) => return Err(XlsxError::Zip(err)),
    };
    let mut reader = Reader::from_reader(BufReader::new(entry));
    reader.trim_text(false);
    let mut buf = Vec::new();
    let mut out: Vec<String> = Vec::new();
    let mut current = String::new();
    let mut in_si = false;
    loop {
        match reader.read_event_into(&mut buf)? {
            Event::Start(ref e) if e.name().as_ref() == b"si" => {
                in_si = true;
                current.clear();
            }
            Event::End(ref e) if e.name().as_ref() == b"si" => {
                out.push(std::mem::take(&mut current));
                in_si = false;
            }
            Event::Start(ref e) | Event::Empty(ref e) if e.name().as_ref() == b"t" && in_si => {}
            Event::Text(ref t) if in_si => {
                current.push_str(&t.unescape().unwrap_or_default());
            }
            Event::Eof => break,
            _ => {}
        }
        buf.clear();
    }
    Ok(out)
}
