use crate::io::io_xml::{parse_sheet_paths, parse_sheet_view, patch_sheet_xml};
use crate::model::{CellAddress, CellChange, SheetModel, WorkbookModel};
use calamine::{open_workbook, Data, Reader, Xlsx};
use std::collections::HashMap;
use std::fs;
use std::io::{BufReader, Cursor, Read, Write};
use std::path::{Path, PathBuf};
use thiserror::Error;
use zip::{ZipArchive, ZipWriter};

pub mod io_xml;
pub mod stream;

/// 只读「探针」结果：不物化任何单元格，仅通过读取 ZIP 内的 worksheet XML 得到
/// 表名、行列维度与视图状态（用于秒开首屏，避免同步全量解析大表）。
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SheetProbe {
    pub name: String,
    pub rows: usize,
    pub cols: usize,
    pub active_cell: Option<CellAddress>,
    pub top_left_cell: Option<CellAddress>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct WorkbookProbe {
    pub sheets: Vec<SheetProbe>,
    pub active_sheet_index: usize,
}

impl WorkbookProbe {
    /// 生成懒加载模型：行列总数已知，但没有任何行被物化。
    pub fn to_lazy_model(&self) -> WorkbookModel {
        WorkbookModel {
            sheets: self
                .sheets
                .iter()
                .map(|sheet| {
                    SheetModel::new_lazy(
                        sheet.name.clone(),
                        sheet.rows,
                        sheet.cols,
                        sheet.active_cell,
                        sheet.top_left_cell,
                    )
                })
                .collect(),
            active_sheet_index: self.active_sheet_index,
        }
    }
}

#[derive(Debug, Error)]
pub enum XlsxError {
    #[error("io error: {0}")]
    Io(#[from] std::io::Error),
    #[error("zip error: {0}")]
    Zip(#[from] zip::result::ZipError),
    #[error("xml parse error: {0}")]
    Xml(#[from] xmltree::ParseError),
    #[error("xml stream error: {0}")]
    Stream(#[from] quick_xml::Error),
    #[error("xml attribute error: {0}")]
    StreamAttr(#[from] quick_xml::events::attributes::AttrError),
    #[error("xml write error: {0}")]
    XmlWrite(#[from] xmltree::Error),
    #[error("calamine error: {0}")]
    Calamine(#[from] calamine::Error),
    #[error("calamine xlsx error: {0}")]
    CalamineXlsx(#[from] calamine::XlsxError),
    #[error("missing workbook.xml")]
    MissingWorkbook,
    #[error("missing workbook rels")]
    MissingWorkbookRels,
    #[error("unknown sheet index: {0}")]
    UnknownSheetIndex(usize),
    #[error("missing worksheet xml for sheet {0}")]
    MissingWorksheetXml(String),
    #[error("replacement failed; temporary file retained at {tmp}")]
    ReplaceFailed {
        tmp: PathBuf,
        source: std::io::Error,
    },
    #[error("replacement failed; original backed up at {backup}; manual restore required")]
    ReplaceCritical {
        backup: PathBuf,
        tmp: PathBuf,
        source: std::io::Error,
    },
    #[error("cell {0} has a formula; editing formula cells is not supported")]
    FormulaCellEdit(String),
    #[error("cell {0} was not found in worksheet XML")]
    MissingCell(String),
    #[error("malformed worksheet XML near {0}")]
    MalformedWorksheet(String),
}

pub fn load_workbook(path: &Path) -> Result<WorkbookModel, XlsxError> {
    let mut workbook: Xlsx<_> = open_workbook(path)?;
    let source_bytes = fs::read(path)?;
    let sheet_paths = read_sheet_paths(&source_bytes)?;
    let mut archive = ZipArchive::new(Cursor::new(source_bytes))?;
    let mut view_states = HashMap::new();
    for (name, sheet_path) in &sheet_paths {
        let xml = read_entry_bytes(&mut archive, sheet_path)?;
        view_states.insert(name.clone(), parse_sheet_view(&xml)?);
    }
    let mut sheets = Vec::new();
    let mut active_sheet_index = 0;
    for name in workbook.sheet_names().to_vec() {
        let range = workbook.worksheet_range(&name)?;
        let rows = range.height().max(1);
        let cols = range.width().max(1);
        let mut cells = vec![vec![String::new(); cols]; rows];
        for (r, row) in range.rows().enumerate() {
            for (c, cell) in row.iter().enumerate() {
                cells[r][c] = data_to_display(cell);
            }
        }
        let (active_cell, top_left_cell, tab_selected) = view_states
            .get(&name)
            .copied()
            .unwrap_or((None, None, false));
        if tab_selected {
            active_sheet_index = sheets.len();
        }
        sheets.push(SheetModel {
            name,
            rows,
            cols,
            cells,
            active_cell,
            top_left_cell,
        });
    }
    Ok(WorkbookModel {
        sheets,
        active_sheet_index,
    })
}

/// 快速探针：只流式读取每个 worksheet 的头部（dimension + 视图状态），
/// 不整读 ZIP entry、不做 DOM 解析——Item.xlsx 的 sheet1 解压后 260MB，
/// 整读 + DOM 会吃数 GB 内存（实测 6GB）并把首屏拖到几十秒。
pub fn probe_workbook(path: &Path) -> Result<WorkbookProbe, XlsxError> {
    let file = fs::File::open(path)?;
    let mut archive = ZipArchive::new(BufReader::new(file))?;
    let workbook_xml =
        read_entry_bytes_or(&mut archive, "xl/workbook.xml", XlsxError::MissingWorkbook)?;
    let rels_xml = read_entry_bytes_or(
        &mut archive,
        "xl/_rels/workbook.xml.rels",
        XlsxError::MissingWorkbookRels,
    )?;
    let sheet_paths = parse_sheet_paths(&workbook_xml, &rels_xml)?;
    let mut sheets = Vec::new();
    let mut active_sheet_index = 0;
    for (name, sheet_path) in &sheet_paths {
        let entry = archive.by_name(sheet_path)?;
        let head = stream::read_sheet_head(entry, SHEET_HEAD_BUDGET_BYTES)?;
        if head.tab_selected {
            active_sheet_index = sheets.len();
        }
        sheets.push(SheetProbe {
            name: name.clone(),
            rows: head.rows.unwrap_or(0),
            cols: head.cols.unwrap_or(0),
            active_cell: head.active_cell,
            top_left_cell: head.top_left_cell,
        });
    }
    Ok(WorkbookProbe {
        sheets,
        active_sheet_index,
    })
}

/// 探针最多扫描的 sheet 头部字节数（dimension/视图都在 sheetData 之前，通常几 KB）。
const SHEET_HEAD_BUDGET_BYTES: usize = 4 * 1024 * 1024;

/// 用 calamine 解析单个 sheet 并返回其行（每次调用解析一次该 sheet）。
/// `max_rows` 限制最多物化的行数，避免超大表一次性吃满内存。
pub fn load_sheet_rows(
    path: &Path,
    sheet_name: &str,
    max_rows: Option<usize>,
) -> Result<Vec<Vec<String>>, XlsxError> {
    let mut workbook: Xlsx<_> = open_workbook(path)?;
    let range = workbook.worksheet_range(sheet_name)?;
    let cols = range.width().max(1);
    let limit = max_rows.unwrap_or(usize::MAX);
    let mut out = Vec::new();
    for (index, row) in range.rows().enumerate() {
        if index >= limit {
            break;
        }
        let mut cells = vec![String::new(); cols];
        for (c, cell) in row.iter().enumerate() {
            if c < cols {
                cells[c] = data_to_display(cell);
            }
        }
        out.push(cells);
    }
    Ok(out)
}

/// 表尾追加行前的磁盘结构检查：返回 `Some(原因)` 表示该 sheet 含无法随新行扩展的结构。
pub fn check_append_allowed(
    path: &Path,
    sheet_name: &str,
    last_row: usize,
) -> Result<Option<String>, XlsxError> {
    let source_bytes = fs::read(path)?;
    let sheet_paths = read_sheet_paths(&source_bytes)?;
    let sheet_path = sheet_paths
        .iter()
        .find(|(name, _)| name == sheet_name)
        .map(|(_, p)| p.clone())
        .ok_or_else(|| XlsxError::MissingWorksheetXml(sheet_name.to_string()))?;
    let mut archive = ZipArchive::new(Cursor::new(source_bytes))?;
    let xml = read_entry_bytes(&mut archive, &sheet_path)?;
    Ok(io_xml::append_blocker(&xml, last_row))
}

pub fn save_workbook(
    path: &Path,
    model: &WorkbookModel,
    changes: &[CellChange],
) -> Result<(), XlsxError> {
    if changes.is_empty() {
        return Ok(());
    }
    let source_bytes = fs::read(path)?;
    let sheet_paths = read_sheet_paths(&source_bytes)?;
    let rewritten = build_rewritten_entries(model, changes, &source_bytes, &sheet_paths)?;
    write_atomic(path, &source_bytes, &rewritten)
}

fn read_sheet_paths(source_bytes: &[u8]) -> Result<Vec<(String, String)>, XlsxError> {
    let mut archive = ZipArchive::new(Cursor::new(source_bytes.to_vec()))?;
    let workbook_xml =
        read_entry_bytes_or(&mut archive, "xl/workbook.xml", XlsxError::MissingWorkbook)?;
    let rels_xml = read_entry_bytes_or(
        &mut archive,
        "xl/_rels/workbook.xml.rels",
        XlsxError::MissingWorkbookRels,
    )?;
    parse_sheet_paths(&workbook_xml, &rels_xml)
}

fn build_rewritten_entries(
    model: &WorkbookModel,
    changes: &[CellChange],
    source_bytes: &[u8],
    sheet_paths: &[(String, String)],
) -> Result<HashMap<String, Vec<u8>>, XlsxError> {
    let mut archive = ZipArchive::new(Cursor::new(source_bytes.to_vec()))?;
    let mut rewritten = HashMap::new();
    for (sheet_index, edits) in group_changes(changes) {
        let sheet = model
            .sheets
            .get(sheet_index)
            .ok_or(XlsxError::UnknownSheetIndex(sheet_index))?;
        let path_name = sheet_paths
            .iter()
            .find(|(name, _)| name == &sheet.name)
            .map(|(_, p)| p.clone())
            .ok_or_else(|| XlsxError::MissingWorksheetXml(sheet.name.clone()))?;
        let source_xml = read_entry_bytes(&mut archive, &path_name)?;
        rewritten.insert(path_name, patch_sheet_xml(&source_xml, edits)?);
    }
    Ok(rewritten)
}

fn write_atomic(
    path: &Path,
    source_bytes: &[u8],
    rewritten: &HashMap<String, Vec<u8>>,
) -> Result<(), XlsxError> {
    let tmp_path = build_tmp_path(path);
    let file = fs::File::create(&tmp_path)?;
    let mut writer = ZipWriter::new(file);
    let mut archive = ZipArchive::new(Cursor::new(source_bytes.to_vec()))?;
    for index in 0..archive.len() {
        let file = archive.by_index(index)?;
        let name = file.name().to_string();
        match rewritten.get(&name) {
            Some(data) => {
                let method = file.compression();
                drop(file);
                let options = zip::write::SimpleFileOptions::default().compression_method(method);
                writer.start_file(name, options)?;
                writer.write_all(data)?;
            }
            None => {
                writer.raw_copy_file(file)?;
            }
        }
    }
    let mut out = writer.finish()?;
    out.flush()?;
    drop(out);

    // Safe atomic replacement: rename original → backup, then rename tmp → original.
    // On Windows, fs::rename fails when the target exists, so we must move the
    // original out of the way first. If anything fails, restore the backup.
    let backup_path = build_backup_path(path);
    fs::rename(path, &backup_path).map_err(|source| {
        let _ = fs::remove_file(&tmp_path);
        XlsxError::ReplaceFailed {
            tmp: tmp_path.clone(),
            source,
        }
    })?;

    if let Err(source) = fs::rename(&tmp_path, path) {
        // Restore the original from backup. If restoration also fails, the
        // file is in a critical state with backup + tmp both available.
        if let Err(restore_err) = fs::rename(&backup_path, path) {
            return Err(XlsxError::ReplaceCritical {
                backup: backup_path,
                tmp: tmp_path,
                source: restore_err,
            });
        }
        return Err(XlsxError::ReplaceFailed {
            tmp: tmp_path,
            source,
        });
    }

    // Success — remove the backup.
    let _ = fs::remove_file(&backup_path);
    Ok(())
}

fn data_to_display(data: &Data) -> String {
    match data {
        Data::Empty => String::new(),
        Data::String(value) => value.clone(),
        Data::Float(value) => {
            if value.fract() == 0.0 {
                (*value as i64).to_string()
            } else {
                value.to_string()
            }
        }
        Data::Int(value) => value.to_string(),
        Data::Bool(value) => value.to_string(),
        Data::DateTime(value) => value.to_string(),
        Data::DateTimeIso(value) => value.clone(),
        Data::DurationIso(value) => value.clone(),
        Data::Error(value) => format!("#ERR:{value:?}"),
    }
}

fn read_entry_bytes<R: Read + std::io::Seek>(
    archive: &mut ZipArchive<R>,
    name: &str,
) -> Result<Vec<u8>, XlsxError> {
    let mut file = archive.by_name(name)?;
    let mut bytes = Vec::new();
    file.read_to_end(&mut bytes)?;
    Ok(bytes)
}

fn read_entry_bytes_or<R: Read + std::io::Seek>(
    archive: &mut ZipArchive<R>,
    name: &str,
    not_found: XlsxError,
) -> Result<Vec<u8>, XlsxError> {
    match archive.by_name(name) {
        Ok(mut file) => {
            let mut bytes = Vec::new();
            file.read_to_end(&mut bytes)?;
            Ok(bytes)
        }
        Err(zip::result::ZipError::FileNotFound) => Err(not_found),
        Err(err) => Err(XlsxError::Zip(err)),
    }
}

fn group_changes(changes: &[CellChange]) -> Vec<(usize, Vec<&CellChange>)> {
    let mut out: Vec<(usize, Vec<&CellChange>)> = Vec::new();
    for change in changes {
        if let Some((_, list)) = out
            .iter_mut()
            .find(|(sheet, _)| *sheet == change.sheet_index)
        {
            list.push(change);
        } else {
            out.push((change.sheet_index, vec![change]));
        }
    }
    out
}

fn build_tmp_path(path: &Path) -> PathBuf {
    let parent = path.parent().unwrap_or_else(|| Path::new("."));
    let stem = path
        .file_stem()
        .and_then(|value| value.to_str())
        .unwrap_or("workbook");
    parent.join(format!("{stem}.xlsx.tui.tmp"))
}

fn build_backup_path(path: &Path) -> PathBuf {
    let parent = path.parent().unwrap_or_else(|| Path::new("."));
    let stem = path
        .file_stem()
        .and_then(|value| value.to_str())
        .unwrap_or("workbook");
    parent.join(format!("{stem}.xlsx.tui.bak"))
}
