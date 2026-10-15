//! `xl/styles.xml` 里的数字格式（numFmt）：把日期序列号与百分比显示成人看得懂的样子。
//!
//! 设计边界：**只影响显示，不污染数据**。原始串始终留在模型里（编辑种子、写回都用它），
//! 这里只产出「该单元格显示成什么」的可选覆盖值。

use std::collections::HashMap;
use std::io::Read;
use std::path::Path;

use quick_xml::events::Event;
use quick_xml::Reader;

/// 从 `xl/styles.xml` 读出的数字格式表。
#[derive(Debug, Clone, Default)]
pub struct NumberFormats {
    /// `cellXfs` 里每个 xf 的 numFmtId（下标 = 单元格 `s=` 属性）
    cell_xfs: Vec<u32>,
    /// 自定义格式：numFmtId -> formatCode
    custom: HashMap<u32, String>,
    /// 工作簿使用 1904 日期系统
    date1904: bool,
}

/// 内建 numFmtId 对应的格式代码（只列会用到的；未列出的按「无格式」处理）。
fn builtin_code(id: u32) -> Option<&'static str> {
    Some(match id {
        0 => "General",
        1 => "0",
        2 => "0.00",
        3 => "#,##0",
        4 => "#,##0.00",
        9 => "0%",
        10 => "0.00%",
        11 => "0.00E+00",
        12 => "# ?/?",
        13 => "# ??/??",
        14 => "m/d/yyyy",
        15 => "d-mmm-yy",
        16 => "d-mmm",
        17 => "mmm-yy",
        18 => "h:mm AM/PM",
        19 => "h:mm:ss AM/PM",
        20 => "h:mm",
        21 => "h:mm:ss",
        22 => "m/d/yyyy h:mm",
        37 => "#,##0 ;(#,##0)",
        38 => "#,##0 ;[Red](#,##0)",
        39 => "#,##0.00;(#,##0.00)",
        40 => "#,##0.00;[Red](#,##0.00)",
        45 => "mm:ss",
        46 => "[h]:mm:ss",
        47 => "mmss.0",
        48 => "##0.0E+0",
        49 => "@",
        _ => return None,
    })
}

impl NumberFormats {
    /// 从 styles.xml 字节流解析（`cellXfs` + `numFmts`）。
    pub fn parse_styles(xml: &[u8]) -> Self {
        let mut formats = NumberFormats::default();
        let mut reader = Reader::from_reader(xml);
        reader.trim_text(true);
        let mut buffer = Vec::new();
        let mut in_cell_xfs = false;
        loop {
            match reader.read_event_into(&mut buffer) {
                Ok(Event::Start(e)) | Ok(Event::Empty(e)) => match e.name().as_ref() {
                    b"cellXfs" => in_cell_xfs = true,
                    b"numFmt" => {
                        let id = attr(&e, b"numFmtId").and_then(|v| v.parse::<u32>().ok());
                        let code = attr(&e, b"formatCode");
                        if let (Some(id), Some(code)) = (id, code) {
                            formats.custom.insert(id, unescape(&code));
                        }
                    }
                    b"xf" if in_cell_xfs => {
                        let id = attr(&e, b"numFmtId")
                            .and_then(|v| v.parse::<u32>().ok())
                            .unwrap_or(0);
                        formats.cell_xfs.push(id);
                    }
                    _ => {}
                },
                Ok(Event::End(e)) => {
                    if e.name().as_ref() == b"cellXfs" {
                        in_cell_xfs = false;
                    }
                }
                Ok(Event::Eof) => break,
                Err(_) => break,
                _ => {}
            }
            buffer.clear();
        }
        formats
    }

    /// 读 `<xlsx>` 的 `xl/styles.xml` 与日期系统（缺失时返回空表，不影响功能）。
    pub fn load(path: &Path) -> Self {
        let mut formats = NumberFormats {
            date1904: workbook_uses_1904_dates(path),
            ..NumberFormats::default()
        };
        if let Some(bytes) = read_zip_entry(path, "xl/styles.xml") {
            let parsed = NumberFormats::parse_styles(&bytes);
            formats.cell_xfs = parsed.cell_xfs;
            formats.custom = parsed.custom;
        }
        formats
    }

    /// 该单元格的格式代码（无 → None）。
    pub fn code_for(&self, style_index: usize) -> Option<String> {
        let id = *self.cell_xfs.get(style_index)?;
        if let Some(code) = self.custom.get(&id) {
            return Some(code.clone());
        }
        builtin_code(id).map(String::from)
    }

    /// 计算显示覆盖值：日期/时间按序列号换算，百分比乘 100 加 `%`；
    /// 其他格式（普通数字、文本、货币…）返回 None，表示「显示原始值」。
    pub fn display(&self, style_index: Option<usize>, raw: &str) -> Option<String> {
        let index = style_index?;
        let code = self.code_for(index)?;
        let cleaned = clean_code(&code);
        let value: f64 = raw.trim().parse().ok()?;
        if cleaned.contains('%') {
            let decimals = percent_decimals(&cleaned);
            return Some(format!("{:.*}%", decimals, value * 100.0));
        }
        let has_date = cleaned.contains('y') || cleaned.contains('d');
        let has_time = cleaned.contains('h') || cleaned.contains('s');
        if has_date || has_time {
            return Some(self.format_datetime(value, has_date, has_time));
        }
        None
    }

    /// Excel 序列号 → 日期/时间文本（YYYY-MM-DD[ HH:MM:SS]）。
    fn format_datetime(&self, serial: f64, has_date: bool, has_time: bool) -> String {
        let mut serial = serial;
        if self.date1904 {
            serial += 1462.0;
        }
        // 1900 系统里 60 是虚构的 1900-02-29：<61 的序列号要补 1 才对齐真实天数
        let adjusted = if serial >= 61.0 { serial } else { serial + 1.0 };
        let whole = adjusted.floor();
        let fraction = serial - serial.floor();
        let days_since_epoch = whole as i64 - 25569; // 1970-01-01 = 序列号 25569
        let (year, month, day) = civil_from_days(days_since_epoch);
        let mut seconds = (fraction * 86_400.0).round() as i64;
        if seconds >= 86_400 {
            seconds -= 86_400;
        }
        let (hour, minute, second) = (seconds / 3600, (seconds % 3600) / 60, seconds % 60);
        match (has_date, has_time) {
            (true, true) => {
                format!("{year:04}-{month:02}-{day:02} {hour:02}:{minute:02}:{second:02}")
            }
            (true, false) => format!("{year:04}-{month:02}-{day:02}"),
            _ => format!("{hour:02}:{minute:02}:{second:02}"),
        }
    }
}

/// 读取 zip 里的一个条目（不存在/损坏 → None）。
fn read_zip_entry(path: &Path, name: &str) -> Option<Vec<u8>> {
    let file = std::fs::File::open(path).ok()?;
    let mut archive = zip::ZipArchive::new(file).ok()?;
    let mut entry = archive.by_name(name).ok()?;
    let mut bytes = Vec::new();
    entry.read_to_end(&mut bytes).ok()?;
    Some(bytes)
}

/// `xl/workbook.xml` 是否声明 1904 日期系统。
fn workbook_uses_1904_dates(path: &Path) -> bool {
    match read_zip_entry(path, "xl/workbook.xml") {
        Some(bytes) => {
            let text = String::from_utf8_lossy(&bytes);
            text.contains("date1904=\"1\"") || text.contains("date1904='1'")
        }
        None => false,
    }
}

fn attr(element: &quick_xml::events::BytesStart<'_>, name: &[u8]) -> Option<String> {
    element
        .attributes()
        .flatten()
        .find(|a| a.key.as_ref() == name)
        .and_then(|a| String::from_utf8(a.value.to_vec()).ok())
}

fn unescape(value: &str) -> String {
    value
        .replace("&quot;", "\"")
        .replace("&apos;", "'")
        .replace("&lt;", "<")
        .replace("&gt;", ">")
        .replace("&amp;", "&")
}

/// 去掉引号内文本、转义字符与 `[...]` 段（颜色/条件），便于判类型。
fn clean_code(code: &str) -> String {
    let mut out = String::new();
    let mut chars = code.chars().peekable();
    while let Some(c) = chars.next() {
        match c {
            '"' => {
                for n in chars.by_ref() {
                    if n == '"' {
                        break;
                    }
                }
            }
            '[' => {
                for n in chars.by_ref() {
                    if n == ']' {
                        break;
                    }
                }
            }
            '\\' => {
                chars.next();
            }
            _ => out.push(c),
        }
    }
    out.to_ascii_lowercase()
}

/// `0.00%` → 2，`0%` → 0。
fn percent_decimals(cleaned: &str) -> usize {
    let head: String = cleaned.chars().take_while(|c| *c != '%').collect();
    match head.split_once('.') {
        Some((_, tail)) => tail.chars().filter(|c| *c == '0' || *c == '#').count(),
        None => 0,
    }
}

/// 天数（相对 1970-01-01）→ (年, 月, 日)，Howard Hinnant 的 civil_from_days。
fn civil_from_days(days: i64) -> (i64, u32, u32) {
    let z = days + 719_468;
    let era = if z >= 0 { z } else { z - 146_096 } / 146_097;
    let doe = (z - era * 146_097) as u64;
    let yoe = (doe - doe / 1460 + doe / 36_524 - doe / 146_096) / 365;
    let year = yoe as i64 + era * 400;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let day = (doy - (153 * mp + 2) / 5 + 1) as u32;
    let month = if mp < 10 { mp + 3 } else { mp - 9 } as u32;
    (if month <= 2 { year + 1 } else { year }, month, day)
}
