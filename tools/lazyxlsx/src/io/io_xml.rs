use crate::io::XlsxError;
use crate::model::CellAddress;
use crate::model::CellChange;
use std::io::Cursor;
use xmltree::{Element, XMLNode};

pub fn parse_sheet_paths(
    workbook_xml: &[u8],
    rels_xml: &[u8],
) -> Result<Vec<(String, String)>, XlsxError> {
    let sheet_rids = parse_sheet_rids(workbook_xml)?;
    let rel_targets = parse_relationship_targets(rels_xml)?;
    let mut out = Vec::new();
    for (name, rid) in sheet_rids {
        if let Some(target) = rel_targets.iter().find(|(id, _)| id == &rid) {
            out.push((name, target.1.clone()));
        }
    }
    Ok(out)
}

pub fn patch_sheet_xml(xml: &[u8], edits: Vec<&CellChange>) -> Result<Vec<u8>, XlsxError> {
    let mut output = xml.to_vec();
    for edit in edits {
        patch_existing_cell(&mut output, edit)?;
    }
    Ok(output)
}

pub fn parse_sheet_dimension(xml: &[u8]) -> Result<Option<(usize, usize)>, XlsxError> {
    let root = Element::parse(Cursor::new(xml))?;
    let Some(dimension) = find_descendant(&root, "dimension") else {
        return Ok(None);
    };
    let Some(reference) = dimension.attributes.get("ref") else {
        return Ok(None);
    };
    Ok(parse_dimension_ref(reference))
}

/// 解析 `<dimension ref="A1:AH2493"/>` 形式的范围，返回 (rows, cols)。
pub(crate) fn parse_dimension_ref(reference: &str) -> Option<(usize, usize)> {
    let (start, end) = match reference.split_once(':') {
        Some((start, end)) => (start, end),
        None => (reference, reference),
    };
    let start_cell = CellAddress::from_a1(start)?;
    let end_cell = CellAddress::from_a1(end)?;
    if end_cell.row < start_cell.row || end_cell.col < start_cell.col {
        return None;
    }
    Some((end_cell.row + 1, end_cell.col + 1))
}

pub fn parse_sheet_view(
    xml: &[u8],
) -> Result<(Option<CellAddress>, Option<CellAddress>, bool), XlsxError> {
    let root = Element::parse(Cursor::new(xml))?;
    let Some(sheet_view) = find_descendant(&root, "sheetView") else {
        return Ok((Some(CellAddress { row: 0, col: 0 }), None, false));
    };
    let active_cell = find_child(sheet_view, "selection")
        .and_then(|selection| selection.attributes.get("activeCell"))
        .and_then(|value| CellAddress::from_a1(value))
        .or(Some(CellAddress { row: 0, col: 0 }));
    let top_left_cell = find_child(sheet_view, "pane")
        .and_then(|pane| pane.attributes.get("topLeftCell"))
        .or_else(|| sheet_view.attributes.get("topLeftCell"))
        .and_then(|value| CellAddress::from_a1(value));
    let tab_selected = sheet_view
        .attributes
        .get("tabSelected")
        .is_some_and(|value| value == "1");
    Ok((active_cell, top_left_cell, tab_selected))
}

fn find_child<'a>(node: &'a Element, name: &str) -> Option<&'a Element> {
    node.children.iter().find_map(|child| match child {
        XMLNode::Element(element) if element.name.ends_with(name) => Some(element),
        _ => None,
    })
}

fn find_descendant<'a>(node: &'a Element, name: &str) -> Option<&'a Element> {
    if node.name.ends_with(name) {
        return Some(node);
    }
    node.children.iter().find_map(|child| match child {
        XMLNode::Element(element) => find_descendant(element, name),
        _ => None,
    })
}

fn patch_existing_cell(xml: &mut Vec<u8>, change: &CellChange) -> Result<(), XlsxError> {
    let target = change.address.to_a1();
    let mut cursor = 0usize;
    while let Some(relative) = find_cell_start(&xml[cursor..]) {
        let start = cursor + relative;
        let header_end = xml[start..]
            .iter()
            .position(|byte| *byte == b'>')
            .ok_or_else(|| XlsxError::MalformedWorksheet(target.clone()))?
            + start;
        let header = &xml[start..=header_end];
        if !cell_reference_matches(header, &target) {
            cursor = header_end + 1;
            continue;
        }
        if header.ends_with(b"/>") {
            let replacement = build_cell(header, None, &change.value)?;
            xml.splice(start..=header_end, replacement);
            return Ok(());
        }
        let close = b"</c>";
        let body_end = find_bytes(&xml[header_end + 1..], close)
            .map(|offset| header_end + 1 + offset)
            .ok_or_else(|| XlsxError::MalformedWorksheet(target.clone()))?;
        let body = &xml[header_end + 1..body_end];
        if contains_element(body, b"<f") {
            return Err(XlsxError::FormulaCellEdit(target));
        }
        let replacement = build_cell(header, Some(body), &change.value)?;
        xml.splice(start..body_end + close.len(), replacement);
        return Ok(());
    }
    insert_missing_cell(xml, change)
}

/// 目标格在 XML 里不存在（整行空白的稀疏表常见）：按行号/列序补一个 `<c>`，必要时补 `<row>`。
fn insert_missing_cell(xml: &mut Vec<u8>, change: &CellChange) -> Result<(), XlsxError> {
    let target = change.address.to_a1();
    let cell = build_cell(
        format!(r#"<c r="{target}">"#).as_bytes(),
        None,
        &change.value,
    )?;
    let row_no = change.address.row + 1;
    let sheet_data = find_bytes(xml, b"<sheetData")
        .ok_or_else(|| XlsxError::MalformedWorksheet(target.clone()))?;
    let open_end = sheet_data
        + xml[sheet_data..]
            .iter()
            .position(|b| *b == b'>')
            .ok_or_else(|| XlsxError::MalformedWorksheet(target.clone()))?;
    if xml[open_end - 1] == b'/' {
        // <sheetData/> 自闭合：展开后放入新行
        let row = [
            format!(r#"<row r="{row_no}">"#).as_bytes(),
            &cell,
            b"</row></sheetData>",
        ]
        .concat();
        xml.splice(open_end - 1..=open_end, [b">".as_slice(), &row].concat());
        return Ok(());
    }
    let mut cursor = open_end + 1;
    while let Some(rel) = find_bytes(&xml[cursor..], b"<row") {
        let start = cursor + rel;
        let header_end = start
            + xml[start..]
                .iter()
                .position(|b| *b == b'>')
                .ok_or_else(|| XlsxError::MalformedWorksheet(target.clone()))?;
        let found = row_number(&xml[start..=header_end]).unwrap_or(0);
        if found > row_no {
            let row = [
                format!(r#"<row r="{row_no}">"#).as_bytes(),
                &cell,
                b"</row>",
            ]
            .concat();
            xml.splice(start..start, row);
            return Ok(());
        }
        if found == row_no {
            return insert_into_row(xml, start, header_end, &cell, change);
        }
        cursor = header_end + 1;
    }
    let end = find_bytes(&xml[open_end..], b"</sheetData>")
        .map(|o| open_end + o)
        .ok_or(XlsxError::MalformedWorksheet(target))?;
    let row = [
        format!(r#"<row r="{row_no}">"#).as_bytes(),
        &cell,
        b"</row>",
    ]
    .concat();
    xml.splice(end..end, row);
    Ok(())
}

fn row_number(header: &[u8]) -> Option<usize> {
    let text = std::str::from_utf8(header).ok()?;
    let rest = &text[text.find(" r=")? + 3..];
    let quote = rest.chars().next()?;
    let value = &rest[1..];
    value[..value.find(quote)?].parse().ok()
}

fn insert_into_row(
    xml: &mut Vec<u8>,
    start: usize,
    header_end: usize,
    cell: &[u8],
    change: &CellChange,
) -> Result<(), XlsxError> {
    let target = change.address.to_a1();
    if xml[header_end - 1] == b'/' {
        // <row r="N"/> 自闭合：展开
        let open = xml[start..header_end - 1].to_vec();
        let new = [open.as_slice(), b">", cell, b"</row>"].concat();
        xml.splice(start..=header_end, new);
        return Ok(());
    }
    let row_end = find_bytes(&xml[header_end..], b"</row>")
        .map(|o| header_end + o)
        .ok_or_else(|| XlsxError::MalformedWorksheet(target.clone()))?;
    let mut cursor = header_end + 1;
    while cursor < row_end {
        let Some(rel) = find_cell_start(&xml[cursor..row_end]) else {
            break;
        };
        let cell_start = cursor + rel;
        let cell_header_end = cell_start
            + xml[cell_start..]
                .iter()
                .position(|b| *b == b'>')
                .ok_or_else(|| XlsxError::MalformedWorksheet(target.clone()))?;
        let col = cell_column(&xml[cell_start..=cell_header_end]).unwrap_or(0);
        if col > change.address.col {
            xml.splice(cell_start..cell_start, cell.to_vec());
            return Ok(());
        }
        cursor = if xml[cell_header_end - 1] == b'/' {
            cell_header_end + 1
        } else {
            find_bytes(&xml[cell_header_end..row_end], b"</c>")
                .map_or(row_end, |o| cell_header_end + o + 4)
        };
    }
    xml.splice(row_end..row_end, cell.to_vec());
    Ok(())
}

fn cell_column(header: &[u8]) -> Option<usize> {
    let text = std::str::from_utf8(header).ok()?;
    let rest = &text[text.find(" r=")? + 3..];
    let quote = rest.chars().next()?;
    let value = &rest[1..];
    CellAddress::from_a1(&value[..value.find(quote)?]).map(|a| a.col)
}

fn find_cell_start(bytes: &[u8]) -> Option<usize> {
    bytes.windows(2).position(|window| window == b"<c")
}

fn find_bytes(haystack: &[u8], needle: &[u8]) -> Option<usize> {
    haystack
        .windows(needle.len())
        .position(|window| window == needle)
}

fn cell_reference_matches(header: &[u8], target: &str) -> bool {
    let quoted_double = format!(r#"r="{target}""#);
    let quoted_single = format!("r='{target}'");
    header
        .windows(quoted_double.len())
        .any(|w| w == quoted_double.as_bytes())
        || header
            .windows(quoted_single.len())
            .any(|w| w == quoted_single.as_bytes())
}

fn contains_element(body: &[u8], element_start: &[u8]) -> bool {
    body.windows(element_start.len())
        .any(|window| window == element_start)
}

fn build_cell(header: &[u8], body: Option<&[u8]>, value: &str) -> Result<Vec<u8>, XlsxError> {
    let header_text = std::str::from_utf8(header)
        .map_err(|_| XlsxError::MalformedWorksheet(String::from("cell header")))?;
    let open_end = header_text
        .find('>')
        .ok_or_else(|| XlsxError::MalformedWorksheet(String::from("cell header")))?;
    let mut attrs = header_text[2..open_end]
        .trim_end_matches('/')
        .replace(" t=\"s\"", "");
    attrs = attrs.replace(" t=\"inlineStr\"", "");
    attrs = attrs.replace(" t=\"str\"", "");
    attrs = attrs.replace(" t=\"n\"", "");
    if value.is_empty() {
        return Ok(format!("<c{attrs}></c>").into_bytes());
    }
    if value.parse::<f64>().is_ok() {
        let mut out = format!("<c{attrs}>").into_bytes();
        out.extend_from_slice(b"<v>");
        out.extend_from_slice(escape_xml(value).as_bytes());
        out.extend_from_slice(b"</v></c>");
        return Ok(out);
    }
    attrs.push_str(" t=\"inlineStr\"");
    let mut out = format!("<c{attrs}>").into_bytes();
    out.extend_from_slice(b"<is><t xml:space=\"preserve\">");
    out.extend_from_slice(escape_xml(value).as_bytes());
    out.extend_from_slice(b"</t></is></c>");
    let _ = body;
    Ok(out)
}

fn escape_xml(value: &str) -> String {
    value
        .replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;")
        .replace('\'', "&apos;")
}

fn parse_sheet_rids(xml: &[u8]) -> Result<Vec<(String, String)>, XlsxError> {
    let root = Element::parse(Cursor::new(xml))?;
    let mut out = Vec::new();
    collect_sheet_rids(&root, &mut out);
    Ok(out)
}

fn collect_sheet_rids(node: &Element, out: &mut Vec<(String, String)>) {
    if node.name.ends_with("sheet") {
        let name = node.attributes.get("name").cloned();
        let rid = attr_value(node, &["r:id", "id"]);
        if let (Some(sheet_name), Some(sheet_rid)) = (name, rid) {
            out.push((sheet_name, sheet_rid));
        }
    }
    for child in &node.children {
        if let XMLNode::Element(elem) = child {
            collect_sheet_rids(elem, out);
        }
    }
}

fn parse_relationship_targets(xml: &[u8]) -> Result<Vec<(String, String)>, XlsxError> {
    let root = Element::parse(Cursor::new(xml))?;
    let mut out = Vec::new();
    collect_relationships(&root, &mut out);
    Ok(out)
}

fn collect_relationships(node: &Element, out: &mut Vec<(String, String)>) {
    if node.name.ends_with("Relationship") {
        let id = attr_value(node, &["Id", "id"]);
        let target = attr_value(node, &["Target", "target"]);
        if let (Some(rel_id), Some(raw_target)) = (id, target) {
            out.push((rel_id, normalize_target(&raw_target)));
        }
    }
    for child in &node.children {
        if let XMLNode::Element(elem) = child {
            collect_relationships(elem, out);
        }
    }
}

fn attr_value(node: &Element, names: &[&str]) -> Option<String> {
    for (key, value) in &node.attributes {
        if names
            .iter()
            .any(|name| key == name || key.ends_with(&format!(":{name}")))
        {
            return Some(value.clone());
        }
    }
    None
}

fn normalize_target(raw: &str) -> String {
    let trimmed = raw.trim_start_matches('/').replace('\\', "/");
    if trimmed.starts_with("xl/") {
        return trimmed;
    }
    if trimmed.starts_with("../") {
        // Resolve relative to the xl/ directory.
        // e.g. ../docProps/core.xml → docProps/core.xml
        let mut parts: Vec<&str> = "xl".split('/').collect();
        for segment in trimmed.split('/') {
            if segment == ".." {
                parts.pop();
            } else if !segment.is_empty() {
                parts.push(segment);
            }
        }
        return parts.join("/");
    }
    format!("xl/{trimmed}")
}
