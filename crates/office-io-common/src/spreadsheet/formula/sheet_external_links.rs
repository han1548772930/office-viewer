//! Native SpreadsheetML workbook-link parts. Layout adapted from ONLYOFFICE
//! `ExternalLinks.cpp` and `ExternalReferences.cpp`, Ascensio System SIA
//! © 2010–2023 (AGPLv3; see third_party/onlyoffice-external-links).

use std::collections::{BTreeMap, BTreeSet};
use std::fmt::Write as _;

use quick_xml::XmlVersion;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::ResolveResult;
use quick_xml::reader::NsReader;
use serde::{Deserialize, Serialize};

const NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const STRICT_NS: &str = "http://purl.oclc.org/ooxml/spreadsheetml/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const STRICT_REL: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";
const TABLE_NS: &str = "urn:office-studio:spreadsheet:external-tables:1";
pub const MAX_LINKS: usize = 1024;
const MAX_CELLS: usize = 1_000_000;
pub const MAX_LINK_PART_BYTES: usize = 32 * 1024 * 1024;
pub const MAX_LINK_BYTES: usize = 64 * 1024 * 1024;

/// Vector order is the one-based workbook index referenced by `[n]` formulas.
#[derive(Debug, Clone, Default, PartialEq, Deserialize, Serialize)]
#[serde(default, rename_all = "camelCase")]
#[non_exhaustive]
pub struct ExternalLinks {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub update_mode: Option<String>,
    pub links: Vec<ExternalLink>,
}

/// One linked workbook, or a preserved non-workbook link part (for example DDE).
#[derive(Debug, Clone, Default, PartialEq, Deserialize, Serialize)]
#[serde(default, rename_all = "camelCase")]
#[non_exhaustive]
pub struct ExternalLink {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub relationship_id: Option<String>,
    pub relationships: Vec<ExternalRelationship>,
    pub sheet_names: Vec<String>,
    pub defined_names: Vec<LinkName>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub tables: Vec<LinkedTable>,
    pub sheets: Vec<LinkedSheet>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub opaque_xml: Option<String>,
}

/// Optional table footprints from an explicitly refreshed external workbook.
/// Column titles and row boundaries are independent of sparse cached cell values.
#[derive(Debug, Clone, PartialEq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct LinkedTable {
    name: String,
    sheet_id: usize,
    start_row: u32,
    end_row: u32,
    start_col: u32,
    show_header_row: bool,
    show_totals_row: bool,
    columns: Vec<String>,
}

#[derive(Debug, Clone, PartialEq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct ExternalRelationship {
    pub id: String,
    pub kind: String,
    pub target: String,
}

impl ExternalRelationship {
    /// The target is a URI stored in the OPC part, not a command to open it.
    pub fn new(id: String, kind: String, target: String) -> Self {
        Self { id, kind, target }
    }
}

#[derive(Debug, Clone, PartialEq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct LinkName {
    pub name: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub refers_to: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub sheet_id: Option<usize>,
}

#[derive(Debug, Clone, PartialEq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct LinkedSheet {
    pub sheet_id: usize,
    #[serde(default, skip_serializing_if = "is_false")]
    pub refresh_error: bool,
    pub cells: Vec<LinkCell>,
}

#[derive(Debug, Clone, PartialEq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct LinkCell {
    pub row: u32,
    pub col: u32,
    pub kind: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub value: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub metadata_index: Option<u32>,
}

fn is_false(value: &bool) -> bool {
    !value
}

fn attributes(element: &BytesStart<'_>) -> Result<BTreeMap<String, String>, String> {
    let mut out = BTreeMap::new();
    for attribute in element.attributes() {
        let attribute = attribute.map_err(|error| error.to_string())?;
        let key = attribute.key.as_ref();
        if key.contains(':') {
            continue;
        }
        let value = attribute
            .normalized_value(XmlVersion::Implicit1_0)
            .map_err(|error| error.to_string())?
            .into_owned();
        out.insert(key.to_owned(), value);
    }
    Ok(out)
}

fn relationship_id(
    reader: &NsReader<&[u8]>,
    element: &BytesStart<'_>,
) -> Result<Option<String>, String> {
    let mut id = None;
    for attribute in element.attributes() {
        let attribute = attribute.map_err(|error| error.to_string())?;
        let (ns, key) = reader.resolver().resolve_attribute(attribute.key);
        if key.as_ref() == "id"
            && matches!(ns, ResolveResult::Bound(ns) if [REL, STRICT_REL].contains(&ns.as_ref()))
        {
            if id.is_some() {
                return Err("Duplicate external link relationship ID".into());
            }
            id = Some(
                attribute
                    .normalized_value(XmlVersion::Implicit1_0)
                    .map_err(|error| error.to_string())?
                    .into_owned(),
            );
        }
    }
    Ok(id)
}

fn scan<'xml>(
    xml: &'xml str,
    root_name: &str,
    mut start: impl FnMut(
        &NsReader<&[u8]>,
        &[String],
        &BytesStart<'xml>,
        &str,
        bool,
    ) -> Result<(), String>,
    mut content: impl FnMut(&[String], Event<'xml>) -> Result<(), String>,
) -> Result<(), String> {
    if xml.len() > MAX_LINK_PART_BYTES {
        return Err("Workbook link XML exceeds the part budget".into());
    }
    let mut reader = NsReader::from_str(xml);
    reader.config_mut().enable_all_checks(true);
    let mut path = Vec::new();
    let mut root = false;
    loop {
        let event = reader.read_event().map_err(|error| error.to_string())?;
        match event {
            Event::Start(ref element) | Event::Empty(ref element) => {
                let namespace = reader.resolver().resolve_element(element.name()).0;
                let name = if matches!(namespace, ResolveResult::Bound(ns) if [NS, STRICT_NS].contains(&ns.as_ref()))
                {
                    element.local_name().as_ref().to_owned()
                } else {
                    String::new()
                };
                if path.is_empty() {
                    if root || name != root_name {
                        return Err(format!("Invalid SpreadsheetML {root_name} root"));
                    }
                    root = true;
                }
                let empty = matches!(event, Event::Empty(_));
                start(&reader, &path, element, &name, empty)?;
                if !empty {
                    path.push(name);
                }
                if path.len() > 64 {
                    return Err("Workbook link XML exceeds the nesting budget".into());
                }
            }
            Event::End(_) => {
                content(&path, event)?;
                path.pop().ok_or("Unmatched workbook link XML end tag")?;
            }
            Event::DocType(_) => return Err("Workbook link XML DTDs are unsupported".into()),
            Event::Eof => break,
            _ => content(&path, event)?,
        }
    }
    if !root || !path.is_empty() {
        return Err("Incomplete workbook link XML".into());
    }
    Ok(())
}

fn at(path: &[String], names: &[&str]) -> bool {
    path.len() == names.len()
        && path
            .iter()
            .zip(names)
            .all(|(first, second)| first == second)
}

/// Read workbook link IDs in Excel formula order, not relationship-part order.
pub fn read_declarations(xml: &str) -> Result<(Option<String>, Vec<String>), String> {
    let mut update_mode = None;
    let mut ids = Vec::new();
    scan(
        xml,
        "workbook",
        |reader, path, element, name, _| {
            if name == "workbookPr" && at(path, &["workbook"]) {
                update_mode = attributes(element)?.remove("updateLinks");
            }
            if name == "externalReference" && at(path, &["workbook", "externalReferences"]) {
                if ids.len() >= MAX_LINKS {
                    return Err("Workbook exceeds the external link count budget".into());
                }
                let id = relationship_id(reader, element)?
                    .ok_or("Missing workbook external reference ID")?;
                ids.push(id);
            }
            Ok(())
        },
        |_, _| Ok(()),
    )?;
    validate_mode(update_mode.as_deref())?;
    Ok((update_mode, ids))
}

fn validate_mode(mode: Option<&str>) -> Result<(), String> {
    if !matches!(mode, None | Some("userSet" | "always" | "never")) {
        return Err("Invalid workbook updateLinks mode".into());
    }
    Ok(())
}

fn parse_address(address: &str) -> Option<(u32, u32)> {
    let (column, row) = address.split_at(address.find(|c: char| !c.is_ascii_alphabetic())?);
    if column.is_empty()
        || column.len() > 3
        || row.starts_with('0')
        || !row.bytes().all(|c| c.is_ascii_digit())
    {
        return None;
    }
    let col = column.bytes().fold(0, |value, letter| {
        value * 26 + u32::from(letter.to_ascii_uppercase() - b'A' + 1)
    });
    let row = row.parse::<u32>().ok()?;
    (row > 0 && row <= 1_048_576 && col <= 16_384).then(|| (row - 1, col - 1))
}

fn address(row: u32, col: u32) -> String {
    let mut col = col + 1;
    let mut letters = Vec::new();
    while col > 0 {
        letters.push(b'A' + ((col - 1) % 26) as u8);
        col = (col - 1) / 26;
    }
    let column: String = letters.into_iter().rev().map(char::from).collect();
    format!("{column}{}", row + 1)
}

fn finish_cell(
    part: &mut ExternalLink,
    mut cell: Option<LinkCell>,
    row: Option<u32>,
    count: &mut usize,
) -> Result<(), String> {
    if let Some(cell) = cell.take() {
        validate_cell(&cell)?;
        if row.is_some_and(|row| row != cell.row) {
            return Err("Cached external cell does not belong to its row".into());
        }
        let sheet = part
            .sheets
            .last_mut()
            .ok_or("Cached cell is outside sheetData")?;
        *count += 1;
        if *count > MAX_CELLS {
            return Err("Workbook link exceeds the cached cell budget".into());
        }
        sheet.cells.push(cell);
    }
    Ok(())
}

/// Parse the externalBook name table and sparse sheet cache. Other link kinds are
/// kept as native source, without evaluating or following their relationships.
pub fn read_link(xml: &str) -> Result<ExternalLink, String> {
    use std::cell::RefCell;
    #[derive(Default)]
    struct State {
        part: ExternalLink,
        typed: bool,
        cell: Option<LinkCell>,
        row: Option<u32>,
        count: usize,
        table_extension: bool,
        tables_seen: bool,
    }
    let state = RefCell::new(State::default());
    const BOOK: &[&str] = &["externalLink", "externalBook"];
    const CACHE: &[&str] = &[
        "externalLink",
        "externalBook",
        "sheetDataSet",
        "sheetData",
        "row",
    ];
    const CELL: &[&str] = &[
        "externalLink",
        "externalBook",
        "sheetDataSet",
        "sheetData",
        "row",
        "cell",
    ];
    const VALUE: &[&str] = &[
        "externalLink",
        "externalBook",
        "sheetDataSet",
        "sheetData",
        "row",
        "cell",
        "v",
    ];
    scan(
        xml,
        "externalLink",
        |reader, path, element, name, empty| {
            let mut s = state.borrow_mut();
            if name == "externalBook" && at(path, &["externalLink"]) {
                if s.typed {
                    return Err("Duplicate externalBook element".into());
                }
                s.typed = true;
                s.part.relationship_id = relationship_id(reader, element)?;
            } else if name == "ext" && at(path, &[BOOK[0], "extLst"]) {
                s.table_extension = attributes(element)?
                    .get("uri")
                    .is_some_and(|uri| uri == TABLE_NS);
            } else if s.table_extension
                && at(path, &[BOOK[0], "extLst", "ext"])
                && element.local_name().as_ref() == "tables"
                && matches!(reader.resolver().resolve_element(element.name()).0,
                    ResolveResult::Bound(ns) if ns.as_ref() == TABLE_NS)
            {
                if s.tables_seen || !empty {
                    return Err("Invalid external table catalog extension".into());
                }
                s.tables_seen = true;
                let value = attributes(element)?
                    .remove("data")
                    .ok_or("Missing external table catalog")?;
                if value.len() > MAX_LINK_PART_BYTES {
                    return Err("External table catalog exceeds part limit".into());
                }
                s.part.tables = serde_json::from_str(&value).map_err(|error| error.to_string())?;
            } else if name == "sheetName" && at(path, &[BOOK[0], BOOK[1], "sheetNames"]) {
                s.part.sheet_names.push(
                    attributes(element)?
                        .remove("val")
                        .ok_or("Missing linked sheet name")?,
                );
            } else if name == "definedName" && at(path, &[BOOK[0], BOOK[1], "definedNames"]) {
                let mut a = attributes(element)?;
                s.part.defined_names.push(LinkName {
                    name: a.remove("name").ok_or("Missing external defined name")?,
                    refers_to: a.remove("refersTo"),
                    sheet_id: a
                        .get("sheetId")
                        .map(|value| {
                            value
                                .parse::<usize>()
                                .map_err(|_| "Invalid external name sheet index")
                        })
                        .transpose()?,
                });
            } else if name == "sheetData" && at(path, &[BOOK[0], BOOK[1], "sheetDataSet"]) {
                let a = attributes(element)?;
                let id = a
                    .get("sheetId")
                    .and_then(|value| value.parse().ok())
                    .ok_or("Missing linked cache sheet index")?;
                s.part.sheets.push(LinkedSheet {
                    sheet_id: id,
                    refresh_error: matches!(
                        a.get("refreshError").map(String::as_str),
                        Some("1" | "true")
                    ),
                    cells: Vec::new(),
                });
            } else if name == "row" && at(path, &CACHE[..4]) {
                let a = attributes(element)?;
                s.row = Some(
                    a.get("r")
                        .and_then(|value| value.parse::<u32>().ok())
                        .and_then(|value| value.checked_sub(1))
                        .filter(|row| *row < 1_048_576)
                        .ok_or("Invalid external cache row")?,
                );
            } else if name == "cell" && at(path, CACHE) {
                let a = attributes(element)?;
                let (row, col) = a
                    .get("r")
                    .and_then(|value| parse_address(value))
                    .ok_or("Invalid external cache cell address")?;
                s.cell = Some(LinkCell {
                    row,
                    col,
                    kind: a.get("t").cloned().unwrap_or_else(|| "n".into()),
                    value: None,
                    metadata_index: a
                        .get("vm")
                        .map(|value| {
                            value
                                .parse::<u32>()
                                .map_err(|_| "Invalid external value metadata index")
                        })
                        .transpose()?,
                });
                if empty {
                    let State {
                        part,
                        cell,
                        row,
                        count,
                        ..
                    } = &mut *s;
                    finish_cell(part, cell.take(), *row, count)?;
                }
            } else if name == "v" && at(path, CELL) {
                let cell = s.cell.as_mut().ok_or("Invalid external cache value")?;
                if cell.value.is_some() {
                    return Err("Duplicate external cache value element".into());
                }
                cell.value = Some(String::new());
            }
            Ok(())
        },
        |path, event| {
            let mut s = state.borrow_mut();
            let State {
                part,
                cell,
                row,
                count,
                ..
            } = &mut *s;
            if at(path, CELL) && matches!(event, Event::End(_)) {
                finish_cell(part, cell.take(), *row, count)?;
            }
            if at(path, VALUE) {
                let value = cell
                    .as_mut()
                    .and_then(|cell| cell.value.as_mut())
                    .ok_or("Invalid external cache value")?;
                match event {
                    Event::Text(text) => value.push_str(&text.xml_content(XmlVersion::Implicit1_0)),
                    Event::CData(text) => {
                        value.push_str(&text.xml_content(XmlVersion::Implicit1_0))
                    }
                    Event::GeneralRef(reference) => {
                        if let Some(character) = reference
                            .resolve_char_ref()
                            .map_err(|error| error.to_string())?
                        {
                            value.push(character);
                        } else {
                            value.push_str(
                                quick_xml::escape::resolve_xml_entity(reference.as_ref())
                                    .ok_or("Unknown external cached value entity")?,
                            );
                        }
                    }
                    _ => {}
                }
            }
            Ok(())
        },
    )?;
    let state = state.into_inner();
    let mut part = state.part;
    if !state.typed {
        part.opaque_xml = Some(xml.to_owned());
    }
    validate_book(&part)?;
    Ok(part)
}

fn validate_cell(cell: &LinkCell) -> Result<(), String> {
    let value = cell.value.as_deref();
    if cell.row >= 1_048_576
        || cell.col >= 16_384
        || value.is_some_and(|value| value.len() > 256 * 1024)
        || !matches!(
            cell.kind.as_str(),
            "n" | "b" | "e" | "s" | "str" | "d" | "inlineStr"
        )
    {
        return Err("Invalid external cached cell".into());
    }
    if value.is_some_and(|value| {
        !value.is_empty()
            && match cell.kind.as_str() {
                "n" => !value.trim().parse::<f64>().is_ok_and(f64::is_finite),
                "b" => !matches!(value.trim(), "0" | "1" | "true" | "false"),
                _ => false,
            }
    }) {
        return Err("Invalid external cached scalar".into());
    }
    Ok(())
}

fn validate_book(part: &ExternalLink) -> Result<usize, String> {
    let mut unique = BTreeSet::new();
    if part.sheet_names.len() > 65_536
        || part.defined_names.len() > 65_536
        || part.relationships.len() > 4096
        || part
            .sheet_names
            .iter()
            .any(|name| name.is_empty() || name.len() > 255 || !unique.insert(name.to_lowercase()))
        || part.defined_names.iter().any(|name| {
            name.name.is_empty()
                || name.name.len() > 1024
                || name.sheet_id.is_some_and(|id| id >= part.sheet_names.len())
        })
    {
        return Err("Invalid external workbook name table".into());
    }
    if part.tables.len() > 65_536 || part.opaque_xml.is_some() && !part.tables.is_empty() {
        return Err("Invalid external table catalog".into());
    }
    let mut table_names = BTreeSet::new();
    let mut column_count: usize = 0;
    for table in &part.tables {
        let mut unique_columns = BTreeSet::new();
        column_count = column_count.saturating_add(table.columns.len());
        if table.name.is_empty()
            || table.name.chars().count() > 1024
            || !table_names.insert(table.name.to_lowercase())
            || table.sheet_id >= part.sheet_names.len()
            || table.end_row >= 1_048_576
            || table.start_row > table.end_row
            || table.end_row + 1 - table.start_row
                < u32::from(table.show_header_row) + u32::from(table.show_totals_row)
            || table.start_col >= 16_384
            || table.columns.is_empty()
            || table.columns.len() > (16_384 - table.start_col) as usize
            || column_count > MAX_CELLS
            || table.columns.iter().any(|name| {
                name.is_empty()
                    || name.chars().count() > 1024
                    || !unique_columns.insert(name.to_lowercase())
            })
        {
            return Err("Invalid external table footprint".into());
        }
    }
    let mut sheet_ids = BTreeSet::new();
    let mut count: usize = 0;
    for sheet in &part.sheets {
        if sheet.sheet_id >= part.sheet_names.len() || !sheet_ids.insert(sheet.sheet_id) {
            return Err("Invalid external workbook cache sheet index".into());
        }
        count = count.saturating_add(sheet.cells.len());
        if count > MAX_CELLS {
            return Err("Workbook link exceeds the cache cell budget".into());
        }
        let mut coords = BTreeSet::new();
        for cell in &sheet.cells {
            validate_cell(cell)?;
            if !coords.insert((cell.row, cell.col)) {
                return Err("Duplicate external cached cell address".into());
            }
        }
    }
    Ok(count)
}

impl ExternalLinks {
    /// Validate relationship ownership and cumulative cache limits before publication.
    pub fn validate(&self) -> Result<(), String> {
        validate_mode(self.update_mode.as_deref())?;
        if self.links.len() > MAX_LINKS {
            return Err("Workbook exceeds the external link count budget".into());
        }
        let mut cells: usize = 0;
        let mut columns: usize = 0;
        for link in &self.links {
            cells = cells.saturating_add(validate_book(link)?);
            for table in &link.tables {
                columns = columns.saturating_add(table.columns.len());
            }
            if columns > MAX_CELLS {
                return Err("Workbook exceeds the linked table column budget".into());
            }
            if cells > MAX_CELLS {
                return Err("Workbook exceeds the total external cache cell budget".into());
            }
            let mut ids = BTreeSet::new();
            if link.relationships.iter().any(|rel| {
                rel.id.is_empty()
                    || rel.kind.is_empty()
                    || rel.target.is_empty()
                    || rel.target.len() > 8192
                    || !ids.insert(rel.id.as_str())
            }) {
                return Err("Invalid external link relationship".into());
            }
            if link.opaque_xml.is_none()
                && link.relationship_id.as_ref().is_some_and(|id| {
                    !link
                        .relationships
                        .iter()
                        .any(|rel| &rel.id == id && rel.kind.ends_with("/externalLinkPath"))
                })
            {
                return Err("Missing workbook externalLinkPath relationship".into());
            }
        }
        Ok(())
    }
}

fn escape(value: &str) -> String {
    quick_xml::escape::escape(value)
        .replace('\r', "&#13;")
        .replace('\n', "&#10;")
        .replace('\t', "&#9;")
}

/// Serialize a single external link part. Its catalog/workbook relationships are
/// written by the caller; relationship IDs inside the part are unchanged.
pub fn write_link(link: &ExternalLink) -> Result<String, String> {
    if !link.tables.is_empty() {
        validate_book(link)?;
    }
    if let Some(raw) = &link.opaque_xml {
        if read_link(raw)?.opaque_xml.is_none() {
            return Err("Opaque external link must not replace a typed workbook link".into());
        }
        return Ok(raw.clone());
    }
    let relation = link
        .relationship_id
        .as_ref()
        .map(|id| format!(" r:id=\"{}\"", escape(id)))
        .unwrap_or_default();
    let mut out = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><externalBook{relation}>"#
    );
    if !link.sheet_names.is_empty() {
        out.push_str("<sheetNames>");
        for name in &link.sheet_names {
            let _ = write!(out, "<sheetName val=\"{}\"/>", escape(name));
        }
        out.push_str("</sheetNames>");
    }
    if !link.defined_names.is_empty() {
        out.push_str("<definedNames>");
        for name in &link.defined_names {
            let _ = write!(out, "<definedName name=\"{}\"", escape(&name.name));
            if let Some(reference) = &name.refers_to {
                let _ = write!(out, " refersTo=\"{}\"", escape(reference));
            }
            if let Some(index) = name.sheet_id {
                let _ = write!(out, " sheetId=\"{index}\"");
            }
            out.push_str("/>");
        }
        out.push_str("</definedNames>");
    }
    if !link.sheets.is_empty() {
        out.push_str("<sheetDataSet>");
        for sheet in &link.sheets {
            let _ = write!(
                out,
                "<sheetData sheetId=\"{}\"{}>",
                sheet.sheet_id,
                if sheet.refresh_error {
                    " refreshError=\"1\""
                } else {
                    ""
                }
            );
            let mut cells: Vec<_> = sheet.cells.iter().collect();
            cells.sort_unstable_by_key(|cell| (cell.row, cell.col));
            let mut current_row = None;
            for cell in cells {
                if current_row != Some(cell.row) {
                    if current_row.is_some() {
                        out.push_str("</row>");
                    }
                    let _ = write!(out, "<row r=\"{}\">", cell.row + 1);
                    current_row = Some(cell.row);
                }
                let _ = write!(
                    out,
                    "<cell r=\"{}\" t=\"{}\"",
                    address(cell.row, cell.col),
                    escape(&cell.kind)
                );
                if let Some(index) = cell.metadata_index {
                    let _ = write!(out, " vm=\"{index}\"");
                }
                if let Some(value) = &cell.value {
                    let _ = write!(out, "><v>{}</v></cell>", escape(value));
                } else {
                    out.push_str("/>");
                }
            }
            if current_row.is_some() {
                out.push_str("</row>");
            }
            out.push_str("</sheetData>");
        }
        out.push_str("</sheetDataSet>");
    }
    out.push_str("</externalBook>");
    if !link.tables.is_empty() {
        let data = serde_json::to_string(&link.tables).map_err(|error| error.to_string())?;
        let _ = write!(
            out,
            r#"<extLst><ext uri="{TABLE_NS}"><os:tables xmlns:os="{TABLE_NS}" data="{}"/></ext></extLst>"#,
            escape(&data)
        );
    }
    out.push_str("</externalLink>");
    if out.len() > MAX_LINK_PART_BYTES {
        return Err("External link output exceeds the part budget".into());
    }
    Ok(out)
}

#[cfg(test)]
mod linked_table_tests {
    use super::*;

    #[test]
    fn typed_catalog_survives_two_rewrites_and_rejects_ambiguous_columns() {
        let mut link = ExternalLink::default();
        link.sheet_names.push("Report".into());
        link.tables.push(LinkedTable {
            name: "Records".into(),
            sheet_id: 0,
            start_row: 1,
            end_row: 7,
            start_col: 2,
            show_header_row: true,
            show_totals_row: true,
            columns: vec!["A & B".into(), "Cost \"net\"".into()],
        });
        let xml = write_link(&link).expect("write table footprint");
        let parsed = read_link(&xml).expect("restore typed table extension");
        assert_eq!(parsed, link, "XML escaping must preserve exact table names");
        assert_eq!(
            write_link(&parsed).expect("rewrite link"),
            xml,
            "a second save must be stable"
        );
        link.tables[0].columns.push("a & b".into());
        assert!(
            write_link(&link).is_err(),
            "case-insensitive duplicate columns are ambiguous"
        );
    }
}
