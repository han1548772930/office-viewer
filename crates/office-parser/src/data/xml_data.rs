/*
 * (c) Copyright Ascensio System SIA 2010-2023
 *
 * This program is a free software product. You can redistribute it and/or
 * modify it under the terms of the GNU Affero General Public License (AGPL)
 * version 3 as published by the Free Software Foundation. In accordance with
 * Section 7(a) of the GNU AGPL its Section 15 shall be amended to the effect
 * that Ascensio System SIA expressly excludes the warranty of non-infringement
 * of any third-party rights.
 *
 * This program is distributed WITHOUT ANY WARRANTY; without even the implied
 * warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR  PURPOSE. For
 * details, see the GNU AGPL at: http://www.gnu.org/licenses/agpl-3.0.html
 *
 * The  interactive user interfaces in modified source and object code versions
 * of the Program must display Appropriate Legal Notices, as required under
 * Section 5 of the GNU AGPL version 3.
 *
 * All the Product's GUI elements, including illustrations and icon sets, as
 * well as technical writing content are licensed under the terms of the
 * Creative Commons Attribution-ShareAlike 4.0 International. See the License
 * terms at http://creativecommons.org/licenses/by-sa/4.0/legalcode
 *
 */

//! XML data import, adapted from ONLYOFFICE XMLReader2/XMLMap/XMLConverter2.
//! Source: onlyoffice-x2t-wasm@17bd0351dd86be42e98382086938e18969a4e7ab,
//! core/OOXML/Binary/Sheets/Reader/XMLReader (AGPL-3.0, upstream notices apply).
//! Uses the project's bounded namespace reader and ordinary workbook DTOs.

use std::borrow::Cow;
use std::collections::{BTreeMap, BTreeSet};

use office_io_common::conditional_format_xml::{self, Element};
use serde_json::json;

use crate::model::{
    CellPayload, DimensionPayload, DocumentModel, ParseEnvelope, ParseFailure, ParserDiagnostics,
    SCHEMA_VERSION, SheetPayload, WorkbookPayload,
};

const INPUT_LIMIT: usize = 16 * 1024 * 1024;
const OUTPUT_CELLS: usize = 250_000;
const OUTPUT_BYTES: usize = 64 * 1024 * 1024;
const XMLNS: &str = "http://www.w3.org/2000/xmlns/";

#[derive(Default)]
struct Shape {
    children: BTreeMap<(String, String), Shape>,
    attributes: BTreeMap<(String, String), usize>,
    value: Option<usize>,
    repeated: bool,
    has_text: bool,
    has_attributes: bool,
}

#[derive(Default)]
struct Columns {
    labels: Vec<String>,
    used: BTreeSet<String>,
    suffix: usize,
}

impl Columns {
    fn add(&mut self, name: &str) -> Result<usize, String> {
        if self.labels.len() >= 16_384 {
            return Err("XML_DATA_COLUMN_LIMIT: XML exceeds worksheet columns".into());
        }
        let mut label = name.to_owned();
        while self.used.contains(&label) {
            self.suffix = self.suffix.max(1) + 1;
            label = format!("{name}{}", self.suffix);
        }
        self.used.insert(label.clone());
        self.labels
            .try_reserve(1)
            .map_err(|_| "XML_DATA_MEMORY_LIMIT")?;
        self.labels.push(label);
        Ok(self.labels.len() - 1)
    }
}

fn element_key(node: &Element) -> (String, String) {
    (node.namespace.clone(), node.name.clone())
}

fn attribute_key(node: &Element, name: &str) -> (String, String) {
    (
        node.attribute_namespaces
            .get(name)
            .cloned()
            .unwrap_or_default(),
        name.rsplit(':').next().unwrap_or(name).to_owned(),
    )
}

// Resolve every occurrence before assigning columns. An empty occurrence of a
// container must not invent a value column absent from its populated siblings.
fn discover(node: &Element, shape: &mut Shape) {
    shape.has_text |= !node.text.trim().is_empty();
    shape.has_attributes |= node
        .attrs
        .keys()
        .any(|name| attribute_key(node, name).0 != XMLNS);
    for child in &node.children {
        discover(child, shape.children.entry(element_key(child)).or_default());
    }
}

fn describe(node: &Element, shape: &mut Shape, columns: &mut Columns) -> Result<(), String> {
    for name in node.attrs.keys() {
        let key = attribute_key(node, name);
        if key.0 == XMLNS {
            continue;
        }
        if !shape.attributes.contains_key(&key) {
            shape.attributes.insert(key, columns.add(name)?);
        }
    }
    if shape.value.is_none()
        && (shape.has_text || shape.children.is_empty() && !shape.has_attributes)
    {
        // Preserve authored mixed text; upstream drops a parent's value when
        // children exist. Keeping it in a distinct column avoids data loss.
        shape.value = Some(columns.add(&node.qualified_name)?);
    }
    let mut counts = BTreeMap::new();
    for child in &node.children {
        let key = element_key(child);
        let count = counts.entry(key.clone()).or_insert(0);
        *count += 1;
        let child_shape = shape.children.entry(key).or_default();
        child_shape.repeated |= *count > 1;
        describe(child, child_shape, columns)?;
    }
    Ok(())
}

/// Repeated sibling collections produce consecutive rows, with scalar ancestor
/// values inherited into each row. Independent collections are not multiplied.
fn records<'a>(
    node: &'a Element,
    shape: &Shape,
    max_cells: usize,
) -> Result<Vec<BTreeMap<usize, &'a str>>, String> {
    let mut scalar = BTreeMap::new();
    for (name, value) in &node.attrs {
        if let Some(column) = shape.attributes.get(&attribute_key(node, name)) {
            scalar.insert(*column, value.as_str());
        }
    }
    if let Some(column) = shape.value {
        scalar.insert(column, node.text.as_str());
    }
    let mut rows = Vec::new();
    let mut slots = 0usize;
    for child in &node.children {
        let child_shape = shape
            .children
            .get(&element_key(child))
            .ok_or("XML_DATA_SHAPE")?;
        let child_rows = records(child, child_shape, max_cells)?;
        if !child_shape.repeated && child_rows.len() == 1 {
            for row in child_rows {
                scalar.extend(row);
            }
        } else {
            slots = slots.saturating_add(child_rows.iter().map(BTreeMap::len).sum::<usize>());
            if slots > max_cells || rows.len() + child_rows.len() > max_cells {
                return Err("XML_DATA_CELL_LIMIT: expanded XML exceeds its cell budget".into());
            }
            rows.try_reserve(child_rows.len())
                .map_err(|_| "XML_DATA_MEMORY_LIMIT")?;
            rows.extend(child_rows);
        }
    }
    if rows.is_empty() {
        if scalar.len() > max_cells {
            return Err("XML_DATA_CELL_LIMIT: XML scalar row exceeds its cell budget".into());
        }
        rows.push(scalar);
    } else {
        if slots.saturating_add(rows.len().saturating_mul(scalar.len())) > max_cells {
            return Err("XML_DATA_CELL_LIMIT: inherited XML exceeds its cell budget".into());
        }
        for row in &mut rows {
            for (&column, &value) in &scalar {
                row.entry(column).or_insert(value);
            }
        }
    }
    Ok(rows)
}

/// `.xls`-named exports can be SpreadsheetML rather than an OLE workbook.
pub(super) fn has_spreadsheetml_signature(bytes: &[u8]) -> bool {
    let prefix = &bytes[..bytes.len().min(8192)];
    let matches = |text: &str| {
        text.trim_start_matches('\u{feff}')
            .trim_start()
            .starts_with('<')
            && text.contains(crate::spreadsheetml::SS)
    };
    let utf16 = match prefix {
        [0xff, 0xfe, ..] | [b'<', 0, ..] => Some(true),
        [0xfe, 0xff, ..] | [0, b'<', ..] => Some(false),
        _ => None,
    };
    if let Some(little) = utf16 {
        let units = prefix.chunks_exact(2).map(|pair| {
            if little {
                u16::from_le_bytes([pair[0], pair[1]])
            } else {
                u16::from_be_bytes([pair[0], pair[1]])
            }
        });
        return matches(
            &char::decode_utf16(units)
                .map(|value| value.unwrap_or(char::REPLACEMENT_CHARACTER))
                .collect::<String>(),
        );
    }
    let text = std::str::from_utf8(prefix)
        .or_else(|error| std::str::from_utf8(&prefix[..error.valid_up_to()]));
    text.is_ok_and(matches)
}

fn decode(bytes: &[u8]) -> Result<Cow<'_, str>, String> {
    if bytes.len() > INPUT_LIMIT {
        return Err("XML_DATA_INPUT_LIMIT: XML exceeds 16 MiB".into());
    }
    let little = bytes.starts_with(&[0xff, 0xfe]) || bytes.starts_with(&[b'<', 0]);
    let big = bytes.starts_with(&[0xfe, 0xff]) || bytes.starts_with(&[0, b'<']);
    if little || big {
        let payload = if bytes.starts_with(&[0xff, 0xfe]) || bytes.starts_with(&[0xfe, 0xff]) {
            &bytes[2..]
        } else {
            bytes
        };
        if payload.len() % 2 != 0 {
            return Err("XML_DATA_ENCODING: incomplete UTF-16 unit".into());
        }
        let units = payload.chunks_exact(2).map(|pair| {
            if little {
                u16::from_le_bytes([pair[0], pair[1]])
            } else {
                u16::from_be_bytes([pair[0], pair[1]])
            }
        });
        let mut text = String::new();
        for decoded in char::decode_utf16(units) {
            let value = decoded.map_err(|_| "XML_DATA_ENCODING: invalid UTF-16")?;
            if text.len() + value.len_utf8() > INPUT_LIMIT {
                return Err("XML_DATA_INPUT_LIMIT: decoded XML exceeds 16 MiB".into());
            }
            text.try_reserve(value.len_utf8())
                .map_err(|_| "XML_DATA_MEMORY_LIMIT")?;
            text.push(value);
        }
        Ok(Cow::Owned(text))
    } else {
        let payload = bytes.strip_prefix(&[0xef, 0xbb, 0xbf]).unwrap_or(bytes);
        Ok(Cow::Borrowed(std::str::from_utf8(payload).map_err(
            |_| "XML_DATA_ENCODING: expected UTF-8 or UTF-16",
        )?))
    }
}

fn parse_data(
    bytes: &[u8],
    file_name: &str,
    working_limit: usize,
    output_limit: usize,
) -> Result<ParseEnvelope, String> {
    if bytes.len().saturating_mul(3) > working_limit {
        return Err("XML_DATA_MEMORY_LIMIT: XML decoding exceeds the working budget".into());
    }
    let text = decode(bytes)?;
    // Conservative retained-tree/shape accounting, before the shared XML
    // reader allocates nodes. Text containing these symbols may overestimate.
    let tokens = text
        .bytes()
        .filter(|byte| matches!(*byte, b'<' | b'='))
        .count();
    let retained = bytes
        .len()
        .saturating_add(text.len().saturating_mul(16))
        .saturating_add(tokens.saturating_mul(1024))
        .saturating_add(4096);
    if retained > working_limit {
        return Err("XML_DATA_MEMORY_LIMIT: XML structure exceeds the working budget".into());
    }
    let max_cells = OUTPUT_CELLS
        .min((working_limit - retained) / (std::mem::size_of::<CellPayload>() + 2048))
        .min(output_limit.saturating_sub(text.len().saturating_mul(4) + 4096) / 2048);
    if max_cells == 0 {
        return Err("XML_DATA_MEMORY_LIMIT: task has no XML cell capacity".into());
    }
    let root = conditional_format_xml::parse(&text)?;
    if root.namespace == crate::spreadsheetml::SS {
        let (payload, warnings) = crate::spreadsheetml::read(
            &root,
            &text,
            file_name,
            output_limit.min(working_limit - retained).min(OUTPUT_BYTES),
        )?;
        let mut diagnostics = ParserDiagnostics::spreadsheet(&payload, warnings);
        diagnostics.capabilities.push("spreadsheetMl2003".into());
        return Ok(ParseEnvelope {
            native_signatures: None,
            schema_version: SCHEMA_VERSION,
            parser_version: env!("CARGO_PKG_VERSION").into(),
            format: "xml".into(),
            file_name: file_name.into(),
            size: bytes.len(),
            model: "spreadsheet".into(),
            payload: DocumentModel::Spreadsheet(payload),
            diagnostics,
        });
    }
    let mut shape = Shape::default();
    discover(&root, &mut shape);
    let mut columns = Columns::default();
    describe(&root, &mut shape, &mut columns)?;
    let rows = records(&root, &shape, max_cells)?;
    let width = columns.labels.len();
    let height = rows.len() + 1;
    if height > 1_048_576 || height.saturating_mul(width) > max_cells {
        return Err("XML_DATA_CELL_LIMIT: XML rectangle exceeds 250000 cells".into());
    }
    let text_bytes = rows
        .iter()
        .flat_map(|row| row.values())
        .try_fold(0usize, |total, value| total.checked_add(value.len()))
        .ok_or("XML_DATA_MEMORY_LIMIT: expanded text size overflow")?;
    let output_estimate = text_bytes
        .saturating_add(text.len())
        .saturating_mul(4)
        .saturating_add(height.saturating_mul(width).saturating_mul(2048))
        .saturating_add(4096);
    if output_estimate > output_limit || retained.saturating_add(output_estimate) > working_limit {
        return Err("XML_DATA_MEMORY_LIMIT: expanded XML exceeds the task budget".into());
    }
    let mut cells = Vec::new();
    cells
        .try_reserve_exact(height * width)
        .map_err(|_| "XML_DATA_MEMORY_LIMIT")?;
    let mut output_bytes = 0usize;
    let mut add = |row: usize, col: usize, text: &str| -> Result<(), String> {
        if text.is_empty() {
            return Ok(());
        }
        output_bytes = output_bytes.saturating_add(text.len().saturating_mul(3));
        if output_bytes > OUTPUT_BYTES {
            return Err("XML_DATA_MEMORY_LIMIT: expanded text exceeds 64 MiB".into());
        }
        cells.push(crate::xml_data_value::cell(row, col, text));
        Ok(())
    };
    for (col, label) in columns.labels.iter().enumerate() {
        add(0, col, label)?;
    }
    for (row, values) in rows.iter().enumerate() {
        for (&column, &value) in values {
            add(row + 1, column, value)?;
        }
    }
    let payload = WorkbookPayload {
        external_links: None,
        active_sheet: Some(0),
        sheets: vec![SheetPayload {
            name: "Sheet1".into(),
            is_worksheet: true,
            visible: "visible".into(),
            cells,
            dimensions: Some(DimensionPayload {
                first_row: 0,
                first_col: 0,
                last_row: height.saturating_sub(1) as u32,
                last_col: width.saturating_sub(1) as u16,
            }),
            row_count: Some(height as u32),
            column_count: Some(width as u32),
            axis_unit: "cssPixel".into(),
            source_axis_dimensions: json!({"xmlData":{"version":1,"source":text,"rows":height,"columns":width}}),
            style_fidelity: "notApplicable".into(),
            gridlines: Some(true),
            show_headers: Some(true),
            ..Default::default()
        }],
        ..Default::default()
    };
    let mut diagnostics = ParserDiagnostics::spreadsheet(&payload, Vec::new());
    diagnostics.capabilities = vec!["typedCells".into(), "xmlData".into()];
    Ok(ParseEnvelope {
        native_signatures: None,
        schema_version: SCHEMA_VERSION,
        parser_version: env!("CARGO_PKG_VERSION").into(),
        format: "xml".into(),
        file_name: file_name.into(),
        size: bytes.len(),
        model: "spreadsheet".into(),
        payload: DocumentModel::Spreadsheet(payload),
        diagnostics,
    })
}

pub(crate) fn parse(bytes: &[u8], file_name: &str) -> Result<ParseEnvelope, ParseFailure> {
    parse_with_budget(bytes, file_name, 768 * 1024 * 1024, 256 * 1024 * 1024)
}

pub(crate) fn parse_with_budget(
    bytes: &[u8],
    file_name: &str,
    working_limit: usize,
    output_limit: usize,
) -> Result<ParseEnvelope, ParseFailure> {
    parse_data(bytes, file_name, working_limit, output_limit).map_err(ParseFailure::office_file)
}
