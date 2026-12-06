//! Own a bounded Office projection before the ordinary dependency planners run.
//! Source entries keep container properties only; author text is exclusively in
//! the native paragraphs/tables/images rendered from this projected tree.
use std::collections::{HashMap, HashSet};

use serde_json::{Map, Value, json};

use super::get;
use crate::ExportError;

#[path = "docx_structure_code.rs"]
mod code;
#[path = "docx_structure_layout.rs"]
mod layout;
#[path = "docx_structure_locks.rs"]
mod locks;

const TAG: &str = "office-structure:v1:";
const MAX_BLOCKS: usize = 100_000;
const MAX_PROPERTY_BYTES: usize = 8 * 1024 * 1024;

fn error(message: &str) -> ExportError {
    ExportError::invalid(format!("DOCX_STRUCTURE_INVALID: {message}"))
}
fn array_mut<'a>(value: &'a mut Value, key: &str) -> Result<&'a mut Vec<Value>, ExportError> {
    value
        .get_mut(key)
        .and_then(Value::as_array_mut)
        .ok_or_else(|| error(&format!("{key} must be an array")))
}

fn structured(block: &Value) -> bool {
    matches!(
        get(block, "type").as_str(),
        Some("columns" | "callout" | "code")
    ) || get(block, "type").as_str() == Some("quote") && block.get("children").is_some()
}

fn plain(id: String) -> Value {
    json!({"id":id,"type":"paragraph","level":0,"runs":[],"style":{},"metadata":{}})
}

#[derive(Default)]
struct Planner {
    ids: HashSet<String>,
    controls: HashSet<String>,
    next: usize,
    count: usize,
    property_bytes: usize,
    boundaries: Vec<Value>,
    synthetic_paragraphs: HashSet<String>,
    table_host_widths: HashMap<String, i64>,
    code_metrics: code::Metrics,
    warnings: Vec<crate::ExportWarning>,
}

#[derive(Clone)]
struct CodeContext {
    config: Value,
    family: Option<String>,
    force_family: bool,
}

impl Planner {
    fn generated_id(&mut self, label: &str) -> String {
        loop {
            self.next += 1;
            let id = format!("office-structure:{label}:{}", self.next);
            if !self.controls.contains(&id) && self.ids.insert(id.clone()) {
                return id;
            }
        }
    }

    fn synthetic_id(&mut self, label: &str) -> String {
        let id = self.generated_id(label);
        self.synthetic_paragraphs.insert(id.clone());
        id
    }

    fn index(&mut self, value: &Value, depth: usize) -> Result<(), ExportError> {
        if depth > 64 {
            return Err(error("block nesting exceeds 64"));
        }
        if let Some(values) = value.as_array() {
            for value in values {
                self.index(value, depth)?;
            }
            return Ok(());
        }
        if !value.is_object() {
            return Err(error("a document block must be an object"));
        }
        self.count += 1;
        if self.count > MAX_BLOCKS {
            return Err(error("more than 100,000 physical author blocks"));
        }
        let id = get(value, "id")
            .as_str()
            .filter(|id| !id.trim().is_empty() && id.len() <= 4096)
            .ok_or_else(|| error("all physical blocks need valid IDs"))?;
        if !self.ids.insert(id.to_owned()) {
            return Err(error("block identities have multiple owners"));
        }
        if structured(value) {
            if !get(value, "runs").as_array().is_some_and(Vec::is_empty) {
                return Err(error(
                    "a structure container must not also own paragraph runs",
                ));
            }
            if get(value, "type").as_str() == Some("columns") {
                let columns = get(get(value, "columns"), "columns")
                    .as_array()
                    .ok_or_else(|| error("column contents are missing"))?;
                let mut column_ids = HashSet::new();
                for column in columns {
                    let id = get(column, "id")
                        .as_str()
                        .filter(|id| !id.trim().is_empty() && id.len() <= 4096)
                        .ok_or_else(|| error("a column needs an ID"))?;
                    if !column_ids.insert(id) {
                        return Err(error("column identities repeat inside a group"));
                    }
                    self.index(get(column, "blocks"), depth + 1)?;
                }
            } else {
                self.index(get(value, "children"), depth + 1)?;
            }
        } else if get(value, "type").as_str() == Some("table") {
            for group in super::table_writer::content_groups(get(get(value, "metadata"), "table"))?
            {
                for block in group.blocks {
                    self.index(block, depth + 1)?;
                }
            }
        } else if value.get("children").is_some() || value.get("columns").is_some() {
            return Err(error("unsupported container cannot hide child content"));
        }
        Ok(())
    }

    fn project_blocks(
        &mut self,
        blocks: &mut [Value],
        available: f64,
        depth: usize,
        inherited_code: Option<&CodeContext>,
    ) -> Result<(), ExportError> {
        if depth > 64 {
            return Err(error("projected native nesting exceeds 64"));
        }
        for block in blocks {
            if structured(block) {
                *block = self.project(std::mem::take(block), available, depth, inherited_code)?;
            } else if get(block, "type").as_str() == Some("table") {
                if let Some(id) = get(block, "id").as_str() {
                    self.table_host_widths
                        .insert(id.to_owned(), (available * 15.0).round() as i64);
                }
                let table = block
                    .get_mut("metadata")
                    .and_then(|metadata| metadata.get_mut("table"))
                    .ok_or_else(|| error("table contents are missing"))?;
                self.project_table(table, available, depth, inherited_code)?;
            } else if let Some(code) = inherited_code {
                code::project(
                    std::slice::from_mut(block),
                    &code.config,
                    code.family.as_deref(),
                    code.force_family,
                    &mut self.code_metrics,
                    &mut self.warnings,
                    depth > 0,
                )?;
            } else if get(get(block, "metadata"), "codeBlock")
                .get("source")
                .is_some()
            {
                let legacy = get(get(block, "metadata"), "codeBlock");
                let config = json!({"tabSize":get(legacy,"tabSize").as_u64().unwrap_or(4),"wrap":get(legacy,"wrap").as_bool().unwrap_or(true)});
                code::project(
                    std::slice::from_mut(block),
                    &config,
                    None,
                    false,
                    &mut self.code_metrics,
                    &mut self.warnings,
                    depth > 0,
                )?;
            }
        }
        Ok(())
    }

    fn project_table(
        &mut self,
        table: &mut Value,
        available: f64,
        depth: usize,
        inherited_code: Option<&CodeContext>,
    ) -> Result<(), ExportError> {
        let cells = super::table_writer::projection_cells(table, available)?;
        for address in cells {
            let cell = &mut table["rows"][address.row]["cells"][address.cell];
            let inner = address.inner_width;
            if cell.get("blocks").is_some() {
                self.project_blocks(array_mut(cell, "blocks")?, inner, depth + 1, inherited_code)?;
            }
            if let Some(continuations) = cell
                .get_mut("style")
                .and_then(|style| style.get_mut("nativeContinuationContent"))
                .and_then(Value::as_object_mut)
            {
                for content in continuations.values_mut() {
                    self.project_blocks(
                        array_mut(content, "blocks")?,
                        inner,
                        depth + 1,
                        inherited_code,
                    )?;
                }
            }
        }
        Ok(())
    }

    fn project(
        &mut self,
        mut block: Value,
        available: f64,
        depth: usize,
        inherited_code: Option<&CodeContext>,
    ) -> Result<Value, ExportError> {
        let kind = get(&block, "type").as_str().unwrap_or_default().to_owned();
        let id = get(&block, "id")
            .as_str()
            .ok_or_else(|| error("container ID is missing"))?
            .to_owned();
        let code_context = if kind == "code" {
            let metadata = get(&block, "metadata");
            let native = get(metadata, "officeStructureNative");
            let family = get(metadata, "documentCodeFontFamily");
            let baseline = get(
                get(get(native, "author"), "metadata"),
                "documentCodeFontFamily",
            );
            Some(CodeContext {
                config: get(&block, "code").clone(),
                family: family.as_str().map(str::to_owned),
                force_family: get(native, "version").as_u64() == Some(1) && family != baseline,
            })
        } else {
            inherited_code.cloned()
        };
        self.table_host_widths
            .insert(id.clone(), (available * 15.0).round() as i64);
        let mut groups = if kind == "columns" {
            array_mut(
                block
                    .get_mut("columns")
                    .ok_or_else(|| error("column configuration is missing"))?,
                "columns",
            )?
            .iter_mut()
            .map(|column| array_mut(column, "blocks").map(std::mem::take))
            .collect::<Result<Vec<_>, _>>()?
        } else {
            vec![std::mem::take(array_mut(&mut block, "children")?)]
        };
        // These are real, editable empty native paragraphs, owned by the
        // container. They are not fallback copies of authored source text.
        for group in &mut groups {
            if !has_text_anchor(group)? {
                group.push(plain(self.synthetic_id("empty")));
            }
        }
        if kind == "callout" && get(get(&block, "callout"), "showIcon").as_bool() == Some(true) {
            let icon = get(get(&block, "callout"), "icon")
                .as_str()
                .filter(|icon| icon.len() <= 256)
                .ok_or_else(|| error("callout icon is invalid"))?;
            let size = layout::number(get(&block, "callout"), "iconSize", 18.0, 0.0, 4096.0)?;
            groups.insert(0,vec![json!({"id":self.synthetic_id("icon"),"type":"paragraph","runs":[{"text":icon,"fontSize":size}],"style":{"spaceBefore":0,"spaceAfter":0},"metadata":{}})]);
        }
        if kind == "code" {
            if get(get(&block, "code"), "showLineNumbers").as_bool() == Some(true) {
                let numbers=(0..groups[0].len()).map(|index|json!({"id":self.synthetic_id("line"),"type":"paragraph","runs":[{"text":(index+1).to_string(),"fontFamily":"Consolas","color":"#7b8492"}],"style":{"align":"right","spaceBefore":0,"spaceAfter":0},"metadata":{}})).collect();
                groups.insert(0, numbers);
            }
        }
        let fresh = layout::table(
            &block,
            available,
            &groups.iter().map(Vec::len).collect::<Vec<_>>(),
        )?;
        let native = get(get(&block, "metadata"), "officeStructureNative");
        let author = author(&block)?;
        let mut table = if get(native, "version").as_u64() == Some(1) {
            let baseline = get(native, "author");
            let host_changed = get(native, "hostWidth")
                .as_f64()
                .is_some_and(|width| (width - available).abs() > 1.0 / 30.0);
            let changed = host_changed
                || match kind.as_str() {
                    "columns" => get(&author, "columns") != get(baseline, "columns"),
                    "callout" => get(&author, "callout") != get(baseline, "callout"),
                    "code" => {
                        get(get(&author, "code"), "showLineNumbers")
                            != get(get(baseline, "code"), "showLineNumbers")
                            || get(get(&author, "code"), "wrap")
                                != get(get(baseline, "code"), "wrap")
                    }
                    _ => {
                        get(get(&author, "metadata"), "quoteStyle")
                            != get(get(baseline, "metadata"), "quoteStyle")
                    }
                };
            if changed {
                merge_native_layout(get(native, "table"), &fresh, &kind)?
            } else {
                get(native, "table").clone()
            }
        } else {
            fresh.clone()
        };
        if !table.is_object() {
            return Err(error("retained native layout table is invalid"));
        }
        let slots = layout::content_slots(&table, &kind, groups.len())?;
        for row in array_mut(&mut table, "rows")? {
            if get(row, "id").as_str().is_none() {
                row["id"] = json!(self.generated_id("row"));
            }
            for cell in array_mut(row, "cells")? {
                if get(cell, "id").as_str().is_none() {
                    cell["id"] = json!(self.generated_id("cell"));
                }
            }
        }
        let dimensions = super::table_writer::projection_cells(&table, available)?;
        for (group, ((row, cell), mut contents)) in slots.into_iter().zip(groups).enumerate() {
            let inner = dimensions
                .iter()
                .find(|address| address.row == row && address.cell == cell)
                .map(|address| address.inner_width)
                .ok_or_else(|| error("native content slot has no actual grid geometry"))?;
            let decoration = group == 0
                && (kind == "code"
                    && get(get(&block, "code"), "showLineNumbers").as_bool() == Some(true)
                    || kind == "callout"
                        && get(get(&block, "callout"), "showIcon").as_bool() == Some(true));
            self.project_blocks(
                &mut contents,
                inner,
                depth + 1,
                if decoration {
                    None
                } else {
                    code_context.as_ref()
                },
            )?;
            table["rows"][row]["cells"][cell]["blocks"] = json!(contents);
        }
        let control_id = get(
            get(get(&block, "metadata"), "officeStructureBoundary"),
            "id",
        )
        .as_str()
        .filter(|id| !self.controls.contains(*id))
        .map(str::to_owned)
        .unwrap_or_else(|| self.generated_id("boundary"));
        if !self.controls.insert(control_id.clone()) {
            return Err(error(
                "internal SDT identity collides with an authored content control",
            ));
        }
        let mut boundary = get(get(&block, "metadata"), "officeStructureBoundary")
            .as_object()
            .cloned()
            .unwrap_or_default();
        for key in [
            "blockId",
            "blockRange",
            "tableRowRange",
            "parentId",
            "value",
            "startOffset",
            "endOffset",
            "startNoteReferenceCount",
            "endNoteReferenceCount",
        ] {
            boundary.remove(key);
        }
        let first =
            first_paragraph(&table).ok_or_else(|| error("container has no native text anchor"))?;
        boundary.insert("id".into(), json!(control_id));
        boundary.insert("type".into(), json!("richText"));
        boundary.insert("placement".into(), json!("block"));
        boundary.insert("tag".into(), json!(format!("{TAG}{kind}")));
        boundary.insert("blockId".into(), json!(get(first, "id")));
        boundary.insert("blockRange".into(), json!({"blockIds":[id]}));
        boundary.insert("startOffset".into(), json!(0));
        boundary.insert(
            "endOffset".into(),
            json!(
                get(first, "runs")
                    .as_array()
                    .into_iter()
                    .flatten()
                    .filter_map(|run| get(run, "text").as_str())
                    .map(|text| text.encode_utf16().count())
                    .sum::<usize>()
            ),
        );
        let mut metadata = boundary
            .get("metadata")
            .and_then(Value::as_object)
            .cloned()
            .unwrap_or_default();
        metadata.insert("officeStructure".into(),json!({"version":1,"kind":kind,"block":author,"presentation":layout::presentation(&table,available)}));
        boundary.insert("metadata".into(), Value::Object(metadata));
        self.property_bytes = self
            .property_bytes
            .checked_add(
                serde_json::to_vec(&boundary)
                    .map_err(|error| ExportError::invalid(error.to_string()))?
                    .len(),
            )
            .filter(|bytes| *bytes <= MAX_PROPERTY_BYTES)
            .ok_or_else(|| error("container property sources exceed 8 MiB"))?;
        self.boundaries.push(Value::Object(boundary));
        Ok(
            json!({"id":id,"type":"table","level":0,"runs":[],"style":{},"metadata":{"table":table}}),
        )
    }
}

// Managed layout changes replace their geometry while retaining the source
// property capsules that the ordinary native table adapter merges losslessly.
fn merge_native_layout(native: &Value, fresh: &Value, kind: &str) -> Result<Value, ExportError> {
    fn properties(native: &Value, fresh: &Value) -> Value {
        let mut result = native.as_object().cloned().unwrap_or_default();
        if let Some(properties) = fresh.as_object() {
            result.extend(properties.clone());
        }
        Value::Object(result)
    }
    let mut table = properties(native, fresh);
    table["style"] = properties(get(native, "style"), get(fresh, "style"));
    let old_rows = get(native, "rows")
        .as_array()
        .map_or(&[][..], Vec::as_slice);
    let old = old_rows
        .iter()
        .flat_map(|row| get(row, "cells").as_array().into_iter().flatten())
        .collect::<Vec<_>>();
    let fresh_rows = get(fresh, "rows")
        .as_array()
        .ok_or_else(|| error("new native layout rows are missing"))?;
    let count = fresh_rows
        .iter()
        .map(|row| get(row, "cells").as_array().map_or(0, Vec::len))
        .sum::<usize>();
    let mut output = Vec::new();
    let mut index = 0;
    for (row_index, fresh_row) in fresh_rows.iter().enumerate() {
        let before = old_rows
            .get(row_index)
            .or_else(|| old_rows.first())
            .unwrap_or(&Value::Null);
        let mut row = properties(before, fresh_row);
        row["style"] = properties(get(before, "style"), get(fresh_row, "style"));
        if row_index >= old_rows.len() {
            if let Some(row) = row.as_object_mut() {
                row.remove("id");
            }
        }
        let mut cells = Vec::new();
        for cell in get(fresh_row, "cells")
            .as_array()
            .ok_or_else(|| error("new native layout cells are missing"))?
        {
            let before = if kind == "columns" {
                old.get(index).copied()
            } else if index + 1 == count {
                old.last().copied()
            } else if old.len() == count {
                old.get(index).copied()
            } else {
                None
            };
            let mut merged = before.map_or_else(|| cell.clone(), |before| properties(before, cell));
            if let Some(before) = before {
                merged["style"] = properties(get(before, "style"), get(cell, "style"));
            }
            cells.push(merged);
            index += 1;
        }
        row["cells"] = json!(cells);
        output.push(row);
    }
    table["rows"] = json!(output);
    Ok(table)
}

fn first_paragraph(table: &Value) -> Option<&Value> {
    for group in super::table_writer::content_groups(table).ok()? {
        for block in group.blocks {
            if get(block, "type").as_str() == Some("table") {
                if let Some(first) = first_paragraph(get(get(block, "metadata"), "table")) {
                    return Some(first);
                }
            } else if matches!(
                get(block, "type").as_str(),
                Some("paragraph" | "heading" | "bullet" | "numbered" | "checklist" | "quote")
            ) {
                return Some(block);
            }
        }
    }
    None
}

/// Resolve an author container/column cursor against this export's actual
/// native projection. Generated row and empty-paragraph IDs stay Rust-owned.
pub(super) fn watermark_row_source<'a>(
    model: &Value,
    table: &'a Value,
    id: &str,
    kind: &str,
    row: usize,
    column_id: Option<&str>,
) -> Result<(&'a Value, &'a Value), ExportError> {
    let boundaries = get(model, "contentControls")
        .as_array()
        .map_or(&[][..], Vec::as_slice);
    let mut matches = boundaries.iter().filter(|control| {
        let source = get(get(control, "metadata"), "officeStructure");
        get(source, "version").as_u64() == Some(1)
            && get(source, "kind").as_str() == Some(kind)
            && get(get(source, "block"), "id").as_str() == Some(id)
            && get(get(control, "blockRange"), "blockIds")
                .as_array()
                .is_some_and(|ids| ids.len() == 1 && ids[0].as_str() == Some(id))
    });
    let control = matches
        .next()
        .ok_or_else(|| error("watermark container source is missing"))?;
    if matches.next().is_some() {
        return Err(error(
            "watermark container source has multiple native owners",
        ));
    }
    let source = get(get(control, "metadata"), "officeStructure");
    let stacked = get(get(source, "presentation"), "mode").as_str() == Some("stacked");
    if kind == "columns" {
        if let Some(column_id) = column_id {
            if !stacked
                || get(get(get(source, "block"), "columns"), "columns")
                    .as_array()
                    .and_then(|columns| columns.get(row))
                    .and_then(|column| get(column, "id").as_str())
                    != Some(column_id)
            {
                return Err(error("watermark row does not belong to its author column"));
            }
        } else if stacked || row != 0 {
            return Err(error("watermark horizontal column row is invalid"));
        }
    } else if !["quote", "callout", "code"].contains(&kind) || row != 0 || column_id.is_some() {
        return Err(error("watermark decorated row is invalid"));
    }
    let native_row = get(table, "rows")
        .as_array()
        .and_then(|rows| rows.get(row))
        .ok_or_else(|| error("watermark native structure row disappeared"))?;
    for cell in get(native_row, "cells").as_array().into_iter().flatten() {
        for block in super::cell_blocks(cell) {
            let paragraph = if get(block, "type").as_str() == Some("table") {
                first_paragraph(get(get(block, "metadata"), "table"))
            } else if matches!(
                get(block, "type").as_str(),
                Some("paragraph" | "heading" | "bullet" | "numbered" | "checklist" | "quote")
            ) {
                Some(block)
            } else {
                None
            };
            if let Some(paragraph) = paragraph {
                return Ok((native_row, paragraph));
            }
        }
    }
    Err(error(
        "watermark structure has no actual native input paragraph",
    ))
}

fn has_text_anchor(blocks: &[Value]) -> Result<bool, ExportError> {
    for block in blocks {
        if structured(block) {
            if get(block, "type").as_str() == Some("columns") {
                for column in get(get(block, "columns"), "columns")
                    .as_array()
                    .into_iter()
                    .flatten()
                {
                    if has_text_anchor(
                        get(column, "blocks")
                            .as_array()
                            .map_or(&[][..], Vec::as_slice),
                    )? {
                        return Ok(true);
                    }
                }
            } else if has_text_anchor(
                get(block, "children")
                    .as_array()
                    .map_or(&[][..], Vec::as_slice),
            )? {
                return Ok(true);
            }
        } else if get(block, "type").as_str() == Some("table") {
            for group in super::table_writer::content_groups(get(get(block, "metadata"), "table"))?
            {
                if has_text_anchor(group.blocks)? {
                    return Ok(true);
                }
            }
        } else if matches!(
            get(block, "type").as_str(),
            Some("paragraph" | "heading" | "bullet" | "numbered" | "checklist" | "quote")
        ) {
            return Ok(true);
        }
    }
    Ok(false)
}

fn author(block: &Value) -> Result<Value, ExportError> {
    let source = block
        .as_object()
        .ok_or_else(|| error("container properties must be an object"))?;
    let mut result = Map::new();
    for (key, value) in source {
        if matches!(key.as_str(), "children" | "runs") {
            continue;
        }
        if key == "columns" {
            let mut config = Map::new();
            for (key, value) in value
                .as_object()
                .ok_or_else(|| error("column configuration must be an object"))?
            {
                let value = if key == "columns" {
                    Value::Array(
                        value
                            .as_array()
                            .ok_or_else(|| error("columns must be an array"))?
                            .iter()
                            .map(|column| {
                                Ok(Value::Object(
                                    column
                                        .as_object()
                                        .ok_or_else(|| error("column properties are invalid"))?
                                        .iter()
                                        .filter(|(key, _)| key.as_str() != "blocks")
                                        .map(|(key, value)| (key.clone(), value.clone()))
                                        .collect(),
                                ))
                            })
                            .collect::<Result<Vec<_>, ExportError>>()?,
                    )
                } else {
                    value.clone()
                };
                config.insert(key.clone(), value);
            }
            result.insert(key.clone(), Value::Object(config));
        } else if key == "metadata" {
            let metadata = value
                .as_object()
                .ok_or_else(|| error("container metadata must be an object"))?
                .iter()
                .filter(|(key, _)| {
                    !matches!(
                        key.as_str(),
                        "officeStructureBoundary" | "officeStructureNative"
                    )
                })
                .map(|(key, value)| (key.clone(), value.clone()))
                .collect();
            result.insert(key.clone(), Value::Object(metadata));
        } else {
            result.insert(key.clone(), value.clone());
        }
    }
    Ok(Value::Object(result))
}

struct ContentRoot {
    path: Vec<String>,
    aliases: Vec<Vec<String>>,
    page_fields: bool,
    available: f64,
}

fn content_at<'a>(model: &'a Value, path: &[String]) -> Result<&'a Value, ExportError> {
    let mut value = model;
    for key in path {
        value = if value.is_array() {
            value.get(
                key.parse::<usize>()
                    .map_err(|_| error("invalid stored content address"))?,
            )
        } else {
            value.get(key)
        }
        .ok_or_else(|| error("stored content address is missing"))?;
    }
    Ok(value)
}

fn content_at_mut<'a>(model: &'a mut Value, path: &[String]) -> Result<&'a mut Value, ExportError> {
    let mut value = model;
    for key in path {
        value = if value.is_array() {
            value.get_mut(
                key.parse::<usize>()
                    .map_err(|_| error("invalid stored content address"))?,
            )
        } else {
            value.get_mut(key)
        }
        .ok_or_else(|| error("stored content address is missing"))?;
    }
    Ok(value)
}

fn content_roots(
    model: &Value,
    geometry: &super::section_geometry::Plan,
) -> Result<Vec<ContentRoot>, ExportError> {
    let mut roots = Vec::new();
    let mut sections = vec!["first"];
    sections.extend(
        get(model, "blocks")
            .as_array()
            .into_iter()
            .flatten()
            .filter(|block| get(block, "type").as_str() == Some("sectionBreak"))
            .filter_map(|block| get(block, "id").as_str()),
    );
    for (index, id) in sections.into_iter().enumerate() {
        let section = get(get(model, "sectionHeaderFooters"), id);
        let linked = index > 0
            && (section.is_null() || get(section, "linkToPrevious").as_bool() == Some(true));
        for key in [
            "header",
            "footer",
            "firstPageHeader",
            "firstPageFooter",
            "evenPageHeader",
            "evenPageFooter",
        ] {
            if index > 0
                && get(get(section, "storyLinkToPrevious"), key)
                    .as_bool()
                    .unwrap_or(linked)
            {
                continue;
            }
            if get(section, "storyContent").get(key).is_some() {
                roots.push(ContentRoot {
                    path: vec![
                        "sectionHeaderFooters".into(),
                        id.into(),
                        "storyContent".into(),
                        key.into(),
                    ],
                    aliases: Vec::new(),
                    page_fields: true,
                    available: geometry.story_width(id, key)?,
                });
            }
        }
    }
    for (collection, name, kind) in [
        ("footnotes", "footnote", super::NoteKind::Footnote),
        ("endnotes", "endnote", super::NoteKind::Endnote),
    ] {
        if let Some(notes) = model.get(collection).and_then(Value::as_object) {
            for (id, note) in notes {
                if note.get("content").is_some() {
                    roots.push(ContentRoot {
                        path: vec![collection.into(), id.clone(), "content".into()],
                        aliases: Vec::new(),
                        page_fields: false,
                        available: geometry.note_width(model, kind, id)?,
                    });
                }
            }
        }
        let settings = get(get(model, "noteSettings"), name);
        for (decoration, content) in super::note_writer::decoration_contents(settings, kind)? {
            let mut addresses = Vec::new();
            if settings.get(decoration) == Some(content) {
                addresses.push(vec!["noteSettings".into(), name.into(), decoration.into()]);
            }
            for (index, other) in get(
                get(get(settings, "metadata"), "officeDormantNoteDecorations"),
                "contents",
            )
            .as_array()
            .into_iter()
            .flatten()
            .enumerate()
            {
                if other == content {
                    addresses.push(vec![
                        "noteSettings".into(),
                        name.into(),
                        "metadata".into(),
                        "officeDormantNoteDecorations".into(),
                        "contents".into(),
                        index.to_string(),
                    ]);
                }
            }
            let mut addresses = addresses.into_iter();
            let path = addresses
                .next()
                .ok_or_else(|| error("note decoration has no stored owner"))?;
            roots.push(ContentRoot {
                path,
                aliases: addresses.collect(),
                page_fields: false,
                available: geometry.decoration_width(),
            });
        }
    }
    Ok(roots)
}

/// Consume the parsed input once. All downstream numbering, fields, media,
/// comments and user SDTs see these same actual paragraph allocations/IDs.
#[cfg(test)]
pub(super) fn prepare(mut model: Value) -> Result<Value, ExportError> {
    super::section_geometry::migrate_legacy_section_geometry(&mut model)?;
    let geometry = super::section_geometry::Plan::new(&model)?;
    Ok(prepare_with_geometry(model, &geometry)?.model)
}

pub(super) struct Prepared {
    pub model: Value,
    pub table_host_widths: HashMap<String, i64>,
    pub warnings: Vec<crate::ExportWarning>,
}

pub(super) fn prepare_with_geometry(
    mut model: Value,
    geometry: &super::section_geometry::Plan,
) -> Result<Prepared, ExportError> {
    fn has_structure(blocks: &Value, depth: usize) -> Result<bool, ExportError> {
        fn visit(blocks: &[Value], depth: usize) -> Result<bool, ExportError> {
            if depth > 64 {
                return Err(error("physical nesting exceeds 64"));
            }
            for block in blocks {
                if structured(block) {
                    return Ok(true);
                }
                if get(block, "type").as_str() == Some("table") {
                    for group in
                        super::table_writer::content_groups(get(get(block, "metadata"), "table"))?
                    {
                        if visit(group.blocks, depth + 1)? {
                            return Ok(true);
                        }
                    }
                }
            }
            Ok(false)
        }
        visit(blocks.as_array().map_or(&[][..], Vec::as_slice), depth)
    }
    let roots = content_roots(&model, geometry)?;
    let mut needed = has_structure(get(&model, "blocks"), 0)?;
    for root in &roots {
        needed |= has_structure(get(content_at(&model, &root.path)?, "blocks"), 0)?;
    }
    let mut state = Planner::default();
    state.code_metrics = code::Metrics::read(&model)?;
    if let Some(metadata) = model.get_mut("metadata").and_then(Value::as_object_mut) {
        metadata.remove("officeCodeTabMetrics");
    }
    if let Some(controls) = model.get("contentControls") {
        for control in controls
            .as_array()
            .ok_or_else(|| error("content controls must be an array"))?
        {
            if let Some(id) = get(control, "id").as_str() {
                state.controls.insert(id.into());
            }
        }
    }
    if needed {
        state.index(get(&model, "blocks"), 0)?;
        for root in &roots {
            let content = content_at(&model, &root.path)?;
            if content.get("blocks").is_some() {
                state.index(get(content, "blocks"), 0)?;
            }
        }
    }
    let mut section = "first".to_owned();
    for block in array_mut(&mut model, "blocks")? {
        if get(block, "type").as_str() == Some("sectionBreak") {
            section = get(block, "id")
                .as_str()
                .ok_or_else(|| error("section marker identity is missing"))?
                .to_owned();
            continue;
        }
        state.project_blocks(
            std::slice::from_mut(block),
            geometry.section(&section)?.body_width(),
            0,
            None,
        )?;
    }
    for root in &roots {
        let content = content_at_mut(&mut model, &root.path)?;
        if content.get("blocks").is_some() {
            state.project_blocks(array_mut(content, "blocks")?, root.available, 0, None)?;
            locks::rebase(content, &state.synthetic_paragraphs, root.page_fields)?;
        }
        if !root.aliases.is_empty() {
            let content = content.clone();
            for path in &root.aliases {
                *content_at_mut(&mut model, path)? = content.clone();
            }
        }
    }
    if !state.boundaries.is_empty() {
        if model.get("contentControls").is_none() {
            model["contentControls"] = json!([]);
        }
        let controls = array_mut(&mut model, "contentControls")?;
        let parents = controls
            .iter()
            .filter_map(|control| {
                get(control, "id").as_str().map(|id| {
                    (
                        id.to_owned(),
                        get(control, "parentId").as_str().map(str::to_owned),
                    )
                })
            })
            .collect::<HashMap<_, _>>();
        let mut depths = HashMap::new();
        for id in parents.keys() {
            let mut seen = HashSet::new();
            let mut current = Some(id.as_str());
            let mut depth = 0;
            while let Some(id) = current {
                if !seen.insert(id) || depth > 64 {
                    return Err(error("authored SDT nesting is cyclic or exceeds 64"));
                }
                depth += 1;
                current = parents.get(id).and_then(|parent| parent.as_deref());
            }
            depths.insert(id.clone(), depth);
        }
        for boundary in &mut state.boundaries {
            let id = get(get(boundary, "blockRange"), "blockIds")[0]
                .as_str()
                .unwrap_or_default();
            // A user's existing whole-block SDT remains the outer wrapper. Its
            // locks, alias, tag and raw unknown properties are never replaced.
            let parent = controls
                .iter()
                .filter(|control| {
                    get(get(control, "blockRange"), "blockIds")
                        .as_array()
                        .is_some_and(|ids| ids.iter().any(|value| value.as_str() == Some(id)))
                })
                .max_by_key(|control| {
                    get(control, "id")
                        .as_str()
                        .and_then(|id| depths.get(id))
                        .copied()
                        .unwrap_or(0)
                })
                .and_then(|control| get(control, "id").as_str())
                .map(str::to_owned);
            if let Some(parent) = parent {
                boundary["parentId"] = json!(parent);
            }
        }
        controls.extend(state.boundaries);
    }
    state.code_metrics.finish()?;
    Ok(Prepared {
        model,
        table_host_widths: state.table_host_widths,
        warnings: state.warnings,
    })
}

pub(super) fn paragraph_properties(
    xml: String,
    block: &Value,
    warnings: &mut Vec<crate::ExportWarning>,
) -> Result<String, ExportError> {
    code::properties(xml, block, warnings)
}

#[cfg(test)]
#[path = "docx_structures_tests.rs"]
mod tests;

#[cfg(test)]
#[path = "docx_structure_width_tests.rs"]
mod width_tests;

#[cfg(test)]
#[path = "docx_code_tabs_tests.rs"]
mod code_tabs_tests;

#[cfg(test)]
#[path = "docx_code_decimal_bars_tests.rs"]
mod code_decimal_bars_tests;

#[cfg(test)]
#[path = "docx_code_direction_tests.rs"]
mod code_direction_tests;

#[cfg(test)]
#[path = "docx_code_implicit_decimal_tests.rs"]
mod code_implicit_decimal_tests;
