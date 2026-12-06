//! Write an independent revision of a table row's native structural marker.

use std::collections::HashMap;
use std::mem;

use serde::Deserialize;
use serde_json::{Value, json};

use super::ExportError;
use super::get;
use super::source_xml;
use super::table_writer;

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
pub(super) struct Revision {
    pub(super) id: String,
    table_id: String,
    row_id: String,
    author: String,
    date: Option<String>,
    source_author_id: Option<String>,
    kind: Kind,
    row: Option<Value>,
    before_row_id: Option<String>,
    header: Option<bool>,
    row_style: Option<Value>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
enum Kind {
    Insertion,
    Deletion,
}

#[derive(Default)]
pub(super) struct Plan {
    rows: HashMap<String, HashMap<String, (u32, Revision)>>,
    deleted: HashMap<String, Vec<String>>,
    original_tables: HashMap<String, Value>,
}

fn invalid() -> ExportError {
    ExportError::invalid("DOCX_TABLE_ROW_REVISION: invalid or missing table row revision owner")
}

#[derive(Default)]
struct ProjectedRows {
    rows: Vec<Value>,
    styles: Vec<Value>,
    headers: usize,
    has_body: bool,
}

impl ProjectedRows {
    fn push(&mut self, row: Value, style: Option<Value>, header: bool) -> Result<(), ExportError> {
        if header && self.has_body {
            return Err(invalid());
        }
        self.has_body |= !header;
        self.headers += usize::from(header);
        self.rows.push(row);
        self.styles.push(style.unwrap_or_else(|| json!({})));
        Ok(())
    }

    fn archived(&mut self, archives: Vec<ArchivedRow>) -> Result<(), ExportError> {
        for ArchivedRow { row, style, header } in archives {
            self.push(row, style, header)?;
        }
        Ok(())
    }
}

struct ArchivedRow {
    row: Value,
    style: Option<Value>,
    header: bool,
}

impl Plan {
    pub(super) fn add(&mut self, id: u32, change: Revision) -> Result<usize, ExportError> {
        if change.table_id.is_empty()
            || change.row_id.is_empty()
            || change.author.len() > 1024
            || change.author.chars().any(char::is_control)
            || change
                .date
                .as_deref()
                .is_some_and(|date| date.len() > 64 || date.chars().any(char::is_control))
            || !super::revision_writer::valid_source_author(change.source_author_id.as_deref())
        {
            return Err(invalid());
        }
        let units = match change.kind {
            Kind::Insertion
                if change.row.is_none()
                    && change.before_row_id.is_none()
                    && change.header.is_none()
                    && change.row_style.is_none() =>
            {
                0
            }
            Kind::Deletion => {
                let row = change.row.as_ref().ok_or_else(invalid)?;
                let cells = get(row, "cells")
                    .as_array()
                    .filter(|cells| !cells.is_empty())
                    .ok_or_else(invalid)?;
                if get(row, "id").as_str() != Some(change.row_id.as_str())
                    || change.header.is_none()
                    || change
                        .before_row_id
                        .as_deref()
                        .is_some_and(|id| id.is_empty() || id == change.row_id)
                    || change
                        .row_style
                        .as_ref()
                        .is_some_and(|style| !style.is_object())
                    || cells
                        .iter()
                        .any(|cell| get(cell, "rowSpan").as_u64().unwrap_or(1) != 1)
                {
                    return Err(invalid());
                }
                self.deleted
                    .entry(change.table_id.clone())
                    .or_default()
                    .push(change.row_id.clone());
                serde_json::to_vec(row)
                    .map_err(|error| ExportError::invalid(error.to_string()))?
                    .len()
                    + change
                        .row_style
                        .as_ref()
                        .map_or(0, |style| style.to_string().len())
            }
            _ => return Err(invalid()),
        };
        let rows = self.rows.entry(change.table_id.clone()).or_default();
        if rows.insert(change.row_id.clone(), (id, change)).is_some() {
            return Err(invalid());
        }
        Ok(units)
    }

    pub(super) fn needs_table(&self, id: &str) -> bool {
        self.rows.contains_key(id)
    }

    pub(super) fn is_consumed(&self) -> bool {
        self.rows.is_empty() && self.deleted.is_empty() && self.original_tables.is_empty()
    }

    pub(super) fn take_original_table(&mut self, table_id: &str) -> Option<Value> {
        self.original_tables.remove(table_id)
    }

    fn project(&mut self, table_id: &str, table: &mut Value) -> Result<(), ExportError> {
        let Some(ids) = self.deleted.remove(table_id) else {
            return Ok(());
        };
        self.original_tables.insert(
            table_id.into(),
            table_writer::revision_source_data(table, table_id)?,
        );
        let planned = self.rows.get_mut(table_id).ok_or_else(invalid)?;
        let header = get(table, "headerRowCount").as_u64().unwrap_or(0) as usize;
        let source = table
            .get_mut("rows")
            .and_then(Value::as_array_mut)
            .filter(|rows| !rows.is_empty())
            .map(mem::take)
            .ok_or_else(invalid)?;
        let mut styles = table
            .get_mut("rowStyles")
            .and_then(Value::as_array_mut)
            .map(mem::take)
            .unwrap_or_default()
            .into_iter();
        let mut before: HashMap<Option<String>, Vec<ArchivedRow>> = HashMap::new();
        for id in &ids {
            let (_, change) = planned.get_mut(id).ok_or_else(invalid)?;
            before
                .entry(change.before_row_id.take())
                .or_default()
                .push(ArchivedRow {
                    row: change.row.take().ok_or_else(invalid)?,
                    style: change.row_style.take(),
                    header: change.header == Some(true),
                });
        }
        let mut output = ProjectedRows::default();
        for (index, row) in source.into_iter().enumerate() {
            if let Some(id) = get(&row, "id").as_str() {
                if let Some(archives) = before.remove(&Some(id.to_owned())) {
                    output.archived(archives)?;
                }
            }
            output.push(row, styles.next(), index < header)?;
        }
        if let Some(archives) = before.remove(&None) {
            output.archived(archives)?;
        }
        if !before.is_empty() {
            return Err(invalid());
        }
        let projected = table.as_object_mut().ok_or_else(invalid)?;
        projected.insert("rows".into(), Value::Array(output.rows));
        projected.insert("rowStyles".into(), Value::Array(output.styles));
        projected.insert("headerRowCount".into(), json!(output.headers));
        Ok(())
    }

    /// Expand before the writer builds positional field, style and control
    /// plans. Live paragraph objects stay in the one projected block tree.
    pub(super) fn expand(&mut self, model: &mut Value) -> Result<(), ExportError> {
        if self.deleted.is_empty() {
            return Ok(());
        }
        if let Some(blocks) = model.get_mut("blocks").and_then(Value::as_array_mut) {
            self.expand_blocks(blocks, 0)?;
        }
        if let Some(sections) = model
            .get_mut("sectionHeaderFooters")
            .and_then(Value::as_object_mut)
        {
            for section in sections.values_mut() {
                if let Some(stories) = section
                    .get_mut("storyContent")
                    .and_then(Value::as_object_mut)
                {
                    for story in stories.values_mut() {
                        if let Some(blocks) = story.get_mut("blocks").and_then(Value::as_array_mut)
                        {
                            self.expand_blocks(blocks, 0)?;
                        }
                    }
                }
            }
        }
        if !self.deleted.is_empty() {
            return Err(invalid());
        }
        Ok(())
    }

    fn expand_blocks(&mut self, blocks: &mut [Value], depth: usize) -> Result<(), ExportError> {
        if depth >= 64 {
            return Err(invalid());
        }
        for block in blocks {
            if get(block, "type").as_str() == Some("table") {
                let id = get(block, "id").as_str().ok_or_else(invalid)?.to_owned();
                let table = block
                    .get_mut("metadata")
                    .and_then(|meta| meta.get_mut("table"))
                    .ok_or_else(invalid)?;
                self.project(&id, table)?;
                for row in table
                    .get_mut("rows")
                    .and_then(Value::as_array_mut)
                    .into_iter()
                    .flatten()
                {
                    for cell in row
                        .get_mut("cells")
                        .and_then(Value::as_array_mut)
                        .into_iter()
                        .flatten()
                    {
                        if let Some(content) = cell.get_mut("blocks").and_then(Value::as_array_mut)
                        {
                            self.expand_blocks(content, depth + 1)?;
                        }
                        if let Some(continuations) = cell
                            .get_mut("style")
                            .and_then(|style| style.get_mut("nativeContinuationContent"))
                            .and_then(Value::as_object_mut)
                        {
                            for continuation in continuations.values_mut() {
                                if let Some(content) =
                                    continuation.get_mut("blocks").and_then(Value::as_array_mut)
                                {
                                    self.expand_blocks(content, depth + 1)?;
                                }
                            }
                        }
                    }
                }
            } else if let Some(children) = block.get_mut("children").and_then(Value::as_array_mut) {
                self.expand_blocks(children, depth + 1)?;
            }
        }
        Ok(())
    }

    pub(super) fn properties(
        &mut self,
        table: &str,
        row: &str,
        properties: String,
    ) -> Result<String, ExportError> {
        let Some(rows) = self.rows.get_mut(table) else {
            return Ok(properties);
        };
        let Some((id, change)) = rows.remove(row) else {
            return Ok(properties);
        };
        if rows.is_empty() {
            self.rows.remove(table);
        }
        let xml = format!("<w:tr {}>{properties}</w:tr>", super::CONTENT_NAMESPACES);
        let mut root = source_xml::parse_xml(&xml, false).map_err(ExportError::invalid)?;
        let Some(source_xml::Content::Element(properties)) = root.content.first_mut() else {
            return Err(invalid());
        };
        if !properties.is_word("trPr")
            || ["ins", "del", "trPrChange"]
                .iter()
                .any(|name| properties.child(name).is_some())
        {
            return Err(invalid());
        }
        // ONLYOFFICE x2t 17bd0351, Logic/TableProperty.cpp, CTrPr.
        let mut marker = source_xml::Element::word(match change.kind {
            Kind::Insertion => "ins",
            Kind::Deletion => "del",
        });
        marker.set_word_attribute("id", id.to_string());
        marker.set_word_attribute("author", change.author);
        if let Some(date) = change.date.filter(|date| !date.is_empty()) {
            marker.set_word_attribute("date", date);
        }
        if let Some(value) = change.source_author_id {
            marker.attributes.push(source_xml::Attribute {
                name: "oouserid".into(),
                namespace: String::new(),
                local: "oouserid".into(),
                value,
            });
        }
        properties
            .content
            .push(source_xml::Content::Element(marker));
        Ok(properties.render(None))
    }
}
