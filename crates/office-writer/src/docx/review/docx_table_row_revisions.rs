//! Write an independent revision of a table row's native structural marker.

use std::collections::HashMap;
use std::collections::HashSet;
use std::mem;

use serde::Deserialize;
use serde_json::{Value, json};

use super::ExportError;
use super::get;
use super::revision_writer;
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
    continuations: Option<Vec<ArchivedContinuation>>,
    merge_restarts: Option<Vec<String>>,
    #[serde(default)]
    pub(super) children: Vec<revision_writer::Revision>,
    #[serde(default)]
    pub(super) paragraph_formats: Vec<super::paragraph_format_revisions::Revision>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct ArchivedContinuation {
    owner_cell_id: String,
    column: usize,
    col_span: usize,
    content: Option<Value>,
    native_properties: Option<Value>,
    #[serde(default)]
    detached: bool,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
enum Kind {
    Insertion,
    Deletion,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
pub(super) struct WholeDeletion {
    pub(super) id: String,
    kind: Kind,
    block: Value,
    before_block_id: Option<String>,
    after_block_id: Option<String>,
    host: Option<Story>,
    pub(super) rows: Vec<WholeRowMark>,
    #[serde(default)]
    pub(super) changes: Vec<revision_writer::Revision>,
    #[serde(default)]
    pub(super) paragraph_formats: Vec<super::paragraph_format_revisions::Revision>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct Story {
    kind: String,
    section_id: String,
    story: String,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
pub(super) struct WholeRowMark {
    row_id: String,
    author: String,
    date: Option<String>,
    source_author_id: Option<String>,
}

impl WholeDeletion {
    pub(super) fn take_nested(
        &mut self,
        text: &mut Vec<revision_writer::Revision>,
        formats: &mut Vec<super::paragraph_format_revisions::Revision>,
    ) -> Result<(), ExportError> {
        if self.changes.is_empty() && self.paragraph_formats.is_empty() {
            return Ok(());
        }
        let mut blocks = HashMap::new();
        collect_archived_objects(std::slice::from_ref(&self.block), &mut blocks, 0)?;
        if self
            .changes
            .iter()
            .any(|change| {
                !blocks.get(change.block_id.as_str())
                    .is_some_and(|positions| change.excludes_archived_objects(positions))
            })
            || self
                .paragraph_formats
                .iter()
                .any(|change| !blocks.contains_key(change.block_id.as_str()))
        {
            return Err(invalid());
        }
        text.append(&mut self.changes);
        formats.append(&mut self.paragraph_formats);
        Ok(())
    }
}

impl Revision {
    pub(super) fn take_children(
        &mut self,
        text: &mut Vec<revision_writer::Revision>,
        formats: &mut Vec<super::paragraph_format_revisions::Revision>,
    ) -> Result<(), ExportError> {
        if self.children.is_empty() && self.paragraph_formats.is_empty() {
            return Ok(());
        }
        if !matches!(self.kind, Kind::Deletion) {
            return Err(invalid());
        }
        let mut blocks = HashMap::new();
        for cell in get(self.row.as_ref().ok_or_else(invalid)?, "cells")
            .as_array()
            .ok_or_else(invalid)?
        {
            if let Some(content) = get(cell, "blocks").as_array() {
                collect_archived_objects(content, &mut blocks, 0)?;
            }
        }
        for entry in self.continuations.iter().flatten() {
            if let Some(content) = entry
                .content
                .as_ref()
                .and_then(|source| get(source, "blocks").as_array())
            {
                collect_archived_objects(content, &mut blocks, 0)?;
            }
        }
        if self
            .children
            .iter()
            .any(|child| {
                !blocks.get(child.block_id.as_str())
                    .is_some_and(|positions| child.excludes_archived_objects(positions))
            })
            || self
                .paragraph_formats
                .iter()
                .any(|format| !blocks.contains_key(format.block_id.as_str()))
        {
            return Err(invalid());
        }
        text.append(&mut self.children);
        formats.append(&mut self.paragraph_formats);
        Ok(())
    }
}

fn collect_archived_objects<'a>(
    content: &'a [Value],
    ids: &mut HashMap<&'a str, Vec<usize>>,
    depth: usize,
) -> Result<(), ExportError> {
    if depth >= 64 {
        return Err(invalid());
    }
    for block in content {
        if get(block, "type").as_str() == Some("table") {
            let table = get(get(block, "metadata"), "table");
            for group in table_writer::content_groups(table)? {
                collect_archived_objects(group.blocks, ids, depth + 1)?;
            }
        } else if let Some(id) = get(block, "id").as_str() {
            // Hidden rows are restored only after the revision plan is built.
            // Validate ranges against their own retained UTF-16 stream now.
            let mut positions = Vec::new();
            let mut offset = 0;
            for run in get(block, "runs").as_array().into_iter().flatten() {
                let text = get(run, "text").as_str().unwrap_or_default();
                if !get(get(run, "metadata"), "imageAtom").is_null() && text != "\u{fffc}" {
                    return Err(invalid());
                }
                for unit in text.encode_utf16() {
                    if unit == 0xfffc {
                        positions.push(offset);
                    }
                    offset += 1;
                }
            }
            if ids.insert(id, positions).is_some() {
                return Err(invalid());
            }
        }
    }
    Ok(())
}

#[derive(Default)]
pub(super) struct Plan {
    rows: HashMap<String, HashMap<String, (u32, Revision)>>,
    deleted: HashMap<String, Vec<String>>,
    original_tables: HashMap<String, Value>,
    whole: Vec<WholeDeletion>,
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
    continuations: Vec<(usize, ArchivedContinuation)>,
    merge_restarts: HashMap<String, (usize, Value)>,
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
        for ArchivedRow {
            row,
            style,
            header,
            continuations,
            merge_restarts,
        } in archives
        {
            let at = self.rows.len();
            self.continuations
                .extend(continuations.into_iter().map(|entry| (at, entry)));
            let mut row = row;
            let cells = row
                .get_mut("cells")
                .and_then(Value::as_array_mut)
                .ok_or_else(invalid)?;
            for id in merge_restarts {
                let index = cells
                    .iter()
                    .position(|cell| get(cell, "id").as_str() == Some(id.as_str()))
                    .ok_or_else(invalid)?;
                if self
                    .merge_restarts
                    .insert(id, (at, cells.remove(index)))
                    .is_some()
                {
                    return Err(invalid());
                }
            }
            self.push(row, style, header)?;
        }
        Ok(())
    }
}

struct ArchivedRow {
    row: Value,
    style: Option<Value>,
    header: bool,
    continuations: Vec<ArchivedContinuation>,
    merge_restarts: Vec<String>,
}

impl Plan {
    pub(super) fn add_whole(
        &mut self,
        start: u32,
        mut change: WholeDeletion,
    ) -> Result<usize, ExportError> {
        let id = get(&change.block, "id")
            .as_str()
            .filter(|id| !id.is_empty())
            .ok_or_else(invalid)?
            .to_owned();
        let table = get(get(&change.block, "metadata"), "table");
        let rows = get(table, "rows")
            .as_array()
            .filter(|rows| !rows.is_empty() && rows.len() == change.rows.len())
            .ok_or_else(invalid)?;
        if !matches!(change.kind, Kind::Deletion)
            || get(&change.block, "type").as_str() != Some("table")
            || self.rows.contains_key(&id)
            || change
                .before_block_id
                .as_deref()
                .into_iter()
                .chain(change.after_block_id.as_deref())
                .any(|anchor| anchor.is_empty() || anchor == id)
            || change.before_block_id.is_some() && change.before_block_id == change.after_block_id
            || change.host.as_ref().is_some_and(|host| {
                host.kind != "story"
                    || host.section_id.is_empty()
                    || !matches!(
                        host.story.as_str(),
                        "header"
                            | "footer"
                            | "firstPageHeader"
                            | "firstPageFooter"
                            | "evenPageHeader"
                            | "evenPageFooter"
                    )
            })
        {
            return Err(invalid());
        }
        let mut markers = HashMap::new();
        for (index, (row, marker)) in rows.iter().zip(mem::take(&mut change.rows)).enumerate() {
            if get(row, "id").as_str() != Some(marker.row_id.as_str())
                || marker.row_id.is_empty()
                || marker.author.len() > 1024
                || marker.author.chars().any(char::is_control)
                || !revision_writer::valid_source_author(marker.source_author_id.as_deref())
                || marker
                    .date
                    .as_deref()
                    .is_some_and(|date| date.len() > 64 || date.chars().any(char::is_control))
            {
                return Err(invalid());
            }
            let row_id = marker.row_id;
            let revision = Revision {
                id: String::new(),
                table_id: id.clone(),
                row_id: row_id.clone(),
                author: marker.author,
                date: marker.date,
                source_author_id: marker.source_author_id,
                kind: Kind::Deletion,
                row: None,
                before_row_id: None,
                header: None,
                row_style: None,
                continuations: None,
                merge_restarts: None,
                children: Vec::new(),
                paragraph_formats: Vec::new(),
            };
            if markers
                .insert(row_id, (start + index as u32, revision))
                .is_some()
            {
                return Err(invalid());
            }
        }
        let size = change.block.to_string().len();
        self.rows.insert(id, markers);
        self.whole.push(change);
        Ok(size)
    }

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
                    && change.row_style.is_none()
                    && change.merge_restarts.is_none()
                    && change.continuations.is_none() =>
            {
                0
            }
            Kind::Deletion => {
                let row = change.row.as_ref().ok_or_else(invalid)?;
                let cells = get(row, "cells").as_array().ok_or_else(invalid)?;
                let continuations = change.continuations.as_deref().unwrap_or(&[]);
                let restarts = change.merge_restarts.as_deref().unwrap_or(&[]);
                if get(row, "id").as_str() != Some(change.row_id.as_str())
                    || cells.is_empty() && continuations.is_empty()
                    || restarts.len() > 512
                    || continuations.len() > 512
                    || continuations.iter().any(|entry| {
                        entry.owner_cell_id.is_empty()
                            || entry.col_span == 0
                            || entry
                                .column
                                .checked_add(entry.col_span)
                                .is_none_or(|end| end > 512)
                            || entry
                                .native_properties
                                .as_ref()
                                .is_some_and(|properties| !properties.is_object())
                    })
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
                    + continuations
                        .iter()
                        .map(|entry| {
                            entry.owner_cell_id.len()
                                + entry
                                    .content
                                    .as_ref()
                                    .map_or(0, |content| content.to_string().len())
                                + entry
                                    .native_properties
                                    .as_ref()
                                    .map_or(0, |properties| properties.to_string().len())
                        })
                        .sum::<usize>()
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
        self.rows.is_empty()
            && self.deleted.is_empty()
            && self.original_tables.is_empty()
            && self.whole.is_empty()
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
                    continuations: change.continuations.take().unwrap_or_default(),
                    merge_restarts: change.merge_restarts.take().unwrap_or_default(),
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
        if !output.continuations.is_empty() || !output.merge_restarts.is_empty() {
            project_continuations(&mut output, &ids)?;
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
        let mut restored_after = HashMap::<(Option<(String, String)>, String), String>::new();
        for change in mem::take(&mut self.whole) {
            let blocks = if let Some(host) = &change.host {
                model
                    .get_mut("sectionHeaderFooters")
                    .and_then(|sections| sections.get_mut(&host.section_id))
                    .and_then(|section| section.get_mut("storyContent"))
                    .and_then(|stories| stories.get_mut(&host.story))
                    .and_then(|story| story.get_mut("blocks"))
            } else {
                model.get_mut("blocks")
            }
            .and_then(Value::as_array_mut)
            .ok_or_else(invalid)?;
            let id = get(&change.block, "id").as_str().ok_or_else(invalid)?;
            if blocks
                .iter()
                .any(|block| get(block, "id").as_str() == Some(id))
            {
                return Err(invalid());
            }
            let find = |id: &str| {
                blocks
                    .iter()
                    .position(|block| get(block, "id").as_str() == Some(id))
            };
            let before = change.before_block_id.as_deref().and_then(find);
            let location = change.after_block_id.as_ref().map(|after| {
                (
                    change
                        .host
                        .as_ref()
                        .map(|host| (host.section_id.clone(), host.story.clone())),
                    after.clone(),
                )
            });
            let after = location
                .as_ref()
                .and_then(|anchor| restored_after.get(anchor).or(Some(&anchor.1)))
                .and_then(|anchor| find(anchor));
            let at = match (before, after) {
                (Some(before), Some(after)) if before <= after => return Err(invalid()),
                (Some(before), _) => before,
                (None, Some(after)) => after + 1,
                (None, None)
                    if change.before_block_id.is_none() && change.after_block_id.is_none() =>
                {
                    0
                }
                _ => return Err(invalid()),
            };
            if before.is_none()
                && let Some(location) = location
            {
                restored_after.insert(location, id.to_owned());
            }
            blocks.insert(at, change.block);
        }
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

fn project_continuations(
    output: &mut ProjectedRows,
    archived: &[String],
) -> Result<(), ExportError> {
    let archived: HashSet<_> = archived.iter().map(String::as_str).collect();
    let row_ids: Vec<_> = output
        .rows
        .iter()
        .map(|row| {
            get(row, "id")
                .as_str()
                .map(str::to_owned)
                .ok_or_else(invalid)
        })
        .collect::<Result<_, _>>()?;
    let row_positions: HashMap<_, _> = row_ids
        .iter()
        .enumerate()
        .map(|(index, id)| (id.as_str(), index))
        .collect();
    let live: Vec<_> = row_ids
        .iter()
        .enumerate()
        .filter_map(|(index, id)| (!archived.contains(id.as_str())).then_some(index))
        .collect();
    let mut planned: HashMap<String, Vec<(usize, ArchivedContinuation)>> = HashMap::new();
    for (row, entry) in mem::take(&mut output.continuations) {
        planned
            .entry(entry.owner_cell_id.clone())
            .or_default()
            .push((row, entry));
    }
    let mut moved = Vec::new();
    for (old, &at) in live.iter().enumerate() {
        let cells = output.rows[at]
            .get_mut("cells")
            .and_then(Value::as_array_mut)
            .ok_or_else(invalid)?;
        for mut cell in mem::take(cells) {
            let id = get(&cell, "id").as_str().ok_or_else(invalid)?.to_owned();
            let span = get(&cell, "rowSpan")
                .as_u64()
                .and_then(|span| usize::try_from(span).ok())
                .unwrap_or(1);
            let old_end = old
                .checked_add(span)
                .and_then(|index| index.checked_sub(1))
                .filter(|index| *index < live.len())
                .ok_or_else(invalid)?;
            let mut entries = planned.remove(&id).unwrap_or_default();
            let restart = output.merge_restarts.remove(&id);
            let start = entries
                .iter()
                .map(|(row, _)| *row)
                .chain(restart.as_ref().map(|(row, _)| *row))
                .min()
                .unwrap_or(at)
                .min(at);
            let end = entries
                .iter()
                .map(|(index, _)| *index)
                .max()
                .unwrap_or(at)
                .max(live[old_end]);
            if start == at && end - at + 1 == span && entries.is_empty() && restart.is_none() {
                cells.push(cell);
                continue;
            }
            let columns = get(&cell, "colSpan").as_u64().unwrap_or(1);
            let column = get(&cell, "columnIndex").as_u64();
            let covered: HashSet<_> = entries
                .iter()
                .map(|(index, _)| *index)
                .chain(restart.as_ref().map(|(index, _)| *index))
                .collect();
            if covered.len() != entries.len() + usize::from(restart.is_some())
                || restart.as_ref().is_some_and(|(row, value)| {
                    *row != start
                        || *row >= at
                        || get(value, "colSpan").as_u64() != Some(columns)
                        || column != get(value, "columnIndex").as_u64()
                })
                || entries.iter().any(|(row, entry)| {
                    *row == at
                        || entry.col_span as u64 != columns
                        || column.is_some_and(|column| column != entry.column as u64)
                })
                || (start..=end)
                    .any(|row| archived.contains(row_ids[row].as_str()) != covered.contains(&row))
                || end - start + 1 != span + covered.len()
            {
                return Err(invalid());
            }
            let mut native = cell
                .get_mut("style")
                .map(mem::take)
                .unwrap_or_else(|| json!({}));
            let native = native.as_object_mut().ok_or_else(invalid)?;
            let collections = [
                native.remove("nativeContinuationContent"),
                native.remove("nativeContinuations"),
            ];
            if start < at {
                let live_blocks = cell.get_mut("blocks").map(mem::take).ok_or_else(invalid)?;
                let live_properties = native.remove("nativeProperties");
                cell = if let Some((_, original)) = restart {
                    original
                } else {
                    let entry = entries
                        .iter()
                        .position(|(row, _)| *row == start)
                        .ok_or_else(invalid)?;
                    let (_, leading) = entries.remove(entry);
                    cell["columnIndex"] = json!(leading.column);
                    cell["blocks"] = leading
                        .content
                        .and_then(|mut content| content.as_object_mut()?.remove("blocks"))
                        .unwrap_or_else(|| json!([]));
                    let mut style = mem::take(native);
                    if let Some(properties) = leading.native_properties {
                        style.insert("nativeProperties".into(), properties);
                    }
                    cell["style"] = Value::Object(style);
                    cell
                };
                entries.push((at, ArchivedContinuation {
                    owner_cell_id: id.clone(),
                    column: column.unwrap_or_default() as usize,
                    col_span: columns as usize,
                    content: Some(json!({ "version": 1, "ownerCellId": id, "rowId": row_ids[at], "colSpan": columns, "blocks": live_blocks })),
                    native_properties: live_properties,
                    detached: false,
                }));
            } else {
                cell["style"] = Value::Object(mem::take(native));
            }
            cell["rowSpan"] = json!(end - start + 1);
            let style = cell
                .get_mut("style")
                .and_then(Value::as_object_mut)
                .ok_or_else(invalid)?;
            for (key, collection) in ["nativeContinuationContent", "nativeContinuations"]
                .into_iter()
                .zip(collections)
            {
                let mut positioned = serde_json::Map::new();
                if let Some(Value::Object(entries)) = collection {
                    for value in entries.into_values() {
                        let row = get(&value, "rowId")
                            .as_str()
                            .and_then(|id| row_positions.get(id))
                            .copied()
                            .ok_or_else(invalid)?;
                        if row <= start
                            || row > end
                            || positioned
                                .insert((row - start).to_string(), value)
                                .is_some()
                        {
                            return Err(invalid());
                        }
                    }
                }
                for (row, entry) in &entries {
                    let item = if key == "nativeContinuationContent" {
                        entry.content.clone()
                    } else {
                        entry.native_properties.clone().map(|mut properties| {
                            properties["ownerCellId"] = json!(id);
                            properties["rowId"] = json!(row_ids[*row]);
                            properties["colSpan"] = json!(columns);
                            properties
                        })
                    };
                    if let Some(item) = item
                        && (get(&item, "rowId").as_str() != Some(row_ids[*row].as_str())
                            || get(&item, "ownerCellId").as_str() != Some(id.as_str())
                            || get(&item, "colSpan").as_u64() != Some(columns)
                            || positioned.insert((row - start).to_string(), item).is_some())
                    {
                        return Err(invalid());
                    }
                }
                if !positioned.is_empty() {
                    style.insert(key.to_owned(), Value::Object(positioned));
                }
            }
            if start == at {
                cells.push(cell);
            } else {
                moved.push((start, cell));
            }
        }
    }
    for id in planned
        .keys()
        .chain(output.merge_restarts.keys())
        .cloned()
        .collect::<HashSet<_>>()
    {
        let entries = planned.remove(&id).unwrap_or_default();
        let restart = output.merge_restarts.remove(&id);
        moved.push(project_detached_merge(&row_ids, id, restart, entries)?);
    }
    for (row, cell) in moved {
        let cells = output.rows[row]
            .get_mut("cells")
            .and_then(Value::as_array_mut)
            .ok_or_else(invalid)?;
        let column = get(&cell, "columnIndex").as_u64().ok_or_else(invalid)?;
        let at = cells
            .partition_point(|cell| get(cell, "columnIndex").as_u64().unwrap_or_default() < column);
        cells.insert(at, cell);
    }
    Ok(())
}

fn project_detached_merge(
    rows: &[String],
    id: String,
    restart: Option<(usize, Value)>,
    mut entries: Vec<(usize, ArchivedContinuation)>,
) -> Result<(usize, Value), ExportError> {
    if entries.iter().any(|(_, entry)| !entry.detached) {
        return Err(invalid());
    }
    entries.sort_unstable_by_key(|(row, _)| *row);
    let (start, mut cell) = if let Some(restart) = restart {
        restart
    } else {
        let (row, entry) = entries.first_mut().ok_or_else(invalid)?;
        let blocks = if let Some(mut content) = entry.content.take() {
            if get(&content, "rowId").as_str() != Some(rows[*row].as_str())
                || get(&content, "ownerCellId").as_str() != Some(id.as_str())
                || get(&content, "colSpan").as_u64() != Some(entry.col_span as u64)
            {
                return Err(invalid());
            }
            content
                .as_object_mut()
                .and_then(|content| content.remove("blocks"))
                .filter(Value::is_array)
                .ok_or_else(invalid)?
        } else {
            json!([])
        };
        let mut style = json!({});
        if let Some(properties) = entry.native_properties.take() {
            style["nativeProperties"] = properties;
        }
        let cell = json!({"id":id,"columnIndex":entry.column,"colSpan":entry.col_span,"blocks":blocks,"style":style});
        let row = *row;
        entries.remove(0);
        (row, cell)
    };
    let columns = get(&cell, "colSpan").as_u64().ok_or_else(invalid)?;
    let column = get(&cell, "columnIndex").as_u64().ok_or_else(invalid)?;
    cell["rowSpan"] = json!(entries.len() + 1);
    let style = cell
        .get_mut("style")
        .and_then(Value::as_object_mut)
        .ok_or_else(invalid)?;
    let mut blocks = serde_json::Map::new();
    let mut properties = serde_json::Map::new();
    for (offset, (row, entry)) in entries.into_iter().enumerate() {
        let offset = offset + 1;
        if row != start + offset
            || entry.column as u64 != column
            || entry.col_span as u64 != columns
        {
            return Err(invalid());
        }
        if let Some(content) = entry.content {
            if get(&content, "rowId").as_str() != Some(rows[row].as_str())
                || get(&content, "ownerCellId").as_str() != Some(id.as_str())
                || get(&content, "colSpan").as_u64() != Some(columns)
            {
                return Err(invalid());
            }
            blocks.insert(offset.to_string(), content);
        }
        if let Some(mut native) = entry.native_properties {
            native["ownerCellId"] = json!(id);
            native["rowId"] = json!(rows[row]);
            native["colSpan"] = json!(columns);
            properties.insert(offset.to_string(), native);
        }
    }
    if !blocks.is_empty() {
        style.insert("nativeContinuationContent".into(), Value::Object(blocks));
    }
    if !properties.is_empty() {
        style.insert("nativeContinuations".into(), Value::Object(properties));
    }
    Ok((start, cell))
}
