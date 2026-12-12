//! Native property revisions preserve each old property scope.

use std::collections::HashMap;

use serde::Deserialize;
use serde_json::{Value, json};

use super::{ExportError, source_xml};

const TABLE_FIELDS: &[&str] = &[
    "preferredWidth",
    "align",
    "indent",
    "layout",
    "cellMargin",
    "cellSpacing",
    "borders",
    "fill",
    "background",
    "positioning",
    "offsetY",
    "nativeProperties",
];
const ROW_FIELDS: &[&str] = &["height", "heightRule", "allowSplit", "cellSpacing", "nativeProperties"];
const CELL_FIELDS: &[&str] = &[
    "tcHideMark",
    "tcFitText",
    "noWrap",
    "textDirection",
    "preferredWidth",
    "fill",
    "background",
    "verticalAlign",
    "margin",
    "marginSides",
    "borders",
    "nativeProperties",
];
const GRID_FIELDS: &[&str] = &["columnWidths", "width", "preferredWidth", "nativeGridTwips"];

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
pub(super) struct Revision {
    pub(super) id: String,
    kind: String,
    table_id: String,
    scope: Option<String>,
    row_id: Option<String>,
    cell_id: Option<String>,
    author: String,
    date: Option<String>,
    source_author_id: Option<String>,
    before: Value,
}

#[derive(Default)]
pub(super) struct Plan {
    owners: HashMap<String, HashMap<Owner, (u32, Revision)>>,
}

#[derive(Eq, Hash, PartialEq)]
enum Owner {
    Table,
    Grid,
    Row(String),
    Cell(String, String),
}

fn invalid() -> ExportError {
    ExportError::invalid(
        "DOCX_TABLE_FORMAT_REVISION: invalid property revision or missing table owner",
    )
}

impl Plan {
    pub(super) fn add(&mut self, numeric: u32, change: Revision) -> Result<usize, ExportError> {
        let before = change.before.as_object().ok_or_else(invalid)?;
        let (owner, fields) = match (change.scope.as_deref(), &change.row_id, &change.cell_id) {
            (None | Some("table"), None, None) => (Owner::Table, TABLE_FIELDS),
            (Some("grid"), None, None) => (Owner::Grid, GRID_FIELDS),
            (Some("row"), Some(row), None) if !row.is_empty() => {
                (Owner::Row(row.clone()), ROW_FIELDS)
            }
            (Some("cell"), Some(row), Some(cell)) if !row.is_empty() && !cell.is_empty() => {
                (Owner::Cell(row.clone(), cell.clone()), CELL_FIELDS)
            }
            _ => return Err(invalid()),
        };
        if change.kind != "formatting"
            || change.table_id.is_empty()
            || change.author.len() > 1024
            || change.author.chars().any(char::is_control)
            || change
                .date
                .as_deref()
                .is_some_and(|value| value.len() > 64 || value.chars().any(char::is_control))
            || !super::revision_writer::valid_source_author(change.source_author_id.as_deref())
            || before.keys().any(|key| !fields.contains(&key.as_str()))
        {
            return Err(invalid());
        }
        let units = change.before.to_string().len();
        if self
            .owners
            .entry(change.table_id.clone())
            .or_default()
            .insert(owner, (numeric, change))
            .is_some()
        {
            return Err(invalid());
        }
        Ok(units)
    }

    pub(super) fn needs_table(&self, id: &str) -> bool {
        self.owners.contains_key(id)
    }

    pub(super) fn take(&mut self, id: &str) -> Option<(u32, Revision)> {
        self.take_owner(id, Owner::Table)
    }

    pub(super) fn take_grid(&mut self, table: &str) -> Option<(u32, Revision)> {
        self.take_owner(table, Owner::Grid)
    }

    pub(super) fn take_row(&mut self, table: &str, row: &str) -> Option<(u32, Revision)> {
        self.take_owner(table, Owner::Row(row.into()))
    }

    pub(super) fn take_cell(
        &mut self,
        table: &str,
        row: &str,
        cell: &str,
    ) -> Option<(u32, Revision)> {
        self.take_owner(table, Owner::Cell(row.into(), cell.into()))
    }

    fn take_owner(&mut self, table: &str, owner: Owner) -> Option<(u32, Revision)> {
        let revisions = self.owners.get_mut(table)?;
        let result = revisions.remove(&owner);
        if revisions.is_empty() {
            self.owners.remove(table);
        }
        result
    }

    pub(super) fn is_consumed(&self) -> bool {
        self.owners.is_empty()
    }
}

impl Revision {
    pub(super) fn previous_style(&self, style: &Value) -> Value {
        self.replace_properties(style, TABLE_FIELDS)
    }

    pub(super) fn previous_cell(&self, cell: &Value) -> Value {
        json!({"style": self.replace_properties(&cell["style"], CELL_FIELDS)})
    }

    pub(super) fn previous_row(&self, row: &Value) -> Value {
        let mut previous = self.before.as_object().cloned().unwrap_or_default();
        let mut style = row["style"].as_object().cloned().unwrap_or_default();
        style.remove("nativeProperties");
        if let Some(source) = previous.remove("nativeProperties") {
            style.insert("nativeProperties".into(), source);
        }
        previous.insert("style".into(), Value::Object(style));
        Value::Object(previous)
    }

    pub(super) fn previous_grid(&self) -> Value {
        json!({"columnWidths": self.before["columnWidths"], "style": {"width": self.before["width"], "preferredWidth": self.before["preferredWidth"], "nativeGridTwips": self.before["nativeGridTwips"]}})
    }

    fn replace_properties(&self, style: &Value, fields: &[&str]) -> Value {
        let mut previous = style.as_object().cloned().unwrap_or_default();
        for field in fields {
            previous.remove(*field);
        }
        if let Some(before) = self.before.as_object() {
            previous.extend(
                before
                    .iter()
                    .map(|(key, value)| (key.clone(), value.clone())),
            );
        }
        Value::Object(previous)
    }

    pub(super) fn properties(
        &self,
        numeric: u32,
        current: &str,
        previous: &str,
        tag: &str,
    ) -> Result<String, ExportError> {
        let mut current = source_xml::parse_xml(current, false).map_err(ExportError::invalid)?;
        let previous = source_xml::parse_xml(previous, false).map_err(ExportError::invalid)?;
        let change_tag = format!("{tag}Change");
        if !current.is_word(tag)
            || !previous.is_word(tag)
            || current.child(&change_tag).is_some()
            || previous.child(&change_tag).is_some()
        {
            return Err(invalid());
        }
        // ONLYOFFICE x2t 17bd0351, Logic/TableProperty.cpp CTblPrChange.
        let mut change = source_xml::Element::word(&change_tag);
        change.set_word_attribute("id", numeric.to_string());
        change.set_word_attribute("author", self.author.as_str());
        if let Some(date) = self.date.as_deref().filter(|date| !date.is_empty()) {
            change.set_word_attribute("date", date);
        }
        if let Some(value) = self.source_author_id.as_ref() {
            change.attributes.push(source_xml::Attribute {
                name: "oouserid".into(),
                namespace: String::new(),
                local: "oouserid".into(),
                value: value.clone(),
            });
        }
        change.content.push(source_xml::Content::Element(previous));
        current.content.push(source_xml::Content::Element(change));
        current.empty = false;
        Ok(current.render(None))
    }
}
