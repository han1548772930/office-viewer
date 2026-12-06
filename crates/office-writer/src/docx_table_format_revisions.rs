//! Native tblPrChange retains previous table formatting separate from cell data.

use std::collections::HashMap;

use serde::Deserialize;
use serde_json::Value;

use super::{ExportError, source_xml};

const STYLE_FIELDS: &[&str] = &[
    "align",
    "indent",
    "layout",
    "cellMargin",
    "borders",
    "fill",
    "background",
    "positioning",
    "offsetY",
    "nativeProperties",
];

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
pub(super) struct Revision {
    pub(super) id: String,
    kind: String,
    table_id: String,
    author: String,
    date: Option<String>,
    source_author_id: Option<String>,
    before: Value,
}

#[derive(Default)]
pub(super) struct Plan {
    owners: HashMap<String, (u32, Revision)>,
}

fn invalid() -> ExportError {
    ExportError::invalid(
        "DOCX_TABLE_FORMAT_REVISION: invalid property revision or missing table owner",
    )
}

impl Plan {
    pub(super) fn add(&mut self, numeric: u32, change: Revision) -> Result<usize, ExportError> {
        let before = change.before.as_object().ok_or_else(invalid)?;
        if change.kind != "formatting"
            || change.table_id.is_empty()
            || change.author.len() > 1024
            || change.author.chars().any(char::is_control)
            || change
                .date
                .as_deref()
                .is_some_and(|value| value.len() > 64 || value.chars().any(char::is_control))
            || !super::revision_writer::valid_source_author(change.source_author_id.as_deref())
            || before
                .keys()
                .any(|key| !STYLE_FIELDS.contains(&key.as_str()))
        {
            return Err(invalid());
        }
        let units = change.before.to_string().len();
        if self
            .owners
            .insert(change.table_id.clone(), (numeric, change))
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
        self.owners.remove(id)
    }

    pub(super) fn is_consumed(&self) -> bool {
        self.owners.is_empty()
    }
}

impl Revision {
    pub(super) fn previous_style(&self, style: &Value) -> Value {
        let mut previous = style.as_object().cloned().unwrap_or_default();
        for field in STYLE_FIELDS {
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
    ) -> Result<String, ExportError> {
        let mut current = source_xml::parse_xml(current, false).map_err(ExportError::invalid)?;
        let previous = source_xml::parse_xml(previous, false).map_err(ExportError::invalid)?;
        if !current.is_word("tblPr")
            || !previous.is_word("tblPr")
            || current.child("tblPrChange").is_some()
            || previous.child("tblPrChange").is_some()
        {
            return Err(invalid());
        }
        // ONLYOFFICE x2t 17bd0351, Logic/TableProperty.cpp CTblPrChange.
        let mut change = source_xml::Element::word("tblPrChange");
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
        Ok(current.render(None))
    }
}
