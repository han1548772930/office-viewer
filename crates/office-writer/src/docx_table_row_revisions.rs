//! Write an independent revision of a table row's native structural marker.

use std::collections::HashMap;

use serde::Deserialize;

use super::ExportError;
use super::source_xml;

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
pub(super) struct Insertion {
    pub(super) id: String,
    table_id: String,
    row_id: String,
    author: String,
    date: Option<String>,
    source_author_id: Option<String>,
    kind: InsertionKind,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
enum InsertionKind {
    Insertion,
}

#[derive(Default)]
pub(super) struct Plan {
    rows: HashMap<String, HashMap<String, (u32, Insertion)>>,
}

fn invalid() -> ExportError {
    ExportError::invalid("DOCX_TABLE_ROW_REVISION: invalid or missing table row revision owner")
}

impl Plan {
    pub(super) fn add(&mut self, id: u32, change: Insertion) -> Result<(), ExportError> {
        let InsertionKind::Insertion = change.kind;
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
        let rows = self.rows.entry(change.table_id.clone()).or_default();
        if rows.insert(change.row_id.clone(), (id, change)).is_some() {
            return Err(invalid());
        }
        Ok(())
    }

    pub(super) fn needs_table(&self, id: &str) -> bool {
        self.rows.contains_key(id)
    }

    pub(super) fn is_consumed(&self) -> bool {
        self.rows.is_empty()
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
        let mut marker = source_xml::Element::word("ins");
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
