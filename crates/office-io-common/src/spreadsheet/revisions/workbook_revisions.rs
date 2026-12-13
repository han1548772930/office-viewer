//! SpreadsheetML shared-workbook history. Keep the native log XML and its OPC IDs.

use std::collections::{BTreeMap, BTreeSet};

use serde::{Deserialize, Serialize};

use crate::conditional_format_xml::{self as xml, Element};

#[path = "workbook_revision_review.rs"]
mod review;
pub use review::{
    Decision, DecisionAction, RevisionAxisAction, RevisionAxisChange, RevisionAxisInterval,
    RevisionCell, RevisionCellMove, RevisionEntry, RevisionPoint, RevisionRange, RevisionRestoredCell,
    SheetRename,
};
#[path = "workbook_revision_resources.rs"]
mod resources;

// The ONLYOFFICE cell SDK package registry identifies the workbook's implicit
// revisionHeaders and usernames relationships and the header's revisionLog.
// ISO/IEC 29500-1 12.3.16-18 defines the XML roots and relationship topology.
pub const HEADERS: &str = "revisionHeaders";
pub const LOG: &str = "revisionLog";
pub const USERS: &str = "usernames";
pub const MAX_PART_BYTES: usize = 16 * 1024 * 1024;
pub const MAX_TOTAL_BYTES: usize = 32 * 1024 * 1024;
pub const MAX_LOGS: usize = 4096;
const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const STRICT_REL_NS: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";

/// Native revision log with the relationship ID referenced by a session header.
#[derive(Debug, Deserialize, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct RevisionLog {
    pub relationship_id: String,
    pub xml: String,
}

impl RevisionLog {
    pub fn new(relationship_id: String, xml: String) -> Self {
        Self {
            relationship_id,
            xml,
        }
    }
}

/// Stable sheet identity for preserved historical records.
#[derive(Debug, Deserialize, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct SheetBinding {
    /// From the parser this identifies a native sheet name. The application
    /// binds it to the sheet's model ID at workbook hydration.
    pub sheet_key: String,
    pub native_id: u32,
}

impl SheetBinding {
    pub fn new(sheet_key: String, native_id: u32) -> Self {
        Self {
            sheet_key,
            native_id,
        }
    }
}

/// Native SpreadsheetML history and user data owned by a workbook.
#[derive(Debug, Deserialize, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct WorkbookRevisions {
    pub version: u32,
    pub sheets: Vec<SheetBinding>,
    /// Runtime-only captions. `sheet_key` becomes a model ID after import.
    #[serde(skip)]
    review_captions: BTreeMap<String, u32>,
    /// Original spelling for a new qualifier after a cross-sheet move.
    #[serde(skip)]
    review_labels: BTreeMap<u32, String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub headers: Option<String>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub logs: Vec<RevisionLog>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub users: Option<String>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub entries: Vec<RevisionEntry>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub decisions: Vec<Decision>,
    /// Resolved styles used by reversible deleted-cell snapshots.
    #[serde(default, skip_serializing_if = "BTreeMap::is_empty")]
    pub restored_styles: BTreeMap<u16, serde_json::Value>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub styles_xml: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub shared_strings_xml: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub theme_xml: Option<String>,
}

impl WorkbookRevisions {
    pub fn new(
        sheets: Vec<SheetBinding>,
        headers: Option<String>,
        logs: Vec<RevisionLog>,
        users: Option<String>,
    ) -> Self {
        Self {
            version: 1,
            review_labels: sheets.iter()
                .map(|binding| (binding.native_id, binding.sheet_key.clone()))
                .collect(),
            review_captions: Self::caption_index(sheets.iter().map(|binding| {
                (binding.sheet_key.as_str(), binding.native_id)
            })),
            sheets,
            headers,
            logs,
            users,
            entries: Vec::new(),
            decisions: Vec::new(),
            restored_styles: BTreeMap::new(),
            styles_xml: None,
            shared_strings_xml: None,
            theme_xml: None,
        }
    }

    fn caption_index<'a>(pairs: impl Iterator<Item = (&'a str, u32)>) -> BTreeMap<String, u32> {
        let mut captions = BTreeMap::new();
        for (caption, id) in pairs {
            captions.entry(caption.to_lowercase()).and_modify(|id| *id = 0).or_insert(id);
        }
        captions
    }

    /// Resolve sheet captions from the writer's current model, before any
    /// pending decisions are replayed against the immutable native logs.
    pub fn bind_review_captions<'a>(&mut self, sheets: impl Iterator<Item = (&'a str, &'a str)>) {
        let ids: BTreeMap<_, _> = self.sheets.iter()
            .map(|item| (item.sheet_key.as_str(), item.native_id))
            .collect();
        let pairs = sheets.filter_map(|(key, caption)| Some((caption, *ids.get(key)?)));
        self.review_labels.clear();
        self.review_captions = Self::caption_index(pairs.inspect(|&(caption, id)| {
            self.review_labels.insert(id, caption.to_owned());
        }));
    }

    /// Validate the package references and reserve IDs used by former sheets.
    pub fn highest_reserved_sheet_id(&self) -> Result<u32, String> {
        if self.version != 1 || self.headers.is_none() && self.users.is_none() {
            return Err("Invalid XLSX revision catalog".into());
        }
        if self.logs.len() > MAX_LOGS {
            return Err("XLSX revision log count exceeds the package budget".into());
        }
        let mut bytes = 0usize;
        for source in self
            .headers
            .iter()
            .chain(self.users.iter())
            .chain(self.logs.iter().map(|part| &part.xml))
        {
            bytes = bytes.saturating_add(source.len());
            if source.len() > MAX_PART_BYTES || bytes > MAX_TOTAL_BYTES {
                return Err("XLSX revision XML exceeds the package budget".into());
            }
        }
        let mut keys = BTreeSet::new();
        if [&self.styles_xml, &self.shared_strings_xml, &self.theme_xml]
            .into_iter()
            .flatten()
            .any(|part| part.len() > MAX_PART_BYTES)
        {
            return Err("XLSX revision resource part exceeds the package budget".into());
        }
        let mut ids = BTreeSet::new();
        for binding in &self.sheets {
            if binding.sheet_key.trim().is_empty()
                || !keys.insert(binding.sheet_key.as_str())
                || binding.native_id == 0
                || !ids.insert(binding.native_id)
            {
                return Err("Duplicate or invalid XLSX revision sheet binding".into());
            }
        }
        let mut highest = ids.last().copied().unwrap_or_default();
        let mut referenced_logs = BTreeSet::new();
        if let Some(headers) = &self.headers {
            let headers = root(headers, "headers")?;
            for header in headers
                .children
                .iter()
                .filter(|node| sheet_node(node, "header"))
            {
                let id = log_reference(header)
                    .filter(|id| !id.is_empty())
                    .ok_or("Missing XLSX revision log relationship reference")?;
                referenced_logs.insert(id.to_owned());
                let next_id = read_id(header, "maxSheetId")?.unwrap_or(1);
                highest = highest.max(next_id.saturating_sub(1));
                if let Some(map) = header.child("sheetIdMap") {
                    for entry in map
                        .children
                        .iter()
                        .filter(|node| sheet_node(node, "sheetId"))
                    {
                        highest = highest.max(read_id(entry, "val")?.unwrap_or_default());
                    }
                }
            }
        }
        let mut log_ids = BTreeSet::new();
        for log in &self.logs {
            if !referenced_logs.contains(&log.relationship_id)
                || !log_ids.insert(&log.relationship_id)
            {
                return Err("Unexpected or duplicate XLSX revision log relationship".into());
            }
            highest = highest.max(max_log_sheet_id(&root(&log.xml, "revisions")?)?);
        }
        if log_ids.len() != referenced_logs.len() {
            return Err("Missing XLSX revision log part".into());
        }
        if let Some(users) = &self.users {
            root(users, "users")?;
        }
        Ok(highest)
    }
}

fn log_reference(header: &Element) -> Option<&str> {
    header
        .attribute_ns(REL_NS, "id")
        .or_else(|| header.attribute_ns(STRICT_REL_NS, "id"))
}

fn sheet_node(node: &Element, name: &str) -> bool {
    node.name == name
        && matches!(
            node.namespace.as_str(),
            xml::MAIN_NAMESPACE | xml::STRICT_MAIN_NAMESPACE
        )
}

fn root(source: &str, name: &str) -> Result<Element, String> {
    let node = xml::parse(source).map_err(|error| format!("Invalid XLSX revision XML: {error}"))?;
    if !sheet_node(&node, name) {
        return Err(format!(
            "Unexpected XLSX revision part root, expected {name}"
        ));
    }
    Ok(node)
}

fn read_id(node: &Element, key: &str) -> Result<Option<u32>, String> {
    node.attribute_ns("", key)
        .map(|value| {
            value
                .parse::<u32>()
                .map_err(|_| format!("Invalid XLSX revision sheet ID {key}"))
        })
        .transpose()
}

fn max_log_sheet_id(log: &Element) -> Result<u32, String> {
    let mut highest = 0;
    // Row/column and move records can also carry their own cell revisions.
    let mut pending: Vec<_> = log.children.iter().collect();
    while let Some(node) = pending.pop() {
        if matches!(
            node.namespace.as_str(),
            xml::MAIN_NAMESPACE | xml::STRICT_MAIN_NAMESPACE
        ) {
            for key in ["sId", "sheetId", "sourceSheetId"] {
                highest = highest.max(read_id(node, key)?.unwrap_or_default());
            }
            if matches!(node.name.as_str(), "rrc" | "rm") {
                pending.extend(node.children.iter());
            }
        }
    }
    Ok(highest)
}
