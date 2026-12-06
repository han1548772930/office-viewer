//! SpreadsheetML shared workbook review. The original revision records remain
//! in the package and are the authority for any review decision on export.

use std::collections::{BTreeMap, BTreeSet};

use serde::{Deserialize, Serialize};
use serde_json::Value;

use super::{
    MAX_LOGS, REL_NS, RevisionLog, STRICT_REL_NS, WorkbookRevisions, log_reference, root,
    sheet_node,
};
use crate::conditional_format_xml::{self as xml, Element};

#[path = "workbook_revision_axis.rs"]
mod axis;
pub use axis::{
    RevisionAxisAction, RevisionAxisChange, RevisionAxisInterval, RevisionRestoredCell,
};
#[path = "workbook_revision_move.rs"]
mod cells_moved;
pub use cells_moved::{RevisionCellMove, RevisionRange};

#[derive(Debug, Deserialize, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase")]
pub struct RevisionCell {
    pub value: Value,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub formula: Option<String>,
    pub data_type: String,
}

#[derive(Debug, Deserialize, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase")]
pub struct RevisionEntry {
    pub log_id: String,
    pub revision_id: u32,
    pub native_sheet_id: Option<u32>,
    pub address: Option<String>,
    pub current_address: Option<String>,
    pub kind: String,
    pub author: String,
    pub date_time: String,
    pub before: Option<RevisionCell>,
    pub after: Option<RevisionCell>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub cell_styles: Option<RevisionCellStyles>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub sheet_rename: Option<SheetRename>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub row_column: Option<RevisionAxisChange>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub cell_move: Option<RevisionCellMove>,
    pub reviewed: Option<DecisionAction>,
    pub can_reject: bool,
}

#[derive(Debug, Deserialize, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase")]
pub struct SheetRename {
    pub previous_name: String,
    pub current_name: String,
}

#[derive(Debug, Deserialize, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase")]
pub struct RevisionCellStyles {
    pub before: u16,
    pub after: u16,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Deserialize, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase")]
pub enum DecisionAction {
    Accept,
    Reject,
}

#[derive(Debug, Deserialize, Serialize)]
#[non_exhaustive]
#[serde(deny_unknown_fields, rename_all = "camelCase")]
pub struct Decision {
    pub log_id: String,
    pub revision_id: u32,
    pub action: DecisionAction,
    pub actor: String,
    pub date_time: String,
    pub guid: String,
}

impl WorkbookRevisions {
    /// Build the review view from the workbook's native sessions in file order.
    pub fn populate_review_entries(&mut self) -> Result<(), String> {
        let Some(headers) = &self.headers else {
            return Ok(());
        };
        let headers = root(headers, "headers")?;
        let shared_strings = self
            .shared_strings_xml
            .as_deref()
            .map(|source| root(source, "sst"))
            .transpose()?;
        let strings: Vec<_> = shared_strings
            .iter()
            .flat_map(|root| &root.children)
            .filter(|node| sheet_node(node, "si"))
            .collect();
        let logs: BTreeMap<_, _> = self
            .logs
            .iter()
            .map(|log| (log.relationship_id.as_str(), log.xml.as_str()))
            .collect();
        let mut rejected = BTreeSet::new();
        let mut accepted = BTreeSet::new();
        let mut entries = Vec::new();
        for header in headers
            .children
            .iter()
            .filter(|header| sheet_node(header, "header"))
        {
            if let Some(list) = header.child("reviewedList") {
                accepted.extend(
                    list.children
                        .iter()
                        .filter(|node| sheet_node(node, "reviewed"))
                        .filter_map(|node| id(node, "rId")),
                );
            }
            let Some(log_id) = log_reference(header) else {
                continue;
            };
            let log = root(
                logs.get(log_id).ok_or("Missing XLSX revision log")?,
                "revisions",
            )?;
            for node in &log.children {
                if !sheet_node(node, &node.name) {
                    continue;
                }
                let Some(revision_id) = id(node, "rId") else {
                    continue;
                };
                if sheet_node(node, "rcft") {
                    if flag(node, "ua") {
                        if flag(node, "ra") {
                            rejected.remove(&revision_id);
                        } else {
                            rejected.insert(revision_id);
                        }
                    }
                    continue;
                }
                let old = node.child("oc");
                let new = node.child("nc");
                let is_cell = sheet_node(node, "rcc");
                let before = is_cell.then(|| revision_cell(old, &strings)).flatten();
                let after = is_cell.then(|| revision_cell(new, &strings)).flatten();
                let styles = is_cell.then(|| cell_styles(old, new)).flatten();
                let address = node
                    .attribute_ns("", "ref")
                    .or_else(|| node.attribute_ns("", "sqref"))
                    .or_else(|| node.attribute_ns("", "destination"))
                    .or_else(|| new.or(old).and_then(|cell| cell.attribute_ns("", "r")))
                    .map(str::to_owned);
                let can_reject = before.is_some()
                    && after.is_some()
                    && address.is_some()
                    && inverse_supported(node, styles.is_some());
                let sheet_rename = sheet_rename(node);
                let reversible_rename = sheet_rename.is_some()
                    && !flag(node, "ua")
                    && !flag(node, "ra")
                    && node.children.is_empty();
                let (row_column, reversible_axis) = axis::parse(node, &strings);
                let cell_move = cells_moved::parse(node);
                let reversible_move = cell_move
                    .as_ref()
                    .is_some_and(|moved| cells_moved::reversible(node, moved));
                entries.push(RevisionEntry {
                    log_id: log_id.into(),
                    revision_id,
                    address,
                    current_address: None,
                    native_sheet_id: id(node, "sId").or_else(|| id(node, "sheetId")),
                    kind: node.name.clone(),
                    author: header
                        .attribute_ns("", "userName")
                        .unwrap_or_default()
                        .into(),
                    date_time: header
                        .attribute_ns("", "dateTime")
                        .unwrap_or_default()
                        .into(),
                    before,
                    after,
                    cell_styles: styles,
                    sheet_rename,
                    row_column,
                    cell_move,
                    reviewed: flag(node, "ua").then_some(DecisionAction::Accept),
                    can_reject: can_reject
                        || reversible_rename
                        || reversible_axis
                        || reversible_move,
                });
            }
        }
        let mut touched = BTreeSet::new();
        let mut axis_changes = BTreeMap::<u32, Vec<RevisionAxisChange>>::new();
        let mut unavailable = BTreeSet::new();
        let mut renamed = BTreeSet::new();
        let mut remaining_axis_checks = 4_000_000usize;
        for entry in entries.iter_mut().rev() {
            if rejected.contains(&entry.revision_id) {
                entry.reviewed = Some(DecisionAction::Reject);
            } else if accepted.contains(&entry.revision_id) {
                entry.reviewed = Some(DecisionAction::Accept);
            }
            let Some(sheet) = entry.native_sheet_id else {
                entry.can_reject = false;
                continue;
            };
            if entry.kind == "rm" {
                if let Some(moved) = &mut entry.cell_move {
                    let current = |sheet| {
                        !unavailable.contains(&sheet)
                            && axis_changes.get(&sheet).is_none_or(Vec::is_empty)
                    };
                    moved.locations_current =
                        current(sheet) && current(moved.source_native_sheet_id);
                    if entry.can_reject {
                        let can_move = |sheet, range: &RevisionRange| {
                            !touched
                                .range((sheet, String::new())..=(sheet, "ZZZ".into()))
                                .any(|(_, address)| range.contains(address))
                        };
                        entry.can_reject = moved.locations_current
                            && can_move(sheet, &moved.destination)
                            && can_move(moved.source_native_sheet_id, &moved.source);
                    }
                    unavailable.insert(moved.source_native_sheet_id);
                }
                unavailable.insert(sheet);
            }
            let changes = axis_changes.entry(sheet).or_default();
            if entry.kind == "rrc" {
                entry.can_reject &= changes.is_empty() && !unavailable.contains(&sheet);
                if let Some(change) = &mut entry.row_column
                    && changes.len() < 2048
                {
                    if !unavailable.contains(&sheet) && changes.len() <= remaining_axis_checks {
                        remaining_axis_checks -= changes.len();
                        change.current_interval =
                            axis::migrate_interval(change, changes.iter().rev());
                    }
                    changes.push(change.without_cells());
                } else {
                    unavailable.insert(sheet);
                }
            }
            if entry.kind == "rsnm" {
                entry.can_reject &= renamed.insert(sheet);
            }
            if entry.kind == "rcc" {
                if !unavailable.contains(&sheet) && changes.len() <= remaining_axis_checks {
                    remaining_axis_checks -= changes.len();
                    entry.current_address = entry
                        .address
                        .as_deref()
                        .and_then(|address| axis::migrate(address, changes.iter().rev()));
                }
                let has_formula = entry
                    .before
                    .as_ref()
                    .is_some_and(|cell| cell.formula.is_some())
                    || entry
                        .after
                        .as_ref()
                        .is_some_and(|cell| cell.formula.is_some());
                entry.can_reject &= entry.current_address.as_ref().is_some_and(|address| {
                    touched.insert((sheet, address.clone())) && (!has_formula || changes.is_empty())
                });
            } else if entry.can_reject
                && let Some(change) = &entry.row_column
                && change.action.is_insert()
                && touched
                    .range((sheet, String::new())..=(sheet, "ZZZ".into()))
                    .any(|(_, address)| change.contains_address(address))
            {
                entry.can_reject = false;
            }
            entry.can_reject &= entry.reviewed.is_none();
        }
        self.entries = entries;
        Ok(())
    }

    /// Persist accepted IDs and append compensating records for rejected edits.
    pub fn apply_review_decisions(&mut self, sheet_ids: &[u32]) -> Result<(), String> {
        if self.decisions.is_empty() {
            return Ok(());
        }
        self.populate_review_entries()?;
        let mut headers = root(
            self.headers
                .as_deref()
                .ok_or("Missing XLSX revision headers")?,
            "headers",
        )?;
        let mut originals = BTreeMap::new();
        let mut next_id = id(&headers, "revisionId").unwrap_or_default().max(
            self.entries
                .iter()
                .map(|entry| entry.revision_id)
                .max()
                .unwrap_or_default(),
        );
        let mut seen = BTreeSet::new();
        let live_sheets: BTreeSet<_> = sheet_ids.iter().copied().collect();
        let reserved = self
            .highest_reserved_sheet_id()?
            .max(*live_sheets.last().unwrap_or(&0));
        for decision in &self.decisions {
            let entry = self
                .entries
                .iter()
                .find(|entry| {
                    entry.revision_id == decision.revision_id && entry.log_id == decision.log_id
                })
                .ok_or("XLSX review decision has no matching native revision")?;
            if entry.reviewed.is_some() || !seen.insert(entry.revision_id) {
                return Err("XLSX revision has already been reviewed".into());
            }
            if decision.action == DecisionAction::Accept {
                let header = headers
                    .children
                    .iter_mut()
                    .find(|header| log_reference(header) == Some(entry.log_id.as_str()))
                    .ok_or("Missing XLSX review session")?;
                append_reviewed_id(header, entry.revision_id)?;
                continue;
            }
            let sheet = entry
                .native_sheet_id
                .filter(|id| live_sheets.contains(id))
                .ok_or("XLSX decision refers to a removed worksheet")?;
            if entry
                .cell_move
                .as_ref()
                .is_some_and(|record| !live_sheets.contains(&record.source_native_sheet_id))
            {
                return Err("XLSX move decision refers to a removed source worksheet".into());
            }
            if !entry.can_reject || !valid_session(decision) {
                return Err("XLSX revision has no reversible snapshot or valid reviewer".into());
            }
            if !originals.contains_key(&entry.log_id) {
                let part = self
                    .logs
                    .iter()
                    .find(|part| part.relationship_id == entry.log_id)
                    .ok_or("Missing XLSX review log")?;
                originals.insert(&entry.log_id, root(&part.xml, "revisions")?);
            }
            let original = originals[&entry.log_id]
                .children
                .iter()
                .find(|node| {
                    sheet_node(node, &entry.kind) && id(node, "rId") == Some(entry.revision_id)
                })
                .ok_or("Missing original XLSX revision")?;
            next_id = next_id.checked_add(1).ok_or("XLSX revision ID overflow")?;
            if self.logs.len() >= MAX_LOGS {
                return Err("XLSX revision log budget exceeded".into());
            }
            let (session, log) = inverse_session(
                decision,
                entry,
                original,
                sheet,
                next_id,
                sheet_ids,
                reserved,
                &headers.namespace,
            )?;
            headers.push(session);
            self.logs.push(log);
            headers.set_attr("guid", decision.guid.clone());
            headers.set_attr("revisionId", next_id.to_string());
            headers.set_attr("diskRevisions", "1");
        }
        self.headers = Some(headers.render());
        self.highest_reserved_sheet_id()?;
        Ok(())
    }
}

fn append_reviewed_id(header: &mut Element, revision: u32) -> Result<(), String> {
    if header.child("reviewedList").is_none() {
        let list = Element::new(&header.namespace, "reviewedList");
        header.insert_before(|node| sheet_node(node, "extLst"), list);
    }
    let list = header
        .child_mut("reviewedList")
        .ok_or("Cannot insert XLSX reviewed list")?;
    let mut row = Element::new(&list.namespace, "reviewed");
    row.set_attr("rId", revision.to_string());
    list.push(row);
    let count = list
        .children
        .iter()
        .filter(|node| sheet_node(node, "reviewed"))
        .count();
    list.set_attr("count", count.to_string());
    Ok(())
}

fn inverse_session(
    decision: &Decision,
    entry: &RevisionEntry,
    original: &Element,
    sheet: u32,
    next_id: u32,
    sheet_ids: &[u32],
    reserved: u32,
    namespace: &str,
) -> Result<(Element, RevisionLog), String> {
    let relationship_id = format!(
        "OfficeStudioReview{}",
        decision.guid.trim_matches(['{', '}']).replace('-', "")
    );
    let mut session = Element::new(namespace, "header");
    session.set_attr("guid", decision.guid.clone());
    session.set_attr("dateTime", decision.date_time.clone());
    session.set_attr("userName", decision.actor.clone());
    session.set_attr(
        "maxSheetId",
        reserved
            .checked_add(1)
            .ok_or("XLSX sheet ID overflow")?
            .to_string(),
    );
    session.set_attr("minRId", next_id.to_string());
    session.set_attr("maxRId", next_id.to_string());
    let relations = if namespace == xml::STRICT_MAIN_NAMESPACE {
        STRICT_REL_NS
    } else {
        REL_NS
    };
    session.set_attr_ns(relations, "r:id", &relationship_id);
    let mut map = Element::new(namespace, "sheetIdMap");
    map.set_attr("count", sheet_ids.len().to_string());
    for sheet in sheet_ids {
        let mut row = Element::new(namespace, "sheetId");
        row.set_attr("val", sheet.to_string());
        map.push(row);
    }
    session.push(map);
    let mut revisions = Element::new(namespace, "revisions");
    let mut inverse = Element::new(namespace, &original.name);
    inverse.set_attr("rId", next_id.to_string());
    inverse.set_attr("ua", "1");
    if let Some(rename) = sheet_rename(original) {
        inverse.set_attr("sheetId", sheet.to_string());
        inverse.set_attr("oldName", rename.current_name);
        inverse.set_attr("newName", rename.previous_name);
    } else if let Some(moved) = &entry.cell_move {
        inverse.set_attr("sheetId", moved.source_native_sheet_id.to_string());
        if moved.source_native_sheet_id != sheet {
            inverse.set_attr("sourceSheetId", sheet.to_string());
        }
        inverse.set_attr(
            "source",
            original
                .attribute_ns("", "destination")
                .ok_or("Missing move destination")?,
        );
        inverse.set_attr("destination", &moved.source_address);
    } else if let Some(axis) = &entry.row_column {
        inverse.set_attr("sId", sheet.to_string());
        inverse.set_attr("action", axis.action.inverse());
        inverse.set_attr(
            "ref",
            original
                .attribute_ns("", "ref")
                .ok_or("Missing structural revision reference")?,
        );
        for child in original
            .children
            .iter()
            .filter(|node| sheet_node(node, "rcc"))
        {
            let mut restored = Element::new(namespace, "rcc");
            restored.set_attr("sId", sheet.to_string());
            for (old, new) in [("nc", "oc"), ("oc", "nc")] {
                if let Some(cell) = child.child(old) {
                    let mut cell = child.detached_child(cell);
                    cell.name = new.into();
                    cell.qualified_name = new.into();
                    restored.push(cell);
                }
            }
            inverse.push(restored);
        }
    } else {
        inverse.set_attr("sId", sheet.to_string());
        for (original_name, inverse_name) in [("nc", "oc"), ("oc", "nc")] {
            if let Some(original_cell) = original.child(original_name) {
                let mut cell = original.detached_child(original_cell);
                cell.name = inverse_name.into();
                cell.qualified_name = inverse_name.into();
                if let Some(address) = &entry.current_address {
                    cell.set_attr("r", address);
                }
                inverse.push(cell);
            }
        }
    }
    revisions.push(inverse);
    let mut conflict = Element::new(namespace, "rcft");
    conflict.set_attr("rId", decision.revision_id.to_string());
    conflict.set_attr("ua", "1");
    conflict.set_attr("sheetId", sheet.to_string());
    revisions.push(conflict);
    Ok((
        session,
        RevisionLog::new(relationship_id, revisions.render()),
    ))
}

fn sheet_rename(node: &Element) -> Option<SheetRename> {
    if !sheet_node(node, "rsnm") {
        return None;
    }
    let previous_name = node.attribute_ns("", "oldName")?.to_owned();
    let current_name = node.attribute_ns("", "newName")?.to_owned();
    Some(SheetRename {
        previous_name,
        current_name,
    })
}

fn cell_styles(old: Option<&Element>, new: Option<&Element>) -> Option<RevisionCellStyles> {
    let style = |cell: &Element| cell.attribute_ns("", "s")?.parse::<u16>().ok();
    let before = style(old?)?;
    let after = style(new?)?;
    (before != after).then_some(RevisionCellStyles { before, after })
}

fn inverse_supported(node: &Element, restores_style: bool) -> bool {
    let old = node.child("oc");
    let new = node.child("nc");
    let style = |cell: Option<&Element>| cell.and_then(|cell| id(cell, "s")).unwrap_or(0);
    let addresses = old
        .zip(new)
        .is_none_or(|(old, new)| old.attribute_ns("", "r") == new.attribute_ns("", "r"));
    !flag(node, "ua")
        && !flag(node, "ra")
        && addresses
        && (restores_style || style(old) == style(new))
        && node
            .children
            .iter()
            .all(|child| matches!(child.name.as_str(), "oc" | "nc"))
}

fn revision_cell(cell: Option<&Element>, strings: &[&Element]) -> Option<RevisionCell> {
    let Some(cell) = cell else {
        return Some(RevisionCell {
            value: Value::Null,
            formula: None,
            data_type: "blank".into(),
        });
    };
    let formula = match cell.child("f") {
        Some(formula) if formula.attrs.is_empty() && !formula.text.is_empty() => {
            Some(format!("={}", formula.text))
        }
        Some(_) => return None,
        None => None,
    };
    let raw = cell.child("v").map(|value| value.text.as_str());
    let (value, data_type) = match (cell.attribute_ns("", "t").unwrap_or("n"), raw) {
        ("n", Some(value)) => (
            Value::Number(serde_json::Number::from_f64(value.parse().ok()?)?),
            "number",
        ),
        ("b", Some("1" | "true")) => (Value::Bool(true), "boolean"),
        ("b", Some("0" | "false")) => (Value::Bool(false), "boolean"),
        ("str", Some(value)) => (Value::String(value.into()), "string"),
        ("e", Some(value)) => (Value::String(value.into()), "error"),
        (kind @ ("inlineStr" | "s"), _) => {
            let inline = if kind == "s" {
                *strings.get(raw?.parse::<usize>().ok()?)?
            } else {
                cell.child("is")?
            };
            if inline
                .children
                .iter()
                .any(|child| !matches!(child.name.as_str(), "t" | "phoneticPr"))
            {
                return None;
            }
            (Value::String(inline.child("t")?.text.clone()), "string")
        }
        ("n" | "str" | "b" | "e", None) => (Value::Null, "blank"),
        _ => return None,
    };
    Some(RevisionCell {
        value,
        formula,
        data_type: data_type.into(),
    })
}

fn id(node: &Element, name: &str) -> Option<u32> {
    node.attribute_ns("", name)?.parse().ok()
}
fn flag(node: &Element, name: &str) -> bool {
    matches!(node.attribute_ns("", name), Some("1" | "true"))
}

fn valid_session(decision: &Decision) -> bool {
    let guid = decision
        .guid
        .strip_prefix('{')
        .and_then(|guid| guid.strip_suffix('}'));
    !decision.actor.trim().is_empty()
        && decision.actor.len() <= 1024
        && decision.date_time.len() <= 32
        && decision.date_time.ends_with('Z')
        && guid.is_some_and(|guid| {
            guid.len() == 36
                && guid.bytes().enumerate().all(|(index, ch)| {
                    if [8, 13, 18, 23].contains(&index) {
                        ch == b'-'
                    } else {
                        ch.is_ascii_hexdigit()
                    }
                })
        })
}
