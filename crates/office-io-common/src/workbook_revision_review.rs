//! SpreadsheetML shared workbook review. The original revision records remain
//! in the package and are the authority for any review decision on export.

use std::collections::{BTreeMap, BTreeSet};

use serde::{Deserialize, Serialize};
use serde_json::Value;

use super::{MAX_LOGS, REL_NS, RevisionLog, STRICT_REL_NS, WorkbookRevisions, log_reference, root, sheet_node};
use crate::conditional_format_xml::{self as xml, Element};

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
    pub kind: String,
    pub author: String,
    pub date_time: String,
    pub before: Option<RevisionCell>,
    pub after: Option<RevisionCell>,
    pub reviewed: Option<DecisionAction>,
    pub can_reject: bool,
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
        let Some(headers) = &self.headers else { return Ok(()) };
        let headers = root(headers, "headers")?;
        let logs: BTreeMap<_, _> = self.logs.iter().map(|log| (log.relationship_id.as_str(), log.xml.as_str())).collect();
        let mut rejected = BTreeSet::new();
        let mut accepted = BTreeSet::new();
        let mut entries = Vec::new();
        for header in headers.children.iter().filter(|header| sheet_node(header, "header")) {
            if let Some(list) = header.child("reviewedList") {
                accepted.extend(list.children.iter().filter(|node| sheet_node(node, "reviewed")).filter_map(|node| id(node, "rId")));
            }
            let Some(log_id) = log_reference(header) else { continue };
            let log = root(logs.get(log_id).ok_or("Missing XLSX revision log")?, "revisions")?;
            for node in &log.children {
                if !sheet_node(node, &node.name) { continue; }
                let Some(revision_id) = id(node, "rId") else { continue; };
                if sheet_node(node, "rcft") {
                    if flag(node, "ua") {
                        if flag(node, "ra") { rejected.remove(&revision_id); } else { rejected.insert(revision_id); }
                    }
                    continue;
                }
                let old = node.child("oc");
                let new = node.child("nc");
                let is_cell = sheet_node(node, "rcc");
                let before = is_cell.then(|| revision_cell(old)).flatten();
                let after = is_cell.then(|| revision_cell(new)).flatten();
                let address = node.attribute_ns("", "ref").or_else(|| node.attribute_ns("", "sqref"))
                    .or_else(|| node.attribute_ns("", "destination"))
                    .or_else(|| new.or(old).and_then(|cell| cell.attribute_ns("", "r")))
                    .map(str::to_owned);
                let can_reject = before.is_some() && after.is_some() && address.is_some() && inverse_supported(node);
                entries.push(RevisionEntry {
                    log_id: log_id.into(), revision_id, address,
                    native_sheet_id: id(node, "sId").or_else(|| id(node, "sheetId")),
                    kind: node.name.clone(), author: header.attribute_ns("", "userName").unwrap_or_default().into(),
                    date_time: header.attribute_ns("", "dateTime").unwrap_or_default().into(),
                    before, after, reviewed: flag(node, "ua").then_some(DecisionAction::Accept), can_reject,
                });
            }
        }
        let mut touched = BTreeSet::new();
        let mut rebased = BTreeSet::new();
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
            if matches!(entry.kind.as_str(), "rrc" | "rm") { rebased.insert(sheet); }
            if entry.kind == "rcc" {
                if let Some(address) = &entry.address {
                    entry.can_reject &= touched.insert((sheet, address.to_ascii_uppercase())) && !rebased.contains(&sheet);
                }
            }
            entry.can_reject &= entry.reviewed.is_none();
        }
        self.entries = entries;
        Ok(())
    }

    /// Persist accepted IDs and append compensating records for rejected cells.
    pub fn apply_review_decisions(&mut self, sheet_ids: &[u32]) -> Result<(), String> {
        if self.decisions.is_empty() { return Ok(()); }
        self.populate_review_entries()?;
        let mut headers = root(self.headers.as_deref().ok_or("Missing XLSX revision headers")?, "headers")?;
        let mut originals = BTreeMap::new();
        let mut next_id = id(&headers, "revisionId").unwrap_or_default()
            .max(self.entries.iter().map(|entry| entry.revision_id).max().unwrap_or_default());
        let mut seen = BTreeSet::new();
        let live_sheets: BTreeSet<_> = sheet_ids.iter().copied().collect();
        let reserved = self.highest_reserved_sheet_id()?.max(*live_sheets.last().unwrap_or(&0));
        for decision in &self.decisions {
            let entry = self.entries.iter().find(|entry| entry.revision_id == decision.revision_id && entry.log_id == decision.log_id)
                .ok_or("XLSX review decision has no matching native revision")?;
            if entry.reviewed.is_some() || !seen.insert(entry.revision_id) {
                return Err("XLSX revision has already been reviewed".into());
            }
            if decision.action == DecisionAction::Accept {
                let header = headers.children.iter_mut().find(|header| log_reference(header) == Some(entry.log_id.as_str()))
                    .ok_or("Missing XLSX review session")?;
                append_reviewed_id(header, entry.revision_id)?;
                continue;
            }
            let sheet = entry.native_sheet_id.filter(|id| live_sheets.contains(id))
                .ok_or("XLSX decision refers to a removed worksheet")?;
            if !entry.can_reject || !valid_session(decision) {
                return Err("XLSX revision has no reversible cell snapshot or valid reviewer".into());
            }
            if !originals.contains_key(&entry.log_id) {
                let part = self.logs.iter().find(|part| part.relationship_id == entry.log_id).ok_or("Missing XLSX review log")?;
                originals.insert(&entry.log_id, root(&part.xml, "revisions")?);
            }
            let original = originals[&entry.log_id].children.iter()
                .find(|node| sheet_node(node, "rcc") && id(node, "rId") == Some(entry.revision_id))
                .ok_or("Missing original XLSX cell revision")?;
            next_id = next_id.checked_add(1).ok_or("XLSX revision ID overflow")?;
            if self.logs.len() >= MAX_LOGS { return Err("XLSX revision log budget exceeded".into()); }
            let (session, log) = inverse_session(decision, original, sheet, next_id, sheet_ids, reserved, &headers.namespace)?;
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
    let list = header.child_mut("reviewedList").ok_or("Cannot insert XLSX reviewed list")?;
    let mut row = Element::new(&list.namespace, "reviewed");
    row.set_attr("rId", revision.to_string());
    list.push(row);
    let count = list.children.iter().filter(|node| sheet_node(node, "reviewed")).count();
    list.set_attr("count", count.to_string());
    Ok(())
}

fn inverse_session(
    decision: &Decision, original: &Element, sheet: u32, next_id: u32, sheet_ids: &[u32],
    reserved: u32, namespace: &str,
) -> Result<(Element, RevisionLog), String> {
    let relationship_id = format!("OfficeStudioReview{}", decision.guid.trim_matches(['{', '}']).replace('-', ""));
    let mut session = Element::new(namespace, "header");
    session.set_attr("guid", decision.guid.clone());
    session.set_attr("dateTime", decision.date_time.clone());
    session.set_attr("userName", decision.actor.clone());
    session.set_attr("maxSheetId", reserved.checked_add(1).ok_or("XLSX sheet ID overflow")?.to_string());
    session.set_attr("minRId", next_id.to_string());
    session.set_attr("maxRId", next_id.to_string());
    let relations = if namespace == xml::STRICT_MAIN_NAMESPACE { STRICT_REL_NS } else { REL_NS };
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
    let mut inverse = Element::new(namespace, "rcc");
    inverse.set_attr("rId", next_id.to_string());
    inverse.set_attr("ua", "1");
    inverse.set_attr("sId", sheet.to_string());
    for (original_name, inverse_name) in [("nc", "oc"), ("oc", "nc")] {
        if let Some(original_cell) = original.child(original_name) {
            let mut cell = original.detached_child(original_cell);
            cell.name = inverse_name.into();
            cell.qualified_name = inverse_name.into();
            inverse.push(cell);
        }
    }
    revisions.push(inverse);
    let mut conflict = Element::new(namespace, "rcft");
    conflict.set_attr("rId", decision.revision_id.to_string());
    conflict.set_attr("ua", "1");
    conflict.set_attr("sheetId", sheet.to_string());
    revisions.push(conflict);
    Ok((session, RevisionLog::new(relationship_id, revisions.render())))
}

fn inverse_supported(node: &Element) -> bool {
    let old = node.child("oc");
    let new = node.child("nc");
    let style = |cell: Option<&Element>| cell.and_then(|cell| id(cell, "s")).unwrap_or(0);
    let addresses = old.zip(new).is_none_or(|(old, new)| old.attribute_ns("", "r") == new.attribute_ns("", "r"));
    !flag(node, "ua") && !flag(node, "ra") && addresses && style(old) == style(new)
        && node.children.iter().all(|child| matches!(child.name.as_str(), "oc" | "nc"))
}

fn revision_cell(cell: Option<&Element>) -> Option<RevisionCell> {
    let Some(cell) = cell else {
        return Some(RevisionCell { value: Value::Null, formula: None, data_type: "blank".into() });
    };
    let formula = match cell.child("f") {
        Some(formula) if formula.attrs.is_empty() && !formula.text.is_empty() => Some(format!("={}", formula.text)),
        Some(_) => return None,
        None => None,
    };
    let raw = cell.child("v").map(|value| value.text.as_str());
    let (value, data_type) = match (cell.attribute_ns("", "t").unwrap_or("n"), raw) {
        ("n", Some(value)) => (Value::Number(serde_json::Number::from_f64(value.parse().ok()?)?), "number"),
        ("b", Some("1" | "true")) => (Value::Bool(true), "boolean"),
        ("b", Some("0" | "false")) => (Value::Bool(false), "boolean"),
        ("str", Some(value)) => (Value::String(value.into()), "string"),
        ("e", Some(value)) => (Value::String(value.into()), "error"),
        ("inlineStr", _) => {
            let inline = cell.child("is")?;
            if inline.children.iter().any(|child| !matches!(child.name.as_str(), "t" | "phoneticPr")) { return None; }
            (Value::String(inline.child("t")?.text.clone()), "string")
        }
        ("n" | "str" | "b" | "e", None) => (Value::Null, "blank"),
        _ => return None,
    };
    Some(RevisionCell { value, formula, data_type: data_type.into() })
}

fn id(node: &Element, name: &str) -> Option<u32> { node.attribute_ns("", name)?.parse().ok() }
fn flag(node: &Element, name: &str) -> bool { matches!(node.attribute_ns("", name), Some("1" | "true")) }

fn valid_session(decision: &Decision) -> bool {
    let guid = decision.guid.strip_prefix('{').and_then(|guid| guid.strip_suffix('}'));
    !decision.actor.trim().is_empty() && decision.actor.len() <= 1024
        && decision.date_time.len() <= 32 && decision.date_time.ends_with('Z')
        && guid.is_some_and(|guid| guid.len() == 36 && guid.bytes().enumerate().all(|(index, ch)| {
            if [8, 13, 18, 23].contains(&index) { ch == b'-' } else { ch.is_ascii_hexdigit() }
        }))
}
