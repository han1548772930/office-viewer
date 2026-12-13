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
#[path = "workbook_revision_formula.rs"]
mod formulas;
#[path = "workbook_revision_fragments.rs"]
mod fragments;
use fragments::Footprint;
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
    /// Projected source and each successive destination. The last point owns
    /// current_address. Original sheet and address stay in the native record.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub cell_path: Vec<RevisionPoint>,
    /// Owner of implicit references after the complete native cut timeline.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub formula_owner_native_sheet_id: Option<u32>,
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

#[derive(Debug, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct RevisionPoint {
    pub native_sheet_id: u32,
    pub address: String,
}

// Each rectangle is already in its own sheet's projected axis coordinates.
// Reverse log position is unique even when different sessions reuse an ID.
struct Cut {
    sequence: usize,
    // Original log geometry is needed for formulas: a row inserted later
    // inside the destination expands a transported reference, not its source.
    later_axes: usize,
    original_from: Option<RevisionRange>,
    original_to: Option<RevisionRange>,
    from: Option<Footprint>,
    to: Option<Footprint>,
    forward: Option<(u32, Footprint)>,
}

// The positions in a pending cut are valid at that decision, before any
// subsequent inverse row or column operations. Keep the same order for cells.
enum ReviewReturn {
    Move(u32, RevisionRange, u32, RevisionRange),
    Axis(u32, RevisionAxisChange),
}

impl Cut {
    // Inverse operations have already been projected into the live worksheet.
    // Preserve both footprints for overlap decisions on subsequent snapshots.
    fn returned(sequence: usize, owner: u32, from: RevisionRange, target: u32, to: RevisionRange) -> Self {
        Self {
            sequence, later_axes: 0, original_from: Some(from),
            original_to: (owner == target).then_some(to),
            from: Some(Footprint::Whole(from)),
            to: (owner == target).then_some(Footprint::Whole(to)),
            forward: Some((target, Footprint::Whole(to))),
        }
    }
    fn intersects(&self, range: &RevisionRange) -> bool {
        self.from.as_ref().is_some_and(|from| from.intersects(range))
            || self.to.as_ref().is_some_and(|to| to.intersects(range))
    }

    fn follow(
        mut owner: u32,
        address: String,
        cuts: &BTreeMap<u32, Vec<Self>>,
        owner_moves: &mut Vec<usize>,
        budget: &mut usize,
    ) -> Option<(String, Vec<RevisionPoint>)> {
        if !cuts.contains_key(&owner) { return Some((address, Vec::new())); }
        let (mut row, mut column) = axis::address(&address)?;
        let mut path = Vec::new();
        let mut before = usize::MAX;
        while let Some(list) = cuts.get(&owner) {
            let end = list.partition_point(|cut| cut.sequence < before);
            let mut next = None;
            for cut in list[..end].iter().rev() {
                *budget = budget.checked_sub(1)?;
                if let Some((dr, dc)) = cut.from.as_ref().and_then(|from| from.offsets(row, column)) {
                    let (destination, to) = cut.forward.as_ref()?;
                    let destination = *destination;
                    if destination != owner { owner_moves.push(cut.sequence); }
                    if path.is_empty() {
                        path.push(RevisionPoint { native_sheet_id: owner, address: address.clone() });
                    }
                    (row, column) = to.locate(dr, dc)?;
                    path.push(RevisionPoint {
                        native_sheet_id: destination, address: axis::cell_address(row, column)?,
                    });
                    next = Some((destination, cut.sequence));
                    break;
                }
                if cut.to.as_ref().is_some_and(|to| to.offsets(row, column).is_some()) {
                    return None;
                }
            }
            let Some((destination, sequence)) = next else { break; };
            owner = destination;
            before = sequence;
        }
        Some((axis::cell_address(row, column)?, path))
    }
}

/// Keep the reversible suffix per native sheet. The UI and the writer both
/// expose just its newest pending member. A persisted compensation cancels
/// only the exact rejected rename identified by its sibling conflict record.
fn mark_rename_chains(entries: &mut [RevisionEntry], inverse_ids: &BTreeMap<(String, u32), u32>) {
    let mut chains = BTreeMap::<u32, Vec<usize>>::new();
    for (index, entry) in entries.iter().enumerate() {
        if entry.kind != "rsnm" { continue; }
        let Some(sheet) = entry.native_sheet_id else { continue; };
        let chain = chains.entry(sheet).or_default();
        if let Some(original) = inverse_ids.get(&(entry.log_id.clone(), entry.revision_id))
            && let Some(previous) = chain.last().map(|position| &entries[*position])
            && previous.revision_id == *original
            && previous.reviewed == Some(DecisionAction::Reject)
            && let (Some(before), Some(after)) = (&previous.sheet_rename, &entry.sheet_rename)
            && before.current_name == after.previous_name && before.previous_name == after.current_name
        {
            chain.pop();
            continue;
        }
        chain.push(index);
    }
    for chain in chains.values() {
        let mut required: Option<String> = None;
        let mut blocked = false;
        for &index in chain.iter().rev() {
            let entry = &mut entries[index];
            if let Some(rename) = &entry.sheet_rename {
                blocked |= !entry.can_reject || required.as_ref().is_some_and(|name| *name != rename.current_name);
                required = Some(rename.previous_name.clone());
            } else { blocked = true; }
            entry.can_reject &= !blocked;
        }
    }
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
        let mut inverse_ids = BTreeMap::new();
        let mut entries = Vec::new();
        let mut source_paths = Vec::new();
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
            if let [inverse, conflict] = log.children.as_slice()
                && sheet_node(inverse, "rsnm") && flag(inverse, "ua") && !flag(inverse, "ra")
                && inverse.children.is_empty() && sheet_node(conflict, "rcft")
                && flag(conflict, "ua") && !flag(conflict, "ra")
                && id(inverse, "sheetId") == id(conflict, "sheetId")
                && let (Some(next), Some(original)) = (id(inverse, "rId"), id(conflict, "rId"))
            {
                inverse_ids.insert((log_id.to_owned(), next), original);
            }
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
                let tracks_source = cell_move.as_ref().is_some_and(|moved| cells_moved::tracks_source(node, moved));
                source_paths.push(tracks_source);
                let reversible_move = tracks_source && node.children.is_empty();
                entries.push(RevisionEntry {
                    log_id: log_id.into(),
                    revision_id,
                    address,
                    current_address: None,
                    cell_path: Vec::new(),
                    formula_owner_native_sheet_id: None,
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
        // Later cuts are expressed in the current coordinates of each sheet.
        // A disjoint cut leaves earlier rectangles and plain cell values intact.
        let mut cuts = BTreeMap::<u32, Vec<Cut>>::new();
        let mut renamed = BTreeSet::new();
        let mut captions = formulas::Captions::new(&self.review_captions, &self.review_labels);
        let mut remaining_axis_checks = 4_000_000usize;
        for (sequence, (entry, tracks_source)) in entries.iter_mut().zip(source_paths).rev().enumerate() {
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
                    let mut project = |owner: u32, range: RevisionRange| {
                        if unavailable.contains(&owner) { return None; }
                        let later = axis_changes.get(&owner).map(Vec::as_slice).unwrap_or_default();
                        let occupied = cuts.get(&owner).map(Vec::as_slice).unwrap_or_default();
                        let cost = later.len().checked_mul(2)?.checked_add(occupied.len())?;
                        remaining_axis_checks = remaining_axis_checks.checked_sub(cost)?;
                        let projected = Footprint::project(range, later, &mut remaining_axis_checks)?;
                        let free = match &projected {
                            Footprint::Whole(rect) => !occupied.iter().any(|cut| cut.intersects(rect)),
                            Footprint::Split { .. } => false,
                        };
                        Some((projected, free))
                    };
                    let source = project(moved.source_native_sheet_id, moved.source);
                    let destination = project(sheet, moved.destination);
                    moved.locations_current = false;
                    if let (Some((from, free_from)), Some((to, free_to))) = (source, destination) {
                        let original_from = Some(moved.source);
                        let original_to = Some(moved.destination);
                        let later_axes = axis_changes.get(&sheet).map_or(0, Vec::len);
                        if let (Footprint::Whole(source), Footprint::Whole(target)) = (&from, &to)
                            && free_from && free_to
                        {
                            moved.source = *source;
                            moved.destination = *target;
                            moved.locations_current = true;
                        }
                        let forward = tracks_source.then(|| (sheet, to.clone()));
                        if moved.source_native_sheet_id == sheet {
                            cuts.entry(sheet).or_default().push(Cut {
                                sequence, later_axes, original_from, original_to,
                                from: Some(from), to: Some(to),
                                forward,
                            });
                        } else {
                            cuts.entry(moved.source_native_sheet_id).or_default().push(Cut {
                                sequence, original_from, original_to: None,
                                later_axes: axis_changes.get(&moved.source_native_sheet_id).map_or(0, Vec::len),
                                from: Some(from), to: None,
                                forward,
                            });
                            cuts.entry(sheet).or_default().push(Cut {
                                sequence, later_axes, original_from: None, original_to,
                                from: None, to: Some(to), forward: None,
                            });
                        }
                    } else {
                        unavailable.insert(moved.source_native_sheet_id);
                        unavailable.insert(sheet);
                    }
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

                } else {
                    unavailable.insert(sheet);
                }
            }
            let changes = axis_changes.get(&sheet).map(Vec::as_slice).unwrap_or_default();
            let context = formulas::Context {
                owner: sheet,
                captions: &captions,
                axes: &axis_changes,
                cuts: &cuts,
                unavailable: &unavailable,
                restored: None,
            };
            if entry.kind == "rrc" {
                if let Some(change) = &mut entry.row_column
                    && changes.len() < 2048
                {
                    // Moving cells cannot move a whole row/column header. Keep
                    // navigation even if reversing the band would break a cut.
                    if !unavailable.contains(&sheet) && changes.len() <= remaining_axis_checks {
                        remaining_axis_checks -= changes.len();
                        change.current_interval = axis::migrate_interval(change, changes.iter().rev());
                    }
                    entry.can_reject = entry.can_reject
                        && change.independent_of_moves(cuts.get(&sheet).map(Vec::as_slice).unwrap_or_default(), &mut remaining_axis_checks)
                        && change.project_snapshots(changes, &context, &mut remaining_axis_checks).is_some();
                    axis_changes.entry(sheet).or_default().push(change.without_cells());
                } else {
                    entry.can_reject = false;
                    unavailable.insert(sheet);
                }
            } else if entry.kind == "rsnm" {
                captions.rewind(sheet, entry.sheet_rename.as_ref());
                renamed.insert(sheet);
            } else if entry.kind == "rcc" {
                let mut owner_moves = Vec::new();
                if !unavailable.contains(&sheet) && changes.len() <= remaining_axis_checks {
                    remaining_axis_checks -= changes.len();
                    if let Some((address, path)) = entry.address.as_deref()
                        .and_then(|address| axis::migrate(address, changes.iter().rev()))
                        .and_then(|address| Cut::follow(sheet, address, &cuts, &mut owner_moves, &mut remaining_axis_checks))
                    {
                        entry.current_address = Some(address);
                        entry.cell_path = path;
                    }
                }
                let owner = entry.cell_path.last().map_or(sheet, |point| point.native_sheet_id);
                let has_formula = entry
                    .before
                    .as_ref()
                    .is_some_and(|cell| cell.formula.is_some())
                    || entry
                        .after
                        .as_ref()
                        .is_some_and(|cell| cell.formula.is_some());
                entry.can_reject &= entry.current_address.as_ref().is_some_and(|address| {
                    touched.insert((owner, address.clone()))
                });
                if has_formula && entry.can_reject {
                    entry.can_reject = axis_changes.is_empty() && cuts.is_empty() && unavailable.is_empty()
                        && renamed.is_empty()
                        || formulas::project_pair(entry, &context, &owner_moves, owner, &mut remaining_axis_checks).is_some();
                }
            }
            if entry.can_reject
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
        mark_rename_chains(&mut entries, &inverse_ids);
        self.entries = entries;
        Ok(())
    }

    /// Persist accepted IDs and append compensating records for rejected edits.
    pub fn apply_review_decisions(&mut self, sheet_ids: &[u32]) -> Result<(), String> {
        if self.decisions.is_empty() {
            return Ok(());
        }
        self.populate_review_entries()?;
        // The writer receives the workbook AFTER pending changes. Native
        // records, however, must first be interpreted at the end of the log.
        // Recover that catalog from authentic rsnm records, never UI labels.
        let mut log_captions = self.review_captions.clone();
        let mut log_labels = self.review_labels.clone();
        let mut rewound = false;
        let known_sheets: BTreeSet<_> = log_captions.values().copied().collect();
        let renames = self.entries.iter().filter(|entry| entry.sheet_rename.is_some())
            .map(|entry| ((entry.log_id.as_str(), entry.revision_id), entry)).collect::<BTreeMap<_, _>>();
        for decision in self.decisions.iter().rev().filter(|item| item.action == DecisionAction::Reject) {
            let Some(record) = renames.get(&(decision.log_id.as_str(), decision.revision_id)) else { continue; };
            let Some(rename) = &record.sheet_rename else { continue; };
            let id = record.native_sheet_id.ok_or("Missing worksheet for XLSX rename decision")?;
            if !known_sheets.contains(&id) { continue; }
            let previous = rename.previous_name.to_lowercase();
            let current = rename.current_name.to_lowercase();
            if log_captions.get(&current) == Some(&id) {
                if current == previous && log_labels.get(&id) == Some(&rename.previous_name) {
                    log_labels.insert(id, rename.current_name.clone());
                    rewound = true;
                }
                continue;
            }
            if log_captions.remove(&previous) != Some(id) || log_captions.insert(current, id).is_some() {
                return Err("Conflicting worksheet captions in XLSX rename decision".into());
            }
            log_labels.insert(id, rename.current_name.clone());
            rewound = true;
        }
        if rewound {
            std::mem::swap(&mut self.review_captions, &mut log_captions);
            std::mem::swap(&mut self.review_labels, &mut log_labels);
            let populated = self.populate_review_entries();
            std::mem::swap(&mut self.review_captions, &mut log_captions);
            std::mem::swap(&mut self.review_labels, &mut log_labels);
            populated?;
        }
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
        let mut returns = Vec::<ReviewReturn>::new();
        let mut return_axes = BTreeMap::<u32, Vec<RevisionAxisChange>>::new();
        let mut return_cuts = BTreeMap::<u32, Vec<Cut>>::new();
        let captions = formulas::Captions::new(&log_captions, &log_labels);
        let mut returned_captions = BTreeMap::<String, String>::new();
        let mut rename_order = BTreeMap::<u32, Vec<(String, u32)>>::new();
        let mut log_names = BTreeMap::<u32, String>::new();
        for entry in &self.entries {
            if let (Some(sheet), Some(rename)) = (entry.native_sheet_id, &entry.sheet_rename)
                && entry.can_reject
            {
                rename_order.entry(sheet).or_default().push((entry.log_id.clone(), entry.revision_id));
                log_names.insert(sheet, rename.current_name.to_lowercase());
            }
        }
        let mut live_names = log_captions.clone();
        let mut remaining_checks = 4_000_000usize;
        for decision in &self.decisions {
            let entry = self
                .entries
                .iter_mut()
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
            if !entry.can_reject || !valid_session(decision) {
                return Err("XLSX revision has no reversible snapshot or valid reviewer".into());
            }
            let sheet = entry
                .native_sheet_id
                .filter(|id| live_sheets.contains(id))
                .ok_or("XLSX decision refers to a removed worksheet")?;
            if entry.cell_path.iter().any(|point| !live_sheets.contains(&point.native_sheet_id)) {
                return Err("XLSX cell decision refers to a removed worksheet".into());
            }
            let mut sheet = entry.cell_path.last().map_or(sheet, |point| point.native_sheet_id);
            // The persisted log is authoritative. Replay pending inverse cuts in
            // publication order before emitting any later cell compensation.
            if entry.kind == "rcc" && !returns.is_empty() {
                let (mut row, mut col) = entry.current_address.as_deref().and_then(axis::address)
                    .ok_or("Missing XLSX cell location after review")?;
                let has_formula = [&entry.before, &entry.after].iter()
                    .any(|snapshot| snapshot.as_ref().is_some_and(|cell| cell.formula.is_some()));
                let initial_owner = sheet;
                let mut owner_moves = Vec::new();
                remaining_checks = remaining_checks.checked_sub(returns.len())
                    .ok_or("XLSX review move projection budget exceeded")?;
                for (index, step) in returns.iter().enumerate() {
                    let (owner, from, target, to) = match step {
                        ReviewReturn::Axis(id, change) => {
                            if *id == sheet {
                                let value = axis::cell_address(row, col).ok_or("Invalid XLSX return address")?;
                                (row, col) = axis::migrate(&value, [change]).as_deref().and_then(axis::address)
                                    .ok_or("XLSX review would restore a removed cell")?;
                            }
                            continue;
                        }
                        ReviewReturn::Move(owner, from, target, to) => (*owner, *from, *target, *to),
                    };
                    if sheet == owner && from.covers(row, col) {
                        if owner != target { owner_moves.push(usize::MAX - (index + 1)); }
                        row = to.start_row + (row - from.start_row);
                        col = to.start_col + (col - from.start_col);
                        sheet = target;
                    } else if sheet == target && to.covers(row, col) {
                        return Err("XLSX review would restore an overwritten cell".into());
                    }
                }
                if has_formula {
                    let context = formulas::Context {
                        owner: initial_owner, captions: &captions, axes: &return_axes,
                        cuts: &return_cuts, unavailable: &BTreeSet::new(), restored: None,
                    };
                    formulas::project_pair(entry, &context, &owner_moves, sheet, &mut remaining_checks)
                        .ok_or("Cannot project XLSX formula through pending review moves")?;
                }
                entry.current_address = Some(axis::cell_address(row, col).ok_or("Invalid XLSX return address")?);
            }
            if let Some(moved) = &mut entry.cell_move {
                let project = |id: u32, range: RevisionRange| {
                    let later = return_axes.get(&id).map(Vec::as_slice).unwrap_or_default();
                    range.project(later).ok_or("XLSX review would split a returned move")
                };
                moved.source = project(moved.source_native_sheet_id, moved.source)?;
                moved.destination = project(sheet, moved.destination)?;
            }
            if !returns.is_empty() && let Some(axis) = &mut entry.row_column {
                let changes = return_axes.get(&sheet).map(Vec::as_slice).unwrap_or_default();
                let context = formulas::Context {
                    owner: sheet,
                    captions: &captions,
                    axes: &return_axes,
                    cuts: &return_cuts,
                    unavailable: &BTreeSet::new(),
                    restored: None,
                };
                axis.project_returned_band(changes, &context, &mut remaining_checks)
                    .ok_or("Cannot project XLSX restored band through pending review decisions")?;
            }
            if !returned_captions.is_empty() {
                let rewrite = |cell: &mut RevisionCell| {
                    if let Some(expression) = &mut cell.formula {
                        *expression = formulas::returned_names(expression, &returned_captions);
                    }
                };
                if let Some(old) = &mut entry.before { rewrite(old); }
                if let Some(new) = &mut entry.after { rewrite(new); }
                if let Some(axis) = &mut entry.row_column {
                    for item in &mut axis.removed_cells { rewrite(&mut item.cell); }
                }
            }
            if entry
                .cell_move
                .as_ref()
                .is_some_and(|record| !live_sheets.contains(&record.source_native_sheet_id))
            {
                return Err("XLSX move decision refers to a removed source worksheet".into());
            }
            if !originals.contains_key(&entry.log_id) {
                let part = self
                    .logs
                    .iter()
                    .find(|part| part.relationship_id == entry.log_id)
                    .ok_or("Missing XLSX review log")?;
                originals.insert(entry.log_id.clone(), root(&part.xml, "revisions")?);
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
            if let Some(rename) = &entry.sheet_rename {
                if rename_order.get_mut(&sheet).and_then(Vec::pop) != Some((entry.log_id.clone(), entry.revision_id)) {
                    return Err("XLSX rename is not the latest reversible name for its sheet".into());
                }
                if known_sheets.contains(&sheet) {
                    let current = rename.current_name.to_lowercase();
                    let previous = rename.previous_name.to_lowercase();
                    if live_names.remove(&current) != Some(sheet) || live_names.insert(previous, sheet).is_some() {
                        return Err("XLSX rename would replace another worksheet".into());
                    }
                }
                // All snapshots were projected to log-end names. Key by that
                // identity even if a different sheet later reuses a caption.
                returned_captions.insert(log_names[&sheet].clone(), rename.previous_name.clone());
            }
            if let Some(axis) = &entry.row_column {
                let start = axis.current_interval.as_ref().ok_or("Missing XLSX inverse interval")?.start;
                let action = match axis.action {
                    RevisionAxisAction::InsertRow => RevisionAxisAction::DeleteRow,
                    RevisionAxisAction::DeleteRow => RevisionAxisAction::InsertRow,
                    RevisionAxisAction::InsertCol => RevisionAxisAction::DeleteCol,
                    RevisionAxisAction::DeleteCol => RevisionAxisAction::InsertCol,
                };
                let change = RevisionAxisChange {
                    action, start, end: start + (axis.end - axis.start), current_interval: None,
                    removed_cells: Vec::new(),
                };
                if let Some(cuts) = return_cuts.get_mut(&sheet) {
                    for cut in cuts { cut.later_axes += 1; }
                }
                return_axes.entry(sheet).or_default().insert(0, change.without_cells());
                returns.push(ReviewReturn::Axis(sheet, change));
            }
            if let Some(moved) = &entry.cell_move {
                let target = moved.source_native_sheet_id;
                returns.push(ReviewReturn::Move(sheet, moved.destination, target, moved.source));
                // transport() visits the vector from the back, in log order.
                let sequence = usize::MAX - returns.len();
                return_cuts.entry(sheet).or_default().insert(0,
                    Cut::returned(sequence, sheet, moved.destination, target, moved.source));
                if target != sheet {
                    return_cuts.entry(target).or_default().insert(0, Cut {
                        sequence, later_axes: 0, original_from: None, original_to: Some(moved.source),
                        from: None, to: Some(Footprint::Whole(moved.source)), forward: None,
                    });
                }
            }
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
        let from = original.attribute_ns("", "destination")
            .and_then(|value| moved.destination.address_for_inverse(value))
            .ok_or("Missing or incompatible move destination")?;
        let to = moved.source.address_for_inverse(&moved.source_address)
            .ok_or("Missing or incompatible move source")?;
        inverse.set_attr("source", from);
        inverse.set_attr("destination", to);
    } else if let Some(axis) = &entry.row_column {
        inverse.set_attr("sId", sheet.to_string());
        inverse.set_attr("action", axis.action.inverse());
        inverse.set_attr(
            "ref",
            original
                .attribute_ns("", "ref")
                .and_then(|reference| axis.inverse_reference(reference))
                .ok_or("Missing structural revision reference")?,
        );
        for (index, child) in original.children.iter().filter(|node| sheet_node(node, "rcc")).enumerate() {
            let address = axis.removed_cells.get(index)
                .and_then(|snapshot| axis::cell_address(snapshot.row, snapshot.column))
                .ok_or("Missing structural revision snapshot")?;
            let mut restored = Element::new(namespace, "rcc");
            restored.set_attr("sId", sheet.to_string());
            for (old, new) in [("nc", "oc"), ("oc", "nc")] {
                if let Some(cell) = child.child(old) {
                    let mut cell = child.detached_child(cell);
                    cell.name = new.into();
                    cell.qualified_name = new.into();
                    cell.set_attr("r", &address);
                    let snapshot = axis.removed_cells.get(index).map(|item| &item.cell);
                    formulas::write(&mut cell, snapshot)?;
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
                let snapshot = if original_name == "oc" {
                    entry.before.as_ref()
                } else {
                    entry.after.as_ref()
                };
                formulas::write(&mut cell, snapshot)?;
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

#[cfg(test)]
mod moved_cell_tests {
    use super::{RevisionEntry, WorkbookRevisions};

    fn read(records: &str) -> Vec<RevisionEntry> {
        history(records).entries
    }

    fn history(records: &str) -> WorkbookRevisions {
        let headers = r#"<headers xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><header r:id="session"/></headers>"#;
        let log = format!(r#"<revisions xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{records}</revisions>"#);
        let mut revisions: WorkbookRevisions = serde_json::from_value(serde_json::json!({
            "version": 1, "sheets": [], "headers": headers,
            "logs": [{"relationshipId": "session", "xml": log}]
        })).unwrap();
        revisions.populate_review_entries().unwrap();
        revisions
    }

    fn reject_in_order(revisions: &mut WorkbookRevisions, order: &[u32]) {
        for &revision_id in order {
            revisions.decisions.push(super::Decision {
                log_id: "session".into(), revision_id, action: super::DecisionAction::Reject,
                actor: "Reviewer".into(), date_time: "2026-12-13T15:00:00Z".into(),
                guid: format!("{{11111111-2222-4333-8444-{revision_id:012}}}"),
            });
        }
    }

    #[test]
    fn review_projects_inverse_cuts_and_operands_in_decision_order() {
        for order in [[3, 2, 1], [2, 3, 1]] {
            let mut revisions = history(r#"
                <rcc rId="1" sId="37"><oc r="K8"><f>$A5+1</f></oc><nc r="K8"><f>A5+2</f></nc></rcc>
                <rm rId="2" sheetId="37" source="A5" destination="C7"/>
                <rrc rId="3" sId="37" action="deleteRow" ref="A2:XFD2"/>"#);
            reject_in_order(&mut revisions, &order);
            revisions.apply_review_decisions(&[37]).unwrap();
            let movement = &revisions.logs[if order[0] == 3 { 2 } else { 1 }].xml;
            let (from, to) = if order[0] == 3 { ("C7", "A5") } else { ("C6", "A4") };
            assert!(movement.contains(&format!(r#"source="{from}""#)));
            assert!(movement.contains(&format!(r#"destination="{to}""#)));
            revisions.populate_review_entries().unwrap();
            let cell = revisions.entries.last().unwrap();
            assert_eq!(cell.current_address.as_deref(), Some("K8"));
            assert_eq!(cell.before.as_ref().unwrap().formula.as_deref(), Some("=A5+2"));
            assert_eq!(cell.after.as_ref().unwrap().formula.as_deref(), Some("=$A5+1"));
        }
    }

    #[test]
    fn same_axis_reviews_rebase_deleted_rows_in_both_decision_orders() {
        for order in [[2, 1], [1, 2]] {
            let mut revisions = history(r#"
                <rrc rId="1" sId="37" action="deleteRow" ref="A6:XFD7">
                  <rcc sId="37"><oc r="B7"><f>A5+1</f></oc></rcc></rrc>
                <rrc rId="2" sId="37" action="deleteRow" ref="A2:XFD2">
                  <rcc sId="37"><oc r="C2"><f>A5+A6</f></oc></rcc></rrc>"#);
            reject_in_order(&mut revisions, &order);
            revisions.apply_review_decisions(&[37]).unwrap();
            let rows = &revisions.logs[if order[0] == 2 { 2 } else { 1 }].xml;
            let first = &revisions.logs[if order[0] == 2 { 1 } else { 2 }].xml;
            assert!(first.contains(r#"ref="A2:XFD2""#));
            if order[0] == 2 {
                assert!(rows.contains(r#"ref="A6:XFD7""#));
                assert!(rows.contains(r#"r="B7""#));
                assert!(rows.contains("A5+1"));
                assert!(first.contains("A5+A6"));
            } else {
                assert!(rows.contains(r#"ref="A5:XFD6""#));
                assert!(rows.contains(r#"r="B6""#));
                assert!(rows.contains("A4+1"));
                assert!(first.contains("A5+A8"));
            }
        }
    }

    #[test]
    fn a_returned_column_shifts_an_intact_insert_but_cannot_disambiguate_equal_gaps() {
        let mut revisions = history(r#"
            <rrc rId="1" sId="37" action="insertCol" ref="E1:F1048576"/>
            <rrc rId="2" sId="37" action="deleteCol" ref="B1:B1048576"/>"#);
        reject_in_order(&mut revisions, &[2, 1]);
        revisions.apply_review_decisions(&[37]).unwrap();
        let xml = &revisions.logs.last().unwrap().xml;
        assert!(xml.contains(r#"ref="E1:F1048576""#));
        assert!(xml.contains(r#"action="deleteCol""#));

        let mut ambiguous = history(r#"
            <rrc rId="1" sId="37" action="deleteCol" ref="F1:F1048576"/>
            <rrc rId="2" sId="37" action="deleteCol" ref="E1:E1048576"/>"#);
        reject_in_order(&mut ambiguous, &[1, 2]);
        assert!(ambiguous.apply_review_decisions(&[37]).is_err());
    }

    #[test]
    fn restored_column_snapshots_follow_a_returned_row() {
        let mut revisions = history(r#"
            <rrc rId="1" sId="37" action="deleteCol" ref="B1:B1048576">
              <rcc sId="37"><oc r="B6"><f>A5+1</f></oc></rcc></rrc>
            <rrc rId="2" sId="37" action="deleteRow" ref="A2:XFD2"/>"#);
        reject_in_order(&mut revisions, &[2, 1]);
        revisions.apply_review_decisions(&[37]).unwrap();
        let xml = &revisions.logs.last().unwrap().xml;
        assert!(xml.contains(r#"r="B6""#));
        assert!(xml.contains("A5+1"));
    }

    #[test]
    fn shifted_local_formula_pair_is_written_to_the_inverse_session() {
        let mut revisions = history(r#"
            <rcc rId="1" sId="37"><oc r="D5"><f>SUM($A1:B$4)+LEN(&quot;A3&quot;)</f></oc>
              <nc r="D5"><f>SUM($B:$C,2:$5)</f></nc></rcc>
            <rrc rId="2" sId="37" action="insertRow" ref="A2:XFD2"/>
            <rrc rId="3" sId="37" action="insertCol" ref="B1:B1048576"/>"#);
        let cell = &revisions.entries[0];
        assert!(cell.can_reject);
        assert_eq!(cell.current_address.as_deref(), Some("E6"));
        assert_eq!(cell.before.as_ref().unwrap().formula.as_deref(),
            Some(r#"=SUM($A1:C$5)+LEN("A3")"#));
        assert_eq!(cell.after.as_ref().unwrap().formula.as_deref(), Some("=SUM($C:$D,3:$6)"));
        revisions.decisions.push(super::Decision {
            log_id: "session".into(), revision_id: 1, action: super::DecisionAction::Reject,
            actor: "Reviewer".into(), date_time: "2026-12-13T10:00:00Z".into(),
            guid: "{11111111-2222-4333-8444-555555555555}".into(),
        });
        revisions.apply_review_decisions(&[37]).unwrap();
        revisions.populate_review_entries().unwrap();
        let inverse = revisions.entries.last().unwrap();
        assert_eq!(inverse.after.as_ref().unwrap().formula.as_deref(),
            Some(r#"=SUM($A1:C$5)+LEN("A3")"#));
        assert_eq!(inverse.before.as_ref().unwrap().formula.as_deref(), Some("=SUM($C:$D,3:$6)"));
    }

    #[test]
    fn deleted_formula_band_lifts_later_coordinates_over_the_gap() {
        let rows = read(r#"
            <rrc rId="1" sId="37" action="deleteRow" ref="A3:XFD3">
              <rcc sId="37"><oc r="C3"><f>A3+$B$5</f></oc></rcc>
            </rrc>
            <rrc rId="2" sId="37" action="insertRow" ref="A4:XFD4"/>
            <rrc rId="3" sId="37" action="insertCol" ref="A1:A1048576"/>"#);
        assert!(rows[0].can_reject);
        let snapshot = &rows[0].row_column.as_ref().unwrap().removed_cells[0];
        assert_eq!((snapshot.row, snapshot.column), (2, 3));
        assert_eq!(snapshot.cell.formula.as_deref(), Some("=B3+$C$6"));
    }

    #[test]
    fn lost_endpoint_does_not_publish_a_partially_migrated_pair() {
        let rows = read(r#"
            <rcc rId="1" sId="37"><oc r="D5"><f>A4</f></oc><nc r="D5"><f>B2</f></nc></rcc>
            <rrc rId="2" sId="37" action="deleteRow" ref="A2:XFD2"/>"#);
        assert!(!rows[0].can_reject);
        assert_eq!(rows[0].before.as_ref().unwrap().formula.as_deref(), Some("=A4"));
    }

    #[test]
    fn cross_sheet_cut_projects_each_leg_and_writes_the_compensation_to_the_final_sheet() {
        let mut revisions = history(r#"
            <rcc rId="1" sId="37"><oc r="B1"><v>3</v></oc><nc r="B1"><v>9</v></nc></rcc>
            <rm rId="2" sourceSheetId="37" sheetId="42" source="A1:B1" destination="C3:D3"/>
            <rrc rId="3" sId="42" action="insertRow" ref="A2:XFD2"/>
            <rm rId="4" sourceSheetId="42" sheetId="50" source="D4" destination="F2"/>"#);
        let cell = &revisions.entries[0];
        assert!(cell.can_reject);
        assert_eq!(cell.native_sheet_id, Some(37));
        assert_eq!(cell.current_address.as_deref(), Some("F2"));
        assert_eq!(cell.cell_path.iter().map(|p| (p.native_sheet_id, p.address.as_str())).collect::<Vec<_>>(),
            vec![(37, "B1"), (42, "D4"), (50, "F2")]);
        revisions.decisions.push(super::Decision {
            log_id: "session".into(), revision_id: 1, action: super::DecisionAction::Reject,
            actor: "Reviewer".into(), date_time: "2026-12-12T10:00:00Z".into(),
            guid: "{11111111-2222-4333-8444-555555555555}".into(),
        });
        revisions.apply_review_decisions(&[37, 42, 50]).unwrap();
        revisions.populate_review_entries().unwrap();
        let inverse = revisions.entries.last().unwrap();
        assert_eq!(inverse.native_sheet_id, Some(50));
        assert_eq!(inverse.address.as_deref(), Some("F2"));
        assert_eq!(inverse.after.as_ref().unwrap().value.as_f64(), Some(3.0));
    }

    #[test]
    fn destination_snapshot_preserves_the_source_path_but_cannot_be_undone_as_a_plain_move() {
        let rows = read(r#"
            <rcc rId="1" sId="37"><oc r="B1"><v>2</v></oc><nc r="B1"><v>9</v></nc></rcc>
            <rcc rId="2" sId="42"><nc r="D3"><v>7</v></nc></rcc>
            <rm rId="3" sourceSheetId="37" sheetId="42" source="A1:B1" destination="C3:D3">
              <rcc sId="42"><oc r="D3"><v>7</v></oc><nc r="D3"><v>9</v></nc></rcc>
            </rm>
            <rrc rId="4" sId="42" action="insertRow" ref="A2:XFD2"/>"#);
        assert_eq!(rows[0].current_address.as_deref(), Some("D4"));
        assert_eq!(rows[0].cell_path.last().unwrap().native_sheet_id, 42);
        assert!(rows[0].can_reject);
        assert!(rows[1].current_address.is_none() && !rows[1].can_reject);
        assert!(rows[2].cell_move.as_ref().unwrap().locations_current);
        assert!(!rows[2].can_reject);
    }

    #[test]
    fn malformed_move_snapshots_never_route_the_origin_to_a_new_owner() {
        for children in [
            r#"<rcc sId="37"><oc r="C3"/></rcc>"#,
            r#"<rcc><oc r="C3"/></rcc><rcc><oc r="C3"/></rcc>"#,
            r#"<rcc><oc r="C4"/></rcc>"#,
            r#"<rcc><oc r="C3"/><nc r="D3"/></rcc>"#,
        ] {
            let rows = read(&format!(r#"
                <rcc rId="1" sId="37"><nc r="A1"><v>9</v></nc></rcc>
                <rm rId="2" sourceSheetId="37" sheetId="42" source="A1:B1" destination="C3:D3">{children}</rm>"#));
            assert!(rows[0].current_address.is_none());
            assert!(!rows[0].can_reject && !rows[1].can_reject);
        }
    }

    #[test]
    fn unrelated_cuts_allow_only_provably_disjoint_formula_areas() {
        let rows = read(r#"
            <rcc rId="1" sId="37"><nc r="K5"><f>SUM(F1:G4,$H:$H)+LEN("[A1]")</f></nc></rcc>
            <rcc rId="2" sId="37"><nc r="K6"><f>SUM(E4:D3)</f></nc></rcc>
            <rcc rId="3" sId="37"><nc r="K7"><f>SUM(1:1)</f></nc></rcc>
            <rcc rId="4" sId="37"><nc r="K8"><f>SUM(B:B)</f></nc></rcc>
            <rcc rId="5" sId="37"><nc r="K9"><f>_xlfn.Indirect ("A1")</f></nc></rcc>
            <rcc rId="6" sId="37"><nc r="K10"><f>OFFSET(F1,0,-5)</f></nc></rcc>
            <rm rId="7" sheetId="37" source="A1:B1" destination="C3:D3"/>"#);
        assert!(rows[0].can_reject);
        assert!(rows[1..6].iter().all(|entry| !entry.can_reject));
    }

    #[test]
    fn axis_navigation_survives_a_later_cut_but_rejection_requires_independent_cells() {
        let entries = read(r#"
            <rrc rId="1" sId="37" action="insertRow" ref="A4:XFD4"/>
            <rrc rId="2" sId="37" action="insertCol" ref="D1:D1048576"/>
            <rm rId="3" sheetId="37" source="A4:B4" destination="E5:F5"/>
            <rrc rId="4" sId="37" action="insertRow" ref="A2:XFD2"/>"#);
        let current = |index: usize| entries[index].row_column.as_ref().unwrap().current_interval.as_ref().unwrap().start;
        assert_eq!(current(0), 4);
        assert_eq!(current(1), 3);
        assert!(!entries[0].can_reject);
        assert!(entries[1].can_reject);
    }

    #[test]
    fn insertion_at_a_deleted_gap_must_not_split_a_later_destination() {
        for (destination, can_reject) in [("D3:D5", false), ("D6:D8", true)] {
            let rows = read(&format!(r#"
                <rrc rId="1" sId="37" action="deleteRow" ref="A4:XFD4">
                    <rcc sId="37"><oc r="B4"><v>12</v></oc></rcc>
                </rrc>
                <rm rId="2" sheetId="37" source="A7:A9" destination="{destination}"/>"#));
            assert!(rows[0].row_column.as_ref().unwrap().current_interval.is_some());
            assert_eq!(rows[0].can_reject, can_reject);
        }
    }

    #[test]
    fn formula_in_a_moved_cell_follows_operands_within_the_same_sheet() {
        let rows = read(r#"
            <rcc rId="1" sId="37"><nc r="A1"><f>$H1+20</f></nc></rcc>
            <rcc rId="2" sId="37"><nc r="A2"><f>A1+1</f></nc></rcc>
            <rcc rId="3" sId="37"><nc r="A3"><f>$H1+20</f></nc></rcc>
            <rm rId="4" sheetId="37" source="A1:A2" destination="C5:C6"/>
            <rm rId="5" sourceSheetId="37" sheetId="42" source="A3" destination="B2"/>
            <rrc rId="6" sId="37" action="insertCol" ref="F1:F1048576"/>"#);
        assert_eq!(rows[0].current_address.as_deref(), Some("C5"));
        assert_eq!(rows[0].after.as_ref().unwrap().formula.as_deref(), Some("=$I1+20"));
        assert_eq!(rows[1].after.as_ref().unwrap().formula.as_deref(), Some("=C5+1"));
        assert!(rows[0].can_reject && rows[1].can_reject && !rows[2].can_reject);
    }

    #[test]
    fn restored_formulas_check_later_moves_on_the_preinsertion_axis() {
        for (formula, allowed) in [("C4", true), ("C5", true), ("C6", true), ("SUM(C4:C6)", false), ("C8", false)] {
            let rows = read(&format!(r#"
                <rrc rId="1" sId="37" action="deleteRow" ref="A4:XFD4">
                    <rcc sId="37"><oc r="B4"><f>{formula}</f></oc></rcc>
                </rrc>
                <rm rId="2" sheetId="37" source="C5" destination="C7"/>"#));
            assert_eq!(rows[0].can_reject, allowed, "{formula}");
            if formula == "C6" {
                let restored = &rows[0].row_column.as_ref().unwrap().removed_cells[0];
                assert_eq!(restored.cell.formula.as_deref(), Some("=C8"));
            }
        }
    }

    #[test]
    fn disjoint_moves_keep_other_blocks_reversible() {
        let rows = read(r#"
            <rcc rId="1" sId="37"><oc r="K5"><v>3</v></oc><nc r="K5"><v>9</v></nc></rcc>
            <rm rId="2" sheetId="37" source="A1:B1" destination="C3:D3"/>
            <rm rId="3" sheetId="37" source="A8:B8" destination="C8:D8"/>"#);
        assert_eq!(rows[0].current_address.as_deref(), Some("K5"));
        assert!(rows.iter().all(|row| row.can_reject));
        assert!(rows[1].cell_move.as_ref().unwrap().locations_current);
    }

    #[test]
    fn chained_cuts_follow_values_but_not_overwritten_cells_or_stale_rectangles() {
        let rows = read(r#"
            <rcc rId="1" sId="37"><nc r="B1"><v>9</v></nc></rcc>
            <rcc rId="2" sId="37"><nc r="D3"><v>8</v></nc></rcc>
            <rm rId="3" sheetId="37" source="A1:B1" destination="C3:D3"/>
            <rm rId="4" sheetId="37" source="D3" destination="E8"/>"#);
        assert_eq!(rows[0].current_address.as_deref(), Some("E8"));
        assert!(rows[0].can_reject);
        assert!(rows[1].current_address.is_none() && !rows[1].can_reject);
        assert!(!rows[2].cell_move.as_ref().unwrap().locations_current);
        assert!(!rows[2].can_reject && rows[3].can_reject);
    }

    #[test]
    fn overlapping_cut_follows_source_and_checks_final_value_conflicts() {
        let rows = read(r#"
            <rcc rId="1" sId="37"><nc r="B1"><v>9</v></nc></rcc>
            <rm rId="2" sheetId="37" source="A1:B1" destination="B1:C1"/>
            <rcc rId="3" sId="37"><nc r="C1"><v>7</v></nc></rcc>"#);
        assert_eq!(rows[0].current_address.as_deref(), Some("C1"));
        assert!(!rows[0].can_reject && !rows[1].can_reject);
    }
    #[test]
    fn deleted_band_restores_each_snapshot_on_both_current_axes() {
        let mut revisions = history(r#"
            <rrc rId="1" sId="37" action="deleteRow" ref="A4:XFD5">
              <rcc sId="37"><oc r="B5"><v>7</v></oc><nc r="B5"/></rcc>
            </rrc>
            <rrc rId="2" sId="37" action="insertRow" ref="A2:XFD2"/>
            <rrc rId="3" sId="37" action="insertCol" ref="A1:A1048576"/>"#);
        let deleted = &revisions.entries[0];
        assert!(deleted.can_reject);
        let cell = &deleted.row_column.as_ref().unwrap().removed_cells[0];
        assert_eq!((cell.row, cell.column), (5, 2));
        revisions.decisions.push(super::Decision {
            log_id: "session".into(), revision_id: 1, action: super::DecisionAction::Reject,
            actor: "Reviewer".into(), date_time: "2026-12-12T10:00:00Z".into(),
            guid: "{11111111-2222-4333-8444-555555555555}".into(),
        });
        revisions.apply_review_decisions(&[37]).unwrap();
        let log = &revisions.logs.last().unwrap().xml;
        assert!(log.contains("A5:XFD6"));
        assert_eq!(log.matches("r=\"C6\"").count(), 2);
    }

    #[test]
    fn relocated_insert_checks_later_writes_and_missing_snapshot_columns() {
        let rows = read(r#"
            <rrc rId="1" sId="37" action="insertRow" ref="A4:XFD4"/>
            <rrc rId="2" sId="37" action="insertRow" ref="A2:XFD2"/>
            <rcc rId="3" sId="37"><nc r="C5"><v>9</v></nc></rcc>"#);
        assert!(!rows[0].can_reject);
        let rows = read(r#"
            <rrc rId="1" sId="37" action="deleteCol" ref="D1:D1048576">
              <rcc sId="37"><oc r="D5"><v>7</v></oc></rcc>
            </rrc>
            <rrc rId="2" sId="37" action="deleteRow" ref="A5:XFD5"/>"#);
        assert!(!rows[0].can_reject);
    }

    #[test]
    fn consecutive_move_and_value_rejections_remain_on_the_original_sheet() {
        let mut revisions = history(r#"
            <rcc rId="1" sId="37"><oc r="B1"><v>3</v></oc><nc r="B1"><v>9</v></nc></rcc>
            <rm rId="2" sourceSheetId="37" sheetId="42" source="A1:B1" destination="C3:D3"/>"#);
        for revision_id in [2, 1] {
            revisions.decisions.push(super::Decision {
                log_id: "session".into(), revision_id, action: super::DecisionAction::Reject,
                actor: "Reviewer".into(), date_time: "2026-12-12T10:00:00Z".into(),
                guid: format!("{{11111111-2222-4333-8444-{revision_id:012}}}"),
            });
        }
        revisions.apply_review_decisions(&[37, 42]).unwrap();
        revisions.populate_review_entries().unwrap();
        let inverse = revisions.entries.last().unwrap();
        assert_eq!(inverse.native_sheet_id, Some(37));
        assert_eq!(inverse.address.as_deref(), Some("B1"));
        assert_eq!(revisions.entries[0].current_address.as_deref(), Some("B1"));
        assert_eq!(revisions.entries[0].cell_path.len(), 3);
    }

    #[test]
    fn split_cut_preserves_offsets_on_independently_edited_axes() {
        let rows = read(r#"
            <rcc rId="1" sId="37"><nc r="B3"><v>9</v></nc></rcc>
            <rcc rId="2" sId="42"><nc r="D7"><v>4</v></nc></rcc>
            <rm rId="3" sourceSheetId="37" sheetId="42" source="A1:B3" destination="C5:D7"/>
            <rrc rId="4" sId="37" action="insertRow" ref="A2:XFD2"/>
            <rrc rId="5" sId="42" action="insertRow" ref="A6:XFD6"/>
            <rrc rId="6" sId="42" action="insertCol" ref="D1:D1048576"/>"#);
        assert_eq!(rows[0].cell_path[0].address, "B4");
        assert_eq!(rows[0].cell_path[1].native_sheet_id, 42);
        assert_eq!(rows[0].current_address.as_deref(), Some("E8"));
        assert!(rows[0].can_reject);
        assert!(rows[1].current_address.is_none());
        assert!(!rows[2].cell_move.as_ref().unwrap().locations_current);
        assert!(!rows[2].can_reject);
    }

    #[test]
    fn deleted_destination_only_invalidates_missing_offsets() {
        let rows = read(r#"
            <rcc rId="1" sId="37"><nc r="A2"><v>7</v></nc></rcc>
            <rcc rId="2" sId="37"><nc r="A3"><v>9</v></nc></rcc>
            <rcc rId="3" sId="42"><nc r="F9"><v>4</v></nc></rcc>
            <rm rId="4" sourceSheetId="37" sheetId="42" source="A1:A3" destination="C5:C7"/>
            <rrc rId="5" sId="42" action="deleteRow" ref="A6:XFD6"/>
            <rm rId="6" sheetId="42" source="C6" destination="D9"/>"#);
        assert!(rows[0].current_address.is_none() && !rows[0].can_reject);
        assert_eq!(rows[1].cell_path[1].address, "C6");
        assert_eq!(rows[1].current_address.as_deref(), Some("D9"));
        assert_eq!(rows[2].current_address.as_deref(), Some("F8"));
        assert!(rows[1].can_reject && rows[2].can_reject);
    }
    #[test]
    fn qualified_formulas_use_the_named_sheets_axis_history_on_both_passes() {
        let mut revisions = history(r#"
            <rcc rId="1" sId="37"><oc r="D5"><f>SUM('O''Neil'!$A2:B$6)+D2</f></oc>
              <nc r="D5"><f>Data!D3</f></nc></rcc>
            <rrc rId="2" sId="42" action="insertRow" ref="A2:XFD2"/>
            <rrc rId="3" sId="50" action="deleteCol" ref="B1:B1048576"/>"#);
        revisions.sheets = vec![
            crate::workbook_revisions::SheetBinding::new("model-1".into(), 37),
            crate::workbook_revisions::SheetBinding::new("model-2".into(), 42),
            crate::workbook_revisions::SheetBinding::new("model-3".into(), 50),
        ];
        let captions = [("model-1", "Base"), ("model-2", "O'Neil"), ("model-3", "Data")];
        revisions.bind_review_captions(captions.into_iter());
        revisions.populate_review_entries().unwrap();
        let cell = &revisions.entries[0];
        assert!(cell.can_reject);
        assert_eq!(cell.before.as_ref().unwrap().formula.as_deref(),
            Some("=SUM('O''Neil'!$A3:B$7)+D2"));
        assert_eq!(cell.after.as_ref().unwrap().formula.as_deref(), Some("=Data!C3"));
        revisions.decisions.push(super::Decision {
            log_id: "session".into(), revision_id: 1, action: super::DecisionAction::Reject,
            actor: "Reviewer".into(), date_time: "2026-12-13T10:00:00Z".into(),
            guid: "{11111111-2222-4333-8444-555555555555}".into(),
        });
        revisions.apply_review_decisions(&[37, 42, 50]).unwrap();
        revisions.populate_review_entries().unwrap();
        let inverse = revisions.entries.last().unwrap();
        assert_eq!(inverse.after.as_ref().unwrap().formula.as_deref(),
            Some("=SUM('O''Neil'!$A3:B$7)+D2"));
    }

    fn bind_operand_sheets(history: &mut WorkbookRevisions) {
        history.sheets = vec![
            crate::workbook_revisions::SheetBinding::new("src".into(), 37),
            crate::workbook_revisions::SheetBinding::new("dst".into(), 42),
            crate::workbook_revisions::SheetBinding::new("third".into(), 50),
        ];
        history.bind_review_captions([("src", "Data"), ("dst", "O'Neil"), ("third", "Base")].into_iter());
        history.populate_review_entries().unwrap();
    }

    #[test]
    fn implicit_operands_follow_only_the_legs_shared_with_the_formula_cell() {
        let mut revisions = history(r#"
            <rcc rId="1" sId="37"><oc r="A1"><f>SUM($B1:B$2)+K1</f></oc>
              <nc r="A1"><f>B1+K1</f></nc></rcc>
            <rm rId="2" sourceSheetId="37" sheetId="42" source="A1:B2" destination="D5:E6"/>"#);
        bind_operand_sheets(&mut revisions);
        let row = &revisions.entries[0];
        assert!(row.can_reject);
        assert_eq!(row.formula_owner_native_sheet_id, Some(42));
        assert_eq!(row.before.as_ref().unwrap().formula.as_deref(), Some("=SUM($E5:E$6)+Data!K1"));
        assert_eq!(row.after.as_ref().unwrap().formula.as_deref(), Some("=E5+Data!K1"));
        reject_in_order(&mut revisions, &[2, 1]);
        revisions.apply_review_decisions(&[37, 42, 50]).unwrap();
        revisions.populate_review_entries().unwrap();
        let inverse = revisions.entries.last().unwrap();
        assert_eq!(inverse.after.as_ref().unwrap().formula.as_deref(), Some("=SUM($B1:B$2)+Data!K1"));
        assert_eq!(inverse.before.as_ref().unwrap().formula.as_deref(), Some("=B1+Data!K1"));
    }

    #[test]
    fn let_and_lambda_capture_rebased_operands_without_rebinding_names() {
        let mut revisions = history(r#"
            <rcc rId="1" sId="37"><oc r="A1"><f>LET(rate,B1,add,LAMBDA(n,n+rate),add(K1))</f></oc>
              <nc r="A1"><f>LET(rate,B1,rate+1)</f></nc></rcc>
            <rm rId="2" sourceSheetId="37" sheetId="42" source="A1:B1" destination="D5:E5"/>"#);
        assert!(!revisions.entries[0].can_reject);
        bind_operand_sheets(&mut revisions);
        let row = &revisions.entries[0];
        assert!(row.can_reject);
        assert_eq!(row.before.as_ref().unwrap().formula.as_deref(), Some("=LET(rate,E5,add,LAMBDA(n,n+rate),add(Data!K1))"));
        assert_eq!(row.after.as_ref().unwrap().formula.as_deref(), Some("=LET(rate,E5,rate+1)"));
        reject_in_order(&mut revisions, &[2, 1]);
        revisions.apply_review_decisions(&[37, 42, 50]).unwrap();
        revisions.populate_review_entries().unwrap();
        let inverse = revisions.entries.last().unwrap();
        assert_eq!(inverse.after.as_ref().unwrap().formula.as_deref(), Some("=LET(rate,B1,add,LAMBDA(n,n+rate),add(Data!K1))"));
        assert_eq!(inverse.before.as_ref().unwrap().formula.as_deref(), Some("=LET(rate,B1,rate+1)"));
    }

    #[test]
    fn separate_cross_sheet_legs_keep_the_qualification_even_after_reunion() {
        let mut revisions = history(r#"
            <rcc rId="1" sId="37"><oc r="A1"><f>B1+C1</f></oc><nc r="A1"><f>B1+2</f></nc></rcc>
            <rm rId="2" sourceSheetId="37" sheetId="42" source="A1:B1" destination="D5:E5"/>
            <rm rId="3" sourceSheetId="42" sheetId="37" source="D5:E5" destination="F2:G2"/>"#);
        bind_operand_sheets(&mut revisions);
        let row = &revisions.entries[0];
        assert!(row.can_reject);
        assert_eq!(row.formula_owner_native_sheet_id, Some(37));
        assert_eq!(row.before.as_ref().unwrap().formula.as_deref(), Some("=G2+Data!C1"));
        assert_eq!(row.after.as_ref().unwrap().formula.as_deref(), Some("=G2+2"));
    }

    #[test]
    fn operand_changes_sheet_at_the_cut_and_only_follows_subsequent_edits() {
        let mut revisions = history(r#"
            <rcc rId="1" sId="50"><oc r="K8"><f>SUM(Data!$B3:A$1)</f></oc>
              <nc r="K8"><f>Data!B3+1</f></nc></rcc>
            <rcc rId="2" sId="50"><nc r="K9"><f>SUM(Data!A1:C3)</f></nc></rcc>
            <rcc rId="3" sId="50"><nc r="K10"><f>'O''Neil'!E6</f></nc></rcc>
            <rrc rId="4" sId="42" action="insertRow" ref="A2:XFD2"/>
            <rm rId="5" sourceSheetId="37" sheetId="42" source="A1:B3" destination="D5:E7"/>
            <rrc rId="6" sId="42" action="insertRow" ref="A6:XFD6"/>
            <rm rId="7" sourceSheetId="42" sheetId="50" source="D5:E8" destination="F1:G4"/>
            <rrc rId="8" sId="50" action="insertCol" ref="B1:B1048576"/>"#);
        bind_operand_sheets(&mut revisions);
        let cell = &revisions.entries[0];
        assert!(cell.can_reject);
        assert_eq!(cell.before.as_ref().unwrap().formula.as_deref(), Some("=SUM(Base!$H4:G$1)"));
        assert_eq!(cell.after.as_ref().unwrap().formula.as_deref(), Some("=Base!H4+1"));
        assert!(!revisions.entries[1].can_reject && !revisions.entries[2].can_reject);
    }

    #[test]
    fn returning_cross_sheet_operands_preserves_spelling_and_markers() {
        let mut revisions = history(r#"
            <rcc rId="1" sId="50"><oc r="K8"><f>SUM(Data!$B3:Data!A$1)</f></oc>
              <nc r="K8"><f>Data!B3+1</f></nc></rcc>
            <rm rId="2" sourceSheetId="37" sheetId="42" source="A1:B3" destination="D5:E7"/>"#);
        bind_operand_sheets(&mut revisions);
        let cell = &revisions.entries[0];
        assert!(cell.can_reject);
        assert_eq!(cell.before.as_ref().unwrap().formula.as_deref(),
            Some("=SUM('O''Neil'!$E7:'O''Neil'!D$5)"));
        assert_eq!(cell.after.as_ref().unwrap().formula.as_deref(), Some("='O''Neil'!E7+1"));
        reject_in_order(&mut revisions, &[2, 1]);
        revisions.apply_review_decisions(&[37, 42, 50]).unwrap();
        revisions.populate_review_entries().unwrap();
        let inverse = revisions.entries.last().unwrap();
        assert_eq!(inverse.after.as_ref().unwrap().formula.as_deref(),
            Some("=SUM(Data!$B3:Data!A$1)"));
        assert_eq!(inverse.before.as_ref().unwrap().formula.as_deref(), Some("=Data!B3+1"));
    }

    #[test]
    fn writer_rewinds_case_and_renames_both_qualified_endpoints_after_a_cut() {
        for order in [[2, 1], [1, 2]] {
            let mut revisions = history(r#"
                <rcc rId="1" sId="50"><oc r="K8"><f>SUM(Data!$B3:Data!A$1)+LEN("Archive!A1")</f></oc>
                  <nc r="K8"><f>Data!B3+1</f></nc></rcc>
                <rsnm rId="2" sheetId="42" oldName="Old" newName="Archive"/>
                <rm rId="3" sourceSheetId="37" sheetId="42" source="A1:B3" destination="D5:E7"/>"#);
            bind_operand_sheets(&mut revisions);
            revisions.bind_review_captions([("src", "Data"), ("dst", "Old"), ("third", "Base")].into_iter());
            reject_in_order(&mut revisions, &order);
            revisions.apply_review_decisions(&[37, 42, 50]).unwrap();
            let inverse = &revisions.logs[if order[0] == 2 { 2 } else { 1 }].xml;
            let name = if order[0] == 2 { "'Old'" } else { "Archive" };
            let xml = super::root(inverse, "revisions").unwrap();
            let saved = xml.child("rcc").unwrap().child("nc").unwrap().child("f").unwrap();
            assert_eq!(saved.text, format!(r#"SUM({name}!$E7:{name}!D$5)+LEN("Archive!A1")"#));
        }
    }

    #[test]
    fn independent_formula_survives_a_cross_sheet_cut_and_its_return() {
        for order in [&[1u32][..], &[2, 1][..]] {
            let mut revisions = history(r#"
                <rcc rId="1" sId="37"><oc r="A1"><f>SUM('O''Neil'!B1:B3)+LEN("A1")</f></oc>
                  <nc r="A1"><f>2+3</f></nc></rcc>
                <rm rId="2" sourceSheetId="37" sheetId="42" source="A1" destination="D5"/>
                <rrc rId="3" sId="50" action="insertRow" ref="A2:XFD2"/>"#);
            revisions.sheets = vec![
                crate::workbook_revisions::SheetBinding::new("source".into(), 37),
                crate::workbook_revisions::SheetBinding::new("target".into(), 42),
                crate::workbook_revisions::SheetBinding::new("third".into(), 50),
            ];
            revisions.bind_review_captions([("source", "Data"), ("target", "Other"), ("third", "O'Neil")].into_iter());
            revisions.populate_review_entries().unwrap();
            assert!(revisions.entries[0].can_reject);
            reject_in_order(&mut revisions, order);
            revisions.apply_review_decisions(&[37, 42, 50]).unwrap();
            revisions.populate_review_entries().unwrap();
            let inverse = revisions.entries.last().unwrap();
            let (owner, address) = if order.len() == 2 { (37, "A1") } else { (42, "D5") };
            assert_eq!(inverse.native_sheet_id, Some(owner));
            assert_eq!(inverse.current_address.as_deref(), Some(address));
            assert_eq!(inverse.after.as_ref().unwrap().formula.as_deref(), Some(r#"=SUM('O''Neil'!B1:B4)+LEN("A1")"#));
        }
        for formula in ["A2", "SUM(A1:B2)", "Rate+1", "ROW()", "OtherName(1)", "INDIRECT(&quot;A2&quot;)"] {
            let rows = read(&format!(r#"
                <rcc rId="1" sId="37"><nc r="A1"><f>{formula}</f></nc></rcc>
                <rm rId="2" sourceSheetId="37" sheetId="42" source="A1" destination="D5"/>"#));
            assert!(!rows[0].can_reject, "{formula}");
        }
    }

    #[test]
    fn closed_error_and_boolean_formulas_keep_original_spelling_across_sheets() {
        for (formula, accepted) in [
            ("IF(TRUE,IFERROR(#REF!,1.25E-3),FALSE)", true),
            ("IFNA(#N/A,.5e+2)+ISERROR(#NAME?)", true),
            ("AND(TRUE,NOT(FALSE),ISNUMBER(3))", true),
            ("IFERROR(#REF!B2,0)", false), ("IFERROR(#NAME?B2,0)", false),
            ("IFERROR(#REF!$A$1,0)", false), ("IFERROR(#NAME?,0)+#N/A", true),
            ("LET(rate,2,total,rate*4,TOTAL+rate)", true),
            ("LET(rate,2,LET(rate,rate+1,rate)+rate)", true),
            ("LET(f,LAMBDA(x,x+1),f(2))", true),
            ("_xlfn.LET(_xlpm.x,2,_xlpm.x*3)", true),
            ("SUM(MAP({1,2;3,4},LAMBDA(n,n*2)))", true),
            ("LET(x,1,IFNA(x,#N/A))", true),
            ("LET(x,1,LET(y,x,LET(x,y,x))+x)", true),
            ("LET(税率,2,应付,税率*3,应付)", true),
            ("LET(单价,2,LET(单价,单价+1,单价)+单价)", true),
            ("LET(計算,LAMBDA(係数,係数*2),計算(5))", true),
            ("LET(Δείγμα,1,δείγμα+2)", true),
            ("_xlfn.LET(_xlpm.税率,2,_xlpm.税率+1)", true),
            ("LET(𠮷B2,4,𠮷B2*2)", true),
            ("LET(éB2,2,ÉB2)", true),
            ("LET(税率,税率+1,税率)", false),
            ("LET(税率,1,税率)+税率", false),
            ("LET(é,1,É,2,é)", false),
            ("LET(数量,1,数量+单价)", false),
            ("_xlfn.LET(_xlpm.税率,1,税率)", false),
            ("LET(x,x+1,x)", false),
            ("LET(x,y,y,2,x)", false),
            ("LET(x,1,x)+x", false),
            ("LET(x,1,LET(y,2,y))+y", false),
            ("LET(x,1,x,2,x)", false),
            ("LET(x,1)", false),
            ("LAMBDA(x,x,x)", false),
            ("LAMBDA(n,n+Rate)(1)", false),
            ("_xlfn.LET(_xlpm.x,2,x)", false),
            ("LET(x,2,OFFSET(x,0,0))", false),
            ("SUM(Inventory[Cost])", true),
            ("SUM(Inventory[[#Data],[A1]:[B2]])", true),
            ("SUM(Inventory[@Cost])", false),
            ("SUM(Inventory[[#This Row],[Cost]])", false),
            ("SUM([Cost])", false),
            ("Inventory[Cost]", false),
            (r#"INDIRECT("'O''Neil'!$B$2")"#, true),
            (r#"SUM(_xlfn.INDIRECT("'O''Neil'!A1:B4",TRUE))"#, true),
            (r#"INDIRECT("'O''Neil'!A1:B4")"#, false),
            (r#"INDIRECT("[1]Other!A1")"#, false),
            (r#"INDIRECT("Other!A1",FALSE)"#, false),
            ("LET(x,2,Unknown(x))", false),
            ("LET(x,2,ROW())", false),
            ("TRUE_RATE+1", false), ("IFNA(Rate,1)", false), ("ISNUMBER(ROW())", false),
        ] {
            let mut revisions = history(&format!(r#"
                <rcc rId="1" sId="37"><oc r="A1"><f>{formula}</f></oc><nc r="A1"><f>1+2</f></nc></rcc>
                <rm rId="2" sourceSheetId="37" sheetId="42" source="A1" destination="D5"/>"#));
            assert_eq!(revisions.entries[0].can_reject, accepted, "unbound {formula}");
            bind_operand_sheets(&mut revisions);
            assert_eq!(revisions.entries[0].can_reject, accepted, "bound {formula}");
            if accepted {
                let expected = format!("={formula}");
                assert_eq!(revisions.entries[0].before.as_ref().unwrap().formula.as_deref(), Some(expected.as_str()));
                reject_in_order(&mut revisions, &[2, 1]);
                revisions.apply_review_decisions(&[37, 42, 50]).unwrap();
                revisions.populate_review_entries().unwrap();
                let inverse = revisions.entries.last().unwrap();
                assert_eq!(inverse.native_sheet_id, Some(37));
                assert_eq!(inverse.current_address.as_deref(), Some("A1"));
                assert_eq!(inverse.after.as_ref().unwrap().formula.as_deref(), Some(expected.as_str()));
            }
        }
    }

    #[test]
    fn missing_qualified_sheet_blocks_even_when_only_the_other_axis_changed() {
        let rows = read(r#"
            <rcc rId="1" sId="37"><oc r="A1"><f>Unknown!B2</f></oc><nc r="A1"><v>9</v></nc></rcc>
            <rrc rId="2" sId="42" action="insertRow" ref="A2:XFD2"/>"#);
        assert!(!rows[0].can_reject);
    }
    #[test]
    fn sheet_rename_chain_tracks_historical_identity_and_quotes_the_latest_caption() {
        let mut revisions = history(r#"
            <rcc rId="1" sId="37"><oc r="A1"><f>Sales!B2</f></oc>
              <nc r="A1"><f>SUM(Sales!A1:B2)</f></nc></rcc>
            <rsnm rId="2" sId="42" oldName="Sales" newName="Sales2025"/>
            <rrc rId="3" sId="42" action="insertRow" ref="A2:XFD2"/>
            <rsnm rId="4" sId="42" oldName="Sales2025" newName="O'Neil"/>"#);
        revisions.sheets = vec![crate::workbook_revisions::SheetBinding::new("model".into(), 42)];
        revisions.bind_review_captions([("model", "O'Neil")].into_iter());
        revisions.populate_review_entries().unwrap();
        let cell = &revisions.entries[0];
        assert!(cell.can_reject);
        assert_eq!(cell.before.as_ref().unwrap().formula.as_deref(), Some("='O''Neil'!B3"));
        assert_eq!(cell.after.as_ref().unwrap().formula.as_deref(),
            Some("=SUM('O''Neil'!A1:B3)"));
    }
    #[test]
    fn formula_areas_follow_complete_cuts_in_log_order_not_projected_corner_order() {
        let entries = read(r#"
            <rcc rId="1" sId="37"><oc r="K1"><f>SUM($B3:A$1,A2)</f></oc><nc r="K1"><f>B2+1</f></nc></rcc>
            <rcc rId="2" sId="37"><nc r="K2"><f>SUM(A1:C3)</f></nc></rcc>
            <rcc rId="3" sId="37"><nc r="K3"><f>D5</f></nc></rcc>
            <rm rId="4" sheetId="37" source="A1:B3" destination="D5:E7"/>
            <rrc rId="5" sId="37" action="insertRow" ref="A6:XFD6"/>
            <rm rId="6" sheetId="37" source="D5:E8" destination="F1:G4"/>
            <rrc rId="7" sId="37" action="insertCol" ref="B1:B1048576"/>"#);
        assert!(entries[0].can_reject);
        assert_eq!(entries[0].before.as_ref().unwrap().formula.as_deref(), Some("=SUM($H4:G$1,G3)"));
        assert_eq!(entries[0].after.as_ref().unwrap().formula.as_deref(), Some("=H3+1"));
        assert!(!entries[1].can_reject && !entries[2].can_reject);
    }

    #[test]
    fn restored_strings_with_brackets_are_not_external_references() {
        let entries = read(r#"
            <rrc rId="1" sId="37" action="deleteRow" ref="A4:XFD4">
                <rcc sId="37"><oc r="B4"><f>LEN("[1]""text")+C6</f></oc></rcc>
            </rrc>
            <rm rId="2" sheetId="37" source="C5" destination="D8"/>"#);
        assert!(entries[0].can_reject);
        let snapshot = &entries[0].row_column.as_ref().unwrap().removed_cells[0];
        assert_eq!(snapshot.cell.formula.as_deref(), Some(r#"=LEN("[1]""text")+D9"#));
    }
    #[test]
    fn returning_a_move_before_a_cell_rewrites_both_compensation_formulas() {
        let mut revisions = history(r#"
            <rcc rId="1" sId="37"><oc r="K1"><f>SUM($B2:A$1)</f></oc><nc r="K1"><f>A1+2</f></nc></rcc>
            <rm rId="2" sheetId="37" source="A1:B2" destination="E5:F6"/>"#);
        assert_eq!(revisions.entries[0].before.as_ref().unwrap().formula.as_deref(), Some("=SUM($F6:E$5)"));
        for revision_id in [2, 1] {
            revisions.decisions.push(super::Decision {
                log_id: "session".into(), revision_id, action: super::DecisionAction::Reject,
                actor: "Reviewer".into(), date_time: "2026-12-13T11:00:00Z".into(),
                guid: format!("{{11111111-2222-4333-8444-{revision_id:012}}}"),
            });
        }
        revisions.apply_review_decisions(&[37]).unwrap();
        revisions.populate_review_entries().unwrap();
        let cell = revisions.entries.last().unwrap();
        assert_eq!(cell.before.as_ref().unwrap().formula.as_deref(), Some("=A1+2"));
        assert_eq!(cell.after.as_ref().unwrap().formula.as_deref(), Some("=SUM($B2:A$1)"));
    }
    #[test]
    fn writer_reconstructs_caption_catalog_before_replaying_rejected_renames_in_order() {
        for order in [[2, 1], [1, 2]] {
            let mut revisions = history(r#"
                <rcc rId="1" sId="37"><oc r="D4"><f>'O''Neil'!A2+LEN("Sales!A2")</f></oc>
                    <nc r="D4"><f>'O''Neil'!A1</f></nc></rcc>
                <rsnm rId="2" sId="42" oldName="O'Neil" newName="Sales"/>"#);
            revisions.sheets = vec![crate::workbook_revisions::SheetBinding::new("data".into(), 42)];
            revisions.bind_review_captions([("data", "O'Neil")].into_iter());
            for revision_id in order {
                revisions.decisions.push(super::Decision {
                    log_id: "session".into(), revision_id, action: super::DecisionAction::Reject,
                    actor: "Reviewer".into(), date_time: "2026-12-13T12:00:00Z".into(),
                    guid: format!("{{11111111-2222-4333-8444-{revision_id:012}}}"),
                });
            }
            revisions.apply_review_decisions(&[37, 42]).unwrap();
            revisions.populate_review_entries().unwrap();
            let inverse = revisions.entries.iter().skip(2).find(|e| e.kind == "rcc").unwrap();
            let caption = if order[0] == 2 { "'O''Neil'" } else { "'Sales'" };
            let expected = format!(r#"={caption}!A2+LEN("Sales!A2")"#);
            assert_eq!(inverse.after.as_ref().unwrap().formula.as_deref(), Some(expected.as_str()));
        }
    }
    #[test]
    fn deleted_band_only_lifts_the_cross_sheet_leg_owned_by_its_grid() {
        for (source_id, target_id, before, moved, returned) in [
            (37, 42, "C$6", "'O''Neil'!D$8", "Data!C$6"),
            (42, 37, "'O''Neil'!C$5", "Data!D$9", "'O''Neil'!C$5"),
        ] {
            let mut revisions = history(&format!(r#"
                <rrc rId="1" sId="37" action="deleteRow" ref="A4:XFD4">
                  <rcc sId="37"><oc r="B4"><f>{before}</f></oc></rcc>
                </rrc>
                <rm rId="2" sourceSheetId="{source_id}" sheetId="{target_id}" source="C5" destination="D8"/>"#));
            bind_operand_sheets(&mut revisions);
            let band = &revisions.entries[0];
            assert!(band.can_reject);
            let snapshot = &band.row_column.as_ref().unwrap().removed_cells[0];
            assert_eq!(snapshot.cell.formula, Some(format!("={moved}")));
            reject_in_order(&mut revisions, &[2, 1]);
            revisions.apply_review_decisions(&[37, 42, 50]).unwrap();
            let xml = &revisions.logs.last().unwrap().xml;
            let normalized = xml.replace("&apos;", "'");
            assert!(normalized.contains(&format!(">{returned}</")), "{xml}");
        }
    }

    #[test]
    fn a_returning_reference_observes_axis_edits_before_and_after_landing() {
        let mut revisions = history(r#"
            <rrc rId="1" sId="37" action="deleteRow" ref="A4:XFD4">
              <rcc sId="37"><oc r="B4"><f>C6</f></oc></rcc>
            </rrc>
            <rm rId="2" sourceSheetId="37" sheetId="42" source="C5" destination="D8"/>
            <rrc rId="3" sId="37" action="insertRow" ref="A2:XFD2"/>
            <rm rId="4" sourceSheetId="42" sheetId="37" source="D8" destination="E9"/>
            <rrc rId="5" sId="37" action="insertRow" ref="A8:XFD8"/>"#);
        bind_operand_sheets(&mut revisions);
        let band = &revisions.entries[0];
        assert!(band.can_reject);
        let snapshot = &band.row_column.as_ref().unwrap().removed_cells[0];
        assert_eq!(snapshot.row, 4);
        assert_eq!(snapshot.cell.formula.as_deref(), Some("=Data!E11"));
    }

    #[test]
    fn returning_a_cut_then_a_deleted_band_uses_the_restored_coordinate_space() {
        for (action, reference, address, source, target, before, moved) in [
            ("deleteRow", "A4:XFD4", "B4", "C5", "D8", "C$6", "D$9"),
            ("deleteCol", "D1:D1048576", "D4", "F2", "A3", "$G2", "$A3"),
        ] {
            let mut revisions = history(&format!(r#"
                <rrc rId="1" sId="37" action="{action}" ref="{reference}">
                  <rcc sId="37"><oc r="{address}"><f>{before}</f></oc></rcc>
                </rrc>
                <rm rId="2" sheetId="37" source="{source}" destination="{target}"/>"#));
            let axis = revisions.entries[0].row_column.as_ref().unwrap();
            assert_eq!(axis.removed_cells[0].cell.formula, Some(format!("={moved}")));
            for revision_id in [2, 1] {
                revisions.decisions.push(super::Decision {
                    log_id: "session".into(), revision_id, action: super::DecisionAction::Reject,
                    actor: "Reviewer".into(), date_time: "2026-12-13T13:00:00Z".into(),
                    guid: format!("{{11111111-2222-4333-8444-{revision_id:012}}}"),
                });
            }
            revisions.apply_review_decisions(&[37]).unwrap();
            let log = &revisions.logs.last().unwrap().xml;
            assert!(log.contains(&format!(">{before}</")));
            assert!(!log.contains(&format!(">{moved}</")));
        }
    }
    #[test]
    fn rename_chains_follow_native_order_across_repeated_names_and_reopen() {
        let records = r#"
            <rcc rId="1" sId="37"><oc r="B2"><f>Start!D4</f></oc><nc r="B2"><f>Start!E4</f></nc></rcc>
            <rsnm rId="2" sheetId="42" oldName="Start" newName="Repeat"/>
            <rsnm rId="3" sheetId="42" oldName="Repeat" newName="Middle"/>
            <rsnm rId="4" sheetId="42" oldName="Middle" newName="Repeat"/>"#;
        let reject = |revision_id| super::Decision {
            log_id: "session".into(), revision_id, action: super::DecisionAction::Reject,
            actor: "Reviewer".into(), date_time: "2026-12-13T14:00:00Z".into(),
            guid: format!("{{11111111-2222-4333-8444-{revision_id:012}}}"),
        };
        let mut invalid = history(records);
        invalid.decisions.push(reject(2));
        assert!(invalid.apply_review_decisions(&[37, 42]).is_err());
        let mut revisions = history(records);
        revisions.sheets = vec![crate::workbook_revisions::SheetBinding::new("data".into(), 42)];
        revisions.bind_review_captions([("data", "Middle")].into_iter());
        revisions.decisions.push(reject(4));
        revisions.apply_review_decisions(&[37, 42]).unwrap();
        revisions.decisions.clear();
        revisions.populate_review_entries().unwrap();
        assert!(revisions.entries[2].can_reject);
        revisions.bind_review_captions([("data", "Start")].into_iter());
        revisions.decisions.extend([reject(3), reject(2), reject(1)]);
        revisions.apply_review_decisions(&[37, 42]).unwrap();
        revisions.populate_review_entries().unwrap();
        let ending = revisions.entries.last().unwrap();
        assert_eq!(ending.after.as_ref().unwrap().formula.as_deref(), Some("='Start'!D4"));
    }
}
