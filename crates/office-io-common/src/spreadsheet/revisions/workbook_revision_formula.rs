//! Project local A1 references in historical formulas into the coordinates
//! used by the review candidate. The immutable revision XML remains the source.

use crate::conditional_format_xml::Element;
use crate::formula_references::{self, Reference, ReferenceKind};

use super::axis::{self, RevisionAxisChange};
use super::{Cut, RevisionCell, RevisionEntry, RevisionRange, SheetRename};
use std::collections::{BTreeMap, BTreeSet};

#[path = "workbook_revision_operands.rs"]
mod operands;

/// Lift later edits into the worksheet with the deleted band restored. Later
/// insertions at the gap precede the restored band, as in migrate_interval.
pub(super) fn restored_changes(
    band: &RevisionAxisChange,
    later: &[RevisionAxisChange],
) -> Option<Vec<RevisionAxisChange>> {
    let mut gap = band.start;
    let length = band.end - band.start + 1;
    let mut lifted = Vec::with_capacity(later.len());
    for change in later.iter().rev() {
        let mut edit = change.without_cells();
        if change.action.is_row() == band.action.is_row() {
            let count = change.end - change.start + 1;
            if change.action.is_insert() && change.start <= gap {
                gap = gap.checked_add(count)?;
            } else if !change.action.is_insert() && change.end < gap {
                gap = gap.checked_sub(count)?;
            } else if change.start > gap {
                edit.start = edit.start.checked_add(length)?;
                edit.end = edit.end.checked_add(length)?;
            } else {
                return None;
            }
        }
        lifted.push(edit);
    }
    lifted.reverse();
    Some(lifted)
}

/// Keep the direction and absolute markers of each endpoint. Deleting the
/// first or last part of a range clips it to the surviving cells. A fully
/// removed interval has no current target for a historical inverse.
fn project_axis(first: &mut u32, last: &mut u32, edit: &RevisionAxisChange) -> Option<()> {
    let (low, high) = if *first <= *last { (first, last) } else { (last, first) };
    if *high < edit.start {
        return Some(());
    }
    let count = edit.end - edit.start + 1;
    if edit.action.is_insert() {
        if *low >= edit.start {
            *low = low.checked_add(count)?;
        }
        *high = high.checked_add(count)?;
        let limit = if edit.action.is_row() { 1_048_576 } else { 16_384 };
        return (*high < limit).then_some(());
    }
    if *low >= edit.start && *high <= edit.end {
        return None;
    }
    if *low >= edit.start {
        *low = if *low > edit.end { *low - count } else { edit.start };
    }
    *high = if *high > edit.end { *high - count } else { edit.start.checked_sub(1)? };
    Some(())
}

fn project_range(
    first: &mut Reference,
    last: &mut Reference,
    changes: &[RevisionAxisChange],
) -> Option<()> {
    if first.kind != last.kind {
        return None;
    }
    for edit in changes.iter().rev() {
        match (edit.action.is_row(), first.kind) {
            (true, ReferenceKind::WholeColumn) | (false, ReferenceKind::WholeRow) => continue,
            (true, _) => project_axis(&mut first.row, &mut last.row, edit)?,
            (false, _) => project_axis(&mut first.col, &mut last.col, edit)?,
        }
    }
    Some(())
}

fn render_point(point: &Reference) -> Option<String> {
    let (row, column) = (point.row, point.col);
    let address = axis::cell_address(row, column)?;
    let split = address.find(|ch: char| ch.is_ascii_digit())?;
    let mut output = String::new();
    if point.kind != ReferenceKind::WholeRow {
        if point.absolute_col {
            output.push('$');
        }
        output.push_str(&address[..split]);
    }
    if point.kind != ReferenceKind::WholeColumn {
        if point.absolute_row {
            output.push('$');
        }
        output.push_str(&address[split..]);
    }
    Some(output)
}

/// The map follows log time backwards. Keep the current spelling separately
/// for the compensation formula. Never guess after an inconsistent rename.
pub(super) struct Captions {
    at_revision: BTreeMap<String, u32>,
    current: BTreeMap<u32, String>,
    labels: BTreeMap<u32, String>,
    ambiguous: BTreeSet<u32>,
}

impl Captions {
    pub(super) fn new(source: &BTreeMap<String, u32>, spellings: &BTreeMap<u32, String>) -> Self {
        let mut labels = BTreeMap::new();
        let mut ambiguous = BTreeSet::new();
        for (name, &id) in source {
            if id == 0 || name.trim().is_empty() { continue; }
            let label = spellings.get(&id).filter(|s| s.to_lowercase() == *name).unwrap_or(name);
            if labels.insert(id, label.clone()).is_some() { ambiguous.insert(id); }
        }
        Self {
            at_revision: source.clone(),
            current: BTreeMap::new(),
            labels,
            ambiguous,
        }
    }

    pub(super) fn rewind(&mut self, sheet: u32, rename: Option<&SheetRename>) {
        let Some(rename) = rename else {
            self.ambiguous.insert(sheet);
            return;
        };
        let old = rename.previous_name.to_lowercase();
        let new = rename.current_name.to_lowercase();
        if self.at_revision.get(&new) != Some(&sheet) || old.trim().is_empty()
            || old != new && self.at_revision.contains_key(&old)
        {
            self.ambiguous.insert(sheet);
            self.at_revision.insert(old, 0);
            return;
        }
        self.current.entry(sheet).or_insert_with(|| rename.current_name.clone());
        self.at_revision.remove(&new);
        self.at_revision.insert(old, sheet);
    }
}

pub(super) struct Context<'a> {
    pub(super) owner: u32,
    pub(super) captions: &'a Captions,
    pub(super) axes: &'a BTreeMap<u32, Vec<RevisionAxisChange>>,
    pub(super) cuts: &'a BTreeMap<u32, Vec<Cut>>,
    pub(super) unavailable: &'a BTreeSet<u32>,
    // Row/column formula snapshots are evaluated after restoring this band.
    pub(super) restored: Option<(bool, u32, u32)>,
}

impl Context<'_> {
    fn resolve(&self, prefix: &str) -> Option<u32> {
        let caption = prefix.strip_suffix('!')?;
        let key = if caption.starts_with('\'') {
            caption.strip_prefix('\'')?.strip_suffix('\'')?.replace("''", "'")
        } else {
            caption.to_owned()
        };
        let id = *self.captions.at_revision.get(&key.to_lowercase())?;
        (id > 0 && !self.captions.ambiguous.contains(&id) && !self.unavailable.contains(&id)).then_some(id)
    }

    fn transport(
        &self,
        target: Option<u32>,
        first: &mut Reference,
        last: &mut Reference,
        owner_edits: &[RevisionAxisChange],
        owner_moves: &[usize],
        budget: &mut usize,
    ) -> Option<(u32, bool)> {
        // An implicit operand stays local only when it travels on exactly the
        // same cross-sheet legs as the cell. Once qualified, it stays so even
        // if a subsequent cut happens to reunite both on the same sheet.
        let mut matching = 0;
        let mut qualify = false;
        let mut sheet = target.unwrap_or(self.owner);
        let edits_for = |id| if id == self.owner { owner_edits }
            else { self.axes.get(&id).map(Vec::as_slice).unwrap_or_default() };
        let mut edits = edits_for(sheet);
        let mut restored = self.restored.filter(|_| sheet == self.owner);
        let mut before = usize::MAX;
        'sheets: loop {
            let cuts = self.cuts.get(&sheet).map(Vec::as_slice).unwrap_or_default();
            let end = cuts.partition_point(|cut| cut.sequence < before);
            let mut upper = edits.len();
            for cut in cuts[..end].iter().rev() {
                *budget = budget.checked_sub(1)?;
                let prior = edits.get(cut.later_axes..upper)?;
                project_range(first, last, prior)?;
                upper = cut.later_axes;
                advance_restored_gap(&mut restored, prior)?;
                // A remote landing and its intervening edits are relevant only
                // to an operand that actually travels on the source leg.
                let mut landing = None;
                let moved = transport_cut(cut, first, last, restored, || {
                    let (id, _) = cut.forward.as_ref()?;
                    let list = self.cuts.get(id)?;
                    let i = list.binary_search_by_key(&cut.sequence, |item| item.sequence).ok()?;
                    let leg = &list[i];
                    let mut at_landing = self.restored.filter(|_| *id == self.owner);
                    if at_landing.is_some() {
                        let earlier = owner_edits.get(leg.later_axes..)?;
                        *budget = budget.checked_sub(earlier.len())?;
                        advance_restored_gap(&mut at_landing, earlier)?;
                    }
                    landing = Some((*id, leg.later_axes, at_landing));
                    lift_cut(leg.original_to?, at_landing)
                })?;
                if moved && let Some((id, later_axes, at_landing)) = landing {
                    if self.unavailable.contains(&id)
                        || self.captions.ambiguous.contains(&id) { return None; }
                    if target.is_some() || owner_moves.get(matching) != Some(&cut.sequence) {
                        qualify = true;
                    }
                    matching += 1;
                    sheet = id;
                    before = cut.sequence;
                    restored = at_landing;
                    edits = edits_for(sheet).get(..later_axes)?;
                    *budget = budget.checked_sub(edits.len())?;
                    continue 'sheets;
                }
            }
            project_range(first, last, edits.get(..upper)?)?;
            return Some((sheet, qualify || target.is_none() && matching != owner_moves.len()));
        }
    }

    fn moved_label(&self, id: u32) -> Option<&str> {
        self.captions.current.get(&id).or_else(|| self.captions.labels.get(&id))
            .map(String::as_str)
    }
}

fn advance_restored_gap(restored: &mut Option<(bool, u32, u32)>, edits: &[RevisionAxisChange]) -> Option<()> {
    let Some((rows, gap, _)) = restored.as_mut() else { return Some(()) };
    for edit in edits.iter().rev().filter(|edit| edit.action.is_row() == *rows) {
        if edit.start > *gap { continue; }
        let length = edit.end - edit.start + 1;
        *gap = if edit.action.is_insert() { gap.checked_add(length)? }
            else if edit.end < *gap { gap.checked_sub(length)? } else { return None; };
    }
    Some(())
}

// A restored band did not exist at cut time. Lift an intact footprint over
// the gap. A split footprint needs a multi-area inverse and stays unavailable.
fn lift_cut(mut rect: RevisionRange, restored: Option<(bool, u32, u32)>) -> Option<RevisionRange> {
    if let Some((rows, gap, length)) = restored {
        let (start, end) = if rows { (&mut rect.start_row, &mut rect.end_row) }
            else { (&mut rect.start_col, &mut rect.end_col) };
        if *start >= gap {
            *start = start.checked_add(length)?;
            *end = end.checked_add(length)?;
            if *end >= if rows { 1_048_576 } else { 16_384 } { return None; }
        } else if *end >= gap { return None; }
    }
    Some(rect)
}

fn transport_cut(
    cut: &Cut,
    first: &mut Reference,
    last: &mut Reference,
    restored: Option<(bool, u32, u32)>,
    landing: impl FnOnce() -> Option<RevisionRange>,
) -> Option<bool> {
    let rows = first.kind == ReferenceKind::WholeRow;
    let cols = first.kind == ReferenceKind::WholeColumn;
    let range = RevisionRange {
        start_row: if cols { 0 } else { first.row.min(last.row) },
        end_row: if cols { 1_048_575 } else { first.row.max(last.row) },
        start_col: if rows { 0 } else { first.col.min(last.col) },
        end_col: if rows { 16_383 } else { first.col.max(last.col) },
    };
    let to = match cut.original_to {
        Some(rect) => Some(lift_cut(rect, restored)?),
        None => None,
    };
    if let Some(source) = cut.original_from {
        let from = lift_cut(source, restored)?;
        if from.intersects(&range) {
            cut.forward.as_ref()?;
            if !from.covers(range.start_row, range.start_col) || !from.covers(range.end_row, range.end_col) {
                return None;
            }
            let destination = match to { Some(local) => local, None => landing()? };
            for point in [first, last] {
                if !cols { point.row = destination.start_row.checked_add(point.row - from.start_row)?; }
                if !rows { point.col = destination.start_col.checked_add(point.col - from.start_col)?; }
            }
            return Some(true);
        }
    }
    (!to.is_some_and(|destination| destination.intersects(&range))).then_some(false)
}

#[cfg(test)]
fn project(formula: &str, changes: &[RevisionAxisChange], budget: &mut usize) -> Option<String> {
    scoped(formula, changes, None, budget)
}

// A string literal is neither a structured reference nor a call. Excel
// doubles embedded quotes, so the adjacent quote boundaries cancel out.
fn static_references(formula: &str, has_moves: bool) -> bool {
    let mut quote = None;
    let mut token: Option<usize> = None;
    let mut separated = false;
    let mut skip_until = 0;
    for (index, ch) in formula.char_indices() {
        if index < skip_until { continue; }
        if let Some(delimiter) = quote {
            if ch == delimiter { quote = None; }
            else if delimiter == '\'' && ch == '[' { return false; }
            continue;
        }
        if ch == '"' || ch == '\'' {
            quote = Some(ch);
            token = None;
            continue;
        }
        if ch == '[' {
            let Some(start) = token else { return false; };
            let Some(length) = operands::table_selector(&formula[index..]) else { return false; };
            let name = &formula[start..index];
            if separated || !name.starts_with(|c: char| c.is_alphabetic() || matches!(c, '_' | '\\')) {
                return false;
            }
            skip_until = index + length;
            token = None;
            continue;
        }
        if ch.is_whitespace() { separated = true; continue; }
        if formula_references::identifier(ch) {
            if separated || token.is_none() { token = Some(index); }
        } else {
            if has_moves && ch == '(' && let Some(start) = token {
                let name = formula[start..index].trim_end().rsplit('.').next().unwrap_or_default();
                if name.eq_ignore_ascii_case("OFFSET")
                    || name.eq_ignore_ascii_case("INDIRECT") && !operands::literal_indirect(&formula[index + 1..], true) {
                    return false;
                }
            }
            token = None;
        }
        separated = false;
    }
    quote.is_none()
}

// Check only the gaps between parsed operands. Scanning their addresses as
// sheet names would read the B3:Data in Data!$B3:Data!A$1 as a 3D prefix.
// A remaining bang must end a literal error, never a name or a broken #REF!A1.
fn bound_qualifiers(formula: &str, points: &[Reference]) -> bool {
    let mut cursor = 0;
    for point in points {
        if point.prefix.contains(':') || formula[..point.start].ends_with('#')
            || !literal_bangs(formula, cursor, point.start) {
            return false;
        }
        cursor = point.end;
    }
    literal_bangs(formula, cursor, formula.len())
}

fn literal_bangs(formula: &str, start: usize, end: usize) -> bool {
    let mut quoted = false;
    for (offset, ch) in formula[start..end].char_indices() {
        if ch == '"' { quoted = !quoted; }
        if quoted || ch != '!' { continue; }
        let after = start + offset + 1;
        if formula[after..].chars().next().is_some_and(|next| next.is_alphanumeric()
            || matches!(next, '$' | '_' | '.' | '\\' | '\'' | ':')) {
            return false;
        }
        if !["#REF!", "#DIV/0!", "#VALUE!", "#NUM!", "#NULL!", "#CALC!", "#SPILL!",
            "#FIELD!", "#BLOCKED!", "#UNKNOWN!", "#CONNECT!", "#BUSY!", "#PYTHON!"]
            .iter().any(|error| {
                let Some(i) = (offset + 1).checked_sub(error.len()) else { return false };
                formula.get(start + i..after).is_some_and(|token| token.eq_ignore_ascii_case(error))
            }) { return false; }
    }
    !quoted
}

// A second explicitly qualified endpoint can look like a 3D caption to a
// name-only visitor. Rewrite all parsed A1 prefixes in one pass so that a
// later sheet reusing an old name cannot capture an earlier replacement.
pub(super) fn returned_names(formula: &str, names: &BTreeMap<String, String>) -> String {
    let points = formula_references::references(formula);
    if !bound_qualifiers(formula, &points) {
        return formula_references::rewrite_sheet_qualifiers(formula, names);
    }
    let mut result = String::with_capacity(formula.len());
    let mut cursor = 0;
    for point in points.iter().filter(|point| !point.prefix.is_empty()) {
        result.push_str(&formula[cursor..point.start]);
        result.push_str(&formula_references::rewrite_sheet_qualifiers(&point.prefix, names));
        cursor = point.start + point.prefix.len();
    }
    result.push_str(&formula[cursor..]);
    result
}

// Match the spelling produced by moveSheetClipboardFormulaReferences.
fn bare_clipboard_label(label: &str) -> bool {
    let mut letters = label.chars();
    letters.next().is_some_and(|ch| ch.is_alphabetic() || matches!(ch, '_' | '\\'))
        && letters.all(|ch| ch.is_alphanumeric() || matches!(ch, '_' | '.' | '\\'))
}

pub(super) fn scoped(
    formula: &str,
    changes: &[RevisionAxisChange],
    context: Option<&Context<'_>>,
    budget: &mut usize,
) -> Option<String> {
    scoped_for_owner(formula, changes, context, &[], budget)
}

fn scoped_for_owner(
    formula: &str,
    changes: &[RevisionAxisChange],
    context: Option<&Context<'_>>,
    owner_moves: &[usize],
    budget: &mut usize,
) -> Option<String> {
    if !static_references(formula, context.is_some_and(|scope| !scope.cuts.is_empty())) {
        return None;
    }
    let mut points = formula_references::references(formula);
    if !bound_qualifiers(formula, &points) {
        return None;
    }
    let mut replacements = BTreeMap::new();
    let mut moved = BTreeSet::new();
    let mut pending = points.as_mut_slice();
    while let Some((first, rest)) = pending.split_first_mut() {
        pending = rest;
        let mut edits = changes;
        let mut target = None;
        if !first.prefix.is_empty() {
            let scope = context?;
            let id = scope.resolve(&first.prefix)?;
            target = Some(id);
            if let Some(caption) = scope.captions.current.get(&id) {
                replacements.insert(first.start, caption.as_str());
            }
            if id != scope.owner {
                edits = scope.axes.get(&id).map(Vec::as_slice).unwrap_or_default();
            }
        }
        *budget = budget.checked_sub(edits.len())?;
        if pending.first().is_some_and(|next| formula[first.end..next.start].trim() == ":") {
            let (last, tail) = pending.split_first_mut()?;
            if tail.first().is_some_and(|next| formula[last.end..next.start].trim() == ":") {
                return None;
            }
            if !last.prefix.is_empty() {
                let id = context?.resolve(&last.prefix)?;
                if Some(id) != target {
                    return None;
                }
                if let Some(caption) = context?.captions.current.get(&id) {
                    replacements.insert(last.start, caption.as_str());
                }
            }
            *budget = budget.checked_sub(edits.len())?;
            if let Some(scope) = context {
                let (sheet, qualify) = scope.transport(target, first, last, changes, owner_moves, budget)?;
                if qualify {
                    let label = scope.moved_label(sheet)?;
                    replacements.insert(first.start, label);
                    moved.insert(first.start);
                    if !last.prefix.is_empty() {
                        replacements.insert(last.start, label);
                        moved.insert(last.start);
                    }
                }
            } else { project_range(first, last, edits)?; }
            pending = tail;
        } else {
            let mut same = first.clone();
            if let Some(scope) = context {
                let (sheet, qualify) = scope.transport(target, first, &mut same, changes, owner_moves, budget)?;
                if qualify {
                    replacements.insert(first.start, scope.moved_label(sheet)?);
                    moved.insert(first.start);
                }
            } else { project_range(first, &mut same, edits)?; }
        }
    }
    let mut cursor = 0;
    let mut output = String::with_capacity(formula.len());
    for point in points {
        output.push_str(&formula[cursor..point.start]);
        if let Some(caption) = replacements.get(&point.start) {
            if moved.contains(&point.start) && bare_clipboard_label(caption) {
                output.push_str(caption);
                output.push('!');
            } else {
                output.push_str(&format!("'{}'!", caption.replace('\'', "''")));
            }
        } else {
            output.push_str(&point.prefix);
        }
        let address = render_point(&point)?;
        let original = &formula[point.start + point.prefix.len()..point.end];
        if address.eq_ignore_ascii_case(original) {
            output.push_str(original);
        } else {
            output.push_str(&address);
        }
        cursor = point.end;
    }
    output.push_str(&formula[cursor..]);
    Some(output)
}

// A change of worksheet must not implicitly rebind names or the unqualified
// parts of a formula. Ordinary transport still validates every qualified
// operand against the caption timeline, cuts, and axis changes.
#[derive(Clone, Copy, PartialEq, Eq)]
enum FrameKind { Let, Lambda, Group, Array, Aggregate }

struct Frame {
    kind: FrameKind,
    start: usize,
    argument: usize,
    pending: Option<String>,
    names: BTreeSet<String>,
}

impl Frame {
    fn new(kind: FrameKind, start: usize) -> Self {
        Self { kind, start, argument: 0, pending: None, names: BTreeSet::new() }
    }
}

// Mirror workbook-revision-formula.ts. Keep references and lexical scopes in
// one pass so an address in a LET value cannot leak a name into its initializer.
fn independent_expression(formula: &str, has_local_binding: bool) -> bool {
    let operator = |ch: char| ch.is_whitespace() || "=+-*/^%&<>(),;{}".contains(ch);
    let mut endpoints = formula_references::references(formula).into_iter().peekable();
    let mut frames: Vec<Frame> = Vec::new();
    let mut reductions_open = 0usize;
    let mut visible = BTreeMap::<String, usize>::new();
    let mut remaining = formula;
    while let Some(ch) = remaining.chars().next() {
        let cursor = formula.len() - remaining.len();
        if endpoints.peek().is_some_and(|point| point.start < cursor) { return false; }
        if let Some(first) = endpoints.next_if(|point| point.start == cursor) {
            if first.prefix.is_empty() && !has_local_binding { return false; }
            let last = endpoints.next_if(|point| formula[first.end..point.start].trim() == ":");
            remaining = &formula[last.map_or(first.end, |point| point.end)..];
            continue;
        }
        if ch == '"' {
            let Some(end) = remaining[1..].find('"') else { return false };
            remaining = &remaining[end + 2..];
        } else if ch == '#' {
            let Some(error) = ["#REF!", "#DIV/0!", "#VALUE!", "#NUM!", "#NULL!", "#CALC!",
                "#SPILL!", "#NAME?", "#N/A", "#GETTING_DATA"].into_iter().find(|error| {
                    remaining.get(..error.len()).is_some_and(|prefix| prefix.eq_ignore_ascii_case(error))
                }) else { return false };
            remaining = &remaining[error.len()..];
            // A binding cannot make a damaged #NAME?B2 operand transportable.
            if remaining.chars().next().is_some_and(|next| !operator(next)) {
                return false;
            }
        } else if ch.is_ascii_digit() || ch == '.' {
            let bytes = remaining.as_bytes();
            let mut end = bytes.iter().take_while(|b| b.is_ascii_digit()).count();
            if bytes.get(end) == Some(&b'.') {
                end += 1;
                while bytes.get(end).is_some_and(u8::is_ascii_digit) { end += 1; }
                if end == 1 { return false; }
            }
            if matches!(bytes.get(end), Some(b'e' | b'E')) {
                end += 1;
                if matches!(bytes.get(end), Some(b'+' | b'-')) { end += 1; }
                if !bytes.get(end).is_some_and(u8::is_ascii_digit) { return false; }
                while bytes.get(end).is_some_and(u8::is_ascii_digit) { end += 1; }
            }
            remaining = &remaining[end..];
        } else if ch.is_alphabetic() || matches!(ch, '_' | '\\') {
            let length = remaining.find(|c: char| !formula_references::identifier(c)).unwrap_or(remaining.len());
            let (word, rest) = remaining.split_at(length);
            // Match the runtime's lexical key without touching the XML spelling.
            let name = word.to_uppercase();
            let next = rest.trim_start();
            if rest.starts_with('[') {
                let Some(length) = operands::table_selector(rest) else { return false; };
                if reductions_open == 0 || visible.contains_key(&name) { return false; }
                remaining = &rest[length..];
                continue;
            }
            if let Some(body) = next.strip_prefix('(') {
                let kind = match name.strip_prefix("_XLFN.").unwrap_or(&name) {
                    "LET" => FrameKind::Let,
                    "LAMBDA" => FrameKind::Lambda,
                    "INDIRECT" if operands::literal_indirect(body, reductions_open > 0) => FrameKind::Group,
                    _ if visible.contains_key(&name) => FrameKind::Group,
                    "SUM" | "AVERAGE" | "MIN" | "MAX" | "COUNT" | "COUNTA" | "SUMPRODUCT" | "ROWS" | "COLUMNS" => {
                        reductions_open += 1;
                        FrameKind::Aggregate
                    }
                    "ABS" | "ROUND" | "LEN" | "IF" | "IFERROR" | "IFNA" | "AND" | "OR" | "NOT"
                    | "ISERROR" | "ISNA" | "ISNUMBER" | "ISTEXT" | "SUMIF" | "SUMIFS" | "COUNTIF" | "COUNTIFS"
                    | "AVERAGEIF" | "AVERAGEIFS" | "MAP" | "BYROW" | "BYCOL" | "REDUCE" | "SCAN" | "MAKEARRAY" => FrameKind::Group,
                    "FILTER" | "SORT" | "SORTBY" | "UNIQUE" | "SEQUENCE" | "TAKE" | "DROP" | "CHOOSECOLS"
                    | "CHOOSEROWS" | "HSTACK" | "VSTACK" | "TOCOL" | "TOROW" | "TRANSPOSE" | "WRAPROWS"
                    | "WRAPCOLS" | "EXPAND" | "XLOOKUP" | "XMATCH" | "_XLWS.FILTER" | "_XLWS.SORT"
                        if reductions_open > 0 => FrameKind::Group,
                    _ => return false,
                };
                frames.push(Frame::new(kind, formula.len() - body.len()));
                remaining = body;
                continue;
            }
            if let Some(frame) = frames.last_mut()
                && (frame.kind == FrameKind::Lambda || frame.kind == FrameKind::Let && frame.argument % 2 == 0)
                && next.starts_with([',', ';']) && formula[frame.start..cursor].trim().is_empty() {
                let local = name.strip_prefix("_XLPM.").unwrap_or(&name);
                if !local.chars().next().is_some_and(|c| c.is_alphabetic() || matches!(c, '_' | '\\'))
                    || local.contains('.')
                    || matches!(local, "R" | "C" | "TRUE" | "FALSE" | "LET" | "LAMBDA" | "INDIRECT" | "OFFSET") || frame.names.contains(&name) {
                    return false;
                }
                frame.pending = Some(name);
            } else if !matches!(name.as_str(), "TRUE" | "FALSE") && !visible.contains_key(&name) {
                return false;
            }
            remaining = rest;
        } else if operator(ch) {
            match ch {
                '(' | '{' => frames.push(Frame::new(if ch == '{' { FrameKind::Array } else { FrameKind::Group }, cursor + 1)),
                ')' | '}' => {
                    let Some(frame) = frames.pop() else { return false };
                    if frame.kind == FrameKind::Aggregate { reductions_open -= 1; }
                    if (frame.kind == FrameKind::Array) != (ch == '}') { return false; }
                    if frame.kind == FrameKind::Let && (frame.argument < 2 || frame.argument % 2 != 0) { return false; }
                    if matches!(frame.kind, FrameKind::Let | FrameKind::Lambda)
                        && formula[frame.start..cursor].trim().is_empty() { return false; }
                    for name in frame.names {
                        let Some(count) = visible.get_mut(&name) else { return false };
                        *count -= 1;
                        if *count == 0 { visible.remove(&name); }
                    }
                }
                ',' | ';' => {
                    if let Some(frame) = frames.last_mut() && matches!(frame.kind, FrameKind::Let | FrameKind::Lambda) {
                        if frame.pending.is_none() || formula[frame.start..cursor].trim().is_empty() { return false; }
                        if frame.kind == FrameKind::Lambda || frame.argument % 2 == 1 {
                            let Some(name) = frame.pending.take() else { return false };
                            *visible.entry(name.clone()).or_default() += 1;
                            frame.names.insert(name);
                        }
                        frame.argument += 1;
                        frame.start = cursor + 1;
                    }
                }
                _ => {}
            }
            remaining = &remaining[ch.len_utf8()..];
        } else {
            return false;
        }
    }
    frames.is_empty() && endpoints.next().is_none()
}

fn transportable_expression(entry: &RevisionEntry, has_local_binding: bool) -> bool {
    [&entry.before, &entry.after].into_iter().all(|cell| {
        cell.as_ref().and_then(|cell| cell.formula.as_deref())
            .is_none_or(|formula| independent_expression(formula, has_local_binding))
    })
}

pub(super) fn project_pair(
    entry: &mut RevisionEntry,
    context: &Context<'_>,
    owner_moves: &[usize],
    final_sheet: u32,
    budget: &mut usize,
) -> Option<()> {
    let local_binding = !owner_moves.is_empty() && [context.owner, final_sheet].into_iter().all(|id| {
        context.moved_label(id).is_some() && !context.captions.ambiguous.contains(&id)
            && !context.unavailable.contains(&id)
    });
    if !owner_moves.is_empty() && !transportable_expression(entry, local_binding) { return None; }
    let changes = context.axes.get(&context.owner).map(Vec::as_slice).unwrap_or_default();
    let before = entry.before.as_mut()?;
    let after = entry.after.as_mut()?;
    let old = match before.formula.as_deref() {
        Some(value) => Some(scoped_for_owner(value, changes, Some(context), owner_moves, budget)?),
        None => None,
    };
    let new = match after.formula.as_deref() {
        Some(value) => Some(scoped_for_owner(value, changes, Some(context), owner_moves, budget)?),
        None => None,
    };
    before.formula = old;
    after.formula = new;
    if local_binding { entry.formula_owner_native_sheet_id = Some(final_sheet); }
    Some(())
}

pub(super) fn write(cell: &mut Element, snapshot: Option<&RevisionCell>) -> Result<(), String> {
    if let Some(formula) = cell.child_mut("f") {
        let expression = snapshot
            .and_then(|source| source.formula.as_deref())
            .and_then(|source| source.strip_prefix('='))
            .ok_or("Missing projected XLSX revision formula")?;
        formula.set_text(expression);
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::axis::{RevisionAxisAction, RevisionAxisChange};

    #[test]
    fn array_inputs_in_cross_sheet_snapshot_require_a_scalar_reduction_and_closed_operands() {
        for (formula, allowed) in [
            ("=SUM(_xlfn._xlws.FILTER('O''Neil'!B1:B4,'O''Neil'!B1:B4>0))", true),
            ("=SUM(UNIQUE({1;1;2}))", true),
            ("=ROWS(_xlfn._xlws.SORT(VSTACK({1;2},SEQUENCE(2))))", true),
            ("=SUM(TAKE(SORTBY({1;2},{2;1}),1))", true),
            ("=SUM(UNIQUE(B1:B4))", false),
            ("=SUM(UNIQUE(FreeName))", false),
            ("=SUM(FILTER(OFFSET(A1,1,0),TRUE))", false),
            ("=SUM(1)+SEQUENCE(2)", false),
            ("=LET(SUM,LAMBDA(x,x),SUM(SEQUENCE(2)))", false),
            ("=SUM(_xlfn._xlws.UNKNOWN({1;2}))", false),
        ] {
            assert_eq!(super::independent_expression(formula, false), allowed, "{formula}");
        }
    }

    #[test]
    fn quoted_sheet_captions_cannot_hide_dynamic_calls() {
        assert!(super::static_references(r#"='A"B''C'!A1+LEN("[x]")"#, true));
        assert!(!super::static_references(r#"='A"B''C'!A1 OFFSET (A1,2,3)"#, true));
        assert!(!super::static_references("='[1]External'!A2", false));
    }

    #[test]
    fn axis_projection_distinguishes_literal_errors_from_lost_references() {
        let edits = [RevisionAxisChange {
            action: RevisionAxisAction::InsertRow,
            start: 1,
            end: 1,
            current_interval: None,
            removed_cells: Vec::new(),
        }];
        let mut budget = 100;
        let source = r##"=IF(1,A3+LEN("#REF!"),#REF!)"##;
        let expected = r##"=IF(1,A4+LEN("#REF!"),#REF!)"##;
        assert_eq!(super::project(source, &edits, &mut budget).as_deref(), Some(expected));
        assert!(super::project("=SUM(A3:A1048576)", &edits, &mut budget).is_none());
    }

    #[test]
    fn literal_bangs_do_not_mask_qualified_names_or_broken_operands() {
        for (formula, expected) in [
            (r##"=IF(A1,#REF!,#DIV/0!)+LEN("Data!A1")"##, true),
            ("=SUM(Data!$B3:Data!A$1)", true),
            ("=SUM(One:Two!A1)", false),
            ("=Data!Rate+#REF!", false),
            ("=#REF!$A$1", false),
            ("=#REF!A1", false),
        ] {
            let references = super::formula_references::references(formula);
            assert_eq!(super::bound_qualifiers(formula, &references), expected, "{formula}");
        }
    }

    #[test]
    fn unrelated_cross_sheet_cut_does_not_resolve_a_remote_landing() {
        let rect = super::RevisionRange { start_row: 0, end_row: 0, start_col: 0, end_col: 0 };
        let cut = super::Cut::returned(1, 37, rect, 42, rect);
        let mut first = super::formula_references::references("B2").remove(0);
        let mut last = first.clone();
        assert_eq!(super::transport_cut(&cut, &mut first, &mut last, None,
            || panic!("unrelated operand must not visit the landing")), Some(false));
    }

    #[test]
    fn clipped_ranges_retain_reversed_markers_and_quoted_literals() {
        let edits = [RevisionAxisChange {
            action: RevisionAxisAction::DeleteRow,
            start: 1,
            end: 2,
            current_interval: None,
            removed_cells: Vec::new(),
        }];
        let mut budget = 100;
        let source = r#"=SUM($A$2:B5,C3 : $D$1,5:$2,A:C)+LEN("A2:B5")"#;
        let expected = r#"=SUM($A$2:B3,C1 : $D$1,3:$2,A:C)+LEN("A2:B5")"#;
        assert_eq!(super::project(source, &edits, &mut budget).as_deref(), Some(expected));
        assert!(super::project("=SUM(A2:B3)", &edits, &mut budget).is_none());
        assert!(super::project("=SUM(A2:B5:C8)", &edits, &mut budget).is_none());
    }
}
