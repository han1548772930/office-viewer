//! Replay only worksheet captions in known chart references. Workbook owner,
//! ranges, functions, literals and whitespace remain native.
use office_io_common::formula_references::{references, rewrite_sheet_qualifiers, sheet_qualifiers};
use std::collections::{BTreeMap, BTreeSet};
use serde_json::Value;
use super::{Element, ExportError, chart_native_merge};
use super::super::{CHART_NS, invalid};

fn qualifier(input: &str) -> Option<(String, &str)> {
    if let Some(quoted) = input.strip_prefix('\'') {
        let mut caption = String::new();
        let mut chars = quoted.chars();
        while let Some(c) = chars.next() {
            if c != '\'' { caption.push(c); continue; }
            match chars.next()? {
                '\'' => caption.push('\''),
                '!' => return Some((caption, chars.as_str())),
                _ => return None,
            }
        }
        None
    } else {
        let (caption, tail) = input.split_once('!')?;
        if caption.contains(['\'', '"', '(', ')', '=', '+', '-', '*', '/', ',', ' ']) { return None; }
        Some((caption.into(), tail))
    }
}

fn sheet<'a>(caption: &'a str, book: &str) -> Option<(&'a str, &'a str)> {
    let (owner, name) = if let Some(external) = caption.strip_prefix('[') {
        let (file, sheet) = external.split_once(']')?;
        if !file.eq_ignore_ascii_case(book) { return None; }
        (&caption[..file.len() + 2], sheet)
    } else { ("", caption) };
    if name.is_empty() || name.encode_utf16().count() > 31 || name.contains(['[', ']', ':', '\\', '/', '?', '*'])
        || name.chars().any(char::is_control) || name.starts_with('\'') || name.ends_with('\'')
    { return None; }
    Some((owner, name))
}

fn direct_rename(before: &str, after: &str, book: &str) -> bool {
    let Some((old, suffix)) = qualifier(before) else { return false; };
    let Some((new, tail)) = qualifier(after) else { return false; };
    let Some((source, _)) = sheet(&old, book) else { return false; };
    let Some((target, _)) = sheet(&new, book) else { return false; };
    source == target && !suffix.is_empty() && !suffix.contains('!') && suffix == tail && old != new
        && !old.eq_ignore_ascii_case(book) && !new.eq_ignore_ascii_case(book)
}

// The generic worksheet visitor deliberately ignores external books. Isolate
// only A1 prefixes identified by its sibling span reader, never string literals
// or structured table captions. Compare the rest with the normal visitor.
fn external_spans(input: &str) -> (String, Vec<String>) {
    let mut plain = String::with_capacity(input.len());
    let mut prefixes = Vec::new();
    let mut cursor = 0;
    for span in references(input) {
        if !span.prefix.contains('[') { continue; }
        plain.push_str(&input[cursor..span.start]);
        plain.push('\u{1}');
        cursor = span.start + span.prefix.len();
        prefixes.push(span.prefix);
    }
    plain.push_str(&input[cursor..]);
    (plain, prefixes)
}

fn compatible(before: &str, after: &str, book: &str) -> bool {
    if before == after || before.encode_utf16().count() > 32_768 || after.encode_utf16().count() > 32_768
        || before.contains(['\0', '\u{1}']) || after.contains(['\0', '\u{1}']) { return false; }
    if direct_rename(before, after, book) { return true; }
    let (before, external) = external_spans(before);
    let (after, rebound) = external_spans(after);
    if external.len() != rebound.len() { return false; }
    let mut bindings = BTreeMap::new();
    let mut owners = BTreeMap::new();
    let mut bind = |old: &str, new: &str| {
        let key = old.to_lowercase();
        let next = new.to_lowercase();
        bindings.insert(key.clone(), next.clone()).is_none_or(|value| value == next)
            && owners.insert(next, key.clone()).is_none_or(|value| value == key)
    };
    let mut external_change = false;
    for (left, right) in external.iter().zip(&rebound) {
        let Some((old, "")) = qualifier(left) else { return false; };
        let Some((new, "")) = qualifier(right) else { return false; };
        let Some((source, old_name)) = sheet(&old, book) else { return false; };
        let Some((target, new_name)) = sheet(&new, book) else { return false; };
        if source.is_empty() || source != target || !bind(old_name, new_name) { return false; }
        if old == new {
            if left != right { return false; }
        } else {
            if *right != format!("'{}'!", new.replace('\'', "''")) { return false; }
            external_change = true;
        }
    }
    let original = sheet_qualifiers(&before);
    let target = sheet_qualifiers(&after);
    if original.len() != target.len() { return false; }
    let mut changes = BTreeMap::new();
    let mut markers = BTreeMap::new();
    for (old, new) in original.iter().zip(&target) {
        if sheet(old, book).is_none() || sheet(new, book).is_none() || !bind(old, new) { return false; }
        markers.insert(old.to_lowercase(), "\0".to_owned());
        if old != new {
            if old.eq_ignore_ascii_case(book) || new.eq_ignore_ascii_case(book) { return false; }
            changes.insert(old.to_lowercase(), new.to_owned());
        }
    }
    // A 3D qualifier contributes two endpoints but only one token.
    (external_change || !changes.is_empty())
        && rewrite_sheet_qualifiers(&before, &markers).matches("'\0'!").count() == original.len()
        && rewrite_sheet_qualifiers(&before, &changes) == after
}

pub(super) fn apply(root: &mut Element, changes: &Value, references: &Value, path: &str) -> Result<(), ExportError> {
    let book = path.rsplit('/').next().unwrap_or_default();
    let formulas = references.as_array().ok_or_else(|| invalid("chart rename lacks references"))?
        .iter().filter_map(|entry| entry["formula"].as_str()).collect::<BTreeSet<_>>();
    let changes = changes.as_array().filter(|list| !list.is_empty() && list.len() <= formulas.len())
        .ok_or_else(|| invalid("invalid chart rename count"))?;
    let mut patches = BTreeMap::new();
    for change in changes {
        let original = change["original"].as_str().ok_or_else(|| invalid("missing native chart reference"))?;
        let formula = change["formula"].as_str().ok_or_else(|| invalid("missing renamed chart reference"))?;
        if !formulas.contains(formula)
            || !compatible(original, formula, book) || patches.insert(original, formula).is_some()
        { return Err(invalid("embedded chart rename changed the workbook owner or formula range")); }
    }
    fn update(node: &mut Element, patches: &BTreeMap<&str, &str>, applied: &mut BTreeSet<String>) {
        if !matches!(node.namespace.as_str(), CHART_NS | chart_native_merge::STRICT_CHART_NS)
            || node.name == "extLst" { return; }
        if node.name == "f" && let Some(formula) = patches.get(node.text.trim()) {
            applied.insert(node.text.trim().into());
            node.set_text(*formula);
        }
        for child in &mut node.children { update(child, patches, applied); }
    }
    let mut applied = BTreeSet::new();
    update(root, &patches, &mut applied);
    if applied.len() != patches.len() { return Err(invalid("embedded chart rename lost a native reference")); }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::compatible;

    #[test]
    fn compound_chart_rename_replays_all_and_only_internal_captions() {
        let book = "Metrics.xlsx";
        let original = r#"OFFSET(Data!$B$2,0,0,COUNTA(Data!$A$2:$A$4),1)+N("Data!B2")"#;
        let edited = r#"OFFSET('Q1 O''Brien'!$B$2,0,0,COUNTA('Q1 O''Brien'!$A$2:$A$4),1)+N("Data!B2")"#;
        assert!(compatible(original, edited, book));
        for altered in [edited.replace("$A$4", "$A$5"), edited.replace("Data!B2", "New!B2"),
            edited.replacen("Q1 O''Brien", "Other", 1), edited.replace("COUNTA", "COUNT"),
            edited.replace("Q1 O''Brien", "[Other.xlsx]Data")] {
            assert!(!compatible(original, &altered, book));
        }
        assert!(compatible("OFFSET(A!B2,B!A2,0)", "OFFSET('B'!B2,'A'!A2,0)", book));
        assert!(!compatible("OFFSET(A!B2,B!A2,0)", "OFFSET('C'!B2,'C'!A2,0)", book));
        assert!(!compatible("SUM(A:B!A1)", "SUM('C:D'!A1)", book));
        assert!(!compatible("Metrics.xlsx!LiveValues", "'Data'!LiveValues", book));
        assert!(compatible("'[Metrics.xlsx]Data'!$A$2", "'[Metrics.xlsx]West'!$A$2", book));
    }

    #[test]
    fn compound_embedded_owners_are_immutable_and_share_local_bindings() {
        let book = "Metrics.xlsx";
        let original = r#"OFFSET([Metrics.xlsx]Data!$B$2,0,0,COUNTA('[Metrics.xlsx]Data'!$A$2:$A$4),1)+N("[Metrics.xlsx]Data!A2")"#;
        let edited = r#"OFFSET('[Metrics.xlsx]Q1 O''Brien'!$B$2,0,0,COUNTA('[Metrics.xlsx]Q1 O''Brien'!$A$2:$A$4),1)+N("[Metrics.xlsx]Data!A2")"#;
        assert!(compatible(original, edited, book));
        for bad in [edited.replacen("Metrics", "Other", 1), edited.replacen("[Metrics.xlsx]", "", 1),
            edited.replacen("Q1 O''Brien", "West", 1), edited.replace("$B$2", "$B$3"),
            edited.replace("Data!A2", "Other!A2")] {
            assert!(!compatible(original, &bad, book));
        }
        let mixed = "OFFSET(Data!A1,0,0,COUNTA([Metrics.xlsx]Data!A1:A4),1)";
        let next = "OFFSET('West'!A1,0,0,COUNTA('[Metrics.xlsx]West'!A1:A4),1)";
        assert!(compatible(mixed, next, book));
        assert!(!compatible(mixed, &next.replacen("West", "East", 1), book));
    }
}
