//! A workbook sheet rename may change the first qualifier of a known chart
//! reference. Keep both its workbook owner and its complete expression tail.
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

fn compatible(before: &str, after: &str, book: &str) -> bool {
    let Some((old, suffix)) = qualifier(before) else { return false; };
    let Some((new, tail)) = qualifier(after) else { return false; };
    let Some((source, _)) = sheet(&old, book) else { return false; };
    let Some((target, _)) = sheet(&new, book) else { return false; };
    source == target && !suffix.is_empty() && suffix == tail && old != new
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
        if !formulas.contains(formula) || formula.encode_utf16().count() > 32_768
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
