//! Replay only worksheet captions in known chart references. Workbook owner,
//! ranges, functions, literals and whitespace remain native.
use super::super::{CHART_NS, invalid};
use super::{Element, ExportError, chart_native_merge};
use office_io_common::formula_references;
use serde_json::Value;
use std::collections::{BTreeMap, BTreeSet};

fn qualifier(input: &str) -> Option<(String, &str)> {
    if let Some(quoted) = input.strip_prefix('\'') {
        let mut caption = String::new();
        let mut chars = quoted.chars();
        while let Some(c) = chars.next() {
            if c != '\'' {
                caption.push(c);
                continue;
            }
            match chars.next()? {
                '\'' => caption.push('\''),
                '!' => return Some((caption, chars.as_str())),
                _ => return None,
            }
        }
        None
    } else {
        let (caption, tail) = input.split_once('!')?;
        if caption.contains(['\'', '"', '(', ')', '=', '+', '-', '*', '/', ',', ' ']) {
            return None;
        }
        Some((caption.into(), tail))
    }
}

fn local_caption<'a>(caption: &'a str, book: &str) -> Option<(&'a str, &'a str)> {
    if let Some(external) = caption.strip_prefix('[') {
        let (file, sheet) = external.split_once(']')?;
        if !file.eq_ignore_ascii_case(book) || sheet.is_empty() {
            return None;
        }
        Some((&caption[..file.len() + 2], sheet))
    } else if caption.contains(['[', ']']) || caption.eq_ignore_ascii_case(book) {
        None
    } else {
        Some(("", caption))
    }
}

fn valid_endpoint(name: &str) -> bool {
    !name.is_empty()
        && name.encode_utf16().count() <= 31
        && !name.contains(['[', ']', ':', '\\', '/', '?', '*'])
        && !name.chars().any(char::is_control)
        && !name.starts_with('\'')
        && !name.ends_with('\'')
}

#[derive(Default)]
struct SheetBindings {
    targets: BTreeMap<String, String>,
    owners: BTreeMap<String, String>,
}

fn compatible(before: &str, after: &str, book: &str, bindings: &mut SheetBindings) -> bool {
    if before == after
        || before.encode_utf16().count() > 32_768
        || after.encode_utf16().count() > 32_768
        || before.contains(['\0', '\u{1}'])
        || after.contains(['\0', '\u{1}'])
    {
        return false;
    }
    let original = formula_references::sheet_qualifier_spans(before);
    let target = formula_references::sheet_qualifier_spans(after);
    if original.is_empty() || original.len() != target.len() {
        return false;
    }
    let (mut left, mut right) = (0, 0);
    for (old_range, new_range) in original.into_iter().zip(target) {
        if before[left..old_range.start] != after[right..new_range.start] {
            return false;
        }
        left = old_range.end;
        right = new_range.end;
        let old_token = &before[old_range];
        let new_token = &after[new_range];
        let Some((old, "")) = qualifier(old_token) else {
            return false;
        };
        let Some((new, "")) = qualifier(new_token) else {
            return false;
        };
        let Some((source, previous)) = local_caption(&old, book) else {
            // A foreign cache or a workbook-level name is never renamed.
            if old_token != new_token {
                return false;
            }
            continue;
        };
        let Some((destination, next)) = local_caption(&new, book) else {
            return false;
        };
        if source != destination
            || previous.matches(':').count() != next.matches(':').count()
            || previous.matches(':').count() > 1
        {
            return false;
        }
        if old == new {
            if old_token != new_token {
                return false;
            }
        } else if new_token != format!("'{}'!", new.replace('\'', "''")) {
            return false;
        }
        // Bind each endpoint separately so an interval and a single-sheet
        // operand cannot disagree on the identity of their shared sheet.
        for (from, to) in previous.split(':').zip(next.split(':')) {
            if !valid_endpoint(from) || !valid_endpoint(to) {
                return false;
            }
            let key = from.to_lowercase();
            let name = to.to_lowercase();
            if bindings
                .targets
                .insert(key.clone(), name.clone())
                .is_some_and(|mapped| mapped != name)
                || bindings
                    .owners
                    .insert(name, key.clone())
                    .is_some_and(|owner| owner != key)
            {
                return false;
            }
        }
    }
    left < before.len() && before[left..] == after[right..]
}

pub(super) fn apply(
    root: &mut Element,
    changes: &Value,
    references: &Value,
    path: &str,
) -> Result<(), ExportError> {
    let book = path.rsplit('/').next().unwrap_or_default();
    let formulas = references
        .as_array()
        .ok_or_else(|| invalid("chart rename lacks references"))?
        .iter()
        .filter_map(|entry| entry["formula"].as_str())
        .collect::<BTreeSet<_>>();
    let changes = changes
        .as_array()
        .filter(|list| !list.is_empty() && list.len() <= formulas.len())
        .ok_or_else(|| invalid("invalid chart rename count"))?;
    let mut patches = BTreeMap::new();
    let mut destinations = BTreeSet::new();
    let mut bindings = SheetBindings::default();
    for change in changes {
        let original = change["original"]
            .as_str()
            .ok_or_else(|| invalid("missing native chart reference"))?;
        let formula = change["formula"]
            .as_str()
            .ok_or_else(|| invalid("missing renamed chart reference"))?;
        if !formulas.contains(formula)
            || !destinations.insert(formula)
            || !compatible(original, formula, book, &mut bindings)
            || patches.insert(original, formula).is_some()
        {
            return Err(invalid(
                "embedded chart rename changed the workbook owner or formula range",
            ));
        }
    }
    fn update(node: &mut Element, patches: &BTreeMap<&str, &str>, applied: &mut BTreeSet<String>) {
        if !matches!(
            node.namespace.as_str(),
            CHART_NS | chart_native_merge::STRICT_CHART_NS
        ) || node.name == "extLst"
        {
            return;
        }
        if node.name == "f"
            && let Some(formula) = patches.get(node.text.trim())
        {
            applied.insert(node.text.trim().into());
            let leading = node.text.len() - node.text.trim_start().len();
            let trailing = node.text.trim_end().len();
            let patched = format!(
                "{}{formula}{}",
                &node.text[..leading],
                &node.text[trailing..]
            );
            node.set_text(patched);
        }
        for child in &mut node.children {
            update(child, patches, applied);
        }
    }
    let mut applied = BTreeSet::new();
    update(root, &patches, &mut applied);
    if applied.len() != patches.len() {
        return Err(invalid("embedded chart rename lost a native reference"));
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::SheetBindings;

    fn compatible(before: &str, after: &str, book: &str) -> bool {
        super::compatible(before, after, book, &mut SheetBindings::default())
    }

    #[test]
    fn embedded_chart_references_use_one_sheet_mapping_across_series() {
        let book = "Metrics.xlsx";
        for (source, target) in [
            ("Data!B2", "'West'!B2"),
            ("Other!B2", "'East'!B2"),
            ("SUM(Data:Last!A1)", "SUM('West:Last'!A1)"),
        ] {
            let mut bindings = SheetBindings::default();
            assert!(
                super::compatible("Data!A1", "'East'!A1", book, &mut bindings),
                "first series binds its category to East"
            );
            assert!(
                super::compatible(
                    "[Metrics.xlsx]Data!B1",
                    "'[Metrics.xlsx]East'!B1",
                    book,
                    &mut bindings
                ),
                "the same sheet may also use an embedded workbook qualifier"
            );
            assert!(
                !super::compatible(source, target, book, &mut bindings),
                "conflicting mappings must be refused across formulas: {source} => {target}"
            );
        }
    }

    #[test]
    fn compound_chart_rename_replays_all_and_only_internal_captions() {
        let book = "Metrics.xlsx";
        let original = r#"OFFSET(Data!$B$2,0,0,COUNTA(Data!$A$2:$A$4),1)+N("Data!B2")"#;
        let edited =
            r#"OFFSET('Q1 O''Brien'!$B$2,0,0,COUNTA('Q1 O''Brien'!$A$2:$A$4),1)+N("Data!B2")"#;
        assert!(compatible(original, edited, book));
        for altered in [
            edited.replace("$A$4", "$A$5"),
            edited.replace("Data!B2", "New!B2"),
            edited.replacen("Q1 O''Brien", "Other", 1),
            edited.replace("COUNTA", "COUNT"),
            edited.replace("Q1 O''Brien", "[Other.xlsx]Data"),
        ] {
            assert!(!compatible(original, &altered, book));
        }
        assert!(compatible(
            "OFFSET(A!B2,B!A2,0)",
            "OFFSET('B'!B2,'A'!A2,0)",
            book
        ));
        assert!(!compatible(
            "OFFSET(A!B2,B!A2,0)",
            "OFFSET('C'!B2,'C'!A2,0)",
            book
        ));
        assert!(compatible("SUM(A:B!A1)", "SUM('C:D'!A1)", book));
        assert!(!compatible("SUM(A:B!A1)", "SUM('C'!A1)", book));
        assert!(!compatible(
            "Metrics.xlsx!LiveValues",
            "'Data'!LiveValues",
            book
        ));
        assert!(compatible(
            "'[Metrics.xlsx]Data'!$A$2",
            "'[Metrics.xlsx]West'!$A$2",
            book
        ));
    }

    #[test]
    fn intervals_and_external_names_keep_their_owners_and_operand_shapes() {
        let book = "Metrics.xlsx";
        let original =
            "OFFSET(Data!B2,0,0,SUM([Metrics.xlsx]Data:Last!A1,[Other.xlsx]Data!Size),1)";
        let edited =
            "OFFSET('East'!B2,0,0,SUM('[Metrics.xlsx]East:Last'!A1,[Other.xlsx]Data!Size),1)";
        assert!(
            compatible(original, edited, book),
            "a shared endpoint may be renamed once"
        );
        for bad in [
            edited.replace("East:Last", "West:Last"),
            edited.replace("Data!Size", "East!Size"),
            edited.replace("Other.xlsx", "Different.xlsx"),
            edited.replace("East:Last", "East:East"),
            edited.replace("East:Last", "East:Last:Third"),
            edited.replace("A1", "A3"),
        ] {
            assert!(
                !compatible(original, &bad, book),
                "invalid rewrite accepted: {bad}"
            );
        }
    }

    #[test]
    fn compound_embedded_owners_are_immutable_and_share_local_bindings() {
        let book = "Metrics.xlsx";
        let original = r#"OFFSET([Metrics.xlsx]Data!$B$2,0,0,COUNTA('[Metrics.xlsx]Data'!$A$2:$A$4),1)+N("[Metrics.xlsx]Data!A2")"#;
        let edited = r#"OFFSET('[Metrics.xlsx]Q1 O''Brien'!$B$2,0,0,COUNTA('[Metrics.xlsx]Q1 O''Brien'!$A$2:$A$4),1)+N("[Metrics.xlsx]Data!A2")"#;
        assert!(compatible(original, edited, book));
        for bad in [
            edited.replacen("Metrics", "Other", 1),
            edited.replacen("[Metrics.xlsx]", "", 1),
            edited.replacen("Q1 O''Brien", "West", 1),
            edited.replace("$B$2", "$B$3"),
            edited.replace("Data!A2", "Other!A2"),
        ] {
            assert!(!compatible(original, &bad, book));
        }
        let mixed = "OFFSET(Data!A1,0,0,COUNTA([Metrics.xlsx]Data!A1:A4),1)";
        let next = "OFFSET('West'!A1,0,0,COUNTA('[Metrics.xlsx]West'!A1:A4),1)";
        assert!(compatible(mixed, next, book));
        assert!(!compatible(mixed, &next.replacen("West", "East", 1), book));
    }
}
