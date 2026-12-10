//! Preserve the native PDF page label ranges when the physical page order changes.

use std::collections::{BTreeMap, BTreeSet};

use lopdf::{Dictionary, Document, Object, dictionary};

use crate::document::page_tree::PdfError;
use crate::navigation::link_write;

const MAX_DEPTH: usize = 64;
const MAX_NODES: usize = 4_000;

pub(crate) struct PageLabelRange {
    index: usize,
    numbered: bool,
    start: i64,
    label: Dictionary,
}

pub(crate) fn read_ranges(
    document: &Document,
    page_count: usize,
    budget: &mut usize,
) -> Result<Vec<PageLabelRange>, PdfError> {
    let Ok(tree) = document.catalog()?.get(b"PageLabels") else {
        return Ok(Vec::new());
    };
    let mut pending = vec![(tree, 0)];
    let mut visited = BTreeSet::new();
    let mut ranges = BTreeMap::new();
    let mut inspected = 0;
    while let Some((node, depth)) = pending.pop() {
        inspected += 1;
        let (id, value) = document.dereference(node)?;
        if depth >= MAX_DEPTH || inspected > MAX_NODES {
            return Err(PdfError::Limit);
        }
        if id.is_some_and(|id| !visited.insert(id)) {
            return Err(PdfError::Invalid("Repeated PDF page label node"));
        }
        let node = value.as_dict()?;
        if node.has(b"Nums") {
            let pairs = node.get_deref(b"Nums", document)?.as_array()?;
            let (pairs, leftover) = pairs.as_chunks::<2>();
            if !leftover.is_empty() || pairs.len() > page_count.saturating_sub(ranges.len()) {
                return Err(PdfError::Invalid("Invalid PDF page label ranges"));
            }
            for [index, label] in pairs {
                let index = usize::try_from(document.dereference(index)?.1.as_i64()?)
                    .ok()
                    .filter(|index| *index < page_count && !ranges.contains_key(index))
                    .ok_or(PdfError::Invalid("Invalid PDF page label index"))?;
                let (_, label) = document.dereference(label)?;
                let dictionary = label.as_dict()?;
                let numbered = dictionary.get_deref(b"S", document).is_ok_and(|style| {
                    style
                        .as_name()
                        .is_ok_and(|name| matches!(name, b"D" | b"R" | b"r" | b"A" | b"a"))
                });
                let start = dictionary
                    .get_deref(b"St", document)
                    .and_then(Object::as_i64)
                    .unwrap_or(1)
                    .max(1);
                link_write::charge_inline(label, budget, 0)?;
                ranges.insert(
                    index,
                    PageLabelRange {
                        index,
                        numbered,
                        start,
                        label: dictionary.clone(),
                    },
                );
            }
        }
        if node.has(b"Kids") {
            let children = node.get_deref(b"Kids", document)?.as_array()?;
            if children.len() > MAX_NODES.saturating_sub(inspected + pending.len()) {
                return Err(PdfError::Limit);
            }
            pending.extend(children.iter().map(|child| (child, depth + 1)));
        }
    }
    Ok(ranges.into_values().collect())
}

// Page labels are optional display metadata. Limit expansion independently of the
// native preservation path: a short /St can describe billions of Roman letters.
const MAX_DISPLAY_LABEL_BYTES: usize = 1024;
const MAX_DISPLAY_BYTES: usize = 1024 * 1024;

fn suffix(style: &[u8], number: i64) -> Option<String> {
    if number < 1 {
        return None;
    }
    match style {
        b"D" => Some(number.to_string()),
        b"A" | b"a" => {
            let count = usize::try_from((number - 1) / 26 + 1).ok()?;
            if count > MAX_DISPLAY_LABEL_BYTES {
                return None;
            }
            let base = if style == b"A" { b'A' } else { b'a' };
            Some(
                char::from(base + ((number - 1) % 26) as u8)
                    .to_string()
                    .repeat(count),
            )
        }
        b"R" | b"r" => {
            if number / 1000 > MAX_DISPLAY_LABEL_BYTES as i64 {
                return None;
            }
            let mut rest = number;
            let mut output = String::new();
            for (n, letters) in [
                (1000, "M"),
                (900, "CM"),
                (500, "D"),
                (400, "CD"),
                (100, "C"),
                (90, "XC"),
                (50, "L"),
                (40, "XL"),
                (10, "X"),
                (9, "IX"),
                (5, "V"),
                (4, "IV"),
                (1, "I"),
            ] {
                for _ in 0..rest / n {
                    output.push_str(letters);
                }
                rest %= n;
            }
            if style == b"r" {
                output.make_ascii_lowercase();
            }
            Some(output)
        }
        b"" => Some(String::new()),
        _ => None,
    }
}

/// A missing or malformed optional number tree must not prevent reading the PDF.
/// Preserve native dictionaries even when display expansion exceeds its budget.
pub(crate) fn display_labels(
    document: &Document,
    count: usize,
    budget: usize,
) -> Option<Vec<String>> {
    let mut remaining = budget.min(MAX_DISPLAY_BYTES);
    let ranges = read_ranges(document, count, &mut remaining).ok()?;
    if ranges.first()?.index != 0 {
        return None;
    }
    let mut labels = Vec::with_capacity(count);
    for (i, range) in ranges.iter().enumerate() {
        let prefix = if range.label.has(b"P") {
            let value = range.label.get_deref(b"P", document).ok()?;
            if value.as_str().ok()?.len() > MAX_DISPLAY_LABEL_BYTES * 2 + 2 {
                return None;
            }
            lopdf::decode_text_string(value).ok()?
        } else {
            String::new()
        };
        if prefix.len() > MAX_DISPLAY_LABEL_BYTES {
            return None;
        }
        let style = if range.label.has(b"S") {
            range.label.get_deref(b"S", document).ok()?.as_name().ok()?
        } else {
            b""
        };
        let end = ranges.get(i + 1).map_or(count, |next| next.index);
        for offset in 0..end - range.index {
            let suffix = if style.is_empty() {
                String::new()
            } else {
                suffix(style, range.start.checked_add(offset as i64)?)?
            };
            let size = prefix.len() + suffix.len();
            if size > MAX_DISPLAY_LABEL_BYTES {
                return None;
            }
            remaining = remaining.checked_sub(size)?;
            let mut label = String::with_capacity(size);
            label.push_str(&prefix);
            label.push_str(&suffix);
            labels.push(label);
        }
    }
    Some(labels)
}

pub(crate) fn append_numbers(
    numbers: &mut Vec<Object>,
    ranges: &[PageLabelRange],
    first: usize,
    indices: impl IntoIterator<Item = Option<usize>>,
    budget: &mut usize,
) -> Result<(), PdfError> {
    let mut previous: Option<(usize, usize)> = None;
    for (offset, source_index) in indices.into_iter().enumerate() {
        let index = first + offset;
        let (source_index, range_index) =
            if let Some(source_index) = source_index.filter(|_| !ranges.is_empty()) {
                (
                    source_index,
                    ranges.partition_point(|range| range.index <= source_index),
                )
            } else {
                (index, 0)
            };
        if previous.is_some_and(|(prior, range)| prior + 1 == source_index && range == range_index)
        {
            previous = Some((source_index, range_index));
            continue;
        }
        previous = Some((source_index, range_index));
        let label = if range_index == 0 {
            dictionary! { "S" => "D", "St" => source_index as i64 + 1 }
        } else {
            let range = &ranges[range_index - 1];
            let mut label = range.label.clone();
            if range.numbered {
                let number = range
                    .start
                    .checked_add((source_index - range.index) as i64)
                    .ok_or(PdfError::Invalid("PDF page label number exceeds its range"))?;
                label.set("St", number);
            }
            label
        };
        let label = Object::Dictionary(label);
        link_write::charge_inline(&label, budget, 0)?;
        numbers.push(Object::Integer(index as i64));
        numbers.push(label);
    }
    Ok(())
}

// The fixed ONLYOFFICE PdfFile/SrcWriter/Catalog.cpp AddPageLabel writer
// emits the sorted zero-based starts as the catalog's /PageLabels /Nums.
pub(crate) fn write_numbers(document: &mut Document, numbers: Vec<Object>) -> Result<(), PdfError> {
    document
        .catalog_mut()?
        .set("PageLabels", dictionary! { "Nums" => numbers });
    Ok(())
}

#[cfg(test)]
mod display_tests {
    use super::*;

    #[test]
    fn indirect_label_ranges_include_prefixes_offsets_and_prefix_only_pages() {
        let mut doc = Document::new();
        let prefix = doc.add_object(lopdf::text_string("章-"));
        let roman = doc.add_object(dictionary! { "S" => "r", "P" => prefix, "St" => 4 });
        let alpha = doc.add_object(dictionary! { "S" => "A", "St" => 26 });
        let plain = doc.add_object(dictionary! { "P" => lopdf::text_string("Index") });
        let leaf = doc.add_object(dictionary! { "Nums" => vec![Object::Integer(0), roman.into(), Object::Integer(2), alpha.into(), Object::Integer(5), plain.into()] });
        let root = doc.add_object(dictionary! { "Type" => "Catalog", "PageLabels" => dictionary! { "Kids" => vec![Object::Reference(leaf)] } });
        doc.trailer.set("Root", root);
        assert_eq!(
            display_labels(&doc, 7, MAX_DISPLAY_BYTES).unwrap(),
            ["章-iv", "章-v", "Z", "AA", "BB", "Index", "Index"]
        );
        doc.get_dictionary_mut(alpha).unwrap().set("St", i64::MAX);
        assert!(display_labels(&doc, 7, MAX_DISPLAY_BYTES).is_none());
        assert_eq!(
            doc.get_dictionary(alpha)
                .unwrap()
                .get(b"St")
                .unwrap()
                .as_i64()
                .unwrap(),
            i64::MAX
        );
    }

    #[test]
    fn number_styles_and_expansion_limits() {
        for (style, n, result) in [
            ("D", 1729, "1729"),
            ("R", 1994, "MCMXCIV"),
            ("r", 4001, "mmmmi"),
            ("a", 53, "aaa"),
            ("", 2, ""),
        ] {
            assert_eq!(suffix(style.as_bytes(), n).as_deref(), Some(result));
        }
        assert!(suffix(b"R", i64::MAX).is_none());
        assert!(suffix(b"A", i64::MAX).is_none());
    }
}
