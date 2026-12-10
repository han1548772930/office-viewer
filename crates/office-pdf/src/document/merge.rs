//! Merge complete native page graphs. Each imported file is renumbered once,
//! rather than copied independently for every page, following the page import
//! in ONLYOFFICE x2t 17bd0351 core/PdfFile/PdfEditor.cpp:2246, 2877.

use std::collections::{BTreeMap, BTreeSet};

use lopdf::{Dictionary, Document, Object, ObjectId, dictionary};

use crate::document::page_labels;
use crate::document::page_tree::{self, PdfError};
use crate::navigation::link_write;
use crate::navigation::outline;

const MAX_PAGES: usize = 4_000;
const MAX_FILES: usize = 32;
const MAX_CATALOG_COPY: usize = 8 * 1024 * 1024;

/// Native merge output and document-level structures needing further review.
#[derive(Debug)]
#[non_exhaustive]
pub struct PdfMergeResult {
    pub bytes: Vec<u8>,
    pub warnings: Vec<String>,
}

fn object_dict(document: &Document, value: &Object) -> Result<Dictionary, PdfError> {
    let object = document.dereference(value)?.1;
    let mut budget = MAX_CATALOG_COPY;
    link_write::charge_inline(object, &mut budget, 0)?;
    Ok(object.as_dict()?.clone())
}

fn array(
    document: &Document,
    dictionary: &Dictionary,
    key: &[u8],
) -> Result<Vec<Object>, PdfError> {
    let Ok(value) = dictionary.get(key) else {
        return Ok(Vec::new());
    };
    let object = document.dereference(value)?.1;
    let mut budget = MAX_CATALOG_COPY;
    link_write::charge_inline(object, &mut budget, 0)?;
    Ok(object.as_array()?.clone())
}

fn dictionary_value(
    document: &Document,
    dictionary: &Dictionary,
    key: &[u8],
) -> Result<Option<Dictionary>, PdfError> {
    dictionary
        .get(key)
        .ok()
        .map(|value| object_dict(document, value))
        .transpose()
}

pub(crate) fn flatten(
    document: &mut Document,
    root: ObjectId,
    pages: &[ObjectId],
) -> Result<(), PdfError> {
    let mut budget = MAX_CATALOG_COPY;
    for &page in pages {
        let mut attributes = Vec::new();
        for key in [b"MediaBox".as_slice(), b"CropBox", b"Resources", b"Rotate"] {
            if let Some(value) = page_tree::inherited(document, page, key)? {
                link_write::charge_inline(value, &mut budget, 0)?;
                attributes.push((key, value.clone()));
            }
        }
        let leaf = document.get_dictionary_mut(page)?;
        for (key, value) in attributes {
            leaf.set(key, value);
        }
        if !leaf.has(b"Resources") {
            leaf.set("Resources", Dictionary::new());
        }
        if !leaf.has(b"Rotate") {
            leaf.set("Rotate", 0);
        }
        if !leaf.has(b"CropBox") {
            leaf.set("CropBox", leaf.get(b"MediaBox")?.clone());
        }
        leaf.set("Parent", root);
    }
    Ok(())
}

pub(crate) fn set_page_tree(
    document: &mut Document,
    root: ObjectId,
    pages: &[ObjectId],
) -> Result<(), PdfError> {
    let tree = document.get_dictionary_mut(root)?;
    tree.set(
        "Kids",
        pages
            .iter()
            .copied()
            .map(Object::Reference)
            .collect::<Vec<_>>(),
    );
    tree.set("Count", pages.len() as i64);
    Ok(())
}

fn reference_dict(document: &mut Document, value: &Object) -> Result<ObjectId, PdfError> {
    if let Ok(id) = value.as_reference() {
        document.get_dictionary(id)?;
        return Ok(id);
    }
    let dictionary = object_dict(document, value)?;
    Ok(document.try_add_object(dictionary)?)
}

fn outline_chain(document: &Document, root: ObjectId) -> Result<Vec<ObjectId>, PdfError> {
    let mut output = Vec::new();
    let mut seen = BTreeSet::new();
    let mut next = document
        .get_dictionary(root)?
        .get(b"First")
        .ok()
        .and_then(|value| value.as_reference().ok());
    while let Some(id) = next {
        if output.len() >= MAX_PAGES || !seen.insert(id) {
            return Err(PdfError::Invalid("Invalid PDF outline sibling chain"));
        }
        output.push(id);
        next = document
            .get_dictionary(id)?
            .get(b"Next")
            .ok()
            .and_then(|value| value.as_reference().ok());
    }
    Ok(output)
}

fn merge_outline(document: &mut Document, source: &Dictionary) -> Result<(), PdfError> {
    let Ok(value) = source.get(b"Outlines") else {
        return Ok(());
    };
    let incoming = reference_dict(document, value)?;
    let incoming_children = outline_chain(document, incoming)?;
    if incoming_children.is_empty() {
        return Ok(());
    }
    let previous = document.catalog()?.get(b"Outlines").ok().cloned();
    let Some(previous) = previous else {
        document.catalog_mut()?.set("Outlines", incoming);
        return Ok(());
    };
    let target = reference_dict(document, &previous)?;
    let target_children = outline_chain(document, target)?;
    if target_children
        .len()
        .saturating_add(incoming_children.len())
        > MAX_PAGES
    {
        return Err(PdfError::Limit);
    }
    let first = incoming_children[0];
    let last = incoming_children[incoming_children.len() - 1];
    if let Some(&tail) = target_children.last() {
        document.get_dictionary_mut(tail)?.set("Next", first);
        document.get_dictionary_mut(first)?.set("Prev", tail);
    } else {
        document.get_dictionary_mut(first)?.remove(b"Prev");
    }
    for child in incoming_children {
        document.get_dictionary_mut(child)?.set("Parent", target);
    }
    let incoming_count = document
        .get_dictionary(incoming)?
        .get(b"Count")
        .ok()
        .and_then(|value| value.as_i64().ok())
        .unwrap_or(0);
    let target_dict = document.get_dictionary_mut(target)?;
    if target_children.is_empty() {
        target_dict.set("First", first);
    }
    target_dict.set("Last", last);
    let previous_count = target_dict
        .get(b"Count")
        .ok()
        .and_then(|value| value.as_i64().ok())
        .unwrap_or(0);
    target_dict.set(
        "Count",
        previous_count.max(0).saturating_add(incoming_count.max(0)),
    );
    document.catalog_mut()?.set("Outlines", target);
    Ok(())
}

fn merge_resource_dictionaries(
    document: &Document,
    target: &mut Dictionary,
    source: &Dictionary,
) -> Result<(), PdfError> {
    for (key, incoming) in source.iter() {
        let Ok(existing) = target.get(key) else {
            target.set(key.clone(), incoming.clone());
            continue;
        };
        if document.dereference(existing)?.1 == document.dereference(incoming)?.1 {
            continue;
        }
        let (Ok(mut primary), Ok(secondary)) = (
            object_dict(document, existing),
            object_dict(document, incoming),
        ) else {
            return Err(PdfError::Invalid("Incompatible AcroForm default resources"));
        };
        for (name, value) in secondary.iter() {
            if let Ok(original) = primary.get(name) {
                if document.dereference(original)?.1 != document.dereference(value)?.1 {
                    return Err(PdfError::Invalid(
                        "Conflicting AcroForm default resource names",
                    ));
                }
            } else {
                primary.set(name.clone(), value.clone());
            }
        }
        target.set(key.clone(), primary);
    }
    Ok(())
}

fn field_name(document: &Document, field: &Object) -> Option<String> {
    let field = document.dereference(field).ok()?.1.as_dict().ok()?;
    let name = field.get_deref(b"T", document).ok()?;
    lopdf::decode_text_string(name).ok()
}

fn merge_forms(
    document: &mut Document,
    source: &Dictionary,
    sequence: usize,
    warnings: &mut Vec<String>,
) -> Result<(), PdfError> {
    let Ok(incoming_ref) = source.get(b"AcroForm") else {
        return Ok(());
    };
    let old = document.catalog()?.get(b"AcroForm").ok().cloned();
    let Some(old) = old else {
        document
            .catalog_mut()?
            .set("AcroForm", incoming_ref.clone());
        return Ok(());
    };
    let incoming = object_dict(document, incoming_ref)?;
    let mut target = object_dict(document, &old)?;
    let mut fields = array(document, &target, b"Fields")?;
    let incoming_fields = array(document, &incoming, b"Fields")?;
    if fields.len().saturating_add(incoming_fields.len()) > 32_000 {
        return Err(PdfError::Limit);
    }
    if incoming.has(b"XFA") {
        warnings.push("MERGE_XFA_REQUIRES_REVIEW".into());
    }
    let da = incoming.get(b"DA").ok().cloned();
    let alignment = incoming.get(b"Q").ok().cloned();
    // Root field names in separately authored files need not denote the same field.
    let occupied: BTreeSet<_> = fields
        .iter()
        .filter_map(|field| field_name(document, field))
        .collect();
    let duplicate = incoming_fields
        .iter()
        .any(|field| field_name(document, field).is_some_and(|name| occupied.contains(&name)));
    let mut imported = Vec::with_capacity(incoming_fields.len());
    for root in incoming_fields {
        let id = reference_dict(document, &root)?;
        let field = document.get_dictionary_mut(id)?;
        if !field.has(b"DA") {
            if let Some(value) = &da {
                field.set("DA", value.clone());
            }
        }
        if !field.has(b"Q") {
            if let Some(value) = &alignment {
                field.set("Q", value.clone());
            }
        }
        imported.push(Object::Reference(id));
    }
    if duplicate && !imported.is_empty() {
        let mut suffix = sequence;
        let name = loop {
            let candidate = format!("Source {suffix}");
            if !occupied.contains(&candidate) {
                break candidate;
            }
            suffix += 1;
        };
        let root = document.try_add_object(dictionary! {
            "T" => lopdf::text_string(&name), "Kids" => imported.clone()
        })?;
        for field in imported {
            document
                .get_dictionary_mut(field.as_reference()?)?
                .set("Parent", root);
        }
        fields.push(Object::Reference(root));
    } else {
        fields.extend(imported);
    }
    target.set("Fields", fields);
    if let Some(resources) = dictionary_value(document, &incoming, b"DR")? {
        let mut merged = dictionary_value(document, &target, b"DR")?.unwrap_or_default();
        merge_resource_dictionaries(document, &mut merged, &resources)?;
        target.set("DR", merged);
    }
    let mut calculations = array(document, &target, b"CO")?;
    calculations.extend(array(document, &incoming, b"CO")?);
    if !calculations.is_empty() {
        target.set("CO", calculations);
    }
    if incoming
        .get(b"NeedAppearances")
        .is_ok_and(|value| matches!(value, Object::Boolean(true)))
    {
        target.set("NeedAppearances", true);
    }
    let target_id = document.try_add_object(target)?;
    document.catalog_mut()?.set("AcroForm", target_id);
    Ok(())
}

fn merge_names(
    document: &mut Document,
    source: &Dictionary,
    sequence: usize,
    warnings: &mut Vec<String>,
) -> Result<(), PdfError> {
    let Some(incoming) = dictionary_value(document, source, b"Names")? else {
        return Ok(());
    };
    let previous = dictionary_value(document, document.catalog()?, b"Names")?;
    let Some(mut previous) = previous else {
        document.catalog_mut()?.set("Names", incoming);
        return Ok(());
    };
    let mut budget = MAX_CATALOG_COPY;
    for (category, value) in incoming.iter() {
        let Ok(old) = previous.get(category) else {
            previous.set(category.clone(), value.clone());
            continue;
        };
        let existing = outline::name_tree(document, old)?;
        let added = outline::name_tree(document, value)?;
        if existing.len().saturating_add(added.len()) > 16_000 {
            return Err(PdfError::Limit);
        }
        let mut values: BTreeMap<Vec<u8>, Object> = BTreeMap::new();
        for (key, value) in existing {
            link_write::charge_inline(value, &mut budget, 0)?;
            values.insert(key.to_vec(), value.clone());
        }
        for (key, value) in added {
            link_write::charge_inline(value, &mut budget, 0)?;
            let mut name = key.to_vec();
            if values.contains_key(&name) {
                name = format!("source-{sequence}-").into_bytes();
                name.extend_from_slice(key);
                while values.contains_key(&name) {
                    name.push(b'_');
                }
                warnings.push("MERGE_DUPLICATE_NAME_RENAMED".into());
            }
            values.insert(name, value.clone());
        }
        let pairs = values
            .into_iter()
            .flat_map(|(key, value)| [Object::string_literal(key), value])
            .collect::<Vec<_>>();
        previous.set(category.clone(), dictionary! { "Names" => pairs });
    }
    document.catalog_mut()?.set("Names", previous);
    Ok(())
}

fn merge_catalog(
    document: &mut Document,
    incoming: &Dictionary,
    sequence: usize,
    warnings: &mut Vec<String>,
) -> Result<(), PdfError> {
    merge_outline(document, incoming)?;
    merge_forms(document, incoming, sequence, warnings)?;
    merge_names(document, incoming, sequence, warnings)?;
    for key in [
        b"Dests".as_slice(),
        b"OCProperties",
        b"StructTreeRoot",
        b"MarkInfo",
    ] {
        if let Ok(value) = incoming.get(key) {
            if !document.catalog()?.has(key) {
                document.catalog_mut()?.set(key, value.clone());
            } else if key != b"MarkInfo" {
                warnings.push(format!(
                    "MERGE_CATALOG_{}_REQUIRES_REVIEW",
                    String::from_utf8_lossy(key).to_uppercase()
                ));
            }
        }
    }
    Ok(())
}

/// Insert files at a position in the original page order. Existing native
/// page IDs and shared resources in the first source stay stable.
pub fn merge_pdf(
    base: &[u8],
    additions: &[&[u8]],
    index: usize,
    working_bytes: usize,
    output_bytes: usize,
) -> Result<PdfMergeResult, PdfError> {
    if additions.is_empty() || additions.len() > MAX_FILES {
        return Err(PdfError::Invalid("Invalid PDF merge source count"));
    }
    let input_bytes = additions.iter().try_fold(base.len(), |size, bytes| {
        size.checked_add(bytes.len()).ok_or(PdfError::Limit)
    })?;
    if input_bytes > working_bytes / 6 {
        return Err(PdfError::Limit);
    }
    let mut document = page_tree::load_pdf(base, working_bytes)?;
    if page_tree::has_signatures(&document) {
        return Err(PdfError::Signed);
    }
    let root = page_tree::page_root(&document)?;
    let mut pages = page_tree::source_pages(&document, root)?;
    if index > pages.len() {
        return Err(PdfError::Invalid("Invalid PDF insertion position"));
    }
    outline::materialize_local_targets(&mut document, &pages)?;
    flatten(&mut document, root, &pages)?;
    let mut label_budget = working_bytes / 8;
    let target_page_count = pages.len();
    let target_labels = page_labels::read_ranges(&document, target_page_count, &mut label_budget)?;
    let mut have_labels = !target_labels.is_empty();
    let mut label_numbers = Vec::new();
    page_labels::append_numbers(
        &mut label_numbers,
        &target_labels,
        0,
        (0..index).map(Some),
        &mut label_budget,
    )?;
    let mut insertion = index;
    let mut warnings = Vec::new();
    let mut object_budget = working_bytes / 2;
    for value in document.objects.values() {
        link_write::charge_inline(value, &mut object_budget, 0)?;
    }
    for (sequence, bytes) in additions.iter().enumerate() {
        let mut source =
            page_tree::load_pdf(bytes, working_bytes.min(object_budget.saturating_mul(2)))?;
        if page_tree::has_signatures(&source) {
            return Err(PdfError::Signed);
        }
        let source_root = page_tree::page_root(&source)?;
        let source_pages = page_tree::source_pages(&source, source_root)?;
        if pages.len().saturating_add(source_pages.len()) > MAX_PAGES {
            return Err(PdfError::Limit);
        }
        outline::materialize_local_targets(&mut source, &source_pages)?;
        flatten(&mut source, source_root, &source_pages)?;
        set_page_tree(&mut source, source_root, &source_pages)?;
        source.prune_objects();
        for value in source.objects.values() {
            link_write::charge_inline(value, &mut object_budget, 0)?;
        }
        let start = document.max_id.checked_add(1).ok_or(PdfError::Limit)?;
        start
            .checked_add(u32::try_from(source.objects.len()).map_err(|_| PdfError::Limit)?)
            .ok_or(PdfError::Limit)?;
        source.renumber_objects_with(start);
        let ids = page_tree::source_pages(&source, page_tree::page_root(&source)?)?;
        let labels = page_labels::read_ranges(&source, ids.len(), &mut label_budget)?;
        have_labels |= !labels.is_empty();
        page_labels::append_numbers(
            &mut label_numbers,
            &labels,
            insertion,
            (0..ids.len()).map(Some),
            &mut label_budget,
        )?;
        let catalog = source.catalog()?.clone();
        document.max_id = source.max_id;
        if source.version > document.version {
            document.version = source.version.clone();
        }
        document.objects.append(&mut source.objects);
        for &page in &ids {
            document.get_dictionary_mut(page)?.set("Parent", root);
        }
        pages.splice(insertion..insertion, ids.iter().copied());
        insertion += ids.len();
        merge_catalog(&mut document, &catalog, sequence + 2, &mut warnings)?;
    }
    set_page_tree(&mut document, root, &pages)?;
    if have_labels {
        page_labels::append_numbers(
            &mut label_numbers,
            &target_labels,
            insertion,
            (index..target_page_count).map(Some),
            &mut label_budget,
        )?;
        page_labels::write_numbers(&mut document, label_numbers)?;
    }
    document.prune_objects();
    warnings.sort_unstable();
    warnings.dedup();
    let bytes = page_tree::serialize(&mut document, output_bytes.min(working_bytes / 6))?;
    Ok(PdfMergeResult { bytes, warnings })
}
