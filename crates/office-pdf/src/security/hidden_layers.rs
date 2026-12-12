//! Remove default-off optional content in a fresh copy. Keep default-on groups
//! editable. Reject ambiguous visibility and references outside the page scope.

use std::collections::{BTreeMap, BTreeSet};

use lopdf::content::Content;
use lopdf::{Dictionary, Document, Object, ObjectId, Stream, dictionary};

use super::redaction;
use crate::document::page_tree::{self, PdfError};
use crate::navigation::link_write;

const MAX_GROUPS: usize = 4096;
const MAX_DEPTH: usize = 128;
const MAX_OPERATIONS: usize = 32768;
const MAX_PAGE_BYTES: usize = 512 * 1024;

struct Layers {
    hidden: BTreeSet<ObjectId>,
    visible: Vec<ObjectId>,
}

impl Layers {
    fn read(document: &Document, properties: &Dictionary) -> Result<Self, PdfError> {
        let config = properties.get_deref(b"D", document)?.as_dict()?;
        if properties.has(b"Configs") || config.has(b"AS") || config.has(b"Intent")
            || config.has(b"RBGroups") || config.has(b"Locked")
        {
            return Err(PdfError::Invalid("Unsupported PDF layer configuration"));
        }
        let default_on = if config.has(b"BaseState") {
            match config.get_deref(b"BaseState", document)?.as_name()? {
                b"ON" => true,
                b"OFF" => false,
                _ => return Err(PdfError::Invalid("Indeterminate PDF layer state")),
            }
        } else {
            true
        };
        let groups = properties.get_deref(b"OCGs", document)?.as_array()?;
        if groups.len() > MAX_GROUPS {
            return Err(PdfError::Limit);
        }
        let mut states = BTreeMap::new();
        for group in groups {
            let id = group.as_reference()?;
            let dict = document.get_dictionary(id)?;
            if !dict.has_type(b"OCG") || dict.has(b"Usage") || dict.has(b"Intent")
                || states.insert(id, default_on).is_some()
            {
                return Err(PdfError::Invalid("Unsupported PDF layer group"));
            }
        }
        let mut overrides = BTreeSet::new();
        for (key, on) in [(b"OFF".as_slice(), false), (b"ON".as_slice(), true)] {
            if !config.has(key) {
                continue;
            }
            for value in config.get_deref(key, document)?.as_array()? {
                let id = value.as_reference()?;
                if !overrides.insert(id) {
                    return Err(PdfError::Invalid("Conflicting PDF layer state"));
                }
                *states.get_mut(&id).ok_or(PdfError::Invalid("Unknown PDF layer"))? = on;
            }
        }
        let mut hidden = BTreeSet::new();
        let mut visible = Vec::new();
        for group in groups {
            let id = group.as_reference()?;
            if states[&id] {
                visible.push(id);
            } else {
                hidden.insert(id);
            }
        }
        Ok(Self { hidden, visible })
    }

    fn install(&self, document: &mut Document) -> Result<(), PdfError> {
        let catalog = document.catalog_mut()?;
        catalog.remove(b"OCProperties");
        if !self.visible.is_empty() {
            let groups = self.visible.iter().copied().map(Object::Reference).collect::<Vec<_>>();
            catalog.set("OCProperties", dictionary! {
                "OCGs" => groups.clone(), "D" => dictionary! { "BaseState" => "ON", "Order" => groups },
            });
        }
        Ok(())
    }
}

fn copy_dictionary(
    dictionary: &Dictionary,
    remaining: &mut usize,
) -> Result<Dictionary, PdfError> {
    let mut copy = Dictionary::new();
    for (key, value) in dictionary.iter() {
        *remaining = remaining.checked_sub(key.len()).ok_or(PdfError::Limit)?;
        link_write::charge_inline(value, remaining, 0)?;
        copy.set(key.clone(), value.clone());
    }
    Ok(copy)
}

struct Budget {
    copy: usize,
    output: usize,
    page: usize,
    retired: BTreeSet<ObjectId>,
}

/// Remove a page's named /OC sections. A hidden Do must also lose its resource
/// binding. A surviving reference to that stream invalidates the entire copy.
fn rewrite_page(
    document: &mut Document,
    id: ObjectId,
    layers: &Layers,
    budget: &mut Budget,
) -> Result<(), PdfError> {
    let page = document.get_dictionary(id)?;
    let Some(source) = page_tree::inherited(document, id, b"Resources")? else {
        return Ok(());
    };
    let resources = document.dereference(source)?.1.as_dict()?;
    let mut names = BTreeSet::new();
    let mut hidden_objects = BTreeSet::new();
    if resources.has(b"Properties") {
        for (name, value) in resources.get_deref(b"Properties", document)?.as_dict()?.iter() {
            if let Ok(reference) = value.as_reference() {
                if layers.hidden.contains(&reference) {
                    names.insert(name.clone());
                }
            }
        }
    }
    if resources.has(b"XObject") {
        for (name, value) in resources.get_deref(b"XObject", document)?.as_dict()?.iter() {
            let stream = document.dereference(value)?.1.as_stream()?;
            if stream.dict.has(b"OC") {
                let group = stream.dict.get(b"OC")?.as_reference()?;
                if layers.hidden.contains(&group) {
                    hidden_objects.insert(name.clone());
                }
            }
        }
    }
    if names.is_empty() && hidden_objects.is_empty() {
        return Ok(());
    }
    if page.has(b"StructParents") || page.has(b"PresSteps") || page.has(b"Alternates") {
        return Err(PdfError::Invalid("Cannot verify alternate PDF layer content"));
    }
    let mut data = Vec::new();
    for stream in redaction::content_streams(document, page, &mut budget.retired)? {
        let body = document.get_object(stream)?.as_stream()?;
        let decoded = redaction::decode_content(body, budget.page.saturating_sub(data.len()))?;
        if data.len().saturating_add(decoded.len()) >= budget.page {
            return Err(PdfError::Limit);
        }
        data.extend_from_slice(&decoded);
        data.push(b'\n');
    }
    let content = Content::decode_strict(&data)?;
    if content.operations.len() > MAX_OPERATIONS {
        return Err(PdfError::Limit);
    }
    let mut stack = Vec::new();
    let mut kept = Vec::new();
    let mut kept_objects = BTreeSet::new();
    let mut removed_invocations = BTreeSet::new();
    let mut hidden = false;
    let mut hidden_depth = 0usize;
    let mut graphics_depth = 0usize;
    let mut in_text = false;
    for operation in content.operations {
        let mut omit = hidden;
        match operation.operator.as_str() {
            "BDC" | "BMC" => {
                if stack.len() >= MAX_DEPTH {
                    return Err(PdfError::Limit);
                }
                stack.push((hidden, graphics_depth, in_text));
                if let [Object::Name(tag), property] = operation.operands.as_slice()
                    && tag == b"OC"
                {
                    hidden |= names.contains(property.as_name()?);
                }
                if hidden && !omit {
                    if in_text {
                        return Err(PdfError::Invalid("PDF layer section splits a text object"));
                    }
                    hidden_depth = graphics_depth;
                }
                omit = hidden;
            }
            "EMC" => {
                let (outer, depth, text) = stack.pop()
                    .ok_or(PdfError::Invalid("Unbalanced PDF layer section"))?;
                if hidden != outer && (depth != graphics_depth || text != in_text) {
                    return Err(PdfError::Invalid("PDF layer crosses graphics or text state"));
                }
                hidden = outer;
            }
            "q" => graphics_depth += 1,
            "Q" => {
                if hidden && graphics_depth <= hidden_depth {
                    return Err(PdfError::Invalid("PDF layer restores an outer graphics state"));
                }
                graphics_depth = graphics_depth.checked_sub(1)
                    .ok_or(PdfError::Invalid("Unbalanced PDF layer graphics state"))?;
            }
            "BT" if !in_text => in_text = true,
            "ET" if in_text => in_text = false,
            "BT" | "ET" => return Err(PdfError::Invalid("Unbalanced PDF layer text")),
            "Do" => {
                let [name] = operation.operands.as_slice() else {
                    return Err(PdfError::Invalid("Invalid PDF layer object invocation"));
                };
                let name = name.as_name()?;
                if hidden || hidden_objects.contains(name) {
                    removed_invocations.insert(name.to_vec());
                    omit = true;
                } else {
                    kept_objects.insert(name.to_vec());
                }
            }
            "BI" | "ID" | "EI" | "DP" => {
                return Err(PdfError::Invalid("Unsupported PDF layer inline content"));
            }
            _ => (),
        }
        if !omit {
            kept.push(operation);
        }
    }
    if !stack.is_empty() || graphics_depth != 0 || in_text {
        return Err(PdfError::Invalid("Unbalanced PDF layer content"));
    }
    hidden_objects.extend(removed_invocations);
    if !kept_objects.is_disjoint(&hidden_objects) {
        return Err(PdfError::Invalid("Shared PDF layer artwork"));
    }
    let mut updated = copy_dictionary(resources, &mut budget.copy)?;
    for (key, removed) in [(b"Properties".as_slice(), names), (b"XObject".as_slice(), hidden_objects)] {
        if removed.is_empty() {
            continue;
        }
        let original = resources.get_deref(key, document)?.as_dict()?;
        let mut entries = copy_dictionary(original, &mut budget.copy)?;
        for name in removed {
            let removed = entries.remove(&name).ok_or(PdfError::Invalid("Missing layer binding"))?;
            budget.retired.insert(removed.as_reference()?);
        }
        if entries.is_empty() {
            updated.remove(key);
        } else {
            updated.set(key.to_vec(), entries);
        }
    }
    if let Ok(thumbnail) = page.get(b"Thumb") {
        budget.retired.insert(thumbnail.as_reference()?);
    }
    let encoded = Content { operations: kept }.encode()?;
    budget.output = budget.output.checked_sub(encoded.len()).ok_or(PdfError::Limit)?;
    let stream = document.try_add_object(Stream::new(Dictionary::new(), encoded))?;
    let page = document.get_dictionary_mut(id)?;
    page.set("Resources", updated);
    page.set("Contents", stream);
    page.remove(b"Thumb");
    Ok(())
}

/// Once every child using an inherited resource dictionary has its own copy,
/// the page-tree binding can retain the original hidden objects unnecessarily.
/// Keep an ancestor whenever any leaf still depends on its resources.
fn release_unused_ancestors(document: &mut Document, pages: &[ObjectId]) -> Result<(), PdfError> {
    let mut ancestors = BTreeSet::new();
    let mut required = BTreeSet::new();
    for &page in pages {
        let mut id = page;
        let mut needs_resources = true;
        for _ in 0..MAX_DEPTH {
            let dictionary = document.get_dictionary(id)?;
            if dictionary.has(b"Resources")
                && !matches!(dictionary.get_deref(b"Resources", document)?, Object::Null)
            {
                if id != page {
                    ancestors.insert(id);
                    if needs_resources {
                        required.insert(id);
                    }
                }
                needs_resources = false;
            }
            let Ok(parent) = dictionary.get(b"Parent") else { break };
            id = parent.as_reference()?;
        }
    }
    for id in ancestors.difference(&required) {
        document.get_dictionary_mut(*id)?.remove(b"Resources");
    }
    Ok(())
}

pub(super) fn remove(
    document: &mut Document,
    working_bytes: usize,
    output_limit: usize,
) -> Result<(), PdfError> {
    let catalog = document.catalog()?;
    if !catalog.has(b"OCProperties") {
        return Ok(());
    }
    let layers = Layers::read(document, catalog.get_deref(b"OCProperties", document)?.as_dict()?)?;
    if layers.hidden.is_empty() {
        return Ok(());
    }
    if catalog.has(b"StructTreeRoot") || catalog.has(b"NeedsRendering") {
        return Err(PdfError::Invalid("Cannot verify alternate PDF layer data"));
    }
    let mut budget = Budget {
        copy: working_bytes / 32,
        output: output_limit,
        page: MAX_PAGE_BYTES.min(working_bytes / 256),
        retired: layers.hidden.clone(),
    };
    let pages = page_tree::source_pages(document, page_tree::page_root(document)?)?;
    for &id in &pages {
        rewrite_page(document, id, &layers, &mut budget)?;
    }
    release_unused_ancestors(document, &pages)?;
    layers.install(document)?;
    document.prune_objects();
    if budget.retired.iter().any(|id| document.objects.contains_key(id)) {
        return Err(PdfError::Invalid("Hidden PDF layer content is still referenced"));
    }
    Ok(())
}
