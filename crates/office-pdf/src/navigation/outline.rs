//! Read the original page targets and hierarchy for the PDF navigation panel.
use std::collections::{BTreeMap, BTreeSet};

use lopdf::{self, Dictionary, Document, Object, ObjectId};
use serde::Serialize;

use crate::document::page_tree::{self, PdfError};
use crate::navigation::destination::{self, PdfDestination};
use crate::navigation::link_write;
use crate::navigation::outline_edit::{self, PdfOutlineEdit};

const MAX_TREE_DEPTH: usize = 64;
const MAX_OUTLINE_ITEMS: usize = 4_000;
const MAX_NAME_NODES: usize = 4_000;
const MAX_NAMES: usize = 16_000;
const MAX_NAME_BYTES: usize = 4_096;
const MAX_TITLE_BYTES: usize = 16_384;
const MAX_TOTAL_TITLE_BYTES: usize = 2 * 1024 * 1024;
const MAX_DESTINATION_COPY_BYTES: usize = 8 * 1024 * 1024;
const MAX_INLINE_DESTINATION_DEPTH: usize = 100;

/// One bookmark in document order. A missing source index leaves its title
/// available for navigation through the hierarchy.
#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct PdfOutlineItem {
    pub id: String,
    pub parent_id: Option<String>,
    pub title: String,
    pub source_index: Option<usize>,
    pub expanded: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub destination: Option<PdfDestination>,
}

fn dictionary<'doc>(
    document: &'doc Document,
    parent: &'doc Dictionary,
    key: &[u8],
) -> Option<&'doc Dictionary> {
    parent.get_deref(key, document).ok()?.as_dict().ok()
}

pub(crate) fn name_tree<'doc>(
    document: &'doc Document,
    root: &'doc Object,
) -> Result<BTreeMap<&'doc [u8], &'doc Object>, PdfError> {
    let mut values = BTreeMap::new();
    let mut visited = BTreeSet::new();
    let mut pending = vec![(root, 0)];
    let mut inspected = 0;
    let mut names_read = 0;
    while let Some((node, depth)) = pending.pop() {
        inspected += 1;
        let Ok((id, Object::Dictionary(node))) = document.dereference(node) else {
            continue;
        };
        if id.is_some_and(|id| !visited.insert(id)) {
            continue;
        }
        if depth >= MAX_TREE_DEPTH {
            return Err(PdfError::Limit);
        }
        if let Ok(Object::Array(names)) = node.get_deref(b"Names", document) {
            names_read += names.len().div_ceil(2);
            if names_read > MAX_NAMES {
                return Err(PdfError::Limit);
            }
            for [key, value] in names.as_chunks::<2>().0 {
                if let Ok(key) = document.dereference(key).and_then(|(_, key)| key.as_str())
                    && key.len() <= MAX_NAME_BYTES
                {
                    values.entry(key).or_insert(value);
                }
            }
        }
        if let Ok(Object::Array(children)) = node.get_deref(b"Kids", document) {
            if children.len() > MAX_NAME_NODES.saturating_sub(inspected + pending.len()) {
                return Err(PdfError::Limit);
            }
            pending.extend(children.iter().rev().map(|child| (child, depth + 1)));
        }
    }
    Ok(values)
}

/// Replace file-local named and numeric GoTo targets with explicit page
/// references before a second page tree is merged into this document.
pub(crate) fn materialize_local_targets(
    document: &mut Document,
    pages: &[ObjectId],
) -> Result<(), PdfError> {
    rewrite_local_targets(document, pages, None)
}

/// Retain registrations for named destinations while stabilizing the original
/// page references across page insertion, reordering, and extraction.
pub(crate) fn preserve_local_targets(
    document: &mut Document,
    pages: &[ObjectId],
    retained: &BTreeSet<ObjectId>,
) -> Result<(), PdfError> {
    clear_outline_targets(document, pages, retained)?;
    rewrite_local_targets(document, pages, Some(retained))
}

fn replace_destination(
    array: &Object,
    page: ObjectId,
    retained: Option<&BTreeSet<ObjectId>>,
    budget: &mut usize,
) -> Result<Object, PdfError> {
    if retained.is_some_and(|ids| !ids.contains(&page)) {
        // Keep an invalid explicit destination so a shadowed action is not activated.
        return Ok(Object::Array(Vec::new()));
    }
    link_write::charge_inline(array, budget, 0)?;
    let mut target = array.as_array()?.clone();
    target[0] = Object::Reference(page);
    Ok(Object::Array(target))
}

fn rewrite_named_value(
    destinations: &Destinations<'_>,
    value: &Object,
    pages: &[ObjectId],
    retained: Option<&BTreeSet<ObjectId>>,
    budget: &mut usize,
) -> Result<Option<Object>, PdfError> {
    let Some(declaration) = destinations
        .document
        .dereference(value)
        .ok()
        .map(|(_, value)| value)
    else {
        return Ok(None);
    };
    let wrapper = declaration.as_dict().ok();
    let array = match wrapper {
        Some(dictionary) => match dictionary.get_deref(b"D", destinations.document) {
            Ok(array) => array,
            Err(_) => return Ok(None),
        },
        None => declaration,
    };
    let Some(index) = destinations.destination_index(array) else {
        return Ok(None);
    };
    let page = pages[index];
    if !(retained.is_some_and(|ids| !ids.contains(&page)) || numeric_destination(array)) {
        return Ok(None);
    }
    let target = replace_destination(array, page, retained, budget)?;
    if let Some(dictionary) = wrapper {
        link_write::charge_inline(declaration, budget, 0)?;
        let mut replacement = dictionary.clone();
        replacement.set("D", target);
        return Ok(Some(Object::Dictionary(replacement)));
    }
    Ok(Some(target))
}

fn numeric_destination(value: &Object) -> bool {
    value
        .as_array()
        .is_ok_and(|array| matches!(array.first(), Some(Object::Integer(_))))
}

fn rewrite_local_targets(
    document: &mut Document,
    pages: &[ObjectId],
    retained: Option<&BTreeSet<ObjectId>>,
) -> Result<(), PdfError> {
    let destinations = Destinations::new(document, document.catalog()?, pages)?;
    let mut budget = MAX_DESTINATION_COPY_BYTES;
    let mut names = BTreeMap::new();
    let mut strings = BTreeMap::new();
    if retained.is_none() {
        let mut keys = BTreeSet::new();
        if let Some(legacy) = destinations.legacy {
            keys.extend(legacy.iter().map(|(key, _)| key.as_slice()));
        }
        keys.extend(destinations.names.keys().copied());
        for key in keys {
            for (form, table) in [
                (Object::Name(key.to_vec()), &mut names),
                (Object::string_literal(key.to_vec()), &mut strings),
            ] {
                if let Some(array) = destinations.named(&form)
                    && let Some(index) = destinations.destination_index(array)
                {
                    budget = budget.checked_sub(key.len()).ok_or(PdfError::Limit)?;
                    table.insert(
                        key.to_vec(),
                        replace_destination(array, pages[index], None, &mut budget)?,
                    );
                }
            }
        }
    }
    let mut references = BTreeMap::new();
    let mut go_to_names = BTreeSet::new();
    let mut fit_names = BTreeSet::new();
    let omitted: BTreeSet<_> = pages
        .iter()
        .copied()
        .filter(|page| retained.is_some_and(|ids| !ids.contains(page)))
        .collect();
    for (&id, value) in &document.objects {
        if let Ok(name) = value.as_name() {
            if name == b"GoTo" {
                go_to_names.insert(id);
            } else if fit_mode(name) {
                fit_names.insert(id);
            }
        }
        if matches!(value, Object::Array(_))
            && let Some(index) = destinations.destination_index(value)
            && (numeric_destination(value) || omitted.contains(&pages[index]))
        {
            references.insert(
                id,
                replace_destination(value, pages[index], retained, &mut budget)?,
            );
        }
    }

    let mut legacy_replacements = BTreeMap::new();
    if let Some(legacy) = destinations.legacy {
        for (key, value) in legacy.iter() {
            if let Some(replacement) =
                rewrite_named_value(&destinations, value, pages, retained, &mut budget)?
            {
                budget = budget.checked_sub(key.len()).ok_or(PdfError::Limit)?;
                legacy_replacements.insert(key.clone(), replacement);
            }
        }
    }
    let legacy = if legacy_replacements.is_empty() {
        None
    } else {
        let legacy = document.catalog()?.get_deref(b"Dests", document)?;
        link_write::charge_inline(legacy, &mut budget, 0)?;
        let mut copy = legacy.as_dict()?.clone();
        for (key, value) in legacy_replacements {
            copy.set(key, value);
        }
        Some(copy)
    };

    let mut tree_replacements = BTreeMap::new();
    for (&key, &value) in &destinations.names {
        if let Some(replacement) =
            rewrite_named_value(&destinations, value, pages, retained, &mut budget)?
        {
            tree_replacements.insert(key, replacement);
        }
    }
    let tree = if tree_replacements.is_empty() {
        None
    } else {
        let names = document.catalog()?.get_deref(b"Names", document)?;
        link_write::charge_inline(names, &mut budget, 0)?;
        let mut copy = names.as_dict()?.clone();
        let mut pairs = Vec::with_capacity(destinations.names.len() * 2);
        for (&key, &original) in &destinations.names {
            budget = budget.checked_sub(key.len()).ok_or(PdfError::Limit)?;
            let value = if let Some(replacement) = tree_replacements.remove(key) {
                replacement
            } else {
                link_write::charge_inline(original, &mut budget, 0)?;
                original.clone()
            };
            pairs.push(Object::string_literal(key.to_vec()));
            pairs.push(value);
        }
        copy.set("Dests", lopdf::dictionary! { "Names" => pairs });
        Some(copy)
    };
    struct Replacements<'a> {
        pages: &'a [ObjectId],
        omitted: &'a BTreeSet<ObjectId>,
        names: &'a BTreeMap<Vec<u8>, Object>,
        strings: &'a BTreeMap<Vec<u8>, Object>,
        references: &'a BTreeMap<ObjectId, Object>,
        go_to_names: &'a BTreeSet<ObjectId>,
        fit_names: &'a BTreeSet<ObjectId>,
    }
    fn normalize(
        value: &mut Object,
        edits: &Replacements<'_>,
        budget: &mut usize,
        depth: usize,
    ) -> Result<(), PdfError> {
        if depth >= MAX_INLINE_DESTINATION_DEPTH {
            return Err(PdfError::Limit);
        }
        let mut convert = |target: &mut Object| -> Result<(), PdfError> {
            let resolved = match target {
                Object::Name(key) => edits.names.get(key),
                Object::String(key, _) => edits.strings.get(key),
                Object::Reference(id) => edits.references.get(id),
                Object::Array(items) => {
                    let page = match items.first() {
                        Some(Object::Integer(index)) => usize::try_from(*index)
                            .ok()
                            .and_then(|index| edits.pages.get(index))
                            .copied(),
                        Some(Object::Reference(page)) if edits.omitted.contains(page) => {
                            Some(*page)
                        }
                        _ => None,
                    };
                    let fit = match items.get(1) {
                        Some(Object::Name(mode)) => fit_mode(mode),
                        Some(Object::Reference(id)) => edits.fit_names.contains(id),
                        _ => false,
                    };
                    if fit && let Some(page) = page {
                        if edits.omitted.contains(&page) {
                            items.clear();
                        } else {
                            items[0] = Object::Reference(page);
                        }
                    }
                    return Ok(());
                }
                _ => None,
            };
            if let Some(target_value) = resolved {
                link_write::charge_inline(target_value, budget, 0)?;
                *target = target_value.clone();
            }
            Ok(())
        };
        let dictionary = match value {
            Object::Dictionary(dictionary) => dictionary,
            Object::Stream(stream) => &mut stream.dict,
            Object::Array(items) => {
                for item in items {
                    normalize(item, edits, budget, depth + 1)?;
                }
                return Ok(());
            }
            _ => return Ok(()),
        };
        if let Ok(target) = dictionary.get_mut(b"Dest") {
            convert(target)?;
        }
        if let Ok(target) = dictionary.get_mut(b"OpenAction") {
            convert(target)?;
        }
        let go_to = match dictionary.get(b"S") {
            Ok(Object::Name(name)) => name == b"GoTo",
            Ok(Object::Reference(id)) => edits.go_to_names.contains(id),
            _ => false,
        };
        if go_to && let Ok(target) = dictionary.get_mut(b"D") {
            convert(target)?;
        }
        for (_, value) in dictionary.iter_mut() {
            normalize(value, edits, budget, depth + 1)?;
        }
        Ok(())
    }
    let catalog = document.catalog_mut()?;
    if let Some(legacy) = legacy {
        catalog.set("Dests", legacy);
    }
    if let Some(tree) = tree {
        catalog.set("Names", tree);
    }
    let edits = Replacements {
        pages,
        omitted: &omitted,
        names: &names,
        strings: &strings,
        references: &references,
        go_to_names: &go_to_names,
        fit_names: &fit_names,
    };
    for object in document.objects.values_mut() {
        normalize(object, &edits, &mut budget, 0)?;
    }
    Ok(())
}

pub(crate) struct Destinations<'doc> {
    document: &'doc Document,
    pages: BTreeMap<ObjectId, usize>,
    legacy: Option<&'doc Dictionary>,
    names: BTreeMap<&'doc [u8], &'doc Object>,
}

impl<'doc> Destinations<'doc> {
    pub(crate) fn new(
        document: &'doc Document,
        catalog: &'doc Dictionary,
        pages: &[ObjectId],
    ) -> Result<Self, PdfError> {
        let named_root =
            dictionary(document, catalog, b"Names").and_then(|names| names.get(b"Dests").ok());
        let names = named_root
            .map(|root| name_tree(document, root))
            .transpose()?
            .unwrap_or_default();
        let pages = pages
            .iter()
            .enumerate()
            .map(|(index, &id)| (id, index))
            .collect();
        Ok(Self {
            document,
            pages,
            legacy: dictionary(document, catalog, b"Dests"),
            names,
        })
    }

    fn named(&self, name: &Object) -> Option<&'doc Object> {
        let key = match name {
            Object::Name(key) | Object::String(key, _) => key.as_slice(),
            _ => return None,
        };
        if key.len() > MAX_NAME_BYTES {
            return None;
        }
        let legacy = || self.legacy?.get(key).ok();
        let tree = || self.names.get(key).copied();
        let value = if matches!(name, Object::String(_, _)) {
            tree().or_else(legacy)
        } else {
            legacy().or_else(tree)
        }?;
        let (_, value) = self.document.dereference(value).ok()?;
        match value {
            Object::Dictionary(destination) => destination.get_deref(b"D", self.document).ok(),
            _ => Some(value),
        }
    }

    // Outline.cc gives /Dest precedence over /A. Accept only local GoTo.
    fn declaration<'source>(
        &'source self,
        bookmark: &'source Dictionary,
    ) -> Option<(&'static [u8], &'source Object)> {
        let document = self.document;
        let (key, destination): (&[u8], _) = match bookmark.get_deref(b"Dest", document) {
            Ok(value) if !matches!(value, Object::Null) => (b"Dest", value),
            _ => {
                let action = dictionary(document, bookmark, b"A")?;
                if action.get_deref(b"S", document).ok()?.as_name().ok()? != b"GoTo" {
                    return None;
                }
                (b"A", action.get_deref(b"D", document).ok()?)
            }
        };
        Some((key, destination))
    }

    fn target(&self, bookmark: &Dictionary) -> Option<(&'static [u8], usize)> {
        let (key, destination) = self.declaration(bookmark)?;
        Some((key, self.destination_index(destination)?))
    }

    pub(crate) fn view(&self, bookmark: &Dictionary, pages: &[ObjectId]) -> Option<PdfDestination> {
        let (_, value) = self.declaration(bookmark)?;
        let value = match value {
            Object::Name(_) | Object::String(_, _) => self.named(value)?,
            value => value,
        };
        let page = *pages.get(self.destination_index(value)?)?;
        destination::read(self.document, page, value.as_array().ok()?)
    }

    pub(crate) fn index(&self, bookmark: &Dictionary) -> Option<usize> {
        self.target(bookmark).map(|(_, index)| index)
    }

    fn destination_index(&self, destination: &Object) -> Option<usize> {
        let destination = match destination {
            Object::Name(_) | Object::String(_, _) => self.named(destination)?,
            value => value,
        };
        let [page, mode, ..] = destination.as_array().ok()?.as_slice() else {
            return None;
        };
        let mode = self.document.dereference(mode).ok()?.1.as_name().ok()?;
        if !fit_mode(mode) {
            return None;
        }
        match page {
            Object::Reference(id) => self.pages.get(id).copied(),
            // The fixed viewer also accepts zero-based numeric page targets.
            Object::Integer(index) => usize::try_from(*index)
                .ok()
                .filter(|index| *index < self.pages.len()),
            _ => None,
        }
    }
}

fn fit_mode(mode: &[u8]) -> bool {
    matches!(
        mode,
        b"XYZ" | b"Fit" | b"FitH" | b"FitV" | b"FitR" | b"FitB" | b"FitBH" | b"FitBV"
    )
}

#[derive(Clone, Copy)]
enum OutlineEdge {
    Outlines,
    First,
    Next,
}

impl OutlineEdge {
    fn key(self) -> &'static [u8] {
        match self {
            Self::Outlines => b"Outlines",
            Self::First => b"First",
            Self::Next => b"Next",
        }
    }
}

/// A path through direct dictionaries below an indirect PDF object.
#[derive(Clone)]
struct OutlineLocation {
    object: ObjectId,
    edges: Vec<OutlineEdge>,
}

impl OutlineLocation {
    fn new(object: ObjectId) -> Self {
        Self {
            object,
            edges: Vec::new(),
        }
    }

    fn child(&self, edge: OutlineEdge) -> Self {
        let mut location = self.clone();
        location.edges.push(edge);
        location
    }

    fn dictionary_mut<'doc>(
        &self,
        document: &'doc mut Document,
    ) -> Result<&'doc mut Dictionary, PdfError> {
        let mut node = document.get_dictionary_mut(self.object)?;
        for edge in &self.edges {
            node = node.get_mut(edge.key())?.as_dict_mut()?;
        }
        Ok(node)
    }
}

struct OutlineNode<'doc> {
    dictionary: &'doc Dictionary,
    location: OutlineLocation,
    parent: Option<usize>,
}

struct OutlineStart<'doc> {
    first: &'doc Object,
    location: OutlineLocation,
}

fn outline_root<'doc>(
    document: &'doc Document,
    catalog: &'doc Dictionary,
) -> Result<Option<OutlineStart<'doc>>, PdfError> {
    let Some((id, Object::Dictionary(root))) = catalog
        .get(b"Outlines")
        .ok()
        .and_then(|root| document.dereference(root).ok())
    else {
        return Ok(None);
    };
    let Ok(first) = root.get(b"First") else {
        return Ok(None);
    };
    let location = match id {
        Some(id) => OutlineLocation::new(id),
        None => OutlineLocation::new(document.trailer.get(b"Root")?.as_reference()?)
            .child(OutlineEdge::Outlines),
    };
    Ok(Some(OutlineStart {
        first,
        location: location.child(OutlineEdge::First),
    }))
}

fn walk_outline<'doc>(
    document: &'doc Document,
    root: OutlineStart<'doc>,
    mut visit: impl FnMut(&OutlineNode<'doc>) -> Result<(), PdfError>,
) -> Result<(), PdfError> {
    let mut visited = BTreeSet::new();
    let mut pending = vec![(root.first, root.location, None, 0)];
    let mut index = 0;
    while let Some((target, location, parent, depth)) = pending.pop() {
        let Ok((id, Object::Dictionary(dictionary))) = document.dereference(target) else {
            continue;
        };
        if id.is_some_and(|id| !visited.insert(id)) {
            continue;
        }
        if depth >= MAX_TREE_DEPTH || index >= MAX_OUTLINE_ITEMS {
            return Err(PdfError::Limit);
        }
        let location = match id {
            Some(id) => OutlineLocation::new(id),
            None => location,
        };
        let node = OutlineNode {
            dictionary,
            location,
            parent,
        };
        visit(&node)?;
        if let Ok(sibling) = dictionary.get(b"Next") {
            pending.push((
                sibling,
                node.location.child(OutlineEdge::Next),
                parent,
                depth,
            ));
        }
        if let Ok(child) = dictionary.get(b"First") {
            pending.push((
                child,
                node.location.child(OutlineEdge::First),
                Some(index),
                depth + 1,
            ));
        }
        index += 1;
    }
    Ok(())
}

fn title(document: &Document, node: &Dictionary) -> Result<String, PdfError> {
    let Some(value) = node.get_deref(b"Title", document).ok() else {
        return Ok(String::new());
    };
    if value
        .as_str()
        .is_ok_and(|bytes| bytes.len() > MAX_TITLE_BYTES)
    {
        return Err(PdfError::Limit);
    }
    Ok(lopdf::decode_text_string(value).unwrap_or_default())
}

/// Preorder follows ONLYOFFICE core PdfFile/PdfReader.cpp `GetStructure`
/// (17bd0351) and the levels consumed by web-apps Navigation.js (f79972a4).
pub(crate) fn read_outline(
    document: &Document,
    pages: &[ObjectId],
) -> Result<Vec<PdfOutlineItem>, PdfError> {
    let catalog = document.catalog()?;
    let Some(root) = outline_root(document, catalog)? else {
        return Ok(Vec::new());
    };
    let destinations = Destinations::new(document, catalog, pages)?;
    let mut output: Vec<PdfOutlineItem> = Vec::new();
    let mut title_bytes = 0;
    let mut authored_ids = BTreeSet::new();
    walk_outline(document, root, |node| {
        let title = title(document, node.dictionary)?;
        title_bytes += title.len();
        if title_bytes > MAX_TOTAL_TITLE_BYTES {
            return Err(PdfError::Limit);
        }
        let parent_id = node.parent.map(|parent| output[parent].id.clone());
        let id = outline_edit::read_authored_outline_id(document, node.dictionary)
            .filter(|id| authored_ids.insert(id.clone()))
            .unwrap_or_else(|| {
                if node.location.edges.is_empty() {
                    let (number, generation) = node.location.object;
                    format!("outline-{number}-{generation}")
                } else {
                    let index = output.len();
                    format!("outline-direct-{index}")
                }
            });
        output.push(PdfOutlineItem {
            id,
            parent_id,
            title,
            source_index: destinations.index(node.dictionary),
            destination: destinations.view(node.dictionary, pages),
            expanded: node
                .dictionary
                .get_deref(b"Count", document)
                .is_ok_and(|count| matches!(count, Object::Integer(count) if *count > 0)),
        });
        Ok(())
    })?;
    Ok(output)
}

/// Apply native outline changes in the current page order and publish a
/// complete PDF only after all hierarchy and destination checks pass.
pub fn edit_pdf_outline(
    bytes: &[u8],
    edits: &[PdfOutlineEdit],
    working_bytes: usize,
    output_bytes: usize,
) -> Result<Vec<u8>, PdfError> {
    let limit = output_bytes.min(working_bytes / 6);
    if edits.is_empty() {
        if bytes.len() > limit {
            return Err(PdfError::Limit);
        }
        return Ok(bytes.to_vec());
    }
    let mut document = page_tree::load_pdf(bytes, working_bytes)?;
    if page_tree::has_signatures(&document) {
        return Err(PdfError::Signed);
    }
    let pages = page_tree::source_pages(&document, page_tree::page_root(&document)?)?;
    outline_edit::write_outline_edits(&mut document, &pages, edits)?;
    document.prune_objects();
    page_tree::serialize(&mut document, limit)
}

/// Clear local bookmark targets that reference an omitted source page.
pub(crate) fn clear_outline_targets(
    document: &mut Document,
    original_pages: &[ObjectId],
    retained: &BTreeSet<ObjectId>,
) -> Result<(), PdfError> {
    if original_pages.iter().all(|page| retained.contains(page)) {
        return Ok(());
    }
    let mut removals = Vec::new();
    let catalog = document.catalog()?;
    let Some(root) = outline_root(document, catalog)? else {
        return Ok(());
    };
    let destinations = Destinations::new(document, catalog, original_pages)?;
    walk_outline(document, root, |node| {
        let Some((key, index)) = destinations.target(node.dictionary) else {
            return Ok(());
        };
        if retained.contains(&original_pages[index]) {
            return Ok(());
        }
        // In malformed files with both entries, the destination shadows the
        // action. Preserve this so that deletion cannot activate another action.
        if key == b"Dest" && dictionary(document, node.dictionary, b"A").is_some() {
            return Ok(());
        }
        removals.push((node.location.clone(), key));
        Ok(())
    })?;
    for (location, key) in removals {
        location.dictionary_mut(document)?.remove(key);
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use std::collections::BTreeSet;

    use lopdf::{self, Dictionary, Document, Object, ObjectId, dictionary};

    use super::{PdfOutlineItem, clear_outline_targets, read_outline};
    use crate::document::page_tree::PdfError;
    use crate::navigation::destination::PdfDestination;

    fn fit(page: impl Into<Object>) -> Object {
        Object::Array(vec![page.into(), Object::Name(b"Fit".to_vec())])
    }

    fn catalog(document: &mut Document, mut catalog: Dictionary, first: ObjectId) {
        let root = document.add_object(dictionary! { "Type" => "Outlines", "First" => first });
        catalog.set(b"Outlines", root);
        catalog.set(b"Type", "Catalog");
        let root = document.add_object(catalog);
        document.trailer.set(b"Root", root);
    }

    #[test]
    fn preorder_retains_collapsed_parents_titles_and_supported_local_destinations() {
        let mut document = Document::new();
        let first_page = document.add_object(dictionary! { "Type" => "Page" });
        let second_page = document.add_object(dictionary! { "Type" => "Page" });
        let third_page = document.add_object(dictionary! { "Type" => "Page" });
        let pages = [first_page, second_page, third_page];

        // The same bytes happen to name two different targets in the legacy
        // dictionary and name tree. Use the preferred store for each type.
        let tree_target = document.add_object(dictionary! { "D" => fit(third_page) });
        let leaf = document.add_object(dictionary! {
            "Names" => vec![lopdf::text_string("chap.1"), Object::Reference(tree_target)]
        });
        let names_root =
            document.add_object(dictionary! { "Kids" => vec![Object::Reference(leaf)] });
        let names = document.add_object(dictionary! { "Dests" => names_root });
        let old_destinations = document.add_object(dictionary! { "chap.1" => fit(first_page) });

        let missing = document.add_object(dictionary! {
            "Title" => lopdf::text_string("Missing page"), "Dest" => fit((99_999u32, 0u16))
        });
        let named_string = document.add_object(dictionary! {
            "Title" => lopdf::text_string("String destination"), "Dest" => lopdf::text_string("chap.1"), "Next" => missing
        });
        let legacy_name = document.add_object(dictionary! {
            "Title" => lopdf::text_string("章节"), "Dest" => Object::Name(b"chap.1".to_vec()), "Next" => named_string
        });

        let goto = document.add_object(dictionary! { "S" => "GoTo", "D" => fit(second_page) });
        let action_target = document
            .add_object(dictionary! { "Title" => lopdf::text_string("Inside"), "A" => goto });
        let first = document.add_object(dictionary! {
            "Title" => lopdf::text_string("First"),
            "First" => legacy_name,
            "Count" => -3,
            "A" => dictionary! { "S" => "GoToR", "D" => fit(0), "F" => lopdf::text_string("other.pdf") },
            "Next" => dictionary! {
                "Title" => lopdf::text_string("Second"), "First" => action_target, "Count" => 1,
                "Dest" => fit(0), "A" => goto
            }
        });
        catalog(
            &mut document,
            dictionary! { "Names" => names, "Dests" => old_destinations },
            first,
        );

        let outline =
            read_outline(&document, &pages).expect("native bookmark sources must resolve");
        let actual = outline
            .iter()
            .map(|item| (item.title.as_str(), item.source_index, item.expanded))
            .collect::<Vec<_>>();
        assert_eq!(
            actual,
            [
                ("First", None, false),
                ("章节", Some(0), false),
                ("String destination", Some(2), false),
                ("Missing page", None, false),
                ("Second", Some(0), true),
                ("Inside", Some(1), false),
            ]
        );
        let parents = outline
            .iter()
            .map(|item| item.parent_id.as_deref())
            .collect::<Vec<_>>();
        assert_eq!(
            parents,
            [
                None,
                Some(outline[0].id.as_str()),
                Some(outline[0].id.as_str()),
                Some(outline[0].id.as_str()),
                None,
                Some(outline[4].id.as_str())
            ]
        );
        assert_eq!(outline[0].id, format!("outline-{}-{}", first.0, first.1));
        assert_eq!(outline[4].id, "outline-direct-4");
    }

    #[test]
    fn named_and_action_destinations_expose_precise_view_components() {
        let mut document = Document::new();
        let page = document
            .add_object(dictionary! { "Type" => "Page", "MediaBox" => vec![0, 0, 600, 800] });
        let destination = document.add_object(Object::Array(vec![
            page.into(),
            Object::from("XYZ"),
            Object::Integer(150),
            Object::Integer(600),
            Object::Integer(2),
        ]));
        let names = document.add_object(dictionary! { "Names" => vec![lopdf::text_string("position"), Object::Reference(destination)] });
        let via_action = document
            .add_object(dictionary! { "Title" => lopdf::text_string("Action"),
            "A" => dictionary! { "S" => "GoTo", "D" => lopdf::text_string("position") } });
        let first = document.add_object(dictionary! { "Title" => lopdf::text_string("Named"),
        "Dest" => lopdf::text_string("position"), "Next" => via_action });
        catalog(
            &mut document,
            dictionary! { "Names" => dictionary! { "Dests" => names } },
            first,
        );
        let entries = read_outline(&document, &[page]).expect("read named view");
        assert_eq!(entries.len(), 2);
        for entry in entries {
            assert_eq!(entry.source_index, Some(0));
            assert!(
                matches!(
                    entry.destination,
                    Some(PdfDestination::Xyz {
                        left: Some(0.25),
                        top: Some(0.75),
                        zoom: Some(2.0)
                    })
                ),
                "both declarations must resolve the same explicit view"
            );
        }
    }

    #[test]
    fn cyclic_name_and_outline_edges_preserve_usable_siblings_once() {
        let mut document = Document::new();
        let page = document.add_object(dictionary! { "Type" => "Page" });
        let name_root = document.new_object_id();
        let valid_branch = document.add_object(dictionary! {
            "Names" => vec![lopdf::text_string("tail"), fit(page)]
        });
        document.objects.insert(
            name_root,
            dictionary! {
                "Kids" => vec![Object::Reference(name_root), Object::Reference(valid_branch)]
            }
            .into(),
        );
        let root = document.new_object_id();
        let sibling = document.add_object(dictionary! {
            "Title" => lopdf::text_string("Tail"), "Next" => root, "Dest" => lopdf::text_string("tail")
        });
        document.objects.insert(
            root,
            dictionary! {
                "Title" => lopdf::text_string("Broken"), "First" => root,
                "Dest" => lopdf::text_string("no-such-name"), "Next" => sibling
            }
            .into(),
        );
        catalog(
            &mut document,
            dictionary! { "Names" => dictionary! { "Dests" => name_root } },
            root,
        );

        let outline = read_outline(&document, &[page])
            .expect("a repeated edge must stop traversal of that edge");
        let valid = outline
            .iter()
            .map(|item| (item.title.as_str(), item.source_index))
            .collect::<Vec<_>>();
        assert_eq!(valid, [("Broken", None), ("Tail", Some(0))]);
    }

    #[test]
    fn removed_pages_clear_only_known_local_bookmark_targets() {
        let mut document = Document::new();
        let removed = document.add_object(dictionary! { "Type" => "Page" });
        let retained = document.add_object(dictionary! { "Type" => "Page" });
        let removed_action =
            document.add_object(dictionary! { "S" => "GoTo", "D" => fit(removed) });
        let retained_action =
            document.add_object(dictionary! { "S" => "GoTo", "D" => fit(retained) });
        let external = document.add_object(
            dictionary! { "S" => "GoToR", "D" => fit(0), "F" => lopdf::text_string("other.pdf") },
        );
        let external_bookmark = document
            .add_object(dictionary! { "Title" => lopdf::text_string("External"), "A" => external });
        let shadowed_action = document.add_object(dictionary! {
            "Title" => lopdf::text_string("Shadowed"), "Dest" => fit(removed),
            "A" => external, "Next" => external_bookmark
        });
        let named_bookmark = document.add_object(dictionary! {
            "Title" => lopdf::text_string("Named"), "Dest" => lopdf::text_string("removed"), "Next" => shadowed_action
        });
        let kept_bookmark = document.add_object(dictionary! {
            "Title" => lopdf::text_string("Kept"), "A" => retained_action, "Next" => named_bookmark
        });
        let root = document.add_object(dictionary! {
            "Type" => "Catalog",
            "Outlines" => dictionary! { "First" => dictionary! {
                "Title" => lopdf::text_string("Removed parent"), "Dest" => fit(removed), "Count" => 1,
                "First" => dictionary! { "Title" => lopdf::text_string("Removed child"), "A" => removed_action },
                "Next" => kept_bookmark
            } },
            "Names" => dictionary! { "Dests" => dictionary! {
                "Names" => vec![lopdf::text_string("removed"), fit(removed)]
            } }
        });
        document.trailer.set(b"Root", root);

        clear_outline_targets(
            &mut document,
            &[removed, retained],
            &BTreeSet::from([retained]),
        )
        .expect("page extraction must clear local actions that point to an omitted page");
        let outline =
            read_outline(&document, &[retained]).expect("remaining bookmarks must reopen");
        let actual = outline
            .iter()
            .map(|item| (item.title.as_str(), item.source_index))
            .collect::<Vec<_>>();
        assert_eq!(
            actual,
            [
                ("Removed parent", None),
                ("Removed child", None),
                ("Kept", Some(0)),
                ("Named", None),
                ("Shadowed", None),
                ("External", None),
            ]
        );
        assert_eq!(
            outline[1].parent_id.as_deref(),
            Some(outline[0].id.as_str())
        );
        let catalog = document.catalog().expect("catalog must survive extraction");
        let outlines = super::dictionary(&document, catalog, b"Outlines")
            .expect("direct outlines root must remain");
        let parent =
            super::dictionary(&document, outlines, b"First").expect("direct parent must remain");
        let child =
            super::dictionary(&document, parent, b"First").expect("direct child must remain");
        assert!(
            !parent.has(b"Dest") && !child.has(b"A"),
            "both direct dictionary bindings must be removed"
        );
        assert!(
            !document
                .get_dictionary(named_bookmark)
                .expect("named bookmark must remain")
                .has(b"Dest"),
            "named destination binding must be removed from its bookmark"
        );
        assert_eq!(
            document
                .get_dictionary(removed_action)
                .expect("shared action must remain")
                .get(b"D")
                .ok(),
            Some(&fit(removed))
        );
        assert_eq!(
            document
                .get_dictionary(shadowed_action)
                .expect("malformed bookmark must remain")
                .get(b"A")
                .and_then(Object::as_reference)
                .ok(),
            Some(external)
        );
        assert!(
            document
                .get_dictionary(shadowed_action)
                .expect("shadowed action owner must survive")
                .has(b"Dest"),
            "deletion must not activate a previously shadowed external action"
        );
        assert_eq!(
            document
                .get_dictionary(external_bookmark)
                .expect("external bookmark must survive")
                .get(b"A")
                .and_then(Object::as_reference)
                .ok(),
            Some(external)
        );
    }

    #[test]
    fn oversized_outline_titles_or_name_tree_fanout_exceed_the_budget() {
        let mut document = Document::new();
        let first = document.add_object(
            dictionary! { "Title" => lopdf::text_string(&"x".repeat(super::MAX_TITLE_BYTES + 1)) },
        );
        catalog(&mut document, Dictionary::new(), first);
        let too_long: Result<Vec<PdfOutlineItem>, PdfError> = read_outline(&document, &[]);
        assert!(
            matches!(too_long, Err(PdfError::Limit)),
            "an oversized title must fail before decoding"
        );

        let first = document.add_object(dictionary! { "Title" => lopdf::text_string("Small") });
        let names = dictionary! { "Dests" => dictionary! { "Kids" => vec![Object::Null; super::MAX_NAME_NODES] } };
        catalog(&mut document, dictionary! { "Names" => names }, first);
        assert!(
            matches!(read_outline(&document, &[]), Err(PdfError::Limit)),
            "name-tree fanout must be checked before enqueuing untrusted links"
        );
    }
}
