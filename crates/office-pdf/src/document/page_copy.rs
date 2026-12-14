//! Copy one native page graph without sharing mutable streams or widget fields.
//!
//! The workbench insertion order follows Univer pdfs-ui 1.6.3 `_copyPage`.
//! Native graph ownership follows the existing ONLYOFFICE-derived merge adapter;
//! resource data is bounded and copied rather than importing a second UI engine.

use std::collections::{BTreeMap, BTreeSet};

use lopdf::{Dictionary, Document, Object, ObjectId, dictionary};

use crate::content::structured_content::PdfStructuredContent;
use crate::document::merge::{self, PdfMergeResult};
use crate::document::page_labels;
use crate::document::page_tree::{self, PdfError};
use crate::forms::form;
use crate::navigation::link_write;
use crate::navigation::outline;

const MAX_DEPTH: usize = 100;
const MAX_FIELDS: usize = 32_000;

struct PageGraphCopy {
    mapping: BTreeMap<ObjectId, ObjectId>,
    protected: BTreeSet<ObjectId>,
    fields: BTreeSet<ObjectId>,
    button_fields: BTreeMap<ObjectId, Object>,
    remaining: usize,
    generation: u32,
    sequence: u64,
    names: BTreeSet<String>,
}

impl PageGraphCopy {
    fn identity(&mut self, prefix: &str) -> Result<String, PdfError> {
        loop {
            self.sequence = self.sequence.checked_add(1).ok_or(PdfError::Limit)?;
            // A copied page is the first allocated object. Its object number
            // plus a fixed-width sequence keeps repeated copies independent;
            // links retain the public all-digit authored identifier suffix.
            let value = format!("{prefix}{}{:020}", self.generation, self.sequence);
            self.remaining = self
                .remaining
                .checked_sub(value.len() + 64)
                .ok_or(PdfError::Limit)?;
            if self.names.insert(value.clone()) {
                return Ok(value);
            }
        }
    }

    fn reference(
        &mut self,
        document: &mut Document,
        original: ObjectId,
        depth: usize,
    ) -> Result<ObjectId, PdfError> {
        if depth >= MAX_DEPTH {
            return Err(PdfError::Limit);
        }
        if let Some(id) = self.mapping.get(&original) {
            return Ok(*id);
        }
        if self.protected.contains(&original) {
            return Ok(original);
        }
        let source = if let Some(field) = self.button_fields.remove(&original) {
            field
        } else {
            let source = document.get_object(original)?;
            link_write::charge_inline(source, &mut self.remaining, 0)?;
            source.clone()
        };
        // Reserve the mapping before following references, including /P, /IRT
        // and appearance/resource cycles. The placeholder is never serialized.
        let id = document.try_add_object(Object::Null)?;
        self.mapping.insert(original, id);
        let value = match source {
            Object::Dictionary(value) => Object::Dictionary(self.dictionary(
                document,
                value,
                self.fields.contains(&original),
                depth + 1,
            )?),
            value => self.value(document, value, depth + 1)?,
        };
        document.objects.insert(id, value);
        Ok(id)
    }

    fn value(
        &mut self,
        document: &mut Document,
        value: Object,
        depth: usize,
    ) -> Result<Object, PdfError> {
        if depth >= MAX_DEPTH {
            return Err(PdfError::Limit);
        }
        Ok(match value {
            Object::Reference(id) => Object::Reference(self.reference(document, id, depth + 1)?),
            Object::Array(items) => Object::Array(
                items
                    .into_iter()
                    .map(|item| self.value(document, item, depth + 1))
                    .collect::<Result<_, _>>()?,
            ),
            Object::Dictionary(value) => {
                Object::Dictionary(self.dictionary(document, value, false, depth + 1)?)
            }
            Object::Stream(mut stream) => {
                stream.dict = self.dictionary(document, stream.dict, false, depth + 1)?;
                Object::Stream(stream)
            }
            value => value,
        })
    }

    fn dictionary(
        &mut self,
        document: &mut Document,
        source: Dictionary,
        field: bool,
        depth: usize,
    ) -> Result<Dictionary, PdfError> {
        let mut result = Dictionary::new();
        for (key, value) in source.iter() {
            let value = if field && key.as_slice() == b"Kids" {
                // A field can span several physical pages. Only copied widgets
                // and their field ancestors become children of the new field.
                let children = document.dereference(value)?.1.as_array()?;
                let selected: Vec<_> = children
                    .iter()
                    .filter_map(|child| {
                        child
                            .as_reference()
                            .ok()
                            .filter(|id| self.fields.contains(id))
                    })
                    .collect();
                Object::Array(
                    selected
                        .into_iter()
                        .map(|child| {
                            self.reference(document, child, depth + 1)
                                .map(Object::Reference)
                        })
                        .collect::<Result<_, _>>()?,
                )
            } else {
                self.value(document, value.clone(), depth + 1)?
            };
            result.set(key.clone(), value);
        }
        if result.has(b"Subtype") && result.has(b"Rect") && result.has(b"NM") {
            let prefix = if result.get(b"Subtype").and_then(Object::as_name).ok()
                == Some(b"Link".as_slice())
            {
                "office-link-"
            } else {
                "office-annotation-"
            };
            result.set("NM", lopdf::text_string(&self.identity(prefix)?));
        }
        if result.has(b"Kind") && result.has(b"Form") && result.has(b"ID") {
            result.set(
                "ID",
                lopdf::text_string(&self.identity("pdf-copy-object-")?),
            );
            if let Ok(bytes) = result
                .get_deref(b"StructuredBody", document)
                .and_then(Object::as_str)
            {
                if bytes.len() > 2 * 1024 * 1024 {
                    return Err(PdfError::Limit);
                }
                let mut body: PdfStructuredContent = serde_json::from_slice(bytes)
                    .map_err(|_| PdfError::Invalid("Invalid copied PDF content story"))?;
                match &mut body {
                    PdfStructuredContent::Paragraph { blocks }
                    | PdfStructuredContent::List { items: blocks, .. } => {
                        for block in blocks {
                            block.id = self.identity("pdf-copy-record-")?;
                        }
                    }
                    PdfStructuredContent::Table { cells, .. } => {
                        for cell in cells {
                            cell.id = self.identity("pdf-copy-cell-")?;
                        }
                    }
                }
                let bytes = serde_json::to_vec(&body)
                    .map_err(|_| PdfError::Invalid("Invalid copied PDF content story"))?;
                self.remaining = self
                    .remaining
                    .checked_sub(bytes.len())
                    .ok_or(PdfError::Limit)?;
                result.set(
                    "StructuredBody",
                    Object::String(bytes, lopdf::StringFormat::Hexadecimal),
                );
            }
        }
        Ok(result)
    }
}

fn remember_names(
    value: &Object,
    document: &Document,
    names: &mut BTreeSet<String>,
    remaining: &mut usize,
    depth: usize,
) -> Result<(), PdfError> {
    if depth >= MAX_DEPTH {
        return Err(PdfError::Limit);
    }
    let dictionary = match value {
        Object::Array(values) => {
            for value in values {
                remember_names(value, document, names, remaining, depth + 1)?;
            }
            return Ok(());
        }
        Object::Dictionary(dictionary) => dictionary,
        Object::Stream(stream) => &stream.dict,
        _ => return Ok(()),
    };
    for key in [b"ID".as_slice(), b"NM"] {
        if let Ok(value) = dictionary.get_deref(key, document)
            && value.as_str().is_ok_and(|bytes| bytes.len() <= 256)
            && let Ok(name) = lopdf::decode_text_string(value)
        {
            *remaining = remaining
                .checked_sub(name.len() + 64)
                .ok_or(PdfError::Limit)?;
            names.insert(name);
        }
    }
    if dictionary.has(b"Kind")
        && dictionary.has(b"Form")
        && let Ok(bytes) = dictionary
            .get_deref(b"StructuredBody", document)
            .and_then(Object::as_str)
    {
        if bytes.len() > 2 * 1024 * 1024 {
            return Err(PdfError::Limit);
        }
        let body: PdfStructuredContent = serde_json::from_slice(bytes)
            .map_err(|_| PdfError::Invalid("Invalid copied PDF content story"))?;
        let remember = |id: String, names: &mut BTreeSet<String>, remaining: &mut usize| {
            *remaining = remaining
                .checked_sub(id.len() + 64)
                .ok_or(PdfError::Limit)?;
            names.insert(id);
            Ok::<_, PdfError>(())
        };
        match body {
            PdfStructuredContent::Paragraph { blocks }
            | PdfStructuredContent::List { items: blocks, .. } => {
                for block in blocks {
                    remember(block.id, names, remaining)?;
                }
            }
            PdfStructuredContent::Table { cells, .. } => {
                for cell in cells {
                    remember(cell.id, names, remaining)?;
                }
            }
        }
    }
    for (_, value) in dictionary.iter() {
        remember_names(value, document, names, remaining, depth + 1)?;
    }
    Ok(())
}

fn selected_fields(
    document: &Document,
    page: ObjectId,
) -> Result<(BTreeSet<ObjectId>, BTreeSet<ObjectId>), PdfError> {
    let mut fields = BTreeSet::new();
    let mut roots = BTreeSet::new();
    let (annotations, _) = link_write::annotation_list(document, page)?;
    for annotation in annotations {
        let value = document.dereference(annotation)?.1.as_dict()?;
        if value.get(b"Subtype").and_then(Object::as_name).ok() != Some(b"Widget".as_slice()) {
            continue;
        }
        let mut id = annotation
            .as_reference()
            .map_err(|_| PdfError::Invalid("PDF widget must be an indirect field"))?;
        let mut visited = BTreeSet::new();
        loop {
            if visited.len() >= MAX_DEPTH || fields.len() >= MAX_FIELDS {
                return Err(PdfError::Limit);
            }
            if !visited.insert(id) {
                return Err(PdfError::Invalid("Cyclic PDF field parent"));
            }
            fields.insert(id);
            let field = document.get_dictionary(id)?;
            match field.get(b"Parent") {
                Ok(parent) => id = parent.as_reference()?,
                Err(_) => {
                    roots.insert(id);
                    break;
                }
            }
        }
    }
    Ok((fields, roots))
}

fn append_fields(
    document: &mut Document,
    graph: &mut PageGraphCopy,
    roots: BTreeSet<ObjectId>,
    page: ObjectId,
) -> Result<(), PdfError> {
    if roots.is_empty() {
        return Ok(());
    }
    let acroform = document.catalog()?.get(b"AcroForm")?.clone();
    let original_form = document.dereference(&acroform)?.1;
    link_write::charge_inline(original_form, &mut graph.remaining, 0)?;
    let mut form = original_form.as_dict()?.clone();
    link_write::charge_inline(
        form.get_deref(b"Fields", document)?,
        &mut graph.remaining,
        0,
    )?;
    let mut fields = form.get_deref(b"Fields", document)?.as_array()?.clone();
    if fields.len().saturating_add(roots.len()) > MAX_FIELDS {
        return Err(PdfError::Limit);
    }
    let copied_roots: Vec<_> = roots
        .into_iter()
        .map(|root| graph.reference(document, root, 0))
        .collect::<Result<_, _>>()?;
    // Match the existing native merge's root namespace: keep partial field
    // names, values, flags and defaults while giving the copy an independent name.
    let mut suffix = page.0;
    let occupied: BTreeSet<_> = fields
        .iter()
        .filter_map(|field| {
            let field = document.dereference(field).ok()?.1.as_dict().ok()?;
            lopdf::decode_text_string(field.get_deref(b"T", document).ok()?).ok()
        })
        .collect();
    let name = loop {
        let value = format!("Source {suffix}");
        if !occupied.contains(&value) {
            break value;
        }
        suffix = suffix.checked_add(1).ok_or(PdfError::Limit)?;
    };
    let children: Vec<_> = copied_roots
        .iter()
        .copied()
        .map(Object::Reference)
        .collect();
    let namespace =
        Object::Dictionary(dictionary! { "T" => lopdf::text_string(&name), "Kids" => children });
    link_write::charge_inline(&namespace, &mut graph.remaining, 0)?;
    let namespace = document.try_add_object(namespace)?;
    for root in copied_roots {
        document.get_dictionary_mut(root)?.set("Parent", namespace);
    }
    fields.push(Object::Reference(namespace));
    form.set("Fields", fields);
    if let Ok(calculation) = form.get_deref(b"CO", document) {
        link_write::charge_inline(calculation, &mut graph.remaining, 0)?;
        let mut order = calculation.as_array()?.clone();
        let selected: Vec<_> = order
            .iter()
            .filter_map(|field| {
                let id = field.as_reference().ok()?;
                if !graph.fields.contains(&id) {
                    return None;
                }
                graph.mapping.get(&id).copied().map(Object::Reference)
            })
            .collect();
        if order.len().saturating_add(selected.len()) > MAX_FIELDS {
            return Err(PdfError::Limit);
        }
        graph.remaining = graph
            .remaining
            .checked_sub(selected.len().saturating_mul(32))
            .ok_or(PdfError::Limit)?;
        order.extend(selected);
        form.set("CO", order);
    }
    let id = document.try_add_object(form)?;
    document.catalog_mut()?.set("AcroForm", id);
    Ok(())
}

/// Insert a native copy immediately after `page_index` in a materialized PDF.
///
/// Page streams, annotations, resource graphs, author IDs and selected widget
/// field branches are independent. Links to other pages keep those original
/// targets; links to the copied page target the new page. Tagged/XFA structures
/// remain retained and produce explicit review diagnostics.
pub fn copy_pdf_page(
    source: &[u8],
    page_index: usize,
    working_bytes: usize,
    output_bytes: usize,
) -> Result<PdfMergeResult, PdfError> {
    let mut document = page_tree::load_pdf(source, working_bytes)?;
    if page_tree::has_signatures(&document) {
        return Err(PdfError::Signed);
    }
    let root = page_tree::page_root(&document)?;
    let mut pages = page_tree::source_pages(&document, root)?;
    let original = *pages
        .get(page_index)
        .ok_or(PdfError::Invalid("Unknown PDF copy page"))?;
    if pages.len() >= 4_000 {
        return Err(PdfError::Limit);
    }
    outline::materialize_local_targets(&mut document, &pages)?;
    merge::flatten(&mut document, root, &pages)?;
    let mut remaining = working_bytes / 2;
    for object in document.objects.values() {
        link_write::charge_inline(object, &mut remaining, 0)?;
    }
    let (fields, roots) = selected_fields(&document, original)?;
    let mut protected: BTreeSet<_> = pages.iter().copied().collect();
    protected.insert(root);
    if let Ok(id) = document.trailer.get(b"Root").and_then(Object::as_reference) {
        protected.insert(id);
    }
    if let Ok(id) = document
        .catalog()?
        .get(b"AcroForm")
        .and_then(Object::as_reference)
    {
        protected.insert(id);
    }
    protected.remove(&original);
    let mut names = BTreeSet::new();
    for object in document.objects.values() {
        remember_names(object, &document, &mut names, &mut remaining, 0)?;
    }
    let generation = document.max_id.checked_add(1).ok_or(PdfError::Limit)?;
    let button_fields = form::copied_button_fields(&document, &fields, &mut remaining)?;
    let mut graph = PageGraphCopy {
        button_fields,
        mapping: BTreeMap::new(),
        protected,
        fields,
        remaining,
        generation,
        sequence: 0,
        names,
    };
    let copy = graph.reference(&mut document, original, 0)?;
    append_fields(&mut document, &mut graph, roots, copy)?;
    let mut label_budget = graph.remaining / 4;
    let ranges = page_labels::read_ranges(&document, pages.len(), &mut label_budget)?;
    if !ranges.is_empty() {
        let mut numbers = Vec::new();
        let source_order = (0..pages.len()).flat_map(|index| {
            std::iter::once(Some(index)).chain((index == page_index).then_some(Some(index)))
        });
        page_labels::append_numbers(&mut numbers, &ranges, 0, source_order, &mut label_budget)?;
        page_labels::write_numbers(&mut document, numbers)?;
    }
    pages.insert(page_index + 1, copy);
    merge::set_page_tree(&mut document, root, &pages)?;
    let mut warnings = Vec::new();
    if document.catalog()?.has(b"StructTreeRoot") {
        warnings.push("COPY_TAG_STRUCTURE_REQUIRES_REVIEW".into());
    }
    if document
        .catalog()?
        .get_deref(b"AcroForm", &document)
        .and_then(Object::as_dict)
        .is_ok_and(|form| form.has(b"XFA"))
    {
        warnings.push("COPY_XFA_REQUIRES_REVIEW".into());
    }
    document.prune_objects();
    let bytes = page_tree::serialize(&mut document, output_bytes.min(working_bytes / 6))?;
    Ok(PdfMergeResult { bytes, warnings })
}
