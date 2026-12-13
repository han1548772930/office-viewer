//! Selective removal of native PDF metadata and interactive objects.
use std::collections::{BTreeMap, BTreeSet, VecDeque};
use std::ops::Range;

use lopdf::{self, Dictionary, Document, Object, ObjectId, Stream, dictionary};
use roxmltree::{Document as XmlDocument, Node as XmlNode, ParsingOptions};
use serde::{Deserialize, Serialize};

use crate::document::page_tree::{self, PdfError};
use crate::navigation::link_write;
use super::{hidden_layers, redaction};

const MAX_GRAPH_NODES: usize = 1_000_000;
const MAX_DEPTH: usize = 100;
const MAX_PROPERTY_BYTES: usize = 16_384;
const MAX_XMP_BYTES: usize = 512 * 1024;
const MAX_XMP_NODES: u32 = 32_000;
const RDF_NS: &str = "http://www.w3.org/1999/02/22-rdf-syntax-ns#";
const DC_NS: &str = "http://purl.org/dc/elements/1.1/";
const PDF_NS: &str = "http://ns.adobe.com/pdf/1.3/";
const XML_NS: &str = "http://www.w3.org/XML/1998/namespace";

/// Independent options in the PDF hidden information dialog.
#[derive(Debug, Default, Clone, Copy, Deserialize, Serialize)]
#[serde(default, rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfSanitizeOptions {
    pub metadata: bool,
    pub annotations: bool,
    pub attachments: bool,
    pub forms: bool,
    /// Erase verified page content outside a reduced page CropBox.
    pub cropped_content: bool,
    /// Clear fully clipped source pixels of editable images in the exported copy.
    pub cropped_image_pixels: bool,
    /// Clear fully clipped samples of direct page image XObjects with rectangular clips.
    pub native_cropped_image_pixels: bool,
    /// Remove default-off optional content in verified page streams.
    pub hidden_layers: bool,
}

impl PdfSanitizeOptions {
    pub(crate) fn is_empty(self) -> bool {
        !self.metadata && !self.annotations && !self.attachments && !self.forms && !self.cropped_content && !self.cropped_image_pixels && !self.native_cropped_image_pixels && !self.hidden_layers
    }
}

fn charge(budget: &mut usize, depth: usize) -> Result<(), PdfError> {
    if depth >= MAX_DEPTH {
        return Err(PdfError::Limit);
    }
    *budget = budget.checked_sub(1).ok_or(PdfError::Limit)?;
    Ok(())
}

fn dictionary<'doc>(
    document: &'doc Document,
    parent: &'doc Dictionary,
    key: &[u8],
) -> Option<&'doc Dictionary> {
    parent.get_deref(key, document).ok()?.as_dict().ok()
}

fn document_type<'doc>(document: &'doc Document, dict: &'doc Dictionary) -> Option<&'doc [u8]> {
    dict.get_deref(b"Type", document).ok()?.as_name().ok()
}

fn annotation_removed(
    options: PdfSanitizeOptions,
    document: &Document,
    entry: &Dictionary,
) -> bool {
    match entry
        .get_deref(b"Subtype", document)
        .and_then(Object::as_name)
        .ok()
    {
        Some(b"Link") => false,
        Some(b"Widget") => options.forms,
        Some(b"FileAttachment") => options.attachments,
        Some(_) => options.annotations,
        None => false,
    }
}

fn structural(document: &Document, value: &Object) -> bool {
    value.as_dict().is_ok_and(|dict| {
        matches!(
            document_type(document, dict),
            Some(b"Catalog" | b"Page" | b"Pages")
        )
    })
}

fn file_spec(document: &Document, dict: &Dictionary) -> bool {
    document_type(document, dict) == Some(b"Filespec")
        || dict.has(b"EF") && (dict.has(b"F") || dict.has(b"UF"))
}

fn xmp_stream(document: &Document, value: &Object) -> bool {
    document
        .dereference(value)
        .ok()
        .and_then(|(_, value)| value.as_stream().ok())
        .is_some_and(|stream| {
            document_type(document, &stream.dict) == Some(b"Metadata")
                || stream
                    .dict
                    .get_deref(b"Subtype", document)
                    .and_then(Object::as_name)
                    .ok()
                    == Some(b"XML")
        })
}

#[derive(Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
enum AnnotationList {
    Page(ObjectId),
    Indirect(ObjectId),
}

#[derive(Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
enum Branch {
    FieldTree,
    AttachmentTree,
    FieldValue,
    Appearance,
    EmbeddedStream,
}

struct Removal {
    objects: BTreeSet<ObjectId>,
    annotation_lists: BTreeMap<AnnotationList, BTreeSet<usize>>,
    annotation_dependencies: BTreeMap<ObjectId, Vec<(AnnotationList, usize, Option<ObjectId>)>>,
    visited: BTreeSet<(ObjectId, Branch)>,
    budget: usize,
}

impl Removal {
    fn new() -> Self {
        Self {
            objects: BTreeSet::new(),
            annotation_lists: BTreeMap::new(),
            annotation_dependencies: BTreeMap::new(),
            visited: BTreeSet::new(),
            budget: MAX_GRAPH_NODES,
        }
    }

    fn object(&mut self, document: &Document, value: &Object) -> Result<(), PdfError> {
        if let Ok((Some(id), resolved)) = document.dereference(value) {
            if structural(document, resolved) {
                return Err(PdfError::Invalid(
                    "PDF cleanup targets a structural page object",
                ));
            }
            self.objects.insert(id);
        }
        Ok(())
    }

    fn branch(
        &mut self,
        document: &Document,
        value: &Object,
        branch: Branch,
        depth: usize,
    ) -> Result<(), PdfError> {
        charge(&mut self.budget, depth)?;
        let Ok((id, value)) = document.dereference(value) else {
            return Ok(());
        };
        if structural(document, value) {
            return Err(PdfError::Invalid(
                "Invalid object dependency in PDF cleanup",
            ));
        }
        if let Some(id) = id {
            if !self.visited.insert((id, branch)) {
                return Ok(());
            }
            self.objects.insert(id);
        }
        match value {
            Object::Array(values) => {
                for value in values {
                    self.branch(document, value, branch, depth + 1)?;
                }
            }
            Object::Dictionary(dict) => match branch {
                Branch::FieldTree => {
                    if let Ok(kids) = dict.get(b"Kids") {
                        self.branch(document, kids, branch, depth + 1)?;
                    }
                    self.field_payload(document, dict, depth + 1)?;
                }
                Branch::AttachmentTree => {
                    if let Ok(kids) = dict.get(b"Kids") {
                        self.branch(document, kids, branch, depth + 1)?;
                    }
                    if let Ok(names) = dict.get(b"Names") {
                        self.object(document, names)?;
                        if let Ok((_, Object::Array(entries))) = document.dereference(names) {
                            for [name, file] in entries.as_chunks::<2>().0 {
                                charge(&mut self.budget, depth + 1)?;
                                self.object(document, name)?;
                                self.object(document, file)?;
                                if let Ok((_, Object::Dictionary(spec))) =
                                    document.dereference(file)
                                {
                                    self.file_payload(document, spec, depth + 1)?;
                                }
                            }
                        }
                    }
                }
                Branch::Appearance | Branch::EmbeddedStream => {
                    // State dictionaries and file stream variants contain
                    // stream references. Resource dictionaries inside streams
                    // are not part of the sensitive value or image payload.
                    for (_, value) in dict.iter() {
                        if matches!(
                            value,
                            Object::Reference(_)
                                | Object::Dictionary(_)
                                | Object::Array(_)
                                | Object::Stream(_)
                        ) {
                            self.branch(document, value, branch, depth + 1)?;
                        }
                    }
                }
                Branch::FieldValue => {}
            },
            _ => {}
        }
        Ok(())
    }

    fn field_payload(
        &mut self,
        document: &Document,
        dict: &Dictionary,
        depth: usize,
    ) -> Result<(), PdfError> {
        if let Ok(appearance) = dict.get(b"AP") {
            self.branch(document, appearance, Branch::Appearance, depth)?;
        }
        for key in [b"V".as_slice(), b"DV", b"RV", b"Opt", b"I"] {
            if let Ok(value) = dict.get(key) {
                self.branch(document, value, Branch::FieldValue, depth)?;
            }
        }
        Ok(())
    }

    fn file_payload(
        &mut self,
        document: &Document,
        dict: &Dictionary,
        depth: usize,
    ) -> Result<(), PdfError> {
        for key in [b"EF", b"RF"] {
            if let Ok(value) = dict.get(key) {
                self.branch(document, value, Branch::EmbeddedStream, depth)?;
            }
        }
        Ok(())
    }

    fn associated_files(
        &mut self,
        document: &Document,
        value: &Object,
        depth: usize,
    ) -> Result<(), PdfError> {
        let Ok((_, Object::Array(files))) = document.dereference(value) else {
            return Ok(());
        };
        self.object(document, value)?;
        for value in files {
            charge(&mut self.budget, depth)?;
            if let Ok((_, Object::Dictionary(spec))) = document.dereference(value) {
                if spec.has(b"EF") || spec.has(b"RF") {
                    self.object(document, value)?;
                }
                self.file_payload(document, spec, depth + 1)?;
            }
        }
        Ok(())
    }

    fn scan_inline(
        &mut self,
        document: &Document,
        value: &Object,
        options: PdfSanitizeOptions,
        depth: usize,
    ) -> Result<(), PdfError> {
        charge(&mut self.budget, depth)?;
        let dict = match value {
            Object::Dictionary(dict) => dict,
            Object::Stream(stream) => &stream.dict,
            Object::Array(values) => {
                for value in values {
                    self.scan_inline(document, value, options, depth + 1)?;
                }
                return Ok(());
            }
            _ => return Ok(()),
        };
        if options.metadata
            && let Ok(metadata) = dict.get(b"Metadata")
            && (matches!(
                document_type(document, dict),
                Some(b"Catalog" | b"Page" | b"Pages")
            ) || xmp_stream(document, metadata))
        {
            self.object(document, metadata)?;
        }
        if options.attachments {
            if let Ok(files) = dict.get(b"AF") {
                self.associated_files(document, files, depth + 1)?;
            }
            if file_spec(document, dict) {
                self.file_payload(document, dict, depth + 1)?;
            }
        }
        for (_, value) in dict.iter() {
            self.scan_inline(document, value, options, depth + 1)?;
        }
        Ok(())
    }

    fn annotations(
        &mut self,
        document: &Document,
        page: ObjectId,
        options: PdfSanitizeOptions,
    ) -> Result<(), PdfError> {
        let dictionary = document.get_dictionary(page)?;
        let Ok(value) = dictionary.get(b"Annots") else {
            return Ok(());
        };
        let Ok((container, Object::Array(entries))) = document.dereference(value) else {
            return Ok(());
        };
        let list = container.map_or(AnnotationList::Page(page), AnnotationList::Indirect);
        if self.annotation_lists.contains_key(&list) {
            return Ok(());
        }
        let mut removed = BTreeSet::new();
        for (ordinal, value) in entries.iter().enumerate() {
            charge(&mut self.budget, 0)?;
            let Ok((id, Object::Dictionary(annotation))) = document.dereference(value) else {
                continue;
            };
            let kind = annotation
                .get_deref(b"Subtype", document)
                .and_then(Object::as_name)
                .ok();
            if !matches!(kind, Some(b"Link" | b"Widget" | b"FileAttachment")) {
                let key: &[u8] = if kind == Some(b"Popup") {
                    b"Parent"
                } else {
                    b"IRT"
                };
                if let Some(parent) = annotation
                    .get(key)
                    .ok()
                    .and_then(|parent| document.dereference(parent).ok())
                    .and_then(|(id, _)| id)
                {
                    self.annotation_dependencies
                        .entry(parent)
                        .or_default()
                        .push((list, ordinal, id));
                }
            }
            if !annotation_removed(options, document, annotation) {
                continue;
            }
            removed.insert(ordinal);
            self.object(document, value)?;
            if let Ok(popup) = annotation.get(b"Popup")
                && let Ok((_, Object::Dictionary(target))) = document.dereference(popup)
                && target
                    .get_deref(b"Subtype", document)
                    .and_then(Object::as_name)
                    .ok()
                    == Some(b"Popup".as_slice())
            {
                self.object(document, popup)?;
            }
            if kind == Some(b"Widget") {
                self.field_payload(document, annotation, 0)?;
            }
            if kind == Some(b"FileAttachment")
                && let Ok(file) = annotation.get(b"FS")
            {
                self.object(document, file)?;
                if let Ok((_, Object::Dictionary(spec))) = document.dereference(file) {
                    self.file_payload(document, spec, 0)?;
                }
            }
        }
        self.annotation_lists.insert(list, removed);
        Ok(())
    }

    fn remove_dependent_annotations(&mut self) -> Result<(), PdfError> {
        let mut pending: VecDeque<_> = self
            .annotation_dependencies
            .keys()
            .filter(|id| self.objects.contains(id))
            .copied()
            .collect();
        while let Some(id) = pending.pop_front() {
            if let Some(dependents) = self.annotation_dependencies.remove(&id) {
                for (list, ordinal, object) in dependents {
                    charge(&mut self.budget, 0)?;
                    self.annotation_lists
                        .entry(list)
                        .or_default()
                        .insert(ordinal);
                    if let Some(object) = object
                        && self.objects.insert(object)
                    {
                        pending.push_back(object);
                    }
                }
            }
        }
        Ok(())
    }

    fn collect(
        document: &Document,
        pages: &[ObjectId],
        options: PdfSanitizeOptions,
    ) -> Result<Self, PdfError> {
        let mut work = Self::new();
        let catalog = document.catalog()?;
        if options.metadata
            && let Ok(info) = document.trailer.get(b"Info")
        {
            work.object(document, info)?;
        }
        if options.attachments
            && let Some(names) = dictionary(document, catalog, b"Names")
            && let Ok(tree) = names.get(b"EmbeddedFiles")
        {
            work.branch(document, tree, Branch::AttachmentTree, 0)?;
        }
        if options.forms
            && let Ok(form) = catalog.get(b"AcroForm")
        {
            work.object(document, form)?;
            if let Ok((_, Object::Dictionary(form))) = document.dereference(form) {
                if let Ok(fields) = form.get(b"Fields") {
                    work.branch(document, fields, Branch::FieldTree, 0)?;
                }
                if let Ok(xfa) = form.get(b"XFA") {
                    work.branch(document, xfa, Branch::FieldValue, 0)?;
                }
            }
        }
        if options.annotations || options.attachments || options.forms {
            for &page in pages {
                work.annotations(document, page, options)?;
            }
        }
        for (&id, value) in &document.objects {
            if options.attachments
                && let Object::Stream(stream) = value
                && document_type(document, &stream.dict) == Some(b"EmbeddedFile")
            {
                work.objects.insert(id);
            }
            if options.metadata
                && let Object::Stream(stream) = value
                && document_type(document, &stream.dict) == Some(b"Metadata")
            {
                work.objects.insert(id);
            }
            if options.attachments
                && let Object::Dictionary(dict) = value
                && file_spec(document, dict)
                && (dict.has(b"EF") || dict.has(b"RF"))
            {
                work.objects.insert(id);
            }
            work.scan_inline(document, value, options, 0)?;
        }
        work.remove_dependent_annotations()?;
        // Treat an indirect alias as a reference to its terminal object.
        let aliases: Vec<_> = document
            .objects
            .iter()
            .filter_map(|(&id, value)| {
                let Object::Reference(_) = value else {
                    return None;
                };
                document
                    .dereference(value)
                    .ok()?
                    .0
                    .filter(|id| work.objects.contains(id))
                    .map(|_| id)
            })
            .collect();
        work.objects.extend(aliases);
        Ok(work)
    }
}

fn direct_reference_removed(value: &Object, removed: &BTreeSet<ObjectId>) -> bool {
    matches!(value, Object::Reference(id) if removed.contains(id))
}

fn rewrite(value: &mut Object, removed: &BTreeSet<ObjectId>, options: PdfSanitizeOptions) {
    match value {
        Object::Array(values) => {
            for value in values {
                if direct_reference_removed(value, removed) {
                    *value = Object::Null;
                } else {
                    rewrite(value, removed, options);
                }
            }
        }
        Object::Dictionary(dict) => rewrite_dictionary(dict, removed, options),
        Object::Stream(stream) => rewrite_dictionary(&mut stream.dict, removed, options),
        _ => {}
    }
}

fn rewrite_dictionary(
    dict: &mut Dictionary,
    removed: &BTreeSet<ObjectId>,
    options: PdfSanitizeOptions,
) {
    if options.metadata
        && ([b"Catalog".as_slice(), b"Page", b"Pages"]
            .iter()
            .any(|name| dict.has_type(name))
            || dict.get(b"Metadata").is_ok_and(|value| {
                value
                    .as_stream()
                    .is_ok_and(|stream| stream.dict.has_type(b"Metadata"))
            }))
    {
        dict.remove(b"Metadata");
    }
    if options.attachments {
        dict.remove(b"AF");
        if dict.has_type(b"Filespec") || dict.has(b"EF") && (dict.has(b"F") || dict.has(b"UF")) {
            dict.remove(b"EF");
            dict.remove(b"RF");
        }
    }
    let keys: Vec<_> = dict
        .iter()
        .filter(|(_, value)| direct_reference_removed(value, removed))
        .map(|(key, _)| key.clone())
        .collect();
    for key in keys {
        dict.remove(&key);
    }
    for (_, value) in dict.iter_mut() {
        rewrite(value, removed, options);
    }
}

fn filter_annotations(
    document: &mut Document,
    lists: BTreeMap<AnnotationList, BTreeSet<usize>>,
    objects: &BTreeSet<ObjectId>,
) -> Result<(), PdfError> {
    for (container, removed) in lists {
        let array = match container {
            AnnotationList::Page(page) => document
                .get_dictionary_mut(page)?
                .get_mut(b"Annots")?
                .as_array_mut()?,
            AnnotationList::Indirect(id) => document.get_object_mut(id)?.as_array_mut()?,
        };
        let mut ordinal = 0;
        array.retain(|value| {
            let keep = !removed.contains(&ordinal) && !direct_reference_removed(value, objects);
            ordinal += 1;
            keep
        });
    }
    Ok(())
}

/// Apply the explicit options in ONLYOFFICE web-apps f79972a4 RedactTab.js
/// onRemoveMeta. No page content operators or unrelated navigation are rewritten.
pub(crate) fn sanitize_document(
    document: &mut Document,
    options: PdfSanitizeOptions,
) -> Result<(), PdfError> {
    if options.is_empty() {
        return Ok(());
    }
    if page_tree::has_signatures(document) {
        return Err(PdfError::Signed);
    }
    let pages = page_tree::source_pages(document, page_tree::page_root(document)?)?;
    let work = Removal::collect(document, &pages, options)?;
    let names = if options.attachments {
        document
            .catalog()?
            .get(b"Names")
            .ok()
            .and_then(|value| document.dereference(value).ok())
            .and_then(|(id, value)| value.as_dict().ok().map(|_| id))
    } else {
        None
    };
    filter_annotations(document, work.annotation_lists, &work.objects)?;
    if options.annotations {
        // Links, widgets and file attachments have no slot in this merge pattern.
        for page in pages {
            document.get_dictionary_mut(page)?.remove(b"OfficeViewerElementStack");
        }
    }
    if options.metadata {
        document.trailer.remove(b"Info");
        document.catalog_mut()?.remove(b"Metadata");
    }
    if options.forms {
        document.catalog_mut()?.remove(b"AcroForm");
    }
    if options.attachments {
        document.catalog_mut()?.remove(b"Collection");
        if let Some(names) = names {
            let dictionary = if let Some(id) = names {
                document.get_dictionary_mut(id)?
            } else {
                document.catalog_mut()?.get_mut(b"Names")?.as_dict_mut()?
            };
            dictionary.remove(b"EmbeddedFiles");
        }
    }
    document.objects.retain(|id, _| !work.objects.contains(id));
    for value in document.objects.values_mut() {
        rewrite(value, &work.objects, options);
    }
    rewrite_dictionary(&mut document.trailer, &work.objects, options);
    document.trailer.remove(b"Prev");
    document.trailer.remove(b"XRefStm");
    document.prune_objects();
    Ok(())
}

/// Write a fresh copy after selective native PDF cleanup. With all options
/// off, the input is returned byte-for-byte within the configured budget.
pub fn sanitize_pdf(
    bytes: &[u8],
    options: PdfSanitizeOptions,
    working_bytes: usize,
    output_bytes: usize,
) -> Result<Vec<u8>, PdfError> {
    let limit = output_bytes.min(working_bytes / 6);
    if options.is_empty() {
        if bytes.len() > limit {
            return Err(PdfError::Limit);
        }
        return Ok(bytes.to_vec());
    }
    let mut document = page_tree::load_pdf(bytes, working_bytes)?;
    sanitize_document(&mut document, options)?;
    if options.hidden_layers {
        hidden_layers::remove(&mut document, working_bytes, limit)?;
    }
    if options.cropped_image_pixels {
        crate::content::content_objects::clean_image_crops(&mut document, working_bytes, limit)?;
    }
    if options.native_cropped_image_pixels {
        redaction::native_crops::clean(&mut document, working_bytes, limit)?;
    }
    if options.cropped_content {
        return redaction::clean_cropped_content(document, bytes, working_bytes, limit);
    }
    page_tree::serialize(&mut document, limit)
}

/// Common document properties. An absent value leaves the property alone;
/// an empty string removes its native value.
#[derive(Debug, Default, Clone, Deserialize, Serialize)]
#[serde(default, rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfMetadataPatch {
    pub title: Option<String>,
    pub subject: Option<String>,
    pub author: Option<String>,
    pub keywords: Option<String>,
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum MetadataProperty {
    Title,
    Subject,
    Author,
    Keywords,
}

impl MetadataProperty {
    fn info_key(self) -> &'static [u8] {
        match self {
            Self::Title => b"Title",
            Self::Subject => b"Subject",
            Self::Author => b"Author",
            Self::Keywords => b"Keywords",
        }
    }

    fn name(self) -> (&'static str, &'static str) {
        match self {
            Self::Title => (DC_NS, "title"),
            Self::Subject => (DC_NS, "description"),
            Self::Author => (DC_NS, "creator"),
            Self::Keywords => (PDF_NS, "Keywords"),
        }
    }

    fn alt_text(self) -> bool {
        matches!(self, Self::Title | Self::Subject)
    }
}

impl PdfMetadataPatch {
    fn values(&self) -> [(MetadataProperty, Option<&str>); 4] {
        [
            (MetadataProperty::Title, self.title.as_deref()),
            (MetadataProperty::Subject, self.subject.as_deref()),
            (MetadataProperty::Author, self.author.as_deref()),
            (MetadataProperty::Keywords, self.keywords.as_deref()),
        ]
    }

    pub(crate) fn is_empty(&self) -> bool {
        self.values().iter().all(|(_, value)| value.is_none())
    }

    fn validate(&self) -> Result<(), PdfError> {
        for (_, value) in self.values() {
            if let Some(value) = value {
                if value.len() > MAX_PROPERTY_BYTES {
                    return Err(PdfError::Limit);
                }
                if value.chars().any(|ch| {
                    matches!(ch, '\u{0000}'..='\u{001f}' | '\u{fffe}' | '\u{ffff}')
                        && !matches!(ch, '\t' | '\r' | '\n')
                }) {
                    return Err(PdfError::Invalid(
                        "Invalid character in a PDF document property",
                    ));
                }
            }
        }
        Ok(())
    }
}

#[derive(Clone, Copy)]
enum PacketEncoding {
    Utf8,
    Utf16Be,
    Utf16Le,
}

impl PacketEncoding {
    fn decode(bytes: &[u8]) -> Result<(Self, String), PdfError> {
        let invalid = || PdfError::Invalid("Unsupported or invalid XMP text encoding");
        let (encoding, bytes) = if let Some(rest) = bytes.strip_prefix(b"\xfe\xff") {
            (Self::Utf16Be, rest)
        } else if let Some(rest) = bytes.strip_prefix(b"\xff\xfe") {
            (Self::Utf16Le, rest)
        } else {
            return String::from_utf8(bytes.to_vec())
                .map(|text| (Self::Utf8, text))
                .map_err(|_| invalid());
        };
        if bytes.len() % 2 != 0 {
            return Err(invalid());
        }
        let units: Vec<_> = bytes
            .as_chunks::<2>()
            .0
            .iter()
            .copied()
            .map(|unit| match encoding {
                Self::Utf16Be => u16::from_be_bytes(unit),
                _ => u16::from_le_bytes(unit),
            })
            .collect();
        let text = String::from_utf16(&units).map_err(|_| invalid())?;
        Ok((encoding, text))
    }

    fn encode(self, packet: String) -> Vec<u8> {
        match self {
            Self::Utf8 => packet.into_bytes(),
            Self::Utf16Be => b"\xfe\xff"
                .iter()
                .copied()
                .chain(packet.encode_utf16().flat_map(u16::to_be_bytes))
                .collect(),
            Self::Utf16Le => b"\xff\xfe"
                .iter()
                .copied()
                .chain(packet.encode_utf16().flat_map(u16::to_le_bytes))
                .collect(),
        }
    }
}

struct XmlEdit {
    range: Range<usize>,
    replacement: String,
}

fn escape_xml(value: &str, output: &mut String) {
    for ch in value.chars() {
        match ch {
            '&' => output.push_str("&amp;"),
            '<' => output.push_str("&lt;"),
            '>' => output.push_str("&gt;"),
            '\r' => output.push_str("&#13;"),
            _ => output.push(ch),
        }
    }
}

fn alt_default(value: &str) -> String {
    let mut result = format!("<rdf:li xmlns:rdf=\"{RDF_NS}\" xml:lang=\"x-default\">");
    escape_xml(value, &mut result);
    result.push_str("</rdf:li>");
    result
}

fn append_property(output: &mut String, property: MetadataProperty, value: &str) {
    let (_, local) = property.name();
    let prefix = if property == MetadataProperty::Keywords {
        "pdf"
    } else {
        "dc"
    };
    output.push_str(&format!("<{prefix}:{local}>"));
    if property.alt_text() {
        output.push_str("<rdf:Alt>");
        output.push_str(&alt_default(value));
        output.push_str("</rdf:Alt>");
    } else if property == MetadataProperty::Author {
        output.push_str("<rdf:Seq><rdf:li>");
        escape_xml(value, output);
        output.push_str("</rdf:li></rdf:Seq>");
    } else {
        escape_xml(value, output);
    }
    output.push_str(&format!("</{prefix}:{local}>"));
}

fn description(contents: &str) -> String {
    format!(
        "<rdf:Description xmlns:rdf=\"{RDF_NS}\" xmlns:dc=\"{DC_NS}\" xmlns:pdf=\"{PDF_NS}\" rdf:about=\"\">{contents}</rdf:Description>"
    )
}

fn append_child(xml: &str, node: XmlNode<'_, '_>, child: String) -> Result<XmlEdit, PdfError> {
    let range = node.range();
    let raw = &xml[range.clone()];
    if let Some(offset) = raw.rfind("</") {
        let position = range.start + offset;
        return Ok(XmlEdit {
            range: position..position,
            replacement: child,
        });
    }
    if raw.ends_with("/>") {
        let tag = raw
            .trim_start_matches('<')
            .split(|ch: char| ch.is_ascii_whitespace() || ch == '/')
            .next()
            .filter(|tag| !tag.is_empty())
            .ok_or(PdfError::Invalid("Invalid native XMP element name"))?;
        return Ok(XmlEdit {
            range: range.end - 2..range.end,
            replacement: format!(">{child}</{tag}>"),
        });
    }
    Err(PdfError::Invalid(
        "Cannot append a property to this XMP element",
    ))
}

fn update_xmp(xml: &str, patch: &PdfMetadataPatch) -> Result<String, PdfError> {
    let options = ParsingOptions {
        nodes_limit: MAX_XMP_NODES,
        ..ParsingOptions::default()
    };
    let document = XmlDocument::parse_with_options(xml, options).map_err(|error| {
        if matches!(error, roxmltree::Error::NodesLimitReached) {
            PdfError::Limit
        } else {
            PdfError::Invalid("Invalid document XMP packet")
        }
    })?;
    let rdf = document
        .descendants()
        .find(|node| node.has_tag_name((RDF_NS, "RDF")))
        .ok_or(PdfError::Invalid(
            "Document XMP packet lacks an RDF description",
        ))?;
    let descriptions: Vec<_> = rdf
        .children()
        .filter(|node| {
            node.has_tag_name((RDF_NS, "Description"))
                && node.attribute((RDF_NS, "about")).is_none_or(str::is_empty)
        })
        .collect();
    let mut edits = Vec::new();
    let mut inserted = String::new();
    for (property, value) in patch
        .values()
        .into_iter()
        .filter_map(|(property, value)| value.map(|value| (property, value)))
    {
        let (namespace, local) = property.name();
        let mut assigned = false;
        for container in &descriptions {
            if let Some(attribute) = container
                .attributes()
                .find(|attr| attr.namespace() == Some(namespace) && attr.name() == local)
            {
                edits.push(XmlEdit {
                    range: attribute.range(),
                    replacement: String::new(),
                });
            }
            for element in container
                .children()
                .filter(|node| node.has_tag_name((namespace, local)))
            {
                if property.alt_text()
                    && let Some(alt) = element
                        .children()
                        .find(|node| node.has_tag_name((RDF_NS, "Alt")))
                {
                    let mut default = false;
                    for item in alt.children().filter(|node| {
                        node.has_tag_name((RDF_NS, "li"))
                            && node
                                .attribute((XML_NS, "lang"))
                                .is_some_and(|language| language.eq_ignore_ascii_case("x-default"))
                    }) {
                        let replacement = if !assigned && !value.is_empty() {
                            assigned = true;
                            alt_default(value)
                        } else {
                            String::new()
                        };
                        edits.push(XmlEdit {
                            range: item.range(),
                            replacement,
                        });
                        default = true;
                    }
                    if !default && !assigned && !value.is_empty() {
                        edits.push(append_child(xml, alt, alt_default(value))?);
                        assigned = true;
                    }
                } else {
                    edits.push(XmlEdit {
                        range: element.range(),
                        replacement: String::new(),
                    });
                }
            }
        }
        if !assigned && !value.is_empty() {
            append_property(&mut inserted, property, value);
        }
    }
    if !inserted.is_empty() {
        edits.push(append_child(xml, rdf, description(&inserted))?);
    }
    edits.sort_by_key(|edit| (edit.range.start, edit.range.end));
    let mut cursor = 0;
    let mut result = String::with_capacity(xml.len());
    for edit in edits {
        let Some(retained) = xml.get(cursor..edit.range.start) else {
            return Err(PdfError::Invalid("Overlapping document XMP edits"));
        };
        result.push_str(retained);
        result.push_str(&edit.replacement);
        cursor = edit.range.end;
    }
    result.push_str(&xml[cursor..]);
    if result.len() > MAX_XMP_BYTES {
        return Err(PdfError::Limit);
    }
    XmlDocument::parse_with_options(
        &result,
        ParsingOptions {
            nodes_limit: MAX_XMP_NODES,
            ..ParsingOptions::default()
        },
    )
    .map_err(|_| PdfError::Invalid("Updated PDF XMP packet is invalid"))?;
    Ok(result)
}

fn clone_dict(original: &Dictionary) -> Result<Dictionary, PdfError> {
    let mut copy = Dictionary::new();
    let mut remaining = MAX_XMP_BYTES;
    for (key, value) in original.iter() {
        remaining = remaining.checked_sub(key.len()).ok_or(PdfError::Limit)?;
        link_write::charge_inline(value, &mut remaining, 0)?;
        copy.set(key.clone(), value.clone());
    }
    Ok(copy)
}

fn fresh_xmp(
    document: &Document,
    info: Option<&Dictionary>,
    patch: &PdfMetadataPatch,
) -> Result<Option<Stream>, PdfError> {
    if !patch
        .values()
        .iter()
        .any(|(_, value)| value.is_some_and(|value| !value.is_empty()))
    {
        return Ok(None);
    }
    let mut contents = String::new();
    for (property, changed) in patch.values() {
        let original = info
            .and_then(|info| info.get_deref(property.info_key(), document).ok())
            .filter(|value| {
                value
                    .as_str()
                    .is_ok_and(|bytes| bytes.len() <= MAX_PROPERTY_BYTES * 2 + 2)
            });
        let original = original
            .and_then(|value| lopdf::decode_text_string(value).ok())
            .filter(|value| value.len() <= MAX_PROPERTY_BYTES);
        let value = changed.or(original.as_deref());
        if let Some(value) = value.filter(|value| !value.is_empty()) {
            append_property(&mut contents, property, value);
        }
    }
    let xml = format!(
        "<x:xmpmeta xmlns:x=\"adobe:ns:meta/\"><rdf:RDF xmlns:rdf=\"{RDF_NS}\">{}</rdf:RDF></x:xmpmeta>",
        description(&contents)
    );
    XmlDocument::parse(&xml).map_err(|_| PdfError::Invalid("Invalid native PDF property text"))?;
    Ok(Some(Stream::new(
        dictionary! { "Type" => "Metadata", "Subtype" => "XML" },
        xml.into_bytes(),
    )))
}

/// Update the native Info dictionary and the corresponding RDF properties.
/// ONLYOFFICE web-apps f79972a4 FileMenuPanels.js applies these values through
/// asc_setCoreProps; its fixed PDF mode hides that Apply control.
pub(crate) fn edit_document_metadata(
    document: &mut Document,
    patch: &PdfMetadataPatch,
) -> Result<(), PdfError> {
    if patch.is_empty() {
        return Ok(());
    }
    if page_tree::has_signatures(document) {
        return Err(PdfError::Signed);
    }
    patch.validate()?;
    let info = document
        .trailer
        .get(b"Info")
        .ok()
        .and_then(|value| document.dereference(value).ok())
        .and_then(|(id, value)| value.as_dict().ok().map(|dict| (id, dict)));
    let catalog = document.catalog()?;
    let xmp = match catalog.get_deref(b"Metadata", document) {
        Ok(value) if !matches!(value, Object::Null) => {
            let stream = value.as_stream()?;
            let bytes = stream.get_plain_content_with_limit(MAX_XMP_BYTES)?;
            let (encoding, xml) = PacketEncoding::decode(&bytes)?;
            let packet = encoding.encode(update_xmp(&xml, patch)?);
            if packet.len() > MAX_XMP_BYTES {
                return Err(PdfError::Limit);
            }
            let mut stream = Stream::new(clone_dict(&stream.dict)?, Vec::new());
            stream.set_plain_content(packet);
            Some(stream)
        }
        _ => fresh_xmp(
            document,
            info.as_ref().map(|(_, dictionary)| *dictionary),
            patch,
        )?,
    };
    let mut candidate = info
        .map(|(_, dict)| clone_dict(dict))
        .transpose()?
        .unwrap_or_default();
    for (property, replacement) in patch.values() {
        if let Some(value) = replacement {
            if value.is_empty() {
                candidate.remove(property.info_key());
            } else {
                candidate.set(property.info_key().to_vec(), lopdf::text_string(value));
            }
        }
    }
    let existing = info.and_then(|(id, _)| id);
    let new_objects =
        u32::from(xmp.is_some()) + u32::from(existing.is_none() && !candidate.is_empty());
    if document.max_id.checked_add(new_objects).is_none() {
        return Err(PdfError::Limit);
    }
    if let Some(stream) = xmp {
        let id = document.try_add_object(stream)?;
        document.catalog_mut()?.set("Metadata", id);
    }
    if candidate.is_empty() {
        document.trailer.remove(b"Info");
    } else if let Some(id) = existing {
        *document.get_dictionary_mut(id)? = candidate;
    } else {
        let id = document.try_add_object(candidate)?;
        document.trailer.set("Info", id);
    }
    Ok(())
}

/// Write a copy with selected native document properties updated.
pub fn edit_pdf_metadata(
    bytes: &[u8],
    patch: &PdfMetadataPatch,
    working_bytes: usize,
    output_bytes: usize,
) -> Result<Vec<u8>, PdfError> {
    let limit = output_bytes.min(working_bytes / 6);
    if patch.is_empty() {
        if bytes.len() > limit {
            return Err(PdfError::Limit);
        }
        return Ok(bytes.to_vec());
    }
    let mut document = page_tree::load_pdf(bytes, working_bytes)?;
    edit_document_metadata(&mut document, patch)?;
    document.trailer.remove(b"Prev");
    document.trailer.remove(b"XRefStm");
    document.prune_objects();
    page_tree::serialize(&mut document, limit)
}

#[cfg(test)]
mod tests {
    use lopdf::{self, Dictionary, Document, Object, ObjectId, Stream, dictionary};

    use super::{
        DC_NS, PDF_NS, PacketEncoding, PdfMetadataPatch, PdfSanitizeOptions, RDF_NS, XML_NS,
        dictionary as child_dict, edit_document_metadata, edit_pdf_metadata, sanitize_pdf,
    };
    use crate::document::page_tree::PdfError;

    const WORKING_BYTES: usize = 16 * 1024 * 1024;
    const OUTPUT_BYTES: usize = 512 * 1024;

    struct Fixture {
        doc: Document,
        page: ObjectId,
        note: ObjectId,
        note_popup: ObjectId,
        link: ObjectId,
        attachment: ObjectId,
        attachment_popup: ObjectId,
        embedded: ObjectId,
        widget: ObjectId,
        field_value: ObjectId,
        field_appearance: ObjectId,
        metadata: ObjectId,
        info: ObjectId,
        content: ObjectId,
    }

    fn fixture() -> Fixture {
        let mut doc = Document::with_version("1.7");
        let page_root = doc.new_object_id();
        let page = doc.new_object_id();
        let note = doc.new_object_id();
        let attachment = doc.new_object_id();
        let rect = vec![
            Object::Integer(12),
            Object::Integer(48),
            Object::Integer(110),
            Object::Integer(90),
        ];
        let note_popup = doc.add_object(dictionary! { "Subtype" => "Popup", "Parent" => note, "P" => page, "Rect" => rect.clone() });
        let attachment_popup = doc.add_object(dictionary! { "Subtype" => "Popup", "Parent" => attachment, "P" => page, "Rect" => rect.clone() });
        doc.objects.insert(note, dictionary! { "Subtype" => "Text", "Popup" => note_popup, "P" => page, "Rect" => rect.clone(), "Contents" => lopdf::text_string("private-note") }.into());
        let link = doc.add_object(dictionary! { "Subtype" => "Link", "P" => page, "Rect" => rect.clone(), "Dest" => vec![Object::Reference(page), Object::from("Fit")] });
        let embedded = doc.add_object(Stream::new(
            dictionary! { "Type" => "EmbeddedFile" },
            b"private-attachment-bytes".to_vec(),
        ));
        let file = doc.add_object(dictionary! { "Type" => "Filespec", "F" => lopdf::text_string("secret.txt"), "EF" => dictionary! { "F" => embedded } });
        doc.objects.insert(attachment, dictionary! { "Subtype" => "FileAttachment", "P" => page, "Popup" => attachment_popup, "FS" => file, "Rect" => rect.clone() }.into());
        let files = doc.add_object(dictionary! { "Names" => vec![lopdf::text_string("secret.txt"), Object::Reference(file)] });
        let names = doc.add_object(dictionary! {
            "EmbeddedFiles" => files,
            "Dests" => dictionary! { "Names" => vec![lopdf::text_string("start"), Object::Array(vec![Object::Reference(page), Object::from("Fit")])] },
        });
        let field_value = doc.add_object(lopdf::text_string("private-form-value"));
        let field_appearance = doc.add_object(Stream::new(
            dictionary! { "Type" => "XObject", "Subtype" => "Form" },
            b"q BT (private-form-value) Tj ET Q".to_vec(),
        ));
        let widget = doc.add_object(dictionary! { "Subtype" => "Widget", "FT" => "Tx", "T" => lopdf::text_string("field"),
            "P" => page, "Rect" => rect, "V" => field_value, "AP" => dictionary! { "N" => field_appearance },
        });
        let form = doc.add_object(dictionary! { "Fields" => vec![Object::Reference(widget)] });
        let metadata = doc.add_object(Stream::new(
            dictionary! { "Type" => "Metadata", "Subtype" => "XML" },
            b"<xmp>private-xmp</xmp>".to_vec(),
        ));
        let info = doc.add_object(dictionary! { "Title" => lopdf::text_string("private-title") });
        let content = doc.add_object(Stream::new(
            Dictionary::new(),
            b"q 1 0 0 rg 0 0 100 100 re f Q".to_vec(),
        ));
        let annotations = doc.add_object(vec![
            Object::Reference(note),
            Object::Reference(note_popup),
            Object::Reference(link),
            Object::Reference(attachment),
            Object::Reference(attachment_popup),
            Object::Reference(widget),
        ]);
        doc.objects.insert(page, dictionary! {
            "Type" => "Page", "Parent" => page_root, "Contents" => content, "Annots" => annotations,
            "MediaBox" => [0, 0, 300, 400].into_iter().map(Object::from).collect::<Vec<_>>(),
            "AF" => vec![Object::Reference(file)],
            "OfficeViewerElementStack" => Object::string_literal(b"AC".to_vec()),
        }.into());
        doc.objects.insert(page_root, dictionary! { "Type" => "Pages", "Count" => 1, "Kids" => vec![Object::Reference(page)] }.into());
        let root = doc.add_object(dictionary! {
            "Type" => "Catalog", "Pages" => page_root, "Names" => names, "AcroForm" => form, "Metadata" => metadata,
            "AF" => vec![Object::Reference(file)], "Collection" => Dictionary::new(), "PrivateValue" => field_value,
            "PrivateAppearance" => field_appearance, "PrivateXmp" => metadata, "PrivateInfo" => info,
            "PrivateData" => dictionary! { "Metadata" => lopdf::text_string("vendor data"), "Flag" => true },
        });
        doc.trailer.set("Root", root);
        doc.trailer.set("Info", info);
        Fixture {
            doc,
            page,
            note,
            note_popup,
            link,
            attachment,
            attachment_popup,
            embedded,
            widget,
            field_value,
            field_appearance,
            metadata,
            info,
            content,
        }
    }

    fn bytes(doc: &mut Document) -> Vec<u8> {
        let mut bytes = Vec::new();
        doc.save_to(&mut bytes)
            .expect("write native cleanup fixture");
        bytes
    }

    fn annots(doc: &Document, page: ObjectId) -> Vec<ObjectId> {
        doc.get_dictionary(page)
            .expect("retained page")
            .get_deref(b"Annots", doc)
            .expect("native annotation array")
            .as_array()
            .expect("different annotation categories are still ordered")
            .iter()
            .map(|entry| {
                entry
                    .as_reference()
                    .expect("remaining entries are native annotation references")
            })
            .collect()
    }

    fn clean(source: &[u8], options: PdfSanitizeOptions) -> Document {
        let bytes = sanitize_pdf(source, options, WORKING_BYTES, OUTPUT_BYTES)
            .expect("write selected cleanup scope");
        Document::load_mem(&bytes).expect("reopen sanitized copy using an independent parse")
    }

    #[test]
    fn each_cleanup_option_preserves_unselected_native_content_and_relationships() {
        let Fixture {
            mut doc,
            page,
            note,
            note_popup,
            link,
            attachment,
            attachment_popup,
            embedded,
            widget,
            field_value,
            field_appearance,
            metadata,
            info,
            content,
        } = fixture();
        let source = bytes(&mut doc);
        assert_eq!(
            sanitize_pdf(
                &source,
                PdfSanitizeOptions::default(),
                WORKING_BYTES,
                OUTPUT_BYTES
            )
            .expect("no selected cleanup options"),
            source
        );

        let saved = clean(
            &source,
            PdfSanitizeOptions {
                metadata: true,
                ..Default::default()
            },
        );
        let catalog = saved.catalog().expect("unchanged catalog");
        assert!(
            !saved.trailer.has(b"Info") && !catalog.has(b"Metadata"),
            "document Info and XMP are both removed"
        );
        for removed in [metadata, info] {
            assert!(
                !saved.objects.contains_key(&removed),
                "metadata object or alias must be unreachable"
            );
        }
        assert!(
            child_dict(&saved, catalog, b"PrivateData")
                .expect("unrelated application dictionary")
                .has(b"Metadata"),
            "private same-name properties do not count as native XMP streams"
        );
        assert_eq!(
            annots(&saved, page),
            [note, note_popup, link, attachment, attachment_popup, widget]
        );

        let saved = clean(
            &source,
            PdfSanitizeOptions {
                annotations: true,
                ..Default::default()
            },
        );
        assert_eq!(annots(&saved, page), [link, attachment, widget]);
        assert!(!saved.get_dictionary(page).unwrap().has(b"OfficeViewerElementStack"));
        assert!(
            saved.objects.contains_key(&embedded) && saved.objects.contains_key(&field_appearance),
            "notes cleanup preserves independently selected attachments and forms"
        );

        let saved = clean(
            &source,
            PdfSanitizeOptions {
                attachments: true,
                ..Default::default()
            },
        );
        let catalog = saved.catalog().expect("retained source catalog");
        let names = child_dict(&saved, catalog, b"Names").expect("unrelated name trees remain");
        assert!(saved.get_dictionary(page).unwrap().has(b"OfficeViewerElementStack"));
        assert!(
            !catalog.has(b"AF")
                && !catalog.has(b"Collection")
                && !names.has(b"EmbeddedFiles")
                && names.has(b"Dests"),
            "associated and named file references disappear while destinations remain"
        );
        assert_eq!(annots(&saved, page), [note, note_popup, link, widget]);
        assert!(
            !saved.objects.contains_key(&embedded),
            "embedded bytes are absent from the output graph"
        );

        let saved = clean(
            &source,
            PdfSanitizeOptions {
                forms: true,
                ..Default::default()
            },
        );
        let catalog = saved.catalog().expect("source page tree remains");
        assert_eq!(
            annots(&saved, page),
            [note, note_popup, link, attachment, attachment_popup]
        );
        assert!(
            !catalog.has(b"AcroForm"),
            "no field tree remains after cleanup"
        );
        for removed in [widget, field_value, field_appearance] {
            assert!(
                !saved.objects.contains_key(&removed),
                "field values and independent widget appearance aliases are both removed"
            );
        }
        assert_eq!(
            saved
                .get_object(content)
                .expect("original native content")
                .as_stream()
                .expect("original native stream")
                .content,
            b"q 1 0 0 rg 0 0 100 100 re f Q"
        );
    }

    #[test]
    fn combined_cleanup_does_not_write_stale_revision_or_selected_payload_objects() {
        let Fixture {
            mut doc,
            page,
            link,
            ..
        } = fixture();
        let source = bytes(&mut doc);
        let selected = PdfSanitizeOptions {
            metadata: true,
            annotations: true,
            attachments: true,
            forms: true,
            ..Default::default()
        };
        let output = sanitize_pdf(&source, selected, WORKING_BYTES, OUTPUT_BYTES)
            .expect("write the combined native cleanup");
        let saved = Document::load_mem(&output).expect("reopen the cleaned PDF");
        assert_eq!(annots(&saved, page), [link]);
        assert!(
            !saved.trailer.has(b"Prev") && !saved.trailer.has(b"XRefStm"),
            "full rewrite does not chain to old revisions"
        );
        for secret in [
            b"private-title".as_slice(),
            b"private-xmp",
            b"private-note",
            b"private-attachment-bytes",
            b"private-form-value",
        ] {
            assert!(
                !output.windows(secret.len()).any(|bytes| bytes == secret),
                "selected native payload bytes are absent from the fresh PDF"
            );
        }
    }

    #[test]
    fn cleanup_preserves_signed_input_when_no_option_is_selected() {
        let Fixture { mut doc, .. } = fixture();
        let signature = doc.add_object(dictionary! { "Type" => "Sig", "ByteRange" => vec![Object::Integer(0), Object::Integer(12)] });
        doc.catalog_mut()
            .expect("test catalog")
            .set("Sig", signature);
        let source = bytes(&mut doc);
        assert_eq!(
            sanitize_pdf(
                &source,
                PdfSanitizeOptions::default(),
                WORKING_BYTES,
                OUTPUT_BYTES
            )
            .expect("preserve signed bytes"),
            source
        );
        assert!(
            matches!(
                sanitize_pdf(
                    &source,
                    PdfSanitizeOptions {
                        metadata: true,
                        ..Default::default()
                    },
                    WORKING_BYTES,
                    OUTPUT_BYTES
                ),
                Err(PdfError::Signed)
            ),
            "selected cleanup must refuse to invalidate the existing signature"
        );
    }

    #[test]
    fn native_property_patch_synchronizes_xmp_and_preserves_other_languages_and_properties() {
        let Fixture {
            mut doc,
            metadata,
            info,
            ..
        } = fixture();
        let xmp = format!(
            concat!(
                "<x:xmpmeta xmlns:x=\"adobe:ns:meta/\">",
                "<r:RDF xmlns:r=\"{}\" xmlns:d=\"{}\" xmlns:p=\"{}\" xmlns:v=\"urn:vendor\">",
                "<r:Description r:about=\"\" p:Keywords=\"old\">",
                "<d:title><r:Alt><r:li xml:lang=\"x-default\">Old title</r:li><r:li xml:lang=\"de\">Alter Titel</r:li></r:Alt></d:title>",
                "<d:description><r:Alt><r:li xml:lang=\"x-default\">Subject retained</r:li></r:Alt></d:description>",
                "<v:Artifact v:Mode=\"Exact\" />",
                "</r:Description></r:RDF></x:xmpmeta>"
            ),
            RDF_NS, DC_NS, PDF_NS
        );
        doc.get_object_mut(metadata)
            .expect("editable XMP packet")
            .as_stream_mut()
            .expect("XMP stream")
            .set_plain_content(PacketEncoding::Utf16Le.encode(xmp));
        let dictionary = doc
            .get_dictionary_mut(info)
            .expect("original Info dictionary");
        dictionary.set("Subject", lopdf::text_string("Subject retained"));
        dictionary.set("Keywords", lopdf::text_string("old"));
        dictionary.set("Creator", lopdf::text_string("untouched tool"));
        let bytes = bytes(&mut doc);
        let patch = PdfMetadataPatch {
            title: Some("文档 & <edited>".into()),
            author: Some("A. Example".into()),
            keywords: Some(String::new()),
            ..Default::default()
        };
        let output = edit_pdf_metadata(&bytes, &patch, WORKING_BYTES, OUTPUT_BYTES)
            .expect("apply the four-field native metadata contract");
        let saved = Document::load_mem(&output).expect("reopen metadata edit");
        let dictionary =
            child_dict(&saved, &saved.trailer, b"Info").expect("Info dictionary survives");
        let value = |key: &[u8]| {
            dictionary
                .get_deref(key, &saved)
                .ok()
                .and_then(|value| lopdf::decode_text_string(value).ok())
        };
        assert_eq!(value(b"Title").as_deref(), Some("文档 & <edited>"));
        assert_eq!(value(b"Author").as_deref(), Some("A. Example"));
        assert_eq!(value(b"Subject").as_deref(), Some("Subject retained"));
        assert_eq!(value(b"Creator").as_deref(), Some("untouched tool"));
        assert_eq!(value(b"Keywords"), None);
        let stream = saved
            .catalog()
            .expect("catalog still points to XMP")
            .get_deref(b"Metadata", &saved)
            .expect("edited packet")
            .as_stream()
            .expect("native XMP stream");
        let packet = stream.get_plain_content().expect("decode updated packet");
        let (encoding, xml) =
            PacketEncoding::decode(&packet).expect("decode retained UTF-16 packet");
        assert!(
            matches!(encoding, PacketEncoding::Utf16Le),
            "the source packet encoding is preserved"
        );
        let tree = roxmltree::Document::parse(&xml).expect("reparse updated RDF");
        let title = tree
            .descendants()
            .find(|node| node.has_tag_name((DC_NS, "title")))
            .expect("native Dublin Core title");
        let values: Vec<_> = title
            .descendants()
            .filter_map(|node| Some((node.attribute((XML_NS, "lang"))?, node.text()?)))
            .collect();
        assert_eq!(
            values,
            [("x-default", "文档 & <edited>"), ("de", "Alter Titel")]
        );
        assert!(
            xml.contains("<v:Artifact v:Mode=\"Exact\" />"),
            "unrelated vendor XML stays byte-identical inside the packet"
        );
        let author = tree
            .descendants()
            .find(|node| node.has_tag_name((DC_NS, "creator")))
            .expect("native XMP authors");
        assert_eq!(
            author
                .descendants()
                .find(|node| node.has_tag_name((RDF_NS, "li")))
                .and_then(|value| value.text()),
            Some("A. Example")
        );
        assert!(
            !tree
                .descendants()
                .any(|node| node.attribute((PDF_NS, "Keywords")).is_some()
                    || node.has_tag_name((PDF_NS, "Keywords"))),
            "an empty value removes the PDF Keywords RDF property"
        );
        assert_eq!(
            edit_pdf_metadata(
                &bytes,
                &PdfMetadataPatch::default(),
                WORKING_BYTES,
                OUTPUT_BYTES
            )
            .expect("missing patch is an exact no-op"),
            bytes
        );
    }

    #[test]
    fn rejects_unsupported_existing_xmp_before_changing_the_info_dictionary() {
        let Fixture { mut doc, info, .. } = fixture();
        let count = doc.objects.len();
        let patch = PdfMetadataPatch {
            title: Some("Changed".into()),
            ..Default::default()
        };
        assert!(
            matches!(
                edit_document_metadata(&mut doc, &patch),
                Err(PdfError::Invalid(_))
            ),
            "a non-RDF XMP stream cannot be safely patched"
        );
        assert_eq!(doc.objects.len(), count);
        assert_eq!(
            doc.get_dictionary(info)
                .expect("original Info")
                .get(b"Title")
                .and_then(Object::as_str)
                .ok(),
            Some(b"private-title".as_slice())
        );
    }
}
