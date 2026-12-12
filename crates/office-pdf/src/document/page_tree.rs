use std::collections::BTreeSet;
use std::fmt;
use std::io::{self, Write};

use lopdf::{Dictionary, Document, LoadOptions, Object, ObjectId, dictionary};
use serde::{Deserialize, Serialize};

use crate::annotations::annotation::{self, PdfAnnotationSpec};
use crate::content::content_images::PdfContentImageAssetSpec;
use crate::content::content_objects::{self, PdfContentObjectSpec};
use crate::content::text_edit::{self, PdfTextEdit};
use crate::document::page_labels;
use crate::forms::form::{self, PdfFormValueSpec};
use crate::navigation::link_write::{self, PdfLinkSpec};
use crate::navigation::outline;

const MAX_PAGES: usize = 4_000;
const MAX_TREE_DEPTH: usize = 100;

#[derive(Debug)]
#[non_exhaustive]
pub enum PdfError {
    Invalid(&'static str),
    Protected,
    PasswordRequired,
    PasswordIncorrect,
    PermissionDenied,
    Signed,
    Limit,
    Native(lopdf::Error),
    Render(pdf_oxide::Error),
}

impl fmt::Display for PdfError {
    fn fmt(&self, output: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Invalid(message) => output.write_str(message),
            Self::Protected => output.write_str("PDF requires password or file permissions"),
            Self::PasswordRequired => {
                output.write_str("An opening password is required for this PDF")
            }
            Self::PasswordIncorrect => output.write_str("The PDF password is incorrect"),
            Self::PermissionDenied => {
                output.write_str("The PDF file permissions deny this operation")
            }
            Self::Signed => {
                output.write_str("Editing this PDF would invalidate a digital signature")
            }
            Self::Limit => output.write_str("PDF exceeds the configured resource budget"),
            Self::Native(error) => fmt::Display::fmt(error, output),
            Self::Render(error) => fmt::Display::fmt(error, output),
        }
    }
}

impl From<lopdf::Error> for PdfError {
    fn from(error: lopdf::Error) -> Self {
        Self::Native(error)
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Serialize)]
#[non_exhaustive]
pub struct PdfPageGeometry {
    pub width: f64,
    pub height: f64,
    pub rotation: i32,
}

/// A physical page in the requested order. A missing source index creates a blank page.
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfPageSpec {
    pub source_index: Option<usize>,
    /// Page in the original source used only as a blank leaf's physical frame.
    #[serde(default)]
    pub blank_frame_source_index: Option<usize>,
    pub width: f64,
    pub height: f64,
    pub rotation: i32,
    #[serde(default)]
    pub links: Vec<PdfLinkSpec>,
    #[serde(default)]
    pub remove_link_ordinals: Vec<usize>,
    #[serde(default)]
    pub annotations: Vec<PdfAnnotationSpec>,
    #[serde(default)]
    pub remove_annotation_ordinals: Vec<usize>,
    /// IDs of materialized annotations in back-to-front order. Other Annots slots stay put.
    #[serde(default)]
    pub annotation_order: Vec<String>,
    /// Back-to-front merge pattern of editable content and annotation slots.
    #[serde(default)]
    pub element_stack: Option<String>,
    #[serde(default)]
    pub text_edits: Vec<PdfTextEdit>,
    /// Prefix replayed against the source before applying its object plan.
    #[serde(default)]
    pub text_edits_before_objects: Option<usize>,
    #[serde(default)]
    pub form_values: Vec<PdfFormValueSpec>,
    #[serde(default)]
    pub content_objects: Option<Vec<PdfContentObjectSpec>>,
    /// Import-time identities managed by this edit plan. Absence preserves
    /// ordinary source objects for legacy author-layer-only callers.
    #[serde(default)]
    pub source_content_object_ids: Option<Vec<String>>,
}

impl PdfPageSpec {
    pub fn new(source_index: Option<usize>, width: f64, height: f64, rotation: i32) -> Self {
        Self {
            source_index,
            blank_frame_source_index: None,
            width,
            height,
            rotation,
            links: Vec::new(),
            remove_link_ordinals: Vec::new(),
            annotations: Vec::new(),
            remove_annotation_ordinals: Vec::new(),
            annotation_order: Vec::new(),
            element_stack: None,
            text_edits: Vec::new(),
            text_edits_before_objects: None,
            form_values: Vec::new(),
            content_objects: None,
            source_content_object_ids: None,
        }
    }

    fn source_text_edit_count(&self) -> usize {
        self.text_edits_before_objects.unwrap_or_else(|| {
            if self.source_content_object_ids.is_none() {
                self.text_edits.len()
            } else {
                0
            }
        })
    }
}

fn check_dimension(value: f64) -> Result<f64, PdfError> {
    if value.is_finite() && value > 0.0 {
        Ok(value)
    } else {
        Err(PdfError::Invalid("Invalid PDF page dimension"))
    }
}

pub(crate) fn load_pdf(bytes: &[u8], working_bytes: usize) -> Result<Document, PdfError> {
    if bytes.len() > working_bytes / 6 {
        return Err(PdfError::Limit);
    }
    let options = LoadOptions::with_max_decompressed_size(working_bytes / 8);
    let document = Document::load_mem_with_options(bytes, options).map_err(|error| {
        if matches!(error, lopdf::Error::Decryption(_)) {
            PdfError::Protected
        } else {
            error.into()
        }
    })?;
    if document.is_encrypted() || document.encryption_state.is_some() {
        return Err(PdfError::Protected);
    }
    Ok(document)
}

pub(crate) fn has_signatures(document: &Document) -> bool {
    document.objects.values().any(|object| {
        object
            .as_dict()
            .is_ok_and(|dict| dict.has_type(b"Sig") || dict.has(b"ByteRange"))
    })
}

pub(crate) fn page_root(document: &Document) -> Result<ObjectId, PdfError> {
    Ok(document.catalog()?.get(b"Pages")?.as_reference()?)
}

/// Walk actual Kids in order. Count is descriptive and cannot allocate the result.
pub(crate) fn source_pages(document: &Document, root: ObjectId) -> Result<Vec<ObjectId>, PdfError> {
    fn visit(
        document: &Document,
        id: ObjectId,
        parent: Option<ObjectId>,
        depth: usize,
        visited: &mut BTreeSet<ObjectId>,
        output: &mut Vec<ObjectId>,
    ) -> Result<(), PdfError> {
        if depth >= MAX_TREE_DEPTH || visited.len() >= MAX_PAGES * 4 {
            return Err(PdfError::Limit);
        }
        if !visited.insert(id) {
            return Err(PdfError::Invalid("Repeated PDF page tree node"));
        }
        let entry = document.get_dictionary(id)?;
        if let Some(parent) = parent
            && entry.get(b"Parent")?.as_reference()? != parent
        {
            return Err(PdfError::Invalid("Invalid PDF page parent"));
        }
        if parent.is_some() && entry.has_type(b"Page") {
            if output.len() >= MAX_PAGES {
                return Err(PdfError::Limit);
            }
            output.push(id);
        } else if entry.has_type(b"Pages") {
            let kids = document.dereference(entry.get(b"Kids")?)?.1.as_array()?;
            for child in kids {
                visit(
                    document,
                    child.as_reference()?,
                    Some(id),
                    depth + 1,
                    visited,
                    output,
                )?;
            }
        } else {
            return Err(PdfError::Invalid("Invalid PDF page tree node type"));
        }
        Ok(())
    }

    let mut output = Vec::new();
    visit(document, root, None, 0, &mut BTreeSet::new(), &mut output)?;
    if output.is_empty() {
        return Err(PdfError::Invalid("PDF source contains no pages"));
    }
    Ok(output)
}

pub(crate) fn inherited<'a>(
    document: &'a Document,
    mut id: ObjectId,
    property: &[u8],
) -> Result<Option<&'a Object>, PdfError> {
    for _ in 0..MAX_TREE_DEPTH {
        let dictionary = document.get_dictionary(id)?;
        if let Ok(value) = dictionary.get(property)
            && !matches!(document.dereference(value)?.1, Object::Null)
        {
            return Ok(Some(value));
        }
        match dictionary.get(b"Parent") {
            Ok(parent) => id = parent.as_reference()?,
            Err(_) => return Ok(None),
        }
    }
    Err(PdfError::Limit)
}

pub(crate) fn box_coordinates(document: &Document, source: &Object) -> Result<[f64; 4], PdfError> {
    let values = document.dereference(source)?.1.as_array()?;
    let [left, bottom, right, top] = values.as_slice() else {
        return Err(PdfError::Invalid("Invalid PDF page box"));
    };
    let coordinate = |value| Ok::<_, PdfError>(document.dereference(value)?.1.as_float_f64()?);
    let (left, bottom, right, top) = (
        coordinate(left)?,
        coordinate(bottom)?,
        coordinate(right)?,
        coordinate(top)?,
    );
    if [left, bottom, right, top]
        .iter()
        .any(|value| !value.is_finite())
    {
        return Err(PdfError::Invalid("Invalid PDF page box coordinate"));
    }
    Ok([
        left.min(right),
        bottom.min(top),
        right.max(left),
        bottom.max(top),
    ])
}

fn rotation(document: &Document, page: ObjectId) -> Result<i32, PdfError> {
    let Some(value) = inherited(document, page, b"Rotate")? else {
        return Ok(0);
    };
    let degrees = document.dereference(value)?.1.as_float_f64()?;
    let normalized = degrees.rem_euclid(360.0);
    if [0.0, 90.0, 180.0, 270.0].contains(&normalized) {
        Ok(normalized as i32)
    } else {
        Err(PdfError::Invalid(
            "PDF rotation is not a multiple of 90 degrees",
        ))
    }
}

pub(crate) fn visible_page_box(document: &Document, page: ObjectId) -> Result<[f64; 4], PdfError> {
    let media = inherited(document, page, b"MediaBox")?
        .ok_or(PdfError::Invalid("PDF page is missing MediaBox"))?;
    let media = box_coordinates(document, media)?;
    let visible = match inherited(document, page, b"CropBox")? {
        Some(crop) => {
            let crop = box_coordinates(document, crop)?;
            let intersection = [
                media[0].max(crop[0]),
                media[1].max(crop[1]),
                media[2].min(crop[2]),
                media[3].min(crop[3]),
            ];
            if intersection[0] < intersection[2] && intersection[1] < intersection[3] {
                intersection
            } else {
                media
            }
        }
        None => media,
    };
    Ok(visible)
}

pub(crate) fn page_geometry(
    document: &Document,
    page: ObjectId,
) -> Result<PdfPageGeometry, PdfError> {
    let visible = visible_page_box(document, page)?;
    let unit = match document.get_dictionary(page)?.get(b"UserUnit") {
        Ok(value) => check_dimension(document.dereference(value)?.1.as_float_f64()?)?,
        Err(_) => 1.0,
    };
    Ok(PdfPageGeometry {
        width: check_dimension((visible[2] - visible[0]) * unit)?,
        height: check_dimension((visible[3] - visible[1]) * unit)?,
        rotation: rotation(document, page)?,
    })
}

pub fn inspect_pdf(bytes: &[u8], working_bytes: usize) -> Result<Vec<PdfPageGeometry>, PdfError> {
    let document = load_pdf(bytes, working_bytes)?;
    source_pages(&document, page_root(&document)?)?
        .into_iter()
        .map(|page| page_geometry(&document, page))
        .collect()
}

pub(crate) struct BoundedFile {
    bytes: Vec<u8>,
    limit: usize,
    exhausted: bool,
}

impl BoundedFile {
    pub(crate) fn new(limit: usize) -> Self {
        Self {
            bytes: Vec::new(),
            limit,
            exhausted: false,
        }
    }

    pub(crate) fn into_bytes(self) -> Result<Vec<u8>, PdfError> {
        if self.exhausted {
            Err(PdfError::Limit)
        } else {
            Ok(self.bytes)
        }
    }
}

impl Write for BoundedFile {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        let required = self.bytes.len().saturating_add(bytes.len());
        let capacity = self.bytes.capacity();
        let reserve = required.max(capacity.saturating_mul(2)).min(self.limit);
        if required > self.limit
            || (required > capacity
                && self
                    .bytes
                    .try_reserve_exact(reserve - self.bytes.len())
                    .is_err())
        {
            self.exhausted = true;
            return Err(io::Error::new(
                io::ErrorKind::OutOfMemory,
                "PDF output budget exceeded",
            ));
        }
        self.bytes.extend_from_slice(bytes);
        Ok(bytes.len())
    }

    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}

pub(crate) fn serialize(document: &mut Document, limit: usize) -> Result<Vec<u8>, PdfError> {
    let mut file = BoundedFile::new(limit);
    let result = document.save_to(&mut file);
    let bytes = file.into_bytes()?;
    result.map_err(lopdf::Error::from)?;
    Ok(bytes)
}

/// Page organization follows ONLYOFFICE x2t 17bd0351, core/PdfFile/PdfEditor.cpp
/// DeletePage/AddPage/MovePage. This writer keeps source leaf object references so
/// native annotations, links and resources on retained pages remain addressable.
pub fn write_pdf(
    source: Option<&[u8]>,
    pages: &[PdfPageSpec],
    working_bytes: usize,
    output_bytes: usize,
) -> Result<Vec<u8>, PdfError> {
    write_pdf_with_images(
        source,
        pages,
        PdfImageInputs::default(),
        working_bytes,
        output_bytes,
    )
}

#[derive(Clone, Copy, Default)]
pub(crate) struct PdfImageInputs<'a> {
    pub assets: &'a [PdfContentImageAssetSpec],
    pub bytes: &'a [u8],
}

fn blank_page(
    document: &mut Document,
    root: ObjectId,
    original: &[ObjectId],
    page: &PdfPageSpec,
) -> Result<ObjectId, PdfError> {
    let mut leaf = dictionary! {
        "Type" => "Page", "Parent" => root, "Resources" => Dictionary::new(), "Rotate" => page.rotation,
    };
    if let Some(index) = page.blank_frame_source_index {
        let basis = *original
            .get(index)
            .ok_or(PdfError::Invalid("Unknown PDF blank frame source page"))?;
        let geometry = page_geometry(document, basis)?;
        if geometry.width != page.width || geometry.height != page.height {
            return Err(PdfError::Invalid(
                "Blank PDF page size differs from its source frame",
            ));
        }
        let source = document.get_dictionary(basis)?;
        for (name, value) in [
            (
                b"MediaBox".as_slice(),
                inherited(document, basis, b"MediaBox")?,
            ),
            (
                b"CropBox".as_slice(),
                inherited(document, basis, b"CropBox")?,
            ),
            (b"BleedBox".as_slice(), source.get(b"BleedBox").ok()),
            (b"TrimBox".as_slice(), source.get(b"TrimBox").ok()),
            (b"ArtBox".as_slice(), source.get(b"ArtBox").ok()),
        ] {
            if let Some(value) = value
                && let Ok(bounds) = box_coordinates(document, value)
            {
                leaf.set(
                    name,
                    bounds.into_iter().map(Object::Real).collect::<Vec<_>>(),
                );
            }
        }
        if let Ok(value) = source.get_deref(b"UserUnit", document) {
            leaf.set("UserUnit", Object::Real(value.as_float_f64()?));
        }
    } else {
        let bounds = vec![
            Object::Integer(0),
            Object::Integer(0),
            Object::Real(page.width),
            Object::Real(page.height),
        ];
        leaf.set("MediaBox", bounds.clone());
        leaf.set("CropBox", bounds);
    }
    Ok(document.try_add_object(leaf)?)
}

pub(crate) fn write_pdf_with_images(
    source: Option<&[u8]>,
    pages: &[PdfPageSpec],
    images: PdfImageInputs<'_>,
    working_bytes: usize,
    output_bytes: usize,
) -> Result<Vec<u8>, PdfError> {
    write_pdf_for_output(source, pages, images, working_bytes, output_bytes, false)
}

pub(crate) fn write_pdf_for_output(
    source: Option<&[u8]>,
    pages: &[PdfPageSpec],
    images: PdfImageInputs<'_>,
    working_bytes: usize,
    output_bytes: usize,
    raster_annotations: bool,
) -> Result<Vec<u8>, PdfError> {
    if pages.is_empty() {
        return Err(PdfError::Invalid("A PDF requires at least one page"));
    }
    if pages.len() > MAX_PAGES {
        return Err(PdfError::Limit);
    }
    if source
        .map_or(0, <[u8]>::len)
        .saturating_add(images.bytes.len())
        > working_bytes / 6
    {
        return Err(PdfError::Limit);
    }
    let limit = output_bytes.min(working_bytes / 6);
    let (mut document, root, original) = match source {
        Some(bytes) => {
            let document = load_pdf(bytes, working_bytes)?;
            let root = page_root(&document)?;
            let original = source_pages(&document, root)?;
            (document, root, original)
        }
        None => {
            let mut document = Document::with_version("1.7");
            let root = document.add_object(dictionary! { "Type" => "Pages" });
            let catalog = document.add_object(dictionary! { "Type" => "Catalog", "Pages" => root });
            document.trailer.set("Root", catalog);
            (document, root, Vec::new())
        }
    };

    let mut retained = BTreeSet::new();
    let mut unchanged = source.is_some()
        && original.len() == pages.len()
        && images.assets.is_empty()
        && images.bytes.is_empty();
    for (position, page) in pages.iter().enumerate() {
        check_dimension(page.width)?;
        check_dimension(page.height)?;
        if ![0, 90, 180, 270].contains(&page.rotation) {
            return Err(PdfError::Invalid("Invalid requested page rotation"));
        }
        if page.text_edits_before_objects.is_some_and(|count| {
            count == 0 || count > page.text_edits.len() || page.source_content_object_ids.is_none()
        }) {
            return Err(PdfError::Invalid("Invalid PDF source text edit prefix"));
        }
        if page.text_edits[..page.source_text_edit_count()]
            .iter()
            .any(|edit| edit.unmanaged_source_only)
        {
            return Err(PdfError::Invalid("Invalid PDF source text edit prefix"));
        }
        text_edit::check_edit_budget(&page.text_edits)?;
        if let Some(stack) = &page.element_stack {
            if !content_objects::valid_element_stack(stack, page.content_objects.as_ref().map(Vec::len), None) {
                return Err(PdfError::Invalid("Invalid PDF element stack"));
            }
            unchanged &= !raster_annotations && page.source_index.and_then(|index| original.get(index))
                .and_then(|id| content_objects::element_stack(&document, *id)) == Some(stack.as_str());
        }
        unchanged &= page.links.is_empty()
            && page.remove_link_ordinals.is_empty()
            && page.annotations.is_empty()
            && page.remove_annotation_ordinals.is_empty()
            && page.annotation_order.is_empty()
            && page.text_edits.is_empty()
            && page.form_values.is_empty()
            && page.content_objects.is_none();
        if page.source_index.is_none()
            && (!page.text_edits.is_empty() || !page.form_values.is_empty())
        {
            return Err(PdfError::Invalid(
                "PDF text or form edits require a source page",
            ));
        }
        if let Some(index) = page.source_index {
            if page.blank_frame_source_index.is_some() {
                return Err(PdfError::Invalid(
                    "Only a blank PDF page can inherit a source frame",
                ));
            }
            let id = *original
                .get(index)
                .ok_or(PdfError::Invalid("Unknown source page"))?;
            if !retained.insert(id) {
                return Err(PdfError::Invalid("A source page cannot appear twice"));
            }
            let geometry = page_geometry(&document, id)?;
            if geometry.width != page.width || geometry.height != page.height {
                return Err(PdfError::Invalid(
                    "Source page size differs from the imported geometry",
                ));
            }
            unchanged &= index == position && page.rotation == geometry.rotation;
        } else {
            unchanged = false;
        }
    }

    if let Some(bytes) = source.filter(|_| unchanged) {
        if bytes.len() > limit {
            return Err(PdfError::Limit);
        }
        return Ok(bytes.to_vec());
    }
    if has_signatures(&document) {
        return Err(PdfError::Signed);
    }

    let order_changed = original.len() != pages.len()
        || pages
            .iter()
            .enumerate()
            .any(|(index, page)| page.source_index != Some(index));
    if !original.is_empty() && order_changed {
        outline::preserve_local_targets(&mut document, &original, &retained)?;
        let mut label_budget = working_bytes / 8;
        let ranges = page_labels::read_ranges(&document, original.len(), &mut label_budget)?;
        if !ranges.is_empty() {
            let mut numbers = Vec::new();
            page_labels::append_numbers(
                &mut numbers,
                &ranges,
                0,
                pages.iter().map(|page| page.source_index),
                &mut label_budget,
            )?;
            page_labels::write_numbers(&mut document, numbers)?;
        }
    }
    let mut children = Vec::with_capacity(pages.len());
    for page in pages {
        let id = if let Some(index) = page.source_index {
            let id = original[index];
            // Reparenting to a flat tree changes inheritance. Materialize the original values.
            let keys: [&[u8]; 3] = [b"MediaBox", b"CropBox", b"Resources"];
            let properties = keys
                .into_iter()
                .map(|key| Ok((key, inherited(&document, id, key)?.cloned())))
                .collect::<Result<Vec<_>, PdfError>>()?;
            let leaf = document.get_dictionary_mut(id)?;
            for (key, value) in properties {
                if let Some(value) = value {
                    leaf.set(key, value);
                }
            }
            leaf.set("Parent", root);
            leaf.set("Rotate", page.rotation);
            id
        } else {
            blank_page(&mut document, root, &original, page)?
        };
        children.push(id);
    }
    link_write::write_links(&mut document, &children, pages)?;
    let mut imported = crate::content::content_images::ImageAssets::new(images.assets, images.bytes, working_bytes)?;
    let mut created = std::collections::BTreeMap::new();
    annotation::write_annotations_with_images(&mut document, &children, pages, &mut imported, &mut created)?;
    form::write_forms(&mut document, &children, pages)?;
    for (page, plan) in children.iter().zip(pages) {
        text_edit::apply_text_edits(
            &mut document,
            *page,
            &plan.text_edits[..plan.source_text_edit_count()],
            working_bytes,
        )?;
    }
    content_objects::write_content_objects_with_assets(
        &mut document,
        &children,
        pages,
        imported,
        created,
        working_bytes,
    )?;
    for (page, plan) in children.iter().zip(pages) {
        text_edit::apply_source_text_edits(
            &mut document,
            *page,
            &plan.text_edits[plan.source_text_edit_count()..],
            plan.source_content_object_ids
                .as_deref()
                .unwrap_or_default(),
            working_bytes,
        )?;
    }
    for (page, plan) in children.iter().zip(pages) {
        if plan.remove_link_ordinals.is_empty() {
            continue;
        }
        // Each annotation editor creates a page-local array and preserves
        // the original ordinals until all edit plans have been applied.
        let entries = document.get_dictionary_mut(*page)?.get_mut(b"Annots")?;
        entries
            .as_array_mut()?
            .retain(|value| !matches!(value, Object::Null));
    }
    for (&id, plan) in children.iter().zip(pages) {
        if let Some(stack) = &plan.element_stack {
            document.get_dictionary_mut(id)?.set("OfficeViewerElementStack", Object::string_literal(stack.as_bytes().to_vec()));
            if raster_annotations {
                content_objects::compose_element_stack(&mut document, id, stack)?;
            } else {
                content_objects::validate_saved_stack(&document, id, stack)?;
            }
        } else if plan.content_objects.is_some() || !plan.annotations.is_empty()
            || !plan.remove_annotation_ordinals.is_empty() || !plan.annotation_order.is_empty() {
            document.get_dictionary_mut(id)?.remove(b"OfficeViewerElementStack");
        }
    }
    let tree = document.get_dictionary_mut(root)?;
    tree.set("Count", children.len() as i64);
    tree.set(
        "Kids",
        children
            .into_iter()
            .map(Object::Reference)
            .collect::<Vec<_>>(),
    );
    document.prune_objects();
    serialize(&mut document, limit)
}
