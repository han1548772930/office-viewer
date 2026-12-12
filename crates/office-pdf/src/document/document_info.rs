use lopdf::{self, Dictionary, Document, Object};
use serde::Serialize;

use crate::annotations::annotation::{self, PdfNativeAnnotation};
use crate::content::content_objects::{self, PdfNativeContentObject};
use crate::content::ocr;
use crate::document::page_tree::{self, PdfError, PdfPageGeometry};
use crate::forms::form::{self, PdfNativeFormField};
use crate::forms::form_action::PdfNativeFormSubmission;
use crate::navigation::links::{self, PdfNativeLink};
use crate::navigation::outline::{self, PdfOutlineItem};
use crate::security::protection::{self, PdfFilePermissions, PdfPermissionSettings};

const MAX_PROPERTY_BYTES: usize = 16_384;

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct PdfDocumentInfo {
    pub version: String,
    pub byte_length: usize,
    pub title: Option<String>,
    pub subject: Option<String>,
    pub author: Option<String>,
    pub keywords: Option<String>,
    pub creator: Option<String>,
    pub producer: Option<String>,
    pub creation_date: Option<String>,
    pub modification_date: Option<String>,
    pub tagged: bool,
    pub fast_web_view: bool,
    pub signed: bool,
    pub permissions: Option<PdfFilePermissions>,
    pub reader_permissions: Option<PdfPermissionSettings>,
    pub ocr_pages: Vec<usize>,
    /// Native content remains present when its editable inventory exceeds a
    /// budget or contains a font that cannot be decoded faithfully.
    pub native_content_import_incomplete: bool,
    /// Unrotated top-left CropBox fractions for native fill and opaque image edges.
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub native_paint_edges: Vec<Option<[f64; 4]>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub page_labels: Option<Vec<String>>,
}

#[derive(Debug)]
#[non_exhaustive]
pub struct PdfInspection {
    pub pages: Vec<PdfPageGeometry>,
    pub element_stacks: Vec<Option<String>>,
    pub information: PdfDocumentInfo,
    pub outline: Vec<PdfOutlineItem>,
    pub links: Vec<PdfNativeLink>,
    pub annotations: Vec<PdfNativeAnnotation>,
    pub fields: Vec<PdfNativeFormField>,
    pub form_submission: PdfNativeFormSubmission,
    pub content_objects: Vec<PdfNativeContentObject>,
}

fn resolve<'a>(
    document: &'a Document,
    dictionary: &'a Dictionary,
    key: &[u8],
) -> Option<&'a Object> {
    document
        .dereference(dictionary.get(key).ok()?)
        .ok()
        .map(|(_, value)| value)
}

fn information(
    document: &Document,
    byte_length: usize,
    permissions: Option<PdfFilePermissions>,
    ocr_pages: Vec<usize>,
    page_labels: Option<Vec<String>>,
) -> Result<PdfDocumentInfo, PdfError> {
    let catalog = document.catalog()?;
    let info = resolve(document, &document.trailer, b"Info").and_then(|value| value.as_dict().ok());
    let property = |key: &[u8]| {
        let value = resolve(document, info?, key)?;
        if value.as_str().ok()?.len() > MAX_PROPERTY_BYTES {
            return None;
        }
        lopdf::decode_text_string(value)
            .ok()
            .filter(|text| !text.is_empty())
    };
    let tagged = resolve(document, catalog, b"MarkInfo")
        .and_then(|mark_info| mark_info.as_dict().ok())
        .and_then(|mark_info| resolve(document, mark_info, b"Marked"))
        .is_some_and(|value| matches!(value, Object::Boolean(true)));
    let catalog_version = resolve(document, catalog, b"Version")
        .and_then(|value| value.as_name().ok())
        .and_then(|value| std::str::from_utf8(value).ok())
        .filter(|value| matches!(value.as_bytes(), [b'0'..=b'9', b'.', b'0'..=b'9']));
    let version = catalog_version
        .filter(|value| *value > document.version.as_str())
        .unwrap_or(&document.version)
        .to_owned();
    if version.len() > 20 {
        return Err(PdfError::Invalid("Invalid PDF version"));
    }
    Ok(PdfDocumentInfo {
        version,
        byte_length,
        title: property(b"Title"),
        subject: property(b"Subject"),
        author: property(b"Author"),
        keywords: property(b"Keywords"),
        creator: property(b"Creator"),
        producer: property(b"Producer"),
        creation_date: property(b"CreationDate"),
        modification_date: property(b"ModDate"),
        tagged,
        fast_web_view: document.linearization.as_ref().is_some_and(|parameters| {
            parameters.file_length == byte_length as u64 && document.revision_count() == 1
        }),
        signed: page_tree::has_signatures(document),
        permissions,
        reader_permissions: protection::reader_permissions(document),
        ocr_pages,
        native_content_import_incomplete: false,
        native_paint_edges: Vec::new(),
        page_labels,
    })
}

/// Read the properties alongside the page inventory so File > Document Info
/// can display the parsed source without opening a second copy.
pub fn inspect_pdf_document(bytes: &[u8], working_bytes: usize) -> Result<PdfInspection, PdfError> {
    inspect_pdf_document_with_password(bytes, None, working_bytes)
}

/// Check the input credential and expose the file's effective permission flags.
pub fn inspect_pdf_document_with_password(
    bytes: &[u8],
    password: Option<&str>,
    working_bytes: usize,
) -> Result<PdfInspection, PdfError> {
    let (document, permissions) = protection::load_authenticated(bytes, password, working_bytes)?;
    let ids = page_tree::source_pages(&document, page_tree::page_root(&document)?)?;
    let outline = outline::read_outline(&document, &ids)?;
    let links = links::read_links(&document, &ids)?;
    let annotations = annotation::read_annotations(&document, &ids)?;
    let (fields, form_submission) = form::inspect_forms(&document, &ids)?;
    let mut edges = vec![None; ids.len()];
    let (content_objects, native_content_import_incomplete) =
        content_objects::read_editable_inventory(&document, &ids, working_bytes, Some(&mut edges))?;
    let ocr_pages = ids
        .iter()
        .enumerate()
        .filter_map(|(index, &page)| ocr::has_ocr_layer(&document, page).then_some(index))
        .collect();
    let page_labels =
        crate::document::page_labels::display_labels(&document, ids.len(), working_bytes / 8);
    let mut counts = vec![(0, 0); ids.len()];
    for item in &annotations { counts[item.source_index].1 += 1; }
    for item in &content_objects { counts[item.source_index].0 += 1; }
    let element_stacks = ids.iter().zip(counts).map(|(&id, (objects, notes))| {
        content_objects::element_stack(&document, id)
            .filter(|stack| content_objects::valid_element_stack(stack, Some(objects), Some(notes)))
            .map(str::to_owned)
    }).collect();
    let pages = ids
        .into_iter()
        .map(|page| page_tree::page_geometry(&document, page))
        .collect::<Result<Vec<_>, _>>()?;
    let mut information = information(&document, bytes.len(), permissions, ocr_pages, page_labels)?;
    information.native_content_import_incomplete = native_content_import_incomplete;
    if edges.iter().any(Option::is_some) {
        information.native_paint_edges = edges;
    }
    Ok(PdfInspection {
        pages,
        element_stacks,
        outline,
        links,
        annotations,
        fields,
        form_submission,
        content_objects,
        information,
    })
}
