use std::collections::BTreeSet;

use lopdf::{Dictionary, Document, Object, ObjectId};
use serde::Serialize;

use crate::document::page_tree::{self, PdfError};
use crate::navigation::destination::PdfDestination;
use crate::navigation::outline::Destinations;

const MAX_LINKS: usize = 16_000;
const MAX_LINK_BYTES: usize = 2 * 1024 * 1024;
const MAX_URL_BYTES: usize = 4096;

#[derive(Debug, Serialize)]
#[serde(
    tag = "kind",
    rename_all = "camelCase",
    rename_all_fields = "camelCase"
)]
#[non_exhaustive]
pub enum PdfLinkTarget {
    Page {
        source_index: usize,
        #[serde(skip_serializing_if = "Option::is_none")]
        destination: Option<PdfDestination>,
    },
    Named {
        name: &'static str,
    },
    Uri {
        url: String,
        base_url: Option<String>,
    },
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct PdfNativeLink {
    pub id: String,
    pub source_index: usize,
    pub ordinal: usize,
    /// Unrotated coordinates relative to the visible box, y increasing up.
    pub bounds: [f64; 4],
    /// The full native rectangle is needed to re-clip a translated appearance.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub unclipped_bounds: Option<[f64; 4]>,
    /// Perimeter vertices relative to the unrotated visible box (before clipping).
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub quads: Vec<[f64; 8]>,
    pub target: PdfLinkTarget,
}

pub(crate) fn named_navigation(document: &Document, action: &Dictionary) -> Option<&'static str> {
    if action.get_deref(b"S", document).ok()?.as_name().ok()? != b"Named" {
        return None;
    }
    match action.get_deref(b"N", document).ok()?.as_name().ok()? {
        b"FirstPage" => Some("first"),
        b"LastPage" => Some("last"),
        b"NextPage" => Some("next"),
        b"PrevPage" => Some("previous"),
        _ => None,
    }
}

fn target(
    document: &Document,
    link: &Dictionary,
    destinations: &Destinations<'_>,
    base_url: Option<&str>,
    pages: &[ObjectId],
) -> Option<PdfLinkTarget> {
    if let Some(source_index) = destinations.index(link) {
        return Some(PdfLinkTarget::Page {
            source_index,
            destination: destinations.view(link, pages),
        });
    }
    if link
        .get_deref(b"Dest", document)
        .is_ok_and(|value| !matches!(value, Object::Null))
    {
        return None;
    }
    let action = link.get_deref(b"A", document).ok()?.as_dict().ok()?;
    match action.get_deref(b"S", document).ok()?.as_name().ok()? {
        b"URI" => {
            let value = action.get_deref(b"URI", document).ok()?;
            if value.as_str().ok()?.len() > MAX_URL_BYTES {
                return None;
            }
            let url = lopdf::decode_text_string(value).ok()?;
            if url.trim().is_empty() || url.chars().any(char::is_control) {
                return None;
            }
            Some(PdfLinkTarget::Uri {
                url,
                base_url: base_url.map(str::to_owned),
            })
        }
        b"Named" => {
            let name = named_navigation(document, action)?;
            Some(PdfLinkTarget::Named { name })
        }
        _ => None,
    }
}

pub(crate) fn document_base_url(catalog: &Dictionary, document: &Document) -> Option<String> {
    catalog
        .get_deref(b"URI", document)
        .ok()
        .and_then(|uri| uri.as_dict().ok())
        .and_then(|uri| uri.get_deref(b"Base", document).ok())
        .filter(|value| {
            value
                .as_str()
                .is_ok_and(|bytes| bytes.len() <= MAX_URL_BYTES)
        })
        .and_then(|value| lopdf::decode_text_string(value).ok())
        .filter(|value| {
            value.len() <= MAX_URL_BYTES
                && !value.trim().is_empty()
                && !value.chars().any(char::is_control)
        })
}

/// Read Link activation regions; also accept the common text-markup Z ordering.
fn link_quads(
    document: &Document,
    annotation: &Dictionary,
    rect: [f64; 4],
    visible: [f64; 4],
    bytes: &mut usize,
) -> Result<Vec<[f64; 8]>, PdfError> {
    let Ok(coords) = annotation
        .get_deref(b"QuadPoints", document)
        .and_then(Object::as_array)
    else {
        return Ok(Vec::new());
    };
    if coords.len() % 8 != 0 {
        return Ok(Vec::new());
    }
    // Charge inspected coordinates even when a later vertex invalidates the whole array.
    // Repeated annotations can share a single indirect QuadPoints array.
    let cost = coords
        .len()
        .checked_mul(std::mem::size_of::<f64>())
        .ok_or(PdfError::Limit)?;
    *bytes = bytes
        .checked_add(cost)
        .filter(|total| *total <= MAX_LINK_BYTES)
        .ok_or(PdfError::Limit)?;
    let [left, bottom, right, top] = visible;
    let mut quads = Vec::new();
    for eight in coords.chunks_exact(8) {
        let mut q = [0.0; 8];
        for (i, object) in eight.iter().enumerate() {
            let Ok(n) = document
                .dereference(object)
                .and_then(|(_, v)| v.as_float_f64())
            else {
                return Ok(Vec::new());
            };
            let axis = i % 2;
            if !n.is_finite() || n < rect[axis] || n > rect[axis + 2] {
                return Ok(Vec::new());
            }
            q[i] = if axis == 0 {
                (n - left) / (right - left)
            } else {
                (n - bottom) / (top - bottom)
            };
        }
        if !convex_perimeter(&q) {
            q.swap(4, 6);
            q.swap(5, 7);
            if !convex_perimeter(&q) {
                return Ok(Vec::new());
            }
        }
        quads.push(q);
    }
    Ok(quads)
}

fn convex_perimeter(q: &[f64; 8]) -> bool {
    let turns = [0, 2, 4, 6].map(|a| {
        let b = (a + 2) % 8;
        let c = (a + 4) % 8;
        (q[b] - q[a]) * (q[c + 1] - q[b + 1]) - (q[b + 1] - q[a + 1]) * (q[c] - q[b])
    });
    turns.iter().all(|&t| t > 0.0) || turns.iter().all(|&t| t < 0.0)
}

/// Read native Link annotations with the same crop-box coordinate convention
/// as ONLYOFFICE 17bd0351 core/PdfFile/PdfReader.cpp GetLinks and GetAnnotations.
pub(crate) fn read_links(
    document: &Document,
    pages: &[ObjectId],
) -> Result<Vec<PdfNativeLink>, PdfError> {
    let catalog = document.catalog()?;
    let destinations = Destinations::new(document, catalog, pages)?;
    let base_url = document_base_url(catalog, document);
    let mut links = Vec::new();
    let mut ids = BTreeSet::new();
    let mut bytes = 0usize;
    for (source_index, &page) in pages.iter().enumerate() {
        let dictionary = document.get_dictionary(page)?;
        let Ok(annotations) = dictionary
            .get_deref(b"Annots", document)
            .and_then(Object::as_array)
        else {
            continue;
        };
        let [left, bottom, right, top] = page_tree::visible_page_box(document, page)?;
        for (ordinal, annotation) in annotations.iter().enumerate() {
            let Ok((_, resolved)) = document.dereference(annotation) else {
                continue;
            };
            let Ok(annotation) = resolved.as_dict() else {
                continue;
            };
            if annotation
                .get_deref(b"Subtype", document)
                .and_then(Object::as_name)
                .ok()
                != Some(b"Link".as_slice())
            {
                continue;
            }
            let flags = annotation
                .get_deref(b"F", document)
                .and_then(Object::as_i64)
                .unwrap_or(0);
            if flags & (1 | 2 | 32) != 0 {
                continue;
            }
            let Some(target) = target(
                document,
                annotation,
                &destinations,
                base_url.as_deref(),
                pages,
            ) else {
                continue;
            };
            let Ok(rectangle) = annotation.get(b"Rect") else {
                continue;
            };
            let Ok([x1, y1, x2, y2]) = page_tree::box_coordinates(document, rectangle) else {
                continue;
            };
            let width = right - left;
            let height = top - bottom;
            if width <= 0.0 || height <= 0.0 {
                continue;
            }
            let full = [
                (x1 - left) / width,
                (y1 - bottom) / height,
                (x2 - left) / width,
                (y2 - bottom) / height,
            ];
            if !full.iter().all(|v| v.is_finite()) {
                continue;
            }
            let bounds = full.map(|v| v.clamp(0.0, 1.0));
            if bounds[0] >= bounds[2] || bounds[1] >= bounds[3] {
                continue;
            }
            let unclipped_bounds = (bounds != full).then_some(full);
            if unclipped_bounds.is_some() {
                bytes = bytes.saturating_add(std::mem::size_of::<[f64; 4]>());
            }
            if let PdfLinkTarget::Uri { url, base_url } = &target {
                bytes += url.len() + base_url.as_ref().map_or(0, String::len);
            }
            if links.len() >= MAX_LINKS || bytes > MAX_LINK_BYTES {
                return Err(PdfError::Limit);
            }
            let quads = link_quads(
                document,
                annotation,
                [x1, y1, x2, y2],
                [left, bottom, right, top],
                &mut bytes,
            )?;
            let mut id = annotation
                .get_deref(b"NM", document)
                .ok()
                .filter(|value| value.as_str().is_ok_and(|name| name.len() <= 256))
                .and_then(|value| lopdf::decode_text_string(value).ok())
                .filter(|name| valid_authored_id(name))
                .unwrap_or_else(|| format!("link-{source_index}-{ordinal}"));
            if !ids.insert(id.clone()) {
                let root = format!("native-link-{source_index}-{ordinal}");
                id.clone_from(&root);
                let mut duplicate = 0;
                while !ids.insert(id.clone()) {
                    duplicate += 1;
                    id = format!("{root}-{duplicate}");
                }
            }
            links.push(PdfNativeLink {
                id,
                source_index,
                ordinal,
                bounds,
                unclipped_bounds,
                quads,
                target,
            });
        }
    }
    Ok(links)
}

fn valid_authored_id(value: &str) -> bool {
    let matches =
        |value: &str| !value.is_empty() && value.bytes().all(|byte| byte.is_ascii_digit());
    if let Some(suffix) = value.strip_prefix("office-link-") {
        return matches(suffix);
    }
    let Some(suffix) = value
        .strip_prefix("link-")
        .or_else(|| value.strip_prefix("native-link-"))
    else {
        return false;
    };
    let fields = suffix.split('-').collect::<Vec<_>>();
    (fields.len() == 2 || value.starts_with("native-link-") && fields.len() == 3)
        && fields.into_iter().all(matches)
}
