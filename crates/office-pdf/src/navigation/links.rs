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
    pub target: PdfLinkTarget,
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
            let name = match action.get_deref(b"N", document).ok()?.as_name().ok()? {
                b"FirstPage" => "first",
                b"LastPage" => "last",
                b"NextPage" => "next",
                b"PrevPage" => "previous",
                _ => return None,
            };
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
    let mut bytes = 0;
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
            let bounds = [
                ((x1 - left) / width).max(0.0),
                ((y1 - bottom) / height).max(0.0),
                ((x2 - left) / width).min(1.0),
                ((y2 - bottom) / height).min(1.0),
            ];
            if bounds[0] >= bounds[2] || bounds[1] >= bounds[3] {
                continue;
            }
            if let PdfLinkTarget::Uri { url, base_url } = &target {
                bytes += url.len() + base_url.as_ref().map_or(0, String::len);
            }
            if links.len() >= MAX_LINKS || bytes > MAX_LINK_BYTES {
                return Err(PdfError::Limit);
            }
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
