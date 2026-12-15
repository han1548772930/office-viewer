//! Canonical PDF snapshots share the existing unit journal and media store.

use std::collections::{BTreeMap, BTreeSet};

use rusqlite::{Connection, OptionalExtension, params};
use serde_json::Value;

use crate::error::{ApiError, Result};
use crate::protocol::{Path, Segment};
use crate::store;

const MAX_PAGES: usize = 4_000;
const MAX_AUTHORED_LINKS: usize = 4_000;
const MAX_IMAGES: usize = 512;
const MAX_PAGE_CONTENT_OBJECTS: usize = 512;
const ANNOTATION_COLLECTIONS: [&str; 3] = ["annotations", "removedAnnotations", "annotationOrder"];

fn valid_pdf_link_id(id: &str) -> bool {
    let numeric = |part: &str| !part.is_empty() && part.bytes().all(|b| b.is_ascii_digit());
    if id.len() > 256 {
        return false;
    }
    if let Some(suffix) = id.strip_prefix("office-link-") {
        return numeric(suffix);
    }
    let native = id.strip_prefix("native-link-");
    let Some(suffix) = native.or_else(|| id.strip_prefix("link-")) else {
        return false;
    };
    let mut parts = suffix.split('-');
    parts.next().is_some_and(numeric)
        && parts.next().is_some_and(numeric)
        && parts.next().is_none_or(|part| native.is_some() && numeric(part))
        && parts.next().is_none()
}

fn valid_link_bounds(value: &Value) -> bool {
    let Some(bounds) = value.as_array() else { return false };
    let [left, bottom, right, top] = bounds.as_slice() else { return false };
    bounds.iter().all(|n| n.as_f64().is_some_and(|n| (0.0..=1.0).contains(&n)))
        && left.as_f64() < right.as_f64()
        && bottom.as_f64() < top.as_f64()
}

// Native page ordinals, original dimensions and actions are checked when the
// client inspects the bound PDF. The journal can check their reference pairs.
fn validate_page_links(page: &Value, native: bool, count: &mut usize) -> Result<()> {
    let mut removed = BTreeSet::new();
    for field in ["removedLinks", "links"] {
        let Some(values) = page.get(field) else { continue };
        let values = array(values)?;
        *count = count.saturating_add(values.len());
        if *count > MAX_AUTHORED_LINKS {
            return Err(ApiError::invalid("Too many authored PDF links."));
        }
        for link in values {
            let id = identity(&link["id"])?;
            if !valid_pdf_link_id(id) {
                return Err(ApiError::invalid("Invalid PDF link identity."));
            }
            if field == "removedLinks" {
                if !native || !removed.insert(id) {
                    return Err(ApiError::invalid("Invalid PDF source link reference."));
                }
                continue;
            }
            if !valid_link_bounds(&link["bounds"])
                || link.get("preserveSourceTarget").is_some_and(|flag| {
                    flag.as_bool() != Some(true) || !removed.contains(id)
                })
            {
                return Err(ApiError::invalid("Invalid PDF link placement or replacement."));
            }
            let target = &link["target"];
            let valid = match target["kind"].as_str() {
                Some("named") => matches!(
                    target["name"].as_str(),
                    Some("first" | "last" | "previous" | "next")
                ),
                Some("page") => target["pageId"].as_str().is_some_and(|id| {
                    !id.trim().is_empty() && id.encode_utf16().count() <= 1024
                }),
                Some("uri") => target["url"].as_str().is_some_and(|url| {
                    url.encode_utf16().count() <= 4096
                        && !url.bytes().any(|b| b.is_ascii_control())
                        && url.split_once(':').is_some_and(|(scheme, rest)| {
                            !rest.trim().is_empty() && ["https", "http", "mailto", "tel"]
                                .iter().any(|allowed| scheme.eq_ignore_ascii_case(allowed))
                        })
                }),
                _ => false,
            };
            if !valid {
                return Err(ApiError::invalid("Invalid PDF link target."));
            }
        }
    }
    Ok(())
}

fn valid_icon_envelope(page: &Value, stamp: &Value, frame: &Value) -> bool {
    let (Some(mut width), Some(mut height)) = (page["width"].as_f64(), page["height"].as_f64()) else {
        return false;
    };
    match stamp["rotation"].as_i64() {
        Some(90 | 270) => std::mem::swap(&mut width, &mut height),
        Some(0 | 180) => (),
        _ => return false,
    }
    if !valid_link_bounds(&stamp["bounds"]) || !valid_link_bounds(&frame["bounds"]) {
        return false;
    }
    let [l, t, r, b] = [0usize, 1, 2, 3].map(|i| frame["bounds"][i].as_f64().unwrap_or(f64::NAN));
    let angle = frame["angle"].as_f64().unwrap_or(f64::NAN).to_radians();
    let (sin, cos) = angle.sin_cos();
    let dx = (r - l) * cos.abs() + (b - t) * sin.abs() * height / width;
    let dy = (b - t) * cos.abs() + (r - l) * sin.abs() * width / height;
    [l + r - dx, t + b - dy, l + r + dx, t + b + dy]
        .into_iter().enumerate().all(|(i, expected)| {
            stamp["bounds"][i].as_f64().is_some_and(|v| (expected / 2.0 - v).abs() <= 1e-7)
        })
}

fn valid_annotation_paint(paint: &Value) -> bool {
    let unit = |value: &Value| value.as_f64().is_some_and(|v| (0.0..=1.0).contains(&v));
    let length = |value: &Value| value.as_f64().is_some_and(|v| (0.0..=1e6).contains(&v));
    let style = &paint["style"];
    paint["inheritOpacity"].is_boolean()
        && paint.as_object().is_some_and(|fields| fields.keys().all(|field| {
            matches!(field.as_str(), "color" | "style" | "inheritOpacity")
        }))
        && paint.get("color").is_none_or(|value| {
            value.as_array().is_some_and(|rgb| rgb.len() == 3 && rgb.iter().all(unit))
        })
        && style.as_object().is_some_and(|fields| fields.len() == 6)
        && unit(&style["opacity"])
        && length(&style["dashPhase"])
        && style["miterLimit"].as_f64().is_some_and(|v| (1.0..=1e6).contains(&v))
        && matches!(style["lineCap"].as_str(), Some("butt" | "round" | "square"))
        && matches!(style["lineJoin"].as_str(), Some("miter" | "round" | "bevel"))
        && style["dash"].as_array().is_some_and(|dash| {
            dash.len() <= 32 && dash.iter().all(length)
                && (dash.is_empty() || dash.iter().any(|n| n.as_f64().is_some_and(|v| v > 0.0)))
        })
}

pub(crate) fn annotation_path(path: &[Segment]) -> bool {
    matches!(path, [Segment::Key(pages), Segment::Id(_) | Segment::Index(_), Segment::Key(collection), ..]
        if pages == "pages" && ANNOTATION_COLLECTIONS.contains(&collection.as_str()))
}

pub(crate) fn element_stack_path(path: &[Segment]) -> bool {
    matches!(path, [Segment::Key(pages), Segment::Id(_) | Segment::Index(_), Segment::Key(key), ..]
        if pages == "pages" && key == "elementStack")
}

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum ProjectionOwner {
    Content,
    Annotation,
}

fn layer_slots(page: &Value) -> Option<Vec<(u8, &str)>> {
    let blank = page.get("sourceIndex")?.is_null();
    if !blank && (!page["sourceContentObjectIds"].is_array() || !page["contentObjects"].is_array()
        || !page["annotationOrder"].is_array()) {
        return None;
    }
    let ids = |key: &str| -> Option<Vec<&str>> {
        let Some(values) = page.get(key) else { return Some(Vec::new()) };
        let mut seen = BTreeSet::new();
        values.as_array()?.iter()
            .filter(|item| key != "annotations" || item.get("reviewState").is_none())
            .map(|item| {
                let id = item.get("id")?.as_str()?;
                (!id.is_empty() && seen.insert(id)).then_some(id)
            }).collect()
    };
    let objects = ids("contentObjects")?;
    let authors = ids("annotations")?;
    let notes = if page.get("annotationOrder").is_some() {
        let ordered = ids("annotationOrder")?;
        let known: BTreeSet<_> = ordered.iter().copied().collect();
        if blank && ordered.len() != authors.len() || authors.iter().any(|id| !known.contains(id)) {
            return None;
        }
        ordered
    } else {
        authors
    };
    let Some(stack) = page.get("elementStack") else {
        return Some(objects.into_iter().map(|id| (b'C', id))
            .chain(notes.into_iter().map(|id| (b'A', id))).collect());
    };
    let stack = stack.as_str()?;
    if stack.len() != objects.len() + notes.len() {
        return None;
    }
    let mut objects = objects.into_iter();
    let mut notes = notes.into_iter();
    stack.bytes().map(|slot| match slot {
        b'C' => Some((slot, objects.next()?)),
        b'A' => Some((slot, notes.next()?)),
        _ => None,
    }).collect()
}

/// Only the changed layer owns a pure insertion/deletion. Reordering even one
/// pair of surviving elements needs both grants. Missing source data fails closed.
pub(crate) fn stack_projection_owner(before: &Value, after: &Value, path: &[Segment]) -> Option<ProjectionOwner> {
    if path.len() != 3 || !element_stack_path(path) || before["source"] != after["source"] {
        return None;
    }
    let old = crate::mutations::read(before, &path[..2]).ok()?;
    let new = crate::mutations::read(after, &path[..2]).ok()?;
    if old["id"] != new["id"] || old["sourceIndex"] != new["sourceIndex"] {
        return None;
    }
    let mut short = layer_slots(old)?;
    let mut long = layer_slots(new)?;
    if short.len() > long.len() {
        std::mem::swap(&mut short, &mut long);
    }
    let retained: BTreeSet<_> = short.iter().copied().collect();
    let mut removed = None;
    let mut order = short.into_iter();
    for item in long {
        if retained.contains(&item) {
            if order.next()? != item {
                return None;
            }
        } else if removed.replace(item.0).is_some_and(|previous| previous != item.0) {
            return None;
        }
    }
    if order.next().is_some() {
        return None;
    }
    Some(if removed? == b'C' { ProjectionOwner::Content } else { ProjectionOwner::Annotation })
}

pub(crate) fn changes_page_owner(path: &[Segment]) -> bool {
    matches!(path.first(), Some(Segment::Key(pages)) if pages == "pages") && path.len() < 3
}

fn identified(value: &Value) -> BTreeMap<&str, &Value> {
    value
        .as_array()
        .into_iter()
        .flatten()
        .filter_map(|entry| {
            entry
                .get("id")
                .and_then(Value::as_str)
                .map(|id| (id, entry))
        })
        .collect()
}

/// Annotation changes on existing pages still carry Comment permissions when
/// the submitted mutation replaces their owning page or page list.
pub(crate) fn replaced_annotations(before: &Value, after: &Value) -> Vec<Path> {
    let previous = identified(&before["pages"]);
    let next = identified(&after["pages"]);
    let mut paths = Vec::new();
    for (page_id, candidate) in next {
        let original = previous.get(page_id);
        if original.and_then(|page| page.get("elementStack")) != candidate.get("elementStack") {
            paths.push(vec![Segment::Key("pages".into()), Segment::Id(page_id.into()), Segment::Key("elementStack".into())]);
        }
        let Some(page) = original else { continue };
        for collection in ANNOTATION_COLLECTIONS {
            let old_items = identified(&page[collection]);
            let new_items = identified(&candidate[collection]);
            let order_changed = old_items == new_items && page[collection] != candidate[collection];
            let ids: BTreeSet<_> = old_items.keys().chain(new_items.keys()).collect();
            for id in ids {
                if order_changed || old_items.get(id) != new_items.get(id) {
                    paths.push(vec![
                        Segment::Key("pages".into()),
                        Segment::Id(page_id.into()),
                        Segment::Key(collection.into()),
                        Segment::Id((*id).into()),
                    ]);
                }
            }
        }
    }
    paths
}

pub(crate) const VISIBLE_MEDIA: &str = "(m.owner_id=?2 OR m.media_id NOT LIKE 'pdf-%' OR NOT EXISTS(SELECT 1 FROM units u WHERE u.unit_id=m.unit_id AND u.kind='pdf') OR EXISTS(
    SELECT 1 FROM snapshots s WHERE s.unit_id=m.unit_id AND (json_extract(s.model,'$.source.mediaId')=m.media_id OR EXISTS(
        SELECT 1 FROM json_each(s.model,'$.imageAssets') i WHERE json_extract(i.value,'$.reference.mediaId')=m.media_id))))";

fn dimension(value: &Value) -> bool {
    value
        .as_f64()
        .is_some_and(|value| value.is_finite() && value > 0.0)
}

fn identity(value: &Value) -> Result<&str> {
    let value = value
        .as_str()
        .ok_or_else(|| ApiError::invalid("PDF identity is missing."))?;
    store::id(value)?;
    Ok(value)
}

fn source_index(value: &Value) -> Result<u64> {
    value
        .as_u64()
        .filter(|value| *value < MAX_PAGES as u64)
        .ok_or_else(|| ApiError::invalid("A PDF source page index is out of range."))
}

fn media<'doc>(value: &'doc Value, unit: &str) -> Result<(&'doc str, &'doc str, u64)> {
    let valid_shape = value.as_object().is_some_and(|fields| fields.len() == 4);
    let sha256 = value["sha256"].as_str().filter(|value| {
        value.len() == 64
            && value
                .bytes()
                .all(|byte| byte.is_ascii_digit() || matches!(byte, b'a'..=b'f'))
    });
    let size = value["size"]
        .as_u64()
        .filter(|size| *size > 0 && *size <= u64::from(u32::MAX));
    if let (true, Some(sha256), Some(size)) = (
        valid_shape && value["unitId"].as_str() == Some(unit),
        sha256,
        size,
    ) {
        return Ok((identity(&value["mediaId"])?, sha256, size));
    }
    Err(ApiError::invalid(
        "A PDF media reference does not belong to its snapshot.",
    ))
}

fn image_mime(format: &Value) -> Result<&'static str> {
    match format.as_str() {
        Some("avif") => Ok("image/avif"),
        Some("bmp") => Ok("image/bmp"),
        Some("gif") => Ok("image/gif"),
        Some("png") => Ok("image/png"),
        Some("jpeg") => Ok("image/jpeg"),
        Some("webp") => Ok("image/webp"),
        _ => Err(ApiError::invalid("Unknown PDF image format.")),
    }
}

fn array(value: &Value) -> Result<&[Value]> {
    value
        .as_array()
        .map(Vec::as_slice)
        .ok_or_else(|| ApiError::invalid("A PDF snapshot requires its page and image arrays."))
}

fn is_native_pdf_image_asset(asset: &str) -> bool {
    let Some((object, generation)) = asset
        .strip_prefix("native-image-")
        .and_then(|value| value.split_once('g'))
    else {
        return false;
    };
    object.bytes().all(|byte| byte.is_ascii_digit())
        && generation.bytes().all(|byte| byte.is_ascii_digit())
        && object.parse::<u32>().is_ok_and(|value| value > 0)
        && generation.parse::<u16>().is_ok()
}

pub(crate) fn validate(model: &Value, unit: &str) -> Result<()> {
    let root = model
        .as_object()
        .ok_or_else(|| ApiError::invalid("Invalid PDF snapshot."))?;
    if root.keys().any(|key| {
        !matches!(
            key.as_str(),
            "id" | "kind" | "version" | "name" | "source" | "pages" | "paperSize" | "imageAssets"
        )
    }) || model["version"].as_u64() != Some(1)
        || !model["name"]
            .as_str()
            .is_some_and(|name| !name.trim().is_empty() && name.len() <= 16_384)
        || !root.contains_key("source")
    {
        return Err(ApiError::invalid("Invalid PDF snapshot fields or version."));
    }
    if let Some(paper) = model.get("paperSize")
        && (!paper.as_object().is_some_and(|fields| fields.len() == 2)
            || !dimension(&paper["width"])
            || !dimension(&paper["height"]))
    {
        return Err(ApiError::invalid("Invalid PDF unit paper size."));
    }
    let has_source = !model["source"].is_null();
    if has_source {
        media(&model["source"], unit)?;
    }
    let pages = array(&model["pages"])?;
    let assets = array(&model["imageAssets"])?;
    if pages.is_empty() || pages.len() > MAX_PAGES || assets.len() > MAX_IMAGES {
        return Err(ApiError::invalid(
            "PDF page or image count exceeds its bounds.",
        ));
    }

    let mut asset_ids = BTreeSet::new();
    for asset in assets {
        if !asset.as_object().is_some_and(|fields| fields.len() == 3)
            || !asset_ids.insert(identity(&asset["id"])?)
        {
            return Err(ApiError::invalid("PDF image identities must be unique."));
        }
        image_mime(&asset["format"])?;
        media(&asset["reference"], unit)?;
    }
    let mut page_ids = BTreeSet::new();
    let mut source_indices = BTreeSet::new();
    let mut authored_links = 0;
    let mut used_assets = BTreeSet::new();
    for page in pages {
        if !page.as_object().is_some_and(|fields| {
            fields.keys().all(|key| {
                matches!(
                    key.as_str(),
                    "id" | "sourceIndex"
                        | "blankFrameSourceIndex"
                        | "width"
                        | "height"
                        | "rotation"
                        | "links"
                        | "removedLinks"
                        | "annotations"
                        | "removedAnnotations"
                        | "annotationOrder"
                        | "elementStack"
                        | "textEdits"
                        | "textEditsBeforeObjects"
                        | "formValues"
                        | "contentObjects"
                        | "sourceContentObjectIds"
                )
            })
        }) || !page_ids.insert(identity(&page["id"])?)
            || !dimension(&page["width"])
            || !dimension(&page["height"])
            || !matches!(page["rotation"].as_i64(), Some(0 | 90 | 180 | 270))
        {
            return Err(ApiError::invalid(
                "Invalid PDF page identity, dimensions or rotation.",
            ));
        }
        if let Some(stack) = page.get("elementStack") {
            let stack = stack.as_str().ok_or_else(|| ApiError::invalid("Invalid PDF layer stack."))?;
            let matches_count = |key: &str, count: usize| {
                page.get(key).is_none_or(|items| items.as_array().is_some_and(|items| items.len() == count))
            };
            let blank = page.get("sourceIndex").is_some_and(Value::is_null);
            let objects = stack.bytes().filter(|byte| *byte == b'C').count();
            let notes = stack.len() - objects;
            let mut authored = identified(&page["annotations"]);
            authored.retain(|_, annotation| annotation.get("reviewState").is_none());
            let ordered = identified(&page["annotationOrder"]);
            if !stack.contains("AC") || objects > MAX_PAGE_CONTENT_OBJECTS || notes > 1024
                || authored.len() > notes
                || page.get("annotationOrder").is_some() && authored.keys().any(|id| !ordered.contains_key(id))
                || !stack.bytes().all(|byte| matches!(byte, b'C' | b'A'))
                || !matches_count("contentObjects", objects) || !matches_count("annotationOrder", notes)
                || blank && (page.get("contentObjects").is_none() || page.get("annotations").is_none()
                    || authored.len() != notes) {
                return Err(ApiError::invalid("Invalid PDF layer stack."));
            }
        }
        let original = page
            .get("sourceIndex")
            .ok_or_else(|| ApiError::invalid("A PDF page needs a source index or null."))?;
        if !original.is_null() && (!has_source || !source_indices.insert(source_index(original)?)) {
            return Err(ApiError::invalid(
                "A PDF source page must exist and may only appear once.",
            ));
        }
        validate_page_links(page, !original.is_null(), &mut authored_links)?;
        if let Some(index) = page.get("blankFrameSourceIndex") {
            if !has_source || !original.is_null() {
                return Err(ApiError::invalid(
                    "Only a blank page can inherit a native PDF frame.",
                ));
            }
            source_index(index)?;
        }
        let mut source_objects = BTreeSet::new();
        if let Some(ids) = page.get("sourceContentObjectIds") {
            let ids = array(ids)?;
            if ids.len() > MAX_PAGE_CONTENT_OBJECTS || original.is_null() && !ids.is_empty() {
                return Err(ApiError::invalid("Invalid PDF source content identities."));
            }
            for id in ids {
                if !source_objects.insert(identity(id)?) {
                    return Err(ApiError::invalid("Duplicate PDF source content identity."));
                }
            }
        }
        if let Some(before) = page.get("textEditsBeforeObjects")
            && (original.is_null()
                || page.get("sourceContentObjectIds").is_none()
                || !before.as_u64().is_some_and(|count| {
                    count > 0
                        && page["textEdits"]
                            .as_array()
                            .is_some_and(|edits| count <= edits.len() as u64)
                }))
        {
            return Err(ApiError::invalid("Invalid PDF source text edit prefix."));
        }
        if let Some(edits) = page["textEdits"].as_array() {
            let before = page["textEditsBeforeObjects"].as_u64().unwrap_or_else(|| {
                if page.get("sourceContentObjectIds").is_none() {
                    edits.len() as u64
                } else {
                    0
                }
            });
            if edits.iter().enumerate().any(|(index, edit)| {
                edit.get("unmanagedSourceOnly").is_some_and(|scope| {
                    scope.as_bool() != Some(true)
                        || (index as u64) < before
                        || original.is_null()
                        || edit.get("occurrence").is_some()
                }) || edit.get("joinAdjacentShows").is_some_and(|flag| {
                    flag.as_bool() != Some(true)
                        || (edit["unmanagedSourceOnly"].as_bool() != Some(true)
                            && !matches!(edit["occurrence"].as_u64(), Some(0..=15_999)))
                }) || edit.get("joinFontChanges").is_some_and(|flag| {
                    flag.as_bool() != Some(true)
                        || edit["joinAdjacentShows"].as_bool() != Some(true)
                }) || edit.get("joinTextStyles").is_some_and(|flag| {
                    flag.as_bool() != Some(true) || edit["joinFontChanges"].as_bool() != Some(true)
                }) || edit.get("joinFormPaints").is_some_and(|flag| {
                    flag.as_bool() != Some(true)
                        || edit["joinTextStyles"].as_bool() != Some(true)
                        || edit.get("occurrence").is_none()
                })
            }) {
                return Err(ApiError::invalid("Invalid PDF source text edit scope."));
            }
        }
        let removed_notes = identified(&page["removedAnnotations"]);
        for key in [
            "links",
            "removedLinks",
            "annotations",
            "removedAnnotations",
            "annotationOrder",
            "formValues",
            "contentObjects",
        ] {
            let Some(items) = page.get(key) else {
                continue;
            };
            let mut ids = BTreeSet::new();
            for object in array(items)? {
                let id = identity(&object["id"])?;
                if !ids.insert(id) {
                    return Err(ApiError::invalid(
                        "PDF page author identities must be unique within their collection.",
                    ));
                }
                if matches!(key, "removedLinks" | "removedAnnotations" | "annotationOrder")
                    && !object.as_object().is_some_and(|fields| fields.len() == 1)
                {
                    return Err(ApiError::invalid(
                        "A PDF element reference requires only its identity.",
                    ));
                }
                if key == "formValues"
                    && (original.is_null()
                        || object["fieldId"].as_str() != Some(id)
                        || !matches!(
                            object["value"]["kind"].as_str(),
                            Some("text" | "button" | "choice")
                        ))
                {
                    return Err(ApiError::invalid(
                        "A PDF form value must identify a field on a native source page.",
                    ));
                }
                if key == "annotationOrder" && ids.len() > 1024 {
                    return Err(ApiError::invalid("Too many ordered PDF annotations."));
                }
                if matches!(key, "annotations" | "contentObjects")
                    && ["visible", "locked"].iter().any(|&field| {
                        object.get(field).is_some_and(|value| !value.is_boolean())
                    })
                {
                    return Err(ApiError::invalid("Invalid PDF element state."));
                }
                if key == "annotations" {
                    let custom_image = object["kind"] == "stamp" && object["stampName"] == "OfficeViewerCustomImage";
                    let imported = !original.is_null() && removed_notes.contains_key(id);
                    if let Some(asset) = object.get("stampImageAssetId") {
                        let asset = identity(asset)?;
                        if !custom_image || imported || !asset_ids.contains(asset)
                            || !object["stampDate"].is_null() || !object["parentId"].is_null()
                        {
                            return Err(ApiError::invalid("Invalid PDF stamp image reference."));
                        }
                        used_assets.insert(asset);
                    } else if custom_image && !imported {
                        return Err(ApiError::invalid("Missing PDF stamp image resource."));
                    }
                }
                if key == "annotations" && object.get("paint").is_some_and(|paint| {
                    matches!(object["kind"].as_str(), Some("text" | "stamp")) || !valid_annotation_paint(paint)
                }) {
                    return Err(ApiError::invalid("Invalid PDF annotation stroke."));
                }
                if key == "annotations" && let Some(frame) = object.get("frame") {
                    let valid_bounds = frame["bounds"].as_array().is_some_and(|bounds| {
                        bounds.len() == 4 && bounds.iter().all(|coordinate| {
                            coordinate.as_f64().is_some_and(|v| (0.0..=1.0).contains(&v))
                        }) && bounds[0].as_f64() < bounds[2].as_f64()
                            && bounds[1].as_f64() < bounds[3].as_f64()
                    });
                    if !valid_bounds || !frame["flipX"].is_boolean() || !frame["flipY"].is_boolean()
                        || !frame["angle"].as_f64().is_some_and(|angle| angle.abs() < 360.0)
                        || frame.as_object().is_none_or(|fields| fields.len() != 4)
                        || !object["parentId"].is_null()
                        || (matches!(object["kind"].as_str(), Some("text" | "stamp"))
                            && !valid_icon_envelope(page, object, frame))
                    {
                        return Err(ApiError::invalid("Invalid PDF annotation frame."));
                    }
                }
                if key == "annotations"
                    && !matches!(
                        object["kind"].as_str(),
                        Some(
                            "highlight"
                                | "underline"
                                | "strikeout"
                                | "squiggly"
                                | "ink"
                                | "text"
                                | "stamp"
                        )
                    )
                {
                    return Err(ApiError::invalid("Unknown authored PDF annotation type."));
                }
                if key == "contentObjects" && object["kind"] == "image" {
                    let asset = identity(&object["image"]["assetId"])?;
                    if object["image"].get("imageSourceType").is_some_and(|source| {
                        !matches!(source.as_str(), Some("URL" | "BASE64" | "UUID"))
                    }) {
                        return Err(ApiError::invalid("Invalid PDF image source type."));
                    }
                    if object["image"].get("opacity").is_some_and(|value| {
                        !value.as_f64().is_some_and(|alpha| (0.0..=1.0).contains(&alpha))
                    }) {
                        return Err(ApiError::invalid("Invalid PDF image opacity."));
                    }
                    if asset_ids.contains(asset) {
                        used_assets.insert(asset);
                    } else if !source_objects.contains(id)
                        || !id.starts_with("native-image-")
                        || !is_native_pdf_image_asset(asset)
                    {
                        return Err(ApiError::invalid(
                            "A PDF image object has no retained media.",
                        ));
                    }
                }
            }
        }
    }
    if asset_ids != used_assets {
        return Err(ApiError::invalid(
            "A PDF snapshot includes an unowned image asset.",
        ));
    }
    Ok(())
}

pub(crate) fn validate_bindings(connection: &Connection, unit: &str, model: &Value) -> Result<()> {
    if model["kind"] != "pdf" {
        return Ok(());
    }
    let mut statement = connection.prepare(
        "SELECT mime_type,sha256,length(bytes) FROM media WHERE unit_id=? AND media_id=?",
    )?;
    let mut check = |value: &Value, mime_type: &str| -> Result<()> {
        let (id, sha256, size) = media(value, unit)?;
        let stored = statement
            .query_row(params![unit, id], |row| {
                Ok((
                    row.get::<_, String>(0)?,
                    row.get::<_, String>(1)?,
                    crate::sqlite_numbers::unsigned(row, 2)?,
                ))
            })
            .optional()?;
        if !stored.is_some_and(|(mime, hash, stored_size)| {
            mime == mime_type && hash == sha256 && size == stored_size
        }) {
            return Err(ApiError::invalid(
                "A PDF resource does not match the confirmed unit media.",
            ));
        }
        Ok(())
    };
    if !model["source"].is_null() {
        check(&model["source"], "application/pdf")?;
    }
    for asset in array(&model["imageAssets"])? {
        check(&asset["reference"], image_mime(&asset["format"])?)?;
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use serde_json::json;

    use super::validate;

    #[test]
    fn only_pure_single_layer_projection_has_one_owner() {
        use super::{ProjectionOwner, Segment, stack_projection_owner};
        let before = json!({"pages":[{"id":"p", "sourceIndex":null,
            "contentObjects":[{"id":"body"}], "annotations":[{"id":"a"},{"id":"b"}], "elementStack":"ACA"}]});
        let notes = json!({"pages":[{"id":"p", "sourceIndex":null, "annotations":[{"id":"a"},{"id":"b"}]}]});
        let fewer = json!({"pages":[{"id":"p", "sourceIndex":null, "contentObjects":[{"id":"body"}], "annotations":[{"id":"b"}]}]});
        for key in [Segment::Id("p".into()), Segment::Index(0)] {
            let path = [Segment::Key("pages".into()), key, Segment::Key("elementStack".into())];
            for (next, owner) in [(&notes, ProjectionOwner::Content), (&fewer, ProjectionOwner::Annotation)] {
                assert_eq!(stack_projection_owner(&before, next, &path), Some(owner));
                assert_eq!(stack_projection_owner(next, &before, &path), Some(owner));
            }
            let mut moved = fewer.clone();
            moved["pages"][0]["elementStack"] = json!("AC");
            assert_eq!(stack_projection_owner(&before, &moved, &path), None);
            let mut missing = fewer.clone();
            missing["pages"][0]["annotations"][0]["id"] = json!("replacement");
            assert_eq!(stack_projection_owner(&before, &missing, &path), None);
        }
    }

    #[test]
    fn interleaving_requires_complete_blank_page_layers_and_valid_owners() {
        let model = json!({
            "id":"stack", "kind":"pdf", "version":1, "name":"Layers", "source":null, "imageAssets":[],
            "pages":[{"id":"p1", "sourceIndex":null, "width":360, "height":540, "rotation":0,
                "contentObjects":[{"id":"shape","kind":"rectangle"}],
                "annotations":[{"id":"note","kind":"text"}], "annotationOrder":[{"id":"note"}],
                "elementStack":"AC"}]
        });
        validate(&model, "stack").unwrap();
        let mut reviewed = model.clone();
        reviewed["pages"][0]["annotations"].as_array_mut().unwrap().push(json!({
            "id":"reply", "parentId":"note", "kind":"text", "reviewState":"completed"
        }));
        validate(&reviewed, "stack").unwrap();
        for invalid in ["ACC", "AAC", "CA", "A?C", ""] {
            let mut changed = model.clone();
            changed["pages"][0]["elementStack"] = json!(invalid);
            assert!(validate(&changed, "stack").is_err());
        }
        for key in ["contentObjects", "annotations"] {
            let mut missing = model.clone();
            missing["pages"][0].as_object_mut().unwrap().remove(key);
            assert!(validate(&missing, "stack").is_err());
        }
        let mut changed = model.clone();
        changed["pages"][0]["annotationOrder"][0]["id"] = json!("other");
        assert!(validate(&changed, "stack").is_err());
        let mut plain = model.clone();
        plain["pages"][0].as_object_mut().unwrap().remove("elementStack");
        for before in [plain, json!({"pages":[]})] {
            let paths = super::replaced_annotations(&before, &model);
            assert_eq!(paths.len(), 1);
            assert!(super::element_stack_path(&paths[0]));
        }
    }

    #[test]
    fn stamp_media_must_be_retained_by_an_image_stamp_or_a_content_image() {
        let model = json!({
            "id":"stamp", "kind":"pdf", "version":1, "name":"Review", "source":null,
            "imageAssets":[{"id":"seal", "format":"png", "reference":{
                "unitId":"stamp", "mediaId":"picture", "sha256":"a".repeat(64), "size":76}}],
            "pages":[{"id":"p1", "sourceIndex":null, "width":360, "height":540, "rotation":0,
                "annotations":[{"id":"mark","kind":"stamp","stampName":"OfficeViewerCustomImage","stampImageAssetId":"seal"}]}]
        });
        validate(&model, "stamp").unwrap();
        for (key, value) in [("kind", "text"), ("stampName", "SB_Draft"), ("stampImageAssetId", "missing")] {
            let mut changed = model.clone();
            changed["pages"][0]["annotations"][0][key] = json!(value);
            assert!(validate(&changed, "stamp").is_err());
        }
        let mut unowned = model.clone();
        unowned["pages"][0]["annotations"] = json!([]);
        assert!(validate(&unowned, "stamp").is_err());
        let mut missing = model;
        missing["imageAssets"] = json!([]);
        assert!(validate(&missing, "stamp").is_err());
    }

    #[test]
    fn source_backed_images_and_raw_prefix_share_the_canonical_pdf_snapshot() {
        let source_id = "native-image-s8g0r0-8";
        let model = json!({
            "id":"pdf-native", "kind":"pdf", "version":1, "name":"Native PDF",
            "source":{"unitId":"pdf-native", "mediaId":"pdf-source", "sha256":"a".repeat(64), "size":512},
            "imageAssets":[],
            "pages":[{"id":"page-1", "sourceIndex":0, "width":360, "height":540, "rotation":0,
                "sourceContentObjectIds":[source_id],
                "contentObjects":[{"id":source_id,"kind":"image","image":{"assetId":"native-image-6g0"}}],
                "textEdits":[
                    {"query":"before","replacement":"after","matchCase":true,"wholeWord":false,"expectedCount":1},
                    {"query":"raw","replacement":"updated","matchCase":true,"wholeWord":false,"expectedCount":1,"unmanagedSourceOnly":true,"joinAdjacentShows":true}
                ],
                "textEditsBeforeObjects":1
            }],
        });
        validate(&model, "pdf-native")
            .expect("an imported image reuses this unit's native PDF media");
        let mut invalid = model.clone();
        invalid["pages"][0]["textEdits"][0]["joinFontChanges"] = json!(true);
        assert!(
            validate(&invalid, "pdf-native").is_err(),
            "font joining requires a joined run"
        );
        invalid["pages"][0]["textEdits"][0]["joinAdjacentShows"] = json!(true);
        assert!(validate(&invalid, "pdf-native").is_err());
        invalid["pages"][0]["textEdits"][0]["occurrence"] = json!(0);
        validate(&invalid, "pdf-native").expect("joined ordinal in the source prefix");
        invalid["pages"][0]["textEdits"][0]["occurrence"] = json!(16_000);
        assert!(validate(&invalid, "pdf-native").is_err());
        let mut invalid = model.clone();
        invalid["pages"][0]["textEditsBeforeObjects"] = json!(2);
        assert!(
            validate(&invalid, "pdf-native").is_err(),
            "a raw edit scoped to unmanaged operations must follow the object plan"
        );
        let mut invalid = model.clone();
        invalid["pages"][0]["sourceContentObjectIds"] = json!([source_id, source_id]);
        assert!(
            validate(&invalid, "pdf-native").is_err(),
            "source operations cannot be declared twice"
        );
        let mut invalid = model;
        invalid["pages"][0]["contentObjects"][0]["image"]["assetId"] = json!("unbound");
        assert!(
            validate(&invalid, "pdf-native").is_err(),
            "unowned uploaded image references still fail"
        );
    }
}
