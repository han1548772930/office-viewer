//! Canonical PDF snapshots share the existing unit journal and media store.

use std::collections::{BTreeMap, BTreeSet};

use rusqlite::{Connection, OptionalExtension, params};
use serde_json::Value;

use crate::error::{ApiError, Result};
use crate::protocol::{Path, Segment};
use crate::store;

const MAX_PAGES: usize = 4_000;
const MAX_IMAGES: usize = 10_000;
const ANNOTATION_COLLECTIONS: [&str; 2] = ["annotations", "removedAnnotations"];

pub(crate) fn annotation_path(path: &[Segment]) -> bool {
    matches!(path, [Segment::Key(pages), Segment::Id(_) | Segment::Index(_), Segment::Key(collection), ..]
        if pages == "pages" && ANNOTATION_COLLECTIONS.contains(&collection.as_str()))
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
    for (page_id, page) in previous {
        let Some(candidate) = next.get(page_id) else {
            continue;
        };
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
                        | "textEdits"
                        | "formValues"
                        | "contentObjects"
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
        let original = page
            .get("sourceIndex")
            .ok_or_else(|| ApiError::invalid("A PDF page needs a source index or null."))?;
        if !original.is_null() && (!has_source || !source_indices.insert(source_index(original)?)) {
            return Err(ApiError::invalid(
                "A PDF source page must exist and may only appear once.",
            ));
        }
        if let Some(index) = page.get("blankFrameSourceIndex") {
            if !has_source || !original.is_null() {
                return Err(ApiError::invalid(
                    "Only a blank page can inherit a native PDF frame.",
                ));
            }
            source_index(index)?;
        }
        for key in [
            "links",
            "removedLinks",
            "annotations",
            "removedAnnotations",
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
                if matches!(key, "removedLinks" | "removedAnnotations")
                    && !object.as_object().is_some_and(|fields| fields.len() == 1)
                {
                    return Err(ApiError::invalid(
                        "A removed PDF element requires only its identity.",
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
                    if !asset_ids.contains(asset) {
                        return Err(ApiError::invalid(
                            "A PDF image object has no retained media.",
                        ));
                    }
                    used_assets.insert(asset);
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
