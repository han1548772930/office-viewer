//! ISO 32000-1 §12.5. Keep annotation removal opt-in and atomic with the page rewrite.

use std::collections::BTreeSet;
use std::mem;

use lopdf::{Dictionary, Document, Object, ObjectId};

use crate::document::page_boxes;
use crate::document::page_tree::{self, PdfError};
use crate::security::redaction::{self, PdfRedactionPage};

const MAX_ANNOTATIONS: usize = 32_768;
const MAX_INLINE_DEPTH: usize = 8;
const UNSUPPORTED: &str = "PDF redaction cannot verify an independent, unlocked annotation";

// Use the original f64 page coordinates for authorization. Rendering rounds to f32 and
// expands hit rectangles, neither of which should authorize a partial deletion.
fn covered(page: &PdfRedactionPage, geometry: [f64; 4], bounds: [f64; 4]) -> bool {
    let [left, bottom, right, top] = bounds;
    if left >= right || bottom >= top {
        return false;
    }
    let mut areas = Vec::new();
    for mark in &page.regions {
        let start = page_boxes::user_point(geometry, page.rotation, [mark.x, mark.y]);
        let end = page_boxes::user_point(
            geometry, page.rotation, [mark.x + mark.width, mark.y + mark.height],
        );
        let [l, b, r, t] = page_boxes::enclosing(start, end);
        if mark.text_selection {
            if left < r && l < right && bottom < t && b < top {
                return false;
            }
        } else if left < r && l < right && bottom < t && b < top {
            areas.push([l, b, r, t]);
        }
    }
    redaction::fully_covered(bounds, &areas)
}

pub(super) fn plan(
    document: &Document,
    id: ObjectId,
    page: &PdfRedactionPage,
    geometry: [f64; 4],
    retired: &mut BTreeSet<ObjectId>,
    mut budget: usize,
    intersects: impl Fn([f64; 4]) -> Result<bool, PdfError>,
) -> Result<Option<Vec<Object>>, PdfError> {
    let dictionary = document.get_dictionary(id)?;
    let Ok(source) = dictionary.get(b"Annots") else { return Ok(None) };
    let annotations = document.dereference(source)?.1.as_array()?;
    if annotations.len() > MAX_ANNOTATIONS {
        return Err(PdfError::Limit);
    }
    let mut removed = BTreeSet::new();
    for entry in annotations {
        let annotation = document.dereference(entry)?.1.as_dict()?;
        let bounds = page_tree::box_coordinates(document, annotation.get(b"Rect")?)?;
        if !intersects(bounds)? {
            continue;
        }
        if !page.remove_covered_annotations || !covered(page, geometry, bounds) {
            return Err(PdfError::Invalid("PDF redaction intersects an annotation"));
        }
        // Require one stable indirect identity, even when an array contains aliases.
        let reference = entry.as_reference()?;
        if dictionary.has(b"OfficeViewerElementStack")
            || !matches!(document.objects.get(&reference), Some(Object::Dictionary(_)))
            || !removed.insert(reference) || !retired.insert(reference)
        {
            return Err(PdfError::Invalid(UNSUPPORTED));
        }
    }
    if removed.is_empty() {
        return Ok(None);
    }
    let mut resolved = BTreeSet::new();
    for &reference in &removed {
        let annotation = document.get_dictionary(reference)?;
        validate(document, id, annotation, retired, &mut budget)?;
        // Both ends must belong to the same page removal set. A surviving
        // owner must never retain a dangling reference to the retired popup.
        let popup = annotation.get(b"Subtype")?.as_name()? == b"Popup";
        if annotation.has(b"IRT") {
            if popup || annotation.has(b"RT") && annotation.get(b"RT")?.as_name()? != b"R" {
                return Err(PdfError::Invalid(UNSUPPORTED));
            }
            let mut current = reference;
            let mut chain = BTreeSet::new();
            while !resolved.contains(&current) {
                if !removed.contains(&current) || !chain.insert(current) {
                    return Err(PdfError::Invalid(UNSUPPORTED));
                }
                let node = document.get_dictionary(current)?;
                if node.get(b"Subtype")?.as_name()? == b"Popup" {
                    return Err(PdfError::Invalid(UNSUPPORTED));
                }
                let Ok(parent) = node.get(b"IRT") else { break };
                current = parent.as_reference()?;
            }
            resolved.extend(chain);
        }
        if popup || annotation.has(b"Popup") {
            let (outgoing, incoming) = if popup {
                (b"Parent".as_slice(), b"Popup".as_slice())
            } else {
                (b"Popup".as_slice(), b"Parent".as_slice())
            };
            let other = annotation.get(outgoing)?.as_reference()?;
            if !removed.contains(&other) {
                return Err(PdfError::Invalid(UNSUPPORTED));
            }
            let pair = document.get_dictionary(other)?;
            if pair.get(incoming)?.as_reference()? != reference
                || (pair.get(b"Subtype")?.as_name()? == b"Popup") == popup
            {
                return Err(PdfError::Invalid(UNSUPPORTED));
            }
        }
    }
    if let Object::Reference(reference) = source {
        if !matches!(document.objects.get(reference), Some(Object::Array(_)))
            || !retired.insert(*reference)
        {
            return Err(PdfError::Invalid(UNSUPPORTED));
        }
    }
    let count = annotations.len() - removed.len();
    if count > budget / mem::size_of::<Object>() {
        return Err(PdfError::Limit);
    }
    let mut kept = Vec::with_capacity(count);
    for entry in annotations {
        let reference = entry.as_reference()?;
        if !removed.contains(&reference) {
            kept.push(Object::Reference(reference));
        }
    }
    Ok(Some(kept))
}

fn validate(
    document: &Document,
    page: ObjectId,
    annotation: &Dictionary,
    retired: &mut BTreeSet<ObjectId>,
    budget: &mut usize,
) -> Result<(), PdfError> {
    // Only the ordinary Print flag is compatible with this first geometry contract.
    // In particular, NoZoom/NoRotate can make Rect differ from the visible footprint.
    let subtype = annotation.get(b"Subtype")?.as_name()?;
    if !matches!(
        subtype,
        b"Text"
            | b"Square"
            | b"Circle"
            | b"Highlight"
            | b"Underline"
            | b"StrikeOut"
            | b"Squiggly"
            | b"Ink"
            | b"Popup"
    ) || annotation.has(b"Type") && annotation.get(b"Type")?.as_name()? != b"Annot"
        || annotation.has(b"F") && !matches!(annotation.get(b"F")?.as_i64()?, 0 | 4)
        || annotation.has(b"Open") && annotation.get(b"Open")?.as_bool()?
    {
        return Err(PdfError::Invalid(UNSUPPORTED));
    }
    for (key, value) in annotation.iter() {
        match key.as_slice() {
            b"P" if value.as_reference()? == page => {}
            // The native note writer marks its generated appearance with this literal.
            b"OfficeViewerNoteIcon"
                if subtype == b"Text" && matches!(value, Object::Boolean(true)) =>
            {
                inline(value, budget, 0)?;
            }
            b"IRT" => {}
            b"RT" if annotation.has(b"IRT") => {}
            b"Parent" if annotation.get(b"Subtype")?.as_name()? == b"Popup" => {}
            b"Popup" if annotation.get(b"Subtype")?.as_name()? != b"Popup" => {}
            b"AP" => {
                let appearance = value.as_dict()?;
                if appearance.iter().count() != 1 {
                    return Err(PdfError::Invalid(UNSUPPORTED));
                }
                let reference = appearance.get(b"N")?.as_reference()?;
                let stream = document.objects.get(&reference)
                    .ok_or(PdfError::Invalid(UNSUPPORTED))?.as_stream()?;
                if !retired.insert(reference) || stream.dict.get(b"Subtype")?.as_name()? != b"Form" {
                    return Err(PdfError::Invalid(UNSUPPORTED));
                }
                for (name, item) in stream.dict.iter() {
                    if !matches!(name.as_slice(), b"Type" | b"Subtype" | b"FormType" | b"BBox"
                        | b"Matrix" | b"Resources" | b"Length" | b"Filter" | b"DecodeParms")
                    {
                        return Err(PdfError::Invalid(UNSUPPORTED));
                    }
                    inline(item, budget, 0)?;
                }
            }
            b"Type" | b"Subtype" | b"Rect" | b"F" | b"NM" | b"M" | b"CreationDate"
            | b"Contents" | b"T" | b"Subj" | b"C" | b"CA" | b"IC" | b"BS" | b"Border"
            | b"QuadPoints" | b"InkList" | b"Name" | b"Open" | b"OfficeViewerAnnotationFrame"
            | b"OfficeViewerAnnotationStroke" => inline(value, budget, 0)?,
            _ => return Err(PdfError::Invalid(UNSUPPORTED)),
        }
    }
    Ok(())
}

// References other than /P and /AP/N would need their own ownership and liveness proof.
fn inline(value: &Object, budget: &mut usize, depth: usize) -> Result<(), PdfError> {
    if depth > MAX_INLINE_DEPTH {
        return Err(PdfError::Limit);
    }
    *budget = budget.checked_sub(mem::size_of::<Object>()).ok_or(PdfError::Limit)?;
    match value {
        Object::Reference(_) | Object::Stream(_) => return Err(PdfError::Invalid(UNSUPPORTED)),
        Object::Array(items) => {
            for item in items {
                inline(item, budget, depth + 1)?;
            }
        }
        Object::Dictionary(entries) => {
            for (_, item) in entries.iter() {
                inline(item, budget, depth + 1)?;
            }
        }
        _ => {}
    }
    Ok(())
}
