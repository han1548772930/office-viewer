//! Persist only the merge pattern. A single-use raster copy invokes existing
//! annotation appearances between author forms. Never bake comment ink into
//! the saved page, where deleting a thread would leave a second visible copy.
use super::*;
use crate::annotations::{annotation, stamp_transform};

pub(crate) fn valid_element_stack(stack: &str, content: Option<usize>, notes: Option<usize>) -> bool {
    if stack.len() > MAX_PAGE_OBJECTS + 1024 || !stack.contains("AC")
        || !stack.bytes().all(|slot| matches!(slot, b'A' | b'C')) {
        return false;
    }
    let objects = stack.bytes().filter(|slot| *slot == b'C').count();
    let annotations = stack.len() - objects;
    objects <= MAX_PAGE_OBJECTS && annotations <= 1024
        && content.is_none_or(|count| count == objects) && notes.is_none_or(|count| count == annotations)
}

pub(crate) fn element_stack(document: &Document, page: ObjectId) -> Option<&str> {
    let raw = document.get_dictionary(page).ok()?.get(b"OfficeViewerElementStack").ok()?.as_str().ok()?;
    if raw.len() > MAX_PAGE_OBJECTS + 1024 { return None; }
    std::str::from_utf8(raw).ok()
}

fn appearance(document: &Document, owner: &Dictionary) -> Option<(ObjectId, [f64; 6])> {
    let forms = owner.get_deref(b"AP", document).ok()?.as_dict().ok()?;
    let normal = forms.get(b"N").ok()?;
    let normal = match document.dereference(normal).ok()?.1 {
        Object::Dictionary(states) => states.get(owner.get_deref(b"AS", document).ok()?.as_name().ok()?).ok()?,
        _ => normal,
    };
    let (id, form) = document.dereference(normal).ok()?;
    let dict = &form.as_stream().ok()?.dict;
    if dict.get_deref(b"Subtype", document).ok()?.as_name().ok()? != b"Form" { return None; }
    let [x, y, right, top] = stamp_transform::transformed_box(document, dict).ok()?;
    let [l, b, r, t] = page_tree::box_coordinates(document, owner.get(b"Rect").ok()?).ok()?;
    let sx = (r - l) / (right - x);
    let sy = (t - b) / (top - y);
    let matrix = [sx, 0.0, 0.0, sy, l - sx * x, b - sy * y];
    if sx <= 0.0 || sy <= 0.0 || !matrix.iter().all(|v| v.is_finite()) { return None; }
    Some((id?, matrix))
}

/// Validate against the actual records after ordinal replacements, removals
/// and review replies have been resolved, not just the requested edit counts.
pub(crate) fn validate_saved_stack(document: &Document, page: ObjectId, stack: &str) -> Result<(), PdfError> {
    let layer = read_layer(document, page)?.ok_or(PdfError::Invalid("Missing PDF stacked object layer"))?;
    let notes = annotation::read_annotations(document, &[page])?;
    if !valid_element_stack(stack, Some(layer.objects.len()), Some(notes.len())) {
        return Err(PdfError::Invalid("PDF layer order differs from the authored elements"));
    }
    Ok(())
}

pub(crate) fn compose_element_stack(document: &mut Document, page: ObjectId, stack: &str) -> Result<(), PdfError> {
    let layer = read_layer(document, page)?.ok_or(PdfError::Invalid("Missing PDF stacked object layer"))?;
    let notes = annotation::read_annotations(document, &[page])?;
    if !valid_element_stack(stack, Some(layer.objects.len()), Some(notes.len())) {
        return Err(PdfError::Invalid("PDF layer order differs from the rendered elements"));
    }
    let owner = document.get_dictionary(page)?;
    let annotations = owner.get_deref(b"Annots", document)?.as_array()?;
    let metadata = owner.get_deref(PRIVATE_KEY, document)?.as_dict()?;
    let layer_id = metadata.get(b"Layer")?.as_reference()?;
    let mut body = String::new();
    let mut forms = Dictionary::new();
    let mut objects = layer.objects.iter();
    let mut notes = notes.iter();
    let mut consumed = BTreeSet::new();
    let mut text = MAX_TOTAL_TEXT_BYTES;
    // Leave annotations already above every object in the native Annots list.
    let last_object = stack.rfind('C').ok_or(PdfError::Invalid("Missing PDF content slot"))?;
    for (index, slot) in stack.bytes().enumerate().take(last_object + 1) {
        let (form, [a, b, c, d, e, f]) = if slot == b'C' {
            let record = objects.next().ok_or(PdfError::Invalid("Missing PDF object slot"))?;
            let record = document.dereference(record)?.1.as_dict()?;
            let spec = read_spec(document, record)?;
            validate(&spec, &mut text)?;
            if !spec.visible { continue; }
            let placement = ObjectPlacement::new(document, page, &spec)?;
            let form = record.get(b"Form")?.as_reference()?;
            document.get_object(form)?.as_stream()?;
            (form, placement.matrix)
        } else {
            let note = notes.next().ok_or(PdfError::Invalid("Missing PDF annotation slot"))?;
            let item = annotations.get(note.ordinal).ok_or(PdfError::Invalid("Missing PDF annotation"))?;
            let dict = document.dereference(item)?.1.as_dict()?;
            if note.visible == Some(false) { continue; }
            let Some(placement) = appearance(document, dict) else { continue };
            consumed.insert(note.ordinal);
            placement
        };
        let name = format!("Slot{index}");
        if form == layer_id || form == layer.overlay {
            return Err(PdfError::Invalid("Recursive PDF stacked appearance"));
        }
        forms.set(name.as_bytes().to_vec(), form);
        writeln!(&mut body, "q {a:.9} {b:.9} {c:.9} {d:.9} {e:.9} {f:.9} cm /{name} Do Q")
            .expect("writing to a String cannot fail");
    }
    if consumed.is_empty() { return Ok(()); }
    let mut retained = Vec::new();
    let mut budget = MAX_OUTPUT_BYTES;
    for (index, item) in annotations.iter().enumerate() {
        if consumed.contains(&index) { continue; }
        link_write::charge_inline(item, &mut budget, 0)?;
        retained.push(item.clone());
    }
    let bounds = page_tree::visible_page_box(document, page)?;
    let composed = Stream::new(dictionary! {
        "Type" => "XObject", "Subtype" => "Form", "FormType" => 1, "BBox" => numbers(bounds),
        "Resources" => dictionary! { "XObject" => forms },
    }, body.into_bytes());
    // A source Form or even the Resources dictionary may belong to several
    // pages. Change only this temporary page's binding and leave the source
    // objects intact. Use the writer's existing allocation and copy budgets.
    let mut changes = LayerChanges::new(document);
    let original = resources(document, page)?.ok_or(PdfError::Invalid("Missing PDF page resources"))?;
    let xobjects = dictionary(document, original, b"XObject")
        .ok_or(PdfError::Invalid("Missing PDF page XObjects"))?;
    let mut local = changes.copy_dictionary(original, Some(b"XObject"))?;
    let mut local_forms = changes.copy_dictionary(xobjects, Some(layer.resource_key))?;
    let id = changes.add_stream(composed)?;
    local_forms.set(layer.resource_key.to_vec(), id);
    local.set("XObject", local_forms);
    document.max_id = changes.next_id;
    document.objects.extend(changes.objects);
    let target = document.get_dictionary_mut(page)?;
    target.set("Resources", local);
    target.set("Annots", retained);
    // A flattened preview cannot serve as an editable author layer.
    target.remove(PRIVATE_KEY);
    target.remove(b"OfficeViewerElementStack");
    Ok(())
}
