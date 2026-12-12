//! A managed crop keeps its editable geometry. Only the selected output copy
//! replaces the underlying samples. Every surviving alias must agree on scope.
use std::collections::{BTreeMap, BTreeSet};

use lopdf::{Document, Object, ObjectId, Stream};

use super::{MAX_TOTAL_TEXT_BYTES, ObjectPlacement, PRIVATE_KEY, PdfContentObjectSpec, charge,
    object_form, read_layer, read_native_image, read_spec, redaction_layer, validate};
use crate::content::content_image_extract;
use crate::content::content_images::{self, NativeImage};
use crate::document::page_tree::{self, PdfError};
use crate::navigation::link_write;

const CONFLICT: PdfError = PdfError::Invalid("PDF cropped image has incompatible or unverified uses");
const FULL: [f64; 4] = [0.0, 0.0, 1.0, 1.0];

struct CropSource {
    image: NativeImage,
    crop: [f64; 4],
    uses: Vec<CropUse>,
}

struct CropUse {
    page: ObjectId,
    layer: ObjectId,
    index: usize,
    original: ObjectId,
    appearance: Stream,
}

// PDF numbers written without a fractional part reopen as integers. Compare
// just the writer's finite numeric leaves by value. The expected tree bounds
// the recursion and every binding, key and object reference must still match.
fn matches_resources(actual: &Object, expected: &Object) -> bool {
    match (actual, expected) {
        (Object::Dictionary(a), Object::Dictionary(b)) => a.len() == b.len()
            && b.iter().all(|(key, value)| a.get(key).is_ok_and(|item| matches_resources(item, value))),
        (Object::Integer(n), Object::Real(value)) => value.is_finite() && *n as f64 == *value,
        _ => actual == expected,
    }
}

// Reuse the writer to verify the clipping path, image transform, orientation,
// border and opacity together. A changed drawing cannot authorize erasure.
pub(super) fn checked_appearance(
    document: &Document,
    page: ObjectId,
    spec: &PdfContentObjectSpec,
    image: Option<NativeImage>,
    original: ObjectId,
    budget: &mut usize,
) -> Result<Stream, PdfError> {
    let actual = document.get_object(original)?.as_stream()?;
    let placement = ObjectPlacement::new(document, page, spec)?;
    let expected = object_form(document, page, spec, &placement, image, budget)?;
    charge(budget, expected.content.len())?;
    let dict = &actual.dict;
    if dict.iter().any(|(key, _)| !matches!(key.as_slice(),
        b"Type" | b"Subtype" | b"FormType" | b"BBox" | b"Resources" | b"Length" | b"Filter"))
        || dict.get(b"Type")?.as_name()? != b"XObject"
        || dict.get(b"Subtype")?.as_name()? != b"Form"
        || dict.get(b"FormType")?.as_i64()? != 1
        || !matches_resources(dict.get(b"Resources")?, expected.dict.get(b"Resources")?)
        || page_tree::box_coordinates(document, dict.get(b"BBox")?)?
            != page_tree::box_coordinates(document, expected.dict.get(b"BBox")?)?
        || actual.get_plain_content_with_limit(expected.content.len() + 1)? != expected.content
    {
        return Err(CONFLICT);
    }
    Ok(expected)
}

impl CropUse {
    fn install(mut self, document: &mut Document, replacement: ObjectId) -> Result<(), PdfError> {
        self.appearance.dict.get_mut(b"Resources")?.as_dict_mut()?
            .get_mut(b"XObject")?.as_dict_mut()?.set("Image", replacement);
        let id = document.try_add_object(self.appearance)?;
        let fields = document.get_dictionary_mut(self.page)?.get_mut(PRIVATE_KEY)?.as_dict_mut()?
            .get_mut(b"Objects")?.as_array_mut()?.get_mut(self.index).ok_or(CONFLICT)?.as_dict_mut()?;
        if fields.get(b"Form")?.as_reference()? != self.original { return Err(CONFLICT); }
        fields.set("Form", id);
        let aliases = document.get_object_mut(self.layer)?.as_stream_mut()?.dict
            .get_mut(b"Resources")?.as_dict_mut()?.get_mut(b"XObject")?.as_dict_mut()?;
        let name = format!("Obj{}", self.index).into_bytes();
        if aliases.get(&name)?.as_reference()? != self.original { return Err(CONFLICT); }
        aliases.set(name, id);
        Ok(())
    }
}

pub(crate) fn clean_image_crops(document: &mut Document, working: usize, limit: usize) -> Result<(), PdfError> {
    let pages = page_tree::source_pages(document, page_tree::page_root(document)?)?;
    let mut sources = BTreeMap::new();
    let mut budget = working / 6;
    let mut text = MAX_TOTAL_TEXT_BYTES;
    for page in pages {
        let owner = document.get_dictionary(page)?;
        if !owner.has(PRIVATE_KEY) { continue; }
        let layer = read_layer(document, page)?.ok_or(CONFLICT)?;
        let metadata = owner.get(PRIVATE_KEY)?.as_dict()?;
        let layer_id = metadata.get(b"Layer")?.as_reference()?;
        let bindings = document.get_object(layer_id)?.as_stream()?.dict.get(b"Resources")?
            .as_dict()?.get(b"XObject")?.as_dict()?;
        if bindings.len() != layer.objects.len() { return Err(CONFLICT); }
        for (index, entry) in layer.objects.iter().enumerate() {
            link_write::charge_inline(entry, &mut budget, 0)?;
            let fields = entry.as_dict()?;
            if !redaction_layer::private_record(fields) { return Err(CONFLICT); }
            let form = fields.get(b"Form")?.as_reference()?;
            if bindings.get(format!("Obj{index}").as_bytes())?.as_reference()? != form { return Err(CONFLICT); }
            if fields.get(b"Kind")?.as_name()? != b"Image" {
                if fields.has(b"Crop") || fields.has(b"ImageID") { return Err(CONFLICT); }
                continue;
            }
            let spec = read_spec(document, fields)?;
            validate(&spec, &mut text)?;
            let image = spec.image.as_ref().ok_or(CONFLICT)?;
            let native = read_native_image(document, fields)?;
            let source = sources.entry(native.id).or_insert_with(|| CropSource {
                image: native, crop: image.crop, uses: Vec::new(),
            });
            if source.crop != image.crop { return Err(CONFLICT); }
            if image.crop == FULL { continue; }
            if spec.locked { return Err(CONFLICT); }
            let appearance = checked_appearance(document, page, &spec, Some(native), form, &mut budget)?;
            source.uses.push(CropUse { page, layer: layer_id, index, original: form, appearance });
        }
    }
    let mut retired = BTreeSet::new();
    let mut remaining = limit;
    let mut pixels = content_images::asset_pixels(working);
    for (id, source) in sources {
        if source.uses.is_empty() { continue; }
        let (mut image, mask) = content_image_extract::clean_crop(document, source.image, source.crop,
            &mut pixels, &mut remaining)?;
        if let Some((old_mask, mask)) = mask {
            retired.insert(old_mask);
            image.dict.set("SMask", document.try_add_object(mask)?);
        }
        retired.insert(id);
        let replacement = document.try_add_object(image)?;
        for usage in source.uses {
            retired.insert(usage.original);
            charge(&mut remaining, usage.appearance.content.len())?;
            usage.install(document, replacement)?;
        }
    }
    document.prune_objects();
    if retired.iter().any(|id| document.objects.contains_key(id)) { return Err(CONFLICT); }
    Ok(())
}
