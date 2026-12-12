//! A managed crop keeps its editable geometry. Only the selected output copy
//! replaces the underlying samples. Every surviving alias must agree on scope.
use super::*;

const CONFLICT: PdfError = PdfError::Invalid("PDF cropped image has incompatible or unverified uses");
const FULL: [f64; 4] = [0.0, 0.0, 1.0, 1.0];

struct CropSource {
    image: NativeImage,
    crop: [f64; 4],
    forms: BTreeSet<ObjectId>,
}

pub(crate) fn clean_image_crops(document: &mut Document, working: usize, limit: usize) -> Result<(), PdfError> {
    let pages = page_tree::source_pages(document, page_tree::page_root(document)?)?;
    let mut sources = BTreeMap::new();
    let mut budget = working / 6;
    for page in pages {
        if !document.get_dictionary(page)?.has(PRIVATE_KEY) { continue; }
        let layer = read_layer(document, page)?.ok_or(CONFLICT)?;
        for entry in layer.objects {
            let record = document.dereference(entry)?.1;
            link_write::charge_inline(record, &mut budget, 0)?;
            let fields = record.as_dict()?;
            if fields.get_deref(b"Kind", document)?.as_name()? != b"Image" { continue; }
            let spec = read_spec(document, fields)?;
            let image = spec.image.as_ref().ok_or(CONFLICT)?;
            content_images::validate_spec(image)?;
            if image.crop != FULL && spec.locked { return Err(CONFLICT); }
            let native = read_native_image(document, fields)?;
            let form = fields.get(b"Form")?.as_reference()?;
            let source = sources.entry(native.id).or_insert_with(|| CropSource {
                image: native, crop: image.crop, forms: BTreeSet::new(),
            });
            if source.crop != image.crop { return Err(CONFLICT); }
            source.forms.insert(form);
        }
    }
    let mut retired = BTreeSet::new();
    let mut remaining = limit;
    let mut pixels = content_images::asset_pixels(working);
    for (id, source) in sources {
        if source.crop == FULL { continue; }
        let (mut image, mask) = content_image_extract::clean_crop(document, source.image, source.crop,
            &mut pixels, &mut remaining)?;
        if let Some((old_mask, mask)) = mask {
            retired.insert(old_mask);
            image.dict.set("SMask", document.try_add_object(mask)?);
        }
        retired.insert(id);
        let replacement = document.try_add_object(image)?;
        for form in source.forms {
            let form = document.get_object_mut(form)?.as_stream_mut()?;
            let images = form.dict.get_mut(b"Resources")?.as_dict_mut()?.get_mut(b"XObject")?.as_dict_mut()?;
            if images.get(b"Image")?.as_reference()? != id { return Err(CONFLICT); }
            images.set("Image", replacement);
        }
    }
    document.prune_objects();
    if retired.iter().any(|id| document.objects.contains_key(id)) { return Err(CONFLICT); }
    Ok(())
}
