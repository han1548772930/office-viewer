//! Fresh resource trees for redacted image and Form XObjects.
//!
//! Data reference: ONLYOFFICE x2t 17bd0351, RedactOutputDev.cpp::drawForm.
//! See third_party/onlyoffice-canvas/PDF-PORT-NOTICE for source and adaptation.

use std::collections::BTreeMap;

use lopdf::{Dictionary, Document, Object, ObjectId, Stream};

use crate::document::page_tree::PdfError;
use crate::security::redaction_images::RedactedImage;

/// ISO 32000-1, tables 97 and 147. Rebuild only the verified transparency
/// attributes. A Form with no explicit colour space still inherits its parent.
pub(crate) fn transparency_group(document: &Document, group: &Object) -> Result<Dictionary, PdfError> {
    const INVALID: PdfError = PdfError::Invalid("Unsupported PDF redaction transparency group");
    let group = document.dereference(group)?.1.as_dict()?;
    if group.iter().any(|(key, _)| !matches!(key.as_slice(), b"Type" | b"S" | b"I" | b"K" | b"CS"))
        || group.get_deref(b"S", document)?.as_name()? != b"Transparency"
    {
        return Err(INVALID);
    }
    let mut output = Dictionary::new();
    if group.has(b"Type") {
        if group.get_deref(b"Type", document)?.as_name()? != b"Group" { return Err(INVALID); }
        output.set("Type", "Group");
    }
    output.set("S", "Transparency");
    for key in [b"I", b"K"] {
        if group.has(key) {
            output.set(key.to_vec(), group.get_deref(key, document)?.as_bool()?);
        }
    }
    if group.has(b"CS") {
        let colour = group.get_deref(b"CS", document)?.as_name()?;
        if !output.has(b"I") || !output.get(b"I")?.as_bool()?
            || !matches!(colour, b"DeviceGray" | b"DeviceRGB" | b"DeviceCMYK")
        {
            return Err(INVALID);
        }
        output.set("CS", Object::Name(colour.to_vec()));
    }
    Ok(output)
}

/// One native source may have several names or appear on multiple pages.
/// Every use must agree on what survives, including nested Forms and masks.
/// Never publish two different redactions of the same original bytes.
#[derive(Default)]
pub(crate) struct Replacements {
    installed: BTreeMap<ObjectId, Option<ObjectId>>,
    generated_masks: BTreeMap<ObjectId, ObjectId>,
}

const CONFLICT: PdfError = PdfError::Invalid("Inconsistent PDF redaction of a shared XObject");

impl Replacements {
    pub(crate) fn remove(&mut self, source: ObjectId) -> Result<(), PdfError> {
        if self.installed.entry(source).or_default().is_some() { return Err(CONFLICT); }
        Ok(())
    }

    /// An opaque source has no original mask ID. Compare the generated
    /// transparency plane by its colour source before sharing a binding.
    pub(crate) fn managed_image(
        &mut self,
        document: &mut Document,
        source: ObjectId,
        mask: Option<ObjectId>,
        mut colour: Stream,
        alpha: Stream,
    ) -> Result<ObjectId, PdfError> {
        let alpha = if let Some(original) = mask {
            self.insert(document, original, alpha)?
        } else if let Some(&id) = self.generated_masks.get(&source) {
            if document.get_object(id)?.as_stream()? != &alpha { return Err(CONFLICT); }
            id
        } else {
            let id = document.try_add_object(alpha)?;
            self.generated_masks.insert(source, id);
            id
        };
        colour.dict.set("SMask", alpha);
        self.insert(document, source, colour)
    }

    fn insert(
        &mut self,
        document: &mut Document,
        source: ObjectId,
        stream: Stream,
    ) -> Result<ObjectId, PdfError> {
        if let Some(prior) = self.installed.get(&source) {
            let id = prior.ok_or(CONFLICT)?;
            if document.get_object(id)?.as_stream()? != &stream { return Err(CONFLICT); }
            return Ok(id);
        }
        let id = document.try_add_object(stream)?;
        self.installed.insert(source, Some(id));
        Ok(id)
    }

    /// All source bindings have been detached before replacement IDs are allocated.
    pub(crate) fn install(
        &mut self,
        document: &mut Document,
        resources: &mut Dictionary,
        objects: BTreeMap<Vec<u8>, RewrittenXObject>,
    ) -> Result<(), PdfError> {
        if objects.is_empty() { return Ok(()); }
        if !resources.has(b"XObject") { resources.set("XObject", Dictionary::new()); }
        let bindings = resources.get_mut(b"XObject")?.as_dict_mut()?;
        for (name, object) in objects {
            let (source, stream) = match object {
                RewrittenXObject::Image { source, mut image } => {
                    if let Some((original, mask)) = image.mask {
                        let key = if mask.dict.has(b"ImageMask") { "Mask" } else { "SMask" };
                        let mask = self.insert(document, original, mask)?;
                        image.image.dict.set(key, mask);
                    }
                    (source, image.image)
                }
                RewrittenXObject::Form { source, mut stream, objects } => {
                    if !objects.is_empty() {
                        let resources = stream.dict.get_mut(b"Resources")?.as_dict_mut()?;
                        self.install(document, resources, objects)?;
                    }
                    (source, stream)
                }
            };
            bindings.set(name, self.insert(document, source, stream)?);
        }
        Ok(())
    }
}

#[derive(PartialEq)]
pub(crate) enum RewrittenXObject {
    Image { source: ObjectId, image: RedactedImage },
    Form {
        source: ObjectId,
        stream: Stream,
        objects: BTreeMap<Vec<u8>, RewrittenXObject>,
    },
}

impl RewrittenXObject {
    pub(crate) fn encoded_bytes(&self) -> usize {
        match self {
            Self::Image { image, .. } => image.encoded_bytes(),
            Self::Form { stream, objects, .. } => {
                objects.values().fold(stream.content.len(), |sum, item| {
                    sum.saturating_add(item.encoded_bytes())
                })
            }
        }
    }
}
