//! Fresh resource trees for redacted image and Form XObjects.
//!
//! Data reference: ONLYOFFICE x2t 17bd0351, RedactOutputDev.cpp::drawForm.
//! See third_party/onlyoffice-canvas/PDF-PORT-NOTICE for source and adaptation.

use std::collections::BTreeMap;

use lopdf::{Dictionary, Document, ObjectId, Stream};

use crate::document::page_tree::PdfError;
use crate::security::redaction_images::RedactedImage;

pub(crate) enum RewrittenXObject {
    Image(RedactedImage),
    Form {
        stream: Stream,
        objects: BTreeMap<Vec<u8>, RewrittenXObject>,
    },
}

impl RewrittenXObject {
    pub(crate) fn encoded_bytes(&self) -> usize {
        match self {
            Self::Image(image) => image.encoded_bytes(),
            Self::Form { stream, objects } => {
                objects.values().fold(stream.content.len(), |sum, item| {
                    sum.saturating_add(item.encoded_bytes())
                })
            }
        }
    }

    fn insert(self, document: &mut Document) -> Result<ObjectId, PdfError> {
        let stream = match self {
            Self::Image(mut image) => {
                if let Some((_, mask)) = image.mask {
                    let key = if mask.dict.has(b"ImageMask") { "Mask" } else { "SMask" };
                    let mask = document.try_add_object(mask)?;
                    image.image.dict.set(key, mask);
                }
                image.image
            }
            Self::Form {
                mut stream,
                objects,
            } => {
                if !objects.is_empty() {
                    let resources = stream.dict.get_mut(b"Resources")?.as_dict_mut()?;
                    install(document, resources, objects)?;
                }
                stream
            }
        };
        Ok(document.try_add_object(stream)?)
    }
}

/// All source bindings have been detached before replacement IDs are allocated.
pub(crate) fn install(
    document: &mut Document,
    resources: &mut Dictionary,
    objects: BTreeMap<Vec<u8>, RewrittenXObject>,
) -> Result<(), PdfError> {
    if objects.is_empty() {
        return Ok(());
    }
    if !resources.has(b"XObject") {
        resources.set("XObject", Dictionary::new());
    }
    let bindings = resources.get_mut(b"XObject")?.as_dict_mut()?;
    for (name, object) in objects {
        bindings.set(name, object.insert(document)?);
    }
    Ok(())
}
