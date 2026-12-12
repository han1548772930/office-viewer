//! Image stamps share the content image manifest. Only the appearance XObject
//! survives a native save. No external link or editor-side asset ID is required.
use std::collections::BTreeMap;

use lopdf::{Object, ObjectId, Stream, dictionary};

use crate::content::content_images::{ImageAssets, NativeImage, PdfContentImageSpec, draw_image};
use crate::document::page_tree::PdfError;
use super::annotation::{WriteBudget, charge};
use super::stamp::appearance_frame;

pub(super) const NAME: &str = "OfficeViewerCustomImage";

pub(super) struct Images<'task, 'source> {
    pub(super) assets: &'task mut ImageAssets<'source>,
    pub(super) created: &'task mut BTreeMap<String, NativeImage>,
    pub(super) minimum_version: Option<(u8, u8)>,
}

impl Images<'_, '_> {
    pub(super) fn appearance(
        &mut self,
        asset: &str,
        size: [f64; 2],
        rotation: i32,
        opacity: f64,
        objects: &mut BTreeMap<ObjectId, Object>,
        budget: &mut WriteBudget,
    ) -> Result<Stream, PdfError> {
        let image = if let Some(image) = self.created.get(asset) {
            *image
        } else {
            let mut encoded = self.assets.take_image(asset)?;
            let mut store = |stream: Stream| -> Result<ObjectId, PdfError> {
                charge(&mut budget.ap_bytes, stream.content.len())?;
                let id = budget.object_id()?;
                objects.insert(id, Object::Stream(stream));
                Ok(id)
            };
            if let Some(mask) = encoded.mask.take() {
                encoded.main.dict.set("SMask", store(mask)?);
            }
            self.minimum_version = self.minimum_version.max(encoded.version);
            let image = NativeImage { id: store(encoded.main)?, info: encoded.info, orientation: encoded.orientation };
            self.created.insert(asset.to_owned(), image);
            image
        };
        let (w, h, matrix) = appearance_frame(size, rotation);
        let mut resources = dictionary! { "XObject" => dictionary! { "Image" => image.id } };
        let mut body = String::from("q\n");
        if opacity < 1.0 {
            self.minimum_version = self.minimum_version.max(Some((1, 4)));
            resources.set("ExtGState", dictionary! { "Alpha" => dictionary! { "Type" => "ExtGState", "ca" => opacity } });
            body.push_str("/Alpha gs\n");
        }
        let spec = PdfContentImageSpec {
            asset_id: asset.to_owned(), image_source_type: None, crop: [0.0, 0.0, 1.0, 1.0],
            width: None, height: None, opacity: None, visual_signature: None,
        };
        draw_image(&mut body, &spec, image, w, h);
        body.push_str("Q\n");
        charge(&mut budget.ap_bytes, body.len())?;
        Ok(Stream::new(dictionary! {
            "Type" => "XObject", "Subtype" => "Form", "FormType" => 1,
            "BBox" => vec![Object::Real(0.0), Object::Real(0.0), Object::Real(w), Object::Real(h)],
            "Matrix" => matrix.into_iter().map(Object::Real).collect::<Vec<_>>(),
            "Resources" => resources,
        }, body.into_bytes()))
    }
}
