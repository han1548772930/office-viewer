//! Edit the effective physical page frame without scaling its content.
//! ONLYOFFICE x2t 17bd0351, PdfEditor.cpp:1963–1975 and 3332–3360 preserve
//! inherited boxes and compute paper dimensions from the unrotated crop.

use lopdf::Object;
use serde::Deserialize;

use crate::content::content_objects;
use crate::document::page_tree::{self, PdfError};

/// The source index addresses the materialized order. Crop coordinates use
/// the current displayed page, with its origin at the upper left.
#[derive(Debug, Deserialize)]
#[serde(
    tag = "type",
    rename_all = "camelCase",
    rename_all_fields = "camelCase",
    deny_unknown_fields
)]
#[non_exhaustive]
pub enum PdfPageFrameEdit {
    Crop {
        page_index: usize,
        bounds: [f64; 4],
    },
    Resize {
        page_index: usize,
        width: f64,
        height: f64,
    },
}

pub(crate) fn user_point(box_: [f64; 4], rotation: i32, [x, y]: [f64; 2]) -> [f64; 2] {
    let [x, y] = match rotation {
        90 => [y, x],
        180 => [1.0 - x, y],
        270 => [1.0 - y, 1.0 - x],
        _ => [x, 1.0 - y],
    };
    let [left, bottom, right, top] = box_;
    [left + (right - left) * x, bottom + (top - bottom) * y]
}

pub(crate) fn screen_point(box_: [f64; 4], rotation: i32, [x, y]: [f64; 2]) -> [f64; 2] {
    let [left, bottom, right, top] = box_;
    let x = (x - left) / (right - left);
    let y = (y - bottom) / (top - bottom);
    match rotation {
        90 => [y, x],
        180 => [1.0 - x, y],
        270 => [1.0 - y, 1.0 - x],
        _ => [x, 1.0 - y],
    }
}

pub(crate) fn enclosing([x0, y0]: [f64; 2], [x1, y1]: [f64; 2]) -> [f64; 4] {
    [x0.min(x1), y0.min(y1), x0.max(x1), y0.max(y1)]
}

/// Crop or resize one page. Existing content, annotation coordinates and
/// field references remain in their original PDF user space.
pub fn edit_pdf_page_frame(
    bytes: &[u8],
    edit: &PdfPageFrameEdit,
    working_bytes: usize,
    output_bytes: usize,
) -> Result<Vec<u8>, PdfError> {
    let mut document = page_tree::load_pdf(bytes, working_bytes)?;
    if page_tree::has_signatures(&document) {
        return Err(PdfError::Signed);
    }
    let pages = page_tree::source_pages(&document, page_tree::page_root(&document)?)?;
    let index = match edit {
        PdfPageFrameEdit::Crop { page_index, .. } | PdfPageFrameEdit::Resize { page_index, .. } => {
            *page_index
        }
    };
    let page = *pages
        .get(index)
        .ok_or(PdfError::Invalid("Unknown PDF page"))?;
    let old = page_tree::visible_page_box(&document, page)?;
    let geometry = page_tree::page_geometry(&document, page)?;
    let (width, height) = if geometry.rotation % 180 == 0 {
        (geometry.width, geometry.height)
    } else {
        (geometry.height, geometry.width)
    };
    let (bounds, resize) = match *edit {
        PdfPageFrameEdit::Crop { bounds, .. } => {
            let [left, top, right, bottom] = bounds;
            if !bounds.iter().all(|value| (0.0..=1.0).contains(value))
                || (right - left) * width < 1.0
                || (bottom - top) * height < 1.0
            {
                return Err(PdfError::Invalid("Invalid PDF crop rectangle"));
            }
            (bounds, false)
        }
        PdfPageFrameEdit::Resize {
            width: next_width,
            height: next_height,
            ..
        } => {
            if !(1.0..=14_400.0).contains(&next_width) || !(1.0..=14_400.0).contains(&next_height) {
                return Err(PdfError::Invalid("Invalid PDF paper dimensions"));
            }
            ([0.0, 0.0, next_width / width, next_height / height], true)
        }
    };
    let updated = enclosing(
        user_point(old, geometry.rotation, [bounds[0], bounds[1]]),
        user_point(old, geometry.rotation, [bounds[2], bounds[3]]),
    );
    if !updated
        .iter()
        .all(|value| value.is_finite() && value.abs() < 1e12)
    {
        return Err(PdfError::Invalid("Invalid PDF page box coordinates"));
    }
    let limit = output_bytes.min(working_bytes / 6);
    if updated == old {
        let old_media = page_tree::inherited(&document, page, b"MediaBox")?
            .ok_or(PdfError::Invalid("PDF page is missing MediaBox"))?;
        if !resize || page_tree::box_coordinates(&document, old_media)? == updated {
            if bytes.len() > limit {
                return Err(PdfError::Limit);
            }
            return Ok(bytes.to_vec());
        }
    }
    content_objects::reframe_content_objects(&mut document, page, old, updated)?;
    let new_box = updated.into_iter().map(Object::Real).collect::<Vec<_>>();
    let leaf = document.get_dictionary_mut(page)?;
    if resize {
        leaf.set("MediaBox", new_box.clone());
    }
    leaf.set("CropBox", new_box);
    document.prune_objects();
    page_tree::serialize(&mut document, limit)
}

#[cfg(test)]
mod tests {
    use lopdf::Document;

    use super::{PdfPageFrameEdit, edit_pdf_page_frame};
    use crate::content::content_objects::{
        PdfContentAlignment, PdfContentDirection, PdfContentObjectKind, PdfContentObjectSpec,
    };
    use crate::document::document_info;
    use crate::document::page_tree::{self, PdfPageSpec};

    const WORKING: usize = 24 * 1024 * 1024;
    const OUTPUT: usize = 4 * 1024 * 1024;

    #[test]
    fn crop_and_resize_keep_author_forms_at_their_original_physical_location() {
        let mut page = PdfPageSpec::new(None, 200.0, 300.0, 90);
        page.content_objects = Some(vec![PdfContentObjectSpec {
            id: "marker".into(),
            kind: PdfContentObjectKind::Rectangle,
            bounds: [0.25, 0.125, 0.75, 0.5],
            angle: 15.0,
            fill: Some([1.0, 0.0, 0.0]),
            stroke: None,
            line_width: 1.0,
            divider_style: None,
            body: None,
            word_art: None,
            chart: None,
            text: String::new(),
            font_name: "Helvetica".into(),
            font_size: 12.0,
            native_metrics: None,
            auto_fit: None,
            auto_fit_min_height: None,
            horizontal_scale: None,
            char_spacing: None,
            bold: false,
            italic: false,
            underline: false,
            strikeout: false,
            baseline: crate::content::text_style::PdfTextBaseline::Normal,
            text_background_color: None,
            text_color: [0.0, 0.0, 0.0],
            alignment: PdfContentAlignment::Left,
            wrap: false,
            direction: PdfContentDirection::Ltr,
            flip_x: false,
            flip_y: false,
            visible: true,
            locked: false,
            basis_rotation: Some(90),
            image: None,
        }]);
        let initial = page_tree::write_pdf(None, &[page], WORKING, OUTPUT)
            .expect("write source with an authored object");
        let crop = PdfPageFrameEdit::Crop {
            page_index: 0,
            bounds: [0.5, 0.0, 1.0, 1.0],
        };
        let cropped = edit_pdf_page_frame(&initial, &crop, WORKING, OUTPUT)
            .expect("crop the displayed right half");
        let state =
            document_info::inspect_pdf_document(&cropped, WORKING).expect("inspect rotated crop");
        assert_eq!(
            (
                state.pages[0].width,
                state.pages[0].height,
                state.pages[0].rotation
            ),
            (200.0, 150.0, 90)
        );
        assert_eq!(
            state.content_objects[0].object.bounds,
            [-0.5, 0.125, 0.5, 0.5]
        );
        let resized = edit_pdf_page_frame(
            &cropped,
            &PdfPageFrameEdit::Resize {
                page_index: 0,
                width: 225.0,
                height: 200.0,
            },
            WORKING,
            OUTPUT,
        )
        .expect("resize from the displayed top-left anchor");
        let info =
            document_info::inspect_pdf_document(&resized, WORKING).expect("inspect resized PDF");
        assert_eq!((info.pages[0].width, info.pages[0].height), (200.0, 225.0));
        let original = Document::load_mem(&initial).expect("original PDF");
        let edited = Document::load_mem(&resized).expect("edited document");
        assert_eq!(
            original.get_page_contents(original.get_pages()[&1]),
            edited.get_page_contents(edited.get_pages()[&1]),
            "crop and resize keep the original page content stream and Form references"
        );
    }
}
