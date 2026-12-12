use pdf_oxide::PdfDocument;
use pdf_oxide::rendering::{self, RenderOptions};

use crate::PdfContentObjectKind;
use crate::content::content_objects::ELLIPSE_CONTROL;
use crate::content::search;
use crate::document::page_tree::{self, PdfError, PdfImageInputs, PdfPageSpec};

const MAX_RASTER_PIXELS: usize = 2_000_000;
const MAX_RASTER_SIDE: f64 = 8192.0;
const WORKING_BYTES_PER_PIXEL: usize = 192;

// Support of the cubic quarter arc emitted by paint_shape. Symmetry lets us
// select the positive quadrant for either projected axis. The derivative's
// Bernstein coefficients have opposite signs at the two ends.
fn arc_extent(x: f64, y: f64) -> f64 {
    if x == 0.0 || y == 0.0 {
        return x.max(y);
    }
    let a = ELLIPSE_CONTROL * y;
    let b = (1.0 - ELLIPSE_CONTROL) * (y - x);
    let c = -ELLIPSE_CONTROL * x;
    let t = a / (a - b + (b * b - a * c).sqrt());
    let u = 1.0 - t;
    u * u * (u * x + 3.0 * t * (x + a)) + t * t * (3.0 * u * (y - c) + t * y)
}

/// Refine a validated render using physical point coordinates. Any unknown
/// mark or partial page clip requires measuring the entire composited raster.
pub(crate) fn vector_painted_bounds(page: &PdfPageSpec) -> Option<[f64; 4]> {
    if page.source_index.is_some() || page.blank_frame_source_index.is_some()
        || !page.text_edits.is_empty()
    {
        return None;
    }
    let mut result: Option<[f64; 4]> = None;
    for object in page.content_objects.as_ref()?.iter().filter(|item| item.visible) {
        if !object.text.is_empty() || object.body.is_some() || object.image.is_some()
            || object.chart.is_some() || object.word_art.is_some()
        {
            return None;
        }
        let basis = object.basis_rotation.unwrap_or(page.rotation);
        let (width, height) = if basis % 180 == 0 {
            (page.width, page.height)
        } else {
            (page.height, page.width)
        };
        let [left, top, right, bottom] = object.bounds;
        let (cx, cy) = ((left + right) * 0.5, (top + bottom) * 0.5);
        let (x, y) = ((right - left) * width * 0.5, (bottom - top) * height * 0.5);
        let (sin, cos) = object.angle.rem_euclid(360.0).to_radians().sin_cos();
        let (rx, ry) = match object.kind {
            PdfContentObjectKind::Rectangle => (
                x * cos.abs() + y * sin.abs(), x * sin.abs() + y * cos.abs(),
            ),
            PdfContentObjectKind::Ellipse => (
                arc_extent(x * cos.abs(), y * sin.abs()),
                arc_extent(x * sin.abs(), y * cos.abs()),
            ),
            PdfContentObjectKind::Line => {
                let x = if object.flip_x { -x } else { x };
                let y = if object.flip_y { -y } else { y };
                ((x * cos - y * sin).abs(), (x * sin + y * cos).abs())
            }
            _ => return None,
        };
        // Round joins and caps add half the pen width on both axes. A zero
        // width PDF pen is device-dependent, so leave it to the renderer.
        let pen = match object.stroke {
            Some(_) if object.line_width < 0.000001 => return None,
            Some(_) => object.line_width * 0.5,
            None if object.fill.is_none() => continue,
            None => 0.0,
        };
        let (dx, dy) = ((rx + pen) / width, (ry + pen) / height);
        let (l, t, r, b) = (cx - dx, cy - dy, cx + dx, cy + dy);
        let bounds = match (page.rotation - basis).rem_euclid(360) {
            0 => [l, t, r, b],
            90 => [1.0 - b, l, 1.0 - t, r],
            180 => [1.0 - r, 1.0 - b, 1.0 - l, 1.0 - t],
            270 => [t, 1.0 - r, b, 1.0 - l],
            _ => return None,
        };
        if !bounds.iter().all(|v| (0.0..=1.0).contains(v))
            || bounds[0] >= bounds[2] || bounds[1] >= bounds[3]
        {
            return None;
        }
        result = Some(match result {
            None => bounds,
            Some(prev) => [
                prev[0].min(bounds[0]), prev[1].min(bounds[1]),
                prev[2].max(bounds[2]), prev[3].max(bounds[3]),
            ],
        });
    }
    result
}

#[derive(Debug)]
#[non_exhaustive]
pub struct PdfRaster {
    pub width: u32,
    pub height: u32,
    pub pixels: Vec<u8>,
}

impl PdfRaster {
    /// Bounds of painted pixel cells, in displayed top-left coordinates. A
    /// transparent raster distinguishes opaque white paint from untouched paper.
    pub(crate) fn painted_bounds(&self) -> Option<[f64; 4]> {
        let (width, height) = (self.width as usize, self.height as usize);
        if width == 0 || height == 0 { return None; }
        let (mut left, mut top, mut right, mut bottom) = (width, height, 0, 0);
        for (i, pixel) in self.pixels.chunks_exact(4).enumerate() {
            if pixel[3] == 0 { continue; }
            let (x, y) = (i % width, i / width);
            left = left.min(x);
            top = top.min(y);
            right = right.max(x + 1);
            bottom = bottom.max(y + 1);
        }
        (left < right && top < bottom).then(|| [
            left as f64 / width as f64, top as f64 / height as f64,
            right as f64 / width as f64, bottom as f64 / height as f64,
        ])
    }

    /// Keep the measured raster edge for unknown marks. Refine each edge only
    /// when the corresponding native coordinate falls in the same pixel cell.
    pub(crate) fn native_painted_bounds(&self, edges: Option<[f64; 4]>, rotation: i32) -> Option<[f64; 4]> {
        let measured = self.painted_bounds()?;
        let Some([l, t, r, b]) = edges else { return Some(measured) };
        if ![l, t, r, b].iter().all(|v| (0.0..=1.0).contains(v)) || l >= r || t >= b {
            return Some(measured);
        }
        let projected = match rotation {
            0 => [l, t, r, b],
            90 => [1.0 - b, l, 1.0 - t, r],
            180 => [1.0 - r, 1.0 - b, 1.0 - l, 1.0 - t],
            270 => [t, 1.0 - r, b, 1.0 - l],
            _ => return Some(measured),
        };
        let mut refined = measured;
        for (index, edge) in projected.into_iter().enumerate() {
            let size = f64::from(if index % 2 == 0 { self.width } else { self.height });
            let pixel = (measured[index] * size).round();
            let cell = if index < 2 { (edge * size).floor() } else { (edge * size).ceil() };
            if pixel == cell { refined[index] = edge; }
        }
        Some(refined)
    }

    fn rotated(mut self, degrees: i32) -> Result<Self, PdfError> {
        let width = self.width as usize;
        let height = self.height as usize;
        match degrees {
            0 => {}
            180 => {
                for offset in 0..(width * height / 2) {
                    let other = width * height - offset - 1;
                    for channel in 0..4 {
                        self.pixels.swap(offset * 4 + channel, other * 4 + channel);
                    }
                }
            }
            90 | 270 => {
                let mut pixels = filled(self.pixels.len(), 0)?;
                for y in 0..height {
                    for x in 0..width {
                        let (new_x, new_y) = if degrees == 90 {
                            (height - y - 1, x)
                        } else {
                            (y, width - x - 1)
                        };
                        let offset = (y * width + x) * 4;
                        let target = (new_y * height + new_x) * 4;
                        pixels[target..target + 4]
                            .copy_from_slice(&self.pixels[offset..offset + 4]);
                    }
                }
                self.pixels = pixels;
                std::mem::swap(&mut self.width, &mut self.height);
            }
            _ => {
                return Err(PdfError::Invalid(
                    "PDF raster rotation is not a multiple of 90",
                ));
            }
        }
        Ok(self)
    }
}

fn filled(len: usize, value: u8) -> Result<Vec<u8>, PdfError> {
    let mut bytes = Vec::new();
    bytes.try_reserve_exact(len).map_err(|_| PdfError::Limit)?;
    bytes.resize(len, value);
    Ok(bytes)
}

fn raster_extent(
    width: f64,
    height: f64,
    dpi: u32,
    max_pixels: usize,
) -> Result<(u32, u32), PdfError> {
    if !width.is_finite()
        || !height.is_finite()
        || width <= 0.0
        || height <= 0.0
        || !(1..=600).contains(&dpi)
    {
        return Err(PdfError::Invalid("Invalid PDF raster geometry"));
    }
    // Reserve room for rounding a fractional extent and cap each texture axis.
    let scale = (f64::from(dpi) / 72.0)
        .min(MAX_RASTER_SIDE / width.max(height))
        .min(((max_pixels as f64) / width / height).sqrt());
    let w = (width * scale).floor().max(1.0) as u32;
    let h = (height * scale).floor().max(1.0) as u32;
    if (w as usize) * (h as usize) > max_pixels {
        return Err(PdfError::Limit);
    }
    Ok((w, h))
}

/// Rasterize a single visible page. This derived image follows the source the
/// editor opened and its pending page rotation. Saving uses the native page tree.
pub fn render_pdf_page(
    source: Option<Vec<u8>>,
    page: &PdfPageSpec,
    dpi: u32,
    include_annotations: bool,
    working_bytes: usize,
    output_bytes: usize,
) -> Result<PdfRaster, PdfError> {
    render_pdf_page_with_images(
        source,
        page,
        dpi,
        include_annotations,
        PdfImageInputs::default(),
        working_bytes,
        output_bytes,
    )
}

pub(crate) fn render_pdf_page_with_images(
    source: Option<Vec<u8>>,
    page: &PdfPageSpec,
    dpi: u32,
    include_annotations: bool,
    images: PdfImageInputs<'_>,
    working_bytes: usize,
    output_bytes: usize,
) -> Result<PdfRaster, PdfError> {
    render_pdf_page_with_images_mode(source, page, dpi, include_annotations, images, working_bytes, output_bytes, false)
}

pub(crate) fn render_pdf_page_with_images_mode(
    mut source: Option<Vec<u8>>,
    page: &PdfPageSpec,
    dpi: u32,
    include_annotations: bool,
    images: PdfImageInputs<'_>,
    working_bytes: usize,
    output_bytes: usize,
    bounds_only: bool,
) -> Result<PdfRaster, PdfError> {
    if ![0, 90, 180, 270].contains(&page.rotation) {
        return Err(PdfError::Invalid("Invalid PDF page rotation"));
    }
    let mut source_index = page.source_index;
    if needs_page_appearance(page, include_annotations) {
        // Render the same appearance streams the writer will publish.
        // A temporary single-page native document also handles new blank pages.
        let updated = page_tree::write_pdf_for_output(
            source.as_deref(),
            std::slice::from_ref(page),
            images,
            working_bytes,
            working_bytes / 6,
            include_annotations,
        )?;
        source = Some(updated);
        source_index = Some(0);
    }
    let retained = source
        .as_ref()
        .map_or(0, |bytes| bytes.len().saturating_mul(6));
    let available = working_bytes.saturating_sub(retained);
    let Some(index) = source_index else {
        let max_pixels = pixel_budget(available, output_bytes)?;
        let (width, height) = raster_extent(page.width, page.height, dpi, max_pixels)?;
        let pixels = filled(width as usize * height as usize * 4, if bounds_only { 0 } else { 255 })?;
        return PdfRaster {
            width,
            height,
            pixels,
        }
        .rotated(page.rotation);
    };
    let source = source.ok_or(PdfError::Invalid("PDF page requires a source document"))?;
    let document = PdfDocument::from_bytes(source).map_err(PdfError::Render)?;
    render_pdf_page_from_document_mode(
        &document,
        index,
        page,
        dpi,
        include_annotations,
        available,
        output_bytes,
        bounds_only,
    )
}

pub(crate) fn needs_page_appearance(page: &PdfPageSpec, include_annotations: bool) -> bool {
    !page.text_edits.is_empty()
        || page.content_objects.is_some()
        || include_annotations
            && (page.element_stack.is_some() || !page.links.is_empty()
                || !page.remove_link_ordinals.is_empty()
                || !page.annotations.is_empty()
                || !page.remove_annotation_ordinals.is_empty()
                || !page.annotation_order.is_empty()
                || !page.form_values.is_empty())
}

fn pixel_budget(available_working_bytes: usize, output_bytes: usize) -> Result<usize, PdfError> {
    let max_pixels = MAX_RASTER_PIXELS
        .min(output_bytes / 4)
        .min(available_working_bytes / WORKING_BYTES_PER_PIXEL);
    if max_pixels == 0 {
        return Err(PdfError::Limit);
    }
    Ok(max_pixels)
}

pub(crate) fn render_pdf_page_from_document(
    document: &PdfDocument,
    source_index: usize,
    page: &PdfPageSpec,
    dpi: u32,
    include_annotations: bool,
    available_working_bytes: usize,
    output_bytes: usize,
) -> Result<PdfRaster, PdfError> {
    render_pdf_page_from_document_mode(document, source_index, page, dpi, include_annotations, available_working_bytes, output_bytes, false)
}

pub(crate) fn render_pdf_page_from_document_mode(
    document: &PdfDocument,
    source_index: usize,
    page: &PdfPageSpec,
    dpi: u32,
    include_annotations: bool,
    available_working_bytes: usize,
    output_bytes: usize,
    bounds_only: bool,
) -> Result<PdfRaster, PdfError> {
    if ![0, 90, 180, 270].contains(&page.rotation) {
        return Err(PdfError::Invalid("Invalid PDF page rotation"));
    }
    let max_pixels = pixel_budget(available_working_bytes, output_bytes)?;
    let (width, height) = raster_extent(page.width, page.height, dpi, max_pixels)?;
    if document.is_encrypted() {
        return Err(PdfError::Protected);
    }
    let info = document
        .get_page_info(source_index)
        .map_err(PdfError::Render)?;
    let source_rotation = info.rotation;
    let visible = search::page_crop(info.media_box, info.crop_box);
    let scale = (f64::from(width) / f64::from(visible.width))
        .min(f64::from(height) / f64::from(visible.height));
    // pdf_oxide 0.3.78 chooses the fit scale from MediaBox; its raster then
    // clips to CropBox. Pass the equivalent MediaBox extent at our crop scale.
    let fit = |extent: f32| {
        (f64::from(extent.max(1.0)) * scale)
            .round()
            .clamp(1.0, f64::from(u32::MAX)) as u32
    };
    let (fit_width, fit_height) = if source_rotation.rem_euclid(180) == 0 {
        (fit(info.media_box.width), fit(info.media_box.height))
    } else {
        (fit(info.media_box.height), fit(info.media_box.width))
    };
    let mut options = RenderOptions::with_dpi(dpi).as_raw();
    options.max_output_pixels = max_pixels as u64;
    options.render_annotations = include_annotations;
    if bounds_only { options.background = None; }
    let image = rendering::render_page_fit(document, source_index, fit_width, fit_height, &options)
        .map_err(PdfError::Render)?;
    let pixels = (image.width as usize).saturating_mul(image.height as usize);
    if pixels == 0 || pixels > max_pixels || pixels.saturating_mul(4) != image.data.len() {
        return Err(PdfError::Limit);
    }
    PdfRaster {
        width: image.width,
        height: image.height,
        pixels: image.data,
    }
    .rotated((page.rotation - source_rotation.rem_euclid(360)).rem_euclid(360))
}

#[cfg(test)]
mod tests {
    use super::{PdfPageSpec, PdfRaster, needs_page_appearance};
    use crate::navigation::link_write::{PdfLinkSpec, PdfLinkTargetSpec};

    #[test]
    fn source_link_moves_and_removals_invalidate_the_visible_annotation_raster() {
        let mut page = PdfPageSpec::new(Some(0), 200.0, 300.0, 0);
        assert!(!needs_page_appearance(&page, true));
        let mut link = PdfLinkSpec::new(
            "link-0-2".into(), [0.2, 0.2, 0.4, 0.4], PdfLinkTargetSpec::Original,
        );
        link.replace_ordinal = Some(2);
        link.translation = Some([0.1, 0.1]);
        page.links.push(link);
        assert!(needs_page_appearance(&page, true));
        assert!(!needs_page_appearance(&page, false));
        page.links.clear();
        page.remove_link_ordinals.push(2);
        assert!(needs_page_appearance(&page, true));
        assert!(!needs_page_appearance(&page, false));
    }

    #[test]
    fn raster_quarter_turns_preserve_top_left_pixel_order() {
        let raster = || PdfRaster {
            width: 2,
            height: 3,
            pixels: (1..=6).flat_map(|value| [value, 0, 0, 255]).collect(),
        };
        let clockwise = raster().rotated(90).unwrap();
        assert_eq!((clockwise.width, clockwise.height), (3, 2));
        assert_eq!(
            clockwise
                .pixels
                .chunks_exact(4)
                .map(|pixel| pixel[0])
                .collect::<Vec<_>>(),
            [5, 3, 1, 6, 4, 2]
        );
        let counterclockwise = raster().rotated(270).unwrap();
        assert_eq!(
            counterclockwise
                .pixels
                .chunks_exact(4)
                .map(|pixel| pixel[0])
                .collect::<Vec<_>>(),
            [2, 4, 6, 1, 3, 5]
        );
    }
}

#[cfg(test)]
mod painted_bounds_tests {
    use super::PdfRaster;

    #[test]
    fn native_edges_respect_other_marks_rotation_and_empty_paper() {
        let mut image = PdfRaster { width: 4, height: 4, pixels: vec![0; 64] };
        let native = Some([0.125, 0.375, 0.625, 0.875]);
        assert_eq!(image.native_painted_bounds(native, 90), None);
        for i in [0, 10] { image.pixels[4 * i + 3] = 255; }
        assert_eq!(image.native_painted_bounds(native, 90), Some([0.125, 0.125, 0.625, 0.625]));
        // Another mark in the final column must still determine the right edge.
        image.pixels[15] = 255;
        assert_eq!(image.native_painted_bounds(native, 90), Some([0.125, 0.125, 1.0, 0.625]));
        assert_eq!(image.native_painted_bounds(Some([0.0, 0.0, f64::NAN, 1.0]), 0), image.painted_bounds());
    }

    #[test]
    fn alpha_bounds_include_white_and_partial_coverage_after_rotation() {
        let mut image = PdfRaster { width: 4, height: 2, pixels: vec![0; 32] };
        assert_eq!(image.painted_bounds(), None);
        image.pixels[4..8].fill(255);
        image.pixels[11] = 1;
        assert_eq!(image.painted_bounds(), Some([0.25, 0.0, 0.75, 0.5]));
        let turned = image.rotated(90).expect("quarter turn");
        assert_eq!(turned.painted_bounds(), Some([0.5, 0.25, 1.0, 0.75]));
    }
}
