use pdf_oxide::PdfDocument;
use pdf_oxide::geometry::Rect;
use pdf_oxide::layout::TextSpan;
use serde::Serialize;

use crate::content::search::{self, PdfSearchPage, PdfSearchRectangle};
use crate::document::page_tree::PdfError;

const MAX_PAGE_SPANS: usize = 8_192;
const MAX_PAGE_GLYPHS: usize = 32_768;
const MAX_PAGE_TEXT_BYTES: usize = 1024 * 1024;
const MAX_OUTPUT_BYTES: usize = 8 * 1024 * 1024;
const GLYPH_OUTPUT_BYTES: usize = 144;
const SPAN_OUTPUT_BYTES: usize = 256;

/// A selectable character and its UTF-16 range in the containing span.
#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct PdfTextGlyph {
    pub start: usize,
    pub end: usize,
    pub rectangle: PdfSearchRectangle,
}

/// A visible PDF text run and its font, offsets, and normalized page geometry.
#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct PdfTextSpan {
    pub id: String,
    pub text: String,
    pub font_name: String,
    pub font_size: f64,
    pub bold: bool,
    pub italic: bool,
    pub separator_before: &'static str,
    pub rectangle: PdfSearchRectangle,
    pub glyphs: Vec<PdfTextGlyph>,
}

/// Read one page for the PDF Select tool and copy flow, corresponding to
/// ONLYOFFICE web-apps f79972a4 controller/Toolbar.js onSelectTool/onSelectAll.
pub fn read_pdf_text(
    bytes: Vec<u8>,
    page: PdfSearchPage,
    working_bytes: usize,
    output_bytes: usize,
) -> Result<Vec<PdfTextSpan>, PdfError> {
    if bytes.len() > working_bytes / 6 || output_bytes < 64 {
        return Err(PdfError::Limit);
    }
    let document = PdfDocument::from_bytes(bytes).map_err(PdfError::Render)?;
    if document.is_encrypted() {
        return Err(PdfError::Protected);
    }
    read_pdf_text_page(&document, page, output_bytes)
}

pub(crate) fn read_pdf_text_page(
    document: &PdfDocument,
    page: PdfSearchPage,
    output_bytes: usize,
) -> Result<Vec<PdfTextSpan>, PdfError> {
    if ![0, 90, 180, 270].contains(&page.rotation) {
        return Err(PdfError::Invalid("Invalid PDF text page rotation"));
    }
    if output_bytes < 64 {
        return Err(PdfError::Limit);
    }
    let info = document
        .get_page_info(page.source_index)
        .map_err(PdfError::Render)?;
    let spans = document
        .extract_spans(page.source_index)
        .map_err(PdfError::Render)?;
    let crop = search::page_crop(info.media_box, info.crop_box);
    collect_spans(spans, page, info.media_box, crop, output_bytes)
}

fn collect_spans(
    spans: Vec<TextSpan>,
    page: PdfSearchPage,
    media: Rect,
    crop: Rect,
    output_bytes: usize,
) -> Result<Vec<PdfTextSpan>, PdfError> {
    if spans.len() > MAX_PAGE_SPANS {
        return Err(PdfError::Limit);
    }
    let mut output = Vec::new();
    let mut glyph_count = 0usize;
    let mut text_bytes = 0usize;
    let mut available_bytes = output_bytes.min(MAX_OUTPUT_BYTES).saturating_sub(64);
    let mut previous = None;
    for (index, span) in spans.into_iter().enumerate() {
        if span.text.is_empty() {
            continue;
        }
        text_bytes = text_bytes
            .saturating_add(span.text.len())
            .saturating_add(span.font_name.len());
        if text_bytes > MAX_PAGE_TEXT_BYTES {
            return Err(PdfError::Limit);
        }
        let count = span.text.chars().count();
        glyph_count = glyph_count.saturating_add(count);
        if glyph_count > MAX_PAGE_GLYPHS {
            return Err(PdfError::Limit);
        }
        let bounds = span.page_bbox();
        let Some(rectangle) = search::screen_rectangle(
            bounds,
            span.page_rotation_applied,
            media,
            crop,
            page.rotation,
        ) else {
            continue;
        };
        let required = SPAN_OUTPUT_BYTES
            + (span.text.len() + span.font_name.len()) * 6
            + count * GLYPH_OUTPUT_BYTES;
        available_bytes = available_bytes
            .checked_sub(required)
            .ok_or(PdfError::Limit)?;
        let glyphs = span_glyphs(&span, count, media, crop, page.rotation)?;
        if glyphs.is_empty() {
            continue;
        }
        let line_rect =
            search::screen_rectangle(bounds, span.page_rotation_applied, media, crop, 0)
                .ok_or(PdfError::Invalid("Invalid PDF text line bounds"))?;
        let font_size = if span.font_size.is_finite() && span.font_size >= 0.0 {
            f64::from(span.font_size)
        } else {
            0.0
        };
        let current = TextNeighbor::new(&span, line_rect, crop.width);
        let separator_before = previous.map_or("", |previous| current.separator_after(previous));
        previous = Some(current);
        output.push(PdfTextSpan {
            id: format!("text-{}-{index}", page.source_index),
            text: span.text,
            font_name: span.font_name,
            font_size,
            bold: span.font_weight.is_bold(),
            italic: span.is_italic,
            separator_before,
            rectangle,
            glyphs,
        });
    }
    Ok(output)
}

pub(crate) fn span_glyphs(
    span: &TextSpan,
    count: usize,
    media: Rect,
    crop: Rect,
    rotation: i32,
) -> Result<Vec<PdfTextGlyph>, PdfError> {
    let mut glyphs = Vec::new();
    glyphs
        .try_reserve_exact(count)
        .map_err(|_| PdfError::Limit)?;
    let frame = RunFrame::new(span);
    let vertical = span.wmode != 0;
    let length = if vertical { frame.height } else { frame.width };
    let widths = (span.char_widths.len() == count).then_some(span.char_widths.as_slice());
    let width_sum = widths.map_or(0.0, |widths| widths.iter().copied().sum::<f32>());
    let has_widths = width_sum.is_finite()
        && width_sum > 0.0
        && span.char_widths.iter().all(|width| *width >= 0.0);
    let has_origins = !vertical
        && span.rotation_degrees == 0.0
        && !span.mirrored
        && frame.page_rotation == 0
        && span.char_x_offsets.len() == count
        && span.char_x_offsets.iter().all(|&x| {
            x.is_finite() && x >= span.bbox.x - 0.5 && x <= span.bbox.x + span.bbox.width + 0.5
        });
    let mut advance = 0.0;
    let mut offset = 0;
    for (index, character) in span.text.chars().enumerate() {
        let start = offset;
        offset += character.len_utf16();
        let width = if has_widths {
            span.char_widths[index] * (length / width_sum)
        } else {
            length / count as f32
        };
        let end = (advance + width).min(length);
        let (left, right) = if has_origins {
            let origin = span.char_x_offsets[index] - span.bbox.x;
            let right = span
                .char_x_offsets
                .get(index + 1)
                .map(|value| *value - span.bbox.x)
                .filter(|&next| next > origin && next - origin <= span.font_size * 1.5)
                .unwrap_or(origin + width);
            (origin.max(0.0), right.min(length))
        } else if span.rtl_draw_logical || vertical {
            (length - end, length - advance)
        } else {
            (advance, end)
        };
        advance = end;
        let bounds = if vertical {
            frame.bounds(0.0, left, frame.width, right)
        } else {
            frame.bounds(left, 0.0, right, frame.height)
        };
        if left < right
            && let Some(rectangle) =
                search::screen_rectangle(bounds, frame.page_rotation, media, crop, rotation)
        {
            glyphs.push(PdfTextGlyph {
                start,
                end: offset,
                rectangle,
            });
        }
    }
    Ok(glyphs)
}

// TextSpan::bbox stores advance and height in the run's own frame. Recover
// that frame's axes before projecting each glyph through the search geometry.
struct RunFrame {
    origin: (f32, f32),
    along: (f32, f32),
    across: (f32, f32),
    width: f32,
    height: f32,
    page_rotation: i32,
}

impl RunFrame {
    fn new(span: &TextSpan) -> Self {
        let bbox = span.bbox;
        let page_rotation = span.page_rotation_applied.rem_euclid(360);
        let (sin, cos) = span.rotation_degrees.to_radians().sin_cos();
        let reflection = if span.mirrored && span.rotation_degrees != 0.0 {
            -1.0
        } else {
            1.0
        };
        let rotate = |x: f32, y: f32| match page_rotation {
            90 => (y, -x),
            180 => (-x, -y),
            270 => (-y, x),
            _ => (x, y),
        };
        let (x, y, width, height) = match page_rotation {
            90 => (bbox.x, bbox.y + bbox.height, bbox.height, bbox.width),
            180 => (
                bbox.x + bbox.width,
                bbox.y + bbox.height,
                bbox.width,
                bbox.height,
            ),
            270 => (bbox.x + bbox.width, bbox.y, bbox.height, bbox.width),
            _ => (bbox.x, bbox.y, bbox.width, bbox.height),
        };
        Self {
            origin: (x, y),
            along: rotate(cos, sin),
            across: rotate(-sin * reflection, cos * reflection),
            width,
            height,
            page_rotation,
        }
    }

    fn bounds(&self, left: f32, bottom: f32, right: f32, top: f32) -> Rect {
        let corners = [(left, bottom), (right, bottom), (left, top), (right, top)];
        let mut min_x = f32::INFINITY;
        let mut min_y = f32::INFINITY;
        let mut max_x = f32::NEG_INFINITY;
        let mut max_y = f32::NEG_INFINITY;
        for (x, y) in corners {
            let page_x = self.origin.0 + x * self.along.0 + y * self.across.0;
            let page_y = self.origin.1 + x * self.along.1 + y * self.across.1;
            min_x = min_x.min(page_x);
            min_y = min_y.min(page_y);
            max_x = max_x.max(page_x);
            max_y = max_y.max(page_y);
        }
        Rect::new(min_x, min_y, max_x - min_x, max_y - min_y)
    }
}

#[derive(Clone, Copy)]
pub(crate) struct TextNeighbor {
    rectangle: PdfSearchRectangle,
    em_width: f64,
    horizontal: bool,
    rtl: bool,
    starts_space: bool,
    ends_space: bool,
    starts_line: bool,
    ends_line: bool,
}

impl TextNeighbor {
    pub(crate) fn new(span: &TextSpan, rectangle: PdfSearchRectangle, page_width: f32) -> Self {
        Self {
            rectangle,
            em_width: f64::from(span.font_size.max(0.0)) / f64::from(page_width),
            horizontal: span.wmode == 0 && span.rotation_degrees == 0.0 && !span.mirrored,
            rtl: span.rtl_draw_logical,
            starts_space: span.text.starts_with(char::is_whitespace),
            ends_space: span.text.ends_with(char::is_whitespace),
            starts_line: span.text.starts_with(['\r', '\n']),
            ends_line: span.text.ends_with(['\r', '\n']),
        }
    }

    pub(crate) fn separator_after(self, previous: Self) -> &'static str {
        if previous.ends_line || self.starts_line {
            return "";
        }
        let a = previous.rectangle;
        let b = self.rectangle;
        let overlap = (a.y + a.height).min(b.y + b.height) - a.y.max(b.y);
        if !previous.horizontal
            || !self.horizontal
            || previous.rtl != self.rtl
            || overlap < a.height.min(b.height) * 0.4
        {
            return "\n";
        }
        let em_width = previous.em_width.min(self.em_width);
        let (gap, backwards) = if self.rtl {
            (a.x - b.x - b.width, b.x - a.x)
        } else {
            (b.x - a.x - a.width, a.x - b.x)
        };
        if backwards > em_width {
            "\n"
        } else if !previous.ends_space && !self.starts_space && gap > em_width * 0.2 {
            " "
        } else {
            ""
        }
    }
}

#[cfg(test)]
mod tests {
    use lopdf::{Document, Object, Stream, dictionary};
    use pdf_oxide::geometry::Rect;
    use pdf_oxide::layout::TextSpan;

    use super::{MAX_PAGE_GLYPHS, collect_spans, read_pdf_text};
    use crate::content::search::PdfSearchPage;
    use crate::document::page_tree::PdfError;

    fn native_pdf() -> Vec<u8> {
        let mut document = Document::with_version("1.7");
        let pages = document.new_object_id();
        let font = document.add_object(dictionary! {
            "Type" => "Font", "Subtype" => "Type1", "BaseFont" => "Helvetica-BoldOblique",
        });
        let content = document.add_object(Stream::new(
            dictionary! {},
            b"BT /F1 18 Tf 40 220 Td (Native) Tj ET".to_vec(),
        ));
        let page = document.add_object(dictionary! {
            "Type" => "Page", "Parent" => pages,
            "MediaBox" => vec![0.into(), 0.into(), 300.into(), 400.into()],
            "CropBox" => vec![10.into(), 20.into(), 250.into(), 300.into()],
            "Resources" => dictionary! { "Font" => dictionary! { "F1" => font } },
            "Contents" => content,
        });
        document.objects.insert(
            pages,
            dictionary! {
                "Type" => "Pages", "Kids" => vec![Object::Reference(page)], "Count" => 1,
            }
            .into(),
        );
        let root = document.add_object(dictionary! { "Type" => "Catalog", "Pages" => pages });
        document.trailer.set("Root", root);
        let mut bytes = Vec::new();
        document
            .save_to(&mut bytes)
            .expect("serialize native selectable text fixture");
        bytes
    }

    #[test]
    fn native_text_retains_glyph_ids_and_font_style_across_page_rotation() {
        let bytes = native_pdf();
        let max_working = 8 * 1024 * 1024;
        let max_output = 128 * 1024;
        let upright = read_pdf_text(
            bytes.clone(),
            PdfSearchPage::new(0, 0),
            max_working,
            max_output,
        )
        .expect("read the native run from its cropped page");
        let rotated = read_pdf_text(bytes, PdfSearchPage::new(0, 90), max_working, max_output)
            .expect("map the same native run through a pending rotation");
        assert_eq!(upright.len(), 1, "the fixture has a single unbroken word");
        let span = &upright[0];
        assert_eq!(span.text, "Native");
        assert_eq!(span.font_size, 18.0);
        assert!(
            span.bold && span.italic,
            "the source PDF font has both styles"
        );
        assert_eq!(
            span.glyphs.len(),
            6,
            "all six characters are within the crop box"
        );
        assert_eq!(
            span.id, rotated[0].id,
            "a pending turn preserves the source run identity"
        );
        for (a, b) in span.glyphs.iter().zip(&rotated[0].glyphs) {
            assert_eq!((a.start, a.end), (b.start, b.end));
            let (a, b) = (a.rectangle, b.rectangle);
            let error = [
                b.x - (1.0 - a.y - a.height),
                b.y - a.x,
                b.width - a.height,
                b.height - a.width,
            ];
            assert!(
                error.iter().all(|value| value.abs() < 0.000_001),
                "glyph bounds follow the same clockwise transform as the page: {error:?}"
            );
        }
    }

    #[test]
    fn crop_preserves_utf16_offsets_and_reading_order_separators() {
        let media = Rect::new(0.0, 0.0, 140.0, 100.0);
        let crop = Rect::new(28.0, 0.0, 100.0, 100.0);
        let spans = vec![
            TextSpan {
                text: "A\u{1f600}B".into(),
                bbox: Rect::new(0.0, 70.0, 80.0, 10.0),
                char_x_offsets: vec![2.0, 30.0, 64.0],
                char_widths: vec![10.0, 20.0, 10.0],
                ..TextSpan::default()
            },
            TextSpan {
                text: "two".into(),
                bbox: Rect::new(88.0, 70.0, 21.0, 10.0),
                ..TextSpan::default()
            },
            TextSpan {
                text: "next".into(),
                bbox: Rect::new(38.0, 45.0, 25.0, 10.0),
                ..TextSpan::default()
            },
        ];
        let output = collect_spans(spans, PdfSearchPage::new(3, 0), media, crop, 16 * 1024)
            .expect("derive descriptors without replacing source text");
        let offsets: Vec<_> = output[0]
            .glyphs
            .iter()
            .map(|glyph| (glyph.start, glyph.end))
            .collect();
        assert_eq!(
            offsets,
            [(1, 3), (3, 4)],
            "the cropped A is absent and the emoji occupies two UTF-16 units"
        );
        assert_eq!(output[0].text, "A\u{1f600}B");
        assert_eq!(output[0].separator_before, "");
        assert_eq!(output[1].separator_before, " ");
        assert_eq!(output[2].separator_before, "\n");
    }

    #[test]
    fn over_budget_text_and_metadata_return_an_error() {
        let page = PdfSearchPage::new(0, 0);
        let area = Rect::new(0.0, 0.0, 100.0, 100.0);
        for (count, output_bytes) in [(MAX_PAGE_GLYPHS + 1, 64 * 1024 * 1024), (1, 64)] {
            let spans = vec![TextSpan {
                text: "x".repeat(count),
                bbox: area,
                ..TextSpan::default()
            }];
            assert!(
                matches!(
                    collect_spans(spans, page, area, area, output_bytes),
                    Err(PdfError::Limit)
                ),
                "reject the entire page result when character or reply capacity is exhausted"
            );
        }
    }
}
