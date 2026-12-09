use std::ops::Range;

use pdf_oxide::PdfDocument;
use pdf_oxide::geometry::Rect;
use pdf_oxide::layout::TextSpan;
use regex::{self, Regex, RegexBuilder};
use serde::{Deserialize, Serialize};

use crate::content::text_layer::{self, TextNeighbor};
use crate::document::page_tree::PdfError;

const MAX_QUERY_BYTES: usize = 1024;
const MAX_PAGE_TEXT_BYTES: usize = 4 * 1024 * 1024;
const MAX_RESULTS: usize = 2000;
const MAX_RECTANGLES: usize = 1024;

#[derive(Debug, Clone, Copy, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfSearchPage {
    pub source_index: usize,
    pub rotation: i32,
}

impl PdfSearchPage {
    pub fn new(source_index: usize, rotation: i32) -> Self {
        Self {
            source_index,
            rotation,
        }
    }
}

#[derive(Debug, Clone, Copy, Serialize)]
#[non_exhaustive]
pub struct PdfSearchRectangle {
    pub x: f64,
    pub y: f64,
    pub width: f64,
    pub height: f64,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct PdfSearchMatch {
    pub source_index: usize,
    pub text: String,
    pub rectangles: Vec<PdfSearchRectangle>,
}

#[derive(Debug, Default, Serialize)]
#[non_exhaustive]
pub struct PdfSearchOutcome {
    pub matches: Vec<PdfSearchMatch>,
    pub truncated: bool,
}

pub struct PdfSearch {
    document: PdfDocument,
    pattern: Regex,
    outcome: PdfSearchOutcome,
    available_result_bytes: usize,
}

impl PdfSearch {
    /// Match literal text and the case/whole-word controls from ONLYOFFICE
    /// web-apps f79972a4, apps/pdfeditor/main/app/controller/Search.js:206-218.
    pub fn new(
        bytes: Vec<u8>,
        query: &str,
        match_case: bool,
        whole_word: bool,
        working_bytes: usize,
        output_bytes: usize,
    ) -> Result<Self, PdfError> {
        let query = query.trim();
        if query.is_empty() || query.len() > MAX_QUERY_BYTES {
            return Err(PdfError::Invalid("Invalid PDF search query length"));
        }
        if bytes.len() > working_bytes / 6 || output_bytes < 64 {
            return Err(PdfError::Limit);
        }
        let literal = regex::escape(query);
        let pattern = if whole_word {
            format!(r"\b{literal}\b")
        } else {
            literal
        };
        let pattern = RegexBuilder::new(&pattern)
            .case_insensitive(!match_case)
            .size_limit(512 * 1024)
            .dfa_size_limit(512 * 1024)
            .build()
            .map_err(|_| PdfError::Invalid("Invalid PDF search expression"))?;
        let document = PdfDocument::from_bytes(bytes).map_err(PdfError::Render)?;
        if document.is_encrypted() {
            return Err(PdfError::Protected);
        }
        Ok(Self {
            document,
            pattern,
            outcome: PdfSearchOutcome::default(),
            available_result_bytes: output_bytes.min(4 * 1024 * 1024) - 64,
        })
    }

    /// Returns false once the result budget has been reached.
    pub fn scan_page(&mut self, page: PdfSearchPage) -> Result<bool, PdfError> {
        if ![0, 90, 180, 270].contains(&page.rotation) {
            return Err(PdfError::Invalid("Invalid PDF search page rotation"));
        }
        let info = self
            .document
            .get_page_info(page.source_index)
            .map_err(PdfError::Render)?;
        let spans = self
            .document
            .extract_spans(page.source_index)
            .map_err(PdfError::Render)?;
        let crop = page_crop(info.media_box, info.crop_box);
        let (text, positions) = searchable_text(&spans, info.media_box, crop)?;
        for hit in self.pattern.find_iter(&text) {
            let start_span = positions.partition_point(|span| span.end <= hit.start());
            let mut rectangles = Vec::new();
            for (span, position) in spans[start_span..].iter().zip(&positions[start_span..]) {
                if position.start >= hit.end() {
                    break;
                }
                let from = hit.start().saturating_sub(position.start);
                let to = hit.end().min(position.end) - position.start;
                if from >= to {
                    continue;
                }
                for rectangle in
                    match_rectangles(span, from..to, info.media_box, crop, page.rotation)?
                {
                    if rectangles.len() == MAX_RECTANGLES {
                        self.outcome.truncated = true;
                        return Ok(false);
                    }
                    rectangles.push(rectangle);
                }
            }
            if rectangles.is_empty() {
                continue;
            }
            let required = 128 + hit.as_str().len() + 128 * rectangles.len();
            if self.outcome.matches.len() == MAX_RESULTS || required > self.available_result_bytes {
                self.outcome.truncated = true;
                return Ok(false);
            }
            self.available_result_bytes -= required;
            self.outcome.matches.push(PdfSearchMatch {
                source_index: page.source_index,
                text: hit.as_str().to_string(),
                rectangles,
            });
        }
        Ok(true)
    }

    pub fn finish(self) -> PdfSearchOutcome {
        self.outcome
    }
}

fn match_rectangles(
    span: &TextSpan,
    range: Range<usize>,
    media: Rect,
    crop: Rect,
    rotation: i32,
) -> Result<Vec<PdfSearchRectangle>, PdfError> {
    let transformed = span.rotation_degrees != 0.0
        || span.wmode != 0
        || span.mirrored
        || span.page_rotation_applied != 0
        || span.rtl_draw_logical;
    if !transformed || (range.start == 0 && range.end == span.text.len()) {
        return Ok(screen_rectangle(
            match_box(span, range.start, range.end),
            span.page_rotation_applied,
            media,
            crop,
            rotation,
        )
        .into_iter()
        .collect());
    }
    let start = span.text[..range.start].encode_utf16().count();
    let end = start + span.text[range].encode_utf16().count();
    let characters = span.text.chars().count();
    if characters > 32_768 {
        return Err(PdfError::Limit);
    }
    let rectangles = text_layer::span_glyphs(span, characters, media, crop, rotation)?
        .into_iter()
        .filter(|glyph| glyph.start >= start && glyph.end <= end)
        .map(|glyph| glyph.rectangle);
    if span.rotation_degrees != 0.0 {
        return Ok(rectangles.collect());
    }
    let bounds = rectangles.reduce(|left, right| {
        let x = left.x.min(right.x);
        let y = left.y.min(right.y);
        PdfSearchRectangle {
            x,
            y,
            width: (left.x + left.width).max(right.x + right.width) - x,
            height: (left.y + left.height).max(right.y + right.height) - y,
        }
    });
    Ok(bounds.into_iter().collect())
}

fn searchable_text(
    spans: &[TextSpan],
    media: Rect,
    crop: Rect,
) -> Result<(String, Vec<Range<usize>>), PdfError> {
    let mut text = String::new();
    let mut positions = Vec::new();
    let mut source_bytes = 0usize;
    let mut previous = None;
    for span in spans {
        source_bytes = source_bytes.saturating_add(span.text.len() + 1);
        if source_bytes > MAX_PAGE_TEXT_BYTES {
            return Err(PdfError::Limit);
        }
        let rectangle =
            screen_rectangle(span.page_bbox(), span.page_rotation_applied, media, crop, 0);
        let Some(rectangle) = rectangle.filter(|_| !span.text.is_empty()) else {
            positions.push(text.len()..text.len());
            continue;
        };
        let current = TextNeighbor::new(span, rectangle, crop.width);
        if previous.is_some_and(|previous| !current.separator_after(previous).is_empty())
            && !text.ends_with(char::is_whitespace)
            && !span.text.starts_with(char::is_whitespace)
        {
            text.push(' ');
        }
        previous = Some(current);
        let start = text.len();
        text.push_str(&span.text);
        positions.push(start..text.len());
    }
    Ok((text, positions))
}

fn match_box(span: &TextSpan, from: usize, to: usize) -> Rect {
    if (from == 0 && to == span.text.len())
        || span.rotation_degrees != 0.0
        || span.wmode != 0
        || span.mirrored
        || span.page_rotation_applied != 0
        || span.rtl_draw_logical
    {
        return span.page_bbox();
    }
    let start = span.text[..from].chars().count();
    let end = start + span.text[from..to].chars().count();
    let count = span.text.chars().count();
    // Use glyph metrics when the extractor supplied a complete run; a uniform
    // advance is the fallback for spans with repaired or synthesized text.
    let at = |index| {
        if index == count {
            return span.bbox.x + span.bbox.width;
        }
        if span.char_x_offsets.len() == count {
            return span.char_x_offsets[index];
        }
        if span.char_widths.len() == count {
            return span.bbox.x + span.char_widths[..index].iter().sum::<f32>();
        }
        span.bbox.x + span.bbox.width * index as f32 / count as f32
    };
    let x = at(start);
    let width = at(end) - x;
    if x.is_finite() && width.is_finite() && width > 0.0 {
        Rect::new(x, span.bbox.y, width, span.bbox.height)
    } else {
        span.page_bbox()
    }
}

pub(crate) fn page_crop(media: Rect, crop: Option<Rect>) -> Rect {
    let Some(crop) = crop else { return media };
    let x = media.x.max(crop.x);
    let y = media.y.max(crop.y);
    let right = (media.x + media.width).min(crop.x + crop.width);
    let top = (media.y + media.height).min(crop.y + crop.height);
    if right > x && top > y {
        Rect::new(x, y, right - x, top - y)
    } else {
        media
    }
}

pub(crate) fn screen_rectangle(
    bounds: Rect,
    applied_rotation: i32,
    media: Rect,
    crop: Rect,
    rotation: i32,
) -> Option<PdfSearchRectangle> {
    let convert = |x: f32, y: f32| {
        let local_x = x - media.x;
        let local_y = y - media.y;
        let (raw_x, raw_y) = match applied_rotation.rem_euclid(360) {
            90 => (media.width - local_y, local_x),
            180 => (media.width - local_x, media.height - local_y),
            270 => (local_y, media.height - local_x),
            _ => (local_x, local_y),
        };
        let x = f64::from((raw_x + media.x - crop.x) / crop.width);
        let y = f64::from((raw_y + media.y - crop.y) / crop.height);
        match rotation {
            90 => (y, x),
            180 => (1.0 - x, y),
            270 => (1.0 - y, 1.0 - x),
            _ => (x, 1.0 - y),
        }
    };
    let (x1, y1) = convert(bounds.x, bounds.y);
    let (x2, y2) = convert(bounds.x + bounds.width, bounds.y + bounds.height);
    if [x1, y1, x2, y2].iter().any(|value| !value.is_finite()) {
        return None;
    }
    let x = x1.min(x2).max(0.0);
    let y = y1.min(y2).max(0.0);
    let width = x1.max(x2).min(1.0) - x;
    let height = y1.max(y2).min(1.0) - y;
    (width > 0.0 && height > 0.0).then_some(PdfSearchRectangle {
        x,
        y,
        width,
        height,
    })
}

#[cfg(test)]
mod tests {
    use pdf_oxide::geometry::Rect;
    use pdf_oxide::layout::TextSpan;

    use super::{screen_rectangle, searchable_text};

    #[test]
    fn search_joins_adjacent_style_runs_and_keeps_spaces_and_page_crop() {
        let span = |text: &str, x, y, width| TextSpan {
            text: text.to_owned(),
            bbox: Rect::new(x, y, width, 10.0),
            font_size: 10.0,
            ..TextSpan::default()
        };
        let spans = [
            span("Al", 5.0, 70.0, 8.0),
            span("pha", 13.0, 70.0, 14.0),
            span("Beta", 33.0, 70.0, 20.0),
            span("hidden", 65.0, 70.0, 30.0),
            span("Gamma", 5.0, 50.0, 30.0),
        ];
        let media = Rect::new(0.0, 0.0, 100.0, 100.0);
        let crop = Rect::new(0.0, 0.0, 60.0, 100.0);
        let (text, positions) =
            searchable_text(&spans, media, crop).expect("build the search text");
        assert_eq!(text, "Alpha Beta Gamma", "same-word spans must stay joined");
        assert_eq!(
            positions,
            [0..2, 2..5, 6..10, 10..10, 11..16],
            "each match range must still index its source span"
        );
    }

    #[test]
    fn cropped_pdf_text_rectangles_follow_a_pending_clockwise_turn() {
        let media = Rect::new(0.0, 0.0, 300.0, 400.0);
        let crop = Rect::new(50.0, 100.0, 200.0, 200.0);
        let hit = Rect::new(75.0, 125.0, 50.0, 25.0);
        let upright = screen_rectangle(hit, 0, media, crop, 0).unwrap();
        assert_eq!(
            (upright.x, upright.y, upright.width, upright.height),
            (0.125, 0.75, 0.25, 0.125)
        );
        let rotated = screen_rectangle(hit, 0, media, crop, 90).unwrap();
        assert_eq!(
            (rotated.x, rotated.y, rotated.width, rotated.height),
            (0.125, 0.125, 0.125, 0.25)
        );
        let already_rotated = Rect::new(125.0, 175.0, 25.0, 50.0);
        let retained = screen_rectangle(already_rotated, 90, media, crop, 90).unwrap();
        assert_eq!(
            (retained.x, retained.y, retained.width, retained.height),
            (rotated.x, rotated.y, rotated.width, rotated.height)
        );
    }
}
