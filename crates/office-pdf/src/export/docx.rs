//! Project visible PDF text onto the existing DOCX writer's document model.
//!
//! Reference: ONLYOFFICE x2t 17bd0351, core/DocxRenderer/DocxRenderer.cpp
//! (ProcessPage) and src/logic/Page.cpp (AnalyzeTextLines, BuildParagraphs).

use pdf_oxide::PdfDocument;
use serde::Serialize;

use crate::content::search::PdfSearchPage;
use crate::content::text_layer::{self, PdfTextSpan};
use crate::document::page_tree::PdfError;
use crate::export::download;
use crate::export::rtf::{self, Paper};

const MAX_PAGES: usize = 4_000;
const MAX_TITLE_BYTES: usize = 1_024;
const MODEL_OVERHEAD: usize = 512;
const PAGE_OVERHEAD: usize = 320;
const PARAGRAPH_OVERHEAD: usize = 416;
const RUN_OVERHEAD: usize = 144;
const TWIPS_PER_PIXEL: f64 = 15.0;
const MAX_WORD_PAGE_TWIPS: i32 = 31_680;
const MIN_WORD_PAGE_TWIPS: i32 = 720;

/// The JSON document model accepted by the project's existing DOCX writer.
#[derive(Debug, Serialize)]
pub struct PdfDocxModel {
    kind: &'static str,
    name: String,
    page: PageSetup,
    blocks: Vec<Block>,
}

#[derive(Clone, Copy, Debug, Serialize)]
#[serde(rename_all = "camelCase")]
struct PageSetup {
    width: f64,
    height: f64,
    margin_top: u8,
    margin_right: u8,
    margin_bottom: u8,
    margin_left: u8,
}

impl PageSetup {
    fn from_paper(paper: Paper) -> Result<Self, PdfError> {
        let supported = MIN_WORD_PAGE_TWIPS..=MAX_WORD_PAGE_TWIPS;
        if !supported.contains(&paper.width) || !supported.contains(&paper.height) {
            return Err(PdfError::Invalid(
                "PDF page dimensions are outside Word's page range",
            ));
        }
        Ok(Self {
            width: f64::from(paper.width) / TWIPS_PER_PIXEL,
            height: f64::from(paper.height) / TWIPS_PER_PIXEL,
            margin_top: 0,
            margin_right: 0,
            margin_bottom: 0,
            margin_left: 0,
        })
    }
}

#[derive(Debug, Serialize)]
#[serde(tag = "type", rename_all = "camelCase")]
enum Block {
    Paragraph {
        id: String,
        style: ParagraphStyle,
        runs: Vec<Run>,
    },
    SectionBreak {
        id: String,
        #[serde(rename = "sectionBreak")]
        section_break: SectionBreak,
    },
}

#[derive(Debug, Serialize)]
struct SectionBreak {
    #[serde(rename = "type")]
    kind: &'static str,
    setup: PageSetup,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
struct ParagraphStyle {
    direction: &'static str,
    align: &'static str,
    indent_start: f64,
    indent_end: f64,
    space_before: f64,
    space_after: u8,
    line_height: f64,
    spacing_rule: &'static str,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
struct Run {
    text: String,
    font_family: String,
    font_size: f64,
    bold: bool,
    italic: bool,
}

/// Extract one page at a time and accumulate a budgeted DOCX input model.
pub struct PdfDocxExtract {
    document: PdfDocument,
    title: String,
    page_working_bytes: usize,
    remaining_model_bytes: usize,
    first_paper: Option<PageSetup>,
    blocks: Vec<Block>,
    pages: usize,
}

impl PdfDocxExtract {
    /// Open the PDF and reserve capacity for the serialized conversion model.
    pub fn new(
        source: Vec<u8>,
        title: String,
        working_bytes: usize,
        model_bytes: usize,
    ) -> Result<Self, PdfError> {
        if title.len() > MAX_TITLE_BYTES {
            return Err(PdfError::Limit);
        }
        let available = download::after_source(working_bytes, source.len())?;
        let (page_working_bytes, mut remaining_model_bytes) =
            download::download_budget(available, working_bytes, model_bytes)?;
        let mut title = title;
        title.retain(valid_xml_character);
        charge(&mut remaining_model_bytes, MODEL_OVERHEAD + title.len() * 6)?;
        Ok(Self {
            document: download::open_document(source)?,
            title,
            page_working_bytes,
            remaining_model_bytes,
            first_paper: None,
            blocks: Vec::new(),
            pages: 0,
        })
    }

    /// Project a selected page into real paragraphs and preserve its paper dimensions.
    pub fn append_page(&mut self, page: PdfSearchPage) -> Result<(), PdfError> {
        if self.pages == MAX_PAGES {
            return Err(PdfError::Limit);
        }
        let paper = Paper::from_page(&self.document, page)?;
        let setup = PageSetup::from_paper(paper)?;
        let spans = text_layer::read_pdf_text_page(&self.document, page, self.page_working_bytes)?;
        let mut remaining = self.remaining_model_bytes;
        charge(&mut remaining, PAGE_OVERHEAD)?;
        let first = self.pages == 0;
        let mut blocks = Vec::new();
        blocks
            .try_reserve_exact(spans.len().max(1) + usize::from(!first))
            .map_err(|_| PdfError::Limit)?;
        if !first {
            blocks.push(Block::SectionBreak {
                id: format!("pdf-section-{}", self.pages),
                section_break: SectionBreak {
                    kind: "nextPage",
                    setup,
                },
            });
        }
        let mut start = 0;
        let mut previous_bottom = 0.0;
        for end in 1..=spans.len() {
            if end < spans.len() && rtf::same_line(&spans[end - 1], &spans[end]) {
                continue;
            }
            let line = &spans[start..end];
            let (style, bottom) = paragraph_style(setup, line, previous_bottom);
            let runs = runs_from_spans(line, paper.user_unit, &mut remaining)?;
            charge(&mut remaining, PARAGRAPH_OVERHEAD)?;
            blocks.push(Block::Paragraph {
                id: paragraph_id(self.pages, start),
                style,
                runs,
            });
            start = end;
            previous_bottom = previous_bottom.max(bottom);
        }
        if spans.is_empty() {
            charge(&mut remaining, PARAGRAPH_OVERHEAD + RUN_OVERHEAD)?;
            let (style, _) = paragraph_style(setup, &[], 0.0);
            blocks.push(Block::Paragraph {
                id: paragraph_id(self.pages, 0),
                style,
                runs: vec![Run {
                    text: String::new(),
                    font_family: "Arial".into(),
                    font_size: 1.0,
                    bold: false,
                    italic: false,
                }],
            });
        }
        self.blocks
            .try_reserve(blocks.len())
            .map_err(|_| PdfError::Limit)?;
        self.blocks.extend(blocks);
        self.first_paper.get_or_insert(setup);
        self.remaining_model_bytes = remaining;
        self.pages += 1;
        Ok(())
    }

    /// Return the assembled Office writer model in selection order.
    pub fn finish(self) -> Result<PdfDocxModel, PdfError> {
        let page = self.first_paper.ok_or(PdfError::Invalid(
            "No PDF pages selected for DOCX conversion",
        ))?;
        Ok(PdfDocxModel {
            kind: "document",
            name: self.title,
            page,
            blocks: self.blocks,
        })
    }
}

fn paragraph_id(page: usize, start: usize) -> String {
    format!("pdf-paragraph-{page}-{start}")
}

fn charge(remaining: &mut usize, cost: usize) -> Result<(), PdfError> {
    *remaining = remaining.checked_sub(cost).ok_or(PdfError::Limit)?;
    Ok(())
}

fn paragraph_style(
    page: PageSetup,
    spans: &[PdfTextSpan],
    previous_bottom: f64,
) -> (ParagraphStyle, f64) {
    let mut left: f64 = 1.0;
    let mut top: f64 = 1.0;
    let mut right: f64 = 0.0;
    let mut bottom: f64 = 0.0;
    for span in spans {
        let rect = span.rectangle;
        left = left.min(rect.x);
        top = top.min(rect.y);
        right = right.max(rect.x + rect.width);
        bottom = bottom.max(rect.y + rect.height);
    }
    if spans.is_empty() {
        left = 0.0;
        top = 0.0;
        right = 1.0;
    }
    let rtl = spans.first().is_some_and(|span| rtf::is_rtl(&span.text));
    let top = top.clamp(0.0, 1.0) * page.height;
    let bottom = bottom.clamp(0.0, 1.0) * page.height;
    let style = ParagraphStyle {
        direction: if rtl { "rtl" } else { "ltr" },
        align: if rtl { "right" } else { "left" },
        indent_start: if rtl {
            0.0
        } else {
            left.clamp(0.0, 1.0) * page.width
        },
        indent_end: if rtl {
            (1.0 - right.clamp(0.0, 1.0)) * page.width
        } else {
            0.0
        },
        space_before: (top - previous_bottom).max(0.0),
        space_after: 0,
        line_height: (bottom - top).max(1.0),
        spacing_rule: "atLeast",
    };
    (style, bottom)
}

fn runs_from_spans(
    spans: &[PdfTextSpan],
    user_unit: f64,
    remaining: &mut usize,
) -> Result<Vec<Run>, PdfError> {
    let mut runs = Vec::new();
    runs.try_reserve_exact(spans.len())
        .map_err(|_| PdfError::Limit)?;
    for (index, span) in spans.iter().enumerate() {
        let font_family = rtf::font_family(&span.font_name);
        charge(remaining, RUN_OVERHEAD + font_family.len() * 6)?;
        let mut text = String::new();
        if index > 0 && rtf::separate_words(&spans[index - 1], span) {
            text.push(' ');
        }
        download::visit_visible_text(span, |chunk| -> Result<(), PdfError> {
            charge(remaining, chunk.len() * 6)?;
            text.try_reserve(chunk.len()).map_err(|_| PdfError::Limit)?;
            text.extend(chunk.chars().filter(|ch| valid_xml_character(*ch)));
            Ok(())
        })?;
        let font_size = if span.font_size > 0.0 {
            (span.font_size * user_unit).clamp(1.0, 1638.0)
        } else {
            11.0
        };
        runs.push(Run {
            text,
            font_family,
            font_size,
            bold: span.bold,
            italic: span.italic,
        });
    }
    Ok(runs)
}

fn valid_xml_character(character: char) -> bool {
    matches!(
        character,
        '\t' | '\n' | '\r' | '\u{20}'..='\u{d7ff}' | '\u{e000}'..='\u{fffd}'
            | '\u{10000}'..='\u{10ffff}'
    )
}

#[cfg(test)]
mod tests {
    use lopdf::{Document, Object, Stream, dictionary};

    use super::{Block, PdfDocxExtract, runs_from_spans};
    use crate::content::search::{PdfSearchPage, PdfSearchRectangle};
    use crate::content::text_layer::{PdfTextGlyph, PdfTextSpan};
    use crate::document::page_tree::PdfError;

    const WORKING_BYTES: usize = 16 * 1024 * 1024;
    const MODEL_BYTES: usize = 256 * 1024;

    fn native_sample() -> Vec<u8> {
        let mut document = Document::with_version("1.7");
        let root = document.new_object_id();
        let font = document.add_object(dictionary! {
            "Type" => "Font",
            "Subtype" => "Type1",
            "BaseFont" => "Courier-BoldOblique",
            "Encoding" => "WinAnsiEncoding",
        });
        let resources = document.add_object(dictionary! {
            "Font" => dictionary! { "F1" => Object::Reference(font) },
        });
        let first_content = document.add_object(Stream::new(
            dictionary! {},
            b"BT /F1 12 Tf 74 180 Td (ABCDXYZ) Tj ET BT /F1 12 Tf 70 120 Td (Line) Tj ET".to_vec(),
        ));
        let second_content = document.add_object(Stream::new(
            dictionary! {},
            b"BT /F1 14 Tf 25 200 Td (Second) Tj ET".to_vec(),
        ));
        let first = document.add_object(dictionary! {
            "Type" => "Page",
            "Parent" => root,
            "MediaBox" => vec![0.into(), 0.into(), 420.into(), 500.into()],
            "CropBox" => vec![40.into(), 50.into(), 102.into(), 450.into()],
            "UserUnit" => 2,
            "Resources" => resources,
            "Contents" => first_content,
        });
        let second = document.add_object(dictionary! {
            "Type" => "Page",
            "Parent" => root,
            "MediaBox" => vec![0.into(), 0.into(), 300.into(), 400.into()],
            "Resources" => resources,
            "Contents" => second_content,
        });
        document.objects.insert(
            root,
            dictionary! {
                "Type" => "Pages",
                "Count" => 2,
                "Kids" => vec![Object::Reference(first), Object::Reference(second)],
            }
            .into(),
        );
        let catalog = document.add_object(dictionary! { "Type" => "Catalog", "Pages" => root });
        document.trailer.set("Root", catalog);
        let mut bytes = Vec::new();
        document
            .save_to(&mut bytes)
            .expect("serialize an independent PDF fixture");
        bytes
    }

    #[test]
    fn docx_projection_keeps_selection_sections_and_styled_visible_text() {
        let mut extract = PdfDocxExtract::new(
            native_sample(),
            "Invoice".into(),
            WORKING_BYTES,
            MODEL_BYTES,
        )
        .expect("open the source PDF");
        extract
            .append_page(PdfSearchPage::new(1, 0))
            .expect("project the selected opening page");
        extract
            .append_page(PdfSearchPage::new(0, 90))
            .expect("project the rotated crop");
        let model = extract.finish().expect("produce the complete writer model");
        assert_eq!(
            model.kind, "document",
            "use the only document model writer accepts"
        );
        assert_eq!(model.name, "Invoice", "retain the chosen document title");
        assert_eq!(
            model.page.width, 400.0,
            "write the first selected paper width in CSS pixels"
        );
        let Block::Paragraph { runs, .. } = &model.blocks[0] else {
            panic!("expected the opening paragraph");
        };
        assert_eq!(
            runs[0].text, "Second",
            "respect the requested selection order"
        );
        assert_eq!(runs[0].font_size, 14.0, "write the font size in points");
        assert!(
            runs[0].bold && runs[0].italic,
            "reuse both PDF font decorations"
        );
        assert_eq!(
            runs[0].font_family, "Courier New",
            "preserve the standard font family"
        );
        let Block::SectionBreak { section_break, .. } = &model.blocks[1] else {
            panic!("expected a native section between source pages");
        };
        assert_eq!(
            section_break.kind, "nextPage",
            "begin the next source page on a new section"
        );
        assert_eq!(
            section_break.setup.width,
            16_000.0 / 15.0,
            "apply rotation and UserUnit"
        );
        assert_eq!(
            section_break.setup.height,
            2_480.0 / 15.0,
            "use the native visible crop"
        );
        let page_text: String = model.blocks[2..]
            .iter()
            .filter_map(|block| match block {
                Block::Paragraph { runs, .. } => Some(runs),
                _ => None,
            })
            .flatten()
            .map(|run| run.text.as_str())
            .collect();
        assert!(
            page_text.contains("ABCD") && page_text.contains("Line"),
            "keep both visible lines of the selected PDF page"
        );
        assert!(
            !page_text.contains("XYZ"),
            "discard text outside the PDF crop"
        );
    }

    #[test]
    fn clipped_runs_preserve_utf16_and_emit_only_xml_characters() {
        let rectangle = PdfSearchRectangle {
            x: 0.0,
            y: 0.0,
            width: 0.5,
            height: 0.5,
        };
        let span = PdfTextSpan {
            id: "sample".into(),
            text: "X\u{626b}\u{1f4c4}\u{0}Y".into(),
            font_name: "Courier".into(),
            font_size: 10.0,
            bold: false,
            italic: false,
            separator_before: "",
            rectangle,
            glyphs: [(1, 2), (2, 4), (4, 5)]
                .map(|(start, end)| PdfTextGlyph {
                    start,
                    end,
                    rectangle,
                })
                .into(),
        };
        let runs =
            runs_from_spans(&[span], 2.0, &mut 1_024).expect("write clipped text as a native run");
        assert_eq!(
            runs[0].text, "\u{626b}\u{1f4c4}",
            "preserve mapped Unicode and strip NUL"
        );
        assert_eq!(
            runs[0].font_size, 20.0,
            "apply the physical page scale to text"
        );
    }

    #[test]
    fn overbudget_page_never_modifies_the_retained_model() {
        let mut extract = PdfDocxExtract::new(native_sample(), "A".into(), WORKING_BYTES, 1_800)
            .expect("budget one page of the output model");
        extract
            .append_page(PdfSearchPage::new(1, 0))
            .expect("the short page should fit");
        assert!(
            matches!(
                extract.append_page(PdfSearchPage::new(0, 90)),
                Err(PdfError::Limit)
            ),
            "the next page exceeds the remaining budget",
        );
        let model = extract.finish().expect("retain the previous selected page");
        assert_eq!(
            model.blocks.len(),
            1,
            "preserve the committed page with no dangling section"
        );
    }
}
