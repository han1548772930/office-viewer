//! Export visible PDF text as editable RTF paragraphs.
//!
//! Behavior references at ONLYOFFICE x2t 17bd0351: DocxRenderer/src/logic/Page.cpp
//! (AnalyzeTextLines and BuildParagraphs) and RtfFile/Format/RtfWriter.cpp
//! (section properties and paragraph delimiters).

use std::collections::BTreeMap;
use std::fmt::{self, Write as _};

use pdf_oxide::PdfDocument;
use unicode_bidi::BidiInfo;

use crate::content::search::{self, PdfSearchPage};
use crate::content::text_layer::{self, PdfTextSpan};
use crate::document::page_tree::PdfError;
use crate::export::download;

const MAX_PAGES: usize = 4_000;
const MAX_FONTS: usize = 256;
const MAX_FONT_NAME_CHARS: usize = 96;
const RTF_HEADER: &str = "{\\rtf1\\ansi\\ansicpg1252\\uc1\\deff0";

/// Produce a rich-text document incrementally so the Worker can yield between pages.
pub struct PdfRtfDownload {
    document: PdfDocument,
    body: RtfOutput,
    fonts: BTreeMap<String, usize>,
    page_working_bytes: usize,
    language: Option<u16>,
    first_paper: Option<Paper>,
    pages: usize,
}

impl PdfRtfDownload {
    /// Open the source PDF and budget both the output and page-text extraction.
    pub fn new(
        source: Vec<u8>,
        working_bytes: usize,
        output_bytes: usize,
    ) -> Result<Self, PdfError> {
        let available = download::after_source(working_bytes, source.len())?;
        let (page_working_bytes, limit) =
            download::download_budget(available, working_bytes, output_bytes)?;
        let document = download::open_document(source)?;
        let language = document_language(&document);
        Ok(Self {
            document,
            body: RtfOutput::new(limit),
            fonts: BTreeMap::from([("Arial".into(), 0)]),
            page_working_bytes,
            language,
            first_paper: None,
            pages: 0,
        })
    }

    /// Append one selected page in caller order, with its own physical paper size.
    pub fn append_page(&mut self, page: PdfSearchPage) -> Result<(), PdfError> {
        if self.pages == MAX_PAGES {
            return Err(PdfError::Limit);
        }
        let paper = Paper::from_page(&self.document, page)?;
        let spans = text_layer::read_pdf_text_page(&self.document, page, self.page_working_bytes)?;
        let before = self.body.bytes.len();
        let font_count = self.fonts.len();
        if let Err(error) = self.write_page(paper, &spans) {
            self.body.bytes.truncate(before);
            self.fonts.retain(|_, index| *index < font_count);
            return Err(error);
        }
        self.first_paper.get_or_insert(paper);
        self.pages += 1;
        Ok(())
    }

    /// Return a complete, bounded RTF file.
    pub fn finish(self) -> Result<Vec<u8>, PdfError> {
        let paper = self
            .first_paper
            .ok_or(PdfError::Invalid("No PDF pages selected for RTF download"))?;
        drop(self.document);
        let mut body = self.body;
        let available = body
            .limit
            .saturating_sub(body.bytes.len())
            .saturating_sub(2);
        let mut header = RtfOutput::new(available);
        header.add(RTF_HEADER)?;
        if let Some(language) = self.language {
            header.control(format_args!("\\deflang{language}"))?;
        }
        header.add("\n{\\fonttbl")?;
        let mut fonts: Vec<_> = self.fonts.into_iter().collect();
        fonts.sort_unstable_by_key(|(_, index)| *index);
        for (name, index) in fonts {
            header.control(format_args!("{{\\f{index}\\fnil\\fcharset0 "))?;
            header.text(&name)?;
            header.add(";}")?;
        }
        header.control(format_args!(
            "}}\n\\paperw{}\\paperh{}\\margl0\\margr0\\margt0\\margb0\n",
            paper.width, paper.height
        ))?;
        body.prepend(&header.bytes)?;
        body.add("}\n")?;
        Ok(body.bytes)
    }

    fn write_page(&mut self, paper: Paper, spans: &[PdfTextSpan]) -> Result<(), PdfError> {
        if self.pages != 0 {
            self.body.add("\\sect\n")?;
        }
        self.body.control(format_args!(
            "\\sectd\\sbkpage\\pgwsxn{}\\pghsxn{}\\marglsxn0\\margrsxn0\\margtsxn0\\margbsxn0",
            paper.width, paper.height
        ))?;
        if paper.width > paper.height {
            self.body.add("\\lndscpsxn")?;
        }
        self.body.add("\n")?;
        if spans.is_empty() {
            return self.body.add("\\pard\\plain\\fs2\\par\n");
        }
        let mut previous_bottom = 0;
        let mut start = 0;
        for end in 1..=spans.len() {
            if end < spans.len() && same_line(&spans[end - 1], &spans[end]) {
                continue;
            }
            if start != 0 {
                self.body.add("\\par\n")?;
            }
            previous_bottom = self.write_line(paper, &spans[start..end], previous_bottom)?;
            start = end;
        }
        self.body.add("\n")
    }

    fn write_line(
        &mut self,
        paper: Paper,
        spans: &[PdfTextSpan],
        previous_bottom: i32,
    ) -> Result<i32, PdfError> {
        let line = Line::new(paper, spans);
        let (direction, indent) = if line.rtl {
            ("\\rtlpar\\qr\\ri", (paper.width - line.right).max(0))
        } else {
            ("\\ltrpar\\ql\\li", line.left)
        };
        let gap = (line.top - previous_bottom).max(0);
        let height = (line.bottom - line.top).max(20);
        self.body.control(format_args!(
            "\\pard\\plain\\nowidctlpar{direction}{indent}\\sb{gap}\\sa0\\sl{height}\\slmult0 "
        ))?;
        for (index, span) in spans.iter().enumerate() {
            if index != 0 && separate_words(&spans[index - 1], span) {
                self.body.add(" ")?;
            }
            let family = font_family(&span.font_name);
            let next = self.fonts.len();
            let font = if next < MAX_FONTS {
                *self.fonts.entry(family).or_insert(next)
            } else {
                self.fonts.get(&family).copied().unwrap_or_default()
            };
            let size = if span.font_size > 0.0 {
                (span.font_size * paper.user_unit * 2.0)
                    .round()
                    .clamp(1.0, 32767.0) as i32
            } else {
                24
            };
            let bold = if span.bold { "\\b" } else { "" };
            let italic = if span.italic { "\\i" } else { "" };
            let direction = if is_rtl(&span.text) {
                "\\rtlch"
            } else {
                "\\ltrch"
            };
            self.body.control(format_args!(
                "{{\\f{font}\\fs{size}{bold}{italic}{direction} "
            ))?;
            download::visit_visible_text(span, |text| self.body.text(text))?;
            self.body.add("}")?;
        }
        Ok(previous_bottom.max(line.bottom))
    }
}

/// Export selected pages as RTF in the given order.
pub fn download_pdf_rtf(
    source: Vec<u8>,
    pages: &[PdfSearchPage],
    working_bytes: usize,
    output_bytes: usize,
) -> Result<Vec<u8>, PdfError> {
    let mut download = PdfRtfDownload::new(source, working_bytes, output_bytes)?;
    for &page in pages {
        download.append_page(page)?;
    }
    download.finish()
}

#[derive(Clone, Copy)]
pub(crate) struct Paper {
    pub(crate) width: i32,
    pub(crate) height: i32,
    pub(crate) user_unit: f64,
}

impl Paper {
    pub(crate) fn from_page(document: &PdfDocument, page: PdfSearchPage) -> Result<Self, PdfError> {
        let info = document
            .get_page_info(page.source_index)
            .map_err(PdfError::Render)?;
        let crop = search::page_crop(info.media_box, info.crop_box);
        let object = document
            .get_page(page.source_index)
            .map_err(PdfError::Render)?;
        let unit = object
            .as_dict()
            .and_then(|dictionary| dictionary.get("UserUnit"))
            .map(|unit| document.resolve_object(unit).map_err(PdfError::Render))
            .transpose()?;
        let user_unit = if let Some(unit) = unit {
            unit.as_real()
                .or_else(|| unit.as_integer().map(|value| value as f64))
                .filter(|value| value.is_finite() && *value > 0.0)
                .ok_or(PdfError::Invalid("Invalid PDF UserUnit"))?
        } else {
            1.0
        };
        let (width, height) = match page.rotation {
            0 | 180 => (crop.width, crop.height),
            90 | 270 => (crop.height, crop.width),
            _ => return Err(PdfError::Invalid("Invalid PDF RTF page rotation")),
        };
        let twips = |value: f32| -> Result<i32, PdfError> {
            let scaled = f64::from(value) * user_unit * 20.0;
            if !(0.5..=f64::from(i32::MAX / 4)).contains(&scaled) {
                return Err(PdfError::Invalid(
                    "PDF paper size lies outside the RTF range",
                ));
            }
            Ok(scaled.round() as i32)
        };
        Ok(Self {
            width: twips(width)?,
            height: twips(height)?,
            user_unit,
        })
    }
}

struct Line {
    left: i32,
    right: i32,
    top: i32,
    bottom: i32,
    rtl: bool,
}

impl Line {
    fn new(paper: Paper, spans: &[PdfTextSpan]) -> Self {
        let mut line = Self {
            left: paper.width,
            right: 0,
            top: paper.height,
            bottom: 0,
            rtl: is_rtl(&spans[0].text),
        };
        let measure =
            |v: f64, dimension: i32| (v.clamp(0.0, 1.0) * f64::from(dimension)).round() as i32;
        for span in spans {
            let r = span.rectangle;
            line.left = line.left.min(measure(r.x, paper.width));
            line.right = line.right.max(measure(r.x + r.width, paper.width));
            line.top = line.top.min(measure(r.y, paper.height));
            line.bottom = line.bottom.max(measure(r.y + r.height, paper.height));
        }
        line
    }
}

pub(crate) fn same_line(previous: &PdfTextSpan, next: &PdfTextSpan) -> bool {
    if !next.separator_before.contains('\n') {
        return true;
    }
    let a = previous.rectangle;
    let b = next.rectangle;
    let overlap = (a.y + a.height).min(b.y + b.height) - a.y.max(b.y);
    // A native text matrix may counter-rotate the page, causing the shared
    // extractor to mark separate runs on one displayed baseline as distinct.
    overlap >= a.height.min(b.height) * 0.60
        && (a.x.midpoint(a.x + a.width) <= b.x.midpoint(b.x + b.width)) != is_rtl(&next.text)
}

pub(crate) fn separate_words(previous: &PdfTextSpan, next: &PdfTextSpan) -> bool {
    if previous.text.ends_with(char::is_whitespace) || next.text.starts_with(char::is_whitespace) {
        return false;
    }
    if next.separator_before == " " {
        return true;
    }
    if next.separator_before != "\n" {
        return false;
    }
    let a = previous.rectangle;
    let b = next.rectangle;
    a.x.max(b.x) - (a.x + a.width).min(b.x + b.width) > 0.002
}

pub(crate) fn is_rtl(text: &str) -> bool {
    BidiInfo::new(text, None)
        .paragraphs
        .first()
        .is_some_and(|paragraph| paragraph.level.is_rtl())
}

pub(crate) fn font_family(font: &str) -> String {
    let font = font
        .split_once('+')
        .filter(|(prefix, _)| {
            prefix.len() == 6 && prefix.bytes().all(|byte| byte.is_ascii_uppercase())
        })
        .map_or(font, |(_, name)| name);
    let family = match font {
        "Helvetica" | "Helvetica-Bold" | "Helvetica-Oblique" | "Helvetica-BoldOblique" => "Arial",
        "Times-Roman" | "Times-Bold" | "Times-Italic" | "Times-BoldItalic" => "Times New Roman",
        "Courier" | "Courier-Bold" | "Courier-Oblique" | "Courier-BoldOblique" => "Courier New",
        "OfficeViewerOCR" => "Arial",
        _ => font,
    };
    let name: String = family
        .trim()
        .chars()
        .filter(|&ch| ch != ';' && !ch.is_control())
        .take(MAX_FONT_NAME_CHARS)
        .collect();
    if name.is_empty() {
        "Arial".into()
    } else {
        name
    }
}

fn document_language(document: &PdfDocument) -> Option<u16> {
    let catalog = document.catalog().ok()?;
    let language = document
        .resolve_object(catalog.as_dict()?.get("Lang")?)
        .ok()?;
    let source = language.as_string()?;
    if source.len() > 128 {
        return None;
    }
    let value = if let Some(unicode) = source.strip_prefix(&[0xfe, 0xff]) {
        let (pairs, rest) = unicode.as_chunks::<2>();
        if !rest.is_empty() {
            return None;
        }
        let units: Vec<_> = pairs.iter().map(|pair| u16::from_be_bytes(*pair)).collect();
        String::from_utf16(&units).ok()?
    } else {
        std::str::from_utf8(source).ok()?.to_owned()
    };
    let lower = value.to_ascii_lowercase();
    let primary = lower.split('-').next()?;
    match (primary, lower.as_str()) {
        ("zh", "zh-hk" | "zh-hant-hk") => Some(3076),
        ("zh", "zh-tw" | "zh-hant" | "zh-hant-tw") => Some(1028),
        ("zh", _) => Some(2052),
        ("en", "en-gb") => Some(2057),
        ("en", _) => Some(1033),
        ("ar", _) => Some(1025),
        ("de", _) => Some(1031),
        ("es", _) => Some(3082),
        ("fa", _) => Some(1065),
        ("fr", _) => Some(1036),
        ("he", _) => Some(1037),
        ("hi", _) => Some(1081),
        ("it", _) => Some(1040),
        ("ja", _) => Some(1041),
        ("ko", _) => Some(1042),
        ("pt", "pt-pt") => Some(2070),
        ("pt", _) => Some(1046),
        ("ru", _) => Some(1049),
        ("th", _) => Some(1054),
        ("tr", _) => Some(1055),
        ("uk", _) => Some(1058),
        ("vi", _) => Some(1066),
        _ => None,
    }
}

struct RtfOutput {
    bytes: Vec<u8>,
    limit: usize,
}

impl RtfOutput {
    fn new(limit: usize) -> Self {
        Self {
            bytes: Vec::new(),
            limit,
        }
    }

    fn reserve(&mut self, additional: usize) -> Result<(), PdfError> {
        let needed = self.bytes.len().saturating_add(additional);
        if needed > self.limit {
            return Err(PdfError::Limit);
        }
        let capacity = self.bytes.capacity();
        if needed > capacity {
            let target = needed.max(capacity.saturating_mul(2)).min(self.limit);
            self.bytes
                .try_reserve_exact(target - self.bytes.len())
                .map_err(|_| PdfError::Limit)?;
        }
        Ok(())
    }

    fn add(&mut self, text: &str) -> Result<(), PdfError> {
        self.reserve(text.len())?;
        self.bytes.extend_from_slice(text.as_bytes());
        Ok(())
    }

    fn prepend(&mut self, bytes: &[u8]) -> Result<(), PdfError> {
        self.reserve(bytes.len())?;
        let current = self.bytes.len();
        self.bytes.resize(current + bytes.len(), 0);
        self.bytes.copy_within(..current, bytes.len());
        self.bytes[..bytes.len()].copy_from_slice(bytes);
        Ok(())
    }

    fn control(&mut self, args: fmt::Arguments<'_>) -> Result<(), PdfError> {
        self.write_fmt(args).map_err(|_| PdfError::Limit)
    }

    fn text(&mut self, text: &str) -> Result<(), PdfError> {
        let mut chars = text.chars().peekable();
        while let Some(ch) = chars.next() {
            match ch {
                '\\' => self.add("\\\\")?,
                '{' => self.add("\\{")?,
                '}' => self.add("\\}")?,
                '\t' => self.add("\\tab ")?,
                '\r' | '\n' => {
                    if ch == '\r' {
                        chars.next_if_eq(&'\n');
                    }
                    self.add("\\line ")?;
                }
                ch if ch.is_control() => {}
                ch if ch.is_ascii() => self.add(ch.encode_utf8(&mut [0; 4]))?,
                _ => {
                    for unit in ch.encode_utf16(&mut [0; 2]).iter().copied() {
                        self.control(format_args!("\\u{}?", unit as i16))?;
                    }
                }
            }
        }
        Ok(())
    }
}

impl fmt::Write for RtfOutput {
    fn write_str(&mut self, text: &str) -> fmt::Result {
        self.add(text).map_err(|_| fmt::Error)
    }
}

#[cfg(test)]
mod tests {
    use lopdf::{Document, Object, Stream, dictionary};

    use super::{PdfRtfDownload, RtfOutput, download_pdf_rtf, is_rtl};
    use crate::content::search::PdfSearchPage;
    use crate::document::page_tree::PdfError;

    const WORKING_BYTES: usize = 16 * 1024 * 1024;
    const OUTPUT_BYTES: usize = 256 * 1024;

    fn fixture() -> Vec<u8> {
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
        let first_body = document.add_object(Stream::new(
            dictionary! {},
            b"BT /F1 12 Tf 74 180 Td (ABCDXYZ) Tj ET BT /F1 12 Tf 70 120 Td (Line) Tj ET".to_vec(),
        ));
        let second_body = document.add_object(Stream::new(
            dictionary! {},
            b"BT /F1 14 Tf 25 200 Td (Second) Tj ET".to_vec(),
        ));
        let first = document.add_object(dictionary! {
            "Type" => "Page",
            "Parent" => root,
            "MediaBox" => vec![0.into(), 0.into(), 420.into(), 500.into()],
            "CropBox" => vec![40.into(), 50.into(), 102.into(), 450.into()],
            "UserUnit" => Object::Real(2.0),
            "Resources" => resources,
            "Contents" => first_body,
        });
        let second = document.add_object(dictionary! {
            "Type" => "Page",
            "Parent" => root,
            "MediaBox" => vec![0.into(), 0.into(), 300.into(), 400.into()],
            "Resources" => resources,
            "Contents" => second_body,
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
        let catalog = document.add_object(dictionary! {
            "Type" => "Catalog",
            "Pages" => root,
            "Lang" => Object::string_literal("zh-Hant"),
        });
        document.trailer.set("Root", catalog);
        let mut bytes = Vec::new();
        document.save_to(&mut bytes).expect("serialize test PDF");
        bytes
    }

    #[test]
    fn page_sections_follow_selection_and_physical_paper_after_crop_and_rotation() {
        let pages = [PdfSearchPage::new(1, 0), PdfSearchPage::new(0, 90)];
        let bytes = download_pdf_rtf(fixture(), &pages, WORKING_BYTES, OUTPUT_BYTES)
            .expect("write the selected PDF pages in order");
        let text = std::str::from_utf8(&bytes).expect("the RTF control stream is ASCII");
        assert!(text.starts_with("{\\rtf1\\ansi\\ansicpg1252\\uc1\\deff0\\deflang1028"));
        assert!(text.contains("\\paperw6000\\paperh8000"));
        assert!(text.contains("\\sect\n\\sectd\\sbkpage\\pgwsxn16000\\pghsxn2480"));
        assert!(
            text.contains("\\lndscpsxn"),
            "record the rotated paper orientation"
        );
        assert!(
            text.contains("\\fs48"),
            "font size follows the page UserUnit"
        );
        assert!(
            text.contains("\\b\\i"),
            "keep extracted bold and italic formatting"
        );
        assert!(
            text.contains("Courier New;"),
            "map the PDF face to an RTF family"
        );
        let second = text
            .find("Second}")
            .expect("export the first selected page");
        let first = text
            .find("ABCD}")
            .expect("export visible glyphs from the other page");
        assert!(second < first, "preserve the selected order");
        assert!(
            !text.contains("XYZ"),
            "discard glyphs outside the visible crop"
        );
        assert!(
            text.contains("\\par\n"),
            "write an independent paragraph for each line"
        );
        assert!(text.ends_with("}\n"), "close the document group");
    }

    #[test]
    fn rtf_unicode_and_controls_preserve_editable_text_boundaries() {
        let mut writer = RtfOutput::new(128);
        writer
            .text("{a}\\\t\u{4e2d}\u{1f642}\r\nb")
            .expect("encode text without creating accidental control words");
        assert_eq!(
            writer.bytes, b"\\{a\\}\\\\\\tab \\u20013?\\u-10179?\\u-8638?\\line b",
            "use signed UTF-16 units and escape every RTF delimiter",
        );
        assert!(
            is_rtl("\u{05e9}\u{05dc}\u{05d5}\u{05dd}"),
            "preserve bidi paragraph direction"
        );
    }

    #[test]
    fn exhausted_append_restores_previous_pages_and_font_registry() {
        let source = fixture();
        let first = PdfSearchPage::new(1, 0);
        let expected = download_pdf_rtf(source.clone(), &[first], WORKING_BYTES, OUTPUT_BYTES)
            .expect("calculate one-page output bytes");
        let mut export = PdfRtfDownload::new(source, WORKING_BYTES, expected.len())
            .expect("open PDF with precisely one page of output budget");
        export.append_page(first).expect("write the page that fits");
        assert!(
            matches!(
                export.append_page(PdfSearchPage::new(0, 90)),
                Err(PdfError::Limit)
            ),
            "reject the additional page when it exceeds the budget",
        );
        let complete = export
            .finish()
            .expect("finish the completed page after the rejected append");
        assert_eq!(
            complete, expected,
            "restore output and font table on failure"
        );
    }
}
