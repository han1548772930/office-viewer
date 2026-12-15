//! Write a self-contained appearance archive, optionally with tagged page facsimiles.
//!
//! Reference: ONLYOFFICE x2t 17bd0351, core/X2tConverter/src/lib/pdf_image.h
//! (PDF/A conversion branch), core/PdfFile/SrcWriter/Catalog.cpp (sRGB output
//! intent), and core/PdfFile/SrcWriter/Metadata.cpp (XMP identification).

use std::io::{self, Write};

use flate2::Compression;
use flate2::write::ZlibEncoder;
use lopdf::{Dictionary, Document, Object, ObjectId, Stream, StringFormat, dictionary};
use pdf_oxide::PdfDocument;

use crate::content::ocr::{self, PdfOcrPage, PdfOcrSpan};
use crate::content::search::{self, PdfSearchPage, PdfSearchRectangle};
use crate::content::text_layer;
use crate::document::page_tree::{self, PdfError, PdfPageSpec};
use crate::export::download::{self, DownloadOutput};
use crate::rendering::render::{self, PdfRaster};

const SRGB_PROFILE: &[u8] = include_bytes!("../../../../third_party/icc/sRGB2014.icc");
const MAX_PAGES: usize = 4_000;
const MAX_TITLE_BYTES: usize = 4_096;
const INITIAL_GRAPH_BYTES: usize = 8 * 1024;
const PAGE_GRAPH_BYTES: usize = 4 * 1024;
const COMPRESSION_WORK_BYTES: usize = 512 * 1024;

/// Descriptions are supplied by the author, in output order. A page is one
/// facsimile, not a reconstruction of the original PDF's logical structure.
#[derive(serde::Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct PdfArchiveTags {
    pub language: String,
    pub descriptions: Vec<String>,
    /// Optional replacement text for each page in the selected physical order.
    #[serde(default)]
    pub actual_texts: Option<Vec<Option<String>>>,
    /// Page structure language overrides, in the same order as descriptions.
    #[serde(default)]
    pub page_languages: Option<Vec<Option<String>>>,
    /// Start a titled section on the corresponding output page.
    #[serde(default)]
    pub section_titles: Option<Vec<Option<String>>>,
}

impl PdfArchiveTags {
    fn budget(&self) -> Result<usize, PdfError> {
        let valid_language = |language: &str| {
            let mut parts = language.split('-');
            let primary = parts.next().unwrap_or_default();
            language.len() <= 63 && (2..=3).contains(&primary.len())
                && primary.bytes().all(|c| c.is_ascii_alphabetic())
                && parts.all(|part| (2..=8).contains(&part.len()) && part.bytes().all(|c| c.is_ascii_alphanumeric()))
        };
        if !valid_language(&self.language)
            || self.page_languages.as_ref().is_some_and(|languages| {
                languages.len() != self.descriptions.len() || languages.iter().flatten().any(|lang| !valid_language(lang))
            })
            || self.descriptions.is_empty()
            || self.descriptions.len() > MAX_PAGES
            || self.actual_texts.as_ref().is_some_and(|pages| pages.len() != self.descriptions.len())
            || self.section_titles.as_ref().is_some_and(|pages| pages.len() != self.descriptions.len())
        {
            return Err(PdfError::Invalid("Invalid PDF archive language or page count"));
        }
        let mut size: usize = self.page_languages.iter().flatten().flatten().map(String::len).sum();
        let texts = self.actual_texts.iter().flatten().flatten();
        let titles = self.section_titles.iter().flatten().flatten();
        for alt in self.descriptions.iter().chain(texts).chain(titles) {
            if !alt.chars().any(|c| !c.is_whitespace() && c != '\u{feff}')
                || alt.encode_utf16().count() > 8192
                || alt.chars().any(|c| c.is_ascii_control() && !matches!(c, '\t' | '\n' | '\r'))
            {
                return Err(PdfError::Invalid("Invalid PDF archive page description"));
            }
            size += alt.len();
            if size > 1024 * 1024 {
                return Err(PdfError::Limit);
            }
        }
        Ok(4096 + 2048 * self.descriptions.len() + 4 * size)
    }
}

/// Build a PDF/A appearance archive incrementally from a materialized PDF.
pub struct PdfArchiveDownload {
    tags: Option<PdfArchiveTags>,
    source: PdfDocument,
    archive: Document,
    page_root: ObjectId,
    pages: Vec<Object>,
    text_layers: Vec<PdfOcrPage>,
    dpi: u32,
    include_annotations: bool,
    page_working_bytes: usize,
    graph_bytes: usize,
    output_limit: usize,
    stream_bytes: usize,
}

impl PdfArchiveDownload {
    /// Open the source once and reserve memory for rendering and bounded serialization.
    pub fn new(
        source: Vec<u8>,
        title: String,
        dpi: u32,
        include_annotations: bool,
        working_bytes: usize,
        output_bytes: usize,
    ) -> Result<Self, PdfError> {
        Self::with_tags(source, title, dpi, include_annotations, working_bytes, output_bytes, None)
    }

    /// Opt into a tagged facsimile with explicit language and per-page descriptions.
    pub fn with_tags(
        source: Vec<u8>,
        title: String,
        dpi: u32,
        include_annotations: bool,
        working_bytes: usize,
        output_bytes: usize,
        tags: Option<PdfArchiveTags>,
    ) -> Result<Self, PdfError> {
        let tag_budget = tags.as_ref().map(PdfArchiveTags::budget).transpose()?.unwrap_or(0);
        if !(1..=600).contains(&dpi) {
            return Err(PdfError::Invalid("Invalid PDF archive resolution"));
        }
        let available = download::after_source(working_bytes, source.len())?;
        let (page_working_bytes, output_limit) =
            download::download_budget(available, working_bytes, output_bytes)?;
        let metadata = xmp(&title, tags.is_some())?;
        let graph_bytes = tag_budget + INITIAL_GRAPH_BYTES + SRGB_PROFILE.len() + metadata.capacity();
        let stream_bytes = SRGB_PROFILE.len() + metadata.len();
        if graph_bytes + COMPRESSION_WORK_BYTES >= page_working_bytes
            || stream_bytes >= output_limit
        {
            return Err(PdfError::Limit);
        }
        let source = download::open_document(source)?;
        let mut archive = Document::with_version("1.7");
        let page_root = archive.new_object_id();
        let metadata = archive.try_add_object(Stream::new(
            dictionary! { "Type" => "Metadata", "Subtype" => "XML" },
            metadata,
        ))?;
        let profile =
            archive.try_add_object(Stream::new(dictionary! { "N" => 3 }, SRGB_PROFILE.to_vec()))?;
        let intent = archive.try_add_object(dictionary! {
            "Type" => "OutputIntent",
            "S" => "GTS_PDFA1",
            "OutputConditionIdentifier" => Object::string_literal("sRGB IEC61966-2.1"),
            "Info" => Object::string_literal("sRGB IEC61966-2.1"),
            "DestOutputProfile" => profile,
        })?;
        let catalog = archive.try_add_object(dictionary! {
            "Type" => "Catalog",
            "Pages" => page_root,
            "OutputIntents" => vec![Object::Reference(intent)],
            "Metadata" => metadata,
        })?;
        archive.trailer.set("Root", catalog);
        let mut identifier = [0u8; 16];
        getrandom::fill(&mut identifier)
            .map_err(|_| PdfError::Invalid("Could not create the PDF archive identifier"))?;
        let identifier = Object::String(identifier.to_vec(), StringFormat::Hexadecimal);
        archive
            .trailer
            .set("ID", vec![identifier.clone(), identifier]);
        Ok(Self {
            tags,
            source,
            archive,
            page_root,
            pages: Vec::new(),
            text_layers: Vec::new(),
            dpi,
            include_annotations,
            page_working_bytes,
            graph_bytes,
            output_limit,
            stream_bytes,
        })
    }

    /// Append the selected page in display rotation and release its temporary raster.
    pub fn append_page(&mut self, page: PdfSearchPage) -> Result<(), PdfError> {
        if self.pages.len() >= MAX_PAGES {
            return Err(PdfError::Limit);
        }
        let paper = archive_paper(&self.source, page)?;
        let working = self
            .page_working_bytes
            .checked_sub(self.graph_bytes + PAGE_GRAPH_BYTES + COMPRESSION_WORK_BYTES)
            .ok_or(PdfError::Limit)?;
        let raster = render::render_pdf_page_from_document(
            &self.source,
            page.source_index,
            &paper.raster_page,
            self.dpi,
            self.include_annotations,
            working,
            working,
        )?;
        let content = format!(
            "q\n{:.8} 0 0 {:.8} 0 0 cm\n/Im0 Do\nQ\n",
            paper.width, paper.height
        );
        let content = if self.tags.is_some() {
            format!("/Figure <</MCID 0>> BDC\n{content}EMC\n")
        } else {
            content
        };
        let limit = self
            .output_limit
            .checked_sub(self.stream_bytes + content.len())
            .ok_or(PdfError::Limit)?;
        let image = image_stream(raster, limit)?;
        let available_for_text = working
            .checked_sub(image.content.capacity())
            .ok_or(PdfError::Limit)?;
        let unrotated = PdfSearchPage::new(page.source_index, 0);
        let (text, text_bytes) = page_text(&self.source, unrotated, available_for_text)?;
        self.pages.try_reserve(1).map_err(|_| PdfError::Limit)?;
        if !text.is_empty() {
            self.text_layers
                .try_reserve(1)
                .map_err(|_| PdfError::Limit)?;
        }
        let stream_bytes = image.content.len() + content.len();
        let graph_bytes =
            PAGE_GRAPH_BYTES + image.content.capacity() + content.capacity() + text_bytes;
        let image = self.archive.try_add_object(image)?;
        let contents = self
            .archive
            .try_add_object(Stream::new(Dictionary::new(), content.into_bytes()))?;
        let mut leaf = dictionary! {
            "Type" => "Page",
            "Parent" => self.page_root,
            "MediaBox" => vec![0.into(), 0.into(), Object::Real(paper.width), Object::Real(paper.height)],
            "Resources" => dictionary! { "XObject" => dictionary! { "Im0" => image } },
            "Contents" => contents,
        };
        if paper.user_unit != 1.0 {
            leaf.set("UserUnit", Object::Real(paper.user_unit));
        }
        let leaf = self.archive.try_add_object(leaf)?;
        if !text.is_empty() {
            // The display rotation is already baked into the image and paper.
            // Map text from the unrotated source into the same destination space.
            let rotation = (-page.rotation).rem_euclid(360);
            self.text_layers
                .push(PdfOcrPage::new(self.pages.len(), rotation, text));
        }
        self.pages.push(Object::Reference(leaf));
        self.stream_bytes += stream_bytes;
        self.graph_bytes += graph_bytes;
        Ok(())
    }

    /// Close the archive and serialize it within the configured PDF output budget.
    pub fn finish(self) -> Result<Vec<u8>, PdfError> {
        if self.pages.is_empty() {
            return Err(PdfError::Invalid(
                "No PDF pages selected for archive download",
            ));
        }
        let mut archive = self.archive;
        drop(self.source);
        archive.objects.insert(
            self.page_root,
            dictionary! {
                "Type" => "Pages",
                "Count" => self.pages.len() as i64,
                "Kids" => self.pages,
            }
            .into(),
        );
        if !self.text_layers.is_empty() {
            let available = self
                .page_working_bytes
                .checked_sub(self.graph_bytes)
                .ok_or(PdfError::Limit)?;
            ocr::write_pdf_text_layers(&mut archive, &self.text_layers, available)?;
        }
        drop(self.text_layers);
        if let Some(tags) = self.tags {
            tag_facsimiles(&mut archive, tags)?;
        }
        page_tree::serialize(&mut archive, self.output_limit)
    }
}

// ISO 32000-1 §§14.6–14.9. A local MCID 0 belongs to the Figure on that
// page. Its reverse parent-tree key is the physical output page index.
fn tag_facsimiles(archive: &mut Document, tags: PdfArchiveTags) -> Result<(), PdfError> {
    let pages = archive.get_pages();
    if pages.len() != tags.descriptions.len() {
        return Err(PdfError::Invalid("Missing PDF archive page description"));
    }
    let root = archive.new_object_id();
    let document = archive.new_object_id();
    let count = pages.len() as i64;
    let mut children = Vec::with_capacity(pages.len());
    let mut parents = Vec::with_capacity(2 * pages.len());
    let mut section = None;
    let mut bookmarks = Vec::new();
    for (index, (page, alt)) in pages.into_values().zip(tags.descriptions).enumerate() {
        let key = index as i64;
        if let Some(Some(title)) = tags.section_titles.as_ref().and_then(|values| values.get(index)) {
            let id = archive.try_add_object(dictionary! {
                "Type" => "StructElem", "S" => "Sect", "P" => document,
                "T" => lopdf::text_string(title), "K" => Object::Array(Vec::new()),
            })?;
            children.push(Object::Reference(id));
            section = Some(id);
            bookmarks.push((page, title.as_str(), id));
        }
        let figure = archive.try_add_object(dictionary! {
            "Type" => "StructElem", "S" => "Figure", "P" => section.unwrap_or(document),
            "Pg" => page, "K" => 0, "Alt" => lopdf::text_string(&alt),
        })?;
        if let Some(Some(lang)) = tags.page_languages.as_ref().and_then(|pages| pages.get(index)) {
            archive.get_dictionary_mut(figure)?.set("Lang", Object::string_literal(lang.as_bytes()));
        }
        if let Some(Some(text)) = tags.actual_texts.as_ref().and_then(|pages| pages.get(index)) {
            archive.get_dictionary_mut(figure)?.set("ActualText", lopdf::text_string(text));
        }
        if let Some(parent) = section {
            archive.get_dictionary_mut(parent)?.get_mut(b"K")?.as_array_mut()?.push(Object::Reference(figure));
        } else {
            children.push(Object::Reference(figure));
        }
        parents.push(Object::Integer(key));
        parents.push(Object::Array(vec![Object::Reference(figure)]));
        archive.get_dictionary_mut(page)?.set("StructParents", key);
        // The searchable duplicate is prepended by write_pdf_text_layers.
        // Mark it as an artifact so readers announce the description once.
        let contents = archive.get_page_contents(page);
        match contents.as_slice() {
            [_image] => {}
            [search, _image] if ocr::has_ocr_layer(archive, page) => {
                let stream = archive.get_object_mut(*search)?.as_stream_mut()?;
                if stream.dict.has(b"Filter") {
                    return Err(PdfError::Invalid("Unexpected compressed PDF archive text"));
                }
                let prefix = b"/Artifact BMC\n";
                let mut data = std::mem::take(&mut stream.content);
                data.try_reserve_exact(prefix.len() + 5).map_err(|_| PdfError::Limit)?;
                let len = data.len();
                data.resize(len + prefix.len(), 0);
                data.copy_within(..len, prefix.len());
                data[..prefix.len()].copy_from_slice(prefix);
                data.extend_from_slice(b"\nEMC\n");
                stream.set_content(data);
            }
            _ => return Err(PdfError::Invalid("Invalid PDF archive page content")),
        }
    }
    let tree = archive.try_add_object(dictionary! { "Nums" => parents })?;
    archive.objects.insert(document, dictionary! {
        "Type" => "StructElem", "S" => "Document", "P" => root, "K" => children,
    }.into());
    archive.objects.insert(root, dictionary! {
        "Type" => "StructTreeRoot", "K" => document, "ParentTree" => tree,
        "ParentTreeNextKey" => count,
    }.into());
    let catalog = archive.trailer.get(b"Root")?.as_reference()?;
    if !bookmarks.is_empty() {
        let outlines = archive.new_object_id();
        let mut first = None;
        let mut previous = None;
        for &(page, title, structure) in &bookmarks {
            let mut entry = dictionary! {
                "Title" => lopdf::text_string(title), "Parent" => outlines, "SE" => structure,
                "Dest" => vec![Object::Reference(page), Object::Name(b"Fit".to_vec())],
            };
            if let Some(id) = previous {
                entry.set("Prev", id);
            }
            let id = archive.try_add_object(entry)?;
            if let Some(old) = previous {
                archive.get_dictionary_mut(old)?.set("Next", id);
            }
            first.get_or_insert(id);
            previous = Some(id);
        }
        if let (Some(first), Some(last)) = (first, previous) {
            archive.objects.insert(outlines, dictionary! {
                "Type" => "Outlines", "Count" => bookmarks.len() as i64, "First" => first, "Last" => last,
            }.into());
            archive
                .get_dictionary_mut(catalog)?
                .set("Outlines", outlines);
        }
    }
    let catalog = archive.get_dictionary_mut(catalog)?;
    catalog.set("StructTreeRoot", root);
    catalog.set("MarkInfo", dictionary! { "Marked" => true });
    catalog.set("Lang", Object::string_literal(tags.language));
    Ok(())
}

struct ArchivePaper {
    raster_page: PdfPageSpec,
    width: f64,
    height: f64,
    user_unit: f64,
}

fn archive_paper(document: &PdfDocument, page: PdfSearchPage) -> Result<ArchivePaper, PdfError> {
    let info = document
        .get_page_info(page.source_index)
        .map_err(PdfError::Render)?;
    let crop = search::page_crop(info.media_box, info.crop_box);
    let crop_width = f64::from(crop.width);
    let crop_height = f64::from(crop.height);
    let object = document
        .get_page(page.source_index)
        .map_err(PdfError::Render)?;
    let user_unit = object
        .as_dict()
        .and_then(|dictionary| dictionary.get("UserUnit"))
        .map(|unit| {
            let value = document.resolve_object(unit).map_err(PdfError::Render)?;
            value
                .as_real()
                .or_else(|| value.as_integer().map(|integer| integer as f64))
                .filter(|unit| unit.is_finite() && *unit > 0.0)
                .ok_or(PdfError::Invalid("Invalid PDF UserUnit"))
        })
        .transpose()?
        .unwrap_or(1.0);
    let (width, height) = match page.rotation {
        0 | 180 => (crop_width, crop_height),
        90 | 270 => (crop_height, crop_width),
        _ => return Err(PdfError::Invalid("Invalid PDF archive page rotation")),
    };
    // ISO 19005-2 6.1.13 bounds the page in default user-space units. Adjust
    // UserUnit and the box together when the source uses a different coordinate scale.
    let scale = (3.0 / width.min(height)).max(1.0_f64.min(14_400.0 / width.max(height)));
    let [width, height] = [width * scale, height * scale].map(|value| (value * 1e8).round() / 1e8);
    let archive_unit = user_unit / scale;
    if !(3.0..=14_400.0).contains(&width)
        || !(3.0..=14_400.0).contains(&height)
        || !(1.175e-38..=3.403e38).contains(&archive_unit)
    {
        return Err(PdfError::Invalid(
            "PDF paper size lies outside the archive range",
        ));
    }
    Ok(ArchivePaper {
        raster_page: PdfPageSpec::new(
            Some(page.source_index),
            crop_width * user_unit,
            crop_height * user_unit,
            page.rotation,
        ),
        width,
        height,
        user_unit: archive_unit,
    })
}

fn image_stream(raster: PdfRaster, limit: usize) -> Result<Stream, PdfError> {
    let mut encoder = ZlibEncoder::new(DownloadOutput::new(limit), Compression::default());
    // Keep the RGBA renderer buffer and a small RGB row segment during compression.
    let mut rgb = [0u8; 3 * 1024];
    for segment in raster.pixels.chunks(4 * 1024) {
        for (pixel, output) in segment.chunks_exact(4).zip(rgb.chunks_exact_mut(3)) {
            let white = 255 - pixel[3];
            for (channel, result) in pixel[..3].iter().zip(output) {
                *result = channel.saturating_add(white);
            }
        }
        encoder
            .write_all(&rgb[..segment.len() / 4 * 3])
            .map_err(compression_error)?;
    }
    let encoded = encoder.finish().map_err(compression_error)?.into_bytes();
    Ok(Stream::new(
        dictionary! {
            "Type" => "XObject",
            "Subtype" => "Image",
            "Width" => i64::from(raster.width),
            "Height" => i64::from(raster.height),
            "ColorSpace" => "DeviceRGB",
            "BitsPerComponent" => 8,
            "Filter" => "FlateDecode",
        },
        encoded,
    ))
}

fn compression_error(error: io::Error) -> PdfError {
    if error.kind() == io::ErrorKind::OutOfMemory {
        PdfError::Limit
    } else {
        PdfError::Invalid("Could not encode the PDF archive page")
    }
}

fn page_text(
    document: &PdfDocument,
    page: PdfSearchPage,
    working_bytes: usize,
) -> Result<(Vec<PdfOcrSpan>, usize), PdfError> {
    let spans = text_layer::read_pdf_text_page(document, page, working_bytes / 2)?;
    let mut runs = Vec::new();
    let mut bytes = 0;
    let mut line = 0;
    for span in spans {
        line += u32::from(span.separator_before == "\n");
        let mut glyphs = span.glyphs.iter().peekable();
        let mut utf16 = 0;
        let mut run = None;
        let mut emit = |start: usize, end: usize, [left, top, right, bottom]: [f64; 4]| {
            let text = &span.text[start..end];
            if text.trim().is_empty() {
                return Ok(());
            }
            bytes += 2 * std::mem::size_of::<PdfOcrSpan>() + text.len();
            if bytes > working_bytes / 2 {
                return Err(PdfError::Limit);
            }
            runs.try_reserve(1).map_err(|_| PdfError::Limit)?;
            runs.push(PdfOcrSpan::new(
                text.to_owned(),
                [left, top, right - left, bottom - top],
                line,
                runs.len() as u32,
            ));
            Ok(())
        };
        for (byte, character) in span.text.char_indices() {
            let end = utf16 + character.len_utf16();
            let visible = glyphs.next_if(|glyph| glyph.start == utf16 && glyph.end == end);
            utf16 = end;
            if let Some(glyph) = visible.filter(|_| !character.is_control()) {
                let PdfSearchRectangle {
                    x,
                    y,
                    width,
                    height,
                } = glyph.rectangle;
                let right = (x + width).min(1.0);
                let bottom = (y + height).min(1.0);
                let (_, bounds) = run.get_or_insert((byte, [x, y, right, bottom]));
                bounds[0] = bounds[0].min(x);
                bounds[1] = bounds[1].min(y);
                bounds[2] = bounds[2].max(right);
                bounds[3] = bounds[3].max(bottom);
            } else if let Some((start, bounds)) = run.take() {
                emit(start, byte, bounds)?;
            }
        }
        if let Some((start, bounds)) = run {
            emit(start, span.text.len(), bounds)?;
        }
    }
    Ok((runs, bytes))
}

fn xmp(title: &str, tagged: bool) -> Result<Vec<u8>, PdfError> {
    if title.len() > MAX_TITLE_BYTES {
        return Err(PdfError::Limit);
    }
    let mut xml = String::from(concat!(
        "<?xpacket begin=\"\u{feff}\" id=\"W5M0MpCehiHzreSzNTczkc9d\"?>\n",
        "<x:xmpmeta xmlns:x=\"adobe:ns:meta/\">\n",
        "<rdf:RDF xmlns:rdf=\"http://www.w3.org/1999/02/22-rdf-syntax-ns#\">\n",
        "<rdf:Description rdf:about=\"\" xmlns:pdfaid=\"http://www.aiim.org/pdfa/ns/id/\" ",
        "xmlns:dc=\"http://purl.org/dc/elements/1.1/\">\n",
        "<pdfaid:part>2</pdfaid:part><pdfaid:conformance>",
    ));
    xml.push(if tagged { 'A' } else { 'B' });
    xml.push_str("</pdfaid:conformance>\n");
    if !title.is_empty() {
        xml.push_str("<dc:title><rdf:Alt><rdf:li xml:lang=\"x-default\">");
        for character in title.chars() {
            match character {
                '&' => xml.push_str("&amp;"),
                '<' => xml.push_str("&lt;"),
                '>' => xml.push_str("&gt;"),
                '\r' => xml.push_str("&#13;"),
                '\t'
                | '\n'
                | '\u{20}'..='\u{d7ff}'
                | '\u{e000}'..='\u{fffd}'
                | '\u{10000}'..='\u{10ffff}' => {
                    xml.push(character);
                }
                _ => return Err(PdfError::Invalid("Invalid character in PDF archive title")),
            }
        }
        xml.push_str("</rdf:li></rdf:Alt></dc:title>\n");
    }
    xml.push_str("</rdf:Description>\n</rdf:RDF>\n</x:xmpmeta>\n<?xpacket end=\"w\"?>");
    Ok(xml.into_bytes())
}

#[cfg(test)]
mod tests {
    use lopdf::{Dictionary, Document, Object, ObjectId, Stream, dictionary};

    use super::{PdfArchiveDownload, PdfArchiveTags, SRGB_PROFILE};
    use crate::content::search::PdfSearchPage;
    use crate::document::page_tree::{self, PdfError};
    use crate::export::download;

    const WORKING: usize = 16 * 1024 * 1024;
    const OUTPUT: usize = 256 * 1024;
    const TITLE: &str = "Report <Q2> & \u{5f52}\u{6863}";

    fn rect(right: i32, top: i32) -> Vec<Object> {
        vec![0.into(), 0.into(), right.into(), top.into()]
    }

    fn source() -> Vec<u8> {
        let mut document = Document::with_version("1.7");
        let pages = document.new_object_id();
        let font = document.add_object(dictionary! {
            "Type" => "Font", "Subtype" => "Type1", "BaseFont" => "Courier",
        });
        let resources = document.add_object(dictionary! { "Font" => dictionary! { "F1" => font } });
        let red = document.add_object(Stream::new(
            Dictionary::new(),
            b"1 0 0 rg 0 0 90 110 re f 0 g BT /F1 6 Tf 18 20 Td (Visible) Tj 45 0 Td (Secret) Tj ET".to_vec(),
        ));
        let blue = document.add_object(Stream::new(
            Dictionary::new(),
            b"0 0 1 rg 0 0 90 110 re f 0 g BT /F1 9 Tf 20 35 Td (Second) Tj ET".to_vec(),
        ));
        let appearance = document.add_object(Stream::new(
            dictionary! {
                "Type" => "XObject", "Subtype" => "Form", "BBox" => rect(16, 16),
                "Resources" => Dictionary::new(),
            },
            b"0 1 0 rg 0 0 16 16 re f".to_vec(),
        ));
        let note = document.add_object(dictionary! {
            "Type" => "Annot", "Subtype" => "Square", "Rect" => rect(16, 16),
            "AP" => dictionary! { "N" => appearance },
        });
        let first = document.add_object(dictionary! {
            "Type" => "Page", "Parent" => pages, "Contents" => red,
            "CropBox" => vec![15.into(), 10.into(), 55.into(), 70.into()], "UserUnit" => 2,
        });
        let second = document.add_object(dictionary! {
            "Type" => "Page", "Parent" => pages, "Contents" => blue,
            "Annots" => vec![Object::Reference(note)],
        });
        document.objects.insert(
            pages,
            dictionary! {
                "Type" => "Pages", "Count" => 2,
                "Kids" => vec![Object::Reference(first), Object::Reference(second)],
                "MediaBox" => rect(90, 110), "Resources" => resources,
            }
            .into(),
        );
        let catalog = document.add_object(dictionary! { "Type" => "Catalog", "Pages" => pages });
        document.trailer.set("Root", catalog);
        page_tree::serialize(&mut document, OUTPUT).expect("serialize source fixture")
    }

    fn archive(source: Vec<u8>, with_notes: bool, limit: usize) -> PdfArchiveDownload {
        let mut archive =
            PdfArchiveDownload::new(source, TITLE.into(), 72, with_notes, WORKING, limit)
                .expect("initialize fixture archive");
        archive
            .append_page(PdfSearchPage::new(1, 0))
            .expect("append the second source page first");
        archive
            .append_page(PdfSearchPage::new(0, 90))
            .expect("append the rotated crop");
        archive
    }

    fn image(document: &Document, page: ObjectId) -> (u32, u32, Vec<u8>) {
        let page = document.get_dictionary(page).expect("open archived page");
        assert!(
            !page.has(b"Annots"),
            "the archive preserves the painted appearance"
        );
        let image = page
            .get(b"Resources")
            .and_then(Object::as_dict)
            .and_then(|dictionary| dictionary.get(b"XObject"))
            .and_then(Object::as_dict)
            .and_then(|dictionary| dictionary.get(b"Im0"))
            .and_then(Object::as_reference)
            .and_then(|id| document.get_object(id))
            .and_then(Object::as_stream)
            .expect("resolve the archived image XObject");
        let size = |key: &[u8]| {
            image
                .dict
                .get(key)
                .and_then(Object::as_i64)
                .expect("image extent") as u32
        };
        (
            size(b"Width"),
            size(b"Height"),
            image.decompressed_content().expect("decode image stream"),
        )
    }

    #[test]
    fn tagged_facsimile_links_each_page_to_its_own_description() {
        let tags = PdfArchiveTags {
            language: "zh-CN".into(),
            descriptions: vec!["蓝色页".into(), "红色页".into()],
            page_languages: Some(vec![None, Some("zh-Hant".into())]),
            section_titles: None,
            actual_texts: Some(vec![Some("正文第一行\n正文第二行".into()), None]),
        };
        let mut output = PdfArchiveDownload::with_tags(
            source(), TITLE.into(), 72, false, WORKING, OUTPUT, Some(tags),
        ).unwrap();
        output.append_page(PdfSearchPage::new(1, 0)).unwrap();
        output.append_page(PdfSearchPage::new(0, 90)).unwrap();
        let bytes = output.finish().unwrap();
        let pdf = page_tree::load_pdf(&bytes, WORKING).unwrap();
        let catalog = pdf.catalog().unwrap();
        assert_eq!(catalog.get(b"Lang").unwrap().as_str().unwrap(), b"zh-CN");
        let root = catalog.get_deref(b"StructTreeRoot", &pdf).unwrap().as_dict().unwrap();
        let group = root.get_deref(b"K", &pdf).unwrap().as_dict().unwrap();
        let figures = group.get(b"K").unwrap().as_array().unwrap();
        let tree = root.get_deref(b"ParentTree", &pdf).unwrap().as_dict().unwrap();
        let nums = tree.get(b"Nums").unwrap().as_array().unwrap();
        assert_eq!(nums.len(), 4);
        for (index, page) in pdf.get_pages().into_values().enumerate() {
            let key = pdf.get_dictionary(page).unwrap().get(b"StructParents").unwrap();
            assert_eq!(key.as_i64().unwrap(), index as i64);
            assert_eq!(nums[2 * index], *key);
            assert_eq!(nums[2 * index + 1].as_array().unwrap()[0], figures[index]);
            let figure = pdf.get_dictionary(figures[index].as_reference().unwrap()).unwrap();
            assert_eq!(figure.get(b"Pg").unwrap().as_reference().unwrap(), page);
            assert_eq!(figure.get(b"Lang").ok().and_then(|v| v.as_str().ok()),
                [None, Some(b"zh-Hant".as_slice())][index], "inherit the document language unless overridden");
            assert_eq!(lopdf::decode_text_string(figure.get(b"Alt").unwrap()).unwrap(), ["蓝色页", "红色页"][index]);
            let actual = figure.get(b"ActualText").ok().map(|value| lopdf::decode_text_string(value).expect("Unicode text"));
            assert_eq!(actual.as_deref(), [Some("正文第一行\n正文第二行"), None][index], "page transcript");
            let content = pdf.get_page_content_with_limit(page, 16 * 1024 * 1024).unwrap();
            let content = String::from_utf8_lossy(&content);
            assert!(content.contains("/Figure <</MCID 0>> BDC"));
            if index == 1 { assert!(content.contains("/Artifact BMC")); }
        }
    }

    #[test]
    fn archive_section_preserves_figure_ownership_across_pages() {
        let tags = PdfArchiveTags {
            language: "zh".into(),
            descriptions: vec!["甲".into(), "乙".into()],
            actual_texts: None,
            page_languages: None,
            section_titles: Some(vec![Some("第一章".into()), None]),
        };
        let mut output = PdfArchiveDownload::with_tags(
            source(), TITLE.into(), 72, false, WORKING, OUTPUT, Some(tags),
        ).expect("initialize a sectioned archive");
        for index in [1, 0] {
            output.append_page(PdfSearchPage::new(index, 0)).expect("append a selected page");
        }
        let bytes = output.finish().expect("finish the tag tree");
        let pdf = page_tree::load_pdf(&bytes, WORKING).expect("open the archive");
        let root = pdf.catalog().expect("catalog").get_deref(b"StructTreeRoot", &pdf)
            .and_then(|value| value.as_dict()).expect("structure tree");
        let group = root.get_deref(b"K", &pdf).and_then(|value| value.as_dict()).expect("document");
        let chapters = group.get(b"K").and_then(|value| value.as_array()).expect("chapters");
        assert_eq!(chapters.len(), 1, "two pages share one section");
        let id = chapters[0].as_reference().expect("section identity");
        let outline = pdf
            .catalog()
            .expect("catalog")
            .get_deref(b"Outlines", &pdf)
            .and_then(Object::as_dict)
            .expect("archive bookmarks");
        let bookmark = outline
            .get_deref(b"First", &pdf)
            .and_then(Object::as_dict)
            .expect("chapter bookmark");
        assert_eq!(
            bookmark
                .get(b"SE")
                .and_then(Object::as_reference)
                .expect("section"),
            id,
            "same section identity"
        );
        let destination = bookmark
            .get(b"Dest")
            .and_then(Object::as_array)
            .expect("fit destination");
        let first_page = pdf
            .get_pages()
            .into_values()
            .next()
            .expect("first output page");
        assert_eq!(
            destination.as_slice(),
            &[Object::Reference(first_page), Object::Name(b"Fit".to_vec())],
            "the chapter must fit the first exported page in output order"
        );
        assert_eq!(
            outline.get(b"First").expect("first"),
            outline.get(b"Last").expect("last"),
            "one chapter"
        );
        let section = pdf.get_dictionary(id).expect("section");
        let title = section.get(b"T").expect("section title");
        assert_eq!(lopdf::decode_text_string(title).expect("Unicode"), "第一章", "preserve author title");
        let figures = section.get(b"K").and_then(|value| value.as_array()).expect("figures");
        assert_eq!(figures.len(), 2, "no pages were dropped");
        for (figure, page) in figures.iter().zip(pdf.get_pages().into_values()) {
            let record = pdf.get_dictionary(figure.as_reference().expect("figure ID")).expect("figure");
            assert_eq!(record.get(b"P").expect("parent"), &Object::Reference(id), "figure points back to section");
            assert_eq!(record.get(b"Pg").expect("page"), &Object::Reference(page), "physical order is preserved");
        }
    }

    #[test]
    fn tagged_archive_rejects_missing_or_oversized_descriptions() {
        for (language, alt) in [
            ("", "page"),
            ("en--US", "page"),
            ("zh", "  "),
            ("en", "a\0b"),
            ("zh-CN", "\u{feff}\u{85}\t"),
        ] {
            let tags = PdfArchiveTags { language: language.into(), descriptions: vec![alt.into()], actual_texts: None, page_languages: None, section_titles: None };
            assert!(tags.budget().is_err());
        }
        let mut tags = PdfArchiveTags { language: "en".into(), descriptions: vec!["a".repeat(8193)], actual_texts: None, page_languages: None, section_titles: None };
        assert!(tags.budget().is_err());
        tags.descriptions = vec!["page".into(), "extra".into()];
        let mut output = PdfArchiveDownload::with_tags(
            source(), TITLE.into(), 72, false, WORKING, OUTPUT, Some(tags),
        ).unwrap();
        output.append_page(PdfSearchPage::new(0, 0)).unwrap();
        assert!(output.finish().is_err());
    }

    #[test]
    fn selected_pages_keep_appearance_and_searchable_text() {
        let bytes = archive(source(), true, OUTPUT)
            .finish()
            .expect("write archive");
        let document = page_tree::load_pdf(&bytes, WORKING).expect("reopen archive");
        let geometry = page_tree::inspect_pdf(&bytes, WORKING).expect("inspect archived paper");
        let sizes: Vec<_> = geometry
            .iter()
            .map(|page| (page.width, page.height))
            .collect();
        assert_eq!(
            sizes,
            [(90.0, 110.0), (120.0, 80.0)],
            "paper preserves selected order, crop, rotation and UserUnit"
        );

        let ids: Vec<_> = document.get_pages().into_values().collect();
        let (width, height, blue) = image(&document, ids[0]);
        assert_eq!(
            (width, height),
            (90, 110),
            "raster retains the first selected page resolution"
        );
        assert_eq!(&blue[..3], &[0, 0, 255], "first selected page stays blue");
        assert!(
            blue.chunks_exact(3).any(|rgb| rgb == [0, 255, 0]),
            "annotation appearance is composited on the page"
        );
        let (width, height, red) = image(&document, ids[1]);
        assert_eq!(
            (width, height),
            (120, 80),
            "raster resolution follows UserUnit and rotation"
        );
        assert_eq!(&red[..3], &[255, 0, 0], "second selected page stays red");

        let pages = [PdfSearchPage::new(0, 0), PdfSearchPage::new(1, 0)];
        let text = download::download_pdf_text(bytes.clone(), &pages, WORKING, OUTPUT)
            .expect("extract text from the archived PDF");
        assert_eq!(
            text, b"Second\x0cVisible",
            "text follows selection and excludes cropped characters"
        );

        let catalog = document.catalog().expect("read archive catalog");
        let stream = |object: &Object| {
            document
                .get_object(object.as_reference().expect("stream reference"))
                .and_then(Object::as_stream)
                .expect("resolve resource stream")
        };
        let metadata = stream(catalog.get(b"Metadata").expect("XMP catalog entry"));
        let xml = std::str::from_utf8(&metadata.content).expect("read UTF-8 XMP");
        let xml = roxmltree::Document::parse(xml).expect("parse XMP");
        let identification = |name| {
            xml.descendants()
                .find(|node| node.has_tag_name(("http://www.aiim.org/pdfa/ns/id/", name)))
                .and_then(|node| node.text())
        };
        assert_eq!(identification("part"), Some("2"), "XMP identifies PDF/A-2");
        assert_eq!(
            identification("conformance"),
            Some("B"),
            "XMP identifies level B"
        );
        assert!(
            xml.descendants().any(|node| node.text() == Some(TITLE)),
            "XMP retains the literal title"
        );
        let intents = catalog
            .get(b"OutputIntents")
            .and_then(Object::as_array)
            .expect("output intents");
        let intent = document
            .get_dictionary(intents[0].as_reference().expect("output intent reference"))
            .expect("resolve output intent");
        assert_eq!(
            intent
                .get(b"S")
                .and_then(Object::as_name)
                .expect("output intent subtype"),
            b"GTS_PDFA1",
            "select PDF/A output intent"
        );
        assert_eq!(
            stream(
                intent
                    .get(b"DestOutputProfile")
                    .expect("destination profile")
            )
            .content,
            SRGB_PROFILE,
            "embed the ICC profile"
        );
        assert!(
            document.trailer.has(b"ID"),
            "write the archive file identifiers"
        );

        if let Some(path) = std::env::var_os("OFFICE_VIEWER_PDFA_VALIDATION_OUTPUT") {
            std::fs::write(path, bytes).expect("write the veraPDF test fixture");
        }
    }

    #[test]
    fn annotation_option_and_output_limits_apply_to_archive() {
        let base = source();
        let no_notes = archive(base.clone(), false, OUTPUT)
            .finish()
            .expect("write archive without annotations");
        let document =
            page_tree::load_pdf(&no_notes, WORKING).expect("reopen archive without annotations");
        let (_, _, rgb) = image(&document, document.get_pages()[&1]);
        assert!(
            !rgb.chunks_exact(3).any(|pixel| pixel == [0, 255, 0]),
            "exclude the annotated square when annotations are disabled",
        );
        assert!(
            matches!(
                PdfArchiveDownload::new(base.clone(), String::new(), 72, false, WORKING, 1024),
                Err(PdfError::Limit)
            ),
            "reject an output budget too small for the embedded ICC profile",
        );
        let smaller = archive(base, false, no_notes.len() - 1);
        assert!(
            matches!(smaller.finish(), Err(PdfError::Limit)),
            "PDF trailer and object overhead count against the full output limit"
        );
    }
}
