//! Download visible PDF content without transferring page rasters across the Worker boundary.
//!
//! Reference: ONLYOFFICE web-apps f79972a4, apps/pdfeditor/main/app/controller/LeftMenu.js
//! (`_saveAsFormat`) and view/FileMenuPanels.js (JPG/PNG save-copy archives).

use std::io::{self, Cursor, Seek, SeekFrom, Write};

use image::codecs::jpeg::{JpegEncoder, PixelDensity};
use image::{GenericImageView, ImageError, Rgb};
use pdf_oxide::PdfDocument;
use serde::Deserialize;
use zip::result::ZipError;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipWriter};

use crate::content::search::PdfSearchPage;
use crate::content::text_layer::{self, PdfTextSpan};
use crate::document::page_tree::{PdfError, PdfImageInputs, PdfPageSpec};
use crate::rendering::render::{self, PdfRaster};

const MAX_DOWNLOAD_PAGES: usize = 4_000;
const DEFAULT_JPEG_QUALITY: u8 = 90;
const ZIP_WORK_BYTES_PER_ENTRY: usize = 1024;

/// The encoded filename extension for a PDF image download.
#[derive(Clone, Copy, Debug, Deserialize, PartialEq, Eq)]
#[serde(rename_all = "lowercase")]
#[non_exhaustive]
pub enum PdfImageDownloadFormat {
    Jpg,
    Png,
}

impl PdfImageDownloadFormat {
    fn extension(self) -> &'static str {
        match self {
            Self::Jpg => "jpg",
            Self::Png => "png",
        }
    }

    fn encoder_working_bytes(self) -> usize {
        match self {
            Self::Jpg => 64 * 1024,
            Self::Png => 1024 * 1024,
        }
    }
}

/// Raster settings shared by single images and archive entries.
#[derive(Clone, Copy, Debug, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfImageDownloadOptions {
    pub format: PdfImageDownloadFormat,
    pub dpi: u32,
    pub include_annotations: bool,
    #[serde(default)]
    pub quality: Option<u8>,
}

impl PdfImageDownloadOptions {
    /// Set the raster format, target resolution and annotation visibility.
    pub fn new(format: PdfImageDownloadFormat, dpi: u32, include_annotations: bool) -> Self {
        Self {
            format,
            dpi,
            include_annotations,
            quality: None,
        }
    }

    fn validate(self) -> Result<(), PdfError> {
        if !(1..=600).contains(&self.dpi) {
            return Err(PdfError::Invalid("Invalid PDF image resolution"));
        }
        if self
            .quality
            .is_some_and(|quality| !(1..=100).contains(&quality))
        {
            return Err(PdfError::Invalid("Invalid PDF image quality"));
        }
        Ok(())
    }
}

/// One materialized archive page and its one-based number in the editor.
#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfImageDownloadPage {
    pub page: PdfPageSpec,
    pub page_number: usize,
}

impl PdfImageDownloadPage {
    /// Construct an archive page associated with the supplied editor page number.
    pub fn new(page: PdfPageSpec, page_number: usize) -> Self {
        Self { page, page_number }
    }
}

pub(crate) struct DownloadOutput {
    buffer: Cursor<Vec<u8>>,
    limit: usize,
}

impl DownloadOutput {
    pub(crate) fn new(limit: usize) -> Self {
        Self {
            buffer: Cursor::new(Vec::new()),
            limit,
        }
    }

    fn len(&self) -> usize {
        self.buffer.get_ref().len()
    }

    fn truncate(&mut self, len: usize) {
        self.buffer.get_mut().truncate(len);
        self.buffer.set_position(len as u64);
    }

    pub(crate) fn into_bytes(self) -> Vec<u8> {
        self.buffer.into_inner()
    }
}

impl Write for DownloadOutput {
    fn write(&mut self, data: &[u8]) -> io::Result<usize> {
        if data.is_empty() {
            return Ok(0);
        }
        let end = self.buffer.position().saturating_add(data.len() as u64);
        if end > self.limit as u64 {
            return Err(io::Error::from(io::ErrorKind::OutOfMemory));
        }
        let end = end as usize;
        let bytes = self.buffer.get_mut();
        let capacity = bytes.capacity();
        if end > capacity {
            let new_capacity = end.max(capacity.saturating_mul(2)).min(self.limit);
            bytes
                .try_reserve_exact(new_capacity - bytes.len())
                .map_err(|_| io::Error::from(io::ErrorKind::OutOfMemory))?;
        }
        self.buffer.write(data)
    }

    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}

impl Seek for DownloadOutput {
    fn seek(&mut self, seek: SeekFrom) -> io::Result<u64> {
        let previous = self.buffer.position();
        let position = self.buffer.seek(seek)?;
        if position > self.limit as u64 {
            self.buffer.set_position(previous);
            return Err(io::Error::from(io::ErrorKind::OutOfMemory));
        }
        Ok(position)
    }
}

fn io_error(error: &io::Error, message: &'static str) -> PdfError {
    match error.kind() {
        io::ErrorKind::OutOfMemory => PdfError::Limit,
        _ => PdfError::Invalid(message),
    }
}

fn zip_error(error: ZipError) -> PdfError {
    const MESSAGE: &str = "Could not write the PDF image archive";
    match error {
        ZipError::Io(error) => io_error(&error, MESSAGE),
        _ => PdfError::Invalid(MESSAGE),
    }
}

fn png_error(error: png::EncodingError) -> PdfError {
    const MESSAGE: &str = "Could not encode the PDF page as PNG";
    match error {
        png::EncodingError::IoError(error) => io_error(&error, MESSAGE),
        png::EncodingError::LimitsExceeded => PdfError::Limit,
        _ => PdfError::Invalid(MESSAGE),
    }
}

fn jpeg_error(error: ImageError) -> PdfError {
    const MESSAGE: &str = "Could not encode the PDF page as JPEG";
    match error {
        ImageError::IoError(error) => io_error(&error, MESSAGE),
        _ => PdfError::Invalid(MESSAGE),
    }
}

pub(crate) fn open_document(source: Vec<u8>) -> Result<PdfDocument, PdfError> {
    let document = PdfDocument::from_bytes(source).map_err(PdfError::Render)?;
    if document.is_encrypted() {
        return Err(PdfError::Protected);
    }
    Ok(document)
}

pub(crate) fn after_source(working_bytes: usize, source_bytes: usize) -> Result<usize, PdfError> {
    working_bytes
        .checked_sub(source_bytes.checked_mul(6).ok_or(PdfError::Limit)?)
        .ok_or(PdfError::Limit)
}

pub(crate) fn download_budget(
    available_bytes: usize,
    working_bytes: usize,
    output_bytes: usize,
) -> Result<(usize, usize), PdfError> {
    let limit = output_bytes.min(working_bytes / 6).min(available_bytes / 3);
    if limit == 0 {
        return Err(PdfError::Limit);
    }
    // Allow both the old and new allocation while a growing output buffer is moved.
    Ok((available_bytes - 2 * limit, limit))
}

/// Extract text incrementally so the Worker can cancel or report progress between pages.
pub struct PdfTextDownload {
    document: PdfDocument,
    output: DownloadOutput,
    page_working_bytes: usize,
    pages: usize,
}

impl PdfTextDownload {
    /// Open the source and reserve its download budget.
    pub fn new(
        source: Vec<u8>,
        working_bytes: usize,
        output_bytes: usize,
    ) -> Result<Self, PdfError> {
        let available = after_source(working_bytes, source.len())?;
        let (page_working_bytes, limit) = download_budget(available, working_bytes, output_bytes)?;
        Ok(Self {
            document: open_document(source)?,
            output: DownloadOutput::new(limit),
            page_working_bytes,
            pages: 0,
        })
    }

    /// Append one page's visible text in extraction order using a form feed between pages.
    pub fn append_page(&mut self, page: PdfSearchPage) -> Result<(), PdfError> {
        if self.pages == MAX_DOWNLOAD_PAGES {
            return Err(PdfError::Limit);
        }
        let spans = text_layer::read_pdf_text_page(&self.document, page, self.page_working_bytes)?;
        let before = self.output.len();
        if let Err(error) = self.write_page(&spans) {
            self.output.truncate(before);
            return Err(io_error(&error, "Could not write the PDF text download"));
        }
        self.pages += 1;
        Ok(())
    }

    fn write_page(&mut self, spans: &[PdfTextSpan]) -> io::Result<()> {
        if self.pages > 0 {
            self.output.write_all(b"\x0c")?;
        }
        for span in spans {
            self.output.write_all(span.separator_before.as_bytes())?;
            write_visible_text(&mut self.output, span)?;
        }
        Ok(())
    }

    /// Return the accumulated UTF-8 bytes.
    pub fn finish(self) -> Vec<u8> {
        self.output.into_bytes()
    }
}

fn write_visible_text(output: &mut DownloadOutput, span: &PdfTextSpan) -> io::Result<()> {
    visit_visible_text(span, |text| output.write_all(text.as_bytes()))
}

pub(crate) fn visit_visible_text<E>(
    span: &PdfTextSpan,
    mut visit: impl FnMut(&str) -> Result<(), E>,
) -> Result<(), E> {
    let mut glyphs = span.glyphs.iter().peekable();
    let mut utf16 = 0;
    let mut visible_start = None;
    for (byte, character) in span.text.char_indices() {
        let end = utf16 + character.len_utf16();
        let visible = glyphs
            .next_if(|glyph| glyph.start == utf16 && glyph.end == end)
            .is_some();
        if visible {
            visible_start.get_or_insert(byte);
        } else if let Some(start) = visible_start.take() {
            visit(&span.text[start..byte])?;
        }
        utf16 = end;
    }
    if let Some(start) = visible_start {
        visit(&span.text[start..])?;
    }
    Ok(())
}

/// Download selected PDF pages as UTF-8 in the supplied order.
pub fn download_pdf_text(
    source: Vec<u8>,
    pages: &[PdfSearchPage],
    working_bytes: usize,
    output_bytes: usize,
) -> Result<Vec<u8>, PdfError> {
    if pages.is_empty() {
        return Err(PdfError::Invalid("No PDF pages selected for text download"));
    }
    let mut download = PdfTextDownload::new(source, working_bytes, output_bytes)?;
    for &page in pages {
        download.append_page(page)?;
    }
    Ok(download.finish())
}

/// Render and encode one PDF page, applying pending page edits.
pub fn download_pdf_image(
    source: Option<Vec<u8>>,
    page: &PdfPageSpec,
    options: PdfImageDownloadOptions,
    working_bytes: usize,
    output_bytes: usize,
) -> Result<Vec<u8>, PdfError> {
    download_pdf_image_with_images(
        source,
        page,
        options,
        PdfImageInputs::default(),
        working_bytes,
        output_bytes,
    )
}

pub(crate) fn download_pdf_image_with_images(
    source: Option<Vec<u8>>,
    page: &PdfPageSpec,
    options: PdfImageDownloadOptions,
    images: PdfImageInputs<'_>,
    working_bytes: usize,
    output_bytes: usize,
) -> Result<Vec<u8>, PdfError> {
    options.validate()?;
    let available = after_source(working_bytes, source.as_ref().map_or(0, Vec::len))?;
    let available = available
        .checked_sub(options.format.encoder_working_bytes())
        .ok_or(PdfError::Limit)?;
    let (_, limit) = download_budget(available, working_bytes, output_bytes)?;
    let render_working = working_bytes - options.format.encoder_working_bytes() - 2 * limit;
    let raster = render::render_pdf_page_with_images(
        source,
        page,
        options.dpi,
        options.include_annotations,
        images,
        render_working,
        render_working,
    )?;
    let mut output = DownloadOutput::new(limit);
    encode_image(&mut output, &raster, page, options)?;
    Ok(output.into_bytes())
}

/// Encode a materialized PDF as an archive one page at a time.
pub struct PdfImageArchive {
    document: PdfDocument,
    archive: Option<ZipWriter<DownloadOutput>>,
    options: PdfImageDownloadOptions,
    page_working_bytes: usize,
    pages: usize,
}

impl PdfImageArchive {
    /// Open the materialized source once and initialize the bounded ZIP output.
    pub fn new(
        source: Vec<u8>,
        options: PdfImageDownloadOptions,
        working_bytes: usize,
        output_bytes: usize,
    ) -> Result<Self, PdfError> {
        options.validate()?;
        let available = after_source(working_bytes, source.len())?
            .checked_sub(options.format.encoder_working_bytes())
            .ok_or(PdfError::Limit)?;
        let (page_working_bytes, limit) = download_budget(available, working_bytes, output_bytes)?;
        Ok(Self {
            document: open_document(source)?,
            archive: Some(ZipWriter::new(DownloadOutput::new(limit))),
            options,
            page_working_bytes,
            pages: 0,
        })
    }

    /// Render and append one entry. A failed append invalidates the archive.
    pub fn append_page(&mut self, entry: &PdfImageDownloadPage) -> Result<(), PdfError> {
        let mut archive = self
            .archive
            .take()
            .ok_or(PdfError::Invalid("PDF image archive is incomplete"))?;
        if entry.page_number == 0 {
            return Err(PdfError::Invalid("Invalid PDF download page number"));
        }
        if self.pages == MAX_DOWNLOAD_PAGES {
            return Err(PdfError::Limit);
        }
        let source_index = entry
            .page
            .source_index
            .ok_or(PdfError::Invalid("PDF download page was not materialized"))?;
        let available = self
            .page_working_bytes
            .checked_sub((self.pages + 1) * ZIP_WORK_BYTES_PER_ENTRY)
            .ok_or(PdfError::Limit)?;
        let raster = render::render_pdf_page_from_document(
            &self.document,
            source_index,
            &entry.page,
            self.options.dpi,
            self.options.include_annotations,
            available,
            available,
        )?;
        let extension = self.options.format.extension();
        let name = format!("page-{}.{extension}", entry.page_number);
        let options = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
        archive.start_file(name, options).map_err(zip_error)?;
        encode_image(&mut archive, &raster, &entry.page, self.options)?;
        self.archive = Some(archive);
        self.pages += 1;
        Ok(())
    }

    /// Write the central directory and return the completed ZIP.
    pub fn finish(self) -> Result<Vec<u8>, PdfError> {
        if self.pages == 0 {
            return Err(PdfError::Invalid(
                "No PDF pages selected for image download",
            ));
        }
        let archive = self
            .archive
            .ok_or(PdfError::Invalid("PDF image archive is incomplete"))?;
        drop(self.document);
        Ok(archive.finish().map_err(zip_error)?.into_bytes())
    }
}

/// Download selected materialized PDF pages in a ZIP containing one image per page.
pub fn download_pdf_images_zip(
    source: Vec<u8>,
    pages: &[PdfImageDownloadPage],
    options: PdfImageDownloadOptions,
    working_bytes: usize,
    output_bytes: usize,
) -> Result<Vec<u8>, PdfError> {
    let mut archive = PdfImageArchive::new(source, options, working_bytes, output_bytes)?;
    for page in pages {
        archive.append_page(page)?;
    }
    archive.finish()
}

fn encode_image(
    output: impl Write,
    raster: &PdfRaster,
    page: &PdfPageSpec,
    options: PdfImageDownloadOptions,
) -> Result<(), PdfError> {
    let dpi = effective_dpi(raster, page, options.dpi);
    match options.format {
        PdfImageDownloadFormat::Png => {
            let mut encoder = png::Encoder::new(output, raster.width, raster.height);
            encoder.set_color(png::ColorType::Rgba);
            encoder.set_depth(png::BitDepth::Eight);
            let pixels_per_meter = (f64::from(dpi) / 0.0254).round() as u32;
            encoder.set_pixel_dims(Some(png::PixelDimensions {
                xppu: pixels_per_meter,
                yppu: pixels_per_meter,
                unit: png::Unit::Meter,
            }));
            let mut writer = encoder.write_header().map_err(png_error)?;
            let mut stream = writer.stream_writer().map_err(png_error)?;
            stream
                .write_all(&raster.pixels)
                .map_err(|error| io_error(&error, "Could not write the PDF PNG data"))?;
            stream.finish().map_err(png_error)?;
            writer.finish().map_err(png_error)
        }
        PdfImageDownloadFormat::Jpg => {
            let quality = options.quality.unwrap_or(DEFAULT_JPEG_QUALITY);
            let mut encoder = JpegEncoder::new_with_quality(output, quality);
            encoder.set_pixel_density(PixelDensity::dpi(dpi as u16));
            encoder.encode_image(&JpegPage(raster)).map_err(jpeg_error)
        }
    }
}

fn effective_dpi(raster: &PdfRaster, page: &PdfPageSpec, dpi: u32) -> u32 {
    let (width, height) = if page.rotation.rem_euclid(180) == 0 {
        (page.width, page.height)
    } else {
        (page.height, page.width)
    };
    // A budget-constrained render can downscale from the requested density.
    // Allow for one pixel of rounding when recording the effective resolution.
    let rendered =
        ((f64::from(raster.width) + 1.0) / width).min((f64::from(raster.height) + 1.0) / height);
    (rendered * 72.0).floor().clamp(1.0, f64::from(dpi)) as u32
}

struct JpegPage<'raster>(&'raster PdfRaster);

impl GenericImageView for JpegPage<'_> {
    type Pixel = Rgb<u8>;

    fn dimensions(&self) -> (u32, u32) {
        (self.0.width, self.0.height)
    }

    fn get_pixel(&self, x: u32, y: u32) -> Self::Pixel {
        let offset = (y as usize * self.0.width as usize + x as usize) * 4;
        let rgba = &self.0.pixels[offset..offset + 4];
        // JPEG has no alpha. Composite each channel over the white PDF page.
        let alpha = u16::from(rgba[3]);
        Rgb(std::array::from_fn(|channel| {
            let value = u16::from(rgba[channel]) * alpha + u16::from(u8::MAX) * (255 - alpha);
            ((value + 127) / 255) as u8
        }))
    }
}

#[cfg(test)]
mod tests {
    use super::{DownloadOutput, PdfTextSpan, write_visible_text};
    use crate::content::search::PdfSearchRectangle;
    use crate::content::text_layer::PdfTextGlyph;

    #[test]
    fn visible_text_uses_utf16_offsets_for_supplementary_characters() {
        let rectangle = PdfSearchRectangle {
            x: 0.0,
            y: 0.0,
            width: 0.5,
            height: 0.5,
        };
        let span = PdfTextSpan {
            id: String::new(),
            text: "A\u{1f600}B\u{1f601}C".into(),
            font_name: String::new(),
            font_size: 12.0,
            bold: false,
            italic: false,
            separator_before: "",
            rectangle,
            glyphs: [(1, 3), (6, 7)]
                .map(|(start, end)| PdfTextGlyph {
                    start,
                    end,
                    rectangle,
                })
                .into(),
        };
        let mut output = DownloadOutput::new(8);
        write_visible_text(&mut output, &span).expect("write visible UTF-16 ranges as UTF-8");
        assert_eq!(
            output.into_bytes(),
            "\u{1f600}C".as_bytes(),
            "partially cropped spans keep only the visible UTF-16 ranges",
        );
    }
}
