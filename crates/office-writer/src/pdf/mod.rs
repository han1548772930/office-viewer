//! Independent PDF 1.7 output from the editor's prepared physical pages.
//! The stream owns its output, borrows each JPEG once, and stops after any
//! failed append. A partially written stream can never be published.
use crate::ExportError;
use std::fmt::{self, Write as _};
use std::mem::size_of;

#[path = "pdf_jpeg.rs"]
mod jpeg;

pub struct PdfDocument {
    bytes: Vec<u8>,
    offsets: Vec<usize>,
    pages: Vec<u32>,
    maximum_output: usize,
    maximum_working: usize,
    peak_working: usize,
    title: String,
    failed: bool,
}

fn invalid(message: &str) -> ExportError {
    ExportError {
        code: "PDF_INVALID_INPUT",
        message: message.to_owned(),
    }
}
fn memory() -> ExportError {
    ExportError {
        code: "WASM_MEMORY_LIMIT",
        message: "PDF buffers exceed the configured memory budget".into(),
    }
}
fn failed() -> ExportError {
    ExportError {
        code: "PDF_WRITER_FAILED",
        message: "A failed PDF stream must be released".into(),
    }
}

/// Admit both allocations during geometric growth. Use the minimum required
/// capacity when doubling would exceed the live-input/output working budget.
fn reserve<T>(
    buffer: &mut Vec<T>,
    additional: usize,
    retained: usize,
    input: usize,
    maximum_working: usize,
    maximum_capacity: usize,
    peak: &mut usize,
) -> Result<(), ExportError> {
    let required = buffer
        .len()
        .checked_add(additional)
        .filter(|value| *value <= maximum_capacity)
        .ok_or_else(memory)?;
    if required <= buffer.capacity() {
        let live = retained
            .checked_add(input)
            .filter(|value| *value <= maximum_working)
            .ok_or_else(memory)?;
        *peak = (*peak).max(live);
        return Ok(());
    }
    let available = maximum_working
        .checked_sub(retained)
        .and_then(|value| value.checked_sub(input))
        .ok_or_else(memory)?
        / size_of::<T>();
    if required > available {
        return Err(memory());
    }
    let target = required
        .max(buffer.capacity().saturating_mul(2).max(16))
        .min(maximum_capacity)
        .min(available);
    let live = retained
        .checked_add(input)
        .and_then(|value| value.checked_add(target * size_of::<T>()))
        .ok_or_else(memory)?;
    *peak = (*peak).max(live);
    buffer
        .try_reserve_exact(target - buffer.len())
        .map_err(|_| memory())
}

struct StreamFormatter<'a> {
    document: &'a mut PdfDocument,
    input: usize,
    error: Option<ExportError>,
}
struct FormatLength(usize);
impl fmt::Write for FormatLength {
    fn write_str(&mut self, value: &str) -> fmt::Result {
        self.0 = self.0.checked_add(value.len()).ok_or(fmt::Error)?;
        Ok(())
    }
}
impl fmt::Write for StreamFormatter<'_> {
    fn write_str(&mut self, value: &str) -> fmt::Result {
        self.document
            .append(value.as_bytes(), self.input)
            .map_err(|error| {
                self.error = Some(error);
                fmt::Error
            })
    }
}

impl PdfDocument {
    pub fn new(
        title: String,
        maximum_output: usize,
        maximum_working: usize,
    ) -> Result<Self, ExportError> {
        Self::new_with_external_input(title, maximum_output, maximum_working, 0)
    }
    /// Include a caller-owned input that remains live during construction.
    /// The title allocation itself moves into the document without copying.
    pub(crate) fn new_with_external_input(
        title: String,
        maximum_output: usize,
        maximum_working: usize,
        external_input_bytes: usize,
    ) -> Result<Self, ExportError> {
        if title.len() > 65_536 || maximum_output == 0 || maximum_working == 0 {
            return Err(invalid("title or budget is invalid"));
        }
        let mut document = Self {
            bytes: Vec::new(),
            offsets: Vec::new(),
            pages: Vec::new(),
            maximum_output,
            maximum_working,
            peak_working: 0,
            title,
            failed: false,
        };
        let retained = document.retained_bytes();
        reserve(
            &mut document.offsets,
            4,
            retained,
            external_input_bytes,
            maximum_working,
            120_004,
            &mut document.peak_working,
        )?;
        document.offsets.extend([0; 4]);
        document.append(b"%PDF-1.7\n%\xe2\xe3\xcf\xd3\n", external_input_bytes)?;
        Ok(document)
    }
    pub fn retained_bytes(&self) -> usize {
        self.bytes
            .capacity()
            .saturating_add(self.offsets.capacity().saturating_mul(size_of::<usize>()))
            .saturating_add(self.pages.capacity().saturating_mul(size_of::<u32>()))
            .saturating_add(self.title.capacity())
    }
    pub fn peak_working_bytes(&self) -> usize {
        self.peak_working
    }
    pub fn page_count(&self) -> usize {
        self.pages.len()
    }
    fn append(&mut self, bytes: &[u8], input: usize) -> Result<(), ExportError> {
        let retained = self.retained_bytes();
        reserve(
            &mut self.bytes,
            bytes.len(),
            retained,
            input,
            self.maximum_working,
            self.maximum_output,
            &mut self.peak_working,
        )?;
        let live = self
            .retained_bytes()
            .checked_add(input)
            .filter(|value| *value <= self.maximum_working)
            .ok_or_else(memory)?;
        self.peak_working = self.peak_working.max(live);
        self.bytes.extend_from_slice(bytes);
        Ok(())
    }
    fn write(&mut self, input: usize, arguments: fmt::Arguments<'_>) -> Result<(), ExportError> {
        let mut output = StreamFormatter {
            document: self,
            input,
            error: None,
        };
        output
            .write_fmt(arguments)
            .map_err(|_| output.error.take().unwrap_or_else(memory))
    }
    fn begin_object(&mut self, id: u32, input: usize) -> Result<(), ExportError> {
        let index = usize::try_from(id).map_err(|_| memory())?;
        if index >= self.offsets.len() || self.offsets[index] != 0 {
            return Err(invalid("PDF object identity is duplicate or out of bounds"));
        }
        self.offsets[index] = self.bytes.len();
        self.write(input, format_args!("{id} 0 obj\n"))
    }
    fn object(&mut self, id: u32, body: &[u8], input: usize) -> Result<(), ExportError> {
        self.begin_object(id, input)?;
        self.append(body, input)?;
        self.append(b"\nendobj\n", input)
    }
    pub fn append_page(
        &mut self,
        width_css: f64,
        height_css: f64,
        pixel_width: u32,
        pixel_height: u32,
        jpeg: &[u8],
    ) -> Result<(), ExportError> {
        self.append_page_with_external_input(
            width_css,
            height_css,
            pixel_width,
            pixel_height,
            jpeg,
            0,
        )
    }
    /// Count the borrowed JPEG and its caller-owned source during every output
    /// growth. Native callers have no second JS buffer and pass through above.
    pub(crate) fn append_page_with_external_input(
        &mut self,
        width_css: f64,
        height_css: f64,
        pixel_width: u32,
        pixel_height: u32,
        jpeg: &[u8],
        external_input_bytes: usize,
    ) -> Result<(), ExportError> {
        if self.failed {
            return Err(failed());
        }
        let result = jpeg
            .len()
            .checked_add(external_input_bytes)
            .ok_or_else(memory)
            .and_then(|input| {
                self.append_page_inner(
                    width_css,
                    height_css,
                    pixel_width,
                    pixel_height,
                    jpeg,
                    input,
                )
            });
        if result.is_err() {
            self.failed = true;
        }
        result
    }
    fn append_page_inner(
        &mut self,
        width_css: f64,
        height_css: f64,
        pixel_width: u32,
        pixel_height: u32,
        jpeg: &[u8],
        input: usize,
    ) -> Result<(), ExportError> {
        if self.pages.len() >= 40_000
            || !width_css.is_finite()
            || !height_css.is_finite()
            || !(1.0..=20_000.0).contains(&width_css)
            || !(1.0..=20_000.0).contains(&height_css)
        {
            return Err(invalid("page dimensions or count are invalid"));
        }
        let (actual_width, actual_height, components) = jpeg::dimensions(jpeg)?;
        if u32::from(actual_width) != pixel_width || u32::from(actual_height) != pixel_height {
            return Err(invalid("page dimensions disagree with its JPEG frame"));
        }
        let page = u32::try_from(self.offsets.len()).map_err(|_| memory())?;
        let (image, contents) = (page + 1, page + 2);
        let retained = self.retained_bytes();
        reserve(
            &mut self.offsets,
            3,
            retained,
            input,
            self.maximum_working,
            120_004,
            &mut self.peak_working,
        )?;
        let retained = self.retained_bytes();
        reserve(
            &mut self.pages,
            1,
            retained,
            input,
            self.maximum_working,
            40_000,
            &mut self.peak_working,
        )?;
        self.offsets.extend([0; 3]);
        let (w, h) = (width_css * 0.75, height_css * 0.75);
        self.begin_object(page, input)?;
        self.write(input, format_args!("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {w} {h}] /Resources << /XObject << /PageImage {image} 0 R >> >> /Contents {contents} 0 R >>\nendobj\n"))?;
        let space = if components == 1 {
            "/DeviceGray"
        } else {
            "/DeviceRGB"
        };
        self.begin_object(image, input)?;
        self.write(input, format_args!("<< /Type /XObject /Subtype /Image /Width {pixel_width} /Height {pixel_height} /ColorSpace {space} /BitsPerComponent 8 /Filter /DCTDecode /Length {} >>\nstream\n", jpeg.len()))?;
        self.append(jpeg, input)?;
        self.append(b"\nendstream\nendobj\n", input)?;
        // Count and format directly into the retained stream without a second
        // page-content String. The formatting arguments borrow stack values.
        let mut painting = FormatLength(0);
        painting
            .write_fmt(format_args!("q\n{w} 0 0 {h} 0 0 cm\n/PageImage Do\nQ\n"))
            .map_err(|_| memory())?;
        self.begin_object(contents, input)?;
        self.write(
            input,
            format_args!("<< /Length {} >>\nstream\n", painting.0),
        )?;
        self.write(
            input,
            format_args!("q\n{w} 0 0 {h} 0 0 cm\n/PageImage Do\nQ\n"),
        )?;
        self.append(b"endstream\nendobj\n", input)?;
        self.pages.push(page);
        Ok(())
    }
    pub fn finish(mut self) -> Result<Vec<u8>, ExportError> {
        if self.failed {
            return Err(failed());
        }
        if self.pages.is_empty() {
            return Err(invalid("PDF has no physical pages"));
        }
        self.object(1, b"<< /Type /Catalog /Pages 2 0 R >>", 0)?;
        let count = self.pages.len();
        self.begin_object(2, 0)?;
        self.write(0, format_args!("<< /Type /Pages /Count {count} /Kids ["))?;
        for index in 0..count {
            let page = self.pages[index];
            self.write(0, format_args!("{page} 0 R "))?;
        }
        self.append(b"] >>\nendobj\n", 0)?;
        self.begin_object(3, 0)?;
        self.append(b"<< /Title <FEFF", 0)?;
        // Move the title; stream UTF-16 hex without a second owned title.
        let title = std::mem::take(&mut self.title);
        for unit in title.encode_utf16() {
            self.write(title.capacity(), format_args!("{unit:04X}"))?;
        }
        self.append(
            b"> /Creator (Office Studio) /Producer (Office Studio Rust PDF writer) >>\nendobj\n",
            title.capacity(),
        )?;
        drop(title);
        let start = self.bytes.len();
        let count = self.offsets.len();
        self.write(0, format_args!("xref\n0 {count}\n0000000000 65535 f \n"))?;
        for index in 1..count {
            let offset = u64::try_from(self.offsets[index])
                .map_err(|_| invalid("PDF cross-reference offset is invalid"))?;
            if offset == 0 || offset > 9_999_999_999 {
                return Err(invalid("PDF cross-reference offset is invalid"));
            }
            self.write(0, format_args!("{offset:010} 00000 n \n"))?;
        }
        self.write(
            0,
            format_args!(
                "trailer\n<< /Size {count} /Root 1 0 R /Info 3 0 R >>\nstartxref\n{start}\n%%EOF\n"
            ),
        )?;
        // Vec movement has no native output copy; the WASM adapter separately
        // admits and records its independent-output copy.
        Ok(self.bytes)
    }
}

#[cfg(test)]
#[path = "pdf_tests.rs"]
mod tests;
