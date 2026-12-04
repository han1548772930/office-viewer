use office_wasm_bridge::RetainedBuffer;
use crate::ComputeError;
use serde::{Deserialize, Serialize};
use unicode_bidi::{utf16::BidiInfo, Level};
#[path = "document_bidi_data.rs"]
mod data;
pub use data::UNICODE_VERSION as DOCUMENT_BIDI_UNICODE_VERSION;

#[derive(Debug, Clone, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DocumentBidiParams {
    pub unicode_version: String,
    pub text_units: usize,
    pub paragraph_count: usize,
}
pub struct DocumentBidiMemory {
    pub input_bytes: usize,
    pub output_bytes: usize,
    pub estimated_peak_bytes: usize,
}
pub struct DocumentBidiResult {
    /// UAX9 paragraph embedding levels, before line rule L1.
    pub levels: Vec<u8>,
    /// Base level per code unit; real Unicode paragraph separators may occur
    /// inside a domain paragraph's soft-break text.
    pub base_levels: Vec<u8>,
    pub paragraph_levels: Vec<u8>,
}

impl DocumentBidiParams {
    pub fn memory_estimate(&self) -> Result<DocumentBidiMemory, ComputeError> {
        if self.unicode_version != DOCUMENT_BIDI_UNICODE_VERSION || self.text_units > crate::MAX_ELEMENTS
            || self.paragraph_count > 250_000 || self.paragraph_count == 0 && self.text_units != 0 {
            return Err(ComputeError::invalid("Bidi version, text length or paragraph count is invalid"));
        }
        let input_bytes = self.text_units.checked_mul(2).and_then(|n| n.checked_add(self.paragraph_count.checked_mul(9)?))
            .ok_or_else(ComputeError::memory)?;
        let output_bytes = self.text_units.checked_mul(2).and_then(|n| n.checked_add(self.paragraph_count))
            .ok_or_else(ComputeError::memory)?;
        // Input TypedArrays and output copies coexist with the Rust owners.
        // unicode-bidi also owns classes, levels, isolating run sequences and
        // paragraph scratch data. This is an admission estimate, not a measured
        // memory claim; benchmarks remain part of unified validation.
        let estimated_peak_bytes = input_bytes.checked_mul(2).and_then(|n| n.checked_add(output_bytes.checked_mul(2)?))
            .and_then(|n| n.checked_add(self.text_units.checked_mul(96)?)).and_then(|n| n.checked_add(8 * 1024 * 1024))
            .ok_or_else(ComputeError::memory)?;
        Ok(DocumentBidiMemory { input_bytes, output_bytes, estimated_peak_bytes })
    }
}
fn zeros(length: usize) -> Result<Vec<u8>, ComputeError> {
    let mut result = Vec::new();
    result.try_reserve_exact(length).map_err(|_| ComputeError::memory())?;
    result.resize(length, 0);
    Ok(result)
}
fn splits_pair(text: &[u16], boundary: usize) -> bool {
    boundary > 0 && boundary < text.len() && (0xD800..=0xDBFF).contains(&text[boundary - 1]) && (0xDC00..=0xDFFF).contains(&text[boundary])
}

/// The paragraph algorithm has one authority. The step budget groups complete
/// paragraphs; UAX9 cannot split an arbitrary paragraph into independent pieces.
/// Cancellation between steps uses the shared async Worker runner. A timeout or
/// cancellation during one long paragraph must terminate that Worker.
pub struct DocumentBidi {
    text: RetainedBuffer<u16>, paragraphs: RetainedBuffer<u32>,
    directions: RetainedBuffer<u8>, result: Option<DocumentBidiResult>,
    cursor: usize, processed_units: usize,
}
impl DocumentBidi {
    pub fn new(text: impl Into<RetainedBuffer<u16>>, paragraphs: impl Into<RetainedBuffer<u32>>,
        directions: impl Into<RetainedBuffer<u8>>,
        params: DocumentBidiParams, budget: usize) -> Result<Self, ComputeError> {
        let text = text.into();
        let paragraphs = paragraphs.into();
        let directions = directions.into();
        if params.memory_estimate()?.estimated_peak_bytes > budget { return Err(ComputeError::memory()); }
        if text.len() != params.text_units || paragraphs.len() != params.paragraph_count * 2 || directions.len() != params.paragraph_count
            || directions.iter().any(|direction| *direction > 2) { return Err(ComputeError::invalid("Bidi input buffers differ from the declared dimensions")); }
        let mut end = 0;
        for paragraph in paragraphs.chunks_exact(2) {
            let start = paragraph[0] as usize;
            if start != end { return Err(ComputeError::invalid("Bidi paragraphs must cover the text once in source order")); }
            end = start.checked_add(paragraph[1] as usize).ok_or_else(ComputeError::memory)?;
            if end > text.len() || splits_pair(&text, start) || splits_pair(&text, end) {
                return Err(ComputeError::invalid("Bidi paragraph boundaries split text or a UTF-16 surrogate pair"));
            }
        }
        if end != text.len() { return Err(ComputeError::invalid("Bidi paragraph coverage is incomplete")); }
        Ok(Self { result: Some(DocumentBidiResult { levels: zeros(text.len())?, base_levels: zeros(text.len())?, paragraph_levels: zeros(directions.len())? }),
            text, paragraphs, directions, cursor: 0, processed_units: 0 })
    }
    pub fn progress(&self) -> f64 {
        (self.processed_units as f64 + self.cursor as f64) / (self.text.len() + self.directions.len()).max(1) as f64
    }
    pub fn step(&mut self, budget: u32) -> Result<bool, ComputeError> {
        let result = self.result.as_mut().ok_or_else(|| ComputeError::new("COMPUTE_RESULT_CONSUMED", "Bidi owner was consumed"))?;
        let mut processed = 0;
        while self.cursor < self.directions.len() && processed < budget.clamp(1, 65_536) as usize {
            let start = self.paragraphs[self.cursor * 2] as usize;
            let length = self.paragraphs[self.cursor * 2 + 1] as usize;
            let default = match self.directions[self.cursor] { 1 => Some(Level::ltr()), 2 => Some(Level::rtl()), _ => None };
            let info = BidiInfo::new_with_data_source(&data::Unicode17, &self.text[start..start + length], default);
            if info.levels.len() != length { return Err(ComputeError::invalid("Bidi engine returned a different UTF-16 length")); }
            for (index, level) in info.levels.iter().enumerate() { result.levels[start + index] = level.number(); }
            for paragraph in &info.paragraphs { result.base_levels[start + paragraph.range.start..start + paragraph.range.end].fill(paragraph.level.number()); }
            result.paragraph_levels[self.cursor] = info.paragraphs.first().map(|paragraph| paragraph.level.number()).unwrap_or(default.unwrap_or(Level::ltr()).number());
            self.cursor += 1; self.processed_units += length; processed += length.max(1);
        }
        Ok(self.cursor == self.directions.len())
    }
    pub fn take_result(&mut self) -> Result<DocumentBidiResult, ComputeError> {
        if self.cursor != self.directions.len() { return Err(ComputeError::new("COMPUTE_NOT_READY", "Bidi paragraph computation is incomplete")); }
        self.result.take().ok_or_else(|| ComputeError::new("COMPUTE_RESULT_CONSUMED", "Bidi result was consumed"))
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use unicode_bidi::{BidiClass, BidiDataSource};
    fn levels(text: &str, direction: u8) -> DocumentBidiResult {
        let units: Vec<_> = text.encode_utf16().collect(); let count = units.len();
        let params = DocumentBidiParams { unicode_version: "17.0.0".into(), text_units: count, paragraph_count: 1 };
        let mut job = DocumentBidi::new(units, vec![0, count as u32], vec![direction], params, 512 * 1024 * 1024).unwrap();
        while !job.step(1).unwrap() {}
        let result = job.take_result().unwrap(); assert!(job.take_result().is_err()); result
    }
    #[test]
    fn custom_data_covers_unicode17_defaults_and_supplementary_scripts() {
        assert_eq!(data::Unicode17.bidi_class('\u{10D40}'), BidiClass::AN);
        assert_eq!(data::Unicode17.bidi_class('\u{10D50}'), BidiClass::R);
        assert_eq!(data::Unicode17.bidi_class('\u{0590}'), BidiClass::R);
        assert_eq!(data::Unicode17.bidi_class('\u{20C1}'), BidiClass::ET);
        let result = levels("abc אבג", 1);
        assert_eq!(result.levels, vec![0, 0, 0, 0, 1, 1, 1]);
        assert_eq!(levels("\u{1E900}", 0).levels, vec![1, 1]);
    }
    #[test]
    fn real_paragraph_breaks_and_isolates_keep_their_source_units() {
        let text = "אב\nabc\u{2067}אב\u{2069}";
        let result = levels(text, 0);
        assert_eq!(result.levels.len(), text.encode_utf16().count());
        assert_eq!(&result.base_levels[..3], &[1, 1, 1]);
        assert!(result.base_levels[3..].iter().all(|level| *level == 0));
    }
}
