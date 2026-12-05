use crate::ComputeError;
use harfrust::font::{
    Variation,
    glyph::outline::{DrawMemory, DrawOptions, PathSink},
};
use harfrust::{
    Buffer, ClusterLevel, Direction, Feature, Font, Language, Script, ShapeOptions, ShaperFont,
};
use office_wasm_bridge::RetainedBuffer;
use serde::{Deserialize, Serialize};
use std::collections::HashMap;
use std::ops::Range;
use std::str::FromStr;

pub const DOCUMENT_SHAPING_ENGINE_VERSION: &str = "harfrust-0.16.2";
#[derive(Debug, Clone, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DocumentShapingVariation {
    pub tag: String,
    pub value: f32,
}
#[derive(Debug, Clone, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DocumentShapingParams {
    pub text_units: usize,
    pub segment_count: usize,
    pub font_bytes_length: usize,
    pub face_index: u32,
    pub font_size_px: f32,
    #[serde(default)]
    pub isolated_contexts: bool,
    pub language: Option<String>,
    #[serde(default)]
    pub features: Vec<String>,
    #[serde(default)]
    pub variations: Vec<DocumentShapingVariation>,
}
pub struct DocumentShapingMemory {
    pub input_bytes: usize,
    pub output_bytes: usize,
    pub estimated_peak_bytes: usize,
}
pub struct DocumentShapingResult {
    /// Stride 5: glyph ID, logical UTF-16 cluster start/end, input segment,
    /// shared path index (u32::MAX if no outline). Order follows visual glyph
    /// order within each shaped segment; the line bidi layer places segments.
    pub glyphs: Vec<u32>,
    /// Stride 4: x advance, y advance, x offset, y offset. Pixel coordinates
    /// use Canvas's downward-positive y axis.
    pub positions: Vec<f64>,
    /// Offset into path_commands, including the final sentinel.
    pub path_offsets: Vec<u32>,
    /// 0 move, 1 line, 2 quadratic, 3 cubic, 4 close. Each command has six
    /// coordinates; unused coordinates are zero.
    pub path_commands: Vec<u8>,
    pub path_coordinates: Vec<f64>,
    pub missing_glyphs: usize,
    pub missing_outlines: usize,
    pub ascender: f64,
    pub descender: f64,
    pub line_gap: f64,
}
impl DocumentShapingResult {
    pub fn byte_length(&self) -> usize {
        self.glyphs.len() * 4
            + self.positions.len() * 8
            + self.path_offsets.len() * 4
            + self.path_commands.len()
            + self.path_coordinates.len() * 8
    }
}
impl DocumentShapingParams {
    pub(crate) fn segment_stride(&self) -> usize {
        if self.isolated_contexts { 5 } else { 3 }
    }

    pub fn memory_estimate(&self) -> Result<DocumentShapingMemory, ComputeError> {
        if self.text_units > crate::MAX_ELEMENTS
            || self.segment_count > 250_000
            || self.font_bytes_length == 0
            || self.font_bytes_length > 64 * 1024 * 1024
            || !self.font_size_px.is_finite()
            || self.font_size_px <= 0.0
            || self.font_size_px > 4096.0
            || self.features.len() > 128
            || self.variations.len() > 64
            || self
                .language
                .as_ref()
                .is_some_and(|value| value.is_empty() || value.len() > 128 || !value.is_ascii())
        {
            return Err(ComputeError::invalid(
                "Shaping dimensions, font, size or language are invalid",
            ));
        }
        for variation in &self.variations {
            if variation.tag.len() != 4
                || !variation
                    .tag
                    .bytes()
                    .all(|byte| (0x20..=0x7E).contains(&byte))
                || !variation.value.is_finite()
            {
                return Err(ComputeError::invalid(
                    "Shaping variation tag or value is invalid",
                ));
            }
        }
        for feature in &self.features {
            if feature.len() > 256 || Feature::from_str(feature).is_err() {
                return Err(ComputeError::invalid(
                    "Shaping OpenType feature syntax is invalid",
                ));
            }
        }
        let input_bytes = self
            .text_units
            .checked_mul(2)
            .and_then(|n| n.checked_add(self.segment_count.checked_mul(self.segment_stride() * 4)?))
            .and_then(|n| n.checked_add(self.font_bytes_length))
            .ok_or_else(ComputeError::memory)?;
        // Admission estimates are deliberately separate from actual output
        // lengths. Every path/glyph append also enforces the real output budget.
        let output_bytes = self
            .text_units
            .checked_mul(104)
            .and_then(|n| n.checked_add(self.font_bytes_length.checked_mul(2)?))
            .and_then(|n| n.checked_add(self.segment_count.checked_mul(8)?))
            .and_then(|n| n.checked_add(4))
            .ok_or_else(ComputeError::memory)?;
        let estimated_peak_bytes = input_bytes
            .checked_mul(2)
            .and_then(|n| n.checked_add(output_bytes.checked_mul(2)?))
            .and_then(|n| n.checked_add(self.text_units.checked_mul(256)?))
            .and_then(|n| n.checked_add(128 * 1024 * 1024))
            .ok_or_else(ComputeError::memory)?;
        Ok(DocumentShapingMemory {
            input_bytes,
            output_bytes,
            estimated_peak_bytes,
        })
    }
}
fn splits_pair(text: &[u16], boundary: usize) -> bool {
    boundary > 0
        && boundary < text.len()
        && (0xD800..=0xDBFF).contains(&text[boundary - 1])
        && (0xDC00..=0xDFFF).contains(&text[boundary])
}
fn append<T: Copy>(target: &mut Vec<T>, values: &[T]) -> Result<(), ComputeError> {
    target
        .try_reserve(values.len())
        .map_err(|_| ComputeError::memory())?;
    target.extend_from_slice(values);
    Ok(())
}
struct OutlinePen<'a> {
    commands: &'a mut Vec<u8>,
    coordinates: &'a mut Vec<f64>,
    maximum_commands: usize,
    failed: bool,
}
impl OutlinePen<'_> {
    fn add(&mut self, kind: u8, coordinates: [f64; 6]) {
        if self.failed {
            return;
        }
        if self.commands.len() >= self.maximum_commands
            || coordinates.iter().any(|value| !value.is_finite())
            || self.commands.try_reserve(1).is_err()
            || self.coordinates.try_reserve(6).is_err()
        {
            self.failed = true;
            return;
        }
        self.commands.push(kind);
        self.coordinates.extend(coordinates);
    }
}
impl PathSink for OutlinePen<'_> {
    fn move_to(&mut self, x: f32, y: f32) {
        self.add(0, [x as f64, -(y as f64), 0.0, 0.0, 0.0, 0.0]);
    }
    fn line_to(&mut self, x: f32, y: f32) {
        self.add(1, [x as f64, -(y as f64), 0.0, 0.0, 0.0, 0.0]);
    }
    fn quad_to(&mut self, cx: f32, cy: f32, x: f32, y: f32) {
        self.add(
            2,
            [cx as f64, -(cy as f64), x as f64, -(y as f64), 0.0, 0.0],
        );
    }
    fn curve_to(&mut self, a: f32, b: f32, c: f32, d: f32, x: f32, y: f32) {
        self.add(
            3,
            [
                a as f64,
                -(b as f64),
                c as f64,
                -(d as f64),
                x as f64,
                -(y as f64),
            ],
        );
    }
    fn close(&mut self) {
        self.add(4, [0.0; 6]);
    }
}

/// Direction segments are split at strong script changes. Combining and
/// inherited characters remain with their preceding script, and leading
/// common characters adopt the first strong script. HarfRust owns the Unicode
/// shaping properties; its bundled table declares Unicode 18.0.0, independently
/// of the pinned UAX9 direction adapter's Unicode 17.0.0 data.
fn script_segments(text: &[u16], start: usize, end: usize) -> Vec<(usize, usize, Script)> {
    let mut output = Vec::new();
    let mut offset = start;
    let mut run_start = start;
    let mut script = Script::COMMON;
    for decoded in char::decode_utf16(text[start..end].iter().copied()) {
        let character = decoded.unwrap_or(char::REPLACEMENT_CHARACTER);
        let next = harfrust::unicode::script(character as u32);
        if next != Script::COMMON && next != Script::INHERITED && next != Script::UNKNOWN {
            if script != Script::COMMON && script != next {
                output.push((run_start, offset, script));
                run_start = offset;
            }
            script = next;
        }
        offset += character.len_utf16();
    }
    if run_start < end {
        output.push((run_start, end, script));
    }
    output
}

fn pre_context(text: &[u16], mut end: usize) -> Vec<u32> {
    let mut context = Vec::with_capacity(8);
    while end > 0 && context.len() < 8 {
        end -= 1;
        let last = text[end];
        if (0xDC00..=0xDFFF).contains(&last)
            && end > 0
            && (0xD800..=0xDBFF).contains(&text[end - 1])
        {
            end -= 1;
            context.push(0x10000 + ((text[end] as u32 - 0xD800) << 10) + (last as u32 - 0xDC00));
        } else {
            context.push(if (0xD800..=0xDFFF).contains(&last) {
                0xFFFD
            } else {
                last as u32
            });
        }
    }
    context
}

pub struct DocumentShaping {
    params: DocumentShapingParams,
    text: RetainedBuffer<u16>,
    segments: RetainedBuffer<u32>,
    font: Font,
    features: Vec<Feature>,
    language: Option<Language>,
    result: Option<DocumentShapingResult>,
    paths: HashMap<u32, u32>,
    cursor: usize,
    output_budget: usize,
    working_budget: usize,
}
impl DocumentShaping {
    pub fn new(
        text: impl Into<RetainedBuffer<u16>>,
        segments: impl Into<RetainedBuffer<u32>>,
        font_bytes: impl Into<RetainedBuffer<u8>>,
        params: DocumentShapingParams,
        budget: usize,
        output_budget: usize,
    ) -> Result<Self, ComputeError> {
        let text = text.into();
        let segments = segments.into();
        let font_bytes = font_bytes.into();
        if params.memory_estimate()?.estimated_peak_bytes > budget {
            return Err(ComputeError::memory());
        }
        let stride = params.segment_stride();
        if text.len() != params.text_units
            || segments.len() != params.segment_count * stride
            || font_bytes.len() != params.font_bytes_length
        {
            return Err(ComputeError::invalid(
                "Shaping input buffers differ from the declared dimensions",
            ));
        }
        let mut previous = 0;
        for segment in segments.chunks_exact(stride) {
            let start = segment[0] as usize;
            let end = start
                .checked_add(segment[1] as usize)
                .ok_or_else(ComputeError::memory)?;
            if start < previous
                || end > text.len()
                || segment[2] > 1
                || splits_pair(&text, start)
                || splits_pair(&text, end)
            {
                return Err(ComputeError::invalid(
                    "Shaping segments overlap, split UTF-16 or have an invalid direction",
                ));
            }
            previous = if params.isolated_contexts {
                let context_start = segment[3] as usize;
                let context_end = segment[4] as usize;
                if context_start < previous
                    || context_start > start
                    || context_end < end
                    || context_end > text.len()
                    || splits_pair(&text, context_start)
                    || splits_pair(&text, context_end)
                {
                    return Err(ComputeError::invalid("Shaping segment context is invalid"));
                }
                context_end
            } else {
                end
            };
        }
        let font = Font::new(font_bytes.into_vec(), params.face_index).ok_or_else(|| {
            ComputeError::invalid("Shaping font data or collection face is unreadable")
        })?;
        let variations = params
            .variations
            .iter()
            .map(|value| Variation::from((value.tag.as_str(), value.value)));
        let font = font.instance_builder().variations(variations).build();
        let features = params
            .features
            .iter()
            .map(|value| {
                Feature::from_str(value)
                    .map_err(|_| ComputeError::invalid("Invalid shaping feature"))
            })
            .collect::<Result<Vec<_>, _>>()?;
        let language = params
            .language
            .as_ref()
            .map(|value| {
                Language::new(value.as_bytes())
                    .ok_or_else(|| ComputeError::invalid("Invalid shaping language"))
            })
            .transpose()?;
        let metrics = font.metrics();
        let scale = params.font_size_px as f64 / font.units_per_em() as f64;
        let line = if metrics.use_typo_metrics {
            metrics.typo_line.or(metrics.hhea_line)
        } else {
            metrics.hhea_line.or(metrics.typo_line)
        };
        let convert = |value: i64| value as f64 / 65536.0 * scale;
        let (ascender, descender, line_gap) = line
            .map(|line| {
                (
                    convert(line.ascender.to_bits()),
                    -convert(line.descender.to_bits()),
                    convert(line.line_gap.to_bits()),
                )
            })
            .unwrap_or((
                params.font_size_px as f64 * 0.8,
                params.font_size_px as f64 * 0.2,
                0.0,
            ));
        Ok(Self {
            params,
            text,
            segments,
            font,
            features,
            language,
            result: Some(DocumentShapingResult {
                glyphs: Vec::new(),
                positions: Vec::new(),
                path_offsets: vec![0],
                path_commands: Vec::new(),
                path_coordinates: Vec::new(),
                missing_glyphs: 0,
                missing_outlines: 0,
                ascender,
                descender,
                line_gap,
            }),
            paths: HashMap::new(),
            cursor: 0,
            output_budget,
            working_budget: budget,
        })
    }
    pub fn progress(&self) -> f64 {
        if self.params.segment_count == 0 {
            1.0
        } else {
            self.cursor as f64 / self.params.segment_count as f64
        }
    }
    pub fn step(&mut self, budget: u32) -> Result<bool, ComputeError> {
        if self.result.is_none() {
            return Err(ComputeError::new(
                "COMPUTE_RESULT_CONSUMED",
                "Shaping owner was consumed",
            ));
        }
        let mut work = 0;
        let stride = self.params.segment_stride();
        while self.cursor < self.params.segment_count && work < budget.clamp(1, 65_536) as usize {
            let row = self.cursor * stride;
            let start = self.segments[row] as usize;
            let length = self.segments[row + 1] as usize;
            let end = start + length;
            let rtl = self.segments[row + 2] == 1;
            let context = if self.params.isolated_contexts {
                self.segments[row + 3] as usize..self.segments[row + 4] as usize
            } else {
                0..self.text.len()
            };
            let mut pieces = script_segments(&self.text, start, end);
            if rtl {
                pieces.reverse();
            }
            for (first, last, script) in pieces {
                self.shape_piece(first..last, &context, rtl, script)?;
            }
            self.cursor += 1;
            work += length.max(1);
        }
        Ok(self.cursor == self.params.segment_count)
    }
    fn shape_piece(
        &mut self,
        piece: Range<usize>,
        context: &Range<usize>,
        rtl: bool,
        script: Script,
    ) -> Result<(), ComputeError> {
        let mut buffer = Buffer::new();
        let start = piece.start;
        let end = piece.end;
        let local_start = (start - context.start) as u32;
        let local_end = (end - context.start) as u32;
        // HarfRust feature ranges refer to the original source's UTF-16 indices.
        buffer.push_utf16(&self.text[piece], local_start);
        let pre = pre_context(&self.text[context.start..start], start - context.start);
        let post: Vec<_> = char::decode_utf16(self.text[end..context.end].iter().copied())
            .take(8)
            .map(|value| value.unwrap_or(char::REPLACEMENT_CHARACTER) as u32)
            .collect();
        buffer.set_pre_context_codepoints(&pre);
        buffer.set_post_context_codepoints(&post);
        buffer.set_direction(if rtl {
            Direction::RightToLeft
        } else {
            Direction::LeftToRight
        });
        buffer.set_script(Some(script));
        buffer.set_language(self.language.clone());
        buffer.set_cluster_level(ClusterLevel::MonotoneGraphemes);
        buffer.guess_segment_properties();
        let mut shaper = ShaperFont::new(&self.font);
        shaper.set_scale((self.params.font_size_px * 64.0).round() as i32);
        harfrust::shape(
            &shaper,
            &mut buffer,
            ShapeOptions::default().features(&self.features),
        )
        .map_err(|error| ComputeError::invalid(error.to_string()))?;
        if !buffer.allocation_successful() {
            return Err(ComputeError::memory());
        }
        let mut boundaries: Vec<_> = buffer
            .glyph_infos()
            .iter()
            .map(|info| info.cluster)
            .collect();
        boundaries.push(local_end);
        boundaries.sort_unstable();
        boundaries.dedup();
        for (info, position) in buffer.glyph_infos().iter().zip(buffer.glyph_positions()) {
            let cluster_start = info.cluster as usize + context.start;
            if info.cluster < local_start
                || info.cluster >= local_end
                || splits_pair(&self.text, cluster_start)
            {
                return Err(ComputeError::invalid(
                    "Shaping output cluster lies outside its logical UTF-16 segment",
                ));
            }
            let next = boundaries.partition_point(|value| *value <= info.cluster);
            let cluster_end = boundaries[next] + context.start as u32;
            let path = self.path(info.glyph_id)?;
            let result = self.result.as_mut().unwrap();
            if result
                .byte_length()
                .checked_add(52)
                .is_none_or(|bytes| bytes > self.output_budget)
            {
                return Err(ComputeError::memory());
            }
            append(
                &mut result.glyphs,
                &[
                    info.glyph_id,
                    cluster_start as u32,
                    cluster_end,
                    self.cursor as u32,
                    path,
                ],
            )?;
            append(
                &mut result.positions,
                &[
                    position.x_advance as f64 / 64.0,
                    -(position.y_advance as f64) / 64.0,
                    position.x_offset as f64 / 64.0,
                    -(position.y_offset as f64) / 64.0,
                ],
            )?;
            if info.glyph_id == 0 {
                result.missing_glyphs += 1;
            }
        }
        Ok(())
    }
    fn path(&mut self, glyph_id: u32) -> Result<u32, ComputeError> {
        if let Some(index) = self.paths.get(&glyph_id) {
            return Ok(*index);
        }
        let result = self.result.as_mut().unwrap();
        let outline_glyphs = self.font.outline_glyphs();
        let Some(outline) = outline_glyphs.get(harfrust::GlyphId::new(glyph_id)) else {
            self.paths.insert(glyph_id, u32::MAX);
            result.missing_outlines += 1;
            return Ok(u32::MAX);
        };
        let output_used = result.byte_length();
        let remaining = self
            .output_budget
            .checked_sub(output_used + 4)
            .ok_or_else(ComputeError::memory)?;
        let scratch_bytes = outline.required_memory_size();
        if output_used.saturating_mul(2).saturating_add(scratch_bytes) > self.working_budget {
            return Err(ComputeError::memory());
        }
        let mut scratch = Vec::new();
        scratch
            .try_reserve_exact(scratch_bytes)
            .map_err(|_| ComputeError::memory())?;
        scratch.resize(scratch_bytes, 0);
        let index =
            u32::try_from(result.path_offsets.len() - 1).map_err(|_| ComputeError::memory())?;
        let mut pen = OutlinePen {
            maximum_commands: result.path_commands.len() + remaining / 49,
            commands: &mut result.path_commands,
            coordinates: &mut result.path_coordinates,
            failed: false,
        };
        outline
            .draw(
                &DrawOptions::default().with_ppem(Some(self.params.font_size_px)),
                DrawMemory::Buffer(&mut scratch),
                &mut pen,
            )
            .map_err(|error| {
                ComputeError::invalid(format!("Font outline could not be drawn: {error:?}"))
            })?;
        if pen.failed {
            return Err(ComputeError::memory());
        }
        let terminal =
            u32::try_from(result.path_commands.len()).map_err(|_| ComputeError::memory())?;
        append(&mut result.path_offsets, &[terminal])?;
        self.paths.insert(glyph_id, index);
        Ok(index)
    }
    pub fn take_result(&mut self) -> Result<DocumentShapingResult, ComputeError> {
        if self.cursor != self.params.segment_count {
            return Err(ComputeError::new(
                "COMPUTE_NOT_READY",
                "Shaping segments are incomplete",
            ));
        }
        self.result.take().ok_or_else(|| {
            ComputeError::new("COMPUTE_RESULT_CONSUMED", "Shaping result was consumed")
        })
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn script_itemization_keeps_marks_and_supplementary_utf16_boundaries() {
        let text: Vec<_> = "a\u{301}अ\u{1E900}".encode_utf16().collect();
        let parts = script_segments(&text, 0, text.len());
        assert_eq!(parts.len(), 3);
        assert_eq!((parts[0].0, parts[0].1), (0, 2));
        assert_eq!((parts[2].0, parts[2].1), (3, 5));
        assert!(
            !parts
                .iter()
                .any(|part| splits_pair(&text, part.0) || splits_pair(&text, part.1))
        );
    }
    #[test]
    fn path_sink_stops_at_its_real_byte_budget() {
        let mut commands = Vec::new();
        let mut coordinates = Vec::new();
        let mut pen = OutlinePen {
            commands: &mut commands,
            coordinates: &mut coordinates,
            maximum_commands: 1,
            failed: false,
        };
        pen.move_to(2.0, 3.0);
        pen.curve_to(0.0, 0.0, 1.0, 1.0, 2.0, 2.0);
        assert!(pen.failed);
        assert_eq!(commands, vec![0]);
        assert_eq!(coordinates, vec![2.0, -3.0, 0.0, 0.0, 0.0, 0.0]);
    }
}
