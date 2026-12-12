//! Indexed image samples, ISO 32000-1 sections 8.6.6.3 and 8.9.5.
//! File semantics reference and licence are recorded in PDF-PORT-NOTICE.

use std::collections::BTreeSet;

use lopdf::{Dictionary, Document, Object, ObjectId, Stream, StringFormat, dictionary};
use pdf_oxide::redaction::RegionSet;

use super::{ImageBudget, MAX_PIXELS, UNSUPPORTED};
use crate::document::page_tree::PdfError;

/// Even a fully removed image may have a separately referenced colour table.
/// The document writer checks these object IDs again after pruning.
pub(crate) fn retire_palette(
    document: &Document,
    image: &Dictionary,
    retired: &mut BTreeSet<ObjectId>,
) -> Result<(), PdfError> {
    let Ok(space) = image.get(b"ColorSpace") else { return Ok(()) };
    let (space_id, Object::Array(items)) = document.dereference(space)? else { return Ok(()) };
    if !matches!(items.first(), Some(Object::Name(name)) if name == b"Indexed") {
        return Ok(());
    }
    let [_, _, _, lookup] = items.as_slice() else { return Err(UNSUPPORTED) };
    retired.extend(space_id);
    retired.extend(document.dereference(lookup)?.0);
    Ok(())
}

struct Palette {
    base: Vec<u8>,
    channels: usize,
    high: usize,
    colours: Vec<u8>,
}

impl Palette {
    fn read(document: &Document, dict: &Dictionary, budget: &mut ImageBudget) -> Result<Self, PdfError> {
        let space = dict.get_deref(b"ColorSpace", document)?.as_array()?;
        let [kind, base, high, table] = space.as_slice() else { return Err(UNSUPPORTED) };
        if kind.as_name()? != b"Indexed" { return Err(UNSUPPORTED); }
        let base = document.dereference(base)?.1.as_name()?;
        let channels = match base {
            b"DeviceGray" => 1,
            b"DeviceRGB" => 3,
            b"DeviceCMYK" => 4,
            _ => return Err(UNSUPPORTED),
        };
        let high = document.dereference(high)?.1.as_i64()?;
        if !(0..=255).contains(&high) { return Err(UNSUPPORTED); }
        let high = high as usize;
        let size = (high + 1) * channels;
        budget.bytes_left = budget.bytes_left.checked_sub(size).ok_or(PdfError::Limit)?;
        let colours = match document.dereference(table)?.1 {
            Object::String(bytes, _) if bytes.len() == size => bytes.clone(),
            Object::Stream(stream) if stream.dict.iter().all(|(key, _)| {
                matches!(key.as_slice(), b"Length" | b"Filter")
            }) => super::lossless_bytes(stream, size)?,
            _ => return Err(UNSUPPORTED),
        };
        Ok(Self { base: base.to_vec(), channels, high, colours })
    }

    fn scrub(mut self, retained: &[bool; 256]) -> Object {
        for (index, entry) in self.colours.chunks_exact_mut(self.channels).enumerate() {
            if !retained[index] {
                entry.fill(0);
                if self.channels == 4 { entry[3] = 255; }
            }
        }
        Object::Array(vec![
            Object::Name(b"Indexed".to_vec()),
            Object::Name(self.base),
            Object::Integer(self.high as i64),
            Object::String(self.colours, StringFormat::Hexadecimal),
        ])
    }
}

/// Indexed Decode defaults to the sample maximum, which can exceed hival.
/// Restrict custom maps to integer endpoints so all readers agree on ties.
fn decode_table(
    document: &Document,
    input: &Dictionary,
    output: &mut Dictionary,
    maximum: usize,
    high: usize,
) -> Result<[usize; 256], PdfError> {
    let (start, end) = if input.has(b"Decode") {
        let values = input.get_deref(b"Decode", document)?.as_array()?;
        let [first, last] = values.as_slice() else { return Err(UNSUPPORTED) };
        let endpoint = |item: &Object| -> Result<usize, PdfError> {
            let value = item.as_float()?;
            if !(0.0..=255.0).contains(&value) || value.fract() != 0.0 { return Err(UNSUPPORTED); }
            Ok(value as usize)
        };
        let pair = (endpoint(first)?, endpoint(last)?);
        output.set("Decode", vec![Object::Integer(pair.0 as i64), Object::Integer(pair.1 as i64)]);
        pair
    } else {
        (0, maximum)
    };
    let mut indices = [0; 256];
    for (raw, index) in indices.iter_mut().enumerate().take(maximum + 1) {
        let numerator = (maximum - raw) * start + raw * end;
        *index = ((numerator + maximum / 2) / maximum).min(high);
    }
    Ok(indices)
}

pub(super) fn rewrite(
    document: &Document,
    stream: &Stream,
    ctm: [f64; 6],
    regions: &RegionSet,
    budget: &mut ImageBudget,
) -> Result<Stream, PdfError> {
    super::validate_image_keys(document, stream, false)?;
    let input = &stream.dict;
    let bits = input.get_deref(b"BitsPerComponent", document)?.as_i64()?;
    if !matches!(bits, 1 | 2 | 4 | 8) { return Err(UNSUPPORTED); }
    let bits = bits as usize;
    let maximum = (1usize << bits) - 1;
    let width = super::dimension(document, stream, b"Width")?;
    let height = super::dimension(document, stream, b"Height")?;
    let pixels = width.checked_mul(height).ok_or(PdfError::Limit)?;
    if pixels > MAX_PIXELS { return Err(PdfError::Limit); }
    let stride = (width * bits).div_ceil(8);
    let size = stride * height;
    let coverage_size = pixels.div_ceil(8);
    budget.bytes_left = budget.bytes_left.checked_sub(size + coverage_size).ok_or(PdfError::Limit)?;
    budget.visits_left = budget.visits_left.checked_sub(pixels).ok_or(PdfError::Limit)?;
    let palette = Palette::read(document, input, budget)?;
    let mut output = dictionary! {
        "Type" => "XObject", "Subtype" => "Image", "Width" => width as i64,
        "Height" => height as i64, "BitsPerComponent" => bits as i64,
    };
    let indices = decode_table(document, input, &mut output, maximum, palette.high)?;
    if input.has(b"Interpolate") {
        output.set("Interpolate", input.get_deref(b"Interpolate", document)?.as_bool()?);
    }
    if input.has(b"Intent") {
        output.set("Intent", Object::Name(input.get_deref(b"Intent", document)?.as_name()?.to_vec()));
    }
    if let Ok(mask) = input.get(b"Mask") {
        match document.dereference(mask)?.1 {
            Object::Array(values) => {
                let [low, high] = values.as_slice() else { return Err(UNSUPPORTED) };
                let (low, high) = (low.as_i64()?, high.as_i64()?);
                if low < 0 || high < low || high > maximum as i64 { return Err(UNSUPPORTED); }
                output.set("Mask", vec![Object::Integer(low), Object::Integer(high)]);
            }
            Object::Stream(_) => {} // rewrite_image installs the replacement stencil.
            _ => return Err(UNSUPPORTED),
        }
    }
    let mut bytes = super::predictor::decode(stream, width, height, 1, bits, budget)?;
    let mut covered = vec![0u8; coverage_size];
    super::erase_pixels(width, height, ctm, regions, budget, |x, y| {
        let offset = y * width + x;
        covered[offset / 8] |= 1 << (offset % 8);
    })?;
    let mut retained = [false; 256];
    for (y, row) in bytes.chunks_exact_mut(stride).enumerate() {
        for x in 0..width {
            let offset = y * width + x;
            let byte = &mut row[x * bits / 8];
            let shift = 8 - bits - (x * bits % 8);
            if covered[offset / 8] & (1 << (offset % 8)) != 0 {
                *byte &= !((maximum as u8) << shift);
            } else {
                let raw = usize::from(*byte >> shift) & maximum;
                retained[indices[raw]] = true;
            }
        }
        let padding = stride * 8 - width * bits;
        row[stride - 1] &= u8::MAX << padding;
    }
    output.set("ColorSpace", palette.scrub(&retained));
    let mut result = Stream::new(output, bytes);
    result.compress()?;
    Ok(result)
}
