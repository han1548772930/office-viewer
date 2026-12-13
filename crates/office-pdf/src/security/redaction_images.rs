//! Bounded image-sample removal for native PDF redaction.
//!
//! Data algorithm reference: ONLYOFFICE x2t 17bd0351,
//! core/PdfFile/SrcWriter/RedactOutputDev.cpp, ApplyRedactToRGBA/ApplyRedactToGray.
//! Copyright (c) Ascensio System SIA 2010-2023, AGPL-3.0 with the source notices;
//! see third_party/onlyoffice-canvas/{LICENSE,PDF-PORT-NOTICE}.
//! This adaptation uses inverse affine coordinates and pixel-area intersection,
//! bounded decoders, and fresh native streams instead of C++ renderer state.

mod colour_space;

#[cfg(test)]
pub(super) fn lab_test_profile() -> Vec<u8> {
    colour_space::lab_test_profile()
}

mod fax;
mod filters;
mod indexed;
mod lzw;
mod predictor;

pub(crate) use indexed::retire_palette;

use std::io::Cursor;

use jpeg_decoder::{Decoder as JpegDecoder, PixelFormat};
use lopdf::{Dictionary, Document, Object, ObjectId, Stream, dictionary};
use pdf_oxide::redaction::{DEFAULT_EDGE_PADDING, RegionSet};

use crate::document::page_tree::PdfError;

const MAX_SIDE: usize = 16_384;
const MAX_PIXELS: usize = 8_000_000;
const MAX_PIXEL_VISITS: usize = 64_000_000;
const UNSUPPORTED: PdfError = PdfError::Invalid("Unsupported PDF redaction image encoding");

/// Shared across target pages; decoding and polygon scans consume separate budgets.
pub(crate) struct ImageBudget {
    bytes_left: usize,
    visits_left: usize,
}

impl ImageBudget {
    pub(crate) fn new(working_bytes: usize) -> Self {
        Self {
            bytes_left: (MAX_PIXELS * 4).min(working_bytes / 16),
            visits_left: MAX_PIXEL_VISITS,
        }
    }
}

/// A single bounded coverage map drives both planes of a managed image.
/// Use the actual page transform and the editable placement so rounding on
/// save cannot leave an edge sample recoverable through a later edit.
impl ImageBudget {
    pub(crate) fn coverage(
        &mut self,
        width: usize,
        height: usize,
        transforms: &[[f64; 6]],
        clip: [f64; 4],
        regions: &RegionSet,
    ) -> Result<Option<Vec<bool>>, PdfError> {
        let count = width.checked_mul(height).ok_or(PdfError::Limit)?;
        if width == 0 || height == 0 || width > MAX_SIDE || height > MAX_SIDE || count > MAX_PIXELS {
            return Err(PdfError::Limit);
        }
        let [left, top, right, bottom] = clip;
        if !clip.iter().all(|v| v.is_finite()) || left < 0.0 || top < 0.0 || left >= right
            || top >= bottom || right > width as f64 || bottom > height as f64 || transforms.is_empty()
        {
            return Err(UNSUPPORTED);
        }
        self.bytes_left = self.bytes_left.checked_sub(count).ok_or(PdfError::Limit)?;
        let mut coverage = vec![false; count];
        let mut any = false;
        for &ctm in transforms {
            scan_pixels(width, height, ctm, regions, self, clip, |x, y| {
                coverage[y * width + x] = true;
                any = true;
            })?;
        }
        if !any { return Ok(None); }
        // At most 16-bit RGB plus a same-depth alpha plane.
        self.bytes_left = self.bytes_left.checked_sub(count * 8).ok_or(PdfError::Limit)?;
        Ok(Some(coverage))
    }
}

struct Samples {
    width: usize,
    height: usize,
    channels: usize,
    bits: usize,
    stride: usize,
    erased: [u16; 4],
    inverted: [bool; 4],
    ranges: colour_space::SampleRanges,
    dictionary: Dictionary,
    bytes: Vec<u8>,
}

#[derive(PartialEq)]
pub(crate) struct RedactedImage {
    pub(crate) image: Stream,
    pub(crate) mask: Option<(ObjectId, Stream)>,
}

impl RedactedImage {
    pub(crate) fn encoded_bytes(&self) -> usize {
        self.image
            .content
            .len()
            .saturating_add(self.mask.as_ref().map_or(0, |(_, mask)| mask.content.len()))
    }
}

fn dimension(document: &Document, stream: &Stream, key: &[u8]) -> Result<usize, PdfError> {
    let value = stream.dict.get_deref(key, document)?.as_i64()?;
    let value = usize::try_from(value).map_err(|_| UNSUPPORTED)?;
    if value == 0 || value > MAX_SIDE {
        return Err(PdfError::Limit);
    }
    Ok(value)
}

fn validate_image_keys(
    document: &Document,
    stream: &Stream,
    soft_mask: bool,
) -> Result<(), PdfError> {
    // Unknown dictionaries can carry alternate payloads; do not silently discard them.
    if stream.dict.iter().any(|(key, _)| {
        !(soft_mask && key.as_slice() == b"Matte") && !matches!(
            key.as_slice(),
            b"Type"
                | b"Subtype"
                | b"Width"
                | b"Height"
                | b"BitsPerComponent"
                | b"ColorSpace"
                | b"Length"
                | b"Filter"
                | b"DecodeParms"
                | b"Decode"
                | b"Interpolate"
                | b"Intent"
                | b"Name"
                | b"ImageMask"
                | b"SMask"
                | b"Mask"
        )
    }) || stream.dict.has(b"ImageMask") && stream.dict.get_deref(b"ImageMask", document)?.as_bool()?
    {
        return Err(UNSUPPORTED);
    }
    Ok(())
}

fn samples(
    document: &Document,
    stream: &Stream,
    budget: &mut ImageBudget,
    soft_mask: bool,
) -> Result<Samples, PdfError> {
    validate_image_keys(document, stream, soft_mask)?;
    let bits = stream.dict.get_deref(b"BitsPerComponent", document)?.as_i64()?;
    if !matches!(bits, 1 | 2 | 4 | 8 | 16) { return Err(UNSUPPORTED); }
    let bits = bits as usize;
    let maximum = ((1u32 << bits) - 1) as u16;
    let width = dimension(document, stream, b"Width")?;
    let height = dimension(document, stream, b"Height")?;
    let pixels = width.checked_mul(height).ok_or(PdfError::Limit)?;
    if pixels > MAX_PIXELS {
        return Err(PdfError::Limit);
    }
    let (color, channels, ranges) = colour_space::resolve(
        document, stream.dict.get(b"ColorSpace")?, budget,
    )?;
    let mut inverted = [false; 4];
    // ISO 32000-1 8.9.3. Each row starts at a byte boundary. Keep both
    // bytes of 16-bit components, including the unselected low-order byte.
    let stride = (width * channels * bits).div_ceil(8);
    let size = stride.checked_mul(height).ok_or(PdfError::Limit)?;
    budget.bytes_left = budget.bytes_left.checked_sub(size).ok_or(PdfError::Limit)?;
    let mut dictionary = dictionary! {
        "Type" => "XObject", "Subtype" => "Image", "Width" => width as i64,
        "Height" => height as i64, "BitsPerComponent" => bits as i64,
        "ColorSpace" => color,
    };
    if let Ok(mask) = stream.dict.get(b"Mask") {
        let (_, value) = document.dereference(mask)?;
        if let Object::Array(ranges) = value {
            // Colour keys apply to raw samples, before the Decode mapping.
            if ranges.len() != channels * 2 { return Err(UNSUPPORTED); }
            let mut keys = Vec::with_capacity(ranges.len());
            for pair in ranges.chunks_exact(2) {
                let lower = pair[0].as_i64()?;
                let upper = pair[1].as_i64()?;
                if !(0..=i64::from(maximum)).contains(&lower) || !(lower..=i64::from(maximum)).contains(&upper) { return Err(UNSUPPORTED); }
                keys.extend([Object::Integer(lower), Object::Integer(upper)]);
            }
            dictionary.set("Mask", keys);
        } else if !matches!(value, Object::Stream(_)) {
            return Err(UNSUPPORTED);
        }
    }
    if stream.dict.has(b"Decode") {
        let decode = stream.dict.get_deref(b"Decode", document)?;
        let values = decode.as_array()?;
        if values.len() != channels * 2 {
            return Err(UNSUPPORTED);
        }
        for (channel, pair) in values.chunks_exact(2).enumerate() {
            let [low, high] = ranges.0[channel];
            let start = document.dereference(&pair[0])?.1.as_float_f64()?;
            let end = document.dereference(&pair[1])?.1.as_float_f64()?;
            if start == high && end == low {
                inverted[channel] = true;
            } else if start != low || end != high {
                return Err(UNSUPPORTED);
            }
        }
        dictionary.set("Decode", decode.clone());
    }
    if stream.dict.has(b"Interpolate") {
        let interpolate = stream.dict.get_deref(b"Interpolate", document)?;
        dictionary.set("Interpolate", interpolate.as_bool()?);
    }
    if stream.dict.has(b"Intent") {
        let intent = stream.dict.get_deref(b"Intent", document)?;
        dictionary.set("Intent", Object::Name(intent.as_name()?.to_vec()));
    }
    // PDF image samples are already in native row order; JPEG EXIF orientation
    // is intentionally ignored because the page CTM determines placement.
    let terminal = filters::terminal(document, stream, budget)?;
    let bytes = if matches!(terminal.name, b"DCTDecode" | b"DCT") {
        if terminal.params.is_some() { return Err(UNSUPPORTED); }
        if ranges.lab() || channels == 4 || bits != 8 { return Err(UNSUPPORTED); }
        let mut decoder = JpegDecoder::new(Cursor::new(terminal.bytes.as_ref()));
        decoder.set_max_decoding_buffer_size(size.saturating_mul(4));
        decoder.read_info().map_err(|_| UNSUPPORTED)?;
        let info = decoder.info().ok_or(UNSUPPORTED)?;
        if usize::from(info.width) != width
            || usize::from(info.height) != height
            || !matches!(
                (info.pixel_format, channels),
                (PixelFormat::L8, 1) | (PixelFormat::RGB24, 3)
            )
        {
            return Err(UNSUPPORTED);
        }
        decoder.decode().map_err(|_| UNSUPPORTED)?
    } else {
        predictor::decode_terminal(&terminal, width, height, channels, bits, budget)?
    };
    if bytes.len() != size {
        return Err(PdfError::Invalid(
            "PDF redaction image dimensions do not match its samples",
        ));
    }
    Ok(Samples {
        width,
        height,
        channels,
        stride,
        bits,
        erased: ranges.black(channels, inverted, maximum),
        ranges,
        inverted,
        dictionary,
        bytes,
    })
}

type Quad = [[f64; 2]; 4];

fn image_quad(
    ctm: [f64; 6],
    bounds: [f32; 4],
    width: usize,
    height: usize,
) -> Result<Quad, PdfError> {
    let [a, b, c, d, e, f] = ctm;
    let determinant = a * d - b * c;
    if !determinant.is_finite() || determinant.abs() < 1e-12 {
        return Err(PdfError::Invalid("Singular PDF redaction image transform"));
    }
    let [left, bottom, right, top] = bounds.map(f64::from);
    let padding = f64::from(DEFAULT_EDGE_PADDING);
    let points = [
        [left - padding, top + padding],
        [right + padding, top + padding],
        [right + padding, bottom - padding],
        [left - padding, bottom - padding],
    ];
    let quad = points.map(|[x, y]| {
        let x = x - e;
        let y = y - f;
        // Native image rows start at the top of the unit square.
        [
            (d * x - c * y) / determinant * width as f64,
            (1.0 - (-b * x + a * y) / determinant) * height as f64,
        ]
    });
    if quad.iter().flatten().any(|value| !value.is_finite()) {
        return Err(PdfError::Invalid("Invalid PDF redaction image transform"));
    }
    Ok(quad)
}

#[cfg(test)]
fn pixel_intersects(quad: &Quad, x: usize, y: usize) -> bool {
    let (x, y) = (x as f64, y as f64);
    intersects(quad, [x, y, x + 1.0, y + 1.0])
}

fn intersects(quad: &Quad, [left, top, right, bottom]: [f64; 4]) -> bool {
    let corners = [[left, top], [right, top], [right, bottom], [left, bottom]];
    // The candidate box already overlaps on X/Y. The quad's edge normals
    // complete the separating-axis test, including shear, reflection and rotation.
    for index in 0..4 {
        let [x0, y0] = quad[index];
        let [x1, y1] = quad[(index + 1) % 4];
        let normal = [y0 - y1, x1 - x0];
        let project = |[x, y]: [f64; 2]| x * normal[0] + y * normal[1];
        let low = quad
            .iter()
            .map(|point| project(*point))
            .fold(f64::INFINITY, f64::min);
        let high = quad
            .iter()
            .map(|point| project(*point))
            .fold(f64::NEG_INFINITY, f64::max);
        let pixel_low = corners
            .iter()
            .map(|point| project(*point))
            .fold(f64::INFINITY, f64::min);
        let pixel_high = corners
            .iter()
            .map(|point| project(*point))
            .fold(f64::NEG_INFINITY, f64::max);
        if high < pixel_low || pixel_high < low {
            return false;
        }
    }
    true
}

fn erase_pixels(
    width: usize,
    height: usize,
    ctm: [f64; 6],
    regions: &RegionSet,
    budget: &mut ImageBudget,
    erase: impl FnMut(usize, usize),
) -> Result<(), PdfError> {
    scan_pixels(width, height, ctm, regions, budget, [0.0, 0.0, width as f64, height as f64], erase)
}

fn scan_pixels(
    width: usize,
    height: usize,
    ctm: [f64; 6],
    regions: &RegionSet,
    budget: &mut ImageBudget,
    clip: [f64; 4],
    mut erase: impl FnMut(usize, usize),
) -> Result<(), PdfError> {
    for region in &regions.regions {
        let quad = image_quad(ctm, region.bbox, width, height)?;
        let [l, t, r, b] = clip;
        let left = quad.iter().map(|p| p[0]).fold(f64::INFINITY, f64::min).max(l);
        let top = quad.iter().map(|p| p[1]).fold(f64::INFINITY, f64::min).max(t);
        let right = quad.iter().map(|p| p[0]).fold(f64::NEG_INFINITY, f64::max).min(r);
        let bottom = quad.iter().map(|p| p[1]).fold(f64::NEG_INFINITY, f64::max).min(b);
        if right <= left || bottom <= top { continue; }
        let (left, top) = (left.floor() as usize, top.floor() as usize);
        let (right, bottom) = (right.ceil() as usize, bottom.ceil() as usize);
        let visits = (right - left)
            .checked_mul(bottom - top)
            .ok_or(PdfError::Limit)?;
        budget.visits_left = budget
            .visits_left
            .checked_sub(visits)
            .ok_or(PdfError::Limit)?;
        for y in top..bottom {
            for x in left..right {
                let visible = [(x as f64).max(l), (y as f64).max(t),
                    ((x + 1) as f64).min(r), ((y + 1) as f64).min(b)];
                if intersects(&quad, visible) {
                    erase(x, y);
                }
            }
        }
    }
    Ok(())
}

fn redact_image(
    document: &Document,
    stream: &Stream,
    ctm: [f64; 6],
    regions: &RegionSet,
    budget: &mut ImageBudget,
) -> Result<Stream, PdfError> {
    if let Object::Array(space) = stream.dict.get_deref(b"ColorSpace", document)?
        && matches!(space.first(), Some(Object::Name(name)) if name == b"Indexed")
    {
        return indexed::rewrite(document, stream, ctm, regions, budget);
    }
    let image = samples(document, stream, budget, false)?;
    erase_samples(image, ctm, regions, budget)
}

fn erase_samples(mut image: Samples, ctm: [f64; 6], regions: &RegionSet, budget: &mut ImageBudget) -> Result<Stream, PdfError> {
    let used = image.width * image.channels * image.bits % 8;
    if used != 0 {
        for row in image.bytes.chunks_exact_mut(image.stride) {
            row[image.stride - 1] &= u8::MAX << (8 - used);
        }
    }
    erase_pixels(image.width, image.height, ctm, regions, budget, |x, y| {
        let start = y * image.stride;
        for (channel, &value) in image.erased[..image.channels].iter().enumerate() {
            let bit = (x * image.channels + channel) * image.bits;
            let byte = start + bit / 8;
            match image.bits {
                16 => image.bytes[byte..byte + 2].copy_from_slice(&value.to_be_bytes()),
                8 => image.bytes[byte] = value as u8,
                bits => {
                    let shift = 8 - bits - bit % 8;
                    let mask = ((1u8 << bits) - 1) << shift;
                    image.bytes[byte] = (image.bytes[byte] & !mask) | ((value as u8) << shift);
                }
            }
        }
    })?;
    let mut output = Stream::new(image.dictionary, image.bytes);
    output.compress()?;
    Ok(output)
}

/// ISO 32000-1, 8.9.6.2–3. Each row starts at a byte boundary, most
/// significant bit first. A decoded one leaves the underlying page untouched.
fn redact_stencil(
    document: &Document,
    stream: &Stream,
    ctm: [f64; 6],
    regions: &RegionSet,
    budget: &mut ImageBudget,
) -> Result<Stream, PdfError> {
    let dict = &stream.dict;
    if dict.iter().any(|(key, _)| !matches!(key.as_slice(),
        b"Type" | b"Subtype" | b"Width" | b"Height" | b"ImageMask" | b"BitsPerComponent"
        | b"Decode" | b"Length" | b"Filter" | b"DecodeParms" | b"Interpolate" | b"Name"))
        || dict.get_deref(b"Subtype", document)?.as_name()? != b"Image"
        || !dict.get_deref(b"ImageMask", document)?.as_bool()?
        || dict.has(b"BitsPerComponent") && dict.get_deref(b"BitsPerComponent", document)?.as_i64()? != 1
    {
        return Err(UNSUPPORTED);
    }
    let width = dimension(document, stream, b"Width")?;
    let height = dimension(document, stream, b"Height")?;
    let stride = width.div_ceil(8);
    let size = stride.checked_mul(height).ok_or(PdfError::Limit)?;
    if width.checked_mul(height).ok_or(PdfError::Limit)? > MAX_PIXELS { return Err(PdfError::Limit); }
    budget.bytes_left = budget.bytes_left.checked_sub(size).ok_or(PdfError::Limit)?;
    let mut output = dictionary! {
        "Type" => "XObject", "Subtype" => "Image", "ImageMask" => true,
        "Width" => width as i64, "Height" => height as i64, "BitsPerComponent" => 1,
    };
    let inverted = if dict.has(b"Decode") {
        let decode = dict.get_deref(b"Decode", document)?.as_array()?;
        let [start, end] = decode.as_slice() else { return Err(UNSUPPORTED) };
        let (start, end) = (start.as_float()?, end.as_float()?);
        if start == 1.0 && end == 0.0 {
            output.set("Decode", vec![Object::Integer(1), Object::Integer(0)]);
            true
        } else if start == 0.0 && end == 1.0 { false } else { return Err(UNSUPPORTED); }
    } else { false };
    if dict.has(b"Interpolate") { output.set("Interpolate", dict.get_deref(b"Interpolate", document)?.as_bool()?); }
    let mut bytes = predictor::decode(document, stream, width, height, 1, 1, budget)?;
    if width % 8 != 0 {
        for row in bytes.chunks_exact_mut(stride) { row[stride - 1] &= u8::MAX << (8 - width % 8); }
    }
    erase_pixels(width, height, ctm, regions, budget, |x, y| {
        let sample = &mut bytes[y * stride + x / 8];
        let bit = 0x80 >> (x % 8);
        if inverted { *sample &= !bit; } else { *sample |= bit; }
    })?;
    let mut result = Stream::new(output, bytes);
    result.compress()?;
    Ok(result)
}

/// Erase both colour and mask samples in their own pixel grids. The caller
/// binds fresh object IDs and proves all source resources unreachable on export.
pub(crate) fn rewrite_image(
    document: &Document,
    stream: &Stream,
    ctm: [f64; 6],
    regions: &RegionSet,
    budget: &mut ImageBudget,
) -> Result<RedactedImage, PdfError> {
    if stream.dict.has(b"ImageMask") && stream.dict.get_deref(b"ImageMask", document)?.as_bool()? {
        let image = redact_stencil(document, stream, ctm, regions, budget)?;
        return Ok(RedactedImage { image, mask: None });
    }
    let mask = if stream.dict.has(b"SMask") {
        if stream.dict.has(b"Mask") { return Err(UNSUPPORTED); }
        let id = stream.dict.get(b"SMask")?.as_reference()?;
        let mask = document.get_object(id)?.as_stream()?;
        if mask.dict.get_deref(b"Subtype", document)?.as_name()? != b"Image"
            || mask.dict.get_deref(b"ColorSpace", document)?.as_name()? != b"DeviceGray"
            || mask.dict.has(b"Mask")
            || mask.dict.has(b"SMask")
        {
            return Err(PdfError::Invalid("Unsupported PDF redaction soft mask"));
        }
        if !matches!(document.objects.get(&id), Some(Object::Stream(_))) { return Err(UNSUPPORTED); }
        let mut alpha = samples(document, mask, budget, true)?;
        if mask.dict.has(b"Matte") {
            // ISO 32000-1 tables 145–146. Preserve the original preblend
            // outside the erased pixels, avoiding lossy unpremultiplication.
            let mut colour = samples(document, stream, budget, false)?;
            let matte = mask.dict.get_deref(b"Matte", document)?.as_array()?;
            if alpha.width != colour.width || alpha.height != colour.height || matte.len() != colour.channels {
                return Err(PdfError::Invalid("Invalid PDF soft mask matte dimensions or components"));
            }
            let mut components = Vec::with_capacity(colour.channels);
            for (index, component) in matte.iter().enumerate() {
                let component = document.dereference(component)?.1;
                let value = component.as_float_f64()?;
                let [low, high] = colour.ranges.0[index];
                if !(low..=high).contains(&value) {
                    return Err(UNSUPPORTED);
                }
                colour.erased[index] = colour.ranges.sample(
                    index,
                    value,
                    colour.inverted[index],
                    ((1u32 << colour.bits) - 1) as u16,
                );
                components.push(component.clone());
            }
            alpha.dictionary.set("Matte", components);
            let mask = erase_samples(alpha, ctm, regions, budget)?;
            let image = erase_samples(colour, ctm, regions, budget)?;
            return Ok(RedactedImage { image, mask: Some((id, mask)) });
        }
        Some((id, erase_samples(alpha, ctm, regions, budget)?))
    } else if let Ok(reference) = stream.dict.get(b"Mask") {
        match document.dereference(reference)?.1 {
            Object::Array(_) => None, // validated and copied by samples()
            Object::Stream(stencil) => {
                let id = reference.as_reference()?;
                if !matches!(document.objects.get(&id), Some(Object::Stream(_))) { return Err(UNSUPPORTED); }
                Some((id, redact_stencil(document, stencil, ctm, regions, budget)?))
            }
            _ => return Err(UNSUPPORTED),
        }
    } else {
        None
    };
    let image = redact_image(document, stream, ctm, regions, budget)?;
    Ok(RedactedImage { image, mask })
}

#[cfg(test)]
mod tests {
    use image::ExtendedColorType;
    use image::codecs::jpeg::JpegEncoder;
    use lopdf::{Document, Object, Stream, dictionary};
    use pdf_oxide::redaction::{RedactionRegion, RegionSet};

    use super::{ImageBudget, image_quad, pixel_intersects, redact_image, rewrite_image};
    use crate::document::page_tree::PdfError;

    fn image(channels: usize) -> Stream {
        Stream::new(
            dictionary! {
                "Type" => "XObject", "Subtype" => "Image", "Width" => 4, "Height" => 4,
                "ColorSpace" => if channels == 1 { "DeviceGray" } else { "DeviceRGB" },
                "BitsPerComponent" => 8,
            },
            (1..=16)
                .flat_map(|value| std::iter::repeat_n(value, channels))
                .collect(),
        )
    }

    fn region(bounds: [f32; 4]) -> RegionSet {
        let mut regions = RegionSet::new(0);
        regions.push(RedactionRegion::from_rect(
            bounds[0], bounds[1], bounds[2], bounds[3], None,
        ));
        regions
    }

    #[test]
    fn icc_lab_scrubs_direct_and_indexed_samples_in_source_coordinates() {
        let mut document = Document::with_version("1.7");
        let range = [0, 100, -128, 127, -128, 127].map(Object::Integer).to_vec();
        let mut profile = Stream::new(
            dictionary! { "N" => 3, "Range" => range },
            super::colour_space::lab_test_profile(),
        );
        profile.compress().unwrap();
        let id = document.add_object(profile);
        let icc = Object::Array(vec![Object::Name(b"ICCBased".to_vec()), Object::Reference(id)]);
        let rewrite = |source: &Stream| {
            rewrite_image(
                &document,
                source,
                [40.0, 0.0, 0.0, 40.0, 0.0, 0.0],
                &region([12.0, 22.0, 18.0, 28.0]),
                &mut ImageBudget::new(1_048_576),
            )
            .unwrap()
            .image
        };
        let mut direct = image(3);
        direct.dict.set("ColorSpace", icc.clone());
        let reverse = [100, 0, -128, 127, 127, -128].map(Object::Integer).to_vec();
        direct.dict.set("Decode", reverse.clone());
        let replaced = rewrite(&direct);
        let mut expected = direct.content.clone();
        expected[15..18].copy_from_slice(&[255, 128, 127]);
        assert_eq!(replaced.get_plain_content_with_limit(64).unwrap(), expected);
        assert_eq!(replaced.dict.get(b"ColorSpace").unwrap(), &icc);
        assert_eq!(replaced.dict.get(b"Decode").unwrap().as_array().unwrap(), &reverse);

        let mut indexed = image(1);
        indexed.content.fill(1);
        indexed.content[5] = 0;
        let palette = Object::Array(vec![
            Object::Name(b"Indexed".to_vec()),
            icc.clone(),
            Object::Integer(1),
            Object::string_literal(vec![12, 33, 45, 51, 68, 77]),
        ]);
        indexed.dict.set("ColorSpace", palette);
        let replaced = rewrite(&indexed);
        let saved = replaced.dict.get(b"ColorSpace").unwrap().as_array().unwrap();
        assert_eq!(saved[1], icc);
        assert_eq!(saved[3].as_str().unwrap(), &[0, 128, 128, 51, 68, 77]);
        assert_eq!(replaced.get_plain_content_with_limit(32).unwrap(), indexed.content);
    }

    #[test]
    fn lab_samples_keep_native_ranges_and_preblended_matte() {
        let mut document = Document::with_version("1.7");
        let range = document.add_object(Object::Array([-20, 60, -90, 10].map(Object::Integer).to_vec()));
        let mut mask = image(1);
        let matte = [60, 20, -70].map(Object::Integer).to_vec();
        mask.dict.set("Matte", matte.clone());
        let alpha = document.add_object(mask);
        let mut source = image(3);
        let space = Object::Array(vec![
            Object::Name(b"Lab".to_vec()),
            Object::Dictionary(dictionary! {
                "WhitePoint" => vec![1.into(), 1.into(), 1.into()], "Range" => range,
            }),
        ]);
        source.dict.set("ColorSpace", space.clone());
        let rewrite = |source: &Stream| rewrite_image(
            &document, source, [40.0, 0.0, 0.0, 40.0, 0.0, 0.0],
            &region([12.0, 22.0, 18.0, 28.0]), &mut ImageBudget::new(1_048_576),
        );
        let mut expected = source.content.clone();
        for (phase, pixel) in [[0, 64, 230], [255, 191, 26], [102, 128, 204]].into_iter().enumerate() {
            if phase == 1 {
                source.dict.set("Decode", [100, 0, 60, -20, 10, -90].map(Object::Integer).to_vec());
            }
            if phase == 2 {
                source.dict.set("SMask", alpha);
            }
            let output = rewrite(&source).unwrap();
            expected[15..18].copy_from_slice(&pixel);
            assert_eq!(output.image.get_plain_content_with_limit(64).unwrap(), expected);
            assert_eq!(output.image.dict.get(b"ColorSpace").unwrap(), &space);
            if phase == 2 {
                let (id, mask) = output.mask.unwrap();
                assert_eq!(id, alpha);
                assert_eq!(mask.dict.get(b"Matte").unwrap().as_array().unwrap(), &matte);
                assert_eq!(mask.get_plain_content_with_limit(64).unwrap()[5], 0);
            }
        }
        source.dict.set("Decode", [0, 1, 0, 1, 0, 1].map(Object::Integer).to_vec());
        assert!(rewrite(&source).is_err());
    }

    #[test]
    fn partial_samples_keep_top_to_bottom_rows_through_rotation_and_reflection() {
        let document = Document::with_version("1.7");
        let regions = region([12.0, 22.0, 18.0, 28.0]);
        for (ctm, index) in [
            ([40.0, 0.0, 0.0, 40.0, 0.0, 0.0], 5),
            ([-40.0, 0.0, 0.0, 40.0, 40.0, 0.0], 6),
            ([0.0, 40.0, -40.0, 0.0, 40.0, 0.0], 6),
        ] {
            for channels in [1, 3] {
                let source = image(channels);
                let mut expected = source.content.clone();
                expected[index * channels..(index + 1) * channels].fill(0);
                let output = redact_image(
                    &document,
                    &source,
                    ctm,
                    &regions,
                    &mut ImageBudget::new(1_048_576),
                )
                .expect("redact a sample on the transformed image");
                assert_eq!(
                    output
                        .get_plain_content_with_limit(64)
                        .expect("decode rewritten samples"),
                    expected,
                    "only the intersected pixel should change, in native row order"
                );
                assert_ne!(
                    source.content, expected,
                    "source image remains unchanged for atomic failure"
                );
            }
        }
    }

    #[test]
    fn affine_polygon_excludes_bounding_box_corners_and_covers_partial_pixels() {
        let quad = [[1.0, 0.0], [2.0, 1.0], [1.0, 2.0], [0.0, 1.0]];
        assert!(
            pixel_intersects(&quad, 0, 0),
            "a partially covered pixel must be erased"
        );
        assert!(
            !pixel_intersects(&quad, 2, 2),
            "a diagonal bounding-box corner is not image coverage"
        );
        assert!(
            image_quad([0.0; 6], [1.0, 1.0, 2.0, 2.0], 4, 4).is_err(),
            "singular placement is unverifiable"
        );
    }

    #[test]
    fn managed_coverage_uses_the_visible_fraction_and_skips_rotated_corners() {
        let mut budget = ImageBudget::new(1_048_576);
        let matrix = [200.0, 0.0, 0.0, 100.0, 0.0, 0.0];
        let clip = [0.75, 0.0, 1.25, 1.0];
        let hidden = region([20.0, 10.0, 30.0, 20.0]);
        assert!(budget.coverage(2, 1, &[matrix], clip, &hidden).unwrap().is_none());
        let visible = region([70.0, 10.0, 80.0, 20.0]);
        assert_eq!(budget.coverage(2, 1, &[matrix], clip, &visible).unwrap(), Some(vec![true, false]));
        let mirrored = [-200.0, 0.0, 0.0, 100.0, 200.0, 0.0];
        assert_eq!(budget.coverage(2, 1, &[matrix, mirrored], clip, &visible).unwrap(), Some(vec![true, true]));
        let rotated = [100.0, 100.0, -100.0, 100.0, 100.0, 0.0];
        assert!(budget.coverage(2, 1, &[rotated], [0.0, 0.0, 2.0, 1.0], &hidden).unwrap().is_none());
        assert!(budget.coverage(2, 1, &[matrix], [0.0, 0.0, 3.0, 1.0], &visible).is_err());
    }

    #[test]
    fn flate_predictor_and_inverted_gray_decode_keep_surviving_samples() {
        let document = Document::with_version("1.7");
        let mut source = image(1);
        source.dict.set("Decode", vec![1.into(), 0.into()]);
        let mut expected = source.content.clone();
        expected[5] = 255;
        // TIFF horizontal differences for each four-byte row.
        for row in source.content.chunks_exact_mut(4) {
            for index in (1..4).rev() {
                row[index] = row[index].wrapping_sub(row[index - 1]);
            }
        }
        // Compress even tiny fixture data, for which Stream::compress may choose raw bytes.
        use std::io::Write;
        let mut encoder =
            flate2::write::ZlibEncoder::new(Vec::new(), flate2::Compression::default());
        encoder
            .write_all(&source.content)
            .expect("encode predictor fixture");
        source.set_content(encoder.finish().expect("finish predictor fixture"));
        source.dict.set("Filter", "FlateDecode");
        source.dict.set("DecodeParms", dictionary! { "Predictor" => 2, "Columns" => 4, "Colors" => 1, "BitsPerComponent" => 8 });
        let output = redact_image(
            &document,
            &source,
            [40.0, 0.0, 0.0, 40.0, 0.0, 0.0],
            &region([12.0, 22.0, 18.0, 28.0]),
            &mut ImageBudget::new(1_048_576),
        )
        .expect("redact predicted image samples");
        assert_eq!(
            output
                .get_plain_content_with_limit(64)
                .expect("new lossless samples"),
            expected,
            "predictor must decode before modifying the inverted gray pixel"
        );
        assert!(
            !output.dict.has(b"DecodeParms"),
            "the replacement must not retain the source predictor"
        );
    }

    #[test]
    fn jpeg_rewrite_emits_lossless_samples_and_removes_the_encoded_payload() {
        let document = Document::with_version("1.7");
        let mut source = image(3);
        for value in &mut source.content {
            *value *= 10;
        }
        let mut encoded = Vec::new();
        JpegEncoder::new_with_quality(&mut encoded, 90)
            .encode(&source.content, 4, 4, ExtendedColorType::Rgb8)
            .expect("encode the source JPEG fixture");
        source.set_content(encoded);
        source.dict.set("Filter", "DCTDecode");
        let output = redact_image(
            &document,
            &source,
            [40.0, 0.0, 0.0, 40.0, 0.0, 0.0],
            &region([12.0, 22.0, 18.0, 28.0]),
            &mut ImageBudget::new(1_048_576),
        )
        .expect("redact native JPEG samples");
        let samples = output
            .get_plain_content_with_limit(64)
            .expect("decode replacement");
        assert_eq!(
            &samples[15..18],
            &[0, 0, 0],
            "sensitive JPEG samples must be erased"
        );
        assert!(
            samples[0..3].iter().any(|value| *value != 0),
            "unselected JPEG pixels must survive"
        );
        assert!(
            !output.content.starts_with(&[0xff, 0xd8]),
            "fresh resource must not contain the original JPEG"
        );
    }

    #[test]
    fn rejects_unknown_alternates_dimensions_and_shared_task_budget_exhaustion() {
        let document = Document::with_version("1.7");
        let ctm = [40.0, 0.0, 0.0, 40.0, 0.0, 0.0];
        let regions = region([12.0, 22.0, 18.0, 28.0]);
        for (key, value) in [
            ("Metadata", Object::Null),
            ("Width", 5.into()),
            ("BitsPerComponent", 4.into()),
            ("DecodeParms", Object::Reference((99, 0))),
        ] {
            let mut source = image(3);
            source.dict.set(key, value);
            assert!(
                redact_image(
                    &document,
                    &source,
                    ctm,
                    &regions,
                    &mut ImageBudget::new(1_048_576)
                )
                .is_err(),
                "unverified image metadata or sample geometry must reject the operation"
            );
        }
        let mut budget = ImageBudget {
            bytes_left: 48,
            visits_left: 64,
        };
        redact_image(&document, &image(3), ctm, &regions, &mut budget)
            .expect("first image consumes the shared sample budget");
        assert!(
            matches!(
                redact_image(&document, &image(3), ctm, &regions, &mut budget),
                Err(PdfError::Limit)
            ),
            "next page cannot obtain another full image allowance"
        );
        let mut budget = ImageBudget {
            bytes_left: 48,
            visits_left: 0,
        };
        assert!(
            matches!(
                redact_image(&document, &image(3), ctm, &regions, &mut budget),
                Err(PdfError::Limit)
            ),
            "polygon scanning has an independent task budget"
        );
    }

    #[test]
    fn fax_stencil_keeps_polarity_and_only_erases_covered_bits() {
        let document = Document::with_version("1.7");
        let ctm = [100.0, 0.0, 0.0, 20.0, 0.0, 0.0];
        for inverted in [true, false] {
            // Two all-white Group 4 rows, each encoded with V(0).
            let mut stencil = Stream::new(dictionary! {
                "Type" => "XObject", "Subtype" => "Image", "Width" => 10, "Height" => 2,
                "ImageMask" => true, "Filter" => "CCITTFaxDecode",
                "DecodeParms" => dictionary! {
                    "K" => -1, "Columns" => 10, "Rows" => 2,
                    "EndOfBlock" => false, "BlackIs1" => !inverted,
                },
            }, vec![0xc0]);
            if inverted { stencil.dict.set("Decode", vec![Object::Integer(1), Object::Integer(0)]); }
            let output = rewrite_image(&document, &stencil, ctm, &region([82.0, 12.0, 88.0, 18.0]),
                &mut ImageBudget::new(1_048_576)).unwrap();
            let expected = if inverted { vec![255, 64, 255, 192] } else { vec![0, 128, 0, 0] };
            assert_eq!(output.image.get_plain_content_with_limit(8).unwrap(), expected);
            assert!(!output.image.dict.has(b"DecodeParms"));
        }
    }

    #[test]
    fn stencil_erasure_respects_decode_row_padding_and_bit_order() {
        let document = Document::with_version("1.7");
        let ctm = [100.0, 0.0, 0.0, 20.0, 0.0, 0.0];
        for inverted in [false, true] {
            let mut stencil = Stream::new(dictionary! {
                "Type" => "XObject", "Subtype" => "Image", "Width" => 10, "Height" => 2,
                "ImageMask" => true, "Interpolate" => false,
            }, if inverted { vec![255; 4] } else { vec![0, 63, 0, 63] });
            if inverted { stencil.dict.set("Decode", vec![Object::Integer(1), Object::Integer(0)]); }
            let output = rewrite_image(&document, &stencil, ctm, &region([82.0, 12.0, 88.0, 18.0]),
                &mut ImageBudget::new(1_048_576)).unwrap();
            let expected = if inverted { vec![255, 64, 255, 192] } else { vec![0, 128, 0, 0] };
            assert_eq!(output.image.get_plain_content_with_limit(8).unwrap(), expected);
            assert_eq!(output.image.dict.has(b"Decode"), inverted);
            assert!(output.mask.is_none());
            stencil.set_content(vec![0; 3]);
            assert!(rewrite_image(&document, &stencil, ctm, &region([82.0, 12.0, 88.0, 18.0]),
                &mut ImageBudget::new(1_048_576)).is_err());
        }
    }

    #[test]
    fn packed_palette_preserves_neighbours_and_scrubs_unused_colours() {
        let document = Document::with_version("1.7");
        let table = Object::String(vec![11, 22, 33, 44], lopdf::StringFormat::Hexadecimal);
        let mut source = Stream::new(dictionary! {
            "Type" => "XObject", "Subtype" => "Image", "Width" => 3, "Height" => 2,
            "ColorSpace" => vec![Object::Name(b"Indexed".to_vec()), Object::Name(b"DeviceGray".to_vec()),
                Object::Integer(3), table],
            "ImageMask" => false, "BitsPerComponent" => 2,
            "Decode" => vec![Object::Integer(3), Object::Integer(0)],
            "Mask" => vec![Object::Integer(1), Object::Integer(1)],
        }, vec![0b01_10_11_11, 0b11_01_01_11]);
        let redact = |source: &Stream| rewrite_image(&document, source,
            [30.0, 0.0, 0.0, 20.0, 0.0, 0.0], &region([12.0, 12.0, 18.0, 18.0]),
            &mut ImageBudget::new(1_048_576));
        let result = redact(&source).unwrap().image;
        assert_eq!(result.get_plain_content_with_limit(4).unwrap(), [0b01_00_11_00, 0b11_01_01_00]);
        let space = result.dict.get(b"ColorSpace").unwrap().as_array().unwrap();
        assert_eq!(space[3].as_str().unwrap(), &[11, 0, 33, 0]);
        assert_eq!(result.dict.get(b"Mask").unwrap(), source.dict.get(b"Mask").unwrap());
        source.dict.set("Mask", vec![Object::Integer(0), Object::Integer(4)]);
        assert!(redact(&source).is_err());
        source.dict.remove(b"Mask");
        source.set_content(vec![0; 3]);
        assert!(redact(&source).is_err());
    }

    #[test]
    fn colour_key_masks_preserve_valid_ranges_without_retaining_source_samples() {
        let document = Document::with_version("1.7");
        let mut source = image(3);
        let redact = |source: &Stream| rewrite_image(&document, source, [40.0, 0.0, 0.0, 40.0, 0.0, 0.0],
            &region([12.0, 22.0, 18.0, 28.0]), &mut ImageBudget::new(1_048_576));
        for limits in [vec![0, 0], vec![0, 1, 2, 1, 0, 0], vec![0, 1, 0, 255, 0, 256]] {
            source.dict.set("Mask", limits.into_iter().map(Object::Integer).collect::<Vec<_>>());
            assert!(redact(&source).is_err());
        }
        let ranges = [0, 10, 0, 20, 0, 30].map(Object::Integer).to_vec();
        source.dict.set("Mask", ranges.clone());
        let output = redact(&source).unwrap();
        assert_eq!(output.image.dict.get(b"Mask").unwrap().as_array().unwrap(), &ranges);
        assert_eq!(&output.image.get_plain_content_with_limit(64).unwrap()[15..18], &[0, 0, 0]);
    }

    #[test]
    fn packed_device_pixels_keep_neighbours_and_clear_row_padding() {
        let document = Document::with_version("1.7");
        let ctm = [30.0, 0.0, 0.0, 20.0, 0.0, 0.0];
        let selected = region([12.0, 12.0, 18.0, 18.0]);
        for (bits, row, changed, retained) in [
            (1, vec![0xff, 0xff], vec![0xe3, 0x80], vec![0xff, 0x80]),
            (2, vec![0xff, 0xff, 0xff], vec![0xfc, 0x0f, 0xc0], vec![0xff, 0xff, 0xc0]),
            (4, vec![0xab, 0xcd, 0xef, 0x12, 0x3f], vec![0xab, 0xc0, 0x00, 0x12, 0x30], vec![0xab, 0xcd, 0xef, 0x12, 0x30]),
        ] {
            let mut input = Stream::new(dictionary! {
                "Type" => "XObject", "Subtype" => "Image", "BitsPerComponent" => bits,
                "Width" => 3, "Height" => 2, "ColorSpace" => "DeviceRGB",
            }, row.repeat(2));
            let output = redact_image(&document, &input, ctm, &selected, &mut ImageBudget::new(1_048_576)).unwrap();
            assert_eq!(output.get_plain_content_with_limit(64).unwrap(), [changed, retained].concat());
            input.dict.set("Mask", [0, 1, 0, 1, 0, 1i64 << bits].map(Object::Integer).to_vec());
            assert!(redact_image(&document, &input, ctm, &selected, &mut ImageBudget::new(1_048_576)).is_err());
        }
    }

    #[test]
    fn sixteen_bit_matte_preserves_low_bytes_and_packed_inverted_soft_mask() {
        let mut doc = Document::with_version("1.7");
        let alpha = doc.add_object(Stream::new(dictionary! {
            "Type" => "XObject", "Subtype" => "Image", "BitsPerComponent" => 2,
            "Width" => 3, "Height" => 1, "ColorSpace" => "DeviceGray",
            "Decode" => vec![Object::Integer(1), Object::Integer(0)], "Matte" => vec![Object::Real(0.5)],
        }, vec![0b01_00_10_11]));
        let input = Stream::new(dictionary! {
            "Type" => "XObject", "Subtype" => "Image", "BitsPerComponent" => 16,
            "Width" => 3, "Height" => 1, "ColorSpace" => "DeviceGray", "SMask" => alpha,
        }, vec![0x19, 0xab, 0x73, 0xbc, 0x65, 0x5a]);
        let output = rewrite_image(&doc, &input, [30.0, 0.0, 0.0, 10.0, 0.0, 0.0],
            &region([12.0, 2.0, 18.0, 8.0]), &mut ImageBudget::new(1_048_576)).unwrap();
        assert_eq!(output.image.get_plain_content_with_limit(16).unwrap(), [0x19, 0xab, 0x80, 0x00, 0x65, 0x5a]);
        let (old, mask) = output.mask.unwrap();
        assert_eq!(old, alpha);
        assert_eq!(mask.get_plain_content_with_limit(16).unwrap(), [0b01_11_10_00]);
    }

    #[test]
    fn soft_mask_matte_uses_decoded_components_and_preserves_unselected_source_samples() {
        let mut document = Document::with_version("1.7");
        let mut mask = image(1);
        mask.dict.set("Matte", vec![Object::Real(0.25), Object::Integer(1), Object::Integer(0)]);
        mask.dict.set("Decode", vec![Object::Integer(1), Object::Integer(0)]);
        mask.set_content(vec![99; 16]);
        let id = document.add_object(mask);
        let mut source = image(3);
        source.dict.set("Decode", [1, 0, 0, 1, 0, 1].map(Object::Integer).to_vec());
        source.dict.set("SMask", id);
        source.set_content(vec![123; 48]);
        let redact = |document: &Document| rewrite_image(document, &source, [40.0, 0.0, 0.0, 40.0, 0.0, 0.0],
            &region([12.0, 22.0, 18.0, 28.0]), &mut ImageBudget::new(1_048_576));
        let output = redact(&document).unwrap();
        let (_, alpha) = output.mask.unwrap();
        let mut expected_alpha = vec![99; 16];
        expected_alpha[5] = 255;
        assert_eq!(alpha.get_plain_content_with_limit(16).unwrap(), expected_alpha);
        assert_eq!(alpha.dict.get(b"Matte").unwrap().as_array().unwrap().len(), 3);
        let mut expected_colour = vec![123; 48];
        expected_colour[15..18].copy_from_slice(&[191, 255, 0]);
        assert_eq!(output.image.get_plain_content_with_limit(64).unwrap(), expected_colour);
        let Object::Stream(mask) = document.get_object_mut(id).unwrap() else { unreachable!() };
        mask.dict.set("Matte", vec![Object::Integer(2), Object::Integer(0), Object::Integer(0)]);
        assert!(redact(&document).is_err());
    }

    #[test]
    fn soft_mask_uses_its_own_resolution_and_retires_both_encoded_sources() {
        let mut document = Document::with_version("1.7");
        let mut mask = image(1);
        mask.dict.set("Width", 2);
        mask.dict.set("Height", 2);
        mask.set_content(vec![32, 64, 128, 255]);
        let id = document.add_object(mask);
        let mut source = image(3);
        source.dict.set("SMask", id);
        let output = rewrite_image(
            &document,
            &source,
            [40.0, 0.0, 0.0, 40.0, 0.0, 0.0],
            &region([12.0, 22.0, 18.0, 28.0]),
            &mut ImageBudget::new(1_048_576),
        )
        .expect("rewrite the color and mask pixel grids");
        let (original_mask, rewritten_mask) =
            output.mask.expect("preserve a separate native soft mask");
        assert_eq!(
            original_mask, id,
            "caller must retire the original alpha payload"
        );
        assert_eq!(
            rewritten_mask
                .get_plain_content_with_limit(16)
                .expect("new alpha samples"),
            vec![0, 64, 128, 255],
            "only the alpha pixel intersecting the region changes"
        );
        assert!(
            !output.image.dict.has(b"SMask"),
            "original mask reference must not enter the replacement dictionary"
        );
        let colors = output
            .image
            .get_plain_content_with_limit(64)
            .expect("new color samples");
        assert_eq!(
            &colors[15..18],
            &[0, 0, 0],
            "alpha erasure alone cannot leave hidden original colors"
        );
        let Object::Stream(source_mask) = document.get_object_mut(id).expect("source mask") else {
            panic!("the soft-mask fixture must remain a stream");
        };
        source_mask
            .dict
            .set("Matte", vec![0.into(), 0.into(), 0.into()]);
        assert!(
            rewrite_image(
                &document,
                &source,
                [40.0, 0.0, 0.0, 40.0, 0.0, 0.0],
                &region([12.0, 22.0, 18.0, 28.0]),
                &mut ImageBudget::new(1_048_576)
            )
            .is_err(),
            "a matte requires matching parent and mask dimensions"
        );
    }
}
