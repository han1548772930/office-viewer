//! Decode authored image assets outside the PDF control DTO. The page layer
//! keeps one native Image XObject per asset and uses an independent clip.
use std::collections::BTreeMap;
use std::io::{Cursor, Write};

use flate2::Compression;
use flate2::write::ZlibEncoder;
use jpeg_decoder::{CodingProcess, Decoder as JpegDecoder, PixelFormat};
use lopdf::{Dictionary, Document, Object, ObjectId, Stream, dictionary};
use png::{BitDepth, ColorType, DecodingError, Limits, Transformations};
use serde::{Deserialize, Serialize};

use crate::document::page_tree::PdfError;

const MAX_INPUT_BYTES: usize = 16 * 1024 * 1024;
const MAX_PIXELS: usize = 8_000_000;
const MAX_TASK_PIXELS: usize = 24_000_000;
const MAX_SIDE: u32 = 16_384;
const MAX_ASSETS: usize = 512;
const MAX_ID_BYTES: usize = 256;

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub enum PdfContentImageFormat {
    Jpeg,
    Png,
}

/// Image bytes occupy offset..offset+length in a separate, packed buffer.
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfContentImageAssetSpec {
    pub id: String,
    pub format: PdfContentImageFormat,
    pub offset: usize,
    pub length: usize,
}

/// Preserve provenance without embedding the original URL, UUID or a second copy of the image.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "UPPERCASE")]
#[non_exhaustive]
pub enum PdfImageSourceType {
    Url,
    Base64,
    Uuid,
}

impl PdfImageSourceType {
    pub(crate) fn pdf_name(self) -> &'static str {
        match self {
            Self::Url => "URL",
            Self::Base64 => "BASE64",
            Self::Uuid => "UUID",
        }
    }

    pub(crate) fn from_pdf_name(name: &[u8]) -> Option<Self> {
        match name {
            b"URL" => Some(Self::Url),
            b"BASE64" => Some(Self::Base64),
            b"UUID" => Some(Self::Uuid),
            _ => None,
        }
    }
}

/// Crop boundaries in the oriented image's normalized top-left coordinates.
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfContentImageSpec {
    pub asset_id: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub image_source_type: Option<PdfImageSourceType>,
    pub crop: [f64; 4],
    #[serde(default)]
    pub width: Option<u32>,
    #[serde(default)]
    pub height: Option<u32>,
    /// Nonstroking alpha for the placed image. An omitted value is opaque.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub opacity: Option<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub visual_signature: Option<PdfVisualSignatureMethod>,
}

/// How the visible, non-certificate signature image was authored.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "lowercase")]
#[non_exhaustive]
pub enum PdfVisualSignatureMethod {
    Drawn,
    Typed,
    Image,
}

impl PdfVisualSignatureMethod {
    pub(crate) fn pdf_name(self) -> &'static str {
        match self {
            Self::Drawn => "Drawn",
            Self::Typed => "Typed",
            Self::Image => "Image",
        }
    }

    pub(crate) fn from_pdf_name(name: &[u8]) -> Option<Self> {
        match name {
            b"Drawn" => Some(Self::Drawn),
            b"Typed" => Some(Self::Typed),
            b"Image" => Some(Self::Image),
            _ => None,
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct PdfContentImageInfo {
    pub width: u32,
    pub height: u32,
}

pub(crate) fn validate_spec(spec: &PdfContentImageSpec) -> Result<(), PdfError> {
    let [left, top, right, bottom] = spec.crop;
    if !valid_id(&spec.asset_id)
        || !spec.crop.iter().all(|value| (0.0..=1.0).contains(value))
        || right - left < 0.000_001
        || bottom - top < 0.000_001
        || spec.opacity.is_some_and(|alpha| !(0.0..=1.0).contains(&alpha))
        || spec
            .width
            .is_some_and(|side| !(1..=MAX_SIDE).contains(&side))
        || spec
            .height
            .is_some_and(|side| !(1..=MAX_SIDE).contains(&side))
    {
        return Err(PdfError::Invalid(
            "Invalid PDF content image reference or crop",
        ));
    }
    Ok(())
}

fn valid_id(id: &str) -> bool {
    !id.trim().is_empty() && id.len() <= MAX_ID_BYTES && !id.chars().any(char::is_control)
}

pub(super) fn input_limit(working_bytes: usize) -> usize {
    MAX_INPUT_BYTES.min(working_bytes / 8)
}

pub(super) fn pixel_count(width: u32, height: u32, max: usize) -> Result<usize, PdfError> {
    if width == 0 || height == 0 {
        return Err(PdfError::Invalid("PDF image has empty dimensions"));
    }
    let pixels = (width as usize)
        .checked_mul(height as usize)
        .ok_or(PdfError::Limit)?;
    if width.max(height) > MAX_SIDE || pixels > max {
        return Err(PdfError::Limit);
    }
    Ok(pixels)
}

pub(super) fn asset_pixels(working_bytes: usize) -> usize {
    MAX_PIXELS.min(working_bytes / 48)
}

pub(crate) struct ImageAssets<'source> {
    entries: BTreeMap<&'source str, (PdfContentImageFormat, &'source [u8])>,
    pixels_left: usize,
    working_bytes: usize,
}

impl<'source> ImageAssets<'source> {
    pub(crate) fn new(
        specs: &'source [PdfContentImageAssetSpec],
        bytes: &'source [u8],
        working_bytes: usize,
    ) -> Result<Self, PdfError> {
        if specs.len() > MAX_ASSETS || bytes.len() > input_limit(working_bytes) {
            return Err(PdfError::Limit);
        }
        let mut entries = BTreeMap::new();
        let mut ranges = BTreeMap::new();
        for spec in specs {
            let end = spec
                .offset
                .checked_add(spec.length)
                .ok_or(PdfError::Limit)?;
            let range = bytes
                .get(spec.offset..end)
                .ok_or(PdfError::Invalid("Invalid PDF image asset interval"))?;
            if !valid_id(&spec.id)
                || spec.length == 0
                || entries
                    .insert(spec.id.as_str(), (spec.format, range))
                    .is_some()
                || ranges.insert(spec.offset, end).is_some()
            {
                return Err(PdfError::Invalid("Duplicate or empty PDF image asset"));
            }
        }
        let mut cursor = 0;
        for (start, end) in ranges {
            if start != cursor {
                return Err(PdfError::Invalid(
                    "PDF image asset ranges must pack each byte once",
                ));
            }
            cursor = end;
        }
        if cursor != bytes.len() {
            return Err(PdfError::Invalid(
                "PDF image bulk payload does not match its manifest",
            ));
        }
        Ok(Self {
            entries,
            pixels_left: MAX_TASK_PIXELS.min(working_bytes / 16),
            working_bytes,
        })
    }

    pub(crate) fn has(&self, id: &str) -> bool {
        self.entries.contains_key(id)
    }

    pub(crate) fn take_image(&mut self, id: &str) -> Result<EncodedImage, PdfError> {
        let (format, bytes) = self
            .entries
            .remove(id)
            .ok_or(PdfError::Invalid("Unknown PDF image asset"))?;
        let image = decode(format, bytes, self.working_bytes, self.pixels_left)?;
        self.pixels_left -= image.pixels();
        image.encode(bytes)
    }
}

fn tiff_orientation(bytes: &[u8]) -> u8 {
    let Some(header) = bytes.get(..8) else {
        return 1;
    };
    let little = match &header[..2] {
        b"II" => true,
        b"MM" => false,
        _ => return 1,
    };
    let read_short = |bytes: [u8; 2]| {
        if little {
            u16::from_le_bytes(bytes)
        } else {
            u16::from_be_bytes(bytes)
        }
    };
    let read_long = |bytes: [u8; 4]| {
        if little {
            u32::from_le_bytes(bytes)
        } else {
            u32::from_be_bytes(bytes)
        }
    };
    if read_short([header[2], header[3]]) != 42 {
        return 1;
    }
    let offset = read_long([header[4], header[5], header[6], header[7]]) as usize;
    let Some(table) = bytes.get(offset..) else {
        return 1;
    };
    let [a, b, tail @ ..] = table else {
        return 1;
    };
    let entries = usize::from(read_short([*a, *b])).min(1024);
    for entry in tail.as_chunks::<12>().0.iter().take(entries) {
        if read_short([entry[0], entry[1]]) == 0x0112
            && read_short([entry[2], entry[3]]) == 3
            && read_long([entry[4], entry[5], entry[6], entry[7]]) == 1
        {
            let value = read_short([entry[8], entry[9]]);
            return if (1..=8).contains(&value) {
                value as u8
            } else {
                1
            };
        }
    }
    1
}

fn info_for(width: u32, height: u32, orientation: u8) -> PdfContentImageInfo {
    if orientation >= 5 {
        PdfContentImageInfo {
            width: height,
            height: width,
        }
    } else {
        PdfContentImageInfo { width, height }
    }
}

struct DecodedImage {
    width: u32,
    height: u32,
    orientation: u8,
    components: usize,
    bits: u8,
    alpha: bool,
    dct: bool,
    pixels: Vec<u8>,
}

impl DecodedImage {
    fn pixels(&self) -> usize {
        self.width as usize * self.height as usize
    }

    fn encode(self, source: &[u8]) -> Result<EncodedImage, PdfError> {
        let mut main = image_dictionary(self.width, self.height, self.components, self.bits);
        main.set("OfficeViewerOrientation", self.orientation);
        main.set("OfficeViewerImage", true);
        let (content, mask, version) = if self.dct {
            main.set("Filter", "DCTDecode");
            (source.to_vec(), None, None)
        } else {
            main.set("Filter", "FlateDecode");
            let (content, alpha) =
                compress_pixels(&self.pixels, self.components, self.bits, self.alpha)?;
            let mask = alpha.map(|bytes| {
                let mut mask = image_dictionary(self.width, self.height, 1, self.bits);
                mask.set("Filter", "FlateDecode");
                Stream::new(mask, bytes)
            });
            let version = if self.bits == 16 {
                Some((1, 5))
            } else {
                mask.as_ref().map(|_| (1, 4))
            };
            (content, mask, version)
        };
        Ok(EncodedImage {
            main: Stream::new(main, content),
            mask,
            info: info_for(self.width, self.height, self.orientation),
            orientation: self.orientation,
            version,
        })
    }
}

pub(super) fn image_dictionary(width: u32, height: u32, components: usize, bits: u8) -> Dictionary {
    let color = match components {
        1 => "DeviceGray",
        4 => "DeviceCMYK",
        _ => "DeviceRGB",
    };
    dictionary! {
        "Type" => "XObject", "Subtype" => "Image", "Width" => width, "Height" => height,
        "ColorSpace" => color, "BitsPerComponent" => bits,
    }
}

fn jpeg(bytes: &[u8], max: usize) -> Result<DecodedImage, PdfError> {
    decode_jpeg(bytes, max, false)
}

pub(super) fn jpeg_samples(bytes: &[u8], width: u32, height: u32, channels: usize, orientation: u8) -> Result<Vec<u8>, PdfError> {
    let pixels = pixel_count(width, height, MAX_PIXELS)?;
    let decoded = decode_jpeg(bytes, pixels, true)?;
    if !decoded.dct || decoded.width != width || decoded.height != height || decoded.components != channels
        || decoded.orientation != orientation
    {
        return Err(PdfError::Invalid("Inconsistent PDF crop image dimensions or orientation"));
    }
    Ok(decoded.pixels)
}

fn decode_jpeg(bytes: &[u8], max: usize, keep_samples: bool) -> Result<DecodedImage, PdfError> {
    let invalid = || PdfError::Invalid("Invalid or unsupported JPEG image");
    let mut reader = JpegDecoder::new(Cursor::new(bytes));
    reader.set_max_decoding_buffer_size(max.saturating_mul(4));
    reader.read_info().map_err(|_| invalid())?;
    let info = reader.info().ok_or_else(invalid)?;
    let (width, height) = (u32::from(info.width), u32::from(info.height));
    let pixels = pixel_count(width, height, max)?;
    let mut decoded = reader.decode().map_err(|_| invalid())?;
    let (components, bits) = match info.pixel_format {
        PixelFormat::L8 => (1, 8),
        PixelFormat::L16 => (1, 16),
        PixelFormat::RGB24 => (3, 8),
        PixelFormat::CMYK32 => (4, 8),
    };
    if decoded.len() != pixels.saturating_mul(info.pixel_format.pixel_bytes()) {
        return Err(invalid());
    }
    let dct = bits == 8 && components < 4 && info.coding_process != CodingProcess::Lossless;
    if bits == 16 && cfg!(target_endian = "little") {
        for sample in decoded.as_chunks_mut::<2>().0 {
            sample.swap(0, 1);
        }
    }
    if dct && !keep_samples {
        decoded = Vec::new();
    }
    let orientation = reader.exif_data().map_or(1, tiff_orientation);
    Ok(DecodedImage {
        width,
        height,
        orientation,
        components,
        bits,
        alpha: false,
        dct,
        pixels: decoded,
    })
}

fn png_error(error: DecodingError) -> PdfError {
    if matches!(error, DecodingError::LimitsExceeded) {
        PdfError::Limit
    } else {
        PdfError::Invalid("Invalid or unsupported PNG image")
    }
}

fn png(bytes: &[u8], max: usize) -> Result<DecodedImage, PdfError> {
    let mut decoder = png::Decoder::new(Cursor::new(bytes));
    decoder.set_limits(Limits {
        bytes: (max.saturating_mul(12)).clamp(128 * 1024, 64 * 1024 * 1024),
    });
    decoder.set_transformations(Transformations::EXPAND);
    let header = decoder.read_header_info().map_err(png_error)?;
    let (width, height) = (header.width, header.height);
    let count = pixel_count(width, height, max)?;
    let mut reader = decoder.read_info().map_err(png_error)?;
    let buffer_size = reader.output_buffer_size().ok_or(PdfError::Limit)?;
    if buffer_size > count.saturating_mul(8) {
        return Err(PdfError::Limit);
    }
    let mut pixels = Vec::new();
    pixels
        .try_reserve_exact(buffer_size)
        .map_err(|_| PdfError::Limit)?;
    pixels.resize(buffer_size, 0);
    let frame = reader.next_frame(&mut pixels).map_err(png_error)?;
    if frame.width != width || frame.height != height {
        return Err(PdfError::Invalid(
            "PDF image requires a full-canvas PNG first frame",
        ));
    }
    let (components, alpha) = match frame.color_type {
        ColorType::Grayscale => (1, false),
        ColorType::GrayscaleAlpha => (1, true),
        ColorType::Rgb => (3, false),
        ColorType::Rgba => (3, true),
        ColorType::Indexed => return Err(PdfError::Invalid("PDF PNG palette expansion failed")),
    };
    let bits = match frame.bit_depth {
        BitDepth::Eight => 8,
        BitDepth::Sixteen => 16,
        _ => return Err(PdfError::Invalid("Unsupported PDF PNG bit depth")),
    };
    if frame.buffer_size() != count * (components + usize::from(alpha)) * (bits / 8) as usize {
        return Err(PdfError::Invalid("Invalid PDF PNG output layout"));
    }
    pixels.truncate(frame.buffer_size());
    reader.finish().map_err(png_error)?;
    let orientation = reader
        .info()
        .exif_metadata
        .as_deref()
        .map_or(1, tiff_orientation);
    Ok(DecodedImage {
        width,
        height,
        orientation,
        components,
        bits,
        alpha,
        dct: false,
        pixels,
    })
}

fn decode(
    format: PdfContentImageFormat,
    bytes: &[u8],
    working_bytes: usize,
    remaining_pixels: usize,
) -> Result<DecodedImage, PdfError> {
    if bytes.len() > input_limit(working_bytes) {
        return Err(PdfError::Limit);
    }
    let max = asset_pixels(working_bytes).min(remaining_pixels);
    match format {
        PdfContentImageFormat::Jpeg => jpeg(bytes, max),
        PdfContentImageFormat::Png => png(bytes, max),
    }
}

/// Validate the complete encoded image and return its oriented dimensions.
pub fn inspect_content_image(
    format: PdfContentImageFormat,
    bytes: &[u8],
    working_bytes: usize,
) -> Result<PdfContentImageInfo, PdfError> {
    let image = decode(format, bytes, working_bytes, MAX_PIXELS)?;
    Ok(info_for(image.width, image.height, image.orientation))
}

fn compress_pixels(
    pixels: &[u8],
    components: usize,
    bits: u8,
    alpha: bool,
) -> Result<(Vec<u8>, Option<Vec<u8>>), PdfError> {
    let mut main = ZlibEncoder::new(Vec::new(), Compression::fast());
    let compressed = |_: std::io::Error| PdfError::Invalid("Could not compress PDF image pixels");
    if !alpha {
        main.write_all(pixels).map_err(compressed)?;
        return Ok((main.finish().map_err(compressed)?, None));
    }
    let mut mask = ZlibEncoder::new(Vec::new(), Compression::fast());
    let sample = usize::from(bits / 8);
    let color_width = components * sample;
    let stride = color_width + sample;
    let mut color_bytes = Vec::with_capacity(4_096 * color_width);
    let mut alpha_bytes = Vec::with_capacity(4_096 * sample);
    let mut opaque = true;
    for block in pixels.chunks(4_096 * stride) {
        color_bytes.clear();
        alpha_bytes.clear();
        for pixel in block.chunks_exact(stride) {
            let (color, alpha) = pixel.split_at(color_width);
            opaque &= alpha.iter().all(|&byte| byte == u8::MAX);
            color_bytes.extend_from_slice(color);
            alpha_bytes.extend_from_slice(alpha);
        }
        main.write_all(&color_bytes).map_err(compressed)?;
        mask.write_all(&alpha_bytes).map_err(compressed)?;
    }
    let color = main.finish().map_err(compressed)?;
    let mask = if opaque {
        None
    } else {
        Some(mask.finish().map_err(compressed)?)
    };
    Ok((color, mask))
}

pub(crate) struct EncodedImage {
    pub(crate) main: Stream,
    pub(crate) mask: Option<Stream>,
    pub(crate) info: PdfContentImageInfo,
    pub(crate) orientation: u8,
    pub(crate) version: Option<(u8, u8)>,
}

#[derive(Clone, Copy)]
pub(crate) struct NativeImage {
    pub(crate) id: ObjectId,
    pub(crate) info: PdfContentImageInfo,
    pub(crate) orientation: u8,
}

pub(super) fn validate_embedded_jpeg(
    bytes: &[u8],
    width: u32,
    height: u32,
    components: usize,
    orientation: u8,
    working_bytes: usize,
) -> Result<(), PdfError> {
    let decoded = decode(
        PdfContentImageFormat::Jpeg,
        bytes,
        working_bytes,
        MAX_PIXELS,
    )?;
    if !decoded.dct
        || decoded.width != width
        || decoded.height != height
        || decoded.components != components
        || decoded.orientation != orientation
    {
        return Err(PdfError::Invalid(
            "Authored PDF JPEG data differs from its image dictionary",
        ));
    }
    Ok(())
}

pub(crate) fn read_embedded(document: &Document, id: ObjectId) -> Result<NativeImage, PdfError> {
    let image = document.get_object(id)?.as_stream()?;
    let invalid = || PdfError::Invalid("Invalid authored PDF image resource");
    if image
        .dict
        .get_deref(b"Subtype", document)
        .and_then(Object::as_name)
        .ok()
        != Some(b"Image".as_slice())
        || image
            .dict
            .get_deref(b"OfficeViewerImage", document)
            .and_then(Object::as_bool)
            .ok()
            != Some(true)
    {
        return Err(invalid());
    }
    let extent =
        |key| u32::try_from(image.dict.get_deref(key, document)?.as_i64()?).map_err(|_| invalid());
    let (width, height) = (extent(b"Width")?, extent(b"Height")?);
    pixel_count(width, height, MAX_PIXELS)?;
    let orientation = image
        .dict
        .get_deref(b"OfficeViewerOrientation", document)
        .and_then(Object::as_i64)
        .ok()
        .and_then(|value| u8::try_from(value).ok())
        .filter(|value| (1..=8).contains(value))
        .unwrap_or(1);
    Ok(NativeImage {
        id,
        info: info_for(width, height, orientation),
        orientation,
    })
}

// Native PDF draws a unit image square. First orient that square like the
// source browser image, then map the complete image around the clipped crop.
pub(crate) fn draw_image(
    output: &mut String,
    spec: &PdfContentImageSpec,
    image: NativeImage,
    width: f64,
    height: f64,
) {
    use std::fmt::Write;

    let [left, top, right, bottom] = spec.crop;
    let (sx, sy) = (width / (right - left), height / (bottom - top));
    let (tx, ty) = (-left * sx, (bottom - 1.0) * sy);
    let [a, b, c, d, e, f] = match image.orientation {
        2 => [-1, 0, 0, 1, 1, 0],
        3 => [-1, 0, 0, -1, 1, 1],
        4 => [1, 0, 0, -1, 0, 1],
        5 => [0, -1, -1, 0, 1, 1],
        6 => [0, -1, 1, 0, 0, 1],
        7 => [0, 1, 1, 0, 0, 0],
        8 => [0, 1, -1, 0, 1, 0],
        _ => [1, 0, 0, 1, 0, 0],
    };
    writeln!(output, "q 0 0 {width:.9} {height:.9} re W n {sx:.9} 0 0 {sy:.9} {tx:.9} {ty:.9} cm {a} {b} {c} {d} {e} {f} cm /Image Do Q")
        .expect("writing a String cannot fail");
}

#[cfg(test)]
pub(crate) fn rgba_png_fixture() -> Vec<u8> {
    let mut bytes = Vec::new();
    let mut encoder = png::Encoder::new(&mut bytes, 2, 1);
    encoder.set_color(ColorType::Rgba);
    encoder.set_depth(BitDepth::Eight);
    let mut writer = encoder
        .write_header()
        .expect("encode the fixture PNG header");
    writer
        .write_image_data(&[255, 0, 0, 128, 13, 42, 24, 255])
        .expect("write two image pixels with different alpha");
    writer.finish().expect("finish the fixture PNG");
    bytes
}

#[cfg(test)]
mod tests {
    use lopdf::Object;

    use super::{
        ImageAssets, PdfContentImageAssetSpec, PdfContentImageFormat, inspect_content_image,
        rgba_png_fixture, tiff_orientation,
    };
    use crate::document::page_tree::PdfError;

    const WORKING_BYTES: usize = 16 * 1024 * 1024;
    const JPEG: &[u8] = include_bytes!("../../../office-writer/tests/fixtures/pdf-page.jpg");

    #[test]
    fn admitted_jpeg_keeps_its_dct_stream_and_png_preserves_rgb_and_alpha() {
        let png = rgba_png_fixture();
        let assets = [
            PdfContentImageAssetSpec {
                id: "photo".into(),
                format: PdfContentImageFormat::Jpeg,
                offset: 0,
                length: JPEG.len(),
            },
            PdfContentImageAssetSpec {
                id: "transparent".into(),
                format: PdfContentImageFormat::Png,
                offset: JPEG.len(),
                length: png.len(),
            },
        ];
        let bytes = [JPEG, png.as_slice()].concat();
        let mut decoded = ImageAssets::new(&assets, &bytes, WORKING_BYTES)
            .expect("validate packed image intervals");
        let png = decoded
            .take_image("transparent")
            .expect("decode and compress native PNG channels");
        assert_eq!((png.info.width, png.info.height), (2, 1));
        assert_eq!(
            png.main.get_plain_content().expect("inflate RGB samples"),
            [255, 0, 0, 13, 42, 24]
        );
        assert_eq!(
            png.mask
                .expect("a translucent PNG requires an SMask")
                .get_plain_content()
                .expect("inflate alpha samples"),
            [128, 255]
        );
        assert_eq!(png.version, Some((1, 4)));

        let jpeg = decoded
            .take_image("photo")
            .expect("validate the original JPEG scan");
        assert_eq!((jpeg.info.width, jpeg.info.height), (16, 24));
        assert_eq!(
            jpeg.main.dict.get(b"Filter").and_then(Object::as_name).ok(),
            Some(b"DCTDecode".as_slice())
        );
        assert_eq!(jpeg.main.content, JPEG);
        assert!(
            jpeg.mask.is_none(),
            "ordinary JPEG has no separate alpha channel"
        );
    }

    #[test]
    fn image_admission_rejects_invalid_bulk_and_obeys_memory_limits() {
        let png = rgba_png_fixture();
        let invalid = [PdfContentImageAssetSpec {
            id: "gap".into(),
            format: PdfContentImageFormat::Png,
            offset: 1,
            length: png.len() - 1,
        }];
        assert!(
            matches!(
                ImageAssets::new(&invalid, &png, WORKING_BYTES),
                Err(PdfError::Invalid(_))
            ),
            "the image manifest must describe the packed buffer exactly"
        );
        assert!(
            matches!(
                inspect_content_image(PdfContentImageFormat::Png, &png, 64),
                Err(PdfError::Limit)
            ),
            "encoded input is bounded before decoding"
        );
        assert!(
            matches!(
                inspect_content_image(PdfContentImageFormat::Jpeg, &png, WORKING_BYTES),
                Err(PdfError::Invalid(_))
            ),
            "the payload must match the explicit image format"
        );
        let data = b"II\x2a\x00\x08\x00\x00\x00\x01\x00\x12\x01\x03\x00\x01\x00\x00\x00\x06\x00\x00\x00\x00\x00\x00\x00";
        assert_eq!(
            tiff_orientation(data),
            6,
            "the encoded image keeps its camera orientation"
        );
    }
}
