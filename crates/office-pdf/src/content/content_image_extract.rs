//! Recover an authored image from the native XObject and its optional soft mask.

mod clean_crop;
pub(crate) use clean_crop::clean_native_crop;
pub(super) use clean_crop::{clean_crop, redact_samples, sample_clip};

use std::borrow::Cow;
use std::io::{Read, Write};

use flate2::bufread::ZlibDecoder;
use lopdf::{Document, Object, Stream};
use png::{BitDepth, ColorType, Info};

use crate::content::content_images::{self, NativeImage, PdfContentImageFormat};
use crate::document::page_tree::{BoundedFile, PdfError};

/// Encoded image data for copying and reinserting an authored native PDF object.
#[derive(Debug)]
#[non_exhaustive]
pub struct PdfContentImageData {
    pub format: PdfContentImageFormat,
    pub bytes: Vec<u8>,
}

#[derive(Clone, Copy)]
struct ImageLayout {
    width: u32,
    height: u32,
    depth: BitDepth,
    components: usize,
}

impl ImageLayout {
    fn sample_bytes(self) -> usize {
        if self.depth == BitDepth::Sixteen {
            2
        } else {
            1
        }
    }
}

fn layout(document: &Document, stream: &Stream) -> Result<ImageLayout, PdfError> {
    let invalid = || PdfError::Invalid("Unsupported authored PDF image resource");
    let name = |key| {
        stream
            .dict
            .get_deref(key, document)
            .and_then(Object::as_name)
    };
    if name(b"Subtype")? != b"Image"
        || stream.dict.has(b"DecodeParms")
        || stream.dict.has(b"Decode")
        || stream.dict.has(b"ImageMask")
        || stream.dict.has(b"Mask")
    {
        return Err(invalid());
    }
    let extent =
        |key| u32::try_from(stream.dict.get_deref(key, document)?.as_i64()?).map_err(|_| invalid());
    let depth = match extent(b"BitsPerComponent")? {
        8 => BitDepth::Eight,
        16 => BitDepth::Sixteen,
        _ => return Err(invalid()),
    };
    let components = match name(b"ColorSpace")? {
        b"DeviceGray" => 1,
        b"DeviceRGB" => 3,
        b"DeviceCMYK" if depth == BitDepth::Eight => 4,
        _ => return Err(invalid()),
    };
    Ok(ImageLayout {
        width: extent(b"Width")?,
        height: extent(b"Height")?,
        depth,
        components,
    })
}

fn filter<'stream>(
    document: &'stream Document,
    stream: &'stream Stream,
) -> Result<&'stream [u8], PdfError> {
    Ok(stream.dict.get_deref(b"Filter", document)?.as_name()?)
}

fn validated_mask<'source>(
    document: &'source Document,
    image: &'source Stream,
    image_layout: ImageLayout,
) -> Result<Option<&'source Stream>, PdfError> {
    if !image.dict.has(b"SMask") {
        return Ok(None);
    }
    let mask = image.dict.get_deref(b"SMask", document)?.as_stream()?;
    let dimensions = layout(document, mask)?;
    if dimensions.width != image_layout.width
        || dimensions.height != image_layout.height
        || dimensions.depth != image_layout.depth
        || dimensions.components != 1
        || mask.dict.has(b"SMask")
        || mask.dict.has(b"Matte")
    {
        return Err(PdfError::Invalid("Invalid authored PDF image soft mask"));
    }
    Ok(Some(mask))
}

fn decode_mask<'source>(
    document: &'source Document,
    image: &'source Stream,
    image_layout: ImageLayout,
) -> Result<Option<&'source [u8]>, PdfError> {
    let Some(mask) = validated_mask(document, image, image_layout)? else {
        return Ok(None);
    };
    if filter(document, mask)? != b"FlateDecode" {
        return Err(PdfError::Invalid("Invalid authored PDF image soft mask"));
    }
    Ok(Some(&mask.content))
}

fn stream_end(decoder: &mut ZlibDecoder<&[u8]>) -> Result<(), PdfError> {
    let invalid = || PdfError::Invalid("Invalid authored PDF image samples");
    if decoder.read(&mut [0]).map_err(|_| invalid())? != 0 || !decoder.get_ref().is_empty() {
        return Err(invalid());
    }
    Ok(())
}

fn exif_orientation(orientation: u8) -> [u8; 26] {
    // PNG eXIf uses the same TIFF orientation field as the original source.
    [
        b'I',
        b'I',
        42,
        0,
        8,
        0,
        0,
        0,
        1,
        0,
        0x12,
        1,
        3,
        0,
        1,
        0,
        0,
        0,
        orientation,
        0,
        0,
        0,
        0,
        0,
        0,
        0,
    ]
}

fn encode_png(
    output: &mut BoundedFile,
    source: &[u8],
    mask: Option<&[u8]>,
    layout: ImageLayout,
    orientation: u8,
) -> Result<(), PdfError> {
    let encode_error = |_| PdfError::Invalid("Could not encode an authored PDF image as PNG");
    let sample_error = |_| PdfError::Invalid("Invalid authored PDF image samples");
    let exif = exif_orientation(orientation);
    let mut info = Info::with_size(layout.width, layout.height);
    info.bit_depth = layout.depth;
    info.color_type = match (layout.components, mask.is_some()) {
        (1, false) => ColorType::Grayscale,
        (1, true) => ColorType::GrayscaleAlpha,
        (3 | 4, false) => ColorType::Rgb,
        (3, true) => ColorType::Rgba,
        _ => return Err(PdfError::Invalid("Unsupported authored PDF image samples")),
    };
    info.exif_metadata = (orientation != 1).then_some(Cow::Borrowed(&exif[..]));
    let encoder = png::Encoder::with_info(output, info).map_err(encode_error)?;
    let mut writer = encoder.write_header().map_err(encode_error)?;
    let mut rows = writer.stream_writer().map_err(encode_error)?;

    let width = layout.width as usize;
    let sample_bytes = layout.sample_bytes();
    let pixel_bytes = layout.components * sample_bytes;
    let mut colors = ZlibDecoder::new(source);
    let mut opacity = mask.map(ZlibDecoder::new);
    let mut color_row = vec![0; width * pixel_bytes];
    let mut mask_row = if opacity.is_some() {
        vec![0; width * sample_bytes]
    } else {
        Vec::new()
    };
    let mut packed = Vec::with_capacity(width * (pixel_bytes + sample_bytes));
    for _ in 0..layout.height {
        colors.read_exact(&mut color_row).map_err(sample_error)?;
        packed.clear();
        let row = if let Some(opacity) = &mut opacity {
            opacity.read_exact(&mut mask_row).map_err(sample_error)?;
            for (pixel, alpha) in color_row
                .chunks_exact(pixel_bytes)
                .zip(mask_row.chunks_exact(sample_bytes))
            {
                packed.extend_from_slice(pixel);
                packed.extend_from_slice(alpha);
            }
            packed.as_slice()
        } else if layout.components == 4 {
            for &[c, m, y, k] in color_row.as_chunks::<4>().0 {
                let light = 255 - u16::from(k);
                packed.extend(
                    [c, m, y].map(|channel| ((255 - u16::from(channel)) * light / 255) as u8),
                );
            }
            packed.as_slice()
        } else {
            color_row.as_slice()
        };
        rows.write_all(row).map_err(sample_error)?;
    }
    stream_end(&mut colors)?;
    if let Some(opacity) = &mut opacity {
        stream_end(opacity)?;
    }
    rows.finish().map_err(encode_error)?;
    writer.finish().map_err(encode_error)
}

pub(super) fn extract(
    document: &Document,
    native: NativeImage,
    working_bytes: usize,
    output_bytes: usize,
) -> Result<PdfContentImageData, PdfError> {
    let stream = document.get_object(native.id)?.as_stream()?;
    let layout = layout(document, stream)?;
    content_images::pixel_count(
        layout.width,
        layout.height,
        content_images::asset_pixels(working_bytes),
    )?;
    let limit = content_images::input_limit(working_bytes);
    let output_limit = output_bytes.min(limit);
    if stream.content.len() > limit || output_limit == 0 {
        return Err(PdfError::Limit);
    }
    match filter(document, stream)? {
        b"DCTDecode" if layout.depth == BitDepth::Eight && !stream.dict.has(b"SMask") => {
            if stream.content.len() > output_limit {
                return Err(PdfError::Limit);
            }
            content_images::validate_embedded_jpeg(
                &stream.content,
                layout.width,
                layout.height,
                layout.components,
                native.orientation,
                working_bytes,
            )?;
            Ok(PdfContentImageData {
                format: PdfContentImageFormat::Jpeg,
                bytes: stream.content.clone(),
            })
        }
        b"FlateDecode" => {
            let mask = decode_mask(document, stream, layout)?;
            if stream
                .content
                .len()
                .saturating_add(mask.map_or(0, <[u8]>::len))
                > limit
            {
                return Err(PdfError::Limit);
            }
            let mut output = BoundedFile::new(output_limit);
            let encoded = encode_png(
                &mut output,
                &stream.content,
                mask,
                layout,
                native.orientation,
            );
            let bytes = output.into_bytes()?;
            encoded?;
            Ok(PdfContentImageData {
                format: PdfContentImageFormat::Png,
                bytes,
            })
        }
        _ => Err(PdfError::Invalid("Unsupported authored PDF image filter")),
    }
}
