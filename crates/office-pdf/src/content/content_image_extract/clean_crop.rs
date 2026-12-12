//! Scrub fully clipped pixels in a managed image and its soft mask, keeping
//! the original pixel grid so fractional crop edges stay at the same position.
use super::*;
use flate2::{Compression, write::ZlibEncoder};
use lopdf::ObjectId;

const INVALID: PdfError = PdfError::Invalid("Cannot verify cropped PDF image samples");

// Top-left coordinates in the oriented image -> top-left PDF sample grid.
// Use integer complements after rounding to avoid rounding a reflected edge twice.
fn sample_box(native: NativeImage, crop: [f64; 4]) -> [usize; 4] {
    let [l, t, r, b] = crop;
    let (w, h) = (native.info.width as usize, native.info.height as usize);
    let l = (l * w as f64).floor() as usize;
    let t = (t * h as f64).floor() as usize;
    let r = (r * w as f64).ceil() as usize;
    let b = (b * h as f64).ceil() as usize;
    match native.orientation {
        2 => [w - r, t, w - l, b],
        3 => [w - r, h - b, w - l, h - t],
        4 => [l, h - b, r, h - t],
        5 => [t, l, b, r],
        6 => [t, w - r, b, w - l],
        7 => [h - b, w - r, h - t, w - l],
        8 => [h - b, l, h - t, r],
        _ => [l, t, r, b],
    }
}

fn rewrite_rows(
    document: &Document,
    stream: &Stream,
    orientation: Option<u8>,
    keep: [usize; 4],
    remaining: &mut usize,
) -> Result<Stream, PdfError> {
    let layout = layout(document, stream)?;
    if stream.dict.iter().any(|(key, _)| !matches!(key.as_slice(),
        b"Type" | b"Subtype" | b"Width" | b"Height" | b"BitsPerComponent" | b"ColorSpace"
        | b"OfficeViewerImage" | b"OfficeViewerOrientation" | b"Length" | b"Filter" | b"SMask")) {
        return Err(INVALID);
    }
    let [left, top, right, bottom] = keep;
    let width = layout.width as usize;
    let height = layout.height as usize;
    if left >= right || top >= bottom || right > width || bottom > height { return Err(INVALID); }
    let stride = layout.components * layout.sample_bytes();
    let row_bytes = width.checked_mul(stride).ok_or(PdfError::Limit)?;
    let mut output = ZlibEncoder::new(BoundedFile::new(*remaining), Compression::fast());
    let mut emit = |y: usize, row: &mut [u8]| -> Result<(), PdfError> {
        if y < top || y >= bottom {
            row.fill(0);
        } else {
            row[..left * stride].fill(0);
            row[right * stride..].fill(0);
        }
        output.write_all(row).map_err(|_| PdfError::Limit)
    };
    match filter(document, stream)? {
        b"FlateDecode" => {
            let mut source = ZlibDecoder::new(stream.content.as_slice());
            let mut row = vec![0; row_bytes];
            for y in 0..height {
                source.read_exact(&mut row).map_err(|_| INVALID)?;
                emit(y, &mut row)?;
            }
            stream_end(&mut source)?;
        }
        b"DCTDecode" if layout.depth == BitDepth::Eight && !stream.dict.has(b"SMask") => {
            let mut pixels = content_images::jpeg_samples(&stream.content, layout.width, layout.height,
                layout.components, orientation.ok_or(INVALID)?)?;
            for (y, row) in pixels.chunks_exact_mut(row_bytes).enumerate() { emit(y, row)?; }
        }
        _ => return Err(INVALID),
    }
    let bytes = output.finish().map_err(|_| PdfError::Limit)?.into_bytes()?;
    *remaining = remaining.checked_sub(bytes.len()).ok_or(PdfError::Limit)?;
    let mut dict = stream.dict.clone();
    dict.remove(b"SMask");
    dict.set("Filter", "FlateDecode");
    Ok(Stream::new(dict, bytes))
}

pub(in crate::content) fn clean_crop(
    document: &Document,
    native: NativeImage,
    crop: [f64; 4],
    pixels: &mut usize,
    remaining: &mut usize,
) -> Result<(Stream, Option<(ObjectId, Stream)>), PdfError> {
    let stream = document.get_object(native.id)?.as_stream()?;
    let layout = layout(document, stream)?;
    let count = content_images::pixel_count(layout.width, layout.height, *pixels)?;
    *pixels -= count;
    if stream.dict.get(b"OfficeViewerOrientation")?.as_i64()? != i64::from(native.orientation) {
        return Err(INVALID);
    }
    let keep = sample_box(native, crop);
    let mask = if decode_mask(document, stream, layout)?.is_some() {
        let id = stream.dict.get(b"SMask")?.as_reference()?;
        let mask = document.get_object(id)?.as_stream()?;
        Some((id, rewrite_rows(document, mask, None, keep, remaining)?))
    } else { None };
    Ok((rewrite_rows(document, stream, Some(native.orientation), keep, remaining)?, mask))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::content::content_images::PdfContentImageInfo;

    #[test]
    fn all_orientations_keep_the_partially_visible_corner_pixel() {
        let expected = [[0,0,1,1], [3,0,4,1], [3,2,4,3], [0,2,1,3],
            [0,0,1,1], [0,3,1,4], [2,3,3,4], [2,0,3,1]];
        for (i, bounds) in expected.into_iter().enumerate() {
            let image = NativeImage { id: (1,0), orientation: (i + 1) as u8, info: PdfContentImageInfo { width: 4, height: 3 } };
            assert_eq!(sample_box(image, [0.1, 0.05, 0.25, 0.3]), bounds);
        }
    }
}
