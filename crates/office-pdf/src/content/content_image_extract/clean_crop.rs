//! Scrub fully clipped pixels in a managed image and its soft mask, keeping
//! the original pixel grid so fractional crop edges stay at the same position.
use std::io::{Read, Write};

use flate2::Compression;
use flate2::bufread::ZlibDecoder;
use flate2::write::ZlibEncoder;
use lopdf::{Document, ObjectId, Stream};
use png::BitDepth;

use super::{decode_mask, filter, layout, stream_end};
use crate::content::content_images::{self, NativeImage};
use crate::document::page_tree::{BoundedFile, PdfError};

const INVALID: PdfError = PdfError::Invalid("Cannot verify cropped PDF image samples");

// Top-left coordinates in the oriented image -> top-left PDF sample grid.
// Apply the complements in sample coordinates, retaining fractional edges for
// redaction. The cleanup copy keeps any sample with a visible fraction.
pub(in crate::content) fn sample_clip(native: NativeImage, crop: [f64; 4]) -> [f64; 4] {
    let [l, t, r, b] = crop;
    let (w, h) = (f64::from(native.info.width), f64::from(native.info.height));
    let (l, t, r, b) = (l * w, t * h, r * w, b * h);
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

fn sample_box(native: NativeImage, crop: [f64; 4]) -> [usize; 4] {
    let [l, t, r, b] = sample_clip(native, crop);
    [l.floor() as usize, t.floor() as usize, r.ceil() as usize, b.ceil() as usize]
}

fn erase_row(row: &mut [u8], stride: usize, y: usize, coverage: &[bool]) {
    let width = row.len() / stride;
    let selected = &coverage[y * width..(y + 1) * width];
    for (pixel, &hit) in row.chunks_exact_mut(stride).zip(selected) {
        if hit { pixel.fill(0); }
    }
}

// A convex clip intersects each pixel row in at most one interval. Include
// both row edges and any vertices between them, preserving fractional pixels.
fn visible_columns(points: &[[f64; 2]], width: usize, height: usize, row: usize) -> (usize, usize) {
    let top = row as f64 / height as f64;
    let bottom = (row + 1) as f64 / height as f64;
    let mut left = 1_f64;
    let mut right = 0_f64;
    let mut include = |x: f64| {
        left = left.min(x);
        right = right.max(x);
    };
    for (index, &[x, y]) in points.iter().enumerate() {
        let [u, v] = points[(index + 1) % points.len()];
        if y.max(v) <= top || y.min(v) >= bottom {
            continue;
        }
        if y >= top && y <= bottom {
            include(x);
        }
        if v >= top && v <= bottom {
            include(u);
        }
        for edge in [top, bottom] {
            if edge > y.min(v) && edge < y.max(v) {
                include(x + (u - x) * ((edge - y) / (v - y)));
            }
        }
    }
    if right <= left {
        return (0, 0);
    }
    (
        (left * width as f64).floor() as usize,
        ((right * width as f64).ceil() as usize).min(width),
    )
}

enum Scrub<'a> {
    Rectangle([usize; 4]),
    Regions(&'a [Vec<[f64; 2]>]),
    Redaction(&'a [bool]),
}

fn rewrite_rows(
    document: &Document,
    stream: &Stream,
    orientation: Option<u8>,
    scrub: Scrub<'_>,
    remaining: &mut usize,
) -> Result<Stream, PdfError> {
    let layout = layout(document, stream)?;
    if stream.dict.iter().any(|(key, _)| {
        !matches!(
            key.as_slice(),
            b"Type"
                | b"Subtype"
                | b"Width"
                | b"Height"
                | b"BitsPerComponent"
                | b"ColorSpace"
                | b"OfficeViewerImage"
                | b"OfficeViewerOrientation"
                | b"Length"
                | b"Filter"
                | b"SMask"
        )
    }) {
        return Err(INVALID);
    }
    let width = layout.width as usize;
    let height = layout.height as usize;
    if let Scrub::Rectangle([left, top, right, bottom]) = &scrub
        && (left >= right || top >= bottom || *right > width || *bottom > height)
    {
        return Err(INVALID);
    }
    let stride = layout.components * layout.sample_bytes();
    let row_bytes = width.checked_mul(stride).ok_or(PdfError::Limit)?;
    let mut output = ZlibEncoder::new(BoundedFile::new(*remaining), Compression::fast());
    let mut emit = |y: usize, row: &mut [u8]| -> Result<(), PdfError> {
        if let Scrub::Redaction(coverage) = &scrub {
            erase_row(row, stride, y, coverage);
        } else if let Scrub::Regions(regions) = &scrub {
            scrub_regions(row, stride, height, y, regions);
        } else {
            let (left, right) = match &scrub {
                Scrub::Rectangle([l, t, r, b]) if (*t..*b).contains(&y) => (*l, *r),
                _ => (0, 0),
            };
            row[..left * stride].fill(0);
            row[right * stride..].fill(0);
        }
        output.write_all(row).map_err(|_| PdfError::Limit)
    };
    if !stream.dict.has(b"Filter") && orientation.is_none() {
        if row_bytes.checked_mul(height) != Some(stream.content.len()) { return Err(INVALID); }
        let mut row = vec![0; row_bytes];
        for (y, source) in stream.content.chunks_exact(row_bytes).enumerate() {
            row.copy_from_slice(source);
            emit(y, &mut row)?;
        }
    } else {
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
    }
    let bytes = output.finish().map_err(|_| PdfError::Limit)?.into_bytes()?;
    *remaining = remaining.checked_sub(bytes.len()).ok_or(PdfError::Limit)?;
    // Reconstruct from admitted scalar values. Do not retain indirect entries
    // or copy a source dictionary back into a permanent cleanup result.
    let mut dict = content_images::image_dictionary(layout.width, layout.height, layout.components,
        if layout.depth == BitDepth::Sixteen { 16 } else { 8 });
    if let Some(orientation) = orientation {
        dict.set("OfficeViewerImage", true);
        dict.set("OfficeViewerOrientation", orientation);
    }
    dict.set("Filter", "FlateDecode");
    Ok(Stream::new(dict, bytes))
}

fn scrub_regions(row: &mut [u8], stride: usize, height: usize, y: usize, regions: &[Vec<[f64; 2]>]) {
    let mut spans = [(0,0); 16];
    for (span, region) in spans.iter_mut().zip(regions) {
        *span = visible_columns(region, row.len()/stride, height, y);
    }
    let spans = &mut spans[..regions.len()];
    spans.sort_unstable();
    let mut end = 0;
    for &(left,right) in spans.iter() {
        if left > end {
            row[end * stride..left * stride].fill(0);
        }
        end = end.max(right);
    }
    row[end * stride..].fill(0);
}

/// Page XObjects use raw image axes. Never attach editable image metadata to them.
pub(crate) fn clean_native_crop(
    document: &Document,
    id: ObjectId,
    crop: &[Vec<[f64; 2]>],
    pixels: &mut usize,
    remaining: &mut usize,
) -> Result<(Stream, Option<(ObjectId, Stream)>), PdfError> {
    let stream = document.get_object(id)?.as_stream()?;
    let layout = layout(document, stream)?;
    *pixels -= content_images::pixel_count(layout.width, layout.height, *pixels)?;
    if !(1..=16).contains(&crop.len()) || crop.iter().any(|region| {
        !(3..=32).contains(&region.len()) || region.iter().flatten().any(|v| !(0.0..=1.0).contains(v))
    }) {
        return Err(INVALID);
    }
    let clean = |source: &Stream, remaining: &mut usize| {
        if source.dict.has(b"OfficeViewerImage") || source.dict.has(b"OfficeViewerOrientation") {
            return Err(INVALID);
        }
        rewrite_rows(document, source, None, Scrub::Regions(crop), remaining)
    };
    // Native masks may be unfiltered. rewrite_rows checks the exact raw
    // length or the full end of a Flate stream before releasing either image.
    let mask = if let Some(alpha) = super::validated_mask(document, stream, layout)? {
        let mask = stream.dict.get(b"SMask")?.as_reference()?;
        Some((mask, clean(alpha, remaining)?))
    } else { None };
    Ok((clean(stream, remaining)?, mask))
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
        Some((
            id,
            rewrite_rows(document, mask, None, Scrub::Rectangle(keep), remaining)?,
        ))
    } else {
        None
    };
    Ok((
        rewrite_rows(
            document,
            stream,
            Some(native.orientation),
            Scrub::Rectangle(keep),
            remaining,
        )?,
        mask,
    ))
}

/// Keep the original sample grid for subsequent crop/flip edits. A managed
/// image is drawn above the native page overlay, so the selected pixels must
/// also be transparent, including on an initially opaque source.
pub(in crate::content) fn redact_samples(
    document: &Document,
    native: NativeImage,
    coverage: &[bool],
    remaining: &mut usize,
) -> Result<(Stream, Stream), PdfError> {
    let stream = document.get_object(native.id)?.as_stream()?;
    let layout = layout(document, stream)?;
    let (width, height) = (layout.width as usize, layout.height as usize);
    if width.checked_mul(height) != Some(coverage.len()) || layout.components == 4
        || stream.dict.get(b"OfficeViewerOrientation")?.as_i64()? != i64::from(native.orientation)
    {
        return Err(INVALID);
    }
    let colour = rewrite_rows(
        document,
        stream,
        Some(native.orientation),
        Scrub::Redaction(coverage),
        remaining,
    )?;
    let alpha = if decode_mask(document, stream, layout)?.is_some() {
        let mask = stream.dict.get_deref(b"SMask", document)?.as_stream()?;
        rewrite_rows(document, mask, None, Scrub::Redaction(coverage), remaining)?
    } else {
        let stride = layout.sample_bytes();
        let mut output = ZlibEncoder::new(BoundedFile::new(*remaining), Compression::fast());
        let mut row = vec![255; width * stride];
        for y in 0..height {
            row.fill(255);
            erase_row(&mut row, stride, y, coverage);
            output.write_all(&row).map_err(|_| PdfError::Limit)?;
        }
        let bytes = output.finish().map_err(|_| PdfError::Limit)?.into_bytes()?;
        *remaining = remaining.checked_sub(bytes.len()).ok_or(PdfError::Limit)?;
        let mut dict = content_images::image_dictionary(layout.width, layout.height, 1, (stride * 8) as u8);
        dict.set("Filter", "FlateDecode");
        Stream::new(dict, bytes)
    };
    Ok((colour, alpha))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::content::content_images::PdfContentImageInfo;

    #[test]
    fn gaps_are_removed_from_color_and_alpha_even_in_reverse_order() {
        let regions = [
            vec![[0.75,0.],[1.,0.],[1.,1.],[0.75,1.]],
            vec![[0.,0.],[0.25,0.],[0.25,1.],[0.,1.]],
        ];
        for stride in [1,3,6] {
            let mut row = vec![17; 4*stride];
            super::scrub_regions(&mut row, stride, 1, 0, &regions);
            assert_eq!(row, [vec![17;stride],vec![0;2*stride],vec![17;stride]].concat(), "only the gap is hidden");
        }
    }

    #[test]
    fn convex_clips_keep_only_visible_columns_for_each_row() {
        let triangle = [[0., 0.], [1., 0.], [0., 1.]];
        for y in 0..4 {
            assert_eq!(
                visible_columns(&triangle, 4, 4, y),
                (0, 4 - y),
                "diagonal at row {y}"
            );
        }
        let strip = [[0.49, 0.25], [0.51, 0.25], [0.51, 0.5], [0.49, 0.5]];
        assert_eq!(
            visible_columns(&strip, 4, 4, 0),
            (0, 0),
            "touching a horizontal edge does not expose samples"
        );
        assert_eq!(
            visible_columns(&strip, 4, 4, 1),
            (1, 3),
            "preserve partial samples on both sides"
        );
        assert_eq!(
            visible_columns(&strip, 4, 4, 2),
            (0, 0),
            "clear rows below the strip"
        );
    }

    fn opaque(document: &mut Document, filter: &str, bits: u8, data: Vec<u8>) -> NativeImage {
        let mut dict = content_images::image_dictionary(2, 1, 1, bits);
        dict.set("OfficeViewerImage", true);
        dict.set("OfficeViewerOrientation", 1);
        dict.set("Filter", filter);
        NativeImage {
            id: document.add_object(Stream::new(dict, data)),
            info: PdfContentImageInfo { width: 2, height: 1 },
            orientation: 1,
        }
    }

    #[test]
    fn opaque_sixteen_bit_source_gets_a_matching_soft_mask() {
        let mut document = Document::with_version("1.5");
        let mut encoder = ZlibEncoder::new(Vec::new(), Compression::fast());
        encoder.write_all(&[1, 255, 17, 9]).unwrap();
        let native = opaque(&mut document, "FlateDecode", 16, encoder.finish().unwrap());
        let mut remaining = 4096;
        let (image, mask) = redact_samples(&document, native, &[false, true], &mut remaining).unwrap();
        assert_eq!(image.get_plain_content_with_limit(8).unwrap(), [1, 255, 0, 0]);
        assert_eq!(mask.get_plain_content_with_limit(8).unwrap(), [255, 255, 0, 0]);
        assert_eq!(mask.dict.get(b"BitsPerComponent").unwrap().as_i64().unwrap(), 16);
        assert_eq!(remaining, 4096 - image.content.len() - mask.content.len());
        assert!(redact_samples(&document, native, &[true], &mut remaining).is_err());
    }

    #[test]
    fn jpeg_redaction_preserves_the_other_decoded_sample_and_replaces_the_encoding() {
        use image::ExtendedColorType;
        use image::codecs::jpeg::JpegEncoder;

        let mut document = Document::with_version("1.5");
        let mut jpeg = Vec::new();
        JpegEncoder::new_with_quality(&mut jpeg, 95).encode(&[81, 170], 2, 1, ExtendedColorType::L8).unwrap();
        let original = content_images::jpeg_samples(&jpeg, 2, 1, 1, 1).unwrap();
        let native = opaque(&mut document, "DCTDecode", 8, jpeg);
        let mut remaining = 4096;
        let (image, mask) = redact_samples(&document, native, &[true, false], &mut remaining).unwrap();
        assert_eq!(filter(&document, &image).unwrap(), b"FlateDecode");
        assert_eq!(image.get_plain_content_with_limit(8).unwrap(), [0, original[1]]);
        assert_eq!(mask.get_plain_content_with_limit(8).unwrap(), [0, 255]);
    }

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
