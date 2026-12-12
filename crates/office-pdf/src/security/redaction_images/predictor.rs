//! ISO 32000-1 §7.4.4.4. See PDF-PORT-NOTICE for the Xpdf reference.

use flate2::{Decompress, FlushDecompress, Status};
use lopdf::{Object, Stream};

use super::{ImageBudget, UNSUPPORTED, lossless_bytes};
use crate::document::page_tree::PdfError;

fn decode_params(stream: &Stream) -> Option<&Object> {
    let value = match stream.dict.get(b"DecodeParms").ok()? {
        Object::Array(values) if values.len() == 1 => &values[0],
        value => value,
    };
    (!matches!(value, Object::Null)).then_some(value)
}

pub(super) fn validate_jpeg(stream: &Stream) -> Result<(), PdfError> {
    if decode_params(stream).is_some() { return Err(UNSUPPORTED); }
    Ok(())
}

fn parameters(
    stream: &Stream,
    width: usize,
    channels: usize,
    bits: usize,
) -> Result<i64, PdfError> {
    let Some(parameters) = decode_params(stream) else { return Ok(1) };
    let filters = stream.filters()?;
    if filters.len() != 1 || !matches!(filters[0], b"FlateDecode" | b"Fl") {
        return Err(UNSUPPORTED);
    }
    let parameters = parameters.as_dict()?;
    if parameters.iter().any(|(key, _)| {
        !matches!(
            key.as_slice(),
            b"Predictor" | b"Colors" | b"BitsPerComponent" | b"Columns"
        )
    }) {
        return Err(UNSUPPORTED);
    }
    let number = |key: &[u8], default| -> Result<i64, PdfError> {
        parameters
            .get(key)
            .map_or(Ok(default), |value| Ok(value.as_i64()?))
    };
    let predictor = number(b"Predictor", 1)?;
    if predictor != 1
        && (!matches!(predictor, 2 | 10..=15)
            || number(b"Colors", 1)? != channels as i64
            || number(b"Columns", 1)? != width as i64
            || number(b"BitsPerComponent", 8)? != bits as i64)
    {
        return Err(UNSUPPORTED);
    }
    Ok(predictor)
}

/// The caller has already charged the sample grid. Inflate in place with
/// one additional byte to detect excess output, then compact PNG row tags.
pub(super) fn decode(
    stream: &Stream,
    width: usize,
    height: usize,
    channels: usize,
    bits: usize,
    budget: &mut ImageBudget,
) -> Result<Vec<u8>, PdfError> {
    let predictor = parameters(stream, width, channels, bits)?;
    let stride = (width * channels * bits).div_ceil(8);
    let size = stride.checked_mul(height).ok_or(PdfError::Limit)?;
    if predictor == 1 {
        return lossless_bytes(stream, size);
    }
    let tags = if predictor == 2 { 0 } else { height };
    budget.bytes_left = budget.bytes_left.checked_sub(tags + 1).ok_or(PdfError::Limit)?;
    let mut data = vec![0; size + tags + 1];
    let mut decoder = Decompress::new(true);
    let status = decoder.decompress(&stream.content, &mut data, FlushDecompress::Finish)
        .map_err(|_| UNSUPPORTED)?;
    if status != Status::StreamEnd || decoder.total_in() != stream.content.len() as u64
        || decoder.total_out() != (size + tags) as u64
    {
        return Err(UNSUPPORTED);
    }
    if predictor == 2 {
        for row in data[..size].chunks_exact_mut(stride) {
            tiff_row(row, width, channels, bits);
        }
    } else {
        let step = (channels * bits).div_ceil(8);
        for y in 0..height {
            let start = y * stride;
            let tag = start + y;
            let filter = data[tag];
            data.copy_within(tag + 1..tag + 1 + stride, start);
            let (prefix, next) = data.split_at_mut(start);
            let above = &prefix[start.saturating_sub(stride)..];
            png_row(&mut next[..stride], above, step, filter)?;
        }
    }
    data.truncate(size);
    Ok(data)
}

fn tiff_row(row: &mut [u8], width: usize, channels: usize, bits: usize) {
    let mut previous = [0u16; 4];
    for i in 0..width * channels {
        let last = &mut previous[i % channels];
        match bits {
            16 => {
                let offset = 2 * i;
                let delta = u16::from_be_bytes([row[offset], row[offset + 1]]);
                *last = last.wrapping_add(delta);
                row[offset..offset + 2].copy_from_slice(&last.to_be_bytes());
            }
            8 => {
                row[i] = row[i].wrapping_add(*last as u8);
                *last = u16::from(row[i]);
            }
            _ => {
                let byte = &mut row[i * bits / 8];
                let shift = 8 - bits - (i * bits % 8);
                let mask = (1u8 << bits) - 1;
                *last = (*last + u16::from((*byte >> shift) & mask)) & u16::from(mask);
                *byte = (*byte & !(mask << shift)) | ((*last as u8) << shift);
            }
        }
    }
}

fn png_row(row: &mut [u8], above: &[u8], step: usize, filter: u8) -> Result<(), PdfError> {
    if filter == 0 { return Ok(()); }
    for i in 0..row.len() {
        let up = above.get(i).copied().unwrap_or(0);
        let left = if i >= step { row[i - step] } else { 0 };
        let prediction = match filter {
            1 => left,
            2 => up,
            3 => ((u16::from(up) + u16::from(left)) / 2) as u8,
            4 => {
                let corner = if i >= step { above.get(i - step).copied().unwrap_or(0) } else { 0 };
                paeth(left, up, corner)
            }
            _ => return Err(UNSUPPORTED),
        };
        row[i] = row[i].wrapping_add(prediction);
    }
    Ok(())
}

fn paeth(left: u8, up: u8, corner: u8) -> u8 {
    let estimate = i16::from(left) + i16::from(up) - i16::from(corner);
    let distance = |value: u8| (estimate - i16::from(value)).abs();
    if distance(left) <= distance(up) && distance(left) <= distance(corner) { left }
    else if distance(up) <= distance(corner) { up }
    else { corner }
}

#[cfg(test)]
mod tests {
    use std::io::Write;

    use flate2::Compression;
    use flate2::write::ZlibEncoder;
    use lopdf::{Document, Object, Stream, dictionary};
    use pdf_oxide::redaction::{RedactionRegion, RegionSet};

    use super::{ImageBudget, decode};
    use super::super::rewrite_image;

    fn predicted(predictor: i64, width: i64, channels: i64, bits: i64, rows: &[u8]) -> Stream {
        let mut encoder = ZlibEncoder::new(Vec::new(), Compression::fast());
        encoder.write_all(rows).unwrap();
        let params = dictionary! {
            "Predictor" => predictor, "Columns" => width, "Colors" => channels,
            "BitsPerComponent" => bits,
        };
        Stream::new(dictionary! {
            "Type" => "XObject", "Subtype" => "Image", "Width" => width, "Height" => 2,
            "BitsPerComponent" => bits, "Filter" => vec![Object::Name(b"FlateDecode".to_vec())],
            "DecodeParms" => vec![Object::Dictionary(params)],
        }, encoder.finish().unwrap())
    }

    #[test]
    fn tiff_resets_each_row_and_wraps_each_component_independently() {
        for (bits, row, expected) in [
            (1, vec![0b101_111_00], vec![0b101_010_00]),
            (2, vec![0b11_01_10_10, 0b11_01_0000], vec![0b11_01_10_01, 0b00_11_0000]),
            (4, vec![0xf1, 0x82, 0xf1], vec![0xf1, 0x81, 0x09]),
            (16, vec![0,255, 255,255, 1,7, 0,1, 0,2, 255,255],
                 vec![0,255, 255,255, 1,7, 1,0, 0,1, 1,6]),
        ] {
            let input = predicted(2, 2, 3, bits, &row.repeat(2));
            let decoded = decode(&input, 2, 2, 3, bits as usize, &mut ImageBudget::new(1024)).unwrap();
            assert_eq!(decoded, expected.repeat(2));
        }
    }

    #[test]
    fn png_filters_use_previous_reconstructed_bytes_and_ceil_pixel_stride() {
        let input = predicted(15, 3, 1, 8, &[
            0, 7, 8, 9, 1, 10, 10, 10, 2, 1, 1, 1, 3, 0, 0, 0, 4, 1, 1, 1,
        ]);
        let output = decode(&input, 3, 5, 1, 8, &mut ImageBudget::new(1024)).unwrap();
        assert_eq!(output, [7,8,9, 10,20,30, 11,21,31, 5,13,22, 6,14,23]);
        let input = predicted(11, 2, 3, 4, &[1, 0xf0, 0x12, 0x30]);
        assert_eq!(decode(&input, 2, 1, 3, 4, &mut ImageBudget::new(1024)).unwrap(), [0xf0, 0x12, 0x20]);
        let input = predicted(11, 2, 1, 16, &[1, 0, 255, 0, 1]);
        assert_eq!(decode(&input, 2, 1, 1, 16, &mut ImageBudget::new(1024)).unwrap(), [0, 255, 0, 0]);
    }

    #[test]
    fn refuse_invalid_predictor_rows_geometry_trailers_and_budget() {
        let invalid = |stream: &Stream| decode(stream, 2, 1, 1, 8, &mut ImageBudget::new(1024)).is_err();
        for row in [&[5, 1, 2][..], &[1, 2], &[0, 1, 2, 3]] {
            assert!(invalid(&predicted(15, 2, 1, 8, row)));
        }
        for (predictor, width, channels, bits) in [(15,3,1,8), (11,2,3,8), (10,2,1,4), (9,2,1,8)] {
            assert!(invalid(&predicted(predictor, width, channels, bits, &[0, 1, 2])));
        }
        let mut stream = predicted(15, 2, 1, 8, &[0, 1, 2]);
        assert!(decode(&stream, 2, 1, 1, 8, &mut ImageBudget::new(16)).is_err());
        stream.content.push(0);
        assert!(invalid(&stream));
        stream.content.truncate(stream.content.len() - 2);
        assert!(invalid(&stream));
    }

    #[test]
    fn predicted_palette_and_explicit_mask_are_scrubbed_together() {
        let mut document = Document::with_version("1.7");
        let mut mask = predicted(2, 3, 1, 1, &[0, 0b11000000]);
        mask.dict.set("ImageMask", true);
        let id = document.add_object(mask);
        let mut source = predicted(15, 3, 1, 2, &[0, 0x6c, 2, 0]);
        source.dict.set("ColorSpace", vec![Object::Name(b"Indexed".to_vec()), Object::Name(b"DeviceGray".to_vec()),
            Object::Integer(3), Object::string_literal(vec![11, 22, 33, 44])]);
        source.dict.set("Mask", id);
        let mut regions = RegionSet::new(0);
        regions.push(RedactionRegion::from_rect(12.0,12.0,18.0,18.0,None));
        let result = rewrite_image(&document, &source, [30.0,0.0,0.0,20.0,0.0,0.0],
            &regions, &mut ImageBudget::new(1_048_576)).unwrap();
        let (original, mask) = result.mask.unwrap();
        assert_eq!(original, id);
        assert_eq!(result.image.get_plain_content_with_limit(8).unwrap(), [0x4c, 0x6c]);
        assert_eq!(mask.get_plain_content_with_limit(8).unwrap(), [0x40, 0x80]);
        assert!(!result.image.dict.has(b"DecodeParms") && !mask.dict.has(b"DecodeParms"));
    }
}
