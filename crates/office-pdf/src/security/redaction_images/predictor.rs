//! ISO 32000-1 §7.4.4.4. See PDF-PORT-NOTICE for the Xpdf reference.

use flate2::{Decompress, FlushDecompress, Status};
use lopdf::{Document, Object, Stream};

use super::{ImageBudget, UNSUPPORTED, filters, lzw};
use crate::document::page_tree::PdfError;

struct Parameters {
    predictor: i64,
    lzw_early_change: Option<usize>,
}

fn parameters(
    name: &[u8],
    params: Option<&Object>,
    width: usize,
    channels: usize,
    bits: usize,
) -> Result<Parameters, PdfError> {
    let lzw = matches!(name, b"LZWDecode" | b"LZW");
    let Some(params) = params else {
        return Ok(Parameters {
            predictor: 1,
            lzw_early_change: lzw.then_some(1),
        });
    };
    if !lzw && !matches!(name, b"FlateDecode" | b"Fl") {
        return Err(UNSUPPORTED);
    }
    let parameters = params.as_dict()?;
    if parameters.iter().any(|(key, _)| {
        !matches!(
            key.as_slice(),
            b"Predictor" | b"Colors" | b"BitsPerComponent" | b"Columns"
        ) && !(lzw && key.as_slice() == b"EarlyChange")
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
    let lzw_early_change = if lzw {
        let early = number(b"EarlyChange", 1)?;
        if !matches!(early, 0 | 1) {
            return Err(UNSUPPORTED);
        }
        Some(early as usize)
    } else {
        None
    };
    Ok(Parameters {
        predictor,
        lzw_early_change,
    })
}

/// Charge capacity before growing unknown-length intermediate streams. The
/// final image grid is already charged separately by the image reader.
pub(super) fn reserve_chunk(
    output: &mut Vec<u8>,
    count: usize,
    budget: &mut ImageBudget,
) -> Result<(), PdfError> {
    budget.visits_left = budget
        .visits_left
        .checked_sub(count)
        .ok_or(PdfError::Limit)?;
    let needed = output.len().checked_add(count).ok_or(PdfError::Limit)?;
    let old = output.capacity();
    if needed > old {
        let extra = (needed - old).max(old.min(budget.bytes_left));
        if extra > budget.bytes_left {
            return Err(PdfError::Limit);
        }
        output
            .try_reserve_exact(old - output.len() + extra)
            .map_err(|_| PdfError::Limit)?;
        budget.bytes_left = budget
            .bytes_left
            .checked_sub(output.capacity() - old)
            .ok_or(PdfError::Limit)?;
    }
    Ok(())
}

fn inflate_wrapper(input: &[u8], budget: &mut ImageBudget) -> Result<Vec<u8>, PdfError> {
    budget.visits_left = budget
        .visits_left
        .checked_sub(input.len())
        .ok_or(PdfError::Limit)?;
    let mut decoder = Decompress::new(true);
    let mut chunk = [0; 8192];
    let mut output = Vec::new();
    loop {
        let offset = decoder.total_in() as usize;
        let status = decoder
            .decompress(&input[offset..], &mut chunk, FlushDecompress::None)
            .map_err(|_| UNSUPPORTED)?;
        let count = decoder.total_out() as usize - output.len();
        reserve_chunk(&mut output, count, budget)?;
        output.extend_from_slice(&chunk[..count]);
        if status == Status::StreamEnd {
            if decoder.total_in() != input.len() as u64 {
                return Err(UNSUPPORTED);
            }
            return Ok(output);
        }
        if count == 0 && decoder.total_in() == offset as u64 {
            return Err(UNSUPPORTED);
        }
    }
}

/// A wrapper predicts the next codec's bytes, not the image samples. Its row
/// width comes only from the matching DecodeParms entry.
pub(super) fn decode_wrapper(
    name: &[u8],
    params: Option<&Object>,
    input: &[u8],
    budget: &mut ImageBudget,
) -> Result<Vec<u8>, PdfError> {
    let fields = params.map(Object::as_dict).transpose()?;
    let dimension = |key: &[u8], default: usize| -> Result<usize, PdfError> {
        match fields.and_then(|dict| dict.get(key).ok()) {
            Some(value) => usize::try_from(value.as_i64()?).map_err(|_| UNSUPPORTED),
            None => Ok(default),
        }
    };
    let width = dimension(b"Columns", 1)?;
    let channels = dimension(b"Colors", 1)?;
    let bits = dimension(b"BitsPerComponent", 8)?;
    if width == 0
        || width > budget.bytes_left.saturating_mul(8)
        || !(1..=4).contains(&channels)
        || !matches!(bits, 1 | 2 | 4 | 8 | 16)
    {
        return Err(UNSUPPORTED);
    }
    let Parameters {
        predictor,
        lzw_early_change,
    } = parameters(name, params, width, channels, bits)?;
    let data = match lzw_early_change {
        Some(early) => lzw::decode_bounded(input, None, early, budget)?,
        None => inflate_wrapper(input, budget)?,
    };
    if predictor == 1 {
        return Ok(data);
    }
    let stride = width
        .checked_mul(channels * bits)
        .ok_or(PdfError::Limit)?
        .div_ceil(8);
    let row = stride + usize::from(predictor >= 10);
    if data.is_empty() || data.len() % row != 0 {
        return Err(UNSUPPORTED);
    }
    let height = data.len() / row;
    let visits = height
        .checked_mul(width * channels)
        .ok_or(PdfError::Limit)?;
    budget.visits_left = budget
        .visits_left
        .checked_sub(visits)
        .ok_or(PdfError::Limit)?;
    restore_rows(data, predictor, width, height, channels, bits)
}

/// The caller has charged the sample grid. Decode the compressed stream before
/// restoring differences, then compact any PNG row tags in the same buffer.
pub(super) fn decode(
    document: &Document,
    stream: &Stream,
    width: usize,
    height: usize,
    channels: usize,
    bits: usize,
    budget: &mut ImageBudget,
) -> Result<Vec<u8>, PdfError> {
    let terminal = filters::terminal(document, stream, budget)?;
    decode_terminal(&terminal, width, height, channels, bits, budget)
}

pub(super) fn decode_terminal(
    terminal: &filters::Terminal<'_>,
    width: usize,
    height: usize,
    channels: usize,
    bits: usize,
    budget: &mut ImageBudget,
) -> Result<Vec<u8>, PdfError> {
    let name = terminal.name;
    let params = terminal.params.as_ref();
    let input = terminal.bytes.as_ref();
    if matches!(name, b"CCITTFaxDecode" | b"CCF") {
        if channels != 1 || bits != 1 {
            return Err(UNSUPPORTED);
        }
        return super::fax::decode(input, params, width, height, budget);
    }
    let Parameters {
        predictor,
        lzw_early_change,
    } = parameters(name, params, width, channels, bits)?;
    let stride = (width * channels * bits).div_ceil(8);
    let size = stride.checked_mul(height).ok_or(PdfError::Limit)?;
    if predictor == 1 && lzw_early_change.is_none() && !matches!(name, b"FlateDecode" | b"Fl") {
        if name.is_empty() {
            return if input.len() == size {
                Ok(input.to_vec())
            } else {
                Err(UNSUPPORTED)
            };
        }
        return filters::decode_transport(name, input, Some(size), budget);
    }
    let tags = if predictor >= 10 { height } else { 0 };
    let expected = size.checked_add(tags).ok_or(PdfError::Limit)?;
    budget.bytes_left = budget.bytes_left.checked_sub(tags).ok_or(PdfError::Limit)?;
    let data = if let Some(early) = lzw_early_change {
        lzw::decode(input, expected, early, budget)?
    } else {
        budget.bytes_left = budget.bytes_left.checked_sub(1).ok_or(PdfError::Limit)?;
        let mut inflated = vec![0; expected.checked_add(1).ok_or(PdfError::Limit)?];
        let mut decoder = Decompress::new(true);
        let status = decoder
            .decompress(input, &mut inflated, FlushDecompress::Finish)
            .map_err(|_| UNSUPPORTED)?;
        if status != Status::StreamEnd
            || decoder.total_in() != input.len() as u64
            || decoder.total_out() != expected as u64
        {
            return Err(UNSUPPORTED);
        }
        inflated.truncate(expected);
        inflated
    };
    if predictor == 1 {
        return Ok(data);
    }
    restore_rows(data, predictor, width, height, channels, bits)
}

fn restore_rows(
    mut data: Vec<u8>,
    predictor: i64,
    width: usize,
    height: usize,
    channels: usize,
    bits: usize,
) -> Result<Vec<u8>, PdfError> {
    let stride = (width * channels * bits).div_ceil(8);
    let size = stride * height;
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
    if filter == 0 {
        return Ok(());
    }
    for i in 0..row.len() {
        let up = above.get(i).copied().unwrap_or(0);
        let left = if i >= step { row[i - step] } else { 0 };
        let prediction = match filter {
            1 => left,
            2 => up,
            3 => ((u16::from(up) + u16::from(left)) / 2) as u8,
            4 => {
                let corner = if i >= step {
                    above.get(i - step).copied().unwrap_or(0)
                } else {
                    0
                };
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
    if distance(left) <= distance(up) && distance(left) <= distance(corner) {
        left
    } else if distance(up) <= distance(corner) {
        up
    } else {
        corner
    }
}

#[cfg(test)]
mod tests {
    use std::io::Write;

    use flate2::Compression;
    use flate2::write::ZlibEncoder;
    use lopdf::{Document, Object, Stream, dictionary};
    use pdf_oxide::redaction::{RedactionRegion, RegionSet};

    use super::super::rewrite_image;
    use super::ImageBudget;

    fn decode(
        stream: &Stream,
        width: usize,
        height: usize,
        channels: usize,
        bits: usize,
        budget: &mut ImageBudget,
    ) -> Result<Vec<u8>, super::PdfError> {
        super::decode(
            &Document::with_version("1.7"),
            stream,
            width,
            height,
            channels,
            bits,
            budget,
        )
    }

    fn predicted(predictor: i64, width: i64, channels: i64, bits: i64, rows: &[u8]) -> Stream {
        let mut encoder = ZlibEncoder::new(Vec::new(), Compression::fast());
        encoder.write_all(rows).unwrap();
        let params = dictionary! {
            "Predictor" => predictor, "Columns" => width, "Colors" => channels,
            "BitsPerComponent" => bits,
        };
        Stream::new(
            dictionary! {
                "Type" => "XObject", "Subtype" => "Image", "Width" => width, "Height" => 2,
                "BitsPerComponent" => bits, "Filter" => vec![Object::Name(b"FlateDecode".to_vec())],
                "DecodeParms" => vec![Object::Dictionary(params)],
            },
            encoder.finish().unwrap(),
        )
    }

    #[test]
    fn tiff_resets_each_row_and_wraps_each_component_independently() {
        for (bits, row, expected) in [
            (1, vec![0b101_111_00], vec![0b101_010_00]),
            (
                2,
                vec![0b11_01_10_10, 0b11_01_0000],
                vec![0b11_01_10_01, 0b00_11_0000],
            ),
            (4, vec![0xf1, 0x82, 0xf1], vec![0xf1, 0x81, 0x09]),
            (
                16,
                vec![0, 255, 255, 255, 1, 7, 0, 1, 0, 2, 255, 255],
                vec![0, 255, 255, 255, 1, 7, 1, 0, 0, 1, 1, 6],
            ),
        ] {
            let input = predicted(2, 2, 3, bits, &row.repeat(2));
            let decoded =
                decode(&input, 2, 2, 3, bits as usize, &mut ImageBudget::new(1024)).unwrap();
            assert_eq!(decoded, expected.repeat(2));
        }
    }

    #[test]
    fn png_filters_use_previous_reconstructed_bytes_and_ceil_pixel_stride() {
        let input = predicted(
            15,
            3,
            1,
            8,
            &[
                0, 7, 8, 9, 1, 10, 10, 10, 2, 1, 1, 1, 3, 0, 0, 0, 4, 1, 1, 1,
            ],
        );
        let output = decode(&input, 3, 5, 1, 8, &mut ImageBudget::new(1024)).unwrap();
        assert_eq!(
            output,
            [7, 8, 9, 10, 20, 30, 11, 21, 31, 5, 13, 22, 6, 14, 23]
        );
        let input = predicted(11, 2, 3, 4, &[1, 0xf0, 0x12, 0x30]);
        assert_eq!(
            decode(&input, 2, 1, 3, 4, &mut ImageBudget::new(1024)).unwrap(),
            [0xf0, 0x12, 0x20]
        );
        let input = predicted(11, 2, 1, 16, &[1, 0, 255, 0, 1]);
        assert_eq!(
            decode(&input, 2, 1, 1, 16, &mut ImageBudget::new(1024)).unwrap(),
            [0, 255, 0, 0]
        );
    }

    #[test]
    fn refuse_invalid_predictor_rows_geometry_trailers_and_budget() {
        let invalid =
            |stream: &Stream| decode(stream, 2, 1, 1, 8, &mut ImageBudget::new(1024)).is_err();
        for row in [&[5, 1, 2][..], &[1, 2], &[0, 1, 2, 3]] {
            assert!(invalid(&predicted(15, 2, 1, 8, row)));
        }
        for (predictor, width, channels, bits) in
            [(15, 3, 1, 8), (11, 2, 3, 8), (10, 2, 1, 4), (9, 2, 1, 8)]
        {
            assert!(invalid(&predicted(
                predictor,
                width,
                channels,
                bits,
                &[0, 1, 2]
            )));
        }
        let mut stream = predicted(15, 2, 1, 8, &[0, 1, 2]);
        assert!(decode(&stream, 2, 1, 1, 8, &mut ImageBudget::new(16)).is_err());
        stream.content.push(0);
        assert!(invalid(&stream));
        stream.content.truncate(stream.content.len() - 2);
        assert!(invalid(&stream));
    }

    #[test]
    fn lzw_restores_samples_before_tiff_and_png_filters() {
        let sample = [0x80, 0x0b, 0x60, 0x50, 0x22, 0x0c, 0x0c, 0x85, 0x01];
        let mut stream = Stream::new(dictionary! { "Filter" => "LZWDecode" }, sample.to_vec());
        let mut budget = ImageBudget::new(1 << 20);
        assert_eq!(
            decode(&stream, 5, 2, 1, 8, &mut budget).unwrap(),
            b"-----A---B"
        );
        stream.dict.set(
            "DecodeParms",
            dictionary! {
                "Predictor" => 2, "EarlyChange" => 0, "Columns" => 5,
            },
        );
        assert_eq!(
            decode(&stream, 5, 2, 1, 8, &mut budget).unwrap(),
            [45, 90, 135, 180, 225, 65, 110, 155, 200, 10]
        );
        stream
            .dict
            .set("DecodeParms", dictionary! { "EarlyChange" => 2 });
        assert!(decode(&stream, 5, 2, 1, 8, &mut budget).is_err());
        stream.dict.set(
            "DecodeParms",
            dictionary! { "Predictor" => 15, "Columns" => 4 },
        );
        assert!(decode(&stream, 4, 2, 1, 8, &mut budget).is_err());
        // CLEAR, Sub, 1, 2, EOD (five 9-bit words).
        stream.set_content(vec![0x80, 0x00, 0x40, 0x20, 0x28, 0x08]);
        stream.dict.set(
            "DecodeParms",
            dictionary! { "Predictor" => 15, "Columns" => 2 },
        );
        assert_eq!(decode(&stream, 2, 1, 1, 8, &mut budget).unwrap(), [1, 3]);
    }

    #[test]
    fn palette_predictor_uses_lookup_dimensions_independent_of_image_samples() {
        let mut document = Document::with_version("1.7");
        let mut palette = predicted(2, 4, 1, 8, &[11, 11, 11, 11]);
        for key in [
            b"Type".as_slice(),
            b"Subtype",
            b"Width",
            b"Height",
            b"BitsPerComponent",
        ] {
            palette.dict.remove(key);
        }
        let id = document.add_object(palette);
        let mut source = predicted(15, 3, 1, 2, &[0, 0x6c, 0, 0x5c]);
        source.dict.set(
            "ColorSpace",
            vec![
                Object::Name(b"Indexed".to_vec()),
                Object::Name(b"DeviceGray".to_vec()),
                Object::Integer(3),
                Object::Reference(id),
            ],
        );
        let mut regions = RegionSet::new(0);
        regions.push(RedactionRegion::from_rect(12.0, 12.0, 18.0, 18.0, None));
        let result = rewrite_image(
            &document,
            &source,
            [30.0, 0.0, 0.0, 20.0, 0.0, 0.0],
            &regions,
            &mut ImageBudget::new(1_048_576),
        )
        .unwrap();
        assert_eq!(
            result.image.get_plain_content_with_limit(8).unwrap(),
            [0x4c, 0x5c]
        );
        let colors = result
            .image
            .dict
            .get(b"ColorSpace")
            .unwrap()
            .as_array()
            .unwrap();
        assert_eq!(colors[3].as_str().unwrap(), &[0, 22, 0, 44]);
    }

    fn wrap_hex(mut stream: Stream) -> Stream {
        let name = stream.dict.get(b"Filter").unwrap().as_array().unwrap()[0].clone();
        let params = stream.dict.get(b"DecodeParms").unwrap().as_array().unwrap()[0].clone();
        stream.dict.set(
            "Filter",
            vec![Object::Name(b"ASCIIHexDecode".to_vec()), name],
        );
        stream.dict.set("DecodeParms", vec![Object::Null, params]);
        let mut bytes = Vec::new();
        for byte in &stream.content {
            write!(bytes, "{byte:02X}").unwrap();
        }
        bytes.push(b'>');
        stream.set_content(bytes);
        stream
    }

    #[test]
    fn transport_parameters_follow_their_filter_and_share_the_image_budget() {
        let mut stream = wrap_hex(predicted(15, 2, 1, 8, &[1, 3, 4, 2, 1, 2]));
        let read = |source: &Stream| decode(source, 2, 2, 1, 8, &mut ImageBudget::new(1 << 20));
        assert_eq!(read(&stream).unwrap(), [3, 7, 4, 9]);
        assert!(decode(&stream, 2, 2, 1, 8, &mut ImageBudget::new(64)).is_err());
        let mut params = stream
            .dict
            .get(b"DecodeParms")
            .unwrap()
            .as_array()
            .unwrap()
            .clone();
        params.swap(0, 1);
        stream.dict.set("DecodeParms", params);
        assert!(read(&stream).is_err());
        stream.dict.set("DecodeParms", vec![Object::Null]);
        assert!(read(&stream).is_err());
        let stream = Stream::new(
            dictionary! {
                "Filter" => vec![Object::Name(b"ASCIIHexDecode".to_vec()), Object::Name(b"RunLengthDecode".to_vec()),
                    Object::Name(b"LZWDecode".to_vec())],
                "DecodeParms" => vec![Object::Null, Object::Null, Object::Dictionary(dictionary! {
                    "Predictor" => 15, "Columns" => 2,
                })],
            },
            b"0580004020280880>".to_vec(),
        );
        assert_eq!(
            decode(&stream, 2, 1, 1, 8, &mut ImageBudget::new(1 << 20)).unwrap(),
            [1, 3]
        );
    }

    fn wrap_flate(mut stream: Stream, predictor: i64) -> Stream {
        let mut rows = stream.content.clone();
        for index in (1..rows.len()).rev() {
            rows[index] = rows[index].wrapping_sub(rows[index - 1]);
        }
        if predictor >= 10 {
            rows.insert(0, 1);
        }
        let outer = predicted(predictor, stream.content.len() as i64, 1, 8, &rows);
        for key in ["Filter", "DecodeParms"] {
            let mut filters = outer
                .dict
                .get(key.as_bytes())
                .unwrap()
                .as_array()
                .unwrap()
                .clone();
            filters.extend_from_slice(stream.dict.get(key.as_bytes()).unwrap().as_array().unwrap());
            stream.dict.set(key, filters);
        }
        stream.set_content(outer.content);
        stream
    }

    #[test]
    fn nested_codecs_restore_each_grid_and_reject_truncated_or_extra_data() {
        let read = |source: &Stream| decode(source, 2, 2, 1, 8, &mut ImageBudget::new(1 << 20));
        let inner = predicted(15, 2, 1, 8, &[1, 3, 4, 2, 1, 2]);
        let mut stream = wrap_flate(wrap_flate(inner.clone(), 2), 15);
        assert_eq!(read(&stream).unwrap(), [3, 7, 4, 9]);
        assert!(decode(&stream, 2, 2, 1, 8, &mut ImageBudget::new(128)).is_err());
        stream.content.push(0);
        assert!(read(&stream).is_err());
        stream.content.truncate(stream.content.len() - 2);
        assert!(read(&stream).is_err());
        let mut truncated = inner;
        truncated.content.pop();
        assert!(read(&wrap_flate(truncated, 2)).is_err());
        let bytes = vec![17; 16384];
        let compressed = predicted(1, 1, 1, 8, &bytes);
        assert_eq!(
            super::decode_wrapper(
                b"Fl",
                None,
                &compressed.content,
                &mut ImageBudget::new(1 << 20)
            )
            .unwrap(),
            bytes
        );
        assert!(
            super::decode_wrapper(
                b"Fl",
                None,
                &compressed.content,
                &mut ImageBudget::new(1 << 17)
            )
            .is_err()
        );
    }

    #[test]
    fn lzw_wrapper_predicts_the_bytes_of_a_run_length_stream() {
        let words = [256u64, 1, 4, 2, 121, 257];
        let packed = words
            .into_iter()
            .fold(0u64, |bits, word| (bits << 9) | word)
            << 2;
        let mut stream = Stream::new(
            dictionary! {
                "Filter" => vec![Object::Name(b"LZWDecode".to_vec()), Object::Name(b"RunLengthDecode".to_vec())],
                "DecodeParms" => vec![Object::Dictionary(dictionary! {
                    "Predictor" => 2, "Columns" => 4, "EarlyChange" => 0,
                }), Object::Null],
            },
            packed.to_be_bytes()[1..].to_vec(),
        );
        let read = |source: &Stream| decode(source, 2, 1, 1, 8, &mut ImageBudget::new(1 << 20));
        assert_eq!(read(&stream).unwrap(), [5, 7]);
        stream.content.push(0);
        assert!(read(&stream).is_err());
    }

    #[test]
    fn indirect_filters_and_parameters_follow_the_owning_document() {
        let mut document = Document::with_version("1.7");
        let mut stream = wrap_hex(predicted(15, 2, 1, 8, &[1, 3, 4, 2, 1, 2]));
        let codec = document.add_object(Object::Name(b"FlateDecode".to_vec()));
        let filters = document.add_object(Object::Array(vec![
            Object::Name(b"AHx".to_vec()),
            Object::Reference(codec),
        ]));
        let columns = document.add_object(Object::Integer(2));
        let fields = document
            .add_object(dictionary! { "Predictor" => 15, "Columns" => Object::Reference(columns) });
        let params =
            document.add_object(Object::Array(vec![Object::Null, Object::Reference(fields)]));
        stream.dict.set("Filter", filters);
        stream.dict.set("DecodeParms", params);
        let read = |doc: &Document| {
            super::decode(doc, &stream, 2, 2, 1, 8, &mut ImageBudget::new(1 << 20))
        };
        assert_eq!(read(&document).unwrap(), [3, 7, 4, 9]);
        assert!(read(&Document::with_version("1.7")).is_err());
        document.objects.insert(columns, Object::Reference(columns));
        assert!(read(&document).is_err());
        document.objects.insert(columns, Object::Boolean(true));
        assert!(read(&document).is_err());
        document.objects.insert(columns, Object::Integer(2));
        document.objects.insert(codec, Object::Name(Vec::new()));
        assert!(read(&document).is_err());
    }

    #[test]
    fn wrapped_image_and_palette_are_scrubbed_before_reencoding() {
        let mut document = Document::with_version("1.7");
        let mut palette = wrap_flate(wrap_hex(predicted(2, 4, 1, 8, &[11, 11, 11, 11])), 15);
        for key in [
            b"Type".as_slice(),
            b"Subtype",
            b"Width",
            b"Height",
            b"BitsPerComponent",
        ] {
            palette.dict.remove(key);
        }
        let id = document.add_object(palette);
        let mut source = wrap_flate(wrap_hex(predicted(15, 3, 1, 2, &[0, 0x6c, 0, 0x5c])), 2);
        source.dict.set(
            "ColorSpace",
            vec![
                Object::Name(b"Indexed".to_vec()),
                Object::Name(b"DeviceGray".to_vec()),
                Object::Integer(3),
                Object::Reference(id),
            ],
        );
        let mut regions = RegionSet::new(0);
        regions.push(RedactionRegion::from_rect(12.0, 12.0, 18.0, 18.0, None));
        let result = rewrite_image(
            &document,
            &source,
            [30.0, 0.0, 0.0, 20.0, 0.0, 0.0],
            &regions,
            &mut ImageBudget::new(1_048_576),
        )
        .unwrap();
        assert_eq!(
            result.image.get_plain_content_with_limit(8).unwrap(),
            [0x4c, 0x5c]
        );
        let colors = result
            .image
            .dict
            .get(b"ColorSpace")
            .unwrap()
            .as_array()
            .unwrap();
        assert_eq!(colors[3].as_str().unwrap(), &[0, 22, 0, 44]);
        assert!(!result.image.dict.has(b"DecodeParms"));
    }

    #[test]
    fn predicted_palette_and_explicit_mask_are_scrubbed_together() {
        let mut document = Document::with_version("1.7");
        let mut mask = predicted(2, 3, 1, 1, &[0, 0b11000000]);
        mask.dict.set("ImageMask", true);
        let id = document.add_object(mask);
        let mut source = predicted(15, 3, 1, 2, &[0, 0x6c, 2, 0]);
        source.dict.set(
            "ColorSpace",
            vec![
                Object::Name(b"Indexed".to_vec()),
                Object::Name(b"DeviceGray".to_vec()),
                Object::Integer(3),
                Object::string_literal(vec![11, 22, 33, 44]),
            ],
        );
        source.dict.set("Mask", id);
        let mut regions = RegionSet::new(0);
        regions.push(RedactionRegion::from_rect(12.0, 12.0, 18.0, 18.0, None));
        let result = rewrite_image(
            &document,
            &source,
            [30.0, 0.0, 0.0, 20.0, 0.0, 0.0],
            &regions,
            &mut ImageBudget::new(1_048_576),
        )
        .unwrap();
        let (original, mask) = result.mask.unwrap();
        assert_eq!(original, id);
        assert_eq!(
            result.image.get_plain_content_with_limit(8).unwrap(),
            [0x4c, 0x6c]
        );
        assert_eq!(mask.get_plain_content_with_limit(8).unwrap(), [0x40, 0x80]);
        assert!(!result.image.dict.has(b"DecodeParms") && !mask.dict.has(b"DecodeParms"));
    }
}
