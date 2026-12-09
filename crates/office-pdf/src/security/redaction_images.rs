//! Bounded image-sample removal for native PDF redaction.
//!
//! Data algorithm reference: ONLYOFFICE x2t 17bd0351,
//! core/PdfFile/SrcWriter/RedactOutputDev.cpp, ApplyRedactToRGBA/ApplyRedactToGray.
//! Copyright (c) Ascensio System SIA 2010-2023, AGPL-3.0 with the source notices;
//! see third_party/onlyoffice-canvas/{LICENSE,PDF-PORT-NOTICE}.
//! This adaptation uses inverse affine coordinates and pixel-area intersection,
//! bounded decoders, and fresh native streams instead of C++ renderer state.

use std::io::Cursor;

use jpeg_decoder::{Decoder as JpegDecoder, PixelFormat};
use lopdf::{DecompressError, Dictionary, Document, Object, ObjectId, Stream, dictionary};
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

struct Samples {
    width: usize,
    height: usize,
    channels: usize,
    black: [u8; 4],
    dictionary: Dictionary,
    bytes: Vec<u8>,
}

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

fn validate_decode_parameters(
    stream: &Stream,
    filters: &[&[u8]],
    width: usize,
    channels: usize,
) -> Result<(), PdfError> {
    let Ok(parameters) = stream.dict.get(b"DecodeParms") else {
        return Ok(());
    };
    if matches!(parameters, Object::Null) {
        return Ok(());
    }
    let parameters = match parameters {
        Object::Array(values) if values.len() == 1 => &values[0],
        value => value,
    };
    if matches!(parameters, Object::Null) {
        return Ok(());
    }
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
            || number(b"BitsPerComponent", 8)? != 8)
    {
        return Err(UNSUPPORTED);
    }
    Ok(())
}

fn samples(
    document: &Document,
    stream: &Stream,
    budget: &mut ImageBudget,
) -> Result<Samples, PdfError> {
    // Unknown dictionaries can carry alternate payloads; do not silently discard them.
    if stream.dict.iter().any(|(key, _)| {
        !matches!(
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
                | b"SMask"
        )
    }) || stream
        .dict
        .get_deref(b"BitsPerComponent", document)?
        .as_i64()?
        != 8
    {
        return Err(UNSUPPORTED);
    }
    let width = dimension(document, stream, b"Width")?;
    let height = dimension(document, stream, b"Height")?;
    let pixels = width.checked_mul(height).ok_or(PdfError::Limit)?;
    if pixels > MAX_PIXELS {
        return Err(PdfError::Limit);
    }
    let color = stream.dict.get_deref(b"ColorSpace", document)?.as_name()?;
    let (channels, mut black) = match color {
        b"DeviceGray" => (1, [0; 4]),
        b"DeviceRGB" => (3, [0; 4]),
        b"DeviceCMYK" => (4, [0, 0, 0, 255]),
        _ => return Err(UNSUPPORTED),
    };
    let size = pixels.checked_mul(channels).ok_or(PdfError::Limit)?;
    budget.bytes_left = budget.bytes_left.checked_sub(size).ok_or(PdfError::Limit)?;
    let mut dictionary = dictionary! {
        "Type" => "XObject", "Subtype" => "Image", "Width" => width as i64,
        "Height" => height as i64, "BitsPerComponent" => 8,
        "ColorSpace" => Object::Name(color.to_vec()),
    };
    if stream.dict.has(b"Decode") {
        let decode = stream.dict.get_deref(b"Decode", document)?;
        let values = decode.as_array()?;
        if values.len() != channels * 2 {
            return Err(UNSUPPORTED);
        }
        for (channel, pair) in values.chunks_exact(2).enumerate() {
            let start = pair[0].as_float()?;
            let end = pair[1].as_float()?;
            if start == 1.0 && end == 0.0 {
                black[channel] = 255 - black[channel];
            } else if start != 0.0 || end != 1.0 {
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
    let filters = if stream.dict.has(b"Filter") {
        stream.filters()?
    } else {
        Vec::new()
    };
    validate_decode_parameters(stream, &filters, width, channels)?;
    let bytes = if filters.as_slice() == [b"DCTDecode".as_slice()] {
        if channels == 4 {
            return Err(UNSUPPORTED);
        }
        let mut decoder = JpegDecoder::new(Cursor::new(&stream.content));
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
        if filters.iter().any(|filter| {
            !matches!(
                *filter,
                b"FlateDecode"
                    | b"Fl"
                    | b"ASCII85Decode"
                    | b"A85"
                    | b"ASCIIHexDecode"
                    | b"AHx"
                    | b"RunLengthDecode"
                    | b"RL"
            )
        }) {
            return Err(UNSUPPORTED);
        }
        // Predictor rows may contain one prefix byte; intermediate filters remain bounded.
        stream
            .get_plain_content_with_limit(size.checked_add(height).ok_or(PdfError::Limit)?)
            .map_err(|error| match error {
                lopdf::Error::Decompress(DecompressError::MemoryLimitExceeded { .. }) => {
                    PdfError::Limit
                }
                _ => error.into(),
            })?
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
        black,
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

fn pixel_intersects(quad: &Quad, x: usize, y: usize) -> bool {
    let left = x as f64;
    let top = y as f64;
    let corners = [
        [left, top],
        [left + 1.0, top],
        [left + 1.0, top + 1.0],
        [left, top + 1.0],
    ];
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

fn redact_image(
    document: &Document,
    stream: &Stream,
    ctm: [f64; 6],
    regions: &RegionSet,
    budget: &mut ImageBudget,
) -> Result<Stream, PdfError> {
    let mut image = samples(document, stream, budget)?;
    for region in &regions.regions {
        let quad = image_quad(ctm, region.bbox, image.width, image.height)?;
        let left = quad
            .iter()
            .map(|p| p[0])
            .fold(f64::INFINITY, f64::min)
            .floor()
            .clamp(0.0, image.width as f64) as usize;
        let right = quad
            .iter()
            .map(|p| p[0])
            .fold(f64::NEG_INFINITY, f64::max)
            .ceil()
            .clamp(0.0, image.width as f64) as usize;
        let top = quad
            .iter()
            .map(|p| p[1])
            .fold(f64::INFINITY, f64::min)
            .floor()
            .clamp(0.0, image.height as f64) as usize;
        let bottom = quad
            .iter()
            .map(|p| p[1])
            .fold(f64::NEG_INFINITY, f64::max)
            .ceil()
            .clamp(0.0, image.height as f64) as usize;
        let visits = (right - left)
            .checked_mul(bottom - top)
            .ok_or(PdfError::Limit)?;
        budget.visits_left = budget
            .visits_left
            .checked_sub(visits)
            .ok_or(PdfError::Limit)?;
        for y in top..bottom {
            for x in left..right {
                if pixel_intersects(&quad, x, y) {
                    let offset = (y * image.width + x) * image.channels;
                    image.bytes[offset..offset + image.channels]
                        .copy_from_slice(&image.black[..image.channels]);
                }
            }
        }
    }
    let mut output = Stream::new(image.dictionary, image.bytes);
    output.compress()?;
    Ok(output)
}

/// Erase both color and soft-mask samples in their own pixel grids. The caller
/// binds fresh object IDs and proves all source resources unreachable on export.
pub(crate) fn rewrite_image(
    document: &Document,
    stream: &Stream,
    ctm: [f64; 6],
    regions: &RegionSet,
    budget: &mut ImageBudget,
) -> Result<RedactedImage, PdfError> {
    let mask = if stream.dict.has(b"SMask") {
        let id = stream.dict.get(b"SMask")?.as_reference()?;
        let mask = document.get_object(id)?.as_stream()?;
        if mask.dict.get_deref(b"Subtype", document)?.as_name()? != b"Image"
            || mask.dict.get_deref(b"ColorSpace", document)?.as_name()? != b"DeviceGray"
            || mask.dict.has(b"SMask")
            || mask.dict.has(b"Matte")
        {
            return Err(PdfError::Invalid("Unsupported PDF redaction soft mask"));
        }
        Some((id, redact_image(document, mask, ctm, regions, budget)?))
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
            "premultiplied matte semantics require a separate supported rewrite"
        );
    }
}
