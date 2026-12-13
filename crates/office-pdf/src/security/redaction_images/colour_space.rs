//! Source colour spaces retained by the sample scrubber. ISO 32000-1 §8.6.5.
//! The display transform belongs to the reader. Do not substitute /Alternate
//! for an embedded profile or change the components of surviving samples.

use lopdf::{Document, Object, Stream};

use super::{ImageBudget, UNSUPPORTED};
use crate::document::page_tree::PdfError;

const MAX_PROFILE: usize = 4 * 1024 * 1024;

// ISO 32000-1 Tables 63–65. Retain the original parameters, including
// indirect numeric arrays, without baking a device conversion into the pixels.
fn calibrated(document: &Document, value: &Object) -> Result<(usize, SampleRanges), PdfError> {
    let [kind, params] = value.as_array()?.as_slice() else {
        return Err(UNSUPPORTED);
    };
    let name = kind.as_name()?;
    let mut ranges = SampleRanges::default();
    let channels = match name {
        b"CalGray" => 1,
        b"CalRGB" => 3,
        b"Lab" => {
            ranges.0[..3].copy_from_slice(&[[0.0, 100.0], [-100.0, 100.0], [-100.0, 100.0]]);
            3
        }
        _ => return Err(UNSUPPORTED),
    };
    let dict = document.dereference(params)?.1.as_dict()?;
    if !dict.has(b"WhitePoint") {
        return Err(UNSUPPORTED);
    }
    for (key, field) in dict.iter() {
        let field = document.dereference(field)?.1;
        let (length, values): (usize, &[Object]) = match key.as_slice() {
            b"WhitePoint" | b"BlackPoint" => (3, field.as_array()?),
            b"Gamma" if channels == 1 => (1, std::slice::from_ref(field)),
            b"Range" if name == b"Lab" => (4, field.as_array()?),
            b"Gamma" if name == b"CalRGB" => (3, field.as_array()?),
            b"Matrix" if name == b"CalRGB" => (9, field.as_array()?),
            _ => return Err(UNSUPPORTED),
        };
        if values.len() != length {
            return Err(UNSUPPORTED);
        }
        for (index, number) in values.iter().enumerate() {
            let n = document.dereference(number)?.1.as_float_f64()?;
            let valid = match key.as_slice() {
                b"WhitePoint" if index == 1 => n == 1.0,
                b"WhitePoint" | b"Gamma" => n > 0.0,
                b"BlackPoint" => n >= 0.0,
                b"Range" => {
                    let pair = &mut ranges.0[1 + index / 2];
                    pair[index % 2] = n;
                    index % 2 == 0 || pair[0] < pair[1]
                }
                _ => true,
            };
            if !n.is_finite() || !valid {
                return Err(UNSUPPORTED);
            }
        }
    }
    Ok((channels, ranges))
}

/// Component coordinates before quantization (ISO 32000-1 Table 90).
#[derive(Clone, Copy)]
pub(super) struct SampleRanges(pub(super) [[f64; 2]; 4]);

impl Default for SampleRanges {
    fn default() -> Self {
        Self([[0.0, 1.0]; 4])
    }
}

impl SampleRanges {
    pub(super) fn lab(self) -> bool {
        self.0[0] == [0.0, 100.0]
    }

    pub(super) fn sample(self, channel: usize, value: f64, reverse: bool, maximum: u16) -> u16 {
        let [low, high] = self.0[channel];
        let value = value.clamp(low, high);
        let distance = if reverse { high - value } else { value - low };
        (distance / (high - low) * f64::from(maximum)).round() as u16
    }

    pub(super) fn black(self, channels: usize, reverse: [bool; 4], maximum: u16) -> [u16; 4] {
        std::array::from_fn(|index| {
            let value = if channels == 4 && index == 3 {
                1.0
            } else {
                0.0
            };
            self.sample(index, value, reverse[index], maximum)
        })
    }
}

pub(super) fn resolve(
    document: &Document,
    value: &Object,
    budget: &mut ImageBudget,
) -> Result<(Object, usize, SampleRanges), PdfError> {
    let space = document.dereference(value)?.1;
    if let Object::Name(name) = space {
        let components = match name.as_slice() {
            b"DeviceGray" => 1,
            b"DeviceRGB" => 3,
            b"DeviceCMYK" => 4,
            _ => return Err(UNSUPPORTED),
        };
        return Ok((
            Object::Name(name.clone()),
            components,
            SampleRanges::default(),
        ));
    }
    let [kind, profile] = space.as_array()?.as_slice() else {
        return Err(UNSUPPORTED);
    };
    if kind.as_name()? != b"ICCBased" {
        let (channels, ranges) = calibrated(document, space)?;
        Ok((space.clone(), channels, ranges))
    } else {
        resolve_profile(document, profile, budget)
    }
}

fn resolve_profile(
    document: &Document,
    profile: &Object,
    budget: &mut ImageBudget,
) -> Result<(Object, usize, SampleRanges), PdfError> {
    let id = profile.as_reference()?;
    let stream = document.objects.get(&id).ok_or(UNSUPPORTED)?.as_stream()?;
    if stream.dict.iter().any(|(key, _)| {
        !matches!(
            key.as_slice(),
            b"N" | b"Alternate" | b"Range" | b"Length" | b"Filter"
        )
    }) {
        return Err(UNSUPPORTED);
    }
    let components = stream.dict.get_deref(b"N", document)?.as_i64()?;
    // Header bytes 16..20 describe the input, not the profile connection
    // space at 20..24. RGB profiles can themselves have a Lab PCS.
    let signature = validate_profile(stream, budget)?;
    let mut ranges = SampleRanges::default();
    let alternate: &[u8] = match (components, &signature) {
        (1, b"GRAY") => b"DeviceGray",
        (3, b"RGB ") => b"DeviceRGB",
        (4, b"CMYK") => b"DeviceCMYK",
        (3, b"Lab ") => {
            // ISO 32000-1 Tables 66, 69, 90. An absent Range implies unit
            // intervals, which cannot describe this Lab source encoding.
            if !stream.dict.has(b"Range") {
                return Err(UNSUPPORTED);
            }
            ranges.0[..3].copy_from_slice(&[[0.0, 100.0], [-128.0, 127.0], [-128.0, 127.0]]);
            b"DeviceRGB"
        }
        _ => return Err(UNSUPPORTED),
    };
    if stream.dict.has(b"Alternate") {
        let value = stream.dict.get_deref(b"Alternate", document)?;
        let compatible = match value {
            Object::Name(name) => name.as_slice() == alternate,
            Object::Array(_) => {
                let (channels, fallback) = calibrated(document, value)?;
                channels == components as usize && (!fallback.lab() || ranges.lab())
            }
            _ => false,
        };
        if !compatible {
            return Err(UNSUPPORTED);
        }
    }
    if stream.dict.has(b"Range") {
        let range = stream.dict.get_deref(b"Range", document)?.as_array()?;
        if range.len() != 2 * components as usize {
            return Err(UNSUPPORTED);
        }
        for (pair, [low, high]) in range.chunks_exact(2).zip(ranges.0) {
            if document.dereference(&pair[0])?.1.as_float_f64()? != low
                || document.dereference(&pair[1])?.1.as_float_f64()? != high
            {
                return Err(UNSUPPORTED);
            }
        }
    }
    let native = Object::Array(vec![
        Object::Name(b"ICCBased".to_vec()),
        Object::Reference(id),
    ]);
    Ok((native, components as usize, ranges))
}

fn validate_profile(stream: &Stream, budget: &mut ImageBudget) -> Result<[u8; 4], PdfError> {
    let limit = MAX_PROFILE.min(budget.bytes_left);
    if limit < 132 || stream.content.len() > MAX_PROFILE {
        return Err(PdfError::Limit);
    }
    let decoded;
    let bytes = if stream.dict.has(b"Filter") {
        let filters = stream.filters()?;
        if filters.len() != 1 || !matches!(filters[0], b"FlateDecode" | b"Fl") {
            return Err(UNSUPPORTED);
        }
        decoded = stream.get_plain_content_with_limit(limit)?;
        decoded.as_slice()
    } else {
        stream.content.as_slice()
    };
    budget.bytes_left = budget
        .bytes_left
        .checked_sub(bytes.len())
        .ok_or(PdfError::Limit)?;
    if bytes.len() < 132
        || &bytes[36..40] != b"acsp"
        || !matches!(&bytes[12..16], b"scnr" | b"mntr" | b"prtr" | b"spac")
        || !matches!(&bytes[20..24], b"XYZ " | b"Lab ")
    {
        return Err(UNSUPPORTED);
    }
    let field = |at: usize| -> usize {
        u32::from_be_bytes([bytes[at], bytes[at + 1], bytes[at + 2], bytes[at + 3]]) as usize
    };
    let entries = field(128);
    if field(0) != bytes.len() || entries == 0 || entries > (bytes.len() - 132) / 12 {
        return Err(UNSUPPORTED);
    }
    let data_start = 132 + entries * 12;
    let mut lab_transform = false;
    for at in (132..data_start).step_by(12) {
        let offset = field(at + 4);
        let length = field(at + 8);
        if offset < data_start
            || offset % 4 != 0
            || length < 8
            || offset
                .checked_add(length)
                .is_none_or(|end| end > bytes.len())
        {
            return Err(UNSUPPORTED);
        }
        if &bytes[16..20] == b"Lab " && &bytes[at..at + 4] == b"A2B0" {
            // ICC.1:2022 §10.8–10.9. The profile is retained byte-for-byte.
            // lut16Type has variable table lengths independent of image depth.
            let tag = &bytes[offset..offset + length];
            if lab_transform
                || tag.len() < 48
                || tag[8..10] != [3, 3]
                || tag[4..8] != [0; 4]
                || tag[11] != 0
            {
                return Err(UNSUPPORTED);
            }
            let grid = usize::from(tag[10]);
            let expected = match &tag[..4] {
                b"mft1" => 48 + 6 * 256 + 3 * grid.pow(3),
                b"mft2" if tag.len() >= 52 => {
                    let input = usize::from(u16::from_be_bytes([tag[48], tag[49]]));
                    let output = usize::from(u16::from_be_bytes([tag[50], tag[51]]));
                    if !(2..=4096).contains(&input) || !(2..=4096).contains(&output) {
                        return Err(UNSUPPORTED);
                    }
                    52 + 6 * (input + grid.pow(3) + output)
                }
                _ => return Err(UNSUPPORTED),
            };
            if grid < 2 || length != expected {
                return Err(UNSUPPORTED);
            }
            lab_transform = true;
        }
    }
    if &bytes[16..20] == b"Lab " && !lab_transform {
        return Err(UNSUPPORTED);
    }
    Ok([bytes[16], bytes[17], bytes[18], bytes[19]])
}

/// Synthetic three-channel structural fixture. It tests retention and sample
/// removal only, never colour accuracy or conformance of a full profile.
#[cfg(test)]
pub(super) fn lab_test_profile() -> Vec<u8> {
    const TAG_LENGTH: u32 = 48 + 6 * 256 + 3 * 8;
    const SIZE: u32 = 144 + TAG_LENGTH;
    let mut bytes = vec![0; SIZE as usize];
    bytes[..4].copy_from_slice(&SIZE.to_be_bytes());
    bytes[12..24].copy_from_slice(b"spacLab Lab ");
    bytes[36..40].copy_from_slice(b"acsp");
    bytes[128..132].copy_from_slice(&1u32.to_be_bytes());
    bytes[132..136].copy_from_slice(b"A2B0");
    bytes[136..140].copy_from_slice(&144u32.to_be_bytes());
    bytes[140..144].copy_from_slice(&TAG_LENGTH.to_be_bytes());
    bytes[144..148].copy_from_slice(b"mft1");
    bytes[152..155].copy_from_slice(&[3, 3, 2]);
    bytes
}

#[cfg(test)]
mod tests {
    use lopdf::{Document, Object, Stream, dictionary};

    use super::{ImageBudget, resolve};

    #[test]
    fn calibrated_spaces_require_consistent_numeric_parameters() {
        let mut document = Document::with_version("1.7");
        let white = document.add_object(Object::Array(vec![1.into(), 1.into(), 1.into()]));
        for (name, gamma, valid) in [
            ("CalGray", Object::Integer(2), true),
            ("CalGray", Object::Integer(0), false),
            ("CalRGB", Object::Integer(2), false),
            (
                "CalRGB",
                Object::Array(vec![2.into(), 2.into(), 2.into()]),
                true,
            ),
            (
                "CalRGB",
                Object::Array(vec![2.into(), (-1).into(), 2.into()]),
                false,
            ),
        ] {
            let dict = document.add_object(dictionary! { "WhitePoint" => white, "Gamma" => gamma });
            let space = Object::Array(vec![
                Object::Name(name.as_bytes().to_vec()),
                Object::Reference(dict),
            ]);
            let result = resolve(&document, &space, &mut ImageBudget::new(1 << 20));
            assert_eq!(result.is_ok(), valid);
            if let Ok((saved, channels, _)) = result {
                assert_eq!(saved, space);
                assert_eq!(channels, if name == "CalGray" { 1 } else { 3 });
            }
        }
    }

    #[test]
    fn ambiguous_lab_parameters_are_rejected() {
        let document = Document::with_version("1.7");
        for (key, values) in [
            ("Range", vec![-10, 10, 1, 1]),
            ("Range", vec![10, -10, 0, 1]),
            ("Range", vec![0, 1]),
            ("Gamma", vec![1, 1, 1]),
            ("BlackPoint", vec![0, -1, 0]),
        ] {
            let mut params = dictionary! { "WhitePoint" => vec![1.into(), 1.into(), 1.into()] };
            params.set(
                key,
                values.into_iter().map(Object::Integer).collect::<Vec<_>>(),
            );
            let space = Object::Array(vec![
                Object::Name(b"Lab".to_vec()),
                Object::Dictionary(params),
            ]);
            assert!(resolve(&document, &space, &mut ImageBudget::new(1 << 20)).is_err());
        }
    }

    #[test]
    fn lab_lut16_has_independently_bounded_tables() {
        const LENGTH: u32 = 52 + 6 * (2 + 8 + 4);
        let mut bytes = super::lab_test_profile();
        bytes.resize(144 + LENGTH as usize, 0);
        bytes[..4].copy_from_slice(&(144 + LENGTH).to_be_bytes());
        bytes[140..144].copy_from_slice(&LENGTH.to_be_bytes());
        bytes[144..148].copy_from_slice(b"mft2");
        bytes[192..196].copy_from_slice(&[0, 2, 0, 4]);
        for (input, output, valid) in [
            (2u16, 4u16, true),
            (1, 5, false),
            (2, 3, false),
            (2, 4097, false),
        ] {
            bytes[192..194].copy_from_slice(&input.to_be_bytes());
            bytes[194..196].copy_from_slice(&output.to_be_bytes());
            let stream = Stream::new(dictionary! { "N" => 3 }, bytes.clone());
            let profile = super::validate_profile(&stream, &mut ImageBudget::new(1 << 20));
            assert_eq!(
                profile.is_ok(),
                valid,
                "check both table lengths and their combined extent"
            );
        }
    }

    #[test]
    fn lab_source_is_not_inferred_from_pcs_or_pdf_ranges() {
        for case in [
            "source", "pcs", "range", "missing", "class", "channels", "lut", "grid", "tag",
        ] {
            let mut document = Document::with_version("1.7");
            let mut bytes = super::lab_test_profile();
            match case {
                "pcs" => bytes[16..20].copy_from_slice(b"RGB "),
                "class" => bytes[12..16].copy_from_slice(b"link"),
                "lut" => bytes[144..148].copy_from_slice(b"mft2"),
                "grid" => bytes[154] = 255,
                "tag" => bytes[132..136].copy_from_slice(b"B2A0"),
                _ => {}
            }
            let mut dict = dictionary! { "N" => if case == "channels" { 1 } else { 3 } };
            if case != "missing" {
                let maximum = if case == "range" { 128 } else { 127 };
                let values = [0, 100, -128, maximum, -128, 127].map(Object::Integer);
                dict.set("Range", document.add_object(Object::Array(values.to_vec())));
            }
            let id = document.add_object(Stream::new(dict, bytes));
            let space = Object::Array(vec![
                Object::Name(b"ICCBased".to_vec()),
                Object::Reference(id),
            ]);
            let result = resolve(&document, &space, &mut ImageBudget::new(1 << 20));
            if case != "source" {
                assert!(result.is_err(), "{case}");
                continue;
            }
            let (native, channels, ranges) = result.unwrap();
            assert_eq!(native, space);
            assert_eq!(channels, 3);
            assert_eq!(ranges.black(3, [false; 4], 255), [0, 128, 128, 0]);
            assert_eq!(
                ranges.black(3, [true, false, true, false], 255),
                [255, 128, 127, 0]
            );
        }
    }

    #[test]
    fn inconsistent_profile_metadata_and_invalid_tag_extents_are_rejected() {
        const SRGB: &[u8] = include_bytes!("../../../../../third_party/icc/sRGB2014.icc");
        for case in [
            "channels",
            "alternate",
            "range",
            "size",
            "tag",
            "signature",
            "budget",
        ] {
            let mut document = Document::with_version("1.7");
            let mut profile = Stream::new(dictionary! { "N" => 3 }, SRGB.to_vec());
            let mut budget = ImageBudget::new(1 << 20);
            match case {
                "channels" => profile.dict.set("N", 4),
                "alternate" => profile.dict.set("Alternate", "DeviceGray"),
                "range" => profile.dict.set("Range", vec![0.into(), 1.into()]),
                "size" => profile.content[3] ^= 1,
                "tag" => profile.content[136..140].fill(255),
                "signature" => profile.content[36] ^= 1,
                _ => budget.bytes_left = 132,
            }
            let id = document.add_object(profile);
            let value = Object::Array(vec![
                Object::Name(b"ICCBased".to_vec()),
                Object::Reference(id),
            ]);
            assert!(resolve(&document, &value, &mut budget).is_err(), "{case}");
        }
    }
}
