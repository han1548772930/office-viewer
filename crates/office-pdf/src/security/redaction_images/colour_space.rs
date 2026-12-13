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
    let [kind, params] = value.as_array()?.as_slice() else { return Err(UNSUPPORTED) };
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
            let value = if channels == 4 && index == 3 { 1.0 } else { 0.0 };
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
        return Ok((Object::Name(name.clone()), components, SampleRanges::default()));
    }
    let [kind, profile] = space.as_array()?.as_slice() else { return Err(UNSUPPORTED) };
    if kind.as_name()? != b"ICCBased" {
        let (channels, ranges) = calibrated(document, space)?;
        Ok((space.clone(), channels, ranges))
    } else {
        let (native, channels) = resolve_profile(document, profile, budget)?;
        Ok((native, channels, SampleRanges::default()))
    }
}

fn resolve_profile(
    document: &Document,
    profile: &Object,
    budget: &mut ImageBudget,
) -> Result<(Object, usize), PdfError> {
    let id = profile.as_reference()?;
    let stream = document.objects.get(&id).ok_or(UNSUPPORTED)?.as_stream()?;
    if stream.dict.iter().any(|(key, _)| !matches!(key.as_slice(),
        b"N" | b"Alternate" | b"Range" | b"Length" | b"Filter"))
    {
        return Err(UNSUPPORTED);
    }
    let components = stream.dict.get_deref(b"N", document)?.as_i64()?;
    let (signature, alternate): (&[u8], &[u8]) = match components {
        1 => (b"GRAY", b"DeviceGray"),
        3 => (b"RGB ", b"DeviceRGB"),
        4 => (b"CMYK", b"DeviceCMYK"),
        _ => return Err(UNSUPPORTED),
    };
    if stream.dict.has(b"Alternate") {
        let value = stream.dict.get_deref(b"Alternate", document)?;
        let compatible = match value {
            Object::Name(name) => name.as_slice() == alternate,
            Object::Array(_) => {
                let (channels, ranges) = calibrated(document, value)?;
                !ranges.lab() && channels == components as usize
            }
            _ => false,
        };
        if !compatible {
            return Err(UNSUPPORTED);
        }
    }
    if stream.dict.has(b"Range") {
        let range = stream.dict.get_deref(b"Range", document)?.as_array()?;
        if range.len() != 2 * components as usize { return Err(UNSUPPORTED); }
        for pair in range.chunks_exact(2) {
            if document.dereference(&pair[0])?.1.as_float_f64()? != 0.0
                || document.dereference(&pair[1])?.1.as_float_f64()? != 1.0
            {
                return Err(UNSUPPORTED);
            }
        }
    }
    validate_profile(stream, signature, budget)?;
    let native = Object::Array(vec![Object::Name(b"ICCBased".to_vec()), Object::Reference(id)]);
    Ok((native, components as usize))
}

fn validate_profile(
    stream: &Stream,
    signature: &[u8],
    budget: &mut ImageBudget,
) -> Result<(), PdfError> {
    let limit = MAX_PROFILE.min(budget.bytes_left);
    if limit < 132 || stream.content.len() > MAX_PROFILE { return Err(PdfError::Limit); }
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
    budget.bytes_left = budget.bytes_left.checked_sub(bytes.len()).ok_or(PdfError::Limit)?;
    if bytes.len() < 132 || &bytes[36..40] != b"acsp" || &bytes[16..20] != signature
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
    for at in (132..data_start).step_by(12) {
        let offset = field(at + 4);
        let length = field(at + 8);
        if offset < data_start || offset % 4 != 0 || length < 8
            || offset.checked_add(length).is_none_or(|end| end > bytes.len())
        {
            return Err(UNSUPPORTED);
        }
    }
    Ok(())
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
            ("CalRGB", Object::Array(vec![2.into(), 2.into(), 2.into()]), true),
            ("CalRGB", Object::Array(vec![2.into(), (-1).into(), 2.into()]), false),
        ] {
            let dict = document.add_object(dictionary! { "WhitePoint" => white, "Gamma" => gamma });
            let space = Object::Array(vec![Object::Name(name.as_bytes().to_vec()), Object::Reference(dict)]);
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
            params.set(key, values.into_iter().map(Object::Integer).collect::<Vec<_>>());
            let space = Object::Array(vec![Object::Name(b"Lab".to_vec()), Object::Dictionary(params)]);
            assert!(resolve(&document, &space, &mut ImageBudget::new(1 << 20)).is_err());
        }
    }

    #[test]
    fn inconsistent_profile_metadata_and_invalid_tag_extents_are_rejected() {
        const SRGB: &[u8] = include_bytes!("../../../../../third_party/icc/sRGB2014.icc");
        for case in ["channels", "alternate", "range", "size", "tag", "signature", "budget"] {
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
            let value = Object::Array(vec![Object::Name(b"ICCBased".to_vec()), Object::Reference(id)]);
            assert!(resolve(&document, &value, &mut budget).is_err(), "{case}");
        }
    }
}
