//! Source colour spaces retained by the sample scrubber. ISO 32000-1 §8.6.5.5.
//! The display transform belongs to the reader. Do not substitute /Alternate
//! for an embedded profile or change the components of surviving samples.

use lopdf::{Document, Object, Stream};

use super::{ImageBudget, UNSUPPORTED};
use crate::document::page_tree::PdfError;

const MAX_PROFILE: usize = 4 * 1024 * 1024;

pub(super) fn resolve(
    document: &Document,
    value: &Object,
    budget: &mut ImageBudget,
) -> Result<(Object, usize), PdfError> {
    let space = document.dereference(value)?.1;
    if let Object::Name(name) = space {
        let components = match name.as_slice() {
            b"DeviceGray" => 1,
            b"DeviceRGB" => 3,
            b"DeviceCMYK" => 4,
            _ => return Err(UNSUPPORTED),
        };
        return Ok((Object::Name(name.clone()), components));
    }
    let [kind, profile] = space.as_array()?.as_slice() else { return Err(UNSUPPORTED) };
    if kind.as_name()? != b"ICCBased" { return Err(UNSUPPORTED); }
    let id = profile.as_reference()?;
    let stream = document.objects.get(&id).ok_or(UNSUPPORTED)?.as_stream()?;
    if stream.dict.iter().any(|(key, _)| !matches!(key.as_slice(),
        b"N" | b"Alternate" | b"Range" | b"Length" | b"Filter"))
    {
        return Err(UNSUPPORTED);
    }
    let components = stream.dict.get(b"N")?.as_i64()?;
    let (signature, alternate): (&[u8], &[u8]) = match components {
        1 => (b"GRAY", b"DeviceGray"),
        3 => (b"RGB ", b"DeviceRGB"),
        4 => (b"CMYK", b"DeviceCMYK"),
        _ => return Err(UNSUPPORTED),
    };
    if let Ok(value) = stream.dict.get(b"Alternate")
        && value.as_name()? != alternate
    {
        return Err(UNSUPPORTED);
    }
    if let Ok(value) = stream.dict.get(b"Range") {
        let range = value.as_array()?;
        if range.len() != 2 * components as usize { return Err(UNSUPPORTED); }
        for pair in range.chunks_exact(2) {
            if pair[0].as_float_f64()? != 0.0 || pair[1].as_float_f64()? != 1.0 {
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
