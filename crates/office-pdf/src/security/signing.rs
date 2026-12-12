//! Prepare an unsigned copy for a detached CMS signer (ISO 32000-1, 12.8).
//! Only the hex string between the two signed byte ranges may change afterwards.

use lopdf::{Dictionary, Document, Object, StringFormat, dictionary};

use crate::document::page_tree::{self, PdfError};

const CAPACITY: usize = 65_536;
const FIELD: &str = "OfficeSignature";
const PLACEHOLDER: i64 = 9_999_999_999;
const BAD_LAYOUT: PdfError = PdfError::Invalid("Invalid PDF signature reservation");

fn array(doc: &Document, parent: &Dictionary, key: &[u8]) -> Result<Vec<Object>, PdfError> {
    if !parent.has(key) {
        return Ok(Vec::new());
    }
    let items = parent.get_deref(key, doc)?.as_array()?;
    if items.len() >= 16_384 {
        return Err(PdfError::Limit);
    }
    Ok(items.clone())
}

fn install(doc: &mut Document) -> Result<u32, PdfError> {
    let catalog = doc.catalog()?;
    if page_tree::has_signatures(doc) || catalog.has(b"Perms") {
        return Err(PdfError::Signed);
    }
    let mut form = if catalog.has(b"AcroForm") {
        catalog.get_deref(b"AcroForm", doc)?.as_dict()?.clone()
    } else {
        Dictionary::new()
    };
    if form.has(b"XFA") {
        return Err(PdfError::Invalid("XFA signing requires an XFA provider"));
    }
    let mut fields = array(doc, &form, b"Fields")?;
    for field in &fields {
        let root = doc.dereference(field)?.1.as_dict()?;
        if root.has(b"T") && lopdf::decode_text_string(root.get_deref(b"T", doc)?)? == FIELD {
            return Err(PdfError::Invalid("PDF signature field already exists"));
        }
    }
    let pages = page_tree::source_pages(doc, page_tree::page_root(doc)?)?;
    let page = *pages.first().ok_or(PdfError::Invalid("Empty PDF"))?;
    let mut annotations = array(doc, doc.get_dictionary(page)?, b"Annots")?;
    let sig = doc.add_object(dictionary! {
        "Type" => "Sig", "Filter" => "Adobe.PPKLite", "SubFilter" => "adbe.pkcs7.detached",
        "ByteRange" => vec![0.into(), PLACEHOLDER.into(), PLACEHOLDER.into(), PLACEHOLDER.into()],
        "Contents" => Object::String(vec![0; CAPACITY], StringFormat::Hexadecimal),
    });
    let widget = doc.add_object(dictionary! {
        "Type" => "Annot", "Subtype" => "Widget", "FT" => "Sig", "V" => sig,
        "T" => Object::string_literal(FIELD), "P" => page, "F" => 132,
        "Rect" => vec![0.into(), 0.into(), 0.into(), 0.into()],
    });
    fields.push(widget.into());
    annotations.push(widget.into());
    form.set("Fields", fields);
    form.set("SigFlags", 3);
    let id = doc.add_object(form);
    doc.catalog_mut()?.set("AcroForm", id);
    doc.get_dictionary_mut(page)?.set("Annots", annotations);
    Ok(sig.0)
}

fn find(bytes: &[u8], pattern: &[u8]) -> Result<usize, PdfError> {
    bytes.windows(pattern.len()).position(|w| w == pattern).ok_or(BAD_LAYOUT)
}

fn patch(bytes: &mut [u8], id: u32) -> Result<usize, PdfError> {
    // New objects have the highest numbers. Locate the last complete definition,
    // never a marker embedded in an earlier input stream or text string.
    let header = format!("\n{id} 0 obj");
    let pos = bytes.windows(header.len()).rposition(|w| w == header.as_bytes()).ok_or(BAD_LAYOUT)?;
    let prefix = &bytes[pos..bytes.len().min(pos + 512)];
    let start = find(prefix, b"/ByteRange")?;
    let marker = b"9999999999 9999999999 9999999999";
    let offset = pos + start + find(&prefix[start..], marker)?;
    let token = offset + marker.len();
    let contents = token + find(&bytes[token..bytes.len().min(token + 64)], b"/Contents")?;
    let first = contents + find(&bytes[contents..bytes.len().min(contents + 32)], b"<")?;
    let second = first.checked_add(CAPACITY * 2 + 2).ok_or(PdfError::Limit)?;
    if second >= bytes.len() || bytes[second - 1] != b'>'
        || bytes[first + 1..second - 1].iter().any(|&b| b != b'0')
    {
        return Err(BAD_LAYOUT);
    }
    let ranges = format!("{first:>10} {second:>10} {:>10}", bytes.len() - second);
    if ranges.len() != marker.len() {
        return Err(PdfError::Limit);
    }
    bytes[offset..token].copy_from_slice(ranges.as_bytes());
    Ok(first)
}

pub(crate) fn prepare(
    input: &[u8], working: usize, limit: usize,
) -> Result<(Vec<u8>, usize), PdfError> {
    if CAPACITY * 3 > working || CAPACITY * 2 >= limit {
        return Err(PdfError::Limit);
    }
    let mut document = page_tree::load_pdf(input, working - CAPACITY * 3)?;
    let id = install(&mut document)?;
    let mut bytes = page_tree::serialize(&mut document, limit)?;
    let start = patch(&mut bytes, id)?;
    Ok((bytes, start))
}

#[cfg(test)]
mod tests {
    use super::{CAPACITY, prepare};
    use crate::document::page_tree::{self, PdfError};

    const SOURCE: &[u8] = include_bytes!(
        "../../../../tests/fixtures/pdf-native-import-editing/native-import.pdf"
    );
    const MEMORY: usize = 64 * 1024 * 1024;

    #[test]
    fn reservation_is_bound_to_the_field_and_excludes_only_the_hex_token() {
        let (bytes, start) = prepare(SOURCE, MEMORY, MEMORY).unwrap();
        let after = start + CAPACITY * 2 + 2;
        let doc = page_tree::load_pdf(&bytes, MEMORY).unwrap();
        let form = doc.catalog().unwrap().get_deref(b"AcroForm", &doc).unwrap().as_dict().unwrap();
        let fields = form.get(b"Fields").unwrap().as_array().unwrap();
        let field = doc.dereference(fields.last().unwrap()).unwrap().1.as_dict().unwrap();
        let sig = field.get_deref(b"V", &doc).unwrap().as_dict().unwrap();
        let ranges: Vec<_> = sig.get(b"ByteRange").unwrap().as_array().unwrap().iter()
            .map(|n| usize::try_from(n.as_i64().unwrap()).unwrap()).collect();
        assert_eq!(ranges, [0, start, after, bytes.len() - after]);
        assert_eq!(sig.get(b"Contents").unwrap().as_str().unwrap(), vec![0; CAPACITY]);
        assert_eq!((bytes[start], bytes[after - 1]), (b'<', b'>'));
        assert!(matches!(prepare(&bytes, MEMORY, MEMORY), Err(PdfError::Signed)));
        assert!(matches!(prepare(SOURCE, MEMORY, CAPACITY), Err(PdfError::Limit)));
    }
}
