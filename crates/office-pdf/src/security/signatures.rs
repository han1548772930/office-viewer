//! Inspect native PDF signature fields and bind CMS to the exact source ranges.

use std::collections::BTreeSet;

use lopdf::{Dictionary, Document, Object, ObjectId};
use office_io_common::opc_signature_certificate::CertificateSignatureAlgorithm;
use office_io_common::opc_signature_timestamp::{self, DETACHED_CMS_BYTE_LIMIT, DetachedCmsError};
use serde::Serialize;

use crate::document::page_tree::PdfError;
use crate::security::protection;

const MAX_SIGNATURES: usize = 32;
const MAX_FIELD_NODES: usize = 16_384;
const MAX_FIELD_DEPTH: usize = 64;
const MAX_NAME_BYTES: usize = 2_048;
const MAX_PROOF_BYTES: usize = 2 * 1024 * 1024;

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub enum PdfSignatureStatus {
    Pending,
    Modified,
    Invalid,
    Unsupported,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct PdfSignatureByteSpan {
    pub byte_offset: usize,
    pub byte_length: usize,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct PdfSignatureProof {
    pub fingerprint_sha256: String,
    pub not_before: u64,
    pub not_after: u64,
    pub digital_signature_allowed: bool,
    pub supported_constraints: bool,
    pub algorithm: CertificateSignatureAlgorithm,
    pub public_key_algorithm: String,
    pub named_curve: Option<String>,
    pub public_key: PdfSignatureByteSpan,
    pub signature: PdfSignatureByteSpan,
    pub signed_attributes: PdfSignatureByteSpan,
}

/// Native metadata and byte-digest result. Pending entries require the
/// signer-key proof before they can be reported as valid.
#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct PdfSignatureRecord {
    pub id: String,
    pub field_name: Option<String>,
    pub signer_name: Option<String>,
    pub cert_subject: Option<String>,
    pub cert_issuer: Option<String>,
    pub sub_filter: Option<String>,
    pub signing_time: Option<String>,
    pub status: PdfSignatureStatus,
    pub digest_valid: Option<bool>,
    pub signed_bytes: Option<usize>,
    pub current_revision: bool,
    pub detail: &'static str,
    pub proof: Option<PdfSignatureProof>,
}

/// Signer-key inputs share one bounded public buffer, addressed by the spans.
#[derive(Debug)]
#[non_exhaustive]
pub struct PdfSignatureInspection {
    pub signatures: Vec<PdfSignatureRecord>,
    pub bytes: Vec<u8>,
}

struct SignatureField<'document> {
    id: Option<ObjectId>,
    name: Option<String>,
    dictionary: &'document Dictionary,
}

fn text(document: &Document, dictionary: &Dictionary, key: &[u8]) -> Option<String> {
    let value = dictionary.get_deref(key, document).ok()?;
    if value.as_str().ok()?.len() > MAX_NAME_BYTES {
        return None;
    }
    lopdf::decode_text_string(value)
        .ok()
        .filter(|text| !text.is_empty() && text.len() <= MAX_NAME_BYTES)
}

fn push_field<'document>(
    signatures: &mut Vec<SignatureField<'document>>,
    known: &mut BTreeSet<ObjectId>,
    document: &'document Document,
    value: &'document Object,
    name: Option<String>,
) -> Result<(), PdfError> {
    let (id, value) = document.dereference(value)?;
    if matches!(value, Object::Null) || id.is_some_and(|id| !known.insert(id)) {
        return Ok(());
    }
    if signatures.len() >= MAX_SIGNATURES {
        return Err(PdfError::Limit);
    }
    signatures.push(SignatureField {
        id,
        name,
        dictionary: value.as_dict()?,
    });
    Ok(())
}

fn fields(document: &Document) -> Result<Vec<SignatureField<'_>>, PdfError> {
    let catalog = document.catalog()?;
    let mut known = BTreeSet::new();
    let mut signatures = Vec::new();
    if let Ok(acroform) = catalog.get_deref(b"AcroForm", document)
        && let Ok(roots) = acroform.as_dict()?.get_deref(b"Fields", document)
    {
        let roots = roots.as_array()?;
        if roots.len() > MAX_FIELD_NODES {
            return Err(PdfError::Limit);
        }
        let mut pending: Vec<_> = roots.iter().rev().map(|field| (field, false, 0)).collect();
        let mut seen = BTreeSet::new();
        let mut visited = 0;
        while let Some((value, inherited_signature, depth)) = pending.pop() {
            visited += 1;
            if visited > MAX_FIELD_NODES || depth > MAX_FIELD_DEPTH {
                return Err(PdfError::Limit);
            }
            let (id, value) = document.dereference(value)?;
            if id.is_some_and(|id| !seen.insert(id)) {
                continue;
            }
            let dictionary = value.as_dict()?;
            let is_signature = dictionary
                .get_deref(b"FT", document)
                .ok()
                .and_then(|value| value.as_name().ok())
                .map_or(inherited_signature, |kind| kind == b"Sig");
            if is_signature && let Ok(value) = dictionary.get(b"V") {
                push_field(
                    &mut signatures,
                    &mut known,
                    document,
                    value,
                    text(document, dictionary, b"T"),
                )?;
            }
            if let Ok(kids) = dictionary.get_deref(b"Kids", document) {
                let kids = kids.as_array()?;
                if kids.len() > MAX_FIELD_NODES.saturating_sub(visited + pending.len()) {
                    return Err(PdfError::Limit);
                }
                pending.extend(kids.iter().rev().map(|kid| (kid, is_signature, depth + 1)));
            }
        }
    }
    if let Ok(permissions) = catalog.get_deref(b"Perms", document) {
        let permissions = permissions.as_dict()?;
        for (key, label) in [
            (b"DocMDP".as_slice(), "DocMDP"),
            (b"UR", "UR"),
            (b"UR3", "UR3"),
        ] {
            if let Ok(value) = permissions.get(key) {
                push_field(
                    &mut signatures,
                    &mut known,
                    document,
                    value,
                    Some(label.into()),
                )?;
            }
        }
    }
    Ok(signatures)
}

fn whitespace(byte: u8) -> bool {
    matches!(byte, 0 | b'\t' | b'\n' | 12 | b'\r' | b' ')
}

fn end_of_pdf(bytes: &[u8]) -> bool {
    let end = bytes
        .iter()
        .rposition(|byte| !whitespace(*byte))
        .map_or(0, |index| index + 1);
    bytes[..end].ends_with(b"%%EOF")
}

struct Coverage<'data> {
    before: &'data [u8],
    gap: &'data [u8],
    after: &'data [u8],
    complete: bool,
}

fn coverage<'data>(
    document: &Document,
    dictionary: &Dictionary,
    source: &'data [u8],
) -> Option<Coverage<'data>> {
    let range = dictionary
        .get_deref(b"ByteRange", document)
        .ok()?
        .as_array()
        .ok()?;
    let [origin, first_end, second_start, second_length] = range.as_slice() else {
        return None;
    };
    if origin.as_i64().ok()? != 0 {
        return None;
    }
    let first_end = usize::try_from(first_end.as_i64().ok()?).ok()?;
    let second_start = usize::try_from(second_start.as_i64().ok()?).ok()?;
    let second_length = usize::try_from(second_length.as_i64().ok()?).ok()?;
    let end = second_start.checked_add(second_length)?;
    if first_end == 0
        || first_end >= second_start
        || second_length == 0
        || end > source.len()
        || !end_of_pdf(&source[..end])
    {
        return None;
    }
    Some(Coverage {
        before: &source[..first_end],
        gap: &source[first_end..second_start],
        after: &source[second_start..end],
        complete: end == source.len(),
    })
}

fn hex_nibble(digit: u8) -> Option<u8> {
    match digit {
        b'0'..=b'9' => Some(digit - b'0'),
        b'a'..=b'f' => Some(digit - b'a' + 10),
        b'A'..=b'F' => Some(digit - b'A' + 10),
        _ => None,
    }
}

/// Admit the single native Contents hex token and compare with the parsed
/// value. All surrounding PDF syntax stays inside the signed byte ranges.
fn matches_contents(coverage: &Coverage<'_>, contents: &[u8]) -> bool {
    if coverage.gap.len() > DETACHED_CMS_BYTE_LIMIT * 3 + 2
        || !coverage.gap.starts_with(b"<")
        || !coverage.gap.ends_with(b">")
    {
        return false;
    }
    let last = coverage
        .before
        .iter()
        .rposition(|byte| !whitespace(*byte))
        .map_or(0, |index| index + 1);
    if !coverage.before[..last].ends_with(b"/Contents") {
        return false;
    }
    let mut digits = coverage.gap[1..coverage.gap.len() - 1]
        .iter()
        .copied()
        .filter(|byte| !whitespace(*byte));
    for &byte in contents {
        let Some(high) = digits.next().and_then(hex_nibble) else {
            return false;
        };
        let low = match digits.next() {
            Some(digit) => match hex_nibble(digit) {
                Some(value) => value,
                None => return false,
            },
            None => 0,
        };
        if high * 16 + low != byte {
            return false;
        }
    }
    digits.next().is_none()
}

fn append_proof(bytes: &mut Vec<u8>, value: &[u8]) -> PdfSignatureByteSpan {
    let span = PdfSignatureByteSpan {
        byte_offset: bytes.len(),
        byte_length: value.len(),
    };
    bytes.extend_from_slice(value);
    span
}

/// Inspect the source PDF and prepare signer-key proof for a cryptographic
/// implementation. A later incremental revision never counts as fully signed.
pub fn inspect_pdf_signatures(
    source: &[u8],
    password: Option<&str>,
    working_bytes: usize,
    output_bytes: usize,
) -> Result<PdfSignatureInspection, PdfError> {
    let (document, _) = protection::load_authenticated(source, password, working_bytes)?;
    let mut signatures = Vec::new();
    let mut bytes = Vec::new();
    let mut digest_budget = working_bytes;
    for (index, signature) in fields(&document)?.into_iter().enumerate() {
        let dictionary = signature.dictionary;
        let sub_filter = dictionary
            .get_deref(b"SubFilter", &document)
            .ok()
            .and_then(|value| value.as_name().ok())
            .filter(|name| name.len() <= 128)
            .map(|name| String::from_utf8_lossy(name).into_owned());
        let id = signature.id.map_or_else(
            || format!("pdf-inline-signature-{}", index + 1),
            |(number, generation)| format!("pdf-signature-{number}-{generation}"),
        );
        let mut entry = PdfSignatureRecord {
            id,
            field_name: signature.name,
            signer_name: text(&document, dictionary, b"Name"),
            cert_subject: None,
            cert_issuer: None,
            sub_filter,
            signing_time: text(&document, dictionary, b"M"),
            status: PdfSignatureStatus::Invalid,
            digest_valid: None,
            signed_bytes: None,
            current_revision: false,
            detail: "Invalid PDF signature byte range.",
            proof: None,
        };
        (|| {
            let Some(coverage) = coverage(&document, dictionary, source) else {
                return;
            };
            let signed = coverage.before.len() + coverage.after.len();
            entry.signed_bytes = Some(signed);
            entry.current_revision = coverage.complete;
            let require_certificate_binding = match entry.sub_filter.as_deref() {
                Some("adbe.pkcs7.detached") => false,
                Some("ETSI.CAdES.detached") => true,
                _ => {
                    entry.status = PdfSignatureStatus::Unsupported;
                    entry.detail = "Unsupported PDF signature subfilter.";
                    return;
                }
            };
            if coverage.gap.starts_with(b"(") {
                entry.status = PdfSignatureStatus::Unsupported;
                entry.detail = "Unsupported PDF signature Contents string encoding.";
                return;
            }
            let Ok(contents) = dictionary
                .get_deref(b"Contents", &document)
                .and_then(Object::as_str)
            else {
                entry.detail = "The PDF signature Contents value is missing.";
                return;
            };
            if contents.len() > DETACHED_CMS_BYTE_LIMIT || signed > digest_budget {
                entry.status = PdfSignatureStatus::Unsupported;
                entry.detail = "The PDF signature exceeds its verification budget.";
                return;
            }
            if !matches_contents(&coverage, contents) {
                entry.detail =
                    "The PDF signature byte range skips data outside its Contents value.";
                return;
            }
            digest_budget -= signed;
            match opc_signature_timestamp::inspect_detached_cms(
                contents,
                &[coverage.before, coverage.after],
                require_certificate_binding,
                working_bytes / 2,
            ) {
                Ok(material) => {
                    let certificate = material.signer;
                    entry.cert_subject = Some(certificate.subject);
                    entry.cert_issuer = Some(certificate.issuer);
                    entry.digest_valid = Some(material.digest_valid);
                    if !material.digest_valid {
                        entry.status = PdfSignatureStatus::Modified;
                        entry.detail = "The PDF bytes differ from the signed CMS digest.";
                        return;
                    }
                    let proof_size = certificate.subject_public_key_info.len()
                        + material.signature.len()
                        + material.signed_attributes.len();
                    if proof_size
                        > output_bytes
                            .min(MAX_PROOF_BYTES)
                            .saturating_sub(bytes.len())
                    {
                        entry.status = PdfSignatureStatus::Unsupported;
                        entry.detail = "The PDF signer-key proof exceeds its output budget.";
                        return;
                    }
                    entry.status = PdfSignatureStatus::Pending;
                    entry.detail = "";
                    entry.proof = Some(PdfSignatureProof {
                        fingerprint_sha256: certificate.fingerprint_sha256,
                        not_before: certificate.not_before,
                        not_after: certificate.not_after,
                        digital_signature_allowed: certificate.digital_signature_allowed,
                        supported_constraints: certificate.extensions.unsupported_constraints.is_empty()
                            && certificate.critical_extensions.iter().all(|oid| {
                                certificate.extensions.handled_critical.contains(oid)
                            }),
                        algorithm: material.algorithm,
                        public_key_algorithm: certificate.public_key_algorithm,
                        named_curve: certificate.named_curve,
                        public_key: append_proof(&mut bytes, &certificate.subject_public_key_info),
                        signature: append_proof(&mut bytes, &material.signature),
                        signed_attributes: append_proof(&mut bytes, &material.signed_attributes),
                    });
                }
                Err(DetachedCmsError::Budget | DetachedCmsError::Unsupported) => {
                    entry.status = PdfSignatureStatus::Unsupported;
                    entry.detail = "Unsupported or over-budget detached CMS signature.";
                }
                Err(_) => entry.detail = "Invalid detached CMS signature envelope or certificate.",
            }
        })();
        signatures.push(entry);
    }
    Ok(PdfSignatureInspection { signatures, bytes })
}
