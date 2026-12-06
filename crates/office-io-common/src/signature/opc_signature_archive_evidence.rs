//! XAdES validation values selected by the certificate and timestamp verifier.

use std::borrow::Cow;
use std::collections::{BTreeMap, BTreeSet};
use std::fmt::Write;

use base64::prelude::{BASE64_STANDARD, Engine};
use serde::Deserialize;

use crate::conditional_format_xml::{self, Element};
use crate::opc_signature;
use crate::opc_signature_certificate::{self, DigestAlgorithm};
use crate::opc_signature_crl::{self, CRL_BYTE_LIMIT, CRL_COUNT_LIMIT};
use crate::opc_signature_ocsp::{self, RESPONSE_BYTE_LIMIT, RESPONSE_COUNT_LIMIT};
use crate::opc_signature_xades::{self, XADES, XADES_141};
use crate::opc_signature_xml::SIGNATURE_XML_LIMIT;

use super::{ArchiveTarget, ElementBoundary, XMLDSIG_NAMESPACE};

/// The type of public evidence selected by the certificate verifier.
#[derive(Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Deserialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub enum ArchiveEvidenceKind {
    Certificate,
    Crl,
    Ocsp,
}

impl ArchiveEvidenceKind {
    /// The maximum single input, including any input encoding.
    pub fn input_limit(self) -> usize {
        match self {
            Self::Certificate => opc_signature_certificate::CERTIFICATE_BYTE_LIMIT,
            Self::Crl => opc_signature_crl::CRL_FILE_BYTE_LIMIT,
            Self::Ocsp => RESPONSE_BYTE_LIMIT,
        }
    }

    fn value_limit(self) -> usize {
        match self {
            Self::Certificate => opc_signature_certificate::CERTIFICATE_BYTE_LIMIT,
            Self::Crl => CRL_BYTE_LIMIT,
            Self::Ocsp => RESPONSE_BYTE_LIMIT,
        }
    }

    fn count_limit(self) -> usize {
        match self {
            Self::Certificate => 32,
            Self::Crl => CRL_COUNT_LIMIT,
            Self::Ocsp => RESPONSE_COUNT_LIMIT,
        }
    }

    fn der(self, input: &[u8]) -> Result<Cow<'_, [u8]>, String> {
        match self {
            Self::Certificate => Ok(Cow::Borrowed(input)),
            Self::Crl => opc_signature_crl::decode_file(input),
            Self::Ocsp => opc_signature_ocsp::archive_der(input),
        }
    }
}

/// Verified public evidence for the signature or a direct unsigned timestamp property.
#[non_exhaustive]
pub struct ArchiveEvidence<'data> {
    pub timestamp_index: Option<usize>,
    pub kind: ArchiveEvidenceKind,
    pub bytes: &'data [u8],
}

impl<'data> ArchiveEvidence<'data> {
    /// Link public evidence to the document signer or an existing timestamp.
    pub fn new(
        timestamp_index: Option<usize>,
        kind: ArchiveEvidenceKind,
        bytes: &'data [u8],
    ) -> Self {
        Self {
            timestamp_index,
            kind,
            bytes,
        }
    }
}

type ValueSet = BTreeMap<ArchiveEvidenceKind, BTreeSet<Vec<u8>>>;
type PendingValues<'data> = BTreeMap<ArchiveEvidenceKind, Vec<Cow<'data, [u8]>>>;

/// Add missing validation evidence at byte offsets before computing the next imprint.
pub(super) fn embed(
    xml: &[u8],
    evidence: &[ArchiveEvidence<'_>],
    maximum: usize,
) -> Result<Option<Vec<u8>>, String> {
    if evidence.is_empty() {
        return Ok(None);
    }
    let source = std::str::from_utf8(xml).map_err(|_| "SIGNATURE_INVALID_XML: invalid UTF-8")?;
    if xml.len() > maximum {
        return Err(budget_error());
    }
    let root = conditional_format_xml::parse(source)?;
    let target = ArchiveTarget::find(&root)?;
    let namespace = target.properties.namespace.as_str();
    let distributed = root.children.iter().any(|object| {
        object.is(XMLDSIG_NAMESPACE, "Object")
            && object.children.iter().any(|node| {
                node.name == "QualifyingPropertiesReference"
                    && opc_signature_xades::XADES_NAMESPACES.contains(&node.namespace.as_str())
            })
    });
    let mut signer = ValueSet::new();
    let mut tsa = ValueSet::new();
    read_value_set(target.signatures, namespace, &mut signer);
    if let Some(key) = opc_signature::optional_child(&root, XMLDSIG_NAMESPACE, "KeyInfo")? {
        for x509 in key
            .children
            .iter()
            .filter(|node| node.is(XMLDSIG_NAMESPACE, "X509Data"))
        {
            for node in &x509.children {
                match node.name.as_str() {
                    "X509Certificate" if node.namespace == XMLDSIG_NAMESPACE => {
                        record_value(node, ArchiveEvidenceKind::Certificate, &mut signer);
                    }
                    "X509CRL" if node.namespace == XMLDSIG_NAMESPACE => {
                        record_value(node, ArchiveEvidenceKind::Crl, &mut signer);
                    }
                    _ => {}
                }
            }
        }
    }
    for (index, values) in target.signatures.children.iter().enumerate() {
        if opc_signature_xades::timestamp_validation_target(target.signatures, namespace, index)
            .is_some()
        {
            read_value_set(values, XADES, &mut tsa);
            if namespace != XADES {
                read_value_set(values, namespace, &mut tsa);
            }
        }
    }
    let mut groups = BTreeMap::<Option<usize>, PendingValues>::new();
    let mut estimated_growth = 0_usize;
    for value in evidence {
        if value.bytes.is_empty() || value.bytes.len() > value.kind.input_limit() {
            return Err(budget_error());
        }
        let der = value.kind.der(value.bytes)?;
        if der.len() > value.kind.value_limit() {
            return Err(budget_error());
        }
        let existing = if value.timestamp_index.is_some() {
            &mut tsa
        } else {
            &mut signer
        };
        let digests = existing.entry(value.kind).or_default();
        if !digests.insert(DigestAlgorithm::Sha256.digest(&der)) {
            continue;
        }
        if digests.len() > value.kind.count_limit() {
            return Err(budget_error());
        }
        estimated_growth = estimated_growth.saturating_add(der.len().div_ceil(3) * 4 + 384);
        if xml.len().saturating_add(estimated_growth) > SIGNATURE_XML_LIMIT
            || xml.len().saturating_add(estimated_growth.saturating_mul(3)) > maximum
        {
            return Err(budget_error());
        }
        groups
            .entry(value.timestamp_index)
            .or_default()
            .entry(value.kind)
            .or_default()
            .push(der);
    }
    if groups.is_empty() {
        return Ok(None);
    }
    let end = super::element_offset(source, &target.path, ElementBoundary::ClosingTag)?;
    let mut additions = BTreeMap::<usize, String>::new();
    let mut ids = if distributed {
        Some(ArchiveEvidenceIds {
            existing: opc_signature::id_nodes(&root)?,
            next: 0,
        })
    } else {
        None
    };
    for (index, values) in groups {
        match index {
            None => render_values(
                additions.entry(end).or_default(),
                &values,
                namespace,
                ids.as_mut(),
            ),
            Some(index) => {
                let stamps = &target.signatures.children;
                let stamp = stamps
                    .get(index)
                    .filter(|stamp| {
                        is_archive(stamp)
                            || stamp.namespace == namespace
                                && matches!(
                                    stamp.name.as_str(),
                                    "SignatureTimeStamp"
                                        | "SigAndRefsTimeStamp"
                                        | "RefsOnlyTimeStamp"
                                )
                    })
                    .ok_or("SIGNATURE_INVALID_OWNER: timestamp evidence target is missing")?;
                let (offset, uri) = if let Some(id) =
                    stamp.attribute_ns("", "Id").filter(|id| !id.is_empty())
                {
                    (
                        end,
                        Some(format!("#{}", conditional_format_xml::escape(id))),
                    )
                } else {
                    if stamps[index + 1..].iter().any(is_archive)
                        || stamps.get(index + 1).is_some_and(|node| {
                            node.is(XADES_141, "TimeStampValidationData")
                                && node.attribute_ns("", "URI").is_none()
                        })
                    {
                        return Err("SIGNATURE_UNSUPPORTED_XADES_REFERENCE: timestamp evidence needs an Id to preserve earlier archive coverage".into());
                    }
                    let [root, object, properties, unsigned, signatures] = target.path;
                    (
                        super::element_offset(
                            source,
                            &[root, object, properties, unsigned, signatures, index],
                            ElementBoundary::After,
                        )?,
                        None,
                    )
                };
                let output = additions.entry(offset).or_default();
                let _ = write!(
                    output,
                    "<xa:TimeStampValidationData xmlns:xa=\"{XADES_141}\""
                );
                if let Some(ids) = ids.as_mut() {
                    ids.write_next(output);
                }
                if let Some(uri) = uri {
                    let _ = write!(output, " URI=\"{uri}\"");
                }
                output.push('>');
                render_values(output, &values, XADES, None);
                output.push_str("</xa:TimeStampValidationData>");
            }
        }
    }
    let length = xml
        .len()
        .saturating_add(additions.values().map(String::len).sum::<usize>());
    if length > SIGNATURE_XML_LIMIT || length.saturating_add(length - xml.len()) > maximum {
        return Err(budget_error());
    }
    let mut result = Vec::new();
    result
        .try_reserve_exact(length)
        .map_err(|_| budget_error())?;
    let mut cursor = 0;
    for (offset, data) in additions {
        result.extend_from_slice(&xml[cursor..offset]);
        result.extend_from_slice(data.as_bytes());
        cursor = offset;
    }
    result.extend_from_slice(&xml[cursor..]);
    Ok(Some(result))
}

fn is_archive(stamp: &Element) -> bool {
    stamp.is(XADES, "ArchiveTimeStamp")
        || stamp.namespace == XADES_141
            && matches!(
                stamp.name.as_str(),
                "ArchiveTimeStamp" | "ArchiveTimeStampV2"
            )
}

fn budget_error() -> String {
    "SIGNATURE_TIMESTAMP_BUDGET: archive validation data exceeds its budget".into()
}

fn record_value(node: &Element, kind: ArchiveEvidenceKind, values: &mut ValueSet) {
    if let Ok(bytes) = opc_signature::decode_base64(&node.text, kind.value_limit()) {
        if let Ok(der) = kind.der(&bytes) {
            values
                .entry(kind)
                .or_default()
                .insert(DigestAlgorithm::Sha256.digest(&der));
        }
    }
}

fn read_value_set(container: &Element, namespace: &str, values: &mut ValueSet) {
    for section in &container.children {
        if section.is(namespace, "CertificateValues") {
            for value in section
                .children
                .iter()
                .filter(|node| node.is(namespace, "EncapsulatedX509Certificate"))
            {
                record_value(value, ArchiveEvidenceKind::Certificate, values);
            }
        } else if section.is(namespace, "RevocationValues") {
            for list in &section.children {
                for (wrapper, child, kind) in [
                    (
                        "CRLValues",
                        "EncapsulatedCRLValue",
                        ArchiveEvidenceKind::Crl,
                    ),
                    (
                        "OCSPValues",
                        "EncapsulatedOCSPValue",
                        ArchiveEvidenceKind::Ocsp,
                    ),
                ] {
                    if list.is(namespace, wrapper) {
                        for value in list
                            .children
                            .iter()
                            .filter(|node| node.is(namespace, child))
                        {
                            record_value(value, kind, values);
                        }
                    }
                }
            }
        }
    }
}

struct ArchiveEvidenceIds<'data> {
    existing: BTreeMap<String, (&'data Element, crate::opc_signature_xml::CanonicalContext)>,
    next: usize,
}

impl ArchiveEvidenceIds<'_> {
    fn write_next(&mut self, output: &mut String) {
        loop {
            self.next += 1;
            let id = format!("office-archive-evidence-{}", self.next);
            if !self.existing.contains_key(&id) {
                let _ = write!(output, " Id=\"{id}\"");
                break;
            }
        }
    }
}

fn render_values(
    output: &mut String,
    values: &PendingValues<'_>,
    namespace: &str,
    mut ids: Option<&mut ArchiveEvidenceIds<'_>>,
) {
    if let Some(certificates) = values.get(&ArchiveEvidenceKind::Certificate) {
        let _ = write!(
            output,
            "<xades:CertificateValues xmlns:xades=\"{namespace}\""
        );
        if let Some(ids) = ids.as_mut() {
            ids.write_next(output);
        }
        output.push('>');
        for der in certificates {
            encapsulate(output, "EncapsulatedX509Certificate", der);
        }
        output.push_str("</xades:CertificateValues>");
    }
    if values.contains_key(&ArchiveEvidenceKind::Crl)
        || values.contains_key(&ArchiveEvidenceKind::Ocsp)
    {
        let _ = write!(
            output,
            "<xades:RevocationValues xmlns:xades=\"{namespace}\""
        );
        if let Some(ids) = ids.as_mut() {
            ids.write_next(output);
        }
        output.push('>');
        for (kind, wrapper, value) in [
            (
                ArchiveEvidenceKind::Crl,
                "CRLValues",
                "EncapsulatedCRLValue",
            ),
            (
                ArchiveEvidenceKind::Ocsp,
                "OCSPValues",
                "EncapsulatedOCSPValue",
            ),
        ] {
            if let Some(records) = values.get(&kind) {
                let _ = write!(output, "<xades:{wrapper}>");
                for der in records {
                    encapsulate(output, value, der);
                }
                let _ = write!(output, "</xades:{wrapper}>");
            }
        }
        output.push_str("</xades:RevocationValues>");
    }
}

fn encapsulate(output: &mut String, name: &str, der: &[u8]) {
    let _ = write!(output, "<xades:{name}>");
    BASE64_STANDARD.encode_string(der, output);
    let _ = write!(output, "</xades:{name}>");
}
