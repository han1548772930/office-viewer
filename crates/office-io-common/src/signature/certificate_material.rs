//! Shared certificate spans for Office and PDF worker verification.

use serde::Serialize;

use crate::opc_signature_certificate::{self, CertificateInfo, CertificateMetadata};

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct EcdsaSignatureSpan<S> {
    pub coordinate_bytes: usize,
    pub bytes: S,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct CertificateMaterial<S> {
    info: CertificateMetadata,
    der: S,
    public_key: S,
    signed_certificate: S,
    certificate_signature: S,
    subject_name: S,
    issuer_name: S,
    ecdsa_signatures: Vec<EcdsaSignatureSpan<S>>,
}

/// Encode a certificate into the caller's bounded public material buffer.
/// Append errors leave the buffer owned by the caller for rollback.
pub fn encode<S, E>(
    certificate: &CertificateInfo,
    mut append: impl FnMut(&[u8]) -> Result<S, E>,
    failure: impl Fn(&str) -> E,
) -> Result<CertificateMaterial<S>, E> {
    let mut ecdsa_signatures = Vec::new();
    if certificate
        .certificate_signature_algorithm
        .starts_with("1.2.840.10045.4.")
    {
        for coordinate_bytes in [32, 48, 66] {
            if let Ok(raw) = opc_signature_certificate::ecdsa_der_to_raw(
                &certificate.certificate_signature,
                coordinate_bytes,
            ) {
                ecdsa_signatures.push(EcdsaSignatureSpan {
                    coordinate_bytes,
                    bytes: append(&raw)?,
                });
            }
        }
        if ecdsa_signatures.is_empty() {
            return Err(failure(
                "SIGNATURE_INVALID_CERTIFICATE: invalid DER ECDSA signature",
            ));
        }
    }
    Ok(CertificateMaterial {
        info: certificate.metadata().map_err(|error| failure(&error))?,
        der: append(&certificate.der)?,
        public_key: append(&certificate.subject_public_key_info)?,
        signed_certificate: append(&certificate.tbs_certificate)?,
        certificate_signature: append(&certificate.certificate_signature)?,
        subject_name: append(&certificate.subject_der)?,
        issuer_name: append(&certificate.issuer_der)?,
        ecdsa_signatures,
    })
}
