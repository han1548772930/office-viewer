//! Typed X509 constraints used by Office signature verification.
//! ONLYOFFICE delegates this to X509_verify_cert; our Worker verifies the same
//! certificate facts without an OS certificate store. EKU document purposes
//! follow RFC 9336 and Microsoft's Document Signing certificate profile.
use std::collections::BTreeSet;

use serde::{Deserialize, Serialize};
use x509_cert::TbsCertificate;
use x509_cert::ext::pkix::name::GeneralName;
use x509_cert::ext::pkix::{
    AuthorityKeyIdentifier, ExtendedKeyUsage, IssuerAltName, PrivateKeyUsagePeriod, SubjectAltName,
    SubjectKeyIdentifier,
};

use crate::opc_signature_certificate;
use crate::opc_signature_crl_scope;
pub use crate::opc_signature_crl_scope::CertificateCrlDistributionPoint;

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct CertificateExtensionFacts {
    pub subject_key_id: Option<String>,
    pub authority_key_id: Option<String>,
    pub authority_serial: Option<String>,
    pub authority_issuers: Vec<String>,
    pub extended_key_usage: Option<Vec<String>>,
    #[serde(default)]
    pub crl_distribution_points: Vec<CertificateCrlDistributionPoint>,
    #[serde(default)]
    pub ocsp_no_check: bool,
    pub private_key_not_before: Option<u64>,
    pub private_key_not_after: Option<u64>,
    pub handled_critical: Vec<String>,
    pub unsupported_constraints: Vec<String>,
}

fn invalid() -> String {
    "SIGNATURE_INVALID_CERTIFICATE: malformed or duplicate X509 extension".into()
}

/// Reject duplicate extensions, including noncritical ones. Extension values
/// are decoded before listing them as handled; unfamiliar path constraints
/// cannot be treated as unrestricted simply because their critical flag is off.
pub fn read(tbs: &TbsCertificate) -> Result<CertificateExtensionFacts, String> {
    let mut ids = BTreeSet::new();
    if let Some(extensions) = &tbs.extensions {
        if extensions.len() > 64 {
            return Err(invalid());
        }
        for extension in extensions {
            if !ids.insert(extension.extn_id.to_string()) {
                return Err(invalid());
            }
        }
    }
    let subject = tbs.get::<SubjectKeyIdentifier>().map_err(|_| invalid())?;
    let authority = tbs.get::<AuthorityKeyIdentifier>().map_err(|_| invalid())?;
    let extended = tbs.get::<ExtendedKeyUsage>().map_err(|_| invalid())?;
    let period = tbs.get::<PrivateKeyUsagePeriod>().map_err(|_| invalid())?;
    let subject_names = tbs.get::<SubjectAltName>().map_err(|_| invalid())?;
    let issuer_names = tbs.get::<IssuerAltName>().map_err(|_| invalid())?;
    let no_check_oid = "1.3.6.1.5.5.7.48.1.5";
    let no_check = tbs
        .extensions
        .as_ref()
        .into_iter()
        .flatten()
        .find(|extension| extension.extn_id.to_string() == no_check_oid);
    if no_check.is_some_and(|extension| extension.extn_value.as_bytes() != [0x05, 0x00]) {
        return Err(invalid());
    }
    if subject
        .as_ref()
        .is_some_and(|(_, value)| value.0.as_bytes().is_empty() || value.0.as_bytes().len() > 128)
        || extended
            .as_ref()
            .is_some_and(|(_, value)| value.0.is_empty() || value.0.len() > 64)
        || subject_names
            .as_ref()
            .is_some_and(|(_, value)| value.0.is_empty() || value.0.len() > 256)
        || issuer_names
            .as_ref()
            .is_some_and(|(_, value)| value.0.is_empty() || value.0.len() > 256)
    {
        return Err(invalid());
    }
    let mut result = CertificateExtensionFacts {
        subject_key_id: subject
            .as_ref()
            .map(|(_, value)| opc_signature_certificate::hex(value.0.as_bytes())),
        authority_key_id: None,
        authority_serial: None,
        authority_issuers: Vec::new(),
        extended_key_usage: extended
            .map(|(_, value)| value.0.iter().map(ToString::to_string).collect()),
        crl_distribution_points: opc_signature_crl_scope::certificate_points(tbs)
            .map_err(|_| invalid())?,
        ocsp_no_check: no_check.is_some(),
        private_key_not_before: period
            .as_ref()
            .and_then(|(_, value)| value.not_before)
            .map(|time| time.to_unix_duration().as_secs()),
        private_key_not_after: period
            .as_ref()
            .and_then(|(_, value)| value.not_after)
            .map(|time| time.to_unix_duration().as_secs()),
        handled_critical: vec!["2.5.29.15".into(), "2.5.29.19".into()],
        unsupported_constraints: Vec::new(),
    };
    if let Some((_, value)) = authority {
        if value
            .key_identifier
            .as_ref()
            .is_some_and(|value| value.as_bytes().is_empty() || value.as_bytes().len() > 128)
            || value.authority_cert_issuer.is_some() != value.authority_cert_serial_number.is_some()
        {
            return Err(invalid());
        }
        result.authority_key_id = value
            .key_identifier
            .map(|value| opc_signature_certificate::hex(value.as_bytes()));
        result.authority_serial = value
            .authority_cert_serial_number
            .map(|value| opc_signature_certificate::hex(value.as_bytes()));
        if let Some(names) = value.authority_cert_issuer {
            if names.is_empty() || names.len() > 256 {
                return Err(invalid());
            }
            for name in names {
                match name {
                    GeneralName::DirectoryName(name) => {
                        result.authority_issuers.push(name.to_string())
                    }
                    _ => result.unsupported_constraints.push("2.5.29.35".into()),
                }
            }
        }
    }
    if period.is_some()
        && result.private_key_not_before.is_none()
        && result.private_key_not_after.is_none()
        || result
            .private_key_not_before
            .zip(result.private_key_not_after)
            .is_some_and(|(before, after)| before > after)
    {
        return Err(invalid());
    }
    for oid in [
        "2.5.29.14",
        "2.5.29.35",
        "2.5.29.37",
        "2.5.29.16",
        "2.5.29.17",
        "2.5.29.18",
        "2.5.29.31",
        no_check_oid,
    ] {
        if ids.contains(oid) {
            result.handled_critical.push(oid.into());
        }
    }
    for oid in [
        "2.5.29.30",
        "2.5.29.33",
        "2.5.29.36",
        "2.5.29.54",
        "1.3.6.1.4.1.311.21.10",
    ] {
        if ids.contains(oid) {
            result.unsupported_constraints.push(oid.into());
        }
    }
    Ok(result)
}
