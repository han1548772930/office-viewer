//! Common distribution point and reason handling for RFC 5280 CRLs.

use der::Encode;
use serde::{Deserialize, Serialize};
use x509_cert::TbsCertificate;
use x509_cert::ext::pkix::CrlDistributionPoints;
use x509_cert::ext::pkix::crl::dp::ReasonFlags;
use x509_cert::ext::pkix::name::{DistributionPointName, GeneralName};
use x509_cert::name::Name;

use crate::opc_signature_certificate::{self, DigestAlgorithm};

pub(crate) const ALL_REASONS: u16 = 0x1fe;

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct CertificateCrlDistributionPoint {
    pub names: Vec<String>,
    pub reasons: u16,
    pub direct: bool,
    #[serde(default)]
    pub issuer_names: Vec<String>,
}

pub(crate) fn reasons(value: Option<ReasonFlags>) -> Option<u16> {
    let bits = value.map_or(ALL_REASONS, ReasonFlags::bits);
    (bits != 0 && bits & !ALL_REASONS == 0).then_some(bits)
}

pub(crate) fn normalized_names(
    point: Option<DistributionPointName>,
    issuer: &Name,
) -> Result<Vec<String>, &'static str> {
    let names = match point {
        None => return Ok(Vec::new()),
        Some(DistributionPointName::FullName(names)) => names,
        Some(DistributionPointName::NameRelativeToCRLIssuer(relative)) => {
            let mut name = issuer.clone();
            name.0.push(relative);
            vec![GeneralName::DirectoryName(name)]
        }
    };
    general_names(&names)
}

fn general_names(names: &[GeneralName]) -> Result<Vec<String>, &'static str> {
    if names.is_empty() || names.len() > 32 {
        return Err("invalid distribution point name count");
    }
    let mut encoded = Vec::with_capacity(names.len());
    for name in names {
        let bytes = name
            .to_der()
            .map_err(|_| "invalid distribution point name")?;
        if bytes.len() > 1024 {
            return Err("distribution point name size");
        }
        encoded.push(opc_signature_certificate::hex(&bytes));
    }
    encoded.sort();
    encoded.dedup();
    Ok(encoded)
}

pub(crate) fn name_id(der: &[u8]) -> String {
    opc_signature_certificate::hex(&DigestAlgorithm::Sha256.digest(der))
}

pub(crate) fn issuer_ids(names: &[GeneralName]) -> Result<Vec<String>, &'static str> {
    if names.is_empty() || names.len() > 8 {
        return Err("invalid CRL issuer name count");
    }
    let mut ids = Vec::new();
    for name in names {
        if let GeneralName::DirectoryName(name) = name {
            let der = name
                .to_der()
                .map_err(|_| "invalid CRL issuer directory name")?;
            ids.push(name_id(&der));
        }
    }
    ids.sort();
    ids.dedup();
    if ids.is_empty() {
        return Err("a CRL issuer directory name is required");
    }
    Ok(ids)
}

pub(crate) fn certificate_points(
    tbs: &TbsCertificate,
) -> Result<Vec<CertificateCrlDistributionPoint>, &'static str> {
    let Some((_, points)) = tbs
        .get::<CrlDistributionPoints>()
        .map_err(|_| "invalid CRL distribution points")?
    else {
        return Ok(Vec::new());
    };
    if points.0.is_empty() || points.0.len() > 32 {
        return Err("invalid CRL distribution point count");
    }
    let mut result = Vec::with_capacity(points.0.len());
    for point in points.0 {
        if point.distribution_point.is_none() && point.crl_issuer.is_none()
            || point
                .crl_issuer
                .as_ref()
                .is_some_and(|issuers| issuers.is_empty() || issuers.len() > 32)
        {
            return Err("missing CRL distribution point or issuer");
        }
        let (names, issuer_names) = if let Some(issuer) = &point.crl_issuer {
            let names = match point.distribution_point {
                None => general_names(issuer)?,
                Some(name @ DistributionPointName::FullName(_)) => {
                    normalized_names(Some(name), &tbs.issuer)?
                }
                Some(relative) => match issuer.as_slice() {
                    [GeneralName::DirectoryName(directory)] => {
                        normalized_names(Some(relative), directory)?
                    }
                    _ => return Err("ambiguous relative CRL distribution point"),
                },
            };
            (names, issuer_ids(issuer)?)
        } else {
            (
                normalized_names(point.distribution_point, &tbs.issuer)?,
                Vec::new(),
            )
        };
        result.push(CertificateCrlDistributionPoint {
            names,
            reasons: reasons(point.reasons).ok_or("invalid CRL distribution point reasons")?,
            direct: issuer_names.is_empty(),
            issuer_names,
        });
    }
    Ok(result)
}
