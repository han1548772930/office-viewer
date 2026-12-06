//! X.509 metadata and digest adapters for Office XML signatures.
//!
//! Reference: ONLYOFFICE DesktopEditor/xmlsec/src/src/Certificate_openssl.h,
//! CertificateCommon.cpp and OOXMLVerifier.cpp at
//! 17bd0351dd86be42e98382086938e18969a4e7ab. RustCrypto decodes DER; certificate
//! trust and cryptographic signature verification remain separate decisions.
//! No operating-system store, private key or network fetch is retained here.

use crate::opc_certificate_extensions::{self, CertificateExtensionFacts};
use crate::opc_signature_crl_scope;
use der::asn1::ObjectIdentifier;
use serde::{Deserialize, Serialize};
use x509_cert::Certificate;
use x509_cert::ext::pkix::{BasicConstraints, KeyUsage};

pub const CERTIFICATE_BYTE_LIMIT: usize = 256 * 1024;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum DigestAlgorithm {
    Sha1,
    Sha224,
    Sha256,
    Sha384,
    Sha512,
}

impl DigestAlgorithm {
    const CERTIFICATE_ID_ALGORITHMS: [Self; 5] = [
        Self::Sha1,
        Self::Sha224,
        Self::Sha256,
        Self::Sha384,
        Self::Sha512,
    ];

    pub(crate) fn from_oid(oid: &str) -> Option<Self> {
        match oid {
            "1.3.14.3.2.26" => Some(Self::Sha1),
            "2.16.840.1.101.3.4.2.4" => Some(Self::Sha224),
            "2.16.840.1.101.3.4.2.1" => Some(Self::Sha256),
            "2.16.840.1.101.3.4.2.2" => Some(Self::Sha384),
            "2.16.840.1.101.3.4.2.3" => Some(Self::Sha512),
            _ => None,
        }
    }

    pub(crate) fn name(self) -> &'static str {
        match self {
            Self::Sha1 => "SHA-1",
            Self::Sha224 => "SHA-224",
            Self::Sha256 => "SHA-256",
            Self::Sha384 => "SHA-384",
            Self::Sha512 => "SHA-512",
        }
    }

    pub(crate) fn byte_length(self) -> usize {
        match self {
            Self::Sha1 => 20,
            Self::Sha224 => 28,
            Self::Sha256 => 32,
            Self::Sha384 => 48,
            Self::Sha512 => 64,
        }
    }

    pub fn from_uri(uri: &str) -> Result<Self, String> {
        match uri {
            "http://www.w3.org/2000/09/xmldsig#sha1" => Ok(Self::Sha1),
            "http://www.w3.org/2001/04/xmldsig-more#sha224" => Ok(Self::Sha224),
            "http://www.w3.org/2001/04/xmlenc#sha256" => Ok(Self::Sha256),
            "http://www.w3.org/2001/04/xmldsig-more#sha384" => Ok(Self::Sha384),
            "http://www.w3.org/2001/04/xmlenc#sha512" => Ok(Self::Sha512),
            _ => Err(format!("SIGNATURE_UNSUPPORTED_ALGORITHM: {uri}")),
        }
    }

    pub fn digest(self, bytes: &[u8]) -> Vec<u8> {
        use sha2::Digest;
        match self {
            Self::Sha1 => sha1::Sha1::digest(bytes).to_vec(),
            Self::Sha224 => sha2::Sha224::digest(bytes).to_vec(),
            Self::Sha256 => sha2::Sha256::digest(bytes).to_vec(),
            Self::Sha384 => sha2::Sha384::digest(bytes).to_vec(),
            Self::Sha512 => sha2::Sha512::digest(bytes).to_vec(),
        }
    }

    pub(crate) fn digest_parts(
        self,
        parts: impl FnOnce(&mut dyn FnMut(&[u8])) -> Result<(), String>,
    ) -> Result<Vec<u8>, String> {
        use sha2::Digest;
        fn collect<D: Digest>(
            parts: impl FnOnce(&mut dyn FnMut(&[u8])) -> Result<(), String>,
        ) -> Result<Vec<u8>, String> {
            let mut state = D::new();
            parts(&mut |bytes| state.update(bytes))?;
            Ok(state.finalize().to_vec())
        }
        match self {
            Self::Sha1 => collect::<sha1::Sha1>(parts),
            Self::Sha224 => collect::<sha2::Sha224>(parts),
            Self::Sha256 => collect::<sha2::Sha256>(parts),
            Self::Sha384 => collect::<sha2::Sha384>(parts),
            Self::Sha512 => collect::<sha2::Sha512>(parts),
        }
    }
}

/// Bounded public certificate data. Valid DER and a matching private key do
/// not imply a trusted issuer or a currently valid certificate.
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct CertificateInfo {
    pub extensions: CertificateExtensionFacts,
    pub der: Vec<u8>,
    pub subject_public_key_info: Vec<u8>,
    #[serde(default)]
    pub ocsp_identity: Option<CertificateOcspIdentity>,
    pub tbs_certificate: Vec<u8>,
    pub certificate_signature: Vec<u8>,
    pub signature_algorithm_parameters: Option<Vec<u8>>,
    pub subject: String,
    pub issuer: String,
    pub subject_der: Vec<u8>,
    pub issuer_der: Vec<u8>,
    pub serial_number: String,
    pub fingerprint_sha256: String,
    pub public_key_algorithm: String,
    pub named_curve: Option<String>,
    pub certificate_signature_algorithm: String,
    pub not_before: u64,
    pub not_after: u64,
    pub digital_signature_allowed: bool,
    pub certificate_signing_allowed: bool,
    #[serde(default)]
    pub ocsp_signing_allowed: bool,
    #[serde(default)]
    pub crl_signing_allowed: bool,
    pub is_ca: bool,
    pub path_length_constraint: Option<u8>,
    pub critical_extensions: Vec<String>,
}

/// Nonbinary certificate metadata is a control DTO. SPKI, DER, TBS and the
/// certificate signature travel in one separately owned binary material buffer.
#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct CertificateMetadata {
    pub extensions: CertificateExtensionFacts,
    pub subject: String,
    pub issuer: String,
    pub subject_name_id: String,
    pub issuer_name_id: String,
    pub ocsp_identity: Option<CertificateOcspIdentity>,
    pub serial_number: String,
    pub fingerprint_sha256: String,
    pub public_key_algorithm: String,
    pub named_curve: Option<String>,
    pub certificate_signature_algorithm: String,
    pub verification_algorithm: Option<CertificateSignatureAlgorithm>,
    pub not_before: u64,
    pub not_after: u64,
    pub digital_signature_allowed: bool,
    pub certificate_signing_allowed: bool,
    pub ocsp_signing_allowed: bool,
    pub crl_signing_allowed: bool,
    pub is_ca: bool,
    pub path_length_constraint: Option<u8>,
    pub critical_extensions: Vec<String>,
}

/// Digests of the checked certificate's issuer Name and the subject public key bits.
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct CertificateOcspIdentity {
    pub issuer_names: Vec<String>,
    pub public_keys: Vec<String>,
}

fn ocsp_identity(issuer: &[u8], key: &[u8]) -> CertificateOcspIdentity {
    let hashes = |value: &[u8]| {
        DigestAlgorithm::CERTIFICATE_ID_ALGORITHMS
            .into_iter()
            .map(|algorithm| hex(&algorithm.digest(value)))
            .collect()
    };
    CertificateOcspIdentity {
        issuer_names: hashes(issuer),
        public_keys: hashes(key),
    }
}

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct CertificateSignatureAlgorithm {
    pub name: String,
    pub hash: String,
    pub salt_length: Option<u32>,
    pub mask_hash: Option<String>,
}

pub(crate) fn cms_rsa_algorithm(hash: &str) -> CertificateSignatureAlgorithm {
    CertificateSignatureAlgorithm {
        name: "RSASSA-PKCS1-v1_5".into(),
        hash: hash.into(),
        salt_length: None,
        mask_hash: None,
    }
}

impl CertificateInfo {
    /// Expose certificate facts without making a trust or signature decision.
    pub fn metadata(&self) -> Result<CertificateMetadata, String> {
        Ok(CertificateMetadata {
            extensions: self.extensions.clone(),
            subject: self.subject.clone(),
            issuer: self.issuer.clone(),
            subject_name_id: opc_signature_crl_scope::name_id(&self.subject_der),
            issuer_name_id: opc_signature_crl_scope::name_id(&self.issuer_der),
            ocsp_identity: self.ocsp_identity.clone(),
            serial_number: self.serial_number.clone(),
            fingerprint_sha256: self.fingerprint_sha256.clone(),
            public_key_algorithm: self.public_key_algorithm.clone(),
            named_curve: self.named_curve.clone(),
            certificate_signature_algorithm: self.certificate_signature_algorithm.clone(),
            verification_algorithm: certificate_verification_algorithm(
                &self.certificate_signature_algorithm,
                self.signature_algorithm_parameters.as_deref(),
            )?,
            not_before: self.not_before,
            not_after: self.not_after,
            digital_signature_allowed: self.digital_signature_allowed,
            certificate_signing_allowed: self.certificate_signing_allowed,
            ocsp_signing_allowed: self.ocsp_signing_allowed,
            crl_signing_allowed: self.crl_signing_allowed,
            is_ca: self.is_ca,
            path_length_constraint: self.path_length_constraint,
            critical_extensions: self.critical_extensions.clone(),
        })
    }
}

#[derive(der::Sequence)]
struct RsaPssParameters {
    #[asn1(context_specific = "0", tag_mode = "EXPLICIT", optional = "true")]
    hash: Option<x509_cert::spki::AlgorithmIdentifierOwned>,
    #[asn1(context_specific = "1", tag_mode = "EXPLICIT", optional = "true")]
    mask: Option<x509_cert::spki::AlgorithmIdentifierOwned>,
    #[asn1(context_specific = "2", tag_mode = "EXPLICIT", optional = "true")]
    salt_length: Option<u32>,
    #[asn1(context_specific = "3", tag_mode = "EXPLICIT", optional = "true")]
    trailer_field: Option<u32>,
}

fn hash_oid(oid: &str) -> Result<&'static str, String> {
    match oid {
        "1.3.14.3.2.26" => Ok("SHA-1"),
        "2.16.840.1.101.3.4.2.4" => Ok("SHA-224"),
        "2.16.840.1.101.3.4.2.1" => Ok("SHA-256"),
        "2.16.840.1.101.3.4.2.2" => Ok("SHA-384"),
        "2.16.840.1.101.3.4.2.3" => Ok("SHA-512"),
        _ => Err(format!(
            "SIGNATURE_UNSUPPORTED_ALGORITHM: certificate hash {oid}"
        )),
    }
}

/// Interpret the certificate's actual signature algorithm. RSA-PSS defaults
/// and MGF hash remain explicit, rather than being guessed from the public key.
pub fn certificate_verification_algorithm(
    oid: &str,
    parameters: Option<&[u8]>,
) -> Result<Option<CertificateSignatureAlgorithm>, String> {
    use der::Decode;
    let (name, hash) = match oid {
        "1.2.840.113549.1.1.5" => ("RSASSA-PKCS1-v1_5", "SHA-1"),
        "1.2.840.113549.1.1.14" => ("RSASSA-PKCS1-v1_5", "SHA-224"),
        "1.2.840.113549.1.1.11" => ("RSASSA-PKCS1-v1_5", "SHA-256"),
        "1.2.840.113549.1.1.12" => ("RSASSA-PKCS1-v1_5", "SHA-384"),
        "1.2.840.113549.1.1.13" => ("RSASSA-PKCS1-v1_5", "SHA-512"),
        "1.2.840.10045.4.1" => ("ECDSA", "SHA-1"),
        "1.2.840.10045.4.3.1" => ("ECDSA", "SHA-224"),
        "1.2.840.10045.4.3.2" => ("ECDSA", "SHA-256"),
        "1.2.840.10045.4.3.3" => ("ECDSA", "SHA-384"),
        "1.2.840.10045.4.3.4" => ("ECDSA", "SHA-512"),
        "1.2.840.113549.1.1.10" => {
            let parsed =
                RsaPssParameters::from_der(parameters.unwrap_or(&[0x30, 0])).map_err(|error| {
                    format!("SIGNATURE_INVALID_CERTIFICATE: RSA-PSS parameters: {error}")
                })?;
            if parsed.trailer_field.unwrap_or(1) != 1 {
                return Err("SIGNATURE_UNSUPPORTED_ALGORITHM: RSA-PSS trailer field".into());
            }
            let hash = parsed
                .hash
                .as_ref()
                .map(|hash| hash_oid(&hash.oid.to_string()))
                .transpose()?
                .unwrap_or("SHA-1");
            let mask_hash = if let Some(mask) = parsed.mask {
                if mask.oid.to_string() != "1.2.840.113549.1.1.8" {
                    return Err("SIGNATURE_UNSUPPORTED_ALGORITHM: RSA-PSS mask generation".into());
                }
                let hash = mask
                    .parameters
                    .ok_or("SIGNATURE_INVALID_CERTIFICATE: missing MGF1 parameters")?
                    .decode_as::<x509_cert::spki::AlgorithmIdentifierOwned>()
                    .map_err(|error| format!("SIGNATURE_INVALID_CERTIFICATE: {error}"))?;
                hash_oid(&hash.oid.to_string())?
            } else {
                "SHA-1"
            };
            return Ok(Some(CertificateSignatureAlgorithm {
                name: "RSA-PSS".into(),
                hash: hash.into(),
                mask_hash: Some(mask_hash.into()),
                salt_length: Some(parsed.salt_length.unwrap_or(20)),
            }));
        }
        _ => return Ok(None),
    };
    if name == "ECDSA" && parameters.is_some()
        || name != "ECDSA" && parameters.is_some_and(|bytes| bytes != [0x05, 0])
    {
        return Err(
            "SIGNATURE_INVALID_CERTIFICATE: unexpected certificate signature parameters".into(),
        );
    }
    Ok(Some(CertificateSignatureAlgorithm {
        name: name.into(),
        hash: hash.into(),
        salt_length: None,
        mask_hash: None,
    }))
}

pub fn hex(bytes: &[u8]) -> String {
    use std::fmt::Write;
    let mut result = String::with_capacity(bytes.len().saturating_mul(2));
    for byte in bytes {
        let _ = write!(result, "{byte:02x}");
    }
    result
}

/// Decode one DER or PEM certificate and expose the exact DER signed region.
/// Multiple PEM certificates use parse_certificate_chain rather than silently
/// selecting an unrelated first certificate.
pub fn parse_certificate(input: &[u8]) -> Result<CertificateInfo, String> {
    use der::{Decode, DecodePem, Encode};
    if input.is_empty() || input.len() > CERTIFICATE_BYTE_LIMIT {
        return Err("SIGNATURE_INVALID_CERTIFICATE: certificate exceeds its byte budget".into());
    }
    let certificate = if input.starts_with(b"-----BEGIN") {
        Certificate::from_pem(input)
    } else {
        Certificate::from_der(input)
    }
    .map_err(|error| format!("SIGNATURE_INVALID_CERTIFICATE: {error}"))?;
    let tbs = &certificate.tbs_certificate;
    if tbs.signature != certificate.signature_algorithm {
        return Err(
            "SIGNATURE_INVALID_CERTIFICATE: inner and outer signature algorithms disagree".into(),
        );
    }
    let not_before = tbs.validity.not_before.to_unix_duration().as_secs();
    let not_after = tbs.validity.not_after.to_unix_duration().as_secs();
    if not_before > not_after {
        return Err("SIGNATURE_INVALID_CERTIFICATE: invalid certificate validity interval".into());
    }
    let usage = tbs
        .get::<KeyUsage>()
        .map_err(|error| format!("SIGNATURE_INVALID_CERTIFICATE: {error}"))?;
    let constraints = tbs
        .get::<BasicConstraints>()
        .map_err(|error| format!("SIGNATURE_INVALID_CERTIFICATE: {error}"))?;
    let public_key = &tbs.subject_public_key_info;
    let named_curve = if public_key.algorithm.oid.to_string() == "1.2.840.10045.2.1" {
        public_key
            .algorithm
            .parameters
            .as_ref()
            .map(|parameters| {
                parameters
                    .decode_as::<ObjectIdentifier>()
                    .map(|oid| oid.to_string())
                    .map_err(|error| format!("SIGNATURE_INVALID_CERTIFICATE: {error}"))
            })
            .transpose()?
    } else {
        None
    };
    let der = certificate
        .to_der()
        .map_err(|error| format!("SIGNATURE_INVALID_CERTIFICATE: {error}"))?;
    let certificate_signature = certificate
        .signature
        .as_bytes()
        .ok_or("SIGNATURE_INVALID_CERTIFICATE: certificate signature has unused bits")?
        .to_vec();
    let issuer_der = tbs.issuer.to_der().map_err(|error| error.to_string())?;
    let identity = public_key
        .subject_public_key
        .as_bytes()
        .map(|bytes| ocsp_identity(&issuer_der, bytes));
    let info = CertificateInfo {
        extensions: opc_certificate_extensions::read(tbs)?,
        subject_public_key_info: public_key.to_der().map_err(|error| error.to_string())?,
        ocsp_identity: identity,
        tbs_certificate: tbs.to_der().map_err(|error| error.to_string())?,
        certificate_signature,
        signature_algorithm_parameters: certificate
            .signature_algorithm
            .parameters
            .as_ref()
            .map(Encode::to_der)
            .transpose()
            .map_err(|error| error.to_string())?,
        subject: tbs.subject.to_string(),
        issuer: tbs.issuer.to_string(),
        subject_der: tbs.subject.to_der().map_err(|error| error.to_string())?,
        issuer_der,
        serial_number: hex(tbs.serial_number.as_bytes()),
        fingerprint_sha256: hex(&DigestAlgorithm::Sha256.digest(&der)),
        public_key_algorithm: public_key.algorithm.oid.to_string(),
        named_curve,
        certificate_signature_algorithm: certificate.signature_algorithm.oid.to_string(),
        not_before,
        not_after,
        digital_signature_allowed: usage
            .as_ref()
            .is_none_or(|(_, usage)| usage.digital_signature() || usage.non_repudiation()),
        certificate_signing_allowed: usage
            .as_ref()
            .is_none_or(|(_, usage)| usage.key_cert_sign()),
        ocsp_signing_allowed: usage
            .as_ref()
            .is_none_or(|(_, usage)| usage.digital_signature()),
        crl_signing_allowed: usage.as_ref().is_none_or(|(_, usage)| usage.crl_sign()),
        is_ca: constraints
            .as_ref()
            .is_some_and(|(_, constraints)| constraints.ca),
        path_length_constraint: constraints
            .as_ref()
            .and_then(|(_, constraints)| constraints.path_len_constraint),
        critical_extensions: tbs
            .extensions
            .as_ref()
            .into_iter()
            .flatten()
            .filter(|extension| extension.critical)
            .map(|extension| extension.extn_id.to_string())
            .collect(),
        der,
    };
    Ok(info)
}

pub fn parse_certificate_chain(input: &[u8]) -> Result<Vec<CertificateInfo>, String> {
    use der::Encode;
    if !input.starts_with(b"-----BEGIN") {
        return Ok(vec![parse_certificate(input)?]);
    }
    if input.len() > CERTIFICATE_BYTE_LIMIT {
        return Err("SIGNATURE_INVALID_CERTIFICATE: chain exceeds its byte budget".into());
    }
    let chain = Certificate::load_pem_chain(input)
        .map_err(|error| format!("SIGNATURE_INVALID_CERTIFICATE: {error}"))?;
    if chain.is_empty() || chain.len() > 32 {
        return Err("SIGNATURE_INVALID_CERTIFICATE: chain length is outside its budget".into());
    }
    chain
        .into_iter()
        .map(|certificate| {
            parse_certificate(&certificate.to_der().map_err(|error| error.to_string())?)
        })
        .collect()
}

/// Certificates carry ECDSA signatures as DER INTEGER pairs, whereas XMLDSIG
/// and WebCrypto use fixed-width r || s. Reject truncated/noncanonical values.
pub fn ecdsa_der_to_raw(input: &[u8], coordinate_bytes: usize) -> Result<Vec<u8>, String> {
    fn length(input: &[u8], cursor: &mut usize) -> Result<usize, String> {
        let first = *input
            .get(*cursor)
            .ok_or("SIGNATURE_INVALID_CERTIFICATE: missing DER length")?;
        *cursor += 1;
        if first < 128 {
            return Ok(first as usize);
        }
        let count = (first & 127) as usize;
        if count == 0 || count > 2 {
            return Err("SIGNATURE_INVALID_CERTIFICATE: invalid ECDSA DER length".into());
        }
        let mut value = 0_usize;
        for _ in 0..count {
            let byte = *input
                .get(*cursor)
                .ok_or("SIGNATURE_INVALID_CERTIFICATE: truncated DER length")?;
            *cursor += 1;
            value = value * 256 + byte as usize;
        }
        if value < 128 {
            return Err("SIGNATURE_INVALID_CERTIFICATE: noncanonical DER length".into());
        }
        Ok(value)
    }
    if !matches!(coordinate_bytes, 32 | 48 | 66) || input.first() != Some(&0x30) {
        return Err("SIGNATURE_INVALID_CERTIFICATE: invalid ECDSA signature".into());
    }
    let mut cursor = 1;
    let size = length(input, &mut cursor)?;
    if cursor.checked_add(size) != Some(input.len()) {
        return Err("SIGNATURE_INVALID_CERTIFICATE: ECDSA sequence size mismatch".into());
    }
    let mut result = vec![0; coordinate_bytes * 2];
    for index in 0..2 {
        if input.get(cursor) != Some(&0x02) {
            return Err("SIGNATURE_INVALID_CERTIFICATE: ECDSA component is not an INTEGER".into());
        }
        cursor += 1;
        let size = length(input, &mut cursor)?;
        let end = cursor
            .checked_add(size)
            .ok_or("SIGNATURE_INVALID_CERTIFICATE: ECDSA length overflow")?;
        let value = input
            .get(cursor..end)
            .ok_or("SIGNATURE_INVALID_CERTIFICATE: truncated ECDSA integer")?;
        cursor = end;
        if value.is_empty()
            || value[0] & 128 != 0
            || value.len() > 1 && value[0] == 0 && value[1] & 128 == 0
        {
            return Err("SIGNATURE_INVALID_CERTIFICATE: invalid DER INTEGER encoding".into());
        }
        let value = if value.len() > 1 && value[0] == 0 {
            &value[1..]
        } else {
            value
        };
        if value.len() > coordinate_bytes {
            return Err("SIGNATURE_INVALID_CERTIFICATE: ECDSA component exceeds curve size".into());
        }
        let offset = (index + 1) * coordinate_bytes - value.len();
        result[offset..offset + value.len()].copy_from_slice(value);
    }
    if cursor != input.len() {
        return Err("SIGNATURE_INVALID_CERTIFICATE: trailing ECDSA data".into());
    }
    Ok(result)
}
