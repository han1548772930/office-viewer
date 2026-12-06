//! Bounded PKCS#12 import following ONLYOFFICE Certificate_openssl.h LoadKey.
//! Borrowed DER values never duplicate plaintext bags. Decrypted safes and keys
//! are zeroizing owners; public certificate bytes are the only serialized data.
use der::asn1::{AnyRef, BmpString, ObjectIdentifier, OctetStringRef};
use der::{Decode, Encode, Reader, Sequence, SliceReader, Tag, Tagged};
use pkcs8::{AlgorithmIdentifierRef, PrivateKeyInfo};
use zeroize::Zeroizing;

use crate::office_signature_pkcs12_crypto as crypto;
use crate::office_signature_private_key;

pub const MAX_PFX_BYTES: usize = 1024 * 1024;
const DATA: ObjectIdentifier = ObjectIdentifier::new_unwrap("1.2.840.113549.1.7.1");
const ENCRYPTED: ObjectIdentifier = ObjectIdentifier::new_unwrap("1.2.840.113549.1.7.6");

#[derive(Sequence)]
struct ContentInfo<'a> {
    kind: ObjectIdentifier,
    #[asn1(context_specific = "0", tag_mode = "EXPLICIT")]
    value: AnyRef<'a>,
}
#[derive(Sequence)]
struct Pfx<'a> {
    version: u32,
    auth_safe: ContentInfo<'a>,
    mac: Option<MacData<'a>>,
}
#[derive(Sequence)]
struct DigestInfo<'a> {
    algorithm: AlgorithmIdentifierRef<'a>,
    digest: OctetStringRef<'a>,
}
#[derive(Sequence)]
struct MacData<'a> {
    digest: DigestInfo<'a>,
    salt: OctetStringRef<'a>,
    #[asn1(default = "default_iterations")]
    iterations: u32,
}
fn default_iterations() -> u32 {
    1
}
#[derive(Sequence)]
struct SafeBag<'a> {
    kind: ObjectIdentifier,
    #[asn1(context_specific = "0", tag_mode = "EXPLICIT")]
    value: AnyRef<'a>,
    attributes: Option<AnyRef<'a>>,
}
#[derive(Sequence)]
struct Attribute<'a> {
    kind: ObjectIdentifier,
    values: AnyRef<'a>,
}
#[derive(Sequence)]
struct CertificateBag<'a> {
    kind: ObjectIdentifier,
    #[asn1(context_specific = "0", tag_mode = "EXPLICIT")]
    bytes: OctetStringRef<'a>,
}
#[derive(Sequence)]
struct EncryptedContent<'a> {
    kind: ObjectIdentifier,
    algorithm: AlgorithmIdentifierRef<'a>,
    #[asn1(context_specific = "0", tag_mode = "IMPLICIT")]
    bytes: OctetStringRef<'a>,
}
#[derive(Sequence)]
struct EncryptedData<'a> {
    version: u32,
    content: EncryptedContent<'a>,
}
#[derive(Sequence)]
struct EncryptedKey<'a> {
    algorithm: AlgorithmIdentifierRef<'a>,
    bytes: OctetStringRef<'a>,
}

/// Private material is intentionally neither Clone, Debug nor Serialize.
pub struct Pkcs12Material {
    keys: Vec<Zeroizing<Vec<u8>>>,
    names: Vec<String>,
    certificates: Vec<Vec<u8>>,
    mac_verified: bool,
    working_bytes: usize,
}
impl Pkcs12Material {
    pub fn key(&self, index: usize) -> Option<&[u8]> {
        self.keys.get(index).map(|key| key.as_slice())
    }
    pub fn names(&self) -> &[String] {
        &self.names
    }
    pub fn certificates(&self) -> &[Vec<u8>] {
        &self.certificates
    }
    pub fn mac_verified(&self) -> bool {
        self.mac_verified
    }
    pub fn working_bytes(&self) -> usize {
        self.working_bytes
    }
}

fn sequence_reader(value: AnyRef<'_>, tag: Tag) -> Result<SliceReader<'_>, String> {
    if value.tag() != tag {
        return Err(crypto::invalid());
    }
    SliceReader::new(value.value()).map_err(|_| crypto::invalid())
}
fn friendly_name(attributes: Option<AnyRef<'_>>) -> Result<String, String> {
    let Some(attributes) = attributes else {
        return Ok(String::new());
    };
    let mut reader = sequence_reader(attributes, Tag::Set)?;
    let mut name = String::new();
    let mut count = 0;
    while !reader.is_finished() {
        count += 1;
        if count > 64 {
            return Err(crypto::budget());
        }
        let attr: Attribute<'_> = reader.decode().map_err(|_| crypto::invalid())?;
        if attr.values.tag() != Tag::Set {
            return Err(crypto::invalid());
        }
        if attr.kind.to_string() == "1.2.840.113549.1.9.20" {
            if attr.values.value().len() > 2048 {
                return Err(crypto::budget());
            }
            let text = BmpString::from_der(attr.values.value()).map_err(|_| crypto::invalid())?;
            name = text.to_string();
        }
    }
    Ok(name)
}

struct Importer<'a> {
    utf8: &'a [u8],
    utf16: &'a [u8],
    work: crypto::WorkBudget,
    material: Pkcs12Material,
    bags: usize,
}
impl Importer<'_> {
    fn safe(&mut self, value: AnyRef<'_>, depth: usize) -> Result<(), String> {
        if depth > 8 {
            return Err(crypto::budget());
        }
        let mut reader = sequence_reader(value, Tag::Sequence)?;
        while !reader.is_finished() {
            self.bags += 1;
            if self.bags > 128 {
                return Err(crypto::budget());
            }
            let bag: SafeBag<'_> = reader.decode().map_err(|_| crypto::invalid())?;
            let name = friendly_name(bag.attributes)?;
            match bag.kind.to_string().as_str() {
                "1.2.840.113549.1.12.10.1.1" | "1.2.840.113549.1.12.10.1.2" => {
                    if self.material.keys.len() >= 16 {
                        return Err(crypto::budget());
                    }
                    let bytes = if bag.kind.to_string().ends_with(".2") {
                        let encrypted: EncryptedKey<'_> =
                            bag.value.decode_as().map_err(|_| crypto::invalid())?;
                        crypto::decrypt(
                            encrypted.algorithm,
                            encrypted.bytes.as_bytes(),
                            self.utf8,
                            self.utf16,
                            &mut self.work,
                        )?
                    } else {
                        Zeroizing::new(bag.value.to_der().map_err(|_| crypto::invalid())?)
                    };
                    if bytes.len() > office_signature_private_key::MAX_KEY_BYTES {
                        return Err(crypto::budget());
                    }
                    PrivateKeyInfo::from_der(&bytes).map_err(|_| crypto::invalid())?;
                    self.material.keys.push(bytes);
                    self.material.names.push(name);
                }
                "1.2.840.113549.1.12.10.1.3" => {
                    let certificate: CertificateBag<'_> =
                        bag.value.decode_as().map_err(|_| crypto::invalid())?;
                    if certificate.kind.to_string() != "1.2.840.113549.1.9.22.1" {
                        return Err(
                            "SIGNATURE_UNSUPPORTED_PFX_CERTIFICATE: non-X509 certificate bag"
                                .into(),
                        );
                    }
                    let bytes = certificate.bytes.as_bytes();
                    if bytes.is_empty() || bytes.len() > 256 * 1024 {
                        return Err(crypto::budget());
                    }
                    if !self
                        .material
                        .certificates
                        .iter()
                        .any(|value| value == bytes)
                    {
                        if self.material.certificates.len() >= 32 {
                            return Err(crypto::budget());
                        }
                        self.material.certificates.push(bytes.to_vec());
                    }
                }
                "1.2.840.113549.1.12.10.1.6" => self.safe(bag.value, depth + 1)?,
                // CRLs/secret bags are not signing identities. They are not
                // evidence of trust and never silently mark a certificate valid.
                "1.2.840.113549.1.12.10.1.4" | "1.2.840.113549.1.12.10.1.5" => {}
                _ => return Err("SIGNATURE_UNSUPPORTED_PFX_BAG: unknown safe bag".into()),
            }
        }
        Ok(())
    }
}

/// Imports keys and certificates, checking the MAC before decrypting bags.
/// Key/certificate matching is proven by WebCrypto before signing the package.
pub fn decode(
    input: &[u8],
    password: &[u8],
    maximum_working_bytes: usize,
) -> Result<Pkcs12Material, String> {
    if input.is_empty()
        || input.len() > MAX_PFX_BYTES
        || password.len() > office_signature_private_key::MAX_PASSWORD_BYTES
    {
        return Err(crypto::budget());
    }
    // The total of every decoded bag is bounded by the original archive. This
    // includes live encrypted/decrypted safes, retained keys, public DER/PEM,
    // metadata and UTF-16 password copies; KDF scratch receives the remainder.
    let base = input.len().saturating_mul(8).saturating_add(65536);
    let available = maximum_working_bytes
        .checked_sub(base)
        .ok_or_else(crypto::budget)?;
    let pfx = Pfx::from_der(input).map_err(|_| crypto::invalid())?;
    if pfx.version != 3 || pfx.auth_safe.kind != DATA {
        return Err(crypto::invalid());
    }
    let auth: OctetStringRef<'_> = pfx
        .auth_safe
        .value
        .decode_as()
        .map_err(|_| crypto::invalid())?;
    let mut utf16 = crypto::password_utf16(password)?;
    let mut work = crypto::WorkBudget::new(available);
    if let Some(mac) = &pfx.mac {
        let verified = crypto::verify_mac(
            mac.digest.algorithm,
            mac.digest.digest.as_bytes(),
            mac.salt.as_bytes(),
            mac.iterations,
            &utf16,
            auth.as_bytes(),
            &mut work,
        );
        if let Err(error) = verified {
            // OpenSSL distinguishes NULL and empty passwords in older files.
            if !password.is_empty() || !error.starts_with("SIGNATURE_KEY_PASSWORD:") {
                return Err(error);
            }
            utf16.fill(0);
            utf16.clear();
            crypto::verify_mac(
                mac.digest.algorithm,
                mac.digest.digest.as_bytes(),
                mac.salt.as_bytes(),
                mac.iterations,
                &utf16,
                auth.as_bytes(),
                &mut work,
            )?;
        }
    }
    let mut importer = Importer {
        utf8: password,
        utf16: &utf16,
        work,
        bags: 0,
        material: Pkcs12Material {
            keys: Vec::new(),
            names: Vec::new(),
            certificates: Vec::new(),
            mac_verified: pfx.mac.is_some(),
            working_bytes: base,
        },
    };
    let sequence = AnyRef::from_der(auth.as_bytes()).map_err(|_| crypto::invalid())?;
    let mut reader = sequence_reader(sequence, Tag::Sequence)?;
    let mut count = 0;
    while !reader.is_finished() {
        count += 1;
        if count > 32 {
            return Err(crypto::budget());
        }
        let info: ContentInfo<'_> = reader.decode().map_err(|_| crypto::invalid())?;
        if info.kind == DATA {
            let bytes: OctetStringRef<'_> =
                info.value.decode_as().map_err(|_| crypto::invalid())?;
            importer.safe(
                AnyRef::from_der(bytes.as_bytes()).map_err(|_| crypto::invalid())?,
                0,
            )?;
        } else if info.kind == ENCRYPTED {
            let encrypted: EncryptedData<'_> =
                info.value.decode_as().map_err(|_| crypto::invalid())?;
            if encrypted.version != 0 || encrypted.content.kind != DATA {
                return Err(crypto::invalid());
            }
            let clear = crypto::decrypt(
                encrypted.content.algorithm,
                encrypted.content.bytes.as_bytes(),
                password,
                &utf16,
                &mut importer.work,
            )?;
            importer.safe(AnyRef::from_der(&clear).map_err(|_| crypto::invalid())?, 0)?;
        } else {
            return Err("SIGNATURE_UNSUPPORTED_PFX_CONTENT: unsupported authenticated safe".into());
        }
    }
    if importer.material.keys.is_empty() || importer.material.certificates.is_empty() {
        return Err("SIGNATURE_INVALID_PFX: missing private key or X509 certificate".into());
    }
    importer.material.working_bytes += importer.work.peak;
    Ok(importer.material)
}

#[cfg(test)]
#[path = "office_signature_pkcs12_tests.rs"]
mod tests;
