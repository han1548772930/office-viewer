//! Password integrity and legacy PFX encryption used by ONLYOFFICE LoadKey.
//! Legacy ciphers are import-only. New signatures still use WebCrypto SHA-2.
use cbc::cipher::block_padding::Pkcs7;
use cbc::cipher::{BlockDecryptMut, KeyIvInit};
use der::Sequence;
use der::asn1::OctetStringRef;
use hmac::{Hmac, Mac};
use pkcs8::AlgorithmIdentifierRef;
use pkcs8::pkcs5::EncryptionScheme;
use pkcs12::kdf::{self, Pkcs12KeyType};
use sha1::Sha1;
use sha2::{Sha224, Sha256, Sha384, Sha512};
use zeroize::Zeroizing;

use crate::office_signature_private_key;

#[derive(Sequence)]
struct PbeParameters<'a> {
    salt: OctetStringRef<'a>,
    iterations: u32,
}

pub(crate) fn invalid() -> String {
    "SIGNATURE_INVALID_PFX: malformed or unsupported PKCS#12 structure".into()
}
pub(crate) fn budget() -> String {
    "SIGNATURE_KEY_BUDGET: PKCS#12 exceeds the work or memory budget".into()
}
pub(crate) fn password_error() -> String {
    "SIGNATURE_KEY_PASSWORD: PKCS#12 password or integrity check is invalid".into()
}

/// One budget covers all MAC, safe and private-key derivations in the archive.
pub(crate) struct WorkBudget {
    remaining: u64,
    pub memory: usize,
    pub peak: usize,
}
impl WorkBudget {
    pub fn new(memory: usize) -> Self {
        Self {
            remaining: 20_000_000,
            memory,
            peak: 0,
        }
    }
    fn reserve(&mut self, bytes: usize) -> Result<(), String> {
        if bytes > self.memory {
            return Err(budget());
        }
        self.peak = self.peak.max(bytes);
        Ok(())
    }
    pub fn charge(&mut self, rounds: u64) -> Result<(), String> {
        if rounds == 0 || rounds > 10_000_000 {
            return Err(budget());
        }
        self.remaining = self.remaining.checked_sub(rounds).ok_or_else(budget)?;
        Ok(())
    }
}

/// PFX passwords use big-endian UTF-16 including the trailing zero. Unlike BMP
/// strings, this preserves valid supplementary characters exported by OpenSSL.
pub(crate) fn password_utf16(password: &[u8]) -> Result<Zeroizing<Vec<u8>>, String> {
    let text = std::str::from_utf8(password).map_err(|_| invalid())?;
    if text.contains('\0') {
        return Err(invalid());
    }
    let mut output = Zeroizing::new(Vec::with_capacity(text.len() * 2 + 2));
    for unit in text.encode_utf16() {
        output.extend_from_slice(&unit.to_be_bytes());
    }
    output.extend_from_slice(&[0, 0]);
    Ok(output)
}

pub(crate) fn verify_mac(
    algorithm: AlgorithmIdentifierRef<'_>,
    digest: &[u8],
    salt: &[u8],
    iterations: u32,
    password: &[u8],
    data: &[u8],
    work: &mut WorkBudget,
) -> Result<(), String> {
    if salt.len() > 4096 || algorithm.parameters.is_some_and(|value| !value.is_null()) {
        return Err(invalid());
    }
    work.charge(u64::from(iterations))?;
    work.reserve(32768)?;
    // HMAC verification is constant time; no derived material enters an error.
    let valid = match algorithm.oid.to_string().as_str() {
        "1.3.14.3.2.26" => mac_sha1(password, salt, iterations, data, digest),
        "2.16.840.1.101.3.4.2.4" => mac_sha224(password, salt, iterations, data, digest),
        "2.16.840.1.101.3.4.2.1" => mac_sha256(password, salt, iterations, data, digest),
        "2.16.840.1.101.3.4.2.2" => mac_sha384(password, salt, iterations, data, digest),
        "2.16.840.1.101.3.4.2.3" => mac_sha512(password, salt, iterations, data, digest),
        _ => return Err("SIGNATURE_UNSUPPORTED_PFX_MAC: unknown MAC digest".into()),
    };
    if valid { Ok(()) } else { Err(password_error()) }
}

fn mac_sha1(password: &[u8], salt: &[u8], rounds: u32, data: &[u8], expected: &[u8]) -> bool {
    let key = Zeroizing::new(kdf::derive_key::<Sha1>(
        password,
        salt,
        Pkcs12KeyType::Mac,
        rounds as i32,
        20,
    ));
    let Ok(mut mac) = Hmac::<Sha1>::new_from_slice(&key) else {
        return false;
    };
    mac.update(data);
    mac.verify_slice(expected).is_ok()
}
fn mac_sha224(password: &[u8], salt: &[u8], rounds: u32, data: &[u8], expected: &[u8]) -> bool {
    let key = Zeroizing::new(kdf::derive_key::<Sha224>(
        password,
        salt,
        Pkcs12KeyType::Mac,
        rounds as i32,
        28,
    ));
    let Ok(mut mac) = Hmac::<Sha224>::new_from_slice(&key) else {
        return false;
    };
    mac.update(data);
    mac.verify_slice(expected).is_ok()
}
fn mac_sha256(password: &[u8], salt: &[u8], rounds: u32, data: &[u8], expected: &[u8]) -> bool {
    let key = Zeroizing::new(kdf::derive_key::<Sha256>(
        password,
        salt,
        Pkcs12KeyType::Mac,
        rounds as i32,
        32,
    ));
    let Ok(mut mac) = Hmac::<Sha256>::new_from_slice(&key) else {
        return false;
    };
    mac.update(data);
    mac.verify_slice(expected).is_ok()
}
fn mac_sha384(password: &[u8], salt: &[u8], rounds: u32, data: &[u8], expected: &[u8]) -> bool {
    let key = Zeroizing::new(kdf::derive_key::<Sha384>(
        password,
        salt,
        Pkcs12KeyType::Mac,
        rounds as i32,
        48,
    ));
    let Ok(mut mac) = Hmac::<Sha384>::new_from_slice(&key) else {
        return false;
    };
    mac.update(data);
    mac.verify_slice(expected).is_ok()
}
fn mac_sha512(password: &[u8], salt: &[u8], rounds: u32, data: &[u8], expected: &[u8]) -> bool {
    let key = Zeroizing::new(kdf::derive_key::<Sha512>(
        password,
        salt,
        Pkcs12KeyType::Mac,
        rounds as i32,
        64,
    ));
    let Ok(mut mac) = Hmac::<Sha512>::new_from_slice(&key) else {
        return false;
    };
    mac.update(data);
    mac.verify_slice(expected).is_ok()
}

pub(crate) fn decrypt(
    algorithm: AlgorithmIdentifierRef<'_>,
    input: &[u8],
    utf8: &[u8],
    utf16: &[u8],
    work: &mut WorkBudget,
) -> Result<Zeroizing<Vec<u8>>, String> {
    work.reserve(input.len().saturating_add(32768))?;
    if algorithm.oid.to_string() == "1.2.840.113549.1.5.13" {
        let scheme = EncryptionScheme::try_from(algorithm).map_err(|_| invalid())?;
        work.reserve(
            office_signature_private_key::kdf_memory(&scheme)?.saturating_add(input.len()),
        )?;
        let parameters = scheme.pbes2().ok_or_else(invalid)?;
        use pkcs8::pkcs5::pbes2::Kdf;
        let cost = match &parameters.kdf {
            Kdf::Pbkdf2(value) => u64::from(value.iteration_count),
            Kdf::Scrypt(value) => value
                .cost_parameter
                .saturating_mul(u64::from(value.block_size))
                .saturating_mul(u64::from(value.parallelization)),
            _ => return Err(invalid()),
        };
        work.charge(cost)?;
        let mut output = Zeroizing::new(input.to_vec());
        let size = scheme
            .decrypt_in_place(utf8, &mut output)
            .map_err(|_| password_error())?
            .len();
        output[size..].fill(0);
        output.truncate(size);
        return Ok(output);
    }
    let parameters: PbeParameters<'_> = algorithm
        .parameters
        .ok_or_else(invalid)?
        .decode_as()
        .map_err(|_| invalid())?;
    if parameters.salt.as_bytes().len() > 4096 {
        return Err(budget());
    }
    let oid = algorithm.oid.to_string();
    let (key_size, rounds) = match oid.as_str() {
        "1.2.840.113549.1.12.1.3" => (24, 3),
        "1.2.840.113549.1.12.1.4" => (16, 2),
        "1.2.840.113549.1.12.1.5" => (16, 2),
        "1.2.840.113549.1.12.1.6" => (5, 2),
        _ => return Err("SIGNATURE_UNSUPPORTED_KEY_ENCRYPTION: unsupported PKCS#12 cipher".into()),
    };
    work.charge(u64::from(parameters.iterations).saturating_mul(rounds))?;
    let salt = parameters.salt.as_bytes();
    let key = Zeroizing::new(kdf::derive_key::<Sha1>(
        utf16,
        salt,
        Pkcs12KeyType::EncryptionKey,
        parameters.iterations as i32,
        key_size,
    ));
    let iv = Zeroizing::new(kdf::derive_key::<Sha1>(
        utf16,
        salt,
        Pkcs12KeyType::Iv,
        parameters.iterations as i32,
        8,
    ));
    let mut output = Zeroizing::new(input.to_vec());
    let size = match oid.as_str() {
        "1.2.840.113549.1.12.1.3" => cbc::Decryptor::<des::TdesEde3>::new_from_slices(&key, &iv)
            .map_err(|_| invalid())?
            .decrypt_padded_mut::<Pkcs7>(&mut output)
            .map_err(|_| password_error())?
            .len(),
        "1.2.840.113549.1.12.1.4" => cbc::Decryptor::<des::TdesEde2>::new_from_slices(&key, &iv)
            .map_err(|_| invalid())?
            .decrypt_padded_mut::<Pkcs7>(&mut output)
            .map_err(|_| password_error())?
            .len(),
        _ => {
            use cbc::cipher::InnerIvInit;
            let cipher = rc2::Rc2::new_with_eff_key_len(&key, key_size * 8);
            cbc::Decryptor::inner_iv_slice_init(cipher, &iv)
                .map_err(|_| invalid())?
                .decrypt_padded_mut::<Pkcs7>(&mut output)
                .map_err(|_| password_error())?
                .len()
        }
    };
    output[size..].fill(0);
    output.truncate(size);
    Ok(output)
}
