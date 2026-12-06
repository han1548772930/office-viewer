//! ONLYOFFICE Certificate_openssl.h LoadKey semantics for encrypted PKCS#8.
//! ASN.1 and KDF parameters are checked before expensive work. Browser signing
//! remains WebCrypto-owned; no key or password is persisted in Office content.
use der::Decode;
use pkcs8::pkcs5::EncryptionScheme;
use pkcs8::pkcs5::pbes2::Kdf;
use pkcs8::{EncryptedPrivateKeyInfo, PrivateKeyInfo};
use zeroize::Zeroizing;

pub const MAX_KEY_BYTES: usize = 256 * 1024;
pub const MAX_PASSWORD_BYTES: usize = 4096;
const MAX_PBKDF2_ITERATIONS: u32 = 10_000_000;
const MAX_SCRYPT_WORK: u64 = 16 * 1024 * 1024;

/// A retained secret must never derive Debug/Serialize or leave the Worker.
pub struct PrivateKeyMaterial {
    bytes: Zeroizing<Vec<u8>>,
    encrypted: bool,
    working_bytes: usize,
}
impl PrivateKeyMaterial {
    pub fn as_bytes(&self) -> &[u8] {
        &self.bytes
    }
    pub fn encrypted(&self) -> bool {
        self.encrypted
    }
    pub fn working_bytes(&self) -> usize {
        self.working_bytes
    }
}

pub(crate) fn kdf_memory(scheme: &EncryptionScheme<'_>) -> Result<usize, String> {
    let EncryptionScheme::Pbes2(parameters) = scheme else {
        return Err(
            "SIGNATURE_UNSUPPORTED_KEY_ENCRYPTION: unsupported PKCS#8 encryption scheme".into(),
        );
    };
    match &parameters.kdf {
        Kdf::Pbkdf2(params) => {
            if params.iteration_count == 0
                || params.iteration_count > MAX_PBKDF2_ITERATIONS
                || params.salt.len() > 4096
            {
                return Err(
                    "SIGNATURE_KEY_BUDGET: PBKDF2 parameters exceed the work budget".into(),
                );
            }
            Ok(4096)
        }
        Kdf::Scrypt(params) => {
            let n = params.cost_parameter;
            let r = u64::from(params.block_size);
            let p = u64::from(params.parallelization);
            let work = n.checked_mul(r).and_then(|value| value.checked_mul(p));
            if n < 2
                || !n.is_power_of_two()
                || r == 0
                || p == 0
                || params.salt.len() > 4096
                || work.is_none_or(|value| value > MAX_SCRYPT_WORK)
            {
                return Err(
                    "SIGNATURE_KEY_BUDGET: scrypt parameters exceed the work budget".into(),
                );
            }
            // scrypt owns V (128*r*N), B (128*r*p), T (128*r), plus bounded
            // Salsa/PBKDF scratch. Include each simultaneously live allocation.
            let bytes = n
                .checked_add(p)
                .and_then(|value| value.checked_add(1))
                .and_then(|value| value.checked_mul(r))
                .and_then(|value| value.checked_mul(128))
                .and_then(|value| value.checked_add(8192))
                .and_then(|value| usize::try_from(value).ok())
                .ok_or_else(|| "SIGNATURE_KEY_BUDGET: scrypt allocation overflows".to_owned())?;
            Ok(bytes)
        }
        _ => Err("SIGNATURE_UNSUPPORTED_KEY_ENCRYPTION: unknown key derivation algorithm".into()),
    }
}

/// Normalizes DER PKCS#8 into a zeroizing owner. Synchronous work runs only in
/// the cancellable I/O Worker; terminating that Worker is the hard-cancel path.
pub fn decode(
    input: &[u8],
    password: &[u8],
    maximum_working_bytes: usize,
) -> Result<PrivateKeyMaterial, String> {
    if input.is_empty() || input.len() > MAX_KEY_BYTES || password.len() > MAX_PASSWORD_BYTES {
        return Err(
            "SIGNATURE_INVALID_KEY: private key or password exceeds the byte budget".into(),
        );
    }
    let base = input
        .len()
        .saturating_mul(3)
        .saturating_add(password.len().saturating_mul(2));
    if base > maximum_working_bytes {
        return Err("SIGNATURE_KEY_BUDGET: private key memory budget exceeded".into());
    }
    if PrivateKeyInfo::from_der(input).is_ok() {
        return Ok(PrivateKeyMaterial {
            bytes: Zeroizing::new(input.to_vec()),
            encrypted: false,
            working_bytes: base,
        });
    }
    let encrypted = EncryptedPrivateKeyInfo::from_der(input)
        .map_err(|_| "SIGNATURE_INVALID_KEY: invalid or unsupported PKCS#8 encoding".to_owned())?;
    let working_bytes = base
        .checked_add(kdf_memory(&encrypted.encryption_algorithm)?)
        .filter(|value| *value <= maximum_working_bytes)
        .ok_or_else(|| {
            "SIGNATURE_KEY_BUDGET: key derivation exceeds the memory budget".to_owned()
        })?;
    // Decrypt into an owner which wipes even partial plaintext on padding or
    // ASN.1 failure; upstream allocating decrypt() can drop an ordinary Vec.
    let mut bytes = Zeroizing::new(encrypted.encrypted_data.to_vec());
    let length = encrypted
        .encryption_algorithm
        .decrypt_in_place(password, &mut bytes)
        .map_err(|_| {
            "SIGNATURE_KEY_PASSWORD: password or encrypted private key is invalid".to_owned()
        })?
        .len();
    bytes[length..].fill(0);
    bytes.truncate(length);
    PrivateKeyInfo::from_der(&bytes)
        .map_err(|_| "SIGNATURE_KEY_PASSWORD: decrypted private key is invalid".to_owned())?;
    Ok(PrivateKeyMaterial {
        bytes,
        encrypted: true,
        working_bytes,
    })
}
