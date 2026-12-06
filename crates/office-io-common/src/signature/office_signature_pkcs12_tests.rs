use super::*;
use cbc::cipher::block_padding::Pkcs7;
use cbc::cipher::{BlockEncryptMut, KeyIvInit};
use hmac::{Hmac, Mac};
use pkcs8::pkcs5::pbes2;
use pkcs12::kdf::{self, Pkcs12KeyType};
use sha1::Sha1;
use sha2::Sha256;

fn octets(bytes: &[u8]) -> OctetStringRef<'_> {
    OctetStringRef::new(bytes).expect("fixture octets")
}
fn any(bytes: &[u8]) -> AnyRef<'_> {
    AnyRef::from_der(bytes).expect("fixture DER")
}
fn sequence(values: &[Vec<u8>]) -> Vec<u8> {
    AnyRef::new(Tag::Sequence, &values.concat())
        .expect("fixture sequence")
        .to_der()
        .expect("encode sequence")
}
fn key() -> Vec<u8> {
    PrivateKeyInfo::new(
        AlgorithmIdentifierRef {
            oid: ObjectIdentifier::new_unwrap("1.3.101.112"),
            parameters: None,
        },
        &[4, 3, 1, 2, 3],
    )
    .to_der()
    .expect("decoder-only key, not a signing identity")
}
fn bags(encrypted_key: Option<Vec<u8>>) -> Vec<u8> {
    let key_bytes = encrypted_key.unwrap_or_else(key);
    let key_oid = if PrivateKeyInfo::from_der(&key_bytes).is_ok() {
        "1.2.840.113549.1.12.10.1.1"
    } else {
        "1.2.840.113549.1.12.10.1.2"
    };
    let key_bag = SafeBag {
        kind: key_oid.parse().expect("key OID"),
        value: any(&key_bytes),
        attributes: None,
    }
    .to_der()
    .expect("key bag");
    // This layer transports public certificate DER. WebCrypto identity tests
    // separately validate real X509, key usage, dates and public-key matching.
    let cert = CertificateBag {
        kind: "1.2.840.113549.1.9.22.1".parse().expect("certificate OID"),
        bytes: octets(&[0x30, 0]),
    }
    .to_der()
    .expect("cert bag");
    let cert_bag = SafeBag {
        kind: "1.2.840.113549.1.12.10.1.3".parse().expect("bag OID"),
        value: any(&cert),
        attributes: None,
    }
    .to_der()
    .expect("certificate wrapper");
    sequence(&[key_bag, cert_bag])
}
fn data(bytes: &[u8]) -> Vec<u8> {
    let content = octets(bytes).to_der().expect("octet encoding");
    ContentInfo {
        kind: DATA,
        value: any(&content),
    }
    .to_der()
    .expect("CMS data")
}
fn archive(contents: Vec<u8>, password: &[u8], iterations: u32, null_password: bool) -> Vec<u8> {
    let auth = sequence(&[contents]);
    let encoded = data(&auth);
    let utf16 = if null_password {
        Zeroizing::new(Vec::new())
    } else {
        crypto::password_utf16(password).expect("UTF16 password")
    };
    let salt = b"fixed-pfx-salt";
    // The hostile iteration fixture must not perform the deliberately rejected
    // work when constructing input; the decoder checks work before its MAC.
    let key = kdf::derive_key::<Sha256>(
        &utf16,
        salt,
        Pkcs12KeyType::Mac,
        iterations.min(64) as i32,
        32,
    );
    let mut mac = Hmac::<Sha256>::new_from_slice(&key).expect("HMAC key");
    mac.update(&auth);
    let digest = mac.finalize().into_bytes();
    Pfx {
        version: 3,
        auth_safe: ContentInfo::from_der(&encoded).expect("content info"),
        mac: Some(MacData {
            digest: DigestInfo {
                algorithm: AlgorithmIdentifierRef {
                    oid: "2.16.840.1.101.3.4.2.1".parse().expect("SHA256 OID"),
                    parameters: Some(AnyRef::NULL),
                },
                digest: octets(&digest),
            },
            salt: octets(salt),
            iterations,
        }),
    }
    .to_der()
    .expect("PFX encoding")
}

#[test]
fn authenticates_password_and_payload_before_exposing_plain_key() {
    let bytes = archive(data(&bags(None)), "密码🔑".as_bytes(), 64, false);
    let imported =
        decode(&bytes, "密码🔑".as_bytes(), 1024 * 1024).expect("UTF16 password round trip");
    assert_eq!(
        imported.key(0),
        Some(key().as_slice()),
        "plain bag preserves PKCS8 bytes"
    );
    assert!(
        imported.mac_verified(),
        "authenticated archive reports a verified MAC"
    );
    assert!(
        imported.key(1).is_none(),
        "absent private key cannot alias the first key"
    );
    assert!(
        decode(&bytes, b"wrong", 1024 * 1024)
            .err()
            .expect("password rejection")
            .starts_with("SIGNATURE_KEY_PASSWORD"),
        "wrong password cannot expose an identity"
    );
    let mut tampered = bytes.clone();
    let offset = tampered
        .windows(key().len())
        .position(|value| value == key())
        .expect("plain fixture contains key");
    tampered[offset + key().len() - 1] ^= 1;
    assert!(
        decode(&tampered, "密码🔑".as_bytes(), 1024 * 1024).is_err(),
        "MAC protects key bags too"
    );
}
#[test]
fn imports_legacy_encrypted_safe_and_modern_shrouded_key() {
    let password = b"test-password";
    let parameters = pbes2::Parameters::pbkdf2_sha256_aes256cbc(64, b"test-pbkdf-salt", &[8; 16])
        .expect("PBES2 parameters");
    let encoded = key();
    let encrypted = PrivateKeyInfo::from_der(&encoded)
        .expect("private key")
        .encrypt_with_params(parameters, password)
        .expect("encrypt key");
    let clear = bags(Some(encrypted.as_bytes().to_vec()));
    let utf16 = crypto::password_utf16(password).expect("UTF16");
    let salt = b"legacy-salt";
    let key = kdf::derive_key::<Sha1>(&utf16, salt, Pkcs12KeyType::EncryptionKey, 64, 24);
    let iv = kdf::derive_key::<Sha1>(&utf16, salt, Pkcs12KeyType::Iv, 64, 8);
    let mut ciphertext = vec![0; clear.len() + 8];
    ciphertext[..clear.len()].copy_from_slice(&clear);
    let ciphertext = cbc::Encryptor::<des::TdesEde3>::new_from_slices(&key, &iv)
        .expect("3DES key")
        .encrypt_padded_mut::<Pkcs7>(&mut ciphertext, clear.len())
        .expect("CBC encryption");
    let parameters = sequence(&[
        octets(salt).to_der().expect("salt"),
        64u32.to_der().expect("iterations"),
    ]);
    let encrypted = EncryptedData {
        version: 0,
        content: EncryptedContent {
            kind: DATA,
            algorithm: AlgorithmIdentifierRef {
                oid: "1.2.840.113549.1.12.1.3".parse().expect("3DES OID"),
                parameters: Some(any(&parameters)),
            },
            bytes: octets(ciphertext),
        },
    }
    .to_der()
    .expect("encrypted data");
    let content = ContentInfo {
        kind: ENCRYPTED,
        value: any(&encrypted),
    }
    .to_der()
    .expect("encrypted safe");
    let bytes = archive(content, password, 64, false);
    let result = decode(&bytes, password, 1024 * 1024).expect("legacy safe and modern key");
    assert_eq!(
        result.key(0),
        Some(encoded.as_slice()),
        "nested encryption preserves original key"
    );
}
#[test]
fn bounds_work_memory_and_recursive_safe_bags() {
    let bytes = archive(data(&bags(None)), b"", 10_000_001, false);
    assert!(
        decode(&bytes, b"", 1024 * 1024)
            .err()
            .expect("KDF rejected")
            .starts_with("SIGNATURE_KEY_BUDGET"),
        "expensive MAC must be rejected before deriving"
    );
    let bytes = archive(data(&bags(None)), b"", 64, false);
    assert!(
        decode(&bytes, b"", 128).is_err(),
        "memory budget precedes ASN1 allocations"
    );
    let mut nested = bags(None);
    for _ in 0..9 {
        let bag = SafeBag {
            kind: "1.2.840.113549.1.12.10.1.6"
                .parse()
                .expect("nested bag OID"),
            value: any(&nested),
            attributes: None,
        }
        .to_der()
        .expect("nested bag");
        nested = sequence(&[bag]);
    }
    let bytes = archive(data(&nested), b"", 64, false);
    assert!(
        decode(&bytes, b"", 1024 * 1024)
            .err()
            .expect("depth rejected")
            .starts_with("SIGNATURE_KEY_BUDGET"),
        "nesting cannot overflow the call stack"
    );
}
#[test]
fn supports_old_openssl_null_password_without_skipping_integrity() {
    let bytes = archive(data(&bags(None)), b"", 64, true);
    assert!(
        decode(&bytes, b"", 1024 * 1024)
            .expect("NULL password fallback")
            .mac_verified(),
        "NULL and empty password forms still require a valid MAC"
    );
    assert!(
        decode(&bytes, b"not-empty", 1024 * 1024).is_err(),
        "nonempty passwords never enter the NULL fallback"
    );
}
