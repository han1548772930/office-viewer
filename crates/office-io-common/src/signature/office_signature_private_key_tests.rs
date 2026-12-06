use super::office_signature_private_key;
use der::asn1::ObjectIdentifier;
use der::{Decode, Encode};
use pkcs8::pkcs5::pbes2;
use pkcs8::{AlgorithmIdentifierRef, EncryptedPrivateKeyInfo, PrivateKeyInfo};

fn plain_key() -> Vec<u8> {
    // Deterministic format fixture; actual RSA/ECDSA signing is covered by the
    // WebCrypto/Office round-trip fixtures, not by this decoder-only key.
    PrivateKeyInfo::new(
        AlgorithmIdentifierRef {
            oid: ObjectIdentifier::new_unwrap("1.3.101.112"),
            parameters: None,
        },
        &[4, 3, 1, 2, 3],
    )
    .to_der()
    .expect("encode format fixture")
}
#[test]
fn encrypted_der_preserves_key_and_rejects_wrong_password_without_output() {
    let source = plain_key();
    let key = PrivateKeyInfo::from_der(&source).expect("parse format fixture");
    let parameters = pbes2::Parameters::pbkdf2_sha256_aes256cbc(64, b"fixed-test-salt", &[8; 16])
        .expect("parameters");
    let encrypted = key
        .encrypt_with_params(parameters, b"test-password")
        .expect("encrypt fixture");
    let result =
        office_signature_private_key::decode(encrypted.as_bytes(), b"test-password", 1024 * 1024)
            .expect("decrypt");
    assert_eq!(result.as_bytes(), source);
    assert!(result.encrypted(), "encrypted format must be reported");
    let error = office_signature_private_key::decode(encrypted.as_bytes(), b"wrong", 1024 * 1024)
        .err()
        .expect("wrong password must fail");
    assert!(
        error.starts_with("SIGNATURE_KEY_PASSWORD"),
        "password failures have a stable secret-free diagnostic"
    );
}
#[test]
fn plain_der_and_memory_work_limits_are_distinct() {
    let source = plain_key();
    let result = office_signature_private_key::decode(&source, b"", 4096).expect("plain key");
    assert_eq!(result.as_bytes(), source);
    assert!(
        !result.encrypted(),
        "plain keys do not need password processing"
    );
    assert!(
        office_signature_private_key::decode(&source, b"", 1).is_err(),
        "key allocation needs a working budget"
    );
    let parameters = pbes2::Parameters::pbkdf2_sha256_aes256cbc(10_000_001, b"salt", &[0; 16])
        .expect("parameters");
    let malicious = EncryptedPrivateKeyInfo {
        encryption_algorithm: parameters.into(),
        encrypted_data: &[0; 16],
    }
    .to_der()
    .expect("encode expensive input");
    let error = office_signature_private_key::decode(&malicious, b"", 1024 * 1024)
        .err()
        .expect("work budget must reject before deriving");
    assert!(
        error.starts_with("SIGNATURE_KEY_BUDGET"),
        "iteration work is bounded before decryption"
    );
}
#[test]
fn scrypt_allocation_and_overflow_are_rejected_before_work() {
    for cost in [1u64 << 20, 1u64 << 63] {
        let parameters = pbes2::Parameters {
            kdf: pbes2::Kdf::Scrypt(pbes2::ScryptParams {
                salt: b"salt",
                cost_parameter: cost,
                block_size: 8,
                parallelization: 1,
                key_length: None,
            }),
            encryption: pbes2::EncryptionScheme::Aes256Cbc { iv: &[0; 16] },
        };
        let input = EncryptedPrivateKeyInfo {
            encryption_algorithm: parameters.into(),
            encrypted_data: &[0; 16],
        }
        .to_der()
        .expect("encode costs");
        let error = office_signature_private_key::decode(&input, b"", 16 * 1024 * 1024)
            .err()
            .expect("reject memory/work budget");
        assert!(
            error.starts_with("SIGNATURE_KEY_BUDGET"),
            "oversized scrypt must not allocate first"
        );
    }
}
