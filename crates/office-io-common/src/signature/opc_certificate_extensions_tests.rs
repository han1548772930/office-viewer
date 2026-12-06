use std::time::Duration;

use der::Encode;
use der::asn1::{BitString, GeneralizedTime, ObjectIdentifier, OctetString};
use x509_cert::ext::Extension;
use x509_cert::spki::{AlgorithmIdentifierOwned, SubjectPublicKeyInfoOwned};
use x509_cert::time::Validity;
use x509_cert::{TbsCertificate, Version};

use super::opc_certificate_extensions;

fn fixture() -> TbsCertificate {
    let signature = AlgorithmIdentifierOwned {
        oid: ObjectIdentifier::new_unwrap("1.3.101.112"),
        parameters: None,
    };
    TbsCertificate {
        version: Version::V3,
        serial_number: 1u8.into(),
        signature: signature.clone(),
        issuer: "CN=Issuer".parse().expect("issuer"),
        subject: "CN=Subject".parse().expect("subject"),
        validity: Validity {
            not_before: GeneralizedTime::from_unix_duration(Duration::from_secs(10))
                .expect("time")
                .into(),
            not_after: GeneralizedTime::from_unix_duration(Duration::from_secs(100))
                .expect("time")
                .into(),
        },
        subject_public_key_info: SubjectPublicKeyInfoOwned {
            algorithm: signature,
            subject_public_key: BitString::from_bytes(&[0; 32]).expect("format key"),
        },
        issuer_unique_id: None,
        subject_unique_id: None,
        extensions: Some(Vec::new()),
    }
}
fn extension(oid: &str, bytes: &[u8], critical: bool) -> Extension {
    Extension {
        extn_id: oid.parse().expect("OID"),
        critical,
        extn_value: OctetString::new(bytes).expect("extension bytes"),
    }
}
#[test]
fn duplicates_and_empty_extended_usage_are_rejected_even_when_noncritical() {
    let mut certificate = fixture();
    let value = OctetString::new([1, 2, 3])
        .expect("key ID")
        .to_der()
        .expect("encode key ID");
    let item = extension("2.5.29.14", &value, false);
    certificate.extensions = Some(vec![item.clone(), item]);
    assert!(
        opc_certificate_extensions::read(&certificate).is_err(),
        "duplicate noncritical key identifiers are ambiguous"
    );
    certificate.extensions = Some(vec![extension("2.5.29.37", &[0x30, 0], false)]);
    assert!(
        opc_certificate_extensions::read(&certificate).is_err(),
        "empty EKU is not unrestricted usage"
    );
}
#[test]
fn decoded_extensions_are_handled_but_unknown_path_constraints_are_not_ignored() {
    let mut certificate = fixture();
    let usage = vec![ObjectIdentifier::new_unwrap("1.3.6.1.4.1.311.10.3.12")]
        .to_der()
        .expect("EKU");
    certificate.extensions = Some(vec![
        extension("2.5.29.37", &usage, true),
        extension("2.5.29.30", &[0x30, 0], false),
    ]);
    let facts = opc_certificate_extensions::read(&certificate).expect("extension facts");
    assert_eq!(
        facts.extended_key_usage,
        Some(vec!["1.3.6.1.4.1.311.10.3.12".into()]),
        "document purpose survives the DTO"
    );
    assert!(
        facts.handled_critical.contains(&"2.5.29.37".into()),
        "successfully decoded EKU is processed"
    );
    assert_eq!(
        facts.unsupported_constraints,
        ["2.5.29.30"],
        "noncritical name constraints cannot be silently ignored"
    );
    certificate.extensions = Some(vec![extension("2.5.29.37", &[4, 0], true)]);
    assert!(
        opc_certificate_extensions::read(&certificate).is_err(),
        "invalid critical DER never becomes handled"
    );
}
#[test]
fn authority_issuer_and_serial_are_paired_and_private_usage_period_is_nonempty() {
    let mut certificate = fixture();
    certificate.extensions = Some(vec![extension("2.5.29.35", &[0x30, 3, 0x82, 1, 1], false)]);
    assert!(
        opc_certificate_extensions::read(&certificate).is_err(),
        "authority serial requires issuing name"
    );
    certificate.extensions = Some(vec![extension("2.5.29.16", &[0x30, 0], false)]);
    assert!(
        opc_certificate_extensions::read(&certificate).is_err(),
        "private key period needs an endpoint"
    );
}
