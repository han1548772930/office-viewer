use std::collections::{BTreeMap, BTreeSet};
use std::io::{Cursor, Write};

use office_io_common::opc_signature_parts;
use office_io_common::opc_signature_signing::SignatureCreationOptions;
use zip::ZipWriter;
use zip::write::SimpleFileOptions;

use super::SignaturePackage;

fn input() -> Vec<u8> {
    let mut zip = ZipWriter::new(Cursor::new(Vec::new()));
    let types = format!(
        r#"<Types xmlns="{}"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="{}"/><Override PartName="/elsewhere/origin.sigs" ContentType="{}"/><Override PartName="/elsewhere/signature.xml" ContentType="{}"/></Types>"#,
        opc_signature_parts::CONTENT_TYPES_NAMESPACE,
        opc_signature_parts::RELATIONSHIPS_CONTENT_TYPE,
        opc_signature_parts::ORIGIN_CONTENT_TYPE,
        opc_signature_parts::SIGNATURE_CONTENT_TYPE
    );
    let relationships = format!(
        r#"<Relationships xmlns="{}"><Relationship Id="content" Type="urn:ordinary" Target="docProps/ordinary.xml"/><Relationship Id="broken" Type="{}" Target="missing.sigs"/></Relationships>"#,
        opc_signature_parts::RELATIONSHIPS_NAMESPACE,
        opc_signature_parts::ORIGIN_RELATIONSHIP
    );
    let entries = BTreeMap::from([
        ("[Content_Types].xml", types.as_bytes()),
        ("_rels/.rels", relationships.as_bytes()),
        ("elsewhere/origin.sigs", b"".as_slice()),
        ("elsewhere/_rels/origin.sigs.rels", b"<broken".as_slice()),
        (
            "elsewhere/signature.xml",
            b"<invalid-signature/>".as_slice(),
        ),
        (
            "_xmlsignatures/ordinary.xml",
            b"<keep location='signature-directory'/>".as_slice(),
        ),
        (
            "docProps/ordinary.xml",
            b"<keep>author\r\ntext</keep>".as_slice(),
        ),
    ]);
    for (name, bytes) in entries {
        zip.start_file(name, SimpleFileOptions::default())
            .expect("fixture entry must start");
        zip.write_all(bytes).expect("fixture bytes must write");
    }
    zip.finish().expect("fixture ZIP must finish").into_inner()
}

#[test]
fn removing_every_signature_recovers_malformed_graph_and_preserves_ordinary_bytes() {
    let bytes = input();
    let original = SignaturePackage::read(&bytes, 4_000_000, 1_000_000).expect("fixture must open");
    let expected = original.parts["docProps/ordinary.xml"].clone();
    let output = original
        .remove(None)
        .expect("explicit remove-all must recover orphan and malformed origins");
    let reopened =
        SignaturePackage::read(&output, 4_000_000, 1_000_000).expect("repacked ZIP must open");
    assert_eq!(
        reopened.parts["docProps/ordinary.xml"], expected,
        "unsigned ordinary bytes must not be rewritten"
    );
    assert!(
        reopened.parts.contains_key("_xmlsignatures/ordinary.xml"),
        "directory membership must never imply signature ownership"
    );
    assert!(
        !reopened.parts.contains_key("elsewhere/origin.sigs"),
        "orphan typed origin must be removed"
    );
    assert!(
        !reopened
            .parts
            .contains_key("elsewhere/_rels/origin.sigs.rels"),
        "malformed relationships of a removed origin must not survive"
    );
    assert!(
        reopened
            .inspect()
            .expect("cleaned package must inspect")
            .is_empty(),
        "removed signatures must not reappear on reopen"
    );
}

#[test]
fn selected_removal_cannot_remove_an_unrelated_part_or_exceed_output_budget() {
    let bytes = input();
    let selected = BTreeSet::from(["docProps/ordinary.xml".into()]);
    assert!(
        SignaturePackage::read(&bytes, 4_000_000, 1_000_000)
            .expect("fixture opens")
            .remove(Some(&selected))
            .is_err(),
        "an ordinary part cannot be selected as a signature"
    );
    assert!(
        SignaturePackage::read(&bytes, 4_000_000, 32)
            .expect("input budget is independent of output budget")
            .remove(None)
            .is_err(),
        "output bounds must prevent publication of a partial ZIP"
    );
    assert!(
        SignaturePackage::read(&bytes, bytes.len(), 1_000_000).is_err(),
        "working budget includes retained input and decompressed parts"
    );
}

#[test]
fn timestamp_response_reopens_with_authenticated_xades_properties() {
    const CERTIFICATE: &[u8] =
        include_bytes!("../../office-io-common/src/fixtures/office-signatures/tsa.der");
    const RESPONSE: &[u8] =
        include_bytes!("../../office-io-common/src/fixtures/office-signatures/response.tsr");
    const NONCE: [u8; 16] = [
        0, 0, 0, 0, 0, 0, 0, 0, 0xe3, 0xeb, 0x68, 0xe2, 0x1d, 0x5f, 0x41, 0x1a,
    ];
    let cleaned = SignaturePackage::read(&input(), 4_000_000, 1_000_000)
        .expect("fixture opens")
        .remove(None)
        .expect("fixture origin recovered");
    let package =
        SignaturePackage::read(&cleaned, 4_000_000, 1_000_000).expect("clean fixture opens");
    let options: SignatureCreationOptions = serde_json::from_value(serde_json::json!({
        "signingTime": "2026-12-06T09:46:50Z", "timestamped": true
    }))
    .expect("timestamped signing options");
    let mut prepared = package
        .prepare(CERTIFICATE, &options)
        .expect("XAdES signing template");
    prepared
        .template
        .as_mut()
        .expect("retained template")
        .timestamp_request(b"abc", &NONCE)
        .expect("request must bind the active signature value");
    let output = prepared
        .finish_timestamped(RESPONSE, &NONCE)
        .expect("timestamp response appends the XAdES unsigned property");
    let reopened =
        SignaturePackage::read(&output, 4_000_000, 1_000_000).expect("timestamped OPC reopens");
    let plans = reopened
        .inspect()
        .expect("timestamped signature part is discoverable");
    let signature = &plans[0];
    assert!(
        signature.report.integrity_valid && signature.report.coverage_complete,
        "XAdES append must preserve all authenticated references"
    );
    assert!(
        signature
            .report
            .references
            .iter()
            .any(|reference| reference.uri == "#idSignedProperties" && reference.digest_valid),
        "the initial SignedInfo must authenticate the XAdES certificate and policy"
    );
    assert_eq!(
        signature.timestamps.len(),
        1,
        "the reopened signature keeps the RFC 3161 token"
    );
    assert_eq!(
        signature.signature_value, b"abc",
        "adding timestamp evidence preserves SignatureValue exactly"
    );
    assert_eq!(
        signature.signer_indexes.as_deref(),
        Some([0].as_slice()),
        "the signed XAdES digest restricts signer selection"
    );
}
