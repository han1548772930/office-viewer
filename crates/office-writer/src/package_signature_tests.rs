use std::collections::{BTreeMap, BTreeSet};
use std::io::{Cursor, Write};

use office_io_common::opc_signature::TimestampKind;
use office_io_common::opc_signature_parts;
use office_io_common::opc_signature_signing::SignatureCreationOptions;
use zip::ZipWriter;
use zip::write::SimpleFileOptions;

use super::SignaturePackage;

pub(crate) const ARCHIVE_PART: &str = "_xmlsignatures/selected.xml";
const SECOND_SIGNATURE: &str = "_xmlsignatures/other.xml";
// Public fixtures generated independently with OpenSSL. The first response
// covers the original SignedInfo, part, signature value and unsigned timestamp.
// The renewal response additionally covers the exact bytes of the first property.
const ARCHIVE_XML: &[u8] =
    include_bytes!("../../office-io-common/src/fixtures/office-signatures/archive-input.xml");
pub(crate) const ARCHIVE_FIRST: &[u8] =
    include_bytes!("../../office-io-common/src/fixtures/office-signatures/archive-first.tsr");
const ARCHIVE_RENEWAL: &[u8] =
    include_bytes!("../../office-io-common/src/fixtures/office-signatures/archive-renewal.tsr");
const ARCHIVE_TSA: &[u8] =
    include_bytes!("../../office-io-common/src/fixtures/office-signatures/archive-tsa.der");

pub(crate) fn archive_input() -> Vec<u8> {
    let types = format!(
        r#"<Types xmlns="{}"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="{}"/><Override PartName="/_xmlsignatures/origin.sigs" ContentType="{}"/><Override PartName="/{ARCHIVE_PART}" ContentType="{}"/><Override PartName="/{SECOND_SIGNATURE}" ContentType="{}"/></Types>"#,
        opc_signature_parts::CONTENT_TYPES_NAMESPACE,
        opc_signature_parts::RELATIONSHIPS_CONTENT_TYPE,
        opc_signature_parts::ORIGIN_CONTENT_TYPE,
        opc_signature_parts::SIGNATURE_CONTENT_TYPE,
        opc_signature_parts::SIGNATURE_CONTENT_TYPE,
    );
    let root = format!(
        r#"<Relationships xmlns="{}"><Relationship Id="origin" Type="{}" Target="_xmlsignatures/origin.sigs"/></Relationships>"#,
        opc_signature_parts::RELATIONSHIPS_NAMESPACE,
        opc_signature_parts::ORIGIN_RELATIONSHIP,
    );
    let signatures = format!(
        r#"<Relationships xmlns="{}"><Relationship Id="selected" Type="{kind}" Target="selected.xml"/><Relationship Id="other" Type="{kind}" Target="other.xml"/></Relationships>"#,
        opc_signature_parts::RELATIONSHIPS_NAMESPACE,
        kind = opc_signature_parts::SIGNATURE_RELATIONSHIP,
    );
    let package = SignaturePackage {
        parts: BTreeMap::from([
            ("[Content_Types].xml".into(), types.into_bytes()),
            ("_rels/.rels".into(), root.into_bytes()),
            (opc_signature_parts::ORIGIN_PART.into(), Vec::new()),
            (
                opc_signature_parts::ORIGIN_RELATIONSHIPS_PART.into(),
                signatures.into_bytes(),
            ),
            (ARCHIVE_PART.into(), ARCHIVE_XML.to_vec()),
            (SECOND_SIGNATURE.into(), [ARCHIVE_XML, b"\r\n"].concat()),
            (
                "docProps/ordinary.xml".into(),
                b"<author>retained\r\ntext</author>".to_vec(),
            ),
        ]),
        original_bytes: 0,
        maximum_working: 4_000_000,
        maximum_output: 1_000_000,
    };
    package.finish().expect("archive fixture ZIP")
}

#[test]
fn archive_and_renewal_preserve_all_parts_and_preceding_timestamp_xml() {
    let original_bytes = archive_input();
    let open = |bytes| SignaturePackage::read(bytes, 4_000_000, 1_000_000).expect("fixture ZIP");
    let original = open(&original_bytes);
    let plans = original.inspect().expect("signed fixture parses");
    let target = plans
        .iter()
        .find(|entry| entry.report.part_name == ARCHIVE_PART)
        .expect("target is in the original graph");
    assert!(
        target.report.integrity_valid && target.report.coverage_complete,
        "fixture begins with authenticated XMLDSIG references and full OPC coverage"
    );
    let initial_token = &target.timestamps[0];
    let timestamp = office_io_common::opc_signature_timestamp::inspect(
        &initial_token.token,
        &initial_token.signed_xml,
        1_000_000,
    )
    .expect("independent signature timestamp matches original XML");
    assert_eq!(
        timestamp.certificates[timestamp.signer_index].der,
        ARCHIVE_TSA
    );

    let first = open(&original_bytes)
        .prepare_archive(ARCHIVE_PART.into())
        .expect("original signature has an authenticated SignedProperties reference");
    let request = first
        .request(&[1; 16])
        .expect("archive request contains the imprint and nonce");
    assert!(
        !request.is_empty(),
        "the RFC 3161 query is written before the response"
    );
    let archived = first
        .finish(ARCHIVE_FIRST, &[1; 16])
        .expect("first archive stamp binds the OpenSSL request");
    let report = open(&archived)
        .inspect()
        .expect("first archive stamp reopens");
    let target = report
        .iter()
        .find(|entry| entry.report.part_name == ARCHIVE_PART)
        .expect("target survives");
    assert_eq!(target.validation_timestamps.len(), 1);
    assert_eq!(target.validation_timestamps[0].kind, TimestampKind::Archive);

    let second = open(&archived)
        .prepare_archive(ARCHIVE_PART.into())
        .expect("existing archive stamp enters the renewal imprint");
    assert_ne!(
        second.request(&[1; 16]).expect("renewal imprint"),
        request,
        "identical nonces yield different requests once an earlier stamp is included"
    );
    let renewed_bytes = second
        .finish(ARCHIVE_RENEWAL, &[2; 16])
        .expect("second OpenSSL token covers the first archive");
    let renewed = open(&renewed_bytes);
    let final_report = renewed.inspect().expect("both archive tokens reverify");
    let final_target = final_report
        .iter()
        .find(|entry| entry.report.part_name == ARCHIVE_PART)
        .expect("selected part survives");
    assert_eq!(final_target.validation_timestamps.len(), 2);
    assert_eq!(
        final_target.validation_timestamps[0].token,
        target.validation_timestamps[0].token
    );
    assert_eq!(final_target.signature_value, target.signature_value);
    assert_eq!(final_target.timestamps[0].token, initial_token.token);
    assert!(
        final_target.validation_timestamp_problems.is_empty(),
        "both archive imprints remain valid"
    );
    assert_eq!(renewed.parts.len(), original.parts.len());
    for (name, bytes) in &original.parts {
        if name != ARCHIVE_PART {
            assert_eq!(
                &renewed.parts[name], bytes,
                "authored and other signature parts survive byte for byte"
            );
        }
    }
    let renewed_xml =
        std::str::from_utf8(&renewed.parts[ARCHIVE_PART]).expect("signature part stays UTF-8");
    let original_xml = std::str::from_utf8(ARCHIVE_XML).expect("fixture XML");
    let insertion = original_xml
        .find("</x:UnsignedSignatureProperties>")
        .expect("fixture insertion point");
    assert!(
        renewed_xml.starts_with(&original_xml[..insertion]),
        "original bytes before insertion are preserved"
    );
    assert!(
        renewed_xml.ends_with(&original_xml[insertion..]),
        "original bytes after insertion are preserved"
    );
}

#[test]
fn archive_rejects_a_different_target_nonce_imprint_or_rejected_tsa_status() {
    let bytes = archive_input();
    let open = || SignaturePackage::read(&bytes, 4_000_000, 1_000_000).expect("fixture ZIP");
    let original = || {
        open()
            .prepare_archive(ARCHIVE_PART.into())
            .expect("valid archive target")
    };
    assert!(
        open()
            .prepare_archive("docProps/ordinary.xml".into())
            .is_err(),
        "an authored part cannot be rewritten as a signature"
    );
    let nonce = original()
        .finish(ARCHIVE_FIRST, &[2; 16])
        .expect_err("nonce must bind the response");
    assert!(nonce.starts_with("SIGNATURE_TIMESTAMP_NONCE:"), "{nonce}");
    let imprint = original()
        .finish(ARCHIVE_RENEWAL, &[2; 16])
        .expect_err("a later imprint cannot be applied to the original");
    assert!(
        imprint.starts_with("SIGNATURE_INVALID_TIMESTAMP:"),
        "{imprint}"
    );
    let rejected = original()
        .finish(&[0x30, 0x05, 0x30, 0x03, 0x02, 0x01, 0x02], &[1; 16])
        .expect_err("TSA rejection is not a token");
    assert!(
        rejected.starts_with("SIGNATURE_TIMESTAMP_REJECTED:"),
        "{rejected}"
    );
}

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
