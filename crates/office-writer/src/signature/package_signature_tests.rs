use std::collections::{BTreeMap, BTreeSet};
use std::io::{Cursor, Write};

use office_io_common::conditional_format_xml;
use office_io_common::opc_signature::{
    ArchiveEvidence, ArchiveEvidenceKind, ExternalReferences, TimestampKind, XMLDSIG_NAMESPACE,
};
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
    include_bytes!("../../../office-io-common/tests/fixtures/office-signatures/archive-input.xml");
pub(crate) const ARCHIVE_FIRST: &[u8] =
    include_bytes!("../../../office-io-common/tests/fixtures/office-signatures/archive-first.tsr");
const ARCHIVE_RENEWAL: &[u8] = include_bytes!(
    "../../../office-io-common/tests/fixtures/office-signatures/archive-renewal.tsr"
);
const ARCHIVE_TSA: &[u8] =
    include_bytes!("../../../office-io-common/tests/fixtures/office-signatures/archive-tsa.der");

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

#[test]
fn external_validation_values_are_available_after_reopen_and_bound_by_the_archive() {
    const CRL: &[u8] =
        include_bytes!("../../../office-io-common/tests/fixtures/office-signatures/revoked.der");
    const OCSP: &[u8] =
        include_bytes!("../../../office-io-common/tests/fixtures/office-signatures/good.ocsp");
    const ISSUER: &[u8] =
        include_bytes!("../../../office-io-common/tests/fixtures/office-signatures/root.der");
    const RESPONSE: &[u8] = include_bytes!(
        "../../../office-io-common/tests/fixtures/office-signatures/archive-evidence.tsr"
    );
    let original = archive_input();
    let open =
        |bytes| SignaturePackage::read(bytes, 4_000_000, 1_000_000).expect("archive package");
    let values = [
        ArchiveEvidence::new(None, ArchiveEvidenceKind::Crl, CRL),
        ArchiveEvidence::new(None, ArchiveEvidenceKind::Ocsp, OCSP),
        ArchiveEvidence::new(Some(0), ArchiveEvidenceKind::Certificate, ISSUER),
    ];
    let total = CRL.len() + OCSP.len() + ISSUER.len();
    let prepared = open(&original)
        .prepare_archive_with_evidence(ARCHIVE_PART.into(), &values, total)
        .expect("authenticated signer and TSA evidence can enter the unsigned properties");
    let bytes = prepared
        .finish(RESPONSE, &[4; 16])
        .expect("the independent TSA covered all three values");
    let mut reopened = open(&bytes);
    let plans = reopened.inspect().expect("archived package parses");
    let chosen = plans
        .iter()
        .find(|plan| plan.report.part_name == ARCHIVE_PART)
        .expect("selected signature");
    assert_eq!(
        chosen.revocation_lists,
        [CRL],
        "external CRL is now available offline"
    );
    assert_eq!(
        chosen.ocsp_responses,
        [OCSP],
        "external OCSP response is now available offline"
    );
    assert_eq!(
        chosen.timestamp_validation_values.certificates[0].der, ISSUER,
        "timestamp evidence is associated with its original timestamp"
    );
    assert_eq!(chosen.validation_timestamps.len(), 1);
    assert_eq!(
        chosen.timestamps.len(),
        1,
        "the original signature timestamp is retained"
    );
    let previous_other = &open(&original).parts[SECOND_SIGNATURE].clone();
    assert_eq!(
        &reopened.parts[SECOND_SIGNATURE], previous_other,
        "other signature bytes are unchanged"
    );
    assert!(
        open(&original)
            .prepare_archive(ARCHIVE_PART.into())
            .expect("unmodified original")
            .finish(RESPONSE, &[4; 16])
            .is_err(),
        "a correct nonce cannot bypass omitted archival evidence"
    );

    let xml = std::str::from_utf8(&reopened.parts[ARCHIVE_PART]).expect("signature XML");
    let changed = xml.replacen("EncapsulatedCRLValue>", "EncapsulatedCRLValue>AA", 1);
    reopened
        .parts
        .insert(ARCHIVE_PART.into(), changed.into_bytes());
    let plans = reopened.inspect().expect("tampering remains inspectable");
    let changed = plans
        .iter()
        .find(|plan| plan.report.part_name == ARCHIVE_PART)
        .expect("selected signature");
    assert!(
        changed.report.integrity_valid,
        "signed data was left unchanged"
    );
    assert!(
        changed.validation_timestamps.is_empty()
            && !changed.validation_timestamp_problems.is_empty(),
        "modifying only unsigned evidence invalidates the archive token"
    );
}

#[test]
fn distributed_archive_verifies_and_renews_without_modifying_the_detached_part() {
    const XML: &[u8] = include_bytes!(
        "../../../office-io-common/tests/fixtures/office-signatures/archive-distributed.xml"
    );
    const VALUES: &[u8] = include_bytes!(
        "../../../office-io-common/tests/fixtures/office-signatures/archive-distributed-properties.xml"
    );
    const RESPONSE: &[u8] = include_bytes!(
        "../../../office-io-common/tests/fixtures/office-signatures/archive-distributed-renewal.tsr"
    );
    const DETACHED_PART: &str = "_xmlsignatures/validation.xml";
    let open =
        |bytes| SignaturePackage::read(bytes, 4_000_000, 1_000_000).expect("fixture package");
    let source = archive_input();
    let mut package = open(&source);
    package.parts.insert(ARCHIVE_PART.into(), XML.to_vec());
    package.parts.insert(DETACHED_PART.into(), VALUES.to_vec());
    let original = package.finish().expect("zip with signed validation part");
    let inspected = open(&original)
        .inspect()
        .expect("distributed archive inspection");
    let before = inspected
        .iter()
        .find(|plan| plan.report.part_name == ARCHIVE_PART)
        .expect("primary signature");
    assert!(
        before.report.integrity_valid && before.report.coverage_complete,
        "the signature authenticates both author and detached XML"
    );
    assert_eq!(
        before.validation_timestamps.len(),
        1,
        "the first timestamp covers the exact qualified values"
    );
    assert!(
        before.validation_timestamp_problems.is_empty(),
        "all Include targets resolve"
    );
    assert_eq!(
        before.revocation_lists.len(),
        1,
        "detached validation values remain available to the verifier"
    );
    let mut legacy = open(&original);
    let legacy_xml = std::str::from_utf8(XML)
        .expect("UTF-8 source")
        .replace("xa:ArchiveTimeStamp", "x:ArchiveTimeStamp");
    legacy
        .parts
        .insert(ARCHIVE_PART.into(), legacy_xml.into_bytes());
    let legacy_plans = legacy
        .inspect()
        .expect("v1.3.2 distributed archive inspection");
    let legacy_target = legacy_plans
        .iter()
        .find(|plan| plan.report.part_name == ARCHIVE_PART)
        .expect("primary legacy signature");
    assert_eq!(
        legacy_target.validation_timestamps.len(),
        1,
        "v1.3.2 Include covers the same properties when no extra ds:Object is directly referenced"
    );

    let renewed = open(&original)
        .prepare_archive(ARCHIVE_PART.into())
        .expect("distributed renewal imprint")
        .finish(RESPONSE, &[13; 16])
        .expect("independent response covers both property containers");
    let reopened = open(&renewed);
    assert_eq!(
        reopened.parts[DETACHED_PART], VALUES,
        "the signed validation part is byte-identical"
    );
    let inspected = reopened.inspect().expect("renewed file reopens");
    let after = inspected
        .iter()
        .find(|plan| plan.report.part_name == ARCHIVE_PART)
        .expect("primary signature survives");
    assert_eq!(
        after.validation_timestamps.len(),
        2,
        "both archive imprints remain valid"
    );
    assert_eq!(
        after.validation_timestamps[0].token,
        before.validation_timestamps[0].token
    );
    assert_eq!(
        after.validation_timestamps[0].signed_xml,
        before.validation_timestamps[0].signed_xml
    );
    let output = std::str::from_utf8(&reopened.parts[ARCHIVE_PART]).expect("UTF-8 signature");
    assert!(
        output.contains(r#"URI="validation.xml#revocation""#),
        "the renewal explicitly covers detached values"
    );
    assert!(
        output.contains(r#"Id="office-archive-timestamp-1""#),
        "the new stamp is identifiable by later renewals"
    );

    for changed in [
        std::str::from_utf8(XML)
            .expect("UTF-8 source")
            .replace("validation.xml#revocation", "validation.xml#certificates"),
        std::str::from_utf8(XML)
            .expect("UTF-8 source")
            .replace("validation.xml#revocation", "external.xml#revocation"),
        std::str::from_utf8(XML)
            .expect("UTF-8 source")
            .replace("validation.xml#revocation", "validation.xml#proof"),
    ] {
        let mut invalid = open(&original);
        invalid
            .parts
            .insert(ARCHIVE_PART.into(), changed.into_bytes());
        let plans = invalid
            .inspect()
            .expect("invalid archive remains inspectable");
        let target = plans
            .iter()
            .find(|plan| plan.report.part_name == ARCHIVE_PART)
            .expect("primary signature");
        assert!(
            target.report.integrity_valid && target.validation_timestamps.is_empty(),
            "invalid Include cannot establish trust"
        );
        assert!(
            invalid.prepare_archive(ARCHIVE_PART.into()).is_err(),
            "invalid previous imprint prevents a new TSA request"
        );
    }
    let mut invalid = open(&original);
    let changed = std::str::from_utf8(VALUES)
        .expect("UTF-8 validation part")
        .replace(
            "selected.xml#distributed-fixture",
            "other.xml#distributed-fixture",
        );
    invalid
        .parts
        .insert(DETACHED_PART.into(), changed.into_bytes());
    let plans = invalid
        .inspect()
        .expect("unauthorized target remains inspectable");
    let target = plans
        .iter()
        .find(|plan| plan.report.part_name == ARCHIVE_PART)
        .expect("primary signature");
    assert!(
        !target.report.integrity_valid && target.validation_timestamps.is_empty(),
        "sidecar cannot be rebound to the other signature"
    );
}

#[test]
fn v122_archive_recreates_explicit_includes_and_authenticates_detached_signed_properties() {
    const FIXTURE: &[u8] = include_bytes!(
        "../../../office-io-common/tests/fixtures/office-signatures/archive-v122.xml"
    );
    const VALIDATION: &[u8] = include_bytes!(
        "../../../office-io-common/tests/fixtures/office-signatures/archive-v122-properties.xml"
    );
    const SIGNED: &[u8] = include_bytes!(
        "../../../office-io-common/tests/fixtures/office-signatures/archive-v122-signed.xml"
    );
    const VALIDATION_PART: &str = "_xmlsignatures/legacy.xml";
    const SIGNED_PART: &str = "_xmlsignatures/signed.xml";
    let input = archive_input();
    let open = || {
        let mut package =
            SignaturePackage::read(&input, 4_000_000, 1_000_000).expect("OPC fixture");
        package.parts.insert(ARCHIVE_PART.into(), FIXTURE.to_vec());
        package
            .parts
            .insert(VALIDATION_PART.into(), VALIDATION.to_vec());
        package.parts.insert(SIGNED_PART.into(), SIGNED.to_vec());
        package
    };
    let plan = |package: &SignaturePackage| {
        package
            .inspect()
            .expect("signature plans")
            .into_iter()
            .find(|plan| plan.report.part_name == ARCHIVE_PART)
            .expect("target signature in the graph")
    };
    let original = open();
    let verified = plan(&original);
    assert!(
        verified.report.integrity_valid,
        "both the detached subtree and fully signed source bytes match SignedInfo"
    );
    assert_eq!(
        verified.signer_indexes.as_deref(),
        Some([1].as_slice()),
        "the detached SigningCertificate selects the actual signer"
    );
    let main = std::str::from_utf8(FIXTURE).expect("UTF-8 signature fixture");
    for (version, expected) in [("v1.2.2", true), ("v1.1.1", false)] {
        let mut variant = open();
        let xml = main.replace(
            "http://uri.etsi.org/01903#SignedProperties",
            &format!("http://uri.etsi.org/01903/{version}#SignedProperties"),
        );
        variant.parts.insert(ARCHIVE_PART.into(), xml.into_bytes());
        let variant = plan(&variant);
        assert_eq!(
            variant.report.integrity_valid, expected,
            "the typed reference validates against its own namespace"
        );
        assert!(
            variant.validation_timestamps.is_empty(),
            "modifying SignedInfo changes the archived imprint"
        );
    }
    assert_eq!(
        verified.report.unsigned_parts,
        [VALIDATION_PART],
        "archive evidence does not masquerade as signed author content"
    );
    assert_eq!(
        verified.validation_timestamps.len(),
        1,
        "the independent v1.2.2 archive imprint validates"
    );
    assert!(
        verified.validation_timestamp_problems.is_empty(),
        "the Includes resolve to the original signature and detached properties"
    );
    let timestamp = &verified.validation_timestamps[0];
    assert!(
        office_io_common::opc_signature_timestamp::inspect_with_certificates(
            &timestamp.token,
            office_io_common::opc_signature_timestamp::TimestampInput::Imprint(
                &timestamp.signed_xml
            ),
            Vec::new(),
            1_000_000,
        )
        .is_ok(),
        "the matching RFC 3161 token has parseable CMS and certificate binding"
    );

    let source = std::str::from_utf8(VALIDATION).expect("UTF-8 validation fixture");
    for invalid in [
        source.replace(r#"referencedData="true""#, r#"referencedData="false""#),
        source.replace("selected.xml#document-ref", "selected.xml#xades-ref"),
        source.replace("selected.xml#auxiliary", "unrelated.xml#auxiliary"),
        source.replace(r##"<x:Include URI="#revocation"/>"##, ""),
    ] {
        let mut changed = open();
        changed
            .parts
            .insert(VALIDATION_PART.into(), invalid.into_bytes());
        let changed = plan(&changed);
        assert!(
            changed.report.integrity_valid,
            "only unsigned timestamp instructions changed"
        );
        assert!(
            changed.validation_timestamps.is_empty()
                && !changed.validation_timestamp_problems.is_empty(),
            "an incomplete or redirected Include profile cannot validate"
        );
    }

    let mut changed = open();
    let altered = std::str::from_utf8(SIGNED)
        .expect("UTF-8 SignedProperties fixture")
        .replace("selected.xml#v122-fixture", "other.xml#v122-fixture");
    changed
        .parts
        .insert(SIGNED_PART.into(), altered.into_bytes());
    let changed = plan(&changed);
    assert!(
        !changed.report.integrity_valid && changed.validation_timestamps.is_empty(),
        "a sidecar bound to another signature fails even with unchanged SignedProperties content"
    );
}

#[test]
fn detached_xades_signed_properties_require_the_explicit_file_and_correct_signature_target() {
    const URI: &str = "https://files.example.invalid/signed-properties.xml";
    const SIGNATURE: &str =
        include_str!("../../../office-io-common/tests/fixtures/office-signatures/archive-v122.xml");
    const PROPERTIES: &str = include_str!(
        "../../../office-io-common/tests/fixtures/office-signatures/archive-v122-signed.xml"
    );
    let source = SIGNATURE
        .replace(
            "/_xmlsignatures/signed.xml?ContentType=application/xml",
            URI,
        )
        .replace(
            &format!(r#"URI="{URI}#signed""#),
            r#"xml:base="https://files.example.invalid/" URI="signed-properties.xml#signed""#,
        )
        .replace(
            r#"URI="signed.xml#qualification""#,
            r#"xml:base="https://files.example.invalid/" URI="signed-properties.xml#qualification""#,
        );
    let mut signature = conditional_format_xml::parse(&source).expect("signature source");
    let signed_info = signature
        .children
        .iter_mut()
        .find(|child| child.is(XMLDSIG_NAMESPACE, "SignedInfo"))
        .expect("SignedInfo is present");
    signed_info.replace_children(
        |child| {
            child.is(XMLDSIG_NAMESPACE, "Reference") && child.attribute_ns("", "URI") == Some(URI)
        },
        Vec::new(),
    );
    let mut package =
        SignaturePackage::read(&archive_input(), 4_000_000, 1_000_000).expect("OPC fixture");
    package
        .parts
        .insert(ARCHIVE_PART.into(), signature.render().into_bytes());
    let plan = |external: &ExternalReferences<'_>| {
        package
            .inspect_with_external_references(external)
            .expect("signature inspection remains available")
            .into_iter()
            .find(|plan| plan.report.part_name == ARCHIVE_PART)
            .expect("target signature")
    };
    let absent = plan(&ExternalReferences::default());
    assert!(
        !absent.report.integrity_valid
            && absent
                .report
                .missing_external_references
                .contains(&URI.into()),
        "the hint names the external file independently of its SignedProperties fragment"
    );

    let bound = PROPERTIES.replace(
        "selected.xml#v122-fixture",
        "/_xmlsignatures/selected.xml#v122-fixture",
    );
    let supplied =
        ExternalReferences::new([(URI, bound.as_bytes())]).expect("explicit URI binding");
    let verified = plan(&supplied);
    assert!(
        verified.report.integrity_valid && verified.report.coverage_complete,
        "the package content and detached SignedProperties digests pass independently"
    );
    assert_eq!(
        verified.signer_indexes.as_deref(),
        Some([1].as_slice()),
        "only authenticated detached properties select the actual signer"
    );

    let redirected = bound.replace(
        "/_xmlsignatures/selected.xml#",
        "/_xmlsignatures/other.xml#",
    );
    let supplied =
        ExternalReferences::new([(URI, redirected.as_bytes())]).expect("explicit URI binding");
    assert!(
        !plan(&supplied).report.integrity_valid,
        "the qualifying properties cannot select the signer of another package signature"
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
        include_bytes!("../../../office-io-common/tests/fixtures/office-signatures/tsa.der");
    const RESPONSE: &[u8] =
        include_bytes!("../../../office-io-common/tests/fixtures/office-signatures/response.tsr");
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
