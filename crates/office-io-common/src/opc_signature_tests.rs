use std::collections::{BTreeMap, BTreeSet};

use crate::opc_signature;
use crate::opc_signature_certificate::DigestAlgorithm;
use crate::opc_signature_parts;
use crate::opc_signature_parts::ContentTypes;
use crate::opc_signature_xml;

fn package() -> BTreeMap<String, Vec<u8>> {
    BTreeMap::from([
        ("[Content_Types].xml".into(), format!(
            r#"<Types xmlns="{}"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="{}"/><Override PartName="/signatures/origin.sigs" ContentType="{}"/><Override PartName="/signatures/sig.xml" ContentType="{}"/></Types>"#,
            opc_signature_parts::CONTENT_TYPES_NAMESPACE, opc_signature_parts::RELATIONSHIPS_CONTENT_TYPE,
            opc_signature_parts::ORIGIN_CONTENT_TYPE, opc_signature_parts::SIGNATURE_CONTENT_TYPE).into_bytes()),
        ("signatures/origin.sigs".into(), Vec::new()),
        ("signatures/sig.xml".into(), b"<not-a-signature/>".to_vec()),
        ("docProps/author.xml".into(), b"<author>retained</author>".to_vec()),
    ])
}

#[test]
fn discovers_orphan_signatures_and_origins_without_trusting_directory_names() {
    let parts = package();
    let content = ContentTypes::parse(
        opc_signature_parts::part_xml(&parts, "[Content_Types].xml")
            .expect("fixture types must exist"),
    )
    .expect("fixture types must parse");
    let (names, errors) = opc_signature_parts::signature_parts(&parts, &content)
        .expect("orphan graph must remain inspectable");
    assert_eq!(
        names,
        ["signatures/sig.xml"],
        "typed signatures outside the conventional directory must be discovered"
    );
    assert!(
        errors
            .iter()
            .any(|error| error.contains("orphan signature origin")),
        "an unlinked origin must not be silently excluded from coverage"
    );
    assert!(
        !opc_signature_parts::excluded_from_content_signature("docProps/author.xml", &content)
            .expect("ordinary XML is typed"),
        "ordinary author data under docProps must remain signed"
    );
    let reports = opc_signature::inspect_package(&parts, 4096)
        .expect("malformed signature XML must produce an invalid report");
    assert!(
        !reports[0].report.integrity_valid,
        "malformed XML must not imply valid cryptography"
    );
    assert!(
        !reports[0].report.errors.is_empty(),
        "invalid signatures must explain their failed checks"
    );
}

#[test]
fn relationships_transform_filters_sorts_and_adds_internal_mode() {
    let xml = format!(
        r#"<Relationships xmlns="{}"><Relationship Id="z" Type="urn:a" Target="z.xml"/><Relationship Id="a" Type="urn:b" Target="a.xml"/><Relationship Id="outside" Type="urn:c" Target="https://example.test" TargetMode="External"/></Relationships>"#,
        opc_signature_parts::RELATIONSHIPS_NAMESPACE
    );
    let ids = BTreeSet::from(["z".into(), "a".into()]);
    let (bytes, found) = opc_signature_parts::relationship_transform(
        &xml,
        &ids,
        &BTreeSet::new(),
        opc_signature_xml::C14N,
        4096,
    )
    .expect("selected relationships must canonicalize");
    let text = String::from_utf8(bytes).expect("canonical XML is UTF-8");
    assert_eq!(found, ids, "every requested ID must have been resolved");
    assert!(
        text.find("Id=\"a\"") < text.find("Id=\"z\""),
        "OPC relationship order is sorted by Id"
    );
    assert_eq!(
        text.matches("TargetMode=\"Internal\"").count(),
        2,
        "implicit Internal must become explicit before hashing"
    );
    assert!(
        !text.contains("outside"),
        "unselected external links must not enter the signed node set"
    );
    assert!(
        opc_signature_parts::relationship_transform(
            &xml,
            &BTreeSet::from(["missing".into()]),
            &BTreeSet::new(),
            opc_signature_xml::C14N,
            4096
        )
        .is_err(),
        "a missing selected relationship cannot be treated as an empty success"
    );
}

#[test]
fn uri_resolution_rejects_encoded_aliases_and_root_escape() {
    assert_eq!(
        opc_signature_parts::resolve_relationship_target(
            "xl/workbook.xml",
            "../data/%E4%B8%AD.xml"
        )
        .expect("safe UTF-8 part"),
        "data/中.xml"
    );
    for target in [
        "../../outside.xml",
        "%2foutside.xml",
        "%252foutside.xml",
        "file:///x",
        "../a//b",
    ] {
        assert!(
            opc_signature_parts::resolve_relationship_target("xl/workbook.xml", target).is_err(),
            "ambiguous target must be rejected: {target}"
        );
    }
}

#[test]
fn unknown_digest_or_signature_algorithm_never_falls_back() {
    assert!(
        DigestAlgorithm::from_uri("urn:unknown").is_err(),
        "unknown digest must not silently use SHA-256"
    );
    assert!(
        opc_signature::SignatureAlgorithm::parse("urn:unknown").is_err(),
        "unknown XMLDSIG algorithm must remain unsupported"
    );
    assert_eq!(
        DigestAlgorithm::Sha256.digest(b"abc"),
        [
            0xba, 0x78, 0x16, 0xbf, 0x8f, 0x01, 0xcf, 0xea, 0x41, 0x41, 0x40, 0xde, 0x5d, 0xae,
            0x22, 0x23, 0xb0, 0x03, 0x61, 0xa3, 0x96, 0x17, 0x7a, 0x9c, 0xb4, 0x10, 0xff, 0x61,
            0xf2, 0x00, 0x15, 0xad
        ],
        "digest must match the published SHA-256 vector"
    );
}
