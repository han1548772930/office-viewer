use std::collections::BTreeMap;

use super::{PackageProof, Part};
use crate::document_watermark::{Author, Source};
use crate::document_watermark_package_proof as proof;
use crate::sheet_watermark;

fn fixture() -> PackageProof {
    let source = Source {
        version: 1,
        author: Author {
            version: 1,
            rules: Vec::new(),
        },
        section_indices: BTreeMap::new(),
        projections: Vec::new(),
        story_associations: Vec::new(),
        physical_layout_sources: BTreeMap::new(),
        page_flows: Vec::new(),
        page_flow_dependencies: BTreeMap::new(),
        unprojected_rules: Vec::new(),
    };
    let source_xml = source
        .to_xml()
        .expect("fixture author source must be valid");
    let main_xml = format!(
        "<w:document xmlns:w=\"{}\"><w:body><w:p><w:r><w:t>Keep author text</w:t></w:r></w:p></w:body></w:document>",
        crate::document_watermark::WORD_NS
    );
    PackageProof {
        version: 1,
        source_signature: proof::source_signature(&source).expect("fixture source identity"),
        main_part: "word/document.xml".into(),
        source_part: crate::document_watermark::PART_NAME.into(),
        parts: vec![
            Part {
                part_name: "word/document.xml".into(),
                content_type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml".into(),
                byte_length: main_xml.len() as u64,
                xml: Some(main_xml),
                media_signature: None,
            },
            Part {
                part_name: crate::document_watermark::PART_NAME.into(),
                content_type: "application/xml".into(),
                byte_length: source_xml.len() as u64,
                xml: Some(source_xml),
                media_signature: None,
            },
            Part {
                part_name: "word/media/watermark.png".into(),
                content_type: "image/png".into(),
                xml: None,
                media_signature: Some(sheet_watermark::media_fingerprint(b"native resource")),
                byte_length: 15,
            },
        ],
    }
}

#[test]
fn complete_author_and_native_resource_evidence_survives_xml_envelope_reopen() {
    let current = fixture();
    let xml = current.to_xml().expect("complete proof must serialize");
    let reopened = PackageProof::from_xml(&xml).expect("complete proof must reopen");
    assert_eq!(
        reopened.source_signature, current.source_signature,
        "reopen must bind the same complete author source"
    );
    assert_eq!(
        reopened.parts[0].xml, current.parts[0].xml,
        "the projected text is retained verbatim"
    );
    assert_eq!(
        reopened.parts[2].media_signature, current.parts[2].media_signature,
        "media bytes have an independent identity"
    );
}

#[test]
fn stale_source_identity_and_ambiguous_or_missing_native_owners_are_rejected() {
    let mut changed = fixture();
    changed.source_signature = "0000000000000000".into();
    assert!(
        changed.validate().is_err(),
        "a different author source cannot authorize this package proof"
    );
    let mut changed = fixture();
    changed.parts.push(changed.parts[0].clone());
    assert!(
        changed.validate().is_err(),
        "duplicate native owners cannot be merged"
    );
    let mut changed = fixture();
    changed.parts.remove(0);
    assert!(
        changed.validate().is_err(),
        "native main content must be present"
    );
    let mut changed = fixture();
    changed.parts[0].xml = Some("<foreign/>".into());
    changed.parts[0].byte_length = "<foreign/>".len() as u64;
    assert!(
        changed.validate().is_err(),
        "another XML vocabulary is not Word main content"
    );
}

#[test]
fn binary_and_xml_evidence_cannot_be_substituted_or_made_self_referential() {
    let mut changed = fixture();
    changed.parts[2].xml = Some("<resource/>".into());
    assert!(
        changed.validate().is_err(),
        "one part cannot assert contradictory XML and binary identities"
    );
    let mut changed = fixture();
    changed.parts[2].media_signature = Some("not-a-media-fingerprint".into());
    assert!(
        changed.validate().is_err(),
        "binary proof must carry the bounded native fingerprint"
    );
    let mut changed = fixture();
    changed.parts[2].part_name = proof::PART_NAME.into();
    assert!(
        changed.validate().is_err(),
        "a proof cannot recursively include itself"
    );
}

#[test]
fn json_escape_overhead_is_bounded_before_an_entire_serialized_copy_is_allocated() {
    let value = vec!["\"\\\n作者😀"; 12];
    let expected = serde_json::to_vec(&value).expect("ordinary JSON reference");
    assert_eq!(
        super::bounded_json(&value, expected.len()).expect("exact bounded output"),
        expected,
        "bounded serializer must preserve exact JSON bytes"
    );
    let error = super::bounded_json(&value, expected.len() - 1).expect_err("escaped output budget");
    assert!(
        error.starts_with(proof::LIMIT_CODE),
        "JSON encoding overhead is a budget error, not an invalid author model"
    );
    let mut output = super::BoundedJson {
        bytes: Vec::new(),
        maximum: 5,
        limit_hit: false,
    };
    std::io::Write::write_all(&mut output, b"1234").expect("within budget");
    assert!(
        std::io::Write::write_all(&mut output, b"56").is_err(),
        "the failing chunk cannot be appended partially"
    );
    assert_eq!(
        output.bytes, b"1234",
        "budget failure retains only complete previous chunks"
    );
}

#[test]
fn evidence_count_budget_is_distinct_from_invalid_or_missing_part_identity() {
    let mut current = fixture();
    let binary = current.parts[2].clone();
    for index in 0..proof::MAX_PARTS {
        let mut part = binary.clone();
        part.part_name = format!("word/media/part{index}.png");
        current.parts.push(part);
    }
    assert!(
        current
            .validate()
            .expect_err("part count budget")
            .starts_with(proof::LIMIT_CODE),
        "auxiliary count limits must allow the writer to preserve native content"
    );
    current.parts.clear();
    assert!(
        !current
            .validate()
            .expect_err("missing package coverage")
            .starts_with(proof::LIMIT_CODE),
        "missing native identity is not a recoverable budget condition"
    );
}

#[test]
fn unknown_protocol_fields_and_oversized_part_lists_fail_before_replay() {
    let current = fixture();
    let mut json = serde_json::to_value(&current).expect("fixture proof JSON");
    json["skipNativeGuards"] = serde_json::Value::Bool(true);
    assert!(
        serde_json::from_value::<PackageProof>(json).is_err(),
        "unknown control fields must not select a permissive restore mode"
    );
    let mut changed = fixture();
    changed.parts = vec![changed.parts[0].clone(); proof::MAX_PARTS + 1];
    assert!(
        changed.validate().is_err(),
        "part budget is checked before tree traversal"
    );
}
