//! Budget omission preserves every native byte and rejects changed/shared ownership.

use std::collections::BTreeMap;
use std::io::{Cursor, Read};

use office_io_common::conditional_format_xml as native;
use office_io_common::document_custom_xml as opc;
use office_io_common::document_watermark::{Author, Source};
use office_io_common::document_watermark_package_proof as proof;
use office_io_common::document_watermark_page_flow as flow;
use zip::ZipArchive;

use super::{Finish, OWNER, RELATIONSHIP_ID};
use crate::opc::Package;

fn fixture() -> (Package, Source) {
    let mut source = Source {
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
    let mut package = Package::new();
    package
        .add_xml(
            OWNER,
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
            format!(
                "<w:document xmlns:w=\"{}\"><w:body><w:p/></w:body></w:document>",
                office_io_common::document_watermark::WORD_NS
            ),
        )
        .expect("native main fixture");
    package
        .add_xml(
            office_io_common::document_watermark::PART_NAME,
            "application/xml",
            source.to_xml().expect("author source fixture"),
        )
        .expect("source owner fixture");
    package
        .add_relationship(
            Some(OWNER),
            "source",
            opc::CUSTOM_XML_RELATIONSHIP,
            "../customXml/officeDocumentWatermark.xml",
            false,
        )
        .expect("source edge fixture");
    super::prepare(&mut package).expect("reserve one independent proof edge");
    for (name, xml) in [
        (
            "word/_rels/document.xml.rels",
            package
                .relationships_xml(OWNER)
                .expect("generated relationships")
                .expect("main owner edges"),
        ),
        ("[Content_Types].xml", package.content_types()),
    ] {
        source.page_flow_dependencies.insert(
            name.into(),
            flow::signature(&native::parse(&xml).expect("package guard XML")),
        );
    }
    package
        .rewrite_xml(office_io_common::document_watermark::PART_NAME, |_| {
            Ok(source.to_xml().expect("final fixture guards"))
        })
        .expect("final source fixture");
    (package, source)
}

fn read(archive: &mut ZipArchive<Cursor<Vec<u8>>>, path: &str) -> Vec<u8> {
    let mut bytes = Vec::new();
    archive
        .by_name(path)
        .expect("retained native part")
        .read_to_end(&mut bytes)
        .expect("retained native bytes");
    bytes
}

#[test]
fn oversized_evidence_keeps_native_bytes_and_refreshes_only_package_dependency_guards() {
    let (mut package, mut source) = fixture();
    let original_main = package
        .xml_bytes(OWNER)
        .expect("main bytes")
        .expect("main owner")
        .to_vec();
    let payload = format!(
        "<nativePayload>{}</nativePayload>",
        "x".repeat(proof::MAX_JSON_BYTES)
    );
    package
        .add_xml("word/payload.xml", "application/xml", payload.clone())
        .expect("large native resource");
    package
        .add_relationship(
            Some(OWNER),
            "payload",
            "urn:office-test:payload",
            "payload.xml",
            false,
        )
        .expect("native resource edge");
    let completion =
        super::finish(&mut package, &mut source).expect("native export survives budget");
    assert!(
        matches!(completion, Finish::ExceedsBudget { .. }),
        "this complete XML evidence exceeds the auxiliary budget"
    );
    assert!(
        !package.contains_part(proof::PART_NAME),
        "no incomplete proof is published"
    );
    assert!(
        !package.contains_relationship(Some(OWNER), RELATIONSHIP_ID),
        "only the reserved proof edge is withdrawn"
    );
    assert!(
        package.contains_relationship(Some(OWNER), "source")
            && package.contains_relationship(Some(OWNER), "payload"),
        "author and native resource edges must remain owned"
    );
    let mut archive = ZipArchive::new(Cursor::new(package.finish().expect("native ZIP export")))
        .expect("native ZIP reopen");
    assert_eq!(
        read(&mut archive, OWNER),
        original_main,
        "native main content stays byte identical"
    );
    assert_eq!(
        read(&mut archive, "word/payload.xml"),
        payload.as_bytes(),
        "budget omission cannot discard a large native resource"
    );
    for path in ["word/_rels/document.xml.rels", "[Content_Types].xml"] {
        let xml = String::from_utf8(read(&mut archive, path)).expect("guard UTF-8");
        assert_eq!(
            source.page_flow_dependencies[path],
            flow::signature(&native::parse(&xml).expect("final guard XML")),
            "{path} must bind the actual final graph after omission"
        );
    }
    let reopened = Source::from_xml(
        &String::from_utf8(read(
            &mut archive,
            office_io_common::document_watermark::PART_NAME,
        ))
        .expect("retained author UTF-8"),
    )
    .expect("retained author reopen");
    assert_eq!(
        reopened.page_flow_dependencies, source.page_flow_dependencies,
        "the persisted author guards must match the final package"
    );
}

#[test]
fn part_count_budget_preserves_all_native_resources_and_their_edges() {
    let (mut package, mut source) = fixture();
    for index in 0..proof::MAX_PARTS {
        package
            .add_binary(
                &format!("word/media/resource{index}.bin"),
                "application/octet-stream",
                vec![index as u8],
            )
            .expect("independent native part");
    }
    let completion = super::finish(&mut package, &mut source).expect("bounded native export");
    assert!(
        matches!(completion, Finish::ExceedsBudget { .. }),
        "all native resources remain available even when proof count is exceeded"
    );
    assert_eq!(
        package.proof_parts().count(),
        proof::MAX_PARTS + 2,
        "only the proof leaf may be removed"
    );
    assert!(package.finish().is_ok(), "native ZIP remains complete");
}

#[test]
fn budget_omission_cannot_remove_a_changed_shared_or_preserved_proof_owner() {
    for scenario in ["changed", "shared", "preserved"] {
        let (mut package, mut source) = fixture();
        package
            .add_xml(
                "word/oversized.xml",
                "application/xml",
                format!("<x>{}</x>", "a".repeat(proof::MAX_JSON_BYTES)),
            )
            .expect("oversized native resource");
        match scenario {
            "changed" => package
                .rewrite_xml(proof::PART_NAME, |_| Ok("<authorData/>".into()))
                .expect("changed reservation"),
            "shared" => package
                .add_relationship(
                    Some(OWNER),
                    "authorAlias",
                    opc::CUSTOM_XML_RELATIONSHIP,
                    "../customXml/officeDocumentWatermarkPackageProof.xml",
                    false,
                )
                .expect("another generated owner"),
            _ => {
                package
                    .add_xml("customXml/other.xml", "application/xml", "<author/>".into())
                    .expect("preserved owner");
                let xml = format!(
                    "<Relationships xmlns=\"{}\"><Relationship Id=\"other\" \
                    Type=\"{}\" Target=\"officeDocumentWatermarkPackageProof.xml\"/></Relationships>",
                    opc::RELATIONSHIP_NAMESPACE,
                    opc::CUSTOM_XML_RELATIONSHIP
                );
                package
                    .add_preserved_relationships("customXml/other.xml", xml.into_bytes())
                    .expect("preserved owner edge");
            }
        }
        let before = package
            .xml_bytes(proof::PART_NAME)
            .expect("proof bytes")
            .expect("proof owner")
            .to_vec();
        assert!(
            super::finish(&mut package, &mut source).is_err(),
            "changed/shared reservation must reject omission: {scenario}"
        );
        assert_eq!(
            package
                .xml_bytes(proof::PART_NAME)
                .expect("proof survives")
                .expect("proof owner survives"),
            before,
            "failed removal cannot mutate author resource bytes: {scenario}"
        );
        assert!(
            package.contains_relationship(Some(OWNER), RELATIONSHIP_ID),
            "failed removal cannot partially detach the reserved edge: {scenario}"
        );
    }
}

#[test]
fn malformed_native_evidence_is_an_error_instead_of_a_budget_warning() {
    let (mut package, mut source) = fixture();
    package
        .add_xml("word/malformed.xml", "application/xml", "<unclosed>".into())
        .expect("malformed evidence fixture");
    let error = match super::finish(&mut package, &mut source) {
        Err(error) => error,
        Ok(_) => panic!("malformed evidence cannot publish or omit a proof as a valid export"),
    };
    assert!(
        !error.message.starts_with(proof::LIMIT_CODE),
        "only genuine budget failure permits native-only export"
    );
    assert!(
        package.contains_part(proof::PART_NAME),
        "validation failure does not delete resources"
    );
}
