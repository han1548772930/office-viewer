use std::collections::BTreeMap;

use crate::document_custom_xml as opc;
use crate::document_watermark::{Author, Source};
use crate::document_watermark_package_proof::{self as proof, PackageProof, Part};

use super::verify;

const WORD: &str = crate::document_watermark::WORD_NS;
const REL: &str = crate::document_watermark::REL_NS;
const REL_BASE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
const MAIN_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";

fn source() -> Source {
    Source {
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
    }
}

fn xml(name: &str, kind: &str, body: String) -> Part {
    Part::from_xml(name.into(), kind.into(), body)
}

fn relationships(name: &str, entries: &[(&str, &str, &str)]) -> Part {
    let mut body = String::new();
    for (id, kind, target) in entries {
        body.push_str(&format!(
            "<Relationship Id=\"{id}\" Type=\"{REL_BASE}{kind}\" Target=\"{target}\"/>"
        ));
    }
    xml(
        name,
        opc::RELATIONSHIP_CONTENT_TYPE,
        format!(
            "<Relationships xmlns=\"{}\">{body}</Relationships>",
            opc::RELATIONSHIP_NAMESPACE
        ),
    )
}

fn fixture() -> (PackageProof, Source) {
    let source = source();
    let parts = vec![
        xml(
            "word/document.xml",
            MAIN_TYPE,
            format!(
                "<w:document xmlns:w=\"{WORD}\" xmlns:r=\"{REL}\"><w:body><w:p><w:pPr>\
             <w:spacing w:before=\"0\" w:after=\"0\" w:line=\"300\" w:lineRule=\"exact\"/><w:jc w:val=\"left\"/>\
             </w:pPr><w:r><w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\" w:eastAsia=\"Aptos\"/>\
             <w:b w:val=\"0\"/><w:color w:val=\"112233\"/></w:rPr><w:t xml:space=\"preserve\">Author text</w:t>\
             </w:r><w:r><w:footnoteReference w:id=\"1\"/></w:r></w:p><w:p><w:r><w:br w:type=\"page\"/></w:r></w:p>\
             <w:sectPr><w:headerReference w:type=\"default\" r:id=\"header-default\"/>\
             <w:headerReference w:type=\"even\" r:id=\"header-even\"/><w:cols w:equalWidth=\"1\" w:num=\"1\" w:sep=\"0\" w:space=\"270\"/>\
             <w:pgSz w:w=\"12000\" w:h=\"16000\"/></w:sectPr></w:body></w:document>"
            ),
        ),
        xml(
            "word/styles.xml",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml",
            format!(
                "<w:styles xmlns:w=\"{WORD}\"><w:docDefaults><w:rPrDefault><w:rPr>\
             <w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\" w:eastAsia=\"Aptos\"/><w:color w:val=\"112233\"/>\
             </w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"300\" w:lineRule=\"exact\"/>\
             <w:jc w:val=\"left\"/></w:pPr></w:pPrDefault></w:docDefaults>\
             <w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/><w:qFormat/></w:style></w:styles>"
            ),
        ),
        xml(
            "word/footnotes.xml",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
            format!(
                "<w:footnotes xmlns:w=\"{WORD}\"><w:footnote w:id=\"1\"><w:p><w:r><w:t>Author note</w:t></w:r></w:p></w:footnote></w:footnotes>"
            ),
        ),
        xml(
            "word/header1.xml",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml",
            format!(
                "<w:hdr xmlns:w=\"{WORD}\" xmlns:r=\"{REL}\"><w:p><w:r><w:t>Author header</w:t></w:r><w:r><w:drawing><box r:embed=\"image\" width=\"90\"/></w:drawing></w:r></w:p></w:hdr>"
            ),
        ),
        xml(
            "word/header3.xml",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml",
            format!(
                "<w:hdr xmlns:w=\"{WORD}\"><w:p><w:r><w:t>Even header</w:t></w:r></w:p></w:hdr>"
            ),
        ),
        xml(
            crate::document_watermark::PART_NAME,
            "application/xml",
            source.to_xml().expect("fixture author envelope"),
        ),
        Part::from_media(
            "word/media/original.png".into(),
            "image/png".into(),
            b"original native image bytes",
        ),
        relationships(
            "word/_rels/document.xml.rels",
            &[
                ("styles", "styles", "styles.xml"),
                ("notes", "footnotes", "footnotes.xml"),
                ("header-default", "header", "header1.xml"),
                ("header-even", "header", "header3.xml"),
                (
                    "source",
                    "customXml",
                    "../customXml/officeDocumentWatermark.xml",
                ),
                (
                    "proof",
                    "customXml",
                    "../customXml/officeDocumentWatermarkPackageProof.xml",
                ),
            ],
        ),
        relationships(
            "word/_rels/header1.xml.rels",
            &[("image", "image", "media/original.png")],
        ),
        relationships(
            "_rels/.rels",
            &[("document", "officeDocument", "word/document.xml")],
        ),
        xml(
            "[Content_Types].xml",
            "application/xml",
            "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"/>"
                .into(),
        ),
    ];
    (
        PackageProof::new(
            &source,
            "word/document.xml".into(),
            crate::document_watermark::PART_NAME.into(),
            parts,
        )
        .expect("complete fixture proof"),
        source,
    )
}

fn rewrite(part: &mut Part, from: &str, to: &str) {
    if let Some(value) = &mut part.xml {
        *value = value.replace(from, to);
        part.byte_length = value.len() as u64;
    }
}

fn office_rewrite(proof: &PackageProof) -> Vec<Part> {
    let mut parts = proof.parts.clone();
    for part in &mut parts {
        rewrite(part, "header3.xml", "header2.xml");
        rewrite(part, "media/original.png", "media/image9.png");
        rewrite(part, "officeDocumentWatermark.xml", "item1.xml");
        rewrite(part, "header-default", "rId9");
        rewrite(part, "header-even", "rId10");
        rewrite(part, "Id=\"image\"", "Id=\"rId11\"");
        rewrite(part, "r:embed=\"image\"", "r:embed=\"rId11\"");
        rewrite(part, "w:styleId=\"Normal\"", "w:styleId=\"a\"");
        rewrite(part, "w:id=\"1\"", "w:id=\"2\"");
        if part.part_name == "word/document.xml" {
            rewrite(
                part,
                "<w:p>",
                "<w:p xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" w14:paraId=\"ABC12345\" w:rsidR=\"00112233\">",
            );
            rewrite(
                part,
                "<w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"300\" w:lineRule=\"exact\"/><w:jc w:val=\"left\"/></w:pPr>",
                "",
            );
            rewrite(
                part,
                "<w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\" w:eastAsia=\"Aptos\"/><w:b w:val=\"0\"/><w:color w:val=\"112233\"/></w:rPr>",
                "",
            );
            rewrite(part, " xml:space=\"preserve\"", "");
            rewrite(part, " w:equalWidth=\"1\" w:num=\"1\" w:sep=\"0\"", "");
            rewrite(
                part,
                "<w:t>Author text</w:t>",
                "<w:lastRenderedPageBreak/><w:t>Author text</w:t>",
            );
        }
        part.part_name = match part.part_name.as_str() {
            "word/header3.xml" => "word/header2.xml".into(),
            "word/media/original.png" => "word/media/image9.png".into(),
            crate::document_watermark::PART_NAME => "customXml/item1.xml".into(),
            _ => part.part_name.clone(),
        };
    }
    parts
}

fn verify_current(
    proof: &PackageProof,
    parts: &[Part],
    source: &Source,
) -> Result<super::VerifiedPackage, String> {
    verify(
        proof,
        parts,
        "word/document.xml",
        "customXml/item1.xml",
        proof::PART_NAME,
        source,
    )
}

#[test]
fn rewritten_native_ids_prefixes_defaults_and_media_aliases_preserve_complete_content() {
    let (proof, source) = fixture();
    let current = office_rewrite(&proof);
    let restored = verify_current(&proof, &current, &source)
        .expect("unchanged effective native content must verify");
    assert_eq!(
        restored
            .binary_aliases
            .get("word/media/original.png")
            .map(String::as_str),
        Some("word/media/image9.png"),
        "the exact image bytes receive an explicit old-name alias"
    );
    assert_eq!(
        restored
            .xml_replacements
            .get("word/document.xml")
            .map(Vec::as_slice),
        proof.parts[0].xml.as_ref().map(|xml| xml.as_bytes()),
        "old native guards run on the verified original serialization"
    );
}

#[test]
fn author_text_notes_headers_geometry_and_effective_format_edits_reject_replay() {
    let (proof, source) = fixture();
    for (name, from, to) in [
        ("word/document.xml", "Author text", "Actual Office edit"),
        ("word/footnotes.xml", "Author note", "Changed note"),
        ("word/header1.xml", "Author header", "Changed header"),
        ("word/header1.xml", "width=\"90\"", "width=\"91\""),
        (
            "word/document.xml",
            "<w:r><w:lastRenderedPageBreak/>",
            "<w:r><w:rPr><w:b/></w:rPr><w:lastRenderedPageBreak/>",
        ),
        (
            "word/styles.xml",
            "w:ascii=\"Arial\"",
            "w:ascii=\"Georgia\"",
        ),
    ] {
        let mut current = office_rewrite(&proof);
        let part = current
            .iter_mut()
            .find(|part| part.part_name == name)
            .expect("mutation owner must exist");
        rewrite(part, from, to);
        assert!(
            verify_current(&proof, &current, &source).is_err(),
            "a real native mutation in {name} must retain current Office content"
        );
    }
}

#[test]
fn replaced_media_stale_sources_and_duplicate_note_identities_reject_replay() {
    let (proof, source) = fixture();
    let mut current = office_rewrite(&proof);
    let index = current
        .iter()
        .position(|part| part.part_name == "word/media/image9.png")
        .expect("fixture native media");
    current[index] = Part::from_media(
        "word/media/image9.png".into(),
        "image/png".into(),
        b"replaced native image bytes",
    );
    assert!(
        verify_current(&proof, &current, &source).is_err(),
        "media replacement cannot be authorized by old XML"
    );
    let mut changed = source.clone();
    changed
        .section_indices
        .insert("external-editor-section".into(), 0);
    assert!(
        verify_current(&proof, &office_rewrite(&proof), &changed).is_err(),
        "the proof binds the complete current source"
    );
    let mut current = office_rewrite(&proof);
    let part = current
        .iter_mut()
        .find(|part| part.part_name == "word/footnotes.xml")
        .expect("fixture notes");
    rewrite(
        part,
        "</w:footnotes>",
        "<w:footnote w:id=\"2\"><w:p/></w:footnote></w:footnotes>",
    );
    assert!(
        verify_current(&proof, &current, &source).is_err(),
        "duplicate current note owners are ambiguous"
    );
}

#[test]
fn unknown_extensions_unrecorded_resources_and_dangling_edges_reject_replay() {
    let (proof, source) = fixture();
    for (name, from, to) in [
        (
            "word/document.xml",
            "<w:body>",
            "<w:body xmlns:external=\"urn:external-editor\" external:meaning=\"edited\">",
        ),
        (
            "word/_rels/header1.xml.rels",
            "media/image9.png",
            "media/missing.png",
        ),
        (
            "word/styles.xml",
            "</w:styles>",
            "<external:styleSemantics xmlns:external=\"urn:external-editor\"/></w:styles>",
        ),
    ] {
        let mut current = office_rewrite(&proof);
        rewrite(
            current
                .iter_mut()
                .find(|part| part.part_name == name)
                .expect("mutation owner"),
            from,
            to,
        );
        assert!(
            verify_current(&proof, &current, &source).is_err(),
            "unknown or dangling semantics in {name} must reject replay"
        );
    }
    let mut current = office_rewrite(&proof);
    current.push(xml(
        "customXml/new-author-data.xml",
        "application/xml",
        "<data>New author data</data>".into(),
    ));
    assert!(
        verify_current(&proof, &current, &source).is_err(),
        "an unrecorded author store cannot be discarded"
    );
}

#[test]
fn property_containers_boolean_children_and_cache_extensions_cannot_disappear() {
    let (proof, source) = fixture();
    for (name, from, to) in [
        (
            "word/styles.xml",
            "<w:styles ",
            "<w:styles xmlns:author=\"urn:author\" author:rule=\"new\" ",
        ),
        (
            "word/styles.xml",
            "<w:docDefaults>",
            "<w:docDefaults xmlns:author=\"urn:author\" author:rule=\"new\">",
        ),
        (
            "word/styles.xml",
            "<w:rPrDefault>",
            "<w:rPrDefault xmlns:author=\"urn:author\" author:rule=\"new\">",
        ),
        (
            "word/styles.xml",
            "<w:pPr>",
            "<w:pPr xmlns:author=\"urn:author\" author:rule=\"new\">",
        ),
        (
            "word/styles.xml",
            "<w:rPr>",
            "<w:rPr xmlns:author=\"urn:author\" author:rule=\"new\">",
        ),
        (
            "word/styles.xml",
            "</w:docDefaults>",
            "<author:defaults xmlns:author=\"urn:author\"/></w:docDefaults>",
        ),
        (
            "word/document.xml",
            "<w:lastRenderedPageBreak/>",
            "<w:lastRenderedPageBreak xmlns:author=\"urn:author\" author:rule=\"new\"/>",
        ),
        (
            "word/document.xml",
            "<w:lastRenderedPageBreak/>",
            "<w:lastRenderedPageBreak><author:rule xmlns:author=\"urn:author\"/></w:lastRenderedPageBreak>",
        ),
        (
            "word/document.xml",
            "<w:r><w:lastRenderedPageBreak/>",
            "<w:r><w:rPr><w:b w:val=\"0\"><author:rule xmlns:author=\"urn:author\"/></w:b></w:rPr><w:lastRenderedPageBreak/>",
        ),
        (
            "word/document.xml",
            "<w:r><w:lastRenderedPageBreak/>",
            "<w:r><w:rPr xmlns:author=\"urn:author\" author:rule=\"new\"/><w:lastRenderedPageBreak/>",
        ),
        (
            "word/styles.xml",
            "</w:styles>",
            "<w:style w:type=\"paragraph\" w:styleId=\"NewAuthorStyle\" w:customStyle=\"1\"><w:name w:val=\"New Author Style\"/><w:rPr><w:b/></w:rPr></w:style></w:styles>",
        ),
        (
            "word/styles.xml",
            "<w:rPrDefault>",
            "<w:rPrDefault><?author preserve?></w:rPrDefault><w:rPrDefault>",
        ),
    ] {
        let mut current = office_rewrite(&proof);
        let part = current
            .iter_mut()
            .find(|part| part.part_name == name)
            .expect("mutation owner exists");
        assert!(
            part.xml.as_ref().is_some_and(|xml| xml.contains(from)),
            "mutation must apply to {name}: {from}"
        );
        rewrite(part, from, to);
        assert!(
            verify_current(&proof, &current, &source).is_err(),
            "unknown author semantics in {name} must preserve the current package: {to}"
        );
    }
}

#[test]
fn edge_whitespace_requires_the_same_preservation_attribute() {
    let (mut proof, source) = fixture();
    rewrite(
        &mut proof.parts[0],
        ">Author text</w:t>",
        "> Author text </w:t>",
    );
    proof = PackageProof::new(&source, proof.main_part, proof.source_part, proof.parts)
        .expect("whitespace fixture");
    let mut current = office_rewrite(&proof);
    rewrite(
        current
            .iter_mut()
            .find(|part| part.part_name == "word/document.xml")
            .expect("main owner"),
        "> Author text </w:t>",
        " xml:space=\"preserve\"> Author text </w:t>",
    );
    assert!(
        verify_current(&proof, &current, &source).is_ok(),
        "unchanged edge whitespace and preserve must verify"
    );
    rewrite(
        current
            .iter_mut()
            .find(|part| part.part_name == "word/document.xml")
            .expect("main owner"),
        " xml:space=\"preserve\"",
        " xml:space=\"default\"",
    );
    assert!(
        verify_current(&proof, &current, &source).is_err(),
        "a change to significant whitespace handling must reject replay"
    );
}

#[test]
fn only_verified_empty_office_builtin_styles_may_be_added() {
    let (proof, source) = fixture();
    let additions = "<w:style w:type=\"character\" w:default=\"1\" w:styleId=\"word-default\"><w:name w:val=\"Default Paragraph Font\"/><w:uiPriority w:val=\"1\"/><w:semiHidden/><w:unhideWhenUsed/></w:style>\
        <w:style w:type=\"numbering\" w:default=\"1\" w:styleId=\"word-no-list\"><w:name w:val=\"No List\"/><w:uiPriority w:val=\"99\"/></w:style>\
        <w:style w:type=\"table\" w:default=\"1\" w:styleId=\"word-normal-table\"><w:name w:val=\"Normal Table\"/><w:uiPriority w:val=\"99\"/>\
        <w:tblPr><w:tblInd w:w=\"0\" w:type=\"dxa\"/><w:tblCellMar><w:top w:w=\"0\" w:type=\"dxa\"/>\
        <w:left w:w=\"108\" w:type=\"dxa\"/><w:bottom w:w=\"0\" w:type=\"dxa\"/><w:right w:w=\"108\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr></w:style>";
    let mut current = office_rewrite(&proof);
    rewrite(
        current
            .iter_mut()
            .find(|part| part.part_name == "word/styles.xml")
            .expect("styles owner"),
        "</w:styles>",
        &format!("{additions}</w:styles>"),
    );
    assert!(
        verify_current(&proof, &current, &source).is_ok(),
        "the three observed Word default styles preserve native semantics"
    );
    for (from, to) in [
        (
            "w:styleId=\"word-default\"",
            "w:styleId=\"word-default\" w:customStyle=\"1\"",
        ),
        ("w:w=\"108\"", "w:w=\"109\""),
        (
            "<w:uiPriority w:val=\"1\"/>",
            "<w:rPr><w:b/></w:rPr><w:uiPriority w:val=\"1\"/>",
        ),
    ] {
        let mut changed = current.clone();
        rewrite(
            changed
                .iter_mut()
                .find(|part| part.part_name == "word/styles.xml")
                .expect("styles owner"),
            from,
            to,
        );
        assert!(
            verify_current(&proof, &changed, &source).is_err(),
            "a user style or changed default {to} must retain current Office content"
        );
    }
}

#[test]
fn table_look_normalization_preserves_unknown_bits_and_rejects_invalid_boolean_values() {
    let (mut proof, source) = fixture();
    rewrite(
        &mut proof.parts[0],
        "</w:body>",
        "<w:tbl><w:tblPr><w:tblLook w:val=\"04A0\"/></w:tblPr></w:tbl></w:body>",
    );
    proof = PackageProof::new(&source, proof.main_part, proof.source_part, proof.parts)
        .expect("table look fixture");
    let mut current = office_rewrite(&proof);
    rewrite(
        current
            .iter_mut()
            .find(|part| part.part_name == "word/document.xml")
            .expect("main owner"),
        "w:val=\"04A0\"/>",
        "w:val=\"04a0\" w:firstRow=\"1\" w:lastRow=\"0\" w:firstColumn=\"1\" w:lastColumn=\"0\" w:noHBand=\"0\" w:noVBand=\"1\"/>",
    );
    assert!(
        verify_current(&proof, &current, &source).is_ok(),
        "known bit mask and explicit Office booleans must agree"
    );
    for (from, to) in [
        ("04a0", "84a0"),
        ("04a0", "ZZZZ"),
        ("w:lastRow=\"0\"", "w:lastRow=\"invalid\""),
    ] {
        let mut changed = current.clone();
        rewrite(
            changed
                .iter_mut()
                .find(|part| part.part_name == "word/document.xml")
                .expect("main owner"),
            from,
            to,
        );
        assert!(
            verify_current(&proof, &changed, &source).is_err(),
            "unknown bit masks and invalid boolean values must reject replay: {to}"
        );
    }
}

#[test]
fn optional_office_metadata_cannot_hide_author_extensions_or_extra_resource_edges() {
    let (proof, source) = fixture();
    let font = format!(
        "<w:fonts xmlns:w=\"{WORD}\"><w:font w:name=\"Arial\"><w:family w:val=\"swiss\"/></w:font></w:fonts>"
    );
    let mut current = office_rewrite(&proof);
    current.push(xml(
        "word/fontTable.xml",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml",
        font,
    ));
    rewrite(
        current
            .iter_mut()
            .find(|part| part.part_name == "word/_rels/document.xml.rels")
            .expect("main relationship owner"),
        "</Relationships>",
        &format!(
            "<Relationship Id=\"fontHints\" Type=\"{REL_BASE}fontTable\" Target=\"fontTable.xml\"/></Relationships>"
        ),
    );
    assert!(
        verify_current(&proof, &current, &source).is_ok(),
        "plain Office font hints may be added without changing layout"
    );
    for (from, to) in [
        (
            "<w:fonts ",
            "<w:fonts xmlns:ext=\"urn:test\" ext:author=\"new\" ",
        ),
        (
            "<w:font w:name=\"Arial\">",
            "<w:font w:name=\"Arial\">author text",
        ),
        (
            "<w:family w:val=\"swiss\"/>",
            "<w:family w:val=\"swiss\"><!--author--></w:family>",
        ),
    ] {
        let mut changed = current.clone();
        rewrite(
            changed
                .iter_mut()
                .find(|part| part.part_name == "word/fontTable.xml")
                .expect("font hint owner"),
            from,
            to,
        );
        assert!(
            verify_current(&proof, &changed, &source).is_err(),
            "optional font hints cannot hide author content: {to}"
        );
    }
}

#[test]
fn two_renamed_equal_xml_candidates_require_unambiguous_current_ownership() {
    let (mut proof, source) = fixture();
    proof.parts.push(xml(
        "customXml/native.xml",
        "application/xml",
        "<native>same bytes</native>".into(),
    ));
    proof = PackageProof::new(&source, proof.main_part, proof.source_part, proof.parts)
        .expect("independent native author owner");
    let mut current = office_rewrite(&proof);
    let owner = current
        .iter_mut()
        .find(|part| part.part_name == "customXml/native.xml")
        .expect("native author owner");
    owner.part_name = "customXml/renamed1.xml".into();
    current.push(xml(
        "customXml/renamed2.xml",
        "application/xml",
        "<native>same bytes</native>".into(),
    ));
    assert!(
        verify_current(&proof, &current, &source).is_err(),
        "equal bytes cannot authorize choosing an arbitrary renamed author owner"
    );
}

#[test]
fn optional_custom_xml_properties_are_limited_to_the_exact_internal_owner_and_schema() {
    let (proof, source) = fixture();
    let mut current = office_rewrite(&proof);
    current.push(xml("customXml/itemProps1.xml", opc::CUSTOM_XML_PROPERTIES_CONTENT_TYPE,
        format!("<ds:datastoreItem xmlns:ds=\"{}\" ds:itemID=\"{{12345678-1234-1234-1234-123456789abc}}\">\
            <ds:schemaRefs><ds:schemaRef ds:uri=\"{}\"/></ds:schemaRefs></ds:datastoreItem>",
            opc::CUSTOM_XML_NAMESPACE, crate::document_watermark::NAMESPACE)));
    current.push(relationships(
        "customXml/_rels/item1.xml.rels",
        &[("properties", "customXmlProps", "itemProps1.xml")],
    ));
    let verified = verify_current(&proof, &current, &source);
    assert!(
        verified.is_ok(),
        "Word may attach plain schema properties to this exact internal author source: {verified:?}"
    );
    for (from, to) in [
        (
            "<ds:schemaRefs>",
            "<ds:schemaRefs xmlns:ext=\"urn:author\" ext:extra=\"1\">",
        ),
        (
            crate::document_watermark::NAMESPACE,
            "urn:author:unverified-schema",
        ),
        (
            "</ds:datastoreItem>",
            "<!--author comment--></ds:datastoreItem>",
        ),
    ] {
        let mut changed = current.clone();
        rewrite(
            changed
                .iter_mut()
                .find(|part| part.part_name == "customXml/itemProps1.xml")
                .expect("optional properties owner"),
            from,
            to,
        );
        assert!(
            verify_current(&proof, &changed, &source).is_err(),
            "unknown schema and author extension cannot disappear: {to}"
        );
    }
    for (from, to) in [
        (
            "<Relationships ",
            "<Relationships xmlns:ext=\"urn:author\" ext:extra=\"1\" ",
        ),
        (
            "<Relationship Id=",
            "<Relationship xmlns:ext=\"urn:author\" ext:extra=\"1\" Id=",
        ),
        ("</Relationships>", "<!--author--></Relationships>"),
        ("</Relationships>", "<?author retained?></Relationships>"),
        ("/>", "><!--author--></Relationship>"),
        (
            "<Relationships ",
            "<!--author before root--><Relationships ",
        ),
        ("</Relationships>", "</Relationships><?author after-root?>"),
    ] {
        let mut changed = current.clone();
        rewrite(
            changed
                .iter_mut()
                .find(|part| part.part_name == "customXml/_rels/item1.xml.rels")
                .expect("properties relationship owner"),
            from,
            to,
        );
        assert!(
            verify_current(&proof, &changed, &source).is_err(),
            "new source relationships cannot discard unknown markup: {to}"
        );
    }
    let mut changed = current;
    changed.push(xml(
        "customXml/author-extension.xml",
        "application/xml",
        "<author>retained</author>".into(),
    ));
    changed.push(relationships(
        "customXml/_rels/itemProps1.xml.rels",
        &[("author", "customXml", "author-extension.xml")],
    ));
    assert!(
        verify_current(&proof, &changed, &source).is_err(),
        "properties with outgoing author resources are not disposable Office metadata"
    );
}

#[test]
fn additional_equal_resource_relationships_and_proof_owner_edges_are_not_disposable() {
    let (proof, source) = fixture();
    let current = office_rewrite(&proof);
    for (owner, id, kind, target) in [
        (
            "word/_rels/document.xml.rels",
            "anotherStyles",
            "styles",
            "styles.xml",
        ),
        (
            "word/_rels/header1.xml.rels",
            "anotherImage",
            "image",
            "media/image9.png",
        ),
    ] {
        let mut changed = current.clone();
        let part = changed
            .iter_mut()
            .find(|part| part.part_name == owner)
            .expect("each additional edge mutates a real native relationship owner");
        rewrite(
            part,
            "</Relationships>",
            &format!(
                "<Relationship Id=\"{id}\" Type=\"{REL_BASE}{kind}\" Target=\"{target}\"/></Relationships>"
            ),
        );
        assert!(
            verify_current(&proof, &changed, &source).is_err(),
            "extra relationship multiplicity must not disappear from evidence: {owner}"
        );
    }
    let mut changed = current;
    changed.push(relationships(
        &opc::relationship_part(proof::PART_NAME),
        &[("author", "customXml", "item1.xml")],
    ));
    assert!(
        verify_current(&proof, &changed, &source).is_err(),
        "a new proof-owner relation is not authorized merely by its owner name"
    );
}

#[test]
fn one_verified_equal_current_resource_can_restore_all_original_complete_owners() {
    let (mut proof, source) = fixture();
    proof.parts.push(Part::from_media(
        "word/media/anotherOriginal.png".into(),
        "image/png".into(),
        b"original native image bytes",
    ));
    for name in ["customXml/firstNative.xml", "customXml/secondNative.xml"] {
        proof.parts.push(xml(
            name,
            "application/xml",
            "<native>complete author content</native>".into(),
        ));
    }
    proof = PackageProof::new(&source, proof.main_part, proof.source_part, proof.parts)
        .expect("complete independent native owners");
    let mut current = office_rewrite(&proof);
    current.retain(|part| {
        !matches!(
            part.part_name.as_str(),
            "word/media/anotherOriginal.png" | "customXml/secondNative.xml"
        )
    });
    current
        .iter_mut()
        .find(|part| part.part_name == "customXml/firstNative.xml")
        .expect("single native owner")
        .part_name = "customXml/mergedNative.xml".into();
    let verified = verify_current(&proof, &current, &source)
        .expect("unambiguous equal resources may be shared without losing original owners");
    for name in ["word/media/original.png", "word/media/anotherOriginal.png"] {
        assert_eq!(
            verified
                .binary_aliases
                .get(&opc::part_name_key(name).expect("original key"))
                .map(String::as_str),
            Some("word/media/image9.png"),
            "each original media owner must be restored from verified complete bytes"
        );
    }
    for name in ["customXml/firstNative.xml", "customXml/secondNative.xml"] {
        assert_eq!(
            verified
                .xml_replacements
                .get(&opc::part_name_key(name).expect("original key"))
                .map(Vec::as_slice),
            Some(b"<native>complete author content</native>".as_slice()),
            "each original XML owner must retain its complete captured content"
        );
    }
}

#[test]
fn office_field_update_preserves_unlocked_fields_and_their_current_results() {
    let (mut proof, source) = fixture();
    let header = proof
        .parts
        .iter_mut()
        .find(|part| part.part_name == "word/header1.xml")
        .expect("native header owner");
    rewrite(
        header,
        "<w:t>Author header</w:t>",
        concat!(
            "<w:t>Author header</w:t><w:fldChar w:fldCharType=\"begin\" w:fldLock=\"false\" w:dirty=\"1\"/>",
            "<w:instrText>PAGE</w:instrText><w:fldChar w:fldCharType=\"separate\"/>",
            "<w:t>1</w:t><w:fldChar w:fldCharType=\"end\"/>"
        ),
    );
    let mut current = office_rewrite(&proof);
    let header = current
        .iter_mut()
        .find(|part| part.part_name == "word/header1.xml")
        .expect("Word header owner");
    rewrite(header, " w:fldLock=\"false\" w:dirty=\"1\"", "");
    assert!(
        verify_current(&proof, &current, &source).is_ok(),
        "Word Fields.Update may clear dirty and omit an unlocked field's false flag"
    );
    for (from, to) in [
        (
            "w:fldCharType=\"begin\"",
            "w:fldCharType=\"begin\" w:fldLock=\"true\"",
        ),
        ("<w:t>1</w:t>", "<w:t>2</w:t>"),
        (
            "<w:instrText>PAGE</w:instrText>",
            "<w:instrText>NUMPAGES</w:instrText>",
        ),
    ] {
        let mut edited = current.clone();
        let header = edited
            .iter_mut()
            .find(|part| part.part_name == "word/header1.xml")
            .expect("edited header owner");
        rewrite(header, from, to);
        assert!(
            verify_current(&proof, &edited, &source).is_err(),
            "lock, instruction and actual field-result edits still reject inverse: {to}"
        );
    }
}

#[test]
fn office_standard_note_separator_spacing_is_optional_but_authored_content_is_not() {
    let (proof, source) = fixture();
    let mut current = office_rewrite(&proof);
    let relationships = current
        .iter_mut()
        .find(|part| part.part_name == "word/_rels/document.xml.rels")
        .expect("native document relationships");
    rewrite(
        relationships,
        "</Relationships>",
        &format!(
            "<Relationship Id=\"autoEndnotes\" Type=\"{REL_BASE}endnotes\" Target=\"endnotes.xml\"/></Relationships>"
        ),
    );
    current.push(xml(
        "word/endnotes.xml",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml",
        format!(
            concat!(
                "<w:endnotes xmlns:w=\"{}\"><w:endnote w:type=\"separator\" w:id=\"-1\"><w:p>",
                "<w:pPr><w:spacing w:line=\"240\" w:lineRule=\"auto\"/></w:pPr>",
                "<w:r><w:separator/></w:r></w:p></w:endnote></w:endnotes>"
            ),
            WORD
        ),
    ));
    assert!(
        verify_current(&proof, &current, &source).is_ok(),
        "Word adds this exact default separator with single automatic line spacing"
    );
    for (from, to) in [
        ("w:line=\"240\"", "w:line=\"480\""),
        (
            "<w:separator/>",
            "<w:separator/><w:t>Author separator</w:t>",
        ),
        (
            "<w:pPr>",
            "<w:pPr xmlns:author=\"urn:author\" author:value=\"keep\">",
        ),
        ("<w:separator/>", "<w:continuationSeparator/>"),
        ("</w:p>", "</w:p><w:p><w:r><w:separator/></w:r></w:p>"),
    ] {
        let mut edited = current.clone();
        let part = edited
            .iter_mut()
            .find(|part| part.part_name == "word/endnotes.xml")
            .expect("actual added note part");
        rewrite(part, from, to);
        assert!(
            verify_current(&proof, &edited, &source).is_err(),
            "nonstandard separator properties and content must stay authoritative: {to}"
        );
    }
}
