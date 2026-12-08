use std::collections::BTreeMap;

use crate::document_watermark::{Author, Source};
use crate::document_watermark_package_proof::{self as proof, PackageProof, Part};

use super::{WORD, invert_projection};

const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const REL_PACKAGE: &str = "http://schemas.openxmlformats.org/package/2006/relationships";

fn part(name: &str, value: String) -> Part {
    Part::from_xml(name.into(), "application/xml".into(), value)
}

fn document(body: &str) -> Part {
    part(
        "word/document.xml",
        format!(
            "<w:document xmlns:w=\"{WORD}\" xmlns:r=\"{REL}\"><w:body>{body}</w:body></w:document>"
        ),
    )
}

fn fixture(body: &str) -> (PackageProof, Source) {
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
    let proof = PackageProof {
        version: 1,
        source_signature: proof::source_signature(&source).expect("fixture source identity"),
        main_part: "word/document.xml".into(),
        source_part: crate::document_watermark::PART_NAME.into(),
        parts: vec![
            document(body),
            part(
                crate::document_watermark::PART_NAME,
                source.to_xml().expect("fixture source XML"),
            ),
        ],
    };
    (proof, source)
}

fn current(proof: &PackageProof, body: &str) -> Vec<Part> {
    let mut parts = proof.parts.clone();
    parts[0] = document(body);
    parts
}

#[test]
fn native_table_defaults_keep_height_geometry_and_author_content_guards() {
    let before = "<w:tbl><w:tblPr><w:jc w:val=\"left\"/><w:tblCellMar><w:top w:w=\"0\" w:type=\"dxa\"/><w:bottom w:w=\"0\" w:type=\"dxa\"/><w:left w:w=\"100\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr><w:tr><w:trPr><w:cantSplit w:val=\"1\"/><w:tblHeader w:val=\"0\"/><w:trHeight w:val=\"1200\" w:hRule=\"atLeast\"/></w:trPr><w:tc><w:p><w:r><w:t>author</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";
    let after = "<w:tbl><w:tblPr><w:tblLook w:val=\"04A0\"/><w:tblCellMar><w:left w:w=\"100\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr><w:tr><w:trPr><w:cantSplit/><w:trHeight w:val=\"1200\"/></w:trPr><w:tc><w:p><w:r><w:t>author</w:t></w:r></w:p></w:tc></w:tr></w:tbl>";
    let (proof, source) = fixture(before);
    assert!(
        invert_projection(
            &proof,
            &current(&proof, after),
            "word/document.xml",
            &source
        )
        .is_ok(),
        "Word's neutral table serialization remains equivalent"
    );
    for changed in [
        after.replace("1200", "1210"),
        after.replace("100", "110"),
        after.replace("<w:cantSplit/>", ""),
        after.replace(">author<", ">edited<"),
        after.replace("04A0", "84A0"),
        after.replace("w:val=\"04A0\"", "w:firstRow=\"invalid\""),
    ] {
        assert!(
            invert_projection(
                &proof,
                &current(&proof, &changed),
                "word/document.xml",
                &source
            )
            .is_err(),
            "real table edits must reject stale reconstruction"
        );
    }
}

#[test]
fn current_global_styles_and_settings_are_never_replaced_by_recorded_resources() {
    let body = "<w:p><w:r><w:t>author</w:t></w:r></w:p>";
    let (mut proof, source) = fixture(body);
    let styles = |font: &str| {
        part(
            "word/styles.xml",
            format!(
                "<w:styles xmlns:w=\"{WORD}\"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"{font}\"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>"
            ),
        )
    };
    proof.parts.push(styles("Arial"));
    proof.parts.push(part(
        "word/settings.xml",
        format!("<w:settings xmlns:w=\"{WORD}\"><w:defaultTabStop w:val=\"720\"/></w:settings>"),
    ));
    proof.parts.push(part("word/_rels/document.xml.rels", format!("<Relationships xmlns=\"{REL_PACKAGE}\"><Relationship Id=\"s\" Type=\"{REL}/styles\" Target=\"styles.xml\"/><Relationship Id=\"c\" Type=\"{REL}/settings\" Target=\"settings.xml\"/></Relationships>")));
    let mut observed = proof.parts.clone();
    observed[2] = styles("Calibri");
    observed[3] = part(
        "word/settings.xml",
        format!("<w:settings xmlns:w=\"{WORD}\"><w:defaultTabStop w:val=\"960\"/></w:settings>"),
    );
    let restored = invert_projection(&proof, &observed, "word/document.xml", &source)
        .expect("current defaults are used to interpret both native stories");
    assert_eq!(
        restored.keys().map(String::as_str).collect::<Vec<_>>(),
        vec!["word/document.xml"],
        "current styles and settings remain owned by the current package"
    );
}

#[test]
fn empty_text_runs_and_sdt_property_order_do_not_mask_visible_text_or_extensions() {
    let before = "<w:sdt><w:sdtPr><w:id w:val=\"1\"/><w:tag w:val=\"content\"/></w:sdtPr><w:sdtContent><w:p><w:r><w:rPr><w:b w:val=\"0\"/></w:rPr><w:t xml:space=\"preserve\"/></w:r></w:p></w:sdtContent></w:sdt>";
    let after = "<w:sdt><w:sdtPr><w:tag w:val=\"content\"/><w:id w:val=\"1\"/></w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt>";
    let (proof, source) = fixture(before);
    assert!(
        invert_projection(
            &proof,
            &current(&proof, after),
            "word/document.xml",
            &source
        )
        .is_ok(),
        "empty Word runs and property order do not affect author content"
    );
    for changed in [
        before.replace("xml:space=\"preserve\"/>", "xml:space=\"preserve\"> </w:t>"),
        before.replace("<w:b w:val=\"0\"/>", "<x:property xmlns:x=\"urn:author\"/>"),
    ] {
        let (proof, source) = fixture(&changed);
        assert!(
            invert_projection(
                &proof,
                &current(&proof, after),
                "word/document.xml",
                &source
            )
            .is_err(),
            "spaces and unknown author properties cannot be omitted as empty runs"
        );
    }
}

#[test]
fn section_properties_use_native_defaults_and_guard_page_geometry() {
    let before = "<w:p><w:pPr><w:sectPr><w:type w:val=\"nextPage\"/><w:pgSz w:w=\"12000\" w:h=\"16000\"/><w:cols w:num=\"1\" w:equalWidth=\"1\" w:sep=\"0\" w:space=\"270\"/></w:sectPr></w:pPr></w:p>";
    let after = "<w:p><w:pPr><w:sectPr w:rsidR=\"abcd\"><w:cols w:space=\"270\"/><w:pgSz w:h=\"16000\" w:w=\"12000\"/></w:sectPr></w:pPr></w:p>";
    let (proof, source) = fixture(before);
    assert!(
        invert_projection(
            &proof,
            &current(&proof, after),
            "word/document.xml",
            &source
        )
        .is_ok(),
        "section defaults and property order survive Word"
    );
    assert!(
        invert_projection(
            &proof,
            &current(&proof, &after.replace("12000", "12100")),
            "word/document.xml",
            &source
        )
        .is_err(),
        "actual page-width edits remain authoritative"
    );
}

#[test]
fn split_header_owners_must_each_match_before_any_relationship_rebase() {
    let before = "<w:p><w:pPr><w:sectPr><w:headerReference w:type=\"default\" r:id=\"h1\"/></w:sectPr></w:pPr></w:p><w:sectPr><w:headerReference w:type=\"default\" r:id=\"h1\"/></w:sectPr>";
    let (mut proof, source) = fixture(before);
    let header =
        format!("<w:hdr xmlns:w=\"{WORD}\"><w:p><w:r><w:t>author header</w:t></w:r></w:p></w:hdr>");
    proof.parts.push(part("word/header.xml", header.clone()));
    proof.parts.push(part("word/_rels/document.xml.rels", format!("<Relationships xmlns=\"{REL_PACKAGE}\"><Relationship Id=\"h1\" Type=\"{REL}/header\" Target=\"header.xml\"/></Relationships>")));
    let after = before.replacen("r:id=\"h1\"", "r:id=\"h2\"", 1);
    let mut observed = current(&proof, &after);
    observed[3] = part(
        "word/_rels/document.xml.rels",
        format!(
            "<Relationships xmlns=\"{REL_PACKAGE}\"><Relationship Id=\"h1\" Type=\"{REL}/header\" Target=\"header.xml\"/><Relationship Id=\"h2\" Type=\"{REL}/header\" Target=\"header2.xml\"/></Relationships>"
        ),
    );
    observed.push(part("word/header2.xml", header.clone()));
    let result = invert_projection(&proof, &observed, "word/document.xml", &source)
        .expect("equivalent clones can be restored");
    assert_eq!(
        result.len(),
        3,
        "every cloned header is independently verified and restored"
    );
    observed[4] = part(
        "word/header2.xml",
        header.replace("author header", "changed header"),
    );
    assert!(
        invert_projection(&proof, &observed, "word/document.xml", &source).is_err(),
        "editing one clone must never be erased by rebasing to the other clone"
    );
}

#[test]
fn final_table_materialized_paragraph_is_retained_and_nonempty_author_changes_rejected() {
    let before = "<w:tbl><w:tblPr/><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl><w:sectPr/>";
    let after = before.replace("<w:sectPr/>", "<w:p w:rsidR=\"1234\"/><w:sectPr/>");
    let (proof, source) = fixture(before);
    let result = invert_projection(
        &proof,
        &current(&proof, &after),
        "word/document.xml",
        &source,
    )
    .expect("Word materializes a terminal paragraph");
    let restored = String::from_utf8(result["word/document.xml"].clone()).expect("restored XML");
    assert!(
        restored.contains("rsidR=\"1234\""),
        "current terminal paragraph is retained, never erased"
    );
    let changed = after.replace(
        "<w:p w:rsidR=\"1234\"/>",
        "<w:p><w:r><w:t>author addition</w:t></w:r></w:p>",
    );
    assert!(
        invert_projection(
            &proof,
            &current(&proof, &changed),
            "word/document.xml",
            &source
        )
        .is_err(),
        "added author content must reject a stale source"
    );
}

#[test]
fn simple_fields_match_complex_fields_and_keep_current_results() {
    let before = "<w:p><w:fldSimple w:instr=\" REF AuthorBookmark \"><w:r><w:t>old result</w:t></w:r></w:fldSimple></w:p>";
    let after = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> REF AuthorBookmark </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>current result</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
    let (proof, source) = fixture(before);
    let result = invert_projection(
        &proof,
        &current(&proof, after),
        "word/document.xml",
        &source,
    )
    .expect("Word can expand simple fields without changing their instruction");
    let restored = String::from_utf8(result["word/document.xml"].clone()).expect("restored XML");
    assert!(
        restored.contains("current result") && !restored.contains("old result"),
        "current native field results must survive restoration"
    );
    let changed = after.replace("AuthorBookmark", "AnotherBookmark");
    assert!(
        invert_projection(
            &proof,
            &current(&proof, &changed),
            "word/document.xml",
            &source
        )
        .is_err(),
        "changed field instructions remain authoritative"
    );
}
