use std::collections::BTreeMap;

use serde_json::json;

const WORD: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

#[test]
fn native_style_chain_merges_independent_edges_and_explicit_nil_remains_an_override() {
    let styles = super::Styles::from_xml(&format!(r#"<w:styles xmlns:w="{WORD}">
        <w:style w:type="paragraph" w:styleId="Normal"><w:pPr><w:pBdr><w:left w:val="double" w:sz="9" w:space="3" w:color="123456"/></w:pBdr></w:pPr></w:style>
        <w:style w:type="paragraph" w:styleId="Child"><w:basedOn w:val="Normal"/><w:pPr><w:pBdr><w:bottom w:val="dashed" w:sz="12"/></w:pBdr></w:pPr></w:style></w:styles>"#))
        .expect("bounded style hierarchy parses");
    let xml = format!(
        r#"<w:p xmlns:w="{WORD}"><w:pPr><w:pStyle w:val="Child"/><w:pBdr><w:bottom w:val="nil"/></w:pBdr></w:pPr><w:r><w:t>Author</w:t></w:r></w:p>"#
    );
    let root = crate::document_format_sidecar::parse_xml(&xml).expect("paragraph source parses");
    let borders = super::read(&root, &xml, &BTreeMap::new(), &styles, None)
        .expect("resolved borders project")
        .expect("border projection exists");
    assert_eq!(
        borders["borders"]["borderLeft"]["style"], "double",
        "ancestor style survives"
    );
    assert_eq!(
        borders["borders"]["borderLeft"]["width"], 1.5,
        "eighth points convert to CSS px"
    );
    assert_eq!(
        borders["borders"]["borderLeft"]["padding"], 4.0,
        "whole points convert to CSS px"
    );
    assert_eq!(
        borders["borders"]["borderBottom"]["width"], 0.0,
        "explicit nil overrides inherited bottom"
    );
}

#[test]
fn real_writer_parser_chain_exposes_authored_rules_on_empty_and_nonempty_paragraphs() {
    for empty in [false, true] {
        let border = json!({"width":2.5,"padding":8,"color":"#A13579","style":"dash"});
        let public = json!({"width":2.5,"padding":8,"color":{"rgb":"#A13579"},"dashStyle":3});
        let model = json!({"kind":"document","blocks":[{"id":"p","type":if empty{"divider"}else{"paragraph"},
            "runs":if empty{json!([])}else{json!([{"text":"Native border author"}])},
            "metadata":{"documentDividerBorder":border,"univerBodyParagraphSource":{"paragraph":{"paragraphStyle":{"borderBottom":public}}}}}]});
        let (bytes, _) =
            office_writer::export_docx_bytes(&model.to_string()).expect("native border exports");
        let envelope = crate::parser::parse_office_bytes(&bytes, "paragraph-border.docx")
            .expect("real parser reads DOCX");
        let parsed = serde_json::to_value(envelope).expect("public DTO serializes");
        let blocks = parsed["payload"]["data"]["blocks"]
            .as_array()
            .expect("parsed document has blocks");
        let paragraph = blocks
            .iter()
            .find(|block| block["details"]["officeParagraphBorders"]["version"] == 1)
            .expect("parser publishes real border projection");
        let actual = &paragraph["details"]["officeParagraphBorders"]["borders"]["borderBottom"];
        assert_eq!(actual["width"], 2.5, "native width roundtrips");
        assert_eq!(actual["padding"], 8.0, "native spacing roundtrips");
        assert_eq!(actual["style"], "dashed", "native pattern roundtrips");
        assert_eq!(actual["color"]["rgb"], "#A13579", "native color roundtrips");
        if !empty {
            assert_eq!(
                paragraph["content"], "Native border author",
                "text is never a rule placeholder"
            );
        }
    }
}

#[test]
fn strict_expanded_names_are_recognized_and_duplicate_edges_are_not_guessed() {
    let xml = r#"<q:p xmlns:q="http://purl.oclc.org/ooxml/wordprocessingml/main"><q:pPr><q:pBdr><q:top q:val="single" q:sz="6"/></q:pBdr></q:pPr></q:p>"#;
    let root = crate::document_format_sidecar::parse_xml(xml).expect("strict source parses");
    let result = super::read(
        &root,
        xml,
        &BTreeMap::new(),
        &super::Styles::default(),
        None,
    )
    .expect("strict expanded names project")
    .expect("strict top exists");
    assert_eq!(
        result["borders"]["borderTop"]["width"], 1.0,
        "strict top retains dimensions"
    );
    let invalid = format!(
        r#"<w:p xmlns:w="{WORD}"><w:pPr><w:pBdr><w:bottom/><w:bottom/></w:pBdr></w:pPr></w:p>"#
    );
    let root = crate::document_format_sidecar::parse_xml(&invalid)
        .expect("duplicate XML is syntactically valid");
    assert!(
        super::read(
            &root,
            &invalid,
            &BTreeMap::new(),
            &super::Styles::default(),
            None
        )
        .is_err(),
        "duplicate semantic edges are rejected while full source remains available"
    );
}

#[test]
fn native_borders_remain_readable_after_two_writer_saves_of_the_real_parser_projection() {
    let border =
        json!({"width":1.5,"padding":4,"color":{"rgb":"#123456"},"dashStyle":1,"style":"double"});
    let mut model = json!({"kind":"document","blocks":[{"id":"p","type":"paragraph","runs":[{"text":"Author survives"}],
        "metadata":{"univerBodyParagraphSource":{"version":1,"paragraph":{"paragraphStyle":{"borderTop":border,"borderBottom":border}}}}}]});
    for round in 0..2 {
        let (bytes, _) =
            office_writer::export_docx_bytes(&model.to_string()).expect("border snapshot exports");
        let envelope = crate::parser::parse_office_bytes(&bytes, "native-border.docx")
            .expect("production parser reopens");
        let parsed = serde_json::to_value(envelope).expect("public DTO serializes");
        let data = &parsed["payload"]["data"];
        let paragraph = data["blocks"]
            .as_array()
            .expect("document has blocks")
            .iter()
            .find(|block| block["content"] == "Author survives")
            .expect("real author paragraph remains");
        let projection = &paragraph["details"]["officeParagraphBorders"];
        for edge in ["borderTop", "borderBottom"] {
            assert_eq!(
                projection["borders"][edge]["style"], "double",
                "compound survives save {round}"
            );
            assert_eq!(
                projection["borders"][edge]["width"], 1.5,
                "base ink width survives save {round}"
            );
        }
        model = json!({"kind":"document","metadata":{"source":data},"blocks":[{"id":"p","type":"paragraph",
            "runs":[{"text":"Author survives"}],"metadata":{"source":paragraph,"documentParagraphBorderSource":projection}}]});
    }
}

#[test]
fn native_theme_projection_resolves_tint_and_retains_original_theme_parameters() {
    let mut styles = super::Styles::default();
    styles.colors.insert("accent1".into(), "804020".into());
    let xml = format!(
        r#"<w:p xmlns:w="{WORD}"><w:pPr><w:pBdr><w:bottom w:val="single" w:color="111111" w:themeColor="accent1" w:themeTint="80"/></w:pBdr></w:pPr></w:p>"#
    );
    let root =
        crate::document_format_sidecar::parse_xml(&xml).expect("theme paragraph source parses");
    let projection = super::read(&root, &xml, &BTreeMap::new(), &styles, None)
        .expect("theme projection resolves")
        .expect("bottom exists");
    let border = &projection["borders"]["borderBottom"];
    assert_eq!(
        border["color"]["rgb"], "#BF9F8F",
        "actual theme tint wins over fallback color"
    );
    assert_eq!(
        border["themeColor"], "accent1",
        "source theme slot remains available"
    );
    assert_eq!(border["themeTint"], "80", "source tint remains available");
}
