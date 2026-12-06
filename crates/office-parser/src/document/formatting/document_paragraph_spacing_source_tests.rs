//! Native read/write contract drafts, deferred with the implementation batch.

use super::*;
use crate::model::{DocumentOfficeSourcePayload, DocumentOfficeXmlPartPayload};

#[test]
fn inherited_spacing_uses_the_existing_stylesheet_and_keeps_false_overrides() {
    let xml = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
      <w:docDefaults><w:pPrDefault><w:pPr><w:spacing w:before="120" w:after="240" w:beforeAutospacing="1"/><w:contextualSpacing/></w:pPr></w:pPrDefault></w:docDefaults>
      <w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:pPr><w:spacing w:after="180"/></w:pPr></w:style>
      <w:style w:type="paragraph" w:styleId="Base"><w:pPr><w:spacing w:before="360" w:afterAutospacing="1"/></w:pPr></w:style>
      <w:style w:type="paragraph" w:styleId="Custom"><w:basedOn w:val="Base"/><w:pPr><w:spacing w:beforeAutospacing="0"/><w:contextualSpacing w:val="0"/></w:pPr></w:style>
    </w:styles>"#;
    let source = DocumentOfficeSourcePayload {
        version: 1,
        styles: Some(DocumentOfficeXmlPartPayload {
            part_name: "word/styles.xml".into(),
            xml: xml.into(),
        }),
        theme: None,
        numbering: None,
        resource_errors: Vec::new(),
        origin: None,
        legacy_origins: Vec::new(),
    };
    let sheet = crate::document_format_sidecar::read_document_style_sheet(Some(&source))
        .expect("valid native stylesheet");
    let custom = inherited(&sheet, Some("Custom"));
    assert_eq!(custom["styleId"], "Custom");
    assert_eq!(custom["inherited"]["spaceBeforePx"], 24.0);
    assert_eq!(custom["inherited"]["spaceAfterPx"], 16.0);
    assert_eq!(custom["inherited"]["beforeAutoSpacing"], false);
    assert_eq!(custom["inherited"]["afterAutoSpacing"], true);
    assert_eq!(custom["inherited"]["contextualSpacing"], false);
    let default = inherited(&sheet, None);
    assert_eq!(default["styleId"], "Normal");
    assert_eq!(default["inherited"]["spaceBeforePx"], 8.0);
    assert_eq!(default["inherited"]["spaceAfterPx"], 12.0);
    assert_eq!(source.styles.expect("retained source styles").xml, xml);
}

fn paragraph(id: &str, flag: bool) -> Value {
    json!({ "id": id, "type": "paragraph", "runs": [{ "text": id }], "metadata": {},
        "style": { "align": "left", "indent": 0, "lineHeight": 1, "spaceBefore": 12, "spaceAfter": 24,
            "beforeAutoSpacing": flag, "afterAutoSpacing": flag, "contextualSpacing": flag } })
}

#[test]
fn authored_modes_reopen_in_body_table_and_header_without_replacing_physical_spacing() {
    let model = json!({ "kind": "document", "name": "paragraph-spacing", "blocks": [
        paragraph("body-auto", true), paragraph("body-explicit-false", false),
        { "id": "table", "type": "table", "metadata": { "table": { "columnWidths": [200], "style": {},
            "rows": [{ "id": "row", "cells": [{ "id": "cell", "columnIndex": 0, "rowSpan": 1, "colSpan": 1,
                "style": {}, "blocks": [paragraph("table-auto", true)] }] }] } } }
    ], "sectionHeaderFooters": { "first": { "header": "header-auto", "storyContent": {
        "header": { "runs": [], "paragraphs": [], "blocks": [paragraph("header-auto", true)] }
    } } } });
    let bytes = office_writer::export_docx_bytes(&model.to_string())
        .expect("export paragraph modes")
        .0;
    let parsed =
        crate::parser::parse_office_bytes(&bytes, "spacing.docx").expect("reopen native DOCX");
    let envelope = serde_json::to_value(parsed).expect("parser DTO serializes");
    fn collect(blocks: &[Value], output: &mut std::collections::BTreeMap<String, Value>) {
        for block in blocks {
            if block["details"]["kind"] == "paragraph" {
                output.insert(
                    block["content"].as_str().unwrap_or_default().to_owned(),
                    block["details"].clone(),
                );
            }
            if let Some(children) = block["children"].as_array() {
                collect(children, output);
            }
        }
    }
    let mut paragraphs = std::collections::BTreeMap::new();
    collect(
        envelope["payload"]["data"]["blocks"]
            .as_array()
            .expect("structured blocks"),
        &mut paragraphs,
    );
    for (text, expected) in [
        ("body-auto", true),
        ("body-explicit-false", false),
        ("table-auto", true),
        ("header-auto", true),
    ] {
        let details = paragraphs
            .get(text)
            .expect("all editable hosts preserve their paragraph");
        assert_eq!(
            details["style"]["spacing"]["beforeAutoSpacing"], expected,
            "{text}"
        );
        assert_eq!(
            details["style"]["spacing"]["afterAutoSpacing"], expected,
            "{text}"
        );
        assert_eq!(details["style"]["contextualSpacing"], expected, "{text}");
        assert_eq!(details["style"]["spacing"]["beforeTwips"], 180, "{text}");
        assert_eq!(details["style"]["spacing"]["afterTwips"], 360, "{text}");
        assert_eq!(
            details["officeParagraphSpacingSource"]["version"], 1,
            "{text}"
        );
    }
}
