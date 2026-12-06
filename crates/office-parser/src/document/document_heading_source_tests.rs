//! Deferred native DOCX + parser contracts; not an independent Office acceptance.
use std::io::{Cursor, Read};

use serde_json::{Value, json};
use zip::ZipArchive;

use super::*;

const WORD: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

fn value(xml: &str, styles: &Styles) -> Result<Option<bool>, String> {
    let raw = crate::document_format_sidecar::parse_xml(xml)?;
    read(&raw, xml, &crate::document_native_xml::standard_word_namespaces(), styles, None)
}

#[test]
fn direct_values_distinguish_absence_false_and_implicit_true_in_the_correct_namespaces() {
    for (attribute, expected) in [("", true), (" w:val=\"1\"", true), (" w:val=\"true\"", true), (" w:val=\"on\"", true),
        (" w:val=\"0\"", false), (" w:val=\"false\"", false), (" w:val=\"off\"", false)] {
        let xml = format!("<w:p><w:pPr><w15:collapsed{attribute}/></w:pPr></w:p>");
        assert_eq!(value(&xml, &Styles::default()).unwrap(), Some(expected));
    }
    assert_eq!(value("<w:p><w:pPr/></w:p>", &Styles::default()).unwrap(), None);
    let xml = format!(r#"<s:p xmlns:s="http://purl.oclc.org/ooxml/wordprocessingml/main" xmlns:x="{HEADING_NAMESPACE}" xmlns:f="urn:foreign"><s:pPr><f:collapsed s:val="0"/><x:collapsed f:val="1" s:val="false"/></s:pPr></s:p>"#);
    assert_eq!(value(&xml, &Styles::default()).unwrap(), Some(false));
    assert_eq!(value("<w:p><w:pPr><w15:collapsed w15:val=\"0\"/></w:pPr></w:p>", &Styles::default()).unwrap(), Some(true));
}

#[test]
fn style_inheritance_and_defaults_allow_explicit_false_to_override_collapsed_ancestors() {
    let styles = Styles::from_xml(&format!(r#"<w:styles xmlns:w="{WORD}" xmlns:x="{HEADING_NAMESPACE}">
      <w:docDefaults><w:pPrDefault><w:pPr><x:collapsed/></w:pPr></w:pPrDefault></w:docDefaults>
      <w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:pPr><x:collapsed w:val="0"/></w:pPr></w:style>
      <w:style w:type="paragraph" w:styleId="Base"><w:pPr><x:collapsed/></w:pPr></w:style>
      <w:style w:type="paragraph" w:styleId="Child"><w:basedOn w:val="Base"/></w:style></w:styles>"#)).unwrap();
    assert_eq!(value("<w:p><w:pPr><w:pStyle w:val=\"Child\"/></w:pPr></w:p>", &styles).unwrap(), Some(true));
    assert_eq!(value("<w:p><w:pPr><w:pStyle w:val=\"Child\"/><w15:collapsed w:val=\"0\"/></w:pPr></w:p>", &styles).unwrap(), Some(false));
    assert_eq!(value("<w:p/>", &styles).unwrap(), Some(false));
    assert_eq!(value("<w:p><w:pPr><w:pStyle w:val=\"Unknown\"/></w:pPr></w:p>", &styles).unwrap(), Some(true));
}

#[test]
fn foreign_historical_and_run_properties_do_not_become_a_current_paragraph_flag() {
    let xml = r#"<w:p xmlns:x="http://schemas.microsoft.com/office/word/2013/foreign"><w:pPr><x:collapsed/><w:rPr><w15:collapsed/></w:rPr><w:pPrChange><w:pPr><w15:collapsed/></w:pPr></w:pPrChange></w:pPr></w:p>"#;
    assert_eq!(value(xml, &Styles::default()).unwrap(), None);
    assert!(value("<w:p><w:pPr><w15:collapsed w:val=\"maybe\"/></w:pPr></w:p>", &Styles::default()).unwrap_err().contains("COLLAPSE_VALUE"));
    assert!(value("<w:p><w:pPr><w15:collapsed/><w15:collapsed w:val=\"0\"/></w:pPr></w:p>", &Styles::default()).unwrap_err().contains("COLLAPSE_DUPLICATE"));
}

fn heading(id: &str, collapsed: bool) -> Value {
    json!({ "id": id, "type": "heading", "level": 1, "runs": [{ "text": id }], "style": {}, "metadata": { "headingCollapsed": collapsed } })
}

fn export(model: &Value) -> Vec<u8> { office_writer::export_docx_bytes(&model.to_string()).unwrap().0 }
fn reopen(bytes: &[u8]) -> Value { serde_json::to_value(crate::parser::parse_office_bytes(bytes, "heading-collapse.docx").unwrap()).unwrap()["payload"]["data"].clone() }
fn part(bytes: &[u8], path: &str) -> String {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut xml = String::new(); archive.by_name(path).unwrap().read_to_string(&mut xml).unwrap(); xml
}
fn flags(data: &Value) -> BTreeMap<String, Option<bool>> {
    fn visit(blocks: &[Value], output: &mut BTreeMap<String, Option<bool>>) {
        for block in blocks {
            if block["details"]["kind"] == "paragraph" { output.insert(block["content"].as_str().unwrap_or_default().into(), block["details"]["headingCollapsed"].as_bool()); }
            if let Some(children) = block["children"].as_array() { visit(children, output); }
        }
    }
    let mut output = BTreeMap::new(); visit(data["blocks"].as_array().unwrap(), &mut output); output
}

#[test]
fn fresh_authored_flags_write_native_body_table_continuation_and_story_properties_and_reopen() {
    let model = json!({ "kind": "document", "name": "Native heading flags", "metadata": { "documentFlavor": 2 },
      "blocks": [heading("body-folded", true), heading("body-open", false),
        { "id": "table", "type": "table", "metadata": { "table": { "columnWidths": [200], "style": {},
          "rows": [{ "id": "row-one", "cells": [{ "id": "cell", "columnIndex": 0, "colSpan": 1, "rowSpan": 2,
            "style": { "nativeContinuationContent": { "1": { "version": 1, "ownerCellId": "cell", "rowId": "row-two", "colSpan": 1, "blocks": [heading("continuation-folded", true)] } } },
            "blocks": [heading("cell-open", false)] }] }, { "id": "row-two", "cells": [] }] } } }],
      "sectionHeaderFooters": { "first": { "header": "header-folded", "footer": "legacy-open", "storyContent": {
        "header": { "runs": [], "paragraphs": [], "blocks": [heading("header-folded", true)] },
        "footer": { "runs": [{ "text": "legacy-open" }], "paragraphs": [{ "startOffset": 0, "endOffset": 11, "style": {}, "metadata": { "headingCollapsed": false } }] } } } } });
    let bytes = export(&model);
    let xml = part(&bytes, "word/document.xml");
    assert!(xml.contains("collapsed"));
    assert!(xml.contains("Ignorable=\"w15\""));
    assert!(xml.contains("w:val=\"0\""));
    let parsed = flags(&reopen(&bytes));
    for (text, expected) in [("body-folded", true), ("body-open", false), ("cell-open", false), ("continuation-folded", true), ("header-folded", true), ("legacy-open", false)] {
        assert_eq!(parsed.get(text), Some(&Some(expected)), "{text}: {parsed:?}");
    }
}

#[test]
fn changing_an_imported_true_to_false_reopens_expanded_and_keeps_unmodeled_source_attributes() {
    let bytes = export(&json!({ "kind": "document", "blocks": [heading("source-heading", true)] }));
    let data = reopen(&bytes);
    let raw = data["blocks"].as_array().unwrap().iter().find(|block| block["content"] == "source-heading").unwrap();
    let mut source = raw.clone();
    let original = source["details"]["sourceFormat"]["propertiesXml"].as_str().unwrap().replace("collapsed ", "collapsed w15:authorHint=\"keep\" ");
    source["details"]["sourceFormat"]["propertiesXml"] = json!(original);
    let block = json!({ "id": "changed", "type": "heading", "level": 1, "runs": [{ "text": "source-heading" }], "style": {},
      "metadata": { "headingCollapsed": false, "source": source, "officeParagraphStyleBaseline": {}, "officeParagraphSemanticBaseline": { "type": "heading", "level": 1 } } });
    let model = json!({ "kind": "document", "blocks": [block], "metadata": { "source": { "officeSource": data["officeSource"] } } });
    let saved = export(&model);
    assert!(part(&saved, "word/document.xml").contains("authorHint=\"keep\""));
    assert_eq!(flags(&reopen(&saved)).get("source-heading"), Some(&Some(false)));
    assert_eq!(raw["details"]["headingCollapsed"].as_bool(), Some(true));
}
