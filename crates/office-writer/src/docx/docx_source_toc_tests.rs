//! Native directory paragraph, resource validation and ZIP contracts.

use std::io::{Cursor, Read};

use serde_json::{Value, json};

use super::{SourceStyles, WORD_NAMESPACE, parse_xml};

// Retain a non-Word property prefix within the supported Office extension
// vocabulary. Arbitrary resource namespaces remain a separate rejection case.
const EXTENSION: &str = "http://schemas.microsoft.com/office/word/2010/wordml";
const GENERATED: &str = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>"#;
const NATIVE: &str = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="TOC1"><w:name w:val="TOC 1"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:ind w:left="480"/><w:tabs><w:tab w:val="right" w:pos="6000" w:leader="dot"/></w:tabs></w:pPr></w:style></w:styles>"#;

fn model(style_id: &str) -> Value {
    json!({"kind":"document","name":"Native directory","metadata":{"source":{"officeSource":{"version":1,"styles":{"partName":"word/styles.xml","xml":NATIVE}}}},"blocks":[{
        "id":"entry","type":"paragraph","level":0,
        "runs":[{"id":"text","text":"3.\tAlpha\t4","fontFamily":"Arial","fontSize":11,"bold":false,"italic":false,"color":"#111111"}],
        "style":{"align":"left","indent":0,"indentStart":32,"lineHeight":1,"spaceBefore":2,"spaceAfter":4,"keepNext":true},
        "metadata":{"documentToc":{"id":"toc","role":"entry","level":1,"native":{"fieldId":"toc","hyperlinks":true},
            "numberingTabContext":{"resetEntryParagraphFormatting":true,"resolvedParagraphFormatting":true,"paragraphStyleId":style_id}},
            "source":{"details":{"style":{"tabStops":[{"alignment":"left","positionTwips":960,"leader":"none"},{"alignment":"right","positionTwips":6000,"leader":"dot"}]},
            "sourceFormat":{"version":1,"propertiesXml":"<w:pPr><w:pStyle w:val=\"Normal\"/><f:extension/><w:tabs f:owner=\"retained\"><w:tab w:val=\"left\" w:pos=\"1800\"/><w:tab w:val=\"right\" w:pos=\"6000\" f:keep=\"yes\"><f:child/></w:tab></w:tabs><w:spacing w:after=\"900\"/><w:ind w:left=\"1800\"/></w:pPr>","paragraphStyleId":"Normal","namespaces":{"w":WORD_NAMESPACE,"f":EXTENSION}}}}}
    }]})
}

fn part(bytes: &[u8], name: &str) -> String {
    let mut archive =
        zip::ZipArchive::new(Cursor::new(bytes)).expect("native writer output is a ZIP");
    let mut output = String::new();
    archive
        .by_name(name)
        .expect("required DOCX part exists")
        .read_to_string(&mut output)
        .expect("DOCX part is UTF-8");
    output
}

#[test]
fn directory_resources_reject_unknown_namespaces_and_missing_part_names() {
    let mut input = model("TOC1");
    input["blocks"][0]["metadata"]["source"]["details"]["sourceFormat"]["namespaces"]["f"] =
        "urn:directory:foreign".into();
    let mut styles = SourceStyles::new(&input, GENERATED.into()).expect("style registry");
    let error = styles.native_toc_paragraph_properties("", &input["blocks"][0])
        .expect_err("unknown resource namespaces must not be silently flattened");
    assert!(error.contains("urn:directory:foreign"));

    let mut input = model("TOC1");
    input["metadata"]["source"]["officeSource"]["styles"]
        .as_object_mut().unwrap().remove("partName");
    assert!(crate::export_docx_bytes(&input.to_string()).is_err());
}

#[test]
fn canonical_native_directory_properties_replace_old_cache_indents_and_stops() {
    let input = model("TOC1");
    let before = input.clone();
    let mut styles = SourceStyles::new(&input, GENERATED.into()).expect("style registry is valid");
    let result = styles.native_toc_paragraph_properties("<w:spacing w:before=\"30\" w:after=\"60\" w:line=\"240\" w:lineRule=\"auto\"/><w:ind w:left=\"480\"/><w:jc w:val=\"left\"/>", &input["blocks"][0]).expect("native directory format is valid").expect("current native entry is handled");
    let root = parse_xml(&result, false).expect("directory pPr is XML");
    assert_eq!(
        root.child("ind").expect("current indent").attribute("left"),
        Some("480")
    );
    assert_eq!(
        root.child("spacing")
            .expect("current spacing")
            .attribute("after"),
        Some("60")
    );
    let stops = root.child("tabs").expect("current tabs");
    assert_eq!(
        stops
            .children()
            .filter(|node| node.is_word("tab"))
            .map(|node| node.attribute("pos"))
            .collect::<Vec<_>>(),
        [Some("960"), Some("6000")]
    );
    assert!(
        stops.render(None).contains("f:keep=\"yes\""),
        "matching native tab foreign attributes survive"
    );
    assert!(
        stops.render(None).contains("f:child"),
        "matching native tab foreign children survive"
    );
    assert!(
        root.children()
            .any(|node| node.namespace == EXTENSION),
        "foreign paragraph children survive"
    );
    assert!(
        root.child("keepNext").is_some(),
        "canonical style cascade is imported"
    );
    let style_id = root
        .child("pStyle")
        .expect("canonical style reference")
        .attribute("val")
        .expect("style ID");
    assert!(
        styles
            .styles_xml()
            .expect("complete style resource")
            .contains(&format!("w:styleId=\"{style_id}\"")),
        "the canonical style reference has a real output definition"
    );
    assert_eq!(
        input, before,
        "native paragraph formatting does not mutate the source model"
    );
}

#[test]
fn missing_builtin_directory_style_gets_one_real_generated_definition() {
    let mut input = model("TOC1");
    input["metadata"]["source"]["officeSource"]["styles"]["xml"] = GENERATED.into();
    let mut styles = SourceStyles::new(&input, GENERATED.into()).expect("fallback registry");
    for _ in 0..2 {
        styles
            .native_toc_paragraph_properties(
                "<w:ind w:left=\"0\"/><w:jc w:val=\"left\"/>",
                &input["blocks"][0],
            )
            .expect("built-in fallback directory style is valid")
            .expect("current directory entry is handled");
    }
    let result = parse_xml(&styles.styles_xml().expect("fallback styles XML"), true)
        .expect("styles XML parses");
    assert_eq!(
        result
            .children()
            .filter(|node| node.attribute("styleId") == Some("TOC1"))
            .count(),
        1,
        "a repeated current entry uses the same fallback style definition"
    );
    input["blocks"][0]["metadata"]["documentToc"]["numberingTabContext"]["paragraphStyleId"] =
        "MissingCustomTOC".into();
    assert!(
        styles
            .native_toc_paragraph_properties("", &input["blocks"][0])
            .is_err(),
        "an unknown custom style must not become a built-in fallback"
    );
}

#[test]
fn unowned_and_wrong_level_directory_contexts_are_rejected() {
    for field in ["resetEntryParagraphFormatting", "paragraphStyleId"] {
        let mut input = model("TOC1");
        input["blocks"][0]["metadata"]["documentToc"]["numberingTabContext"]
            .as_object_mut()
            .expect("context is an object")
            .remove(field);
        let mut styles = SourceStyles::new(&input, GENERATED.into()).expect("registry");
        assert!(
            styles
                .native_toc_paragraph_properties("", &input["blocks"][0])
                .is_err(),
            "resolved formatting requires its {field} owner"
        );
    }
    let mut input = model("TOC1");
    input["blocks"][0]["metadata"]["documentToc"]["level"] = 2.into();
    let mut styles = SourceStyles::new(&input, GENERATED.into()).expect("registry");
    assert!(
        styles
            .native_toc_paragraph_properties("", &input["blocks"][0])
            .is_err(),
        "a canonical TOC1 style cannot own a TOC2 row"
    );
    input["blocks"][0]["metadata"]["documentToc"]["numberingTabContext"]
        .as_object_mut()
        .expect("context")
        .remove("resolvedParagraphFormatting");
    assert!(
        styles
            .native_toc_paragraph_properties("", &input["blocks"][0])
            .expect("unchanged old context remains valid")
            .is_none(),
        "unmodified native rows keep the existing source path"
    );
}

#[test]
fn native_zip_contains_canonical_directory_styles_and_no_old_left_stop() {
    let input = model("TOC1");
    let (bytes, _) =
        crate::export_docx_bytes(&input.to_string()).expect("native directory model writes");
    let document = part(&bytes, "word/document.xml");
    let styles = part(&bytes, "word/styles.xml");
    assert!(
        document.contains("w:pos=\"960\""),
        "the current entry's marker stop is written"
    );
    assert!(
        !document.contains("w:pos=\"1800\""),
        "the old generated marker stop is removed"
    );
    assert!(
        styles.contains("TOC 1"),
        "the original canonical named style is retained"
    );
    assert!(
        document.contains("f:child"),
        "matching native tab foreign content survives the ZIP path"
    );
}

#[test]
fn tracked_native_directory_keeps_the_previous_style_and_tabs_independent() {
    let mut input = model("TOC1");
    input["metadata"]["documentRevisions"] = json!({"version":1,"tracking":true,"changes":[],"unresolved":[],"paragraphFormats":[{
        "id":"directory-format","kind":"formatting","blockId":"entry","author":"Editor",
        "before":{"type":"paragraph","level":0,"style":{"align":"left","indent":0,"indentStart":120,"lineHeight":1.5,"spaceBefore":0,"spaceAfter":60},"metadata":{},
            "sourceFormat":{"version":1,"paragraphStyleId":"Normal","namespaces":{"w":WORD_NAMESPACE},
                "propertiesXml":"<w:pPr><w:pStyle w:val=\"Normal\"/><w:tabs><w:tab w:val=\"left\" w:pos=\"1800\"/></w:tabs><w:ind w:left=\"1800\"/></w:pPr>"}}
    }]});
    let (bytes, _) =
        crate::export_docx_bytes(&input.to_string()).expect("tracked native directory writes");
    let xml = part(&bytes, "word/document.xml");
    let root = parse_xml(&xml, true).expect("document XML parses");
    let current = root
        .child("body")
        .and_then(|node| node.child("p"))
        .and_then(|node| node.child("pPr"))
        .expect("current paragraph properties");
    let previous = current
        .child("pPrChange")
        .and_then(|node| node.child("pPr"))
        .expect("previous paragraph properties");
    assert_eq!(
        current
            .child("ind")
            .expect("current indent")
            .attribute("left"),
        Some("480")
    );
    assert_eq!(
        previous
            .child("ind")
            .expect("previous indent")
            .attribute("left"),
        Some("1800")
    );
    assert!(
        current
            .child("tabs")
            .expect("current stops")
            .children()
            .all(|node| node.attribute("pos") != Some("1800")),
        "current native regeneration discards the old marker stop"
    );
    assert_eq!(
        previous
            .child("tabs")
            .expect("old native stops")
            .child("tab")
            .expect("old tab")
            .attribute("pos"),
        Some("1800")
    );
    assert_ne!(
        current
            .child("pStyle")
            .expect("current style")
            .attribute("val"),
        previous
            .child("pStyle")
            .expect("old style")
            .attribute("val"),
        "current and tracked previous pPr keep different style references"
    );
}
