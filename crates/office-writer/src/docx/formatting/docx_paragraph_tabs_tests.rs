//! Deferred native writer contracts for public paragraph tabs.

use std::io::{Cursor, Read};

use serde_json::{Value, json};
use zip::ZipArchive;

use super::super::source_xml;
use super::{DEFAULT_WARNING, properties};

fn paragraph(tab_stops: Value) -> Value {
    json!({
        "id": "paragraph", "type": "paragraph", "level": 0,
        "style": { "align": "left", "indent": 0 },
        "runs": [{ "id": "run", "text": "A\tB", "fontFamily": "Arial", "fontSize": 11 }],
        "metadata": {
            "univerBodyParagraphSource": { "version": 1, "paragraph": {
                "paragraphStyle": { "defaultTabStop": 30, "tabStops": tab_stops }
            } },
            "univerParagraphPaginationResolution": { "version": 1, "inherited": {
                "tabStops": [{ "offset": 80, "alignment": 1 }, { "offset": 100, "alignment": 2 }]
            } }
        }
    })
}

#[test]
fn declared_stops_overlay_only_the_current_word_tab_list() {
    let block = paragraph(json!([
        { "offset": 80, "clear": true, "alignment": 1 },
        { "offset": 130.5, "alignment": 3, "leader": 2 },
        { "offset": -8, "alignment": 1, "leader": 6 }
    ]));
    let before = block.clone();
    let xml = format!(
        concat!(
            "<w:pPr xmlns:w=\"{}\" xmlns:f=\"urn:foreign\">",
            "<w:tabs><f:tab f:pos=\"1200\"/><w:tab w:pos=\"1200\" w:val=\"right\" ",
            "f:keep=\"yes\"/><w:tab w:pos=\"600\" w:val=\"bar\"/></w:tabs>",
            "<w:spacing/><w:pPrChange><w:pPr><w:tabs><w:tab w:pos=\"500\"/>",
            "</w:tabs></w:pPr></w:pPrChange></w:pPr>"
        ),
        source_xml::WORD_NAMESPACE
    );
    let mut warnings = Vec::new();
    let result =
        properties(xml, &block, &mut warnings).expect("public stops must write as Word tabs");
    let root = source_xml::parse_xml(&result, false).expect("native properties must remain XML");
    let children: Vec<_> = root.children().map(|child| child.local.as_str()).collect();
    assert_eq!(children, ["tabs", "spacing", "pPrChange"]);
    let tabs = root
        .child("tabs")
        .expect("current paragraph owns one tabs element");
    let stops: Vec<_> = tabs
        .children()
        .filter(|child| child.is_word("tab"))
        .map(|child| (child.attribute("pos"), child.attribute("val")))
        .collect();
    assert_eq!(
        stops,
        [
            (Some("-120"), Some("start")),
            (Some("600"), Some("bar")),
            (Some("1200"), Some("clear")),
            (Some("1500"), Some("center")),
            (Some("1958"), Some("end")),
        ]
    );
    assert!(
        result.contains("f:tab f:pos=\"1200\""),
        "foreign tab must keep its identity"
    );
    assert!(
        result.contains("f:keep=\"yes\""),
        "extended attributes on an edited stop must survive"
    );
    assert!(
        result.contains("w:pos=\"500\""),
        "the prior revision must retain its stop"
    );
    assert!(
        result.contains("w:leader=\"middleDot\""),
        "the public leader must map to its native enum"
    );
    assert_eq!(
        warnings
            .iter()
            .map(|warning| warning.code)
            .collect::<Vec<_>>(),
        [DEFAULT_WARNING]
    );
    assert_eq!(block, before);
}

#[test]
fn authored_tabs_reach_the_docx_part_and_only_explicit_settings_enter_the_package() {
    let block = paragraph(json!([{ "offset": 96, "alignment": 3, "leader": 2 }]));
    let input = json!({ "kind": "document", "name": "Public tab author", "blocks": [block, {
        "id": "another", "type": "paragraph", "level": 0,
        "metadata": { "univerBodyParagraphSource": { "version": 1, "paragraph": {
            "paragraphStyle": { "defaultTabStop": 40 }
        } } }, "runs": [{ "id": "another-run", "text": "C" }]
    }], "metadata": { "source": { "defaultTabStopTwips": 720 } } });
    let (bytes, warnings) =
        crate::export_docx_bytes(&input.to_string()).expect("a native package must be generated");
    assert_eq!(
        warnings
            .iter()
            .filter(|warning| warning.code == DEFAULT_WARNING)
            .count(),
        1
    );
    let mut archive = ZipArchive::new(Cursor::new(bytes)).expect("writing must produce a ZIP");
    let mut document = String::new();
    archive
        .by_name("word/document.xml")
        .expect("document part must exist")
        .read_to_string(&mut document)
        .expect("document part must be UTF-8");
    assert!(
        document.contains("w:pos=\"1440\""),
        "the public offset must reach a native stop"
    );
    assert!(
        document.contains("w:val=\"end\""),
        "the public alignment must reach a native stop"
    );
    assert!(
        document.contains("<w:tab/>"),
        "the editable logical tab must remain a Word inline tab"
    );
    let mut settings = String::new();
    archive
        .by_name("word/settings.xml")
        .expect("settings part must exist")
        .read_to_string(&mut settings)
        .expect("settings part must be UTF-8");
    assert!(
        settings.contains("<w:defaultTabStop w:val=\"720\""),
        "paragraph overrides must not replace the document default"
    );
}

#[test]
fn competing_offsets_that_map_to_the_same_twip_are_rejected() {
    let block = paragraph(json!([
        { "offset": 100.01, "alignment": 2 },
        { "offset": 100.03, "alignment": 3 }
    ]));
    let xml = format!("<w:pPr xmlns:w=\"{}\"/>", source_xml::WORD_NAMESPACE);
    let rejected = properties(xml, &block, &mut Vec::new())
        .expect_err("twip collisions must reject ambiguous output");
    assert!(
        rejected.message.contains("same native twip"),
        "the format error must identify the collision"
    );
}

#[test]
fn positioned_tab_inheritance_clear_and_unsupported_leader() {
    let mut run = json!({"text":"\t","metadata":{"univerTextStyleResolution":{"version":1,
        "inherited":{"positionedTab":{"alignment":2,"relativeTo":"margin","leader":3}}}}});
    assert_eq!(super::run_tab(&run).unwrap(), r#"<w:ptab w:alignment="center" w:relativeTo="margin" w:leader="hyphen"/>"#);
    run["metadata"]["univerTextStyle"] = json!({"positionedTab":null});
    assert_eq!(super::run_tab(&run).unwrap(), "<w:tab/>");
    run["metadata"]["univerTextStyle"]["positionedTab"] = json!({"alignment":1,"relativeTo":"indent","leader":5});
    assert!(super::run_tab(&run).is_err());
    run["metadata"]["univerTextStyle"]["positionedTab"]["leader"] = json!(4);
    assert_eq!(super::run_tab(&run).unwrap(), r#"<w:ptab w:alignment="left" w:relativeTo="indent" w:leader="underscore"/>"#);
}

#[test]
fn local_settings_respect_bindings_revision_owners_and_explicit_zero() {
    let mut block = json!({"metadata":{
        "univerBodyParagraphSource":{"version":1,"paragraph":{"paragraphStyle":{"fixedTabStops":0}}},
        "univerParagraphPaginationResolution":{"version":1,"inherited":{"defaultTabStop":0,"fixedTabStops":1}}
    }});
    let source = format!(r#"<w:pPr xmlns:w="{}" xmlns:ovpt="urn:foreign" xmlns:mc="urn:other" xmlns:m="{}" m:Ignorable="ovpt" xmlns:x="{}" x:defaultTabStop="25"><w:pPrChange><w:pPr x:defaultTabStop="15"/></w:pPrChange></w:pPr>"#,
        source_xml::WORD_NAMESPACE, super::MC_NS, super::TAB_NS);
    let mut warnings = Vec::new();
    let saved = properties(source, &block, &mut warnings).unwrap();
    assert!(saved.contains(r#"m:Ignorable="ovpt ovpt_""#));
    assert!(saved.contains(r#"ovpt_:fixedTabStops="0""#));
    assert!(saved.contains(r#"ovpt_:defaultTabStop="0""#));
    assert!(!saved.contains(r#"x:defaultTabStop="25""#));
    let saved = properties(saved, &block, &mut warnings).unwrap();
    assert_eq!(saved.matches("ovpt_:fixedTabStops=").count(), 1);
    assert_eq!(warnings.len(), 1);
    let cleared = properties(saved, &json!({}), &mut warnings).unwrap();
    assert_eq!(cleared.matches("defaultTabStop=").count(), 1);
    assert!(cleared.contains(r#"x:defaultTabStop="15""#));
    assert!(!cleared.contains("fixedTabStops="));
    block["metadata"]["univerParagraphPaginationResolution"]["inherited"]["defaultTabStop"] = json!(-1);
    assert!(properties(String::new(), &block, &mut warnings).is_err());
    block["metadata"]["documentParagraphStyleIdentity"] = json!("named:Normal");
    let detached = properties(String::new(), &block, &mut warnings).unwrap();
    assert!(!detached.contains("defaultTabStop="));
    assert!(detached.contains("fixedTabStops="));
}
