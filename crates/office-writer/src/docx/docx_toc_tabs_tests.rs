//! Deferred native writer packet and ZIP contracts; no Office/browser acceptance claim.

use std::io::{Cursor, Read};

use serde_json::{Value, json};

use super::super::source_xml;
use super::Metrics;

const WORD: &str = source_xml::WORD_NAMESPACE;

fn model(text: &str) -> Value {
    json!({"kind":"document","name":"Directory","blocks":[{
        "id":"toc-row","type":"paragraph","level":0,
        "style":{"indent":0,"indentStart":0,"align":"left"},
        "runs":[{"id":"text","text":text,"fontFamily":"Arial","fontSize":11,"bold":false,"italic":false,"color":"#111111"}],
        "metadata":{"documentToc":{"id":"toc","role":"entry"}}
    }]})
}

fn packet(input: &mut Value, stops: Value) {
    let block = &input["blocks"][0];
    input["officeDocumentTocTabMetrics"] = json!({"version":1,"source":{"kind":"canvas2d","id":"export-owner"},"entries":[{
        "paragraphId":"toc-row","tocId":"toc","runs":block["runs"],"style":block["style"],"stops":stops
    }]});
}

fn destinations() -> Value {
    json!([{"offset":2,"positionPx":44.0,"alignment":"left","leader":"none"},
        {"offset":10,"positionPx":320.04,"alignment":"right","leader":"dots"}])
}

fn properties(
    metrics: &mut Metrics,
    input: &Value,
    body: &str,
) -> Result<String, crate::ExportError> {
    metrics.properties(
        format!("<w:pPr xmlns:w=\"{WORD}\">{body}</w:pPr>"),
        &input["blocks"][0],
    )
}

fn part(bytes: &[u8], name: &str) -> String {
    let mut archive =
        zip::ZipArchive::new(Cursor::new(bytes)).expect("writer must produce a native ZIP");
    let mut content = String::new();
    archive
        .by_name(name)
        .expect("native DOCX part must exist")
        .read_to_string(&mut content)
        .expect("DOCX part must be UTF-8");
    content
}

#[test]
fn utf16_destinations_round_to_twips_and_keep_schema_order() {
    let mut input = model("3.\t😀Alpha\t12");
    packet(&mut input, destinations());
    let before = input.clone();
    let mut metrics = Metrics::new(&input).expect("valid directory packet");
    let xml = properties(
        &mut metrics,
        &input,
        "<w:pBdr/><w:spacing/><w:ind/><w:rPr/>",
    )
    .expect("valid measured properties");
    let root = source_xml::parse_xml(&xml, false).expect("properties must remain XML");
    let names = root
        .children()
        .map(|node| node.local.as_str())
        .collect::<Vec<_>>();
    assert_eq!(names, ["pBdr", "tabs", "spacing", "ind", "rPr"]);
    let tabs = root
        .child("tabs")
        .expect("measured directory requires native stops");
    let stops = tabs
        .children()
        .map(|node| {
            (
                node.attribute("pos"),
                node.attribute("val"),
                node.attribute("leader"),
            )
        })
        .collect::<Vec<_>>();
    assert_eq!(
        stops,
        [
            (Some("660"), Some("left"), Some("none")),
            (Some("4801"), Some("right"), Some("dot"))
        ]
    );
    metrics
        .finish()
        .expect("current paragraph owner was consumed");
    assert_eq!(input, before);
}

#[test]
fn measured_stops_preserve_foreign_attributes_children_and_unrelated_destinations() {
    let mut input = model("3.\t😀Alpha\t12");
    packet(&mut input, destinations());
    let mut metrics = Metrics::new(&input).expect("valid directory packet");
    let xml = format!(
        r#"<w:pPr xmlns:w="{WORD}" xmlns:f="urn:future" f:owner="keep"><w:tabs f:hint="root"><w:tab w:pos="9000" w:val="center"/><f:between/><w:tab w:pos="660" w:val="right" f:hint="stop"><f:inside/></w:tab></w:tabs><w:spacing/></w:pPr>"#
    );
    let xml = metrics
        .properties(xml, &input["blocks"][0])
        .expect("native stops can be reconciled");
    let root = source_xml::parse_xml(&xml, false).expect("foreign namespaces remain declared");
    let tabs = root.child("tabs").expect("native tabs survive");
    let positions = tabs
        .children()
        .filter(|node| node.is_word("tab"))
        .map(|node| node.attribute("pos"))
        .collect::<Vec<_>>();
    assert_eq!(positions, [Some("660"), Some("4801"), Some("9000")]);
    assert!(
        xml.contains("f:hint=\"root\"")
            && xml.contains("f:hint=\"stop\"")
            && xml.contains("<f:inside/>"),
        "foreign tab content must survive the update"
    );
    assert_eq!(
        tabs.children().nth(1).map(|node| node.name.as_str()),
        Some("f:between")
    );
    assert!(
        xml.contains("f:owner=\"keep\""),
        "unrelated paragraph attributes must remain intact"
    );
}

#[test]
fn invalid_offsets_positions_and_colliding_destinations_fail_before_owner_consumption() {
    for stops in [
        json!([{"offset":4,"positionPx":44,"alignment":"left","leader":"none"}]),
        json!([{"offset":2,"positionPx":-1,"alignment":"left","leader":"none"}]),
        json!([{"offset":2,"positionPx":44,"alignment":"num","leader":"none"}]),
        json!([{"offset":2,"positionPx":44,"alignment":"left","leader":"unknown"}]),
        json!([{"offset":2,"positionPx":44,"alignment":"left","leader":"none"}, {"offset":10,"positionPx":44,"alignment":"right","leader":"dots"}]),
        json!([{"offset":2,"positionPx":44,"alignment":"left","leader":"none"}]),
    ] {
        let mut input = model("3.\t😀Alpha\t12");
        packet(&mut input, stops);
        let mut metrics =
            Metrics::new(&input).expect("typed packet reaches destination validation");
        assert!(
            properties(&mut metrics, &input, "").is_err(),
            "invalid destination must reject native output"
        );
        assert!(
            metrics.finish().is_err(),
            "rejected output must not consume its owner"
        );
    }
}

#[test]
fn retired_duplicate_or_unwritten_measurement_owners_are_rejected() {
    for field in ["runs", "style", "toc"] {
        let mut input = model("3.\t😀Alpha\t12");
        packet(&mut input, destinations());
        if field == "toc" {
            input["blocks"][0]["metadata"]["documentToc"]["id"] = json!("new-toc");
        } else if field == "runs" {
            input["blocks"][0]["runs"][0]["text"] = json!("changed");
        } else {
            input["blocks"][0]["style"]["indentStart"] = json!(20);
        }
        let mut metrics =
            Metrics::new(&input).expect("packet is well-formed before owner validation");
        assert!(
            properties(&mut metrics, &input, "").is_err(),
            "retired {field} owner must be rejected"
        );
    }
    let mut input = model("3.\t😀Alpha\t12");
    packet(&mut input, destinations());
    assert!(
        Metrics::new(&input)
            .expect("valid unused packet")
            .finish()
            .is_err(),
        "unwritten owner must reject output"
    );
    let entry = input["officeDocumentTocTabMetrics"]["entries"][0].clone();
    input["officeDocumentTocTabMetrics"]["entries"]
        .as_array_mut()
        .expect("entries are an array")
        .push(entry);
    assert!(
        Metrics::new(&input).is_err(),
        "duplicate paragraph owners must be rejected"
    );
}

#[test]
fn duplicate_native_tab_owners_cannot_drop_retained_extension_content() {
    let mut input = model("3.\t😀Alpha\t12");
    packet(&mut input, destinations());
    for xml in [
        "<w:tabs/><w:tabs/>",
        "<w:tabs><w:tab w:pos=\"660\"/><w:tab w:pos=\"660\"/></w:tabs>",
    ] {
        let mut metrics = Metrics::new(&input).expect("valid directory packet");
        assert!(
            properties(&mut metrics, &input, xml).is_err(),
            "duplicate native owners must fail explicitly"
        );
    }
}

#[test]
fn native_zip_contains_real_tabs_and_no_writer_only_measurement_sidecar() {
    let mut input = model("3.\t😀Alpha\t12");
    packet(&mut input, destinations());
    let before = input.clone();
    let (bytes, _) = crate::export_docx_bytes(&input.to_string())
        .expect("measured directory must write a native DOCX");
    let xml = part(&bytes, "word/document.xml");
    assert!(
        xml.contains("w:pos=\"660\"") && xml.contains("w:pos=\"4801\""),
        "actual positions must reach paragraph pPr"
    );
    assert_eq!(xml.matches("<w:tab/>").count(), 2);
    assert!(
        xml.contains("😀Alpha"),
        "logical heading text must survive native output"
    );
    let mut archive = zip::ZipArchive::new(Cursor::new(&bytes)).expect("valid native ZIP");
    for index in 0..archive.len() {
        let mut content = String::new();
        let mut item = archive.by_index(index).expect("ZIP entry must be readable");
        if item.name().expect("valid ZIP entry name").ends_with(".xml") {
            item.read_to_string(&mut content)
                .expect("DOCX XML must be UTF-8");
            assert!(
                !content.contains("officeDocumentTocTabMetrics"),
                "writer-only measurements cannot enter native parts"
            );
        }
    }
    assert_eq!(input, before);
}

#[test]
fn cleared_page_stop_keeps_native_clear_and_actual_default_grid_destination() {
    let mut input = model("😀Alpha\t12");
    let body =
        "<w:tabs><w:tab w:val=\"clear\" w:pos=\"4800\"/></w:tabs><w:spacing w:after=\"120\"/>";
    input["blocks"][0]["metadata"]["source"] = json!({"details":{"sourceFormat":{
        "version":1,"namespaces":{"w":WORD},
        "propertiesXml":format!("<w:pPr xmlns:w=\"{WORD}\">{body}</w:pPr>")
    }}});
    packet(
        &mut input,
        json!([{"offset":7,"positionPx":96,"alignment":"left","leader":"none"}]),
    );
    let before = input.clone();
    let mut metrics = Metrics::new(&input).expect("current default-grid packet");
    let xml = properties(&mut metrics, &input, body).expect("default grid retains native clear");
    let root =
        source_xml::parse_xml(&xml, false).expect("measured paragraph properties remain XML");
    let stops = root
        .child("tabs")
        .expect("clear and measured grid share a native tab owner")
        .children()
        .map(|node| {
            (
                node.attribute("pos"),
                node.attribute("val"),
                node.attribute("leader"),
            )
        })
        .collect::<Vec<_>>();
    assert_eq!(
        stops,
        [
            (Some("1440"), Some("left"), Some("none")),
            (Some("4800"), Some("clear"), None)
        ]
    );
    metrics
        .finish()
        .expect("current default-grid owner is written");
    let (bytes, _) = crate::export_docx_bytes(&input.to_string())
        .expect("cleared directory separator writes a native DOCX");
    let xml = part(&bytes, "word/document.xml");
    let document = source_xml::parse_xml(&xml, true).expect("native directory remains XML");
    let tabs = document
        .child("body")
        .and_then(|body| body.child("p"))
        .and_then(|paragraph| paragraph.child("pPr"))
        .and_then(|properties| properties.child("tabs"))
        .expect("native directory has both grid and clear stops");
    assert_eq!(
        tabs.children()
            .map(|node| (node.attribute("pos"), node.attribute("val")))
            .collect::<Vec<_>>(),
        [(Some("1440"), Some("left")), (Some("4800"), Some("clear"))]
    );
    assert_eq!(xml.matches("<w:tab/>").count(), 1);
    assert!(
        xml.contains("😀Alpha"),
        "native output retains UTF-16 heading text"
    );
    assert_eq!(input, before);
}

#[test]
fn tracked_paragraph_format_keeps_its_own_previous_stops() {
    let mut input = model("3.\t😀Alpha\t12");
    input["metadata"] = json!({"documentRevisions":{"version":1,"tracking":true,"changes":[],"unresolved":[],"paragraphFormats":[{
        "id":"format-change","kind":"formatting","blockId":"toc-row","author":"Editor",
        "before":{"type":"paragraph","level":0,"style":{"indent":0,"indentStart":24,"align":"left"},"metadata":{},
            "sourceFormat":{"version":1,"namespaces":{"w":WORD},
                "propertiesXml":format!("<w:pPr xmlns:w=\"{WORD}\"><w:tabs><w:tab w:val=\"left\" w:pos=\"1500\"/></w:tabs><w:ind w:left=\"360\"/></w:pPr>")}}
    }]}});
    packet(&mut input, destinations());
    let (bytes, _) = crate::export_docx_bytes(&input.to_string())
        .expect("current metrics must not reject previous paragraph formatting");
    let xml = part(&bytes, "word/document.xml");
    let document = source_xml::parse_xml(&xml, true).expect("native document must remain XML");
    let current = document
        .child("body")
        .and_then(|body| body.child("p"))
        .and_then(|paragraph| paragraph.child("pPr"))
        .expect("current paragraph properties must exist");
    let old = current
        .child("pPrChange")
        .and_then(|change| change.child("pPr"))
        .expect("tracked paragraph must retain prior pPr");
    let current_positions = current
        .child("tabs")
        .expect("current measured tabs")
        .children()
        .map(|node| node.attribute("pos"))
        .collect::<Vec<_>>();
    let old_positions = old
        .child("tabs")
        .expect("previous native tabs")
        .children()
        .map(|node| node.attribute("pos"))
        .collect::<Vec<_>>();
    assert_eq!(current_positions, [Some("660"), Some("4801")]);
    assert_eq!(old_positions, [Some("1500")]);
}

#[test]
fn preserved_title_center_and_decimal_destinations_reach_native_paragraph_properties() {
    let mut input = model("3.\tA\tBeta\t12.5\t9");
    packet(
        &mut input,
        json!([
            {"offset":2,"positionPx":44,"alignment":"left","leader":"none"},
            {"offset":4,"positionPx":120,"alignment":"center","leader":"dots"},
            {"offset":9,"positionPx":240,"alignment":"decimal","leader":"none"},
            {"offset":14,"positionPx":320,"alignment":"right","leader":"dots"}
        ]),
    );
    let before = input.clone();
    let mut metrics = Metrics::new(&input).expect("current title tab packet");
    let xml = properties(&mut metrics, &input, "").expect("title tab properties");
    let root = source_xml::parse_xml(&xml, false).expect("title tab properties remain XML");
    let stops = root
        .child("tabs")
        .expect("title tabs retain a native owner")
        .children()
        .map(|node| (node.attribute("pos"), node.attribute("val")))
        .collect::<Vec<_>>();
    assert_eq!(
        stops,
        [
            (Some("660"), Some("left")),
            (Some("1800"), Some("center")),
            (Some("3600"), Some("decimal")),
            (Some("4800"), Some("right"))
        ]
    );
    metrics
        .finish()
        .expect("all current title tabs were written");
    let (bytes, _) =
        crate::export_docx_bytes(&input.to_string()).expect("title tabs write native DOCX");
    let xml = part(&bytes, "word/document.xml");
    assert!(
        xml.contains("w:val=\"center\"") && xml.contains("w:val=\"decimal\""),
        "native title tabs must preserve their center and decimal alignments"
    );
    assert_eq!(xml.matches("<w:tab/>").count(), 4);
    assert_eq!(input, before);
}
