//! Deferred native ZIP/font-DTO contracts, not Word/browser acceptance.
use office_io_common::{chart_xml, document_content_controls::CONTROL_SOURCE_PART};
use serde_json::{Value, json};
use std::io::{Cursor, Read};

fn paragraph(text: &str) -> Value {
    json!({"id":"code-p","type":"paragraph","level":0,"style":{},"metadata":{},"runs":[{"text":text,"fontFamily":"Arial","fontSize":18,"bold":false,"italic":false}]})
}
pub(super) fn model(text: &str) -> Value {
    json!({"kind":"document","blocks":[{"id":"code","type":"code","level":0,"runs":[],"style":{},"metadata":{},"code":{"language":"rust","showLineNumbers":false,"tabSize":4,"wrap":false},"children":[paragraph(text)]}]})
}
fn font() -> Value {
    json!({"family":"Arial","sizePt":18,"bold":false,"italic":false,"verticalAlign":"baseline"})
}
pub(super) fn metric(model: &mut Value, advance: f64, extent: f64) {
    let p = &model["blocks"][0]["children"][0];
    let mut hash = 2166136261u32;
    let mut length = 0;
    for run in p["runs"].as_array().unwrap() {
        for unit in run["text"].as_str().unwrap().encode_utf16() {
            hash = (hash ^ u32::from(unit)).wrapping_mul(16777619);
            length += 1;
        }
    }
    let run_fonts=p["runs"].as_array().unwrap().iter().map(|run|json!({"family":run["fontFamily"],"sizePt":run["fontSize"],"bold":run["bold"].as_bool().unwrap_or(false),
      "italic":run["italic"].as_bool().unwrap_or(false),"verticalAlign":run["verticalAlign"].as_str().unwrap_or("baseline"),"eastAsiaFamily":run["eastAsiaFontFamily"],"textLength":run["text"].as_str().unwrap().encode_utf16().count()})).collect::<Vec<_>>();
    model["metadata"] = json!({"officeCodeTabMetrics":{"version":1,"source":{"kind":"native","id":"test-font-adapter:Arial18"},"entries":[{
      "paragraphId":"code-p","tabSize":4,"font":font(),"advancePx":advance,"extentPx":extent,"textHash":format!("{hash:08x}"),"textLength":length,"runFonts":run_fonts}]}});
}
pub(super) fn part(bytes: &[u8], name: &str) -> String {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut xml = String::new();
    archive
        .by_name(name)
        .unwrap()
        .read_to_string(&mut xml)
        .unwrap();
    xml
}
pub(super) fn export(model: &Value) -> (Vec<u8>, Vec<crate::ExportWarning>) {
    crate::export_docx_bytes(&model.to_string()).unwrap()
}
pub(super) fn native(model: &mut Value) {
    let p = &mut model["blocks"][0]["children"][0];
    p["metadata"] = json!({"source":{"details":{"style":{"tabStops":[{"alignment":"left","positionTwips":900}]},"sourceFormat":{"version":1,"propertiesXml":"<w:pPr xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:f=\"urn:future\"><w:tabs f:hint=\"root\"><w:tab f:hint=\"stop\" w:val=\"left\" w:pos=\"900\"/></w:tabs></w:pPr>","namespaces":{"w":"http://schemas.openxmlformats.org/wordprocessingml/2006/main","f":"urn:future"}}}},
      "officeCodeTabSource":{"version":1,"tabSize":4,"font":font(),"stops":[{"alignment":"left","positionTwips":900}],"defaultStopTwips":450}});
}

#[test]
fn actual_font_adapter_metrics_set_native_twips_and_keep_mixed_run_fonts() {
    let mut input = model("a\t");
    input["blocks"][0]["children"][0]["runs"]
        .as_array_mut()
        .unwrap()
        .push(json!({"text":"b\t","fontFamily":"Courier New","fontSize":30}));
    metric(&mut input, 24.0, 120.0);
    let before = input.clone();
    let (bytes, warnings) = export(&input);
    assert!(warnings.is_empty());
    assert_eq!(input, before);
    let xml = part(&bytes, "word/document.xml");
    let root = chart_xml::parse(&xml).unwrap();
    let tabs = root.descendants("tab");
    assert!(tabs.iter().any(
        |tab| tab.attribute_ns(super::super::source_xml::WORD_NAMESPACE, "pos") == Some("360")
    ));
    assert!(xml.contains("Arial") && xml.contains("Courier New"));
    assert!(xml.contains("w:sz w:val=\"60\""));
}

#[test]
fn missing_metrics_preserve_real_tab_text_and_report_the_unaligned_grid() {
    let (bytes, warnings) = export(&model("a\tb"));
    assert_eq!(
        warnings
            .iter()
            .filter(|warning| warning.code == "DOCX_CODE_TAB_METRICS_MISSING")
            .count(),
        1
    );
    let xml = part(&bytes, "word/document.xml");
    assert!(xml.contains("<w:tab/>") && xml.contains("a") && xml.contains("b"));
    assert!(!xml.contains("<w:tabs"));
}

#[test]
fn stale_font_tab_size_and_text_measurements_are_rejected_atomically() {
    for change in [
        "fontFamily",
        "fontSize",
        "bold",
        "italic",
        "verticalAlign",
        "text",
        "tabSize",
    ] {
        let mut input = model("a\tb");
        metric(&mut input, 24.0, 96.0);
        if change == "tabSize" {
            input["blocks"][0]["code"][change] = json!(8);
        } else {
            input["blocks"][0]["children"][0]["runs"][0][change] = match change {
                "fontFamily" => json!("Consolas"),
                "fontSize" => json!(24),
                "bold" | "italic" => json!(true),
                "verticalAlign" => json!("subscript"),
                _ => json!("a\tb changed"),
            };
        }
        let error = crate::export_docx_bytes(&input.to_string()).unwrap_err();
        assert!(
            error.message.contains("stale code tab measurement"),
            "{change}: {error:?}"
        );
    }
}

#[test]
fn malformed_metrics_sources_advances_extents_and_duplicate_owners_are_rejected() {
    for field in ["advancePx", "extentPx", "textLength"] {
        let mut input = model("a\tb");
        metric(&mut input, 24.0, 96.0);
        input["metadata"]["officeCodeTabMetrics"]["entries"][0][field] = json!(-1);
        assert!(
            crate::export_docx_bytes(&input.to_string()).is_err(),
            "{field}"
        );
    }
    let mut input = model("a\tb");
    metric(&mut input, 24.0, 96.0);
    input["metadata"]["officeCodeTabMetrics"]["source"]["id"] = json!("");
    assert!(crate::export_docx_bytes(&input.to_string()).is_err());
    metric(&mut input, 24.0, 96.0);
    let duplicate = input["metadata"]["officeCodeTabMetrics"]["entries"][0].clone();
    input["metadata"]["officeCodeTabMetrics"]["entries"]
        .as_array_mut()
        .unwrap()
        .push(duplicate);
    assert!(crate::export_docx_bytes(&input.to_string()).is_err());
}

#[test]
fn dynamic_grid_covers_unwrapped_content_past_the_old_sixty_fourth_stop() {
    let mut input = model(&"\t".repeat(80));
    metric(&mut input, 24.0, 81.0 * 24.0);
    let (bytes, warnings) = export(&input);
    assert!(warnings.is_empty());
    let root = chart_xml::parse(&part(&bytes, "word/document.xml")).unwrap();
    let tabs = root.descendants("tab");
    assert_eq!(
        tabs.iter()
            .filter(|tab| tab
                .attribute_ns(super::super::source_xml::WORD_NAMESPACE, "pos")
                .is_some())
            .count(),
        81
    );
    assert!(tabs.iter().any(
        |tab| tab.attribute_ns(super::super::source_xml::WORD_NAMESPACE, "pos") == Some("29160")
    ));
    metric(&mut input, 24.0, 16385.0 * 24.0);
    assert!(crate::export_docx_bytes(&input.to_string()).is_err());
}

#[test]
fn current_native_stops_and_document_default_survive_text_edits_without_a_new_font_measurement() {
    let mut input = model("current\ttext");
    native(&mut input);
    input["metadata"] = json!({"source":{"defaultTabStopTwips":450}});
    let (bytes, warnings) = export(&input);
    assert!(warnings.is_empty());
    let xml = part(&bytes, "word/document.xml");
    assert!(
        xml.contains("w:pos=\"900\"") && xml.contains("f:hint=\"root\"") && xml.contains("current")
    );
    assert!(part(&bytes, "word/settings.xml").contains("w:val=\"450\""));
}

#[test]
fn changing_font_or_tab_size_invalidates_native_grid_and_explicit_metrics_preserve_extensions() {
    let mut input = model("current\ttext");
    native(&mut input);
    input["blocks"][0]["code"]["tabSize"] = json!(8);
    metric(&mut input, 48.0, 192.0);
    input["metadata"]["officeCodeTabMetrics"]["entries"][0]["tabSize"] = json!(8);
    let (bytes, warnings) = export(&input);
    assert!(warnings.is_empty());
    let xml = part(&bytes, "word/document.xml");
    assert!(
        xml.contains("w:pos=\"720\"")
            && xml.contains("f:hint=\"root\"")
            && xml.contains("f:hint=\"stop\"")
    );
    let root = chart_xml::parse(&xml).unwrap();
    assert!(root.descendants("tab").iter().any(|tab| {
        tab.attribute_ns(super::super::source_xml::WORD_NAMESPACE, "pos") == Some("900")
            && tab.attribute_ns(super::super::source_xml::WORD_NAMESPACE, "val") == Some("clear")
    }));
    let mut missing = model("current\ttext");
    native(&mut missing);
    missing["blocks"][0]["children"][0]["runs"][0]["fontSize"] = json!(24);
    let (_, warnings) = export(&missing);
    assert!(
        warnings
            .iter()
            .any(|warning| warning.code == "DOCX_CODE_TAB_METRICS_MISSING")
    );
}

#[test]
fn measurement_metadata_never_enters_native_author_sources_and_unknown_metrics_cannot_attach_elsewhere()
 {
    let mut input = model("secret current\ttext");
    metric(&mut input, 24.0, 192.0);
    let (bytes, _) = export(&input);
    let sidecar = part(&bytes, CONTROL_SOURCE_PART);
    assert!(
        !sidecar.contains("officeCodeTabMetrics")
            && !sidecar.contains("textHash")
            && !sidecar.contains("secret current")
    );
    input["metadata"]["officeCodeTabMetrics"]["entries"][0]["paragraphId"] = json!("another-p");
    assert!(crate::export_docx_bytes(&input.to_string()).is_err());
}

#[test]
fn unsupported_native_list_tabs_keep_their_source_and_report_the_canvas_difference() {
    let mut input = model("current\ttext");
    native(&mut input);
    let metadata = &mut input["blocks"][0]["children"][0]["metadata"];
    metadata["source"]["details"]["style"]["tabStops"][0]["alignment"] = json!("num");
    metadata["officeCodeTabSource"]["stops"][0]["alignment"] = json!("num");
    let xml = metadata["source"]["details"]["sourceFormat"]["propertiesXml"]
        .as_str()
        .unwrap()
        .replace("w:val=\"left\"", "w:val=\"num\"");
    metadata["source"]["details"]["sourceFormat"]["propertiesXml"] = json!(xml);
    let (bytes, warnings) = export(&input);
    assert!(
        warnings
            .iter()
            .any(|warning| warning.code == "DOCX_CODE_NATIVE_TABS_CANVAS_DIFFERENCE")
    );
    assert!(part(&bytes, "word/document.xml").contains("w:val=\"num\""));
}

#[test]
fn an_extent_measurement_cannot_be_reused_after_a_later_mixed_run_font_or_partition_changes() {
    let mut input = model("a\t");
    input["blocks"][0]["children"][0]["runs"]
        .as_array_mut()
        .unwrap()
        .push(json!({"text":"b\t","fontFamily":"Courier New","fontSize":30}));
    metric(&mut input, 24.0, 192.0);
    let mut changed = input.clone();
    changed["blocks"][0]["children"][0]["runs"][1]["fontSize"] = json!(36);
    assert!(
        crate::export_docx_bytes(&changed.to_string())
            .unwrap_err()
            .message
            .contains("stale code tab measurement")
    );
    input["blocks"][0]["children"][0]["runs"][0]["text"] = json!("a");
    input["blocks"][0]["children"][0]["runs"][1]["text"] = json!("\tb\t");
    assert!(
        crate::export_docx_bytes(&input.to_string())
            .unwrap_err()
            .message
            .contains("stale code tab measurement")
    );
}

#[test]
fn code_context_reaches_nested_table_quote_paragraphs_once_without_a_second_metric_owner() {
    let mut input = model("a\tb\t");
    metric(&mut input, 24.0, 96.0);
    let p = std::mem::take(&mut input["blocks"][0]["children"][0]);
    input["blocks"][0]["children"] = json!([{"id":"nested-table","type":"table","level":0,"runs":[],"style":{},"metadata":{"table":{"style":{"layout":"fixed","width":400},"columnWidths":[400],"rows":[{"cells":[{
      "rowSpan":1,"colSpan":1,"style":{},"blocks":[{"id":"nested-quote","type":"quote","level":0,"runs":[],"style":{},"metadata":{},"children":[p]}]}]}]}}}]);
    let (bytes, warnings) = export(&input);
    assert!(
        !warnings
            .iter()
            .any(|warning| warning.code == "DOCX_CODE_TAB_METRICS_MISSING")
    );
    let root = chart_xml::parse(&part(&bytes, "word/document.xml")).unwrap();
    let tabs = root.descendants("tab");
    assert_eq!(
        tabs.iter()
            .filter(|tab| tab
                .attribute_ns(super::super::source_xml::WORD_NAMESPACE, "pos")
                .is_some())
            .count(),
        4
    );
    assert_eq!(
        tabs.iter()
            .filter(|tab| tab
                .attribute_ns(super::super::source_xml::WORD_NAMESPACE, "pos")
                .is_none())
            .count(),
        2
    );
}

#[test]
fn supported_native_right_center_and_leaders_preserve_xml_without_an_unsupported_canvas_warning() {
    for alignment in ["left", "center", "right"] {
        for leader in ["none", "dot", "hyphen", "underscore", "heavy", "middleDot"] {
            let mut input = model("i\tAB");
            native(&mut input);
            let metadata = &mut input["blocks"][0]["children"][0]["metadata"];
            for path in ["source", "baseline"] {
                let stop = if path == "source" {
                    &mut metadata["source"]["details"]["style"]["tabStops"][0]
                } else {
                    &mut metadata["officeCodeTabSource"]["stops"][0]
                };
                stop["alignment"] = json!(alignment);
                stop["leader"] = json!(leader);
            }
            let xml = metadata["source"]["details"]["sourceFormat"]["propertiesXml"]
                .as_str()
                .unwrap()
                .replace(
                    "w:val=\"left\"",
                    &format!("w:val=\"{alignment}\" w:leader=\"{leader}\""),
                );
            metadata["source"]["details"]["sourceFormat"]["propertiesXml"] = json!(xml);
            let (bytes, warnings) = export(&input);
            assert!(!warnings.iter().any(|warning| matches!(
                warning.code,
                "DOCX_CODE_NATIVE_TABS_CANVAS_DIFFERENCE" | "DOCX_CODE_TAB_METRICS_MISSING"
            )));
            let xml = part(&bytes, "word/document.xml");
            assert!(
                xml.contains(&format!("w:val=\"{alignment}\""))
                    && xml.contains(&format!("w:leader=\"{leader}\""))
            );
        }
    }
}

#[test]
fn raw_native_leader_values_hidden_by_a_parser_fallback_are_still_reported_and_retained() {
    let mut input = model("i\tAB");
    native(&mut input);
    let format =
        &mut input["blocks"][0]["children"][0]["metadata"]["source"]["details"]["sourceFormat"];
    let xml = format["propertiesXml"]
        .as_str()
        .unwrap()
        .replace("w:val=\"left\"", "w:val=\"left\" w:leader=\"unknown\"");
    format["propertiesXml"] = json!(xml);
    let (bytes, warnings) = export(&input);
    assert!(
        warnings
            .iter()
            .any(|warning| warning.code == "DOCX_CODE_NATIVE_TABS_CANVAS_DIFFERENCE")
    );
    assert!(part(&bytes, "word/document.xml").contains("w:leader=\"unknown\""));
}

#[test]
fn code_cleared_leader_is_preserved_but_no_longer_an_active_canvas_difference() {
    let mut source = model("a\tb");
    native(&mut source);
    let metadata = &mut source["blocks"][0]["children"][0]["metadata"];
    let stops = json!([{"alignment":"left","leader":"future","positionTwips":900},
        {"alignment":"clear","positionTwips":900}]);
    metadata["source"]["details"]["style"]["tabStops"] = stops.clone();
    metadata["officeCodeTabSource"]["stops"] = stops;
    metadata["source"]["details"]["sourceFormat"]["propertiesXml"] = json!(r#"<w:pPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:tabs><w:tab w:val="left" w:leader="future" w:pos="900"/><w:tab w:val="clear" w:pos="900"/></w:tabs></w:pPr>"#);
    let (bytes, warnings) = export(&source);
    let xml = part(&bytes, "word/document.xml");
    assert!(xml.contains("w:leader=\"future\"") && xml.contains("w:val=\"clear\""));
    assert!(!warnings.iter().any(|warning| warning.code == "DOCX_CODE_NATIVE_TABS_CANVAS_DIFFERENCE"));
}
