//! Deferred real native ZIP contracts. Rendering and Office acceptance are separate.
use super::code_tabs_tests::{export, metric, model, native, part};
use serde_json::{Value, json};

pub(super) fn stop(input: &mut Value, alignment: &str, position: i64) {
    let metadata = &mut input["blocks"][0]["children"][0]["metadata"];
    for path in ["source", "baseline"] {
        let value = if path == "source" {
            &mut metadata["source"]["details"]["style"]["tabStops"][0]
        } else {
            &mut metadata["officeCodeTabSource"]["stops"][0]
        };
        value["alignment"] = json!(alignment);
        value["positionTwips"] = json!(position);
    }
    let xml = metadata["source"]["details"]["sourceFormat"]["propertiesXml"]
        .as_str()
        .unwrap()
        .replace("w:val=\"left\"", &format!("w:val=\"{alignment}\""))
        .replace("w:pos=\"900\"", &format!("w:pos=\"{position}\""));
    metadata["source"]["details"]["sourceFormat"]["propertiesXml"] = json!(xml);
}

#[test]
fn supported_explicit_decimal_and_bar_stops_keep_their_current_native_properties() {
    for alignment in ["decimal", "bar"] {
        let mut input = model("i\t123.45 kg");
        native(&mut input);
        stop(&mut input, alignment, 1800);
        let (bytes, warnings) = export(&input);
        assert!(!warnings.iter().any(|warning| matches!(
            warning.code,
            "DOCX_CODE_NATIVE_TABS_CANVAS_DIFFERENCE" | "DOCX_CODE_TAB_METRICS_MISSING"
        )));
        let xml = part(&bytes, "word/document.xml");
        assert!(xml.contains(&format!("w:val=\"{alignment}\"")) && xml.contains("w:pos=\"1800\""));
        assert!(xml.contains("<w:tab/>"));
    }
}

#[test]
fn a_native_bar_is_retained_without_inserting_a_tab_character_into_the_body() {
    let mut input = model("no tabs");
    native(&mut input);
    stop(&mut input, "bar", 1800);
    let (bytes, warnings) = export(&input);
    assert!(warnings.is_empty());
    let xml = part(&bytes, "word/document.xml");
    assert!(xml.contains("w:val=\"bar\"") && xml.contains("no tabs"));
    assert!(!xml.contains("<w:tab/>"));
}

#[test]
fn rebuilding_a_code_grid_preserves_a_noncolliding_bar_and_its_extension_attributes() {
    let mut input = model("i\tAB");
    native(&mut input);
    stop(&mut input, "bar", 901);
    input["blocks"][0]["code"]["tabSize"] = json!(8);
    metric(&mut input, 48.0, 192.0);
    input["metadata"]["officeCodeTabMetrics"]["entries"][0]["tabSize"] = json!(8);
    let (bytes, warnings) = export(&input);
    assert!(warnings.is_empty());
    let xml = part(&bytes, "word/document.xml");
    assert!(
        xml.contains("w:val=\"bar\"")
            && xml.contains("w:pos=\"901\"")
            && xml.contains("f:hint=\"stop\"")
    );
    assert!(xml.contains("w:pos=\"720\""));
}

#[test]
fn a_conflicting_grid_does_not_silently_replace_a_native_bar() {
    let mut input = model("i\tAB");
    native(&mut input);
    stop(&mut input, "bar", 1440);
    input["blocks"][0]["code"]["tabSize"] = json!(8);
    metric(&mut input, 48.0, 192.0);
    input["metadata"]["officeCodeTabMetrics"]["entries"][0]["tabSize"] = json!(8);
    let before = input.clone();
    let error = crate::export_docx_bytes(&input.to_string()).unwrap_err();
    assert!(error.message.contains("DOCX_CODE_TAB_BAR_COLLISION"));
    assert_eq!(input, before);
}

#[test]
fn an_unproven_implicit_decimal_cell_retains_its_source_and_reports_the_remaining_gap() {
    let mut input = model("123.45 kg\n67.89 kg");
    native(&mut input);
    stop(&mut input, "decimal", 1800);
    input["blocks"][0]["children"][0]["metadata"]
        .as_object_mut()
        .unwrap()
        .remove("officeCodeTabSource");
    let (bytes, warnings) = export(&input);
    assert!(
        warnings
            .iter()
            .any(|warning| warning.code == "DOCX_CODE_DECIMAL_IMPLICIT_TAB_UNMAPPED")
    );
    let xml = part(&bytes, "word/document.xml");
    assert!(xml.contains("w:val=\"decimal\"") && xml.contains("123.45 kg"));
    assert!(!xml.contains("<w:tab/>"));
}
