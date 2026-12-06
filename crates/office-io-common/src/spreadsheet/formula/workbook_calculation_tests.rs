use super::{WorkbookCalculationSettings, normalize, read, write};
use crate::conditional_format_xml as xml;
use serde_json::json;

#[test]
fn invalid_author_fields_fall_back_independently() {
    let settings = normalize(Some(&json!({
        "iterativeCalculation": true, "maxIterations": 0, "maxChange": -1
    })));
    assert_eq!(
        settings,
        WorkbookCalculationSettings {
            iterative_calculation: true,
            ..WorkbookCalculationSettings::default()
        }
    );
    let settings = normalize(Some(&json!({"maxIterations": 32767, "maxChange": 1e-12})));
    assert_eq!(settings.max_iterations, 32767);
    assert_eq!(settings.max_change, 1e-12);
}

#[test]
fn native_properties_retain_unknown_attributes_and_automatic_table_policy() {
    let original = xml::parse(r#"<s:calcPr xmlns:s="http://schemas.openxmlformats.org/spreadsheetml/2006/main" calcMode="autoNoTable" iterate="true" iterateCount="17" iterateDelta="0.125" calcId="123" concurrentCalc="0"/>"#)
        .expect("valid native calculation properties");
    let properties = read(&original).expect("read native calculation properties");
    assert_eq!(properties.mode, "automatic");
    assert!(properties.settings.iterative_calculation);
    let source = serde_json::to_value(properties.source).expect("serialize retained properties");
    let output = write(
        Some("automatic"),
        Some(&json!({"maxIterations": 55})),
        Some(&source),
    )
    .expect("update author settings");
    let updated = xml::parse(&output).expect("valid emitted properties");
    assert_eq!(updated.attribute_ns("", "calcMode"), Some("autoNoTable"));
    assert_eq!(updated.attribute_ns("", "calcId"), Some("123"));
    assert_eq!(updated.attribute_ns("", "concurrentCalc"), Some("0"));
    assert_eq!(
        read(&updated)
            .expect("read edited properties")
            .settings
            .max_iterations,
        55
    );
}

#[test]
fn malformed_native_properties_and_unsupported_sources_are_rejected() {
    for attributes in [
        "iterate=\"yes\"",
        "iterateCount=\"0\"",
        "iterateDelta=\"NaN\"",
        "calcMode=\"unknown\"",
    ] {
        let input = format!(
            "<calcPr xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" {attributes}/>"
        );
        assert!(
            read(&xml::parse(&input).expect("well-formed XML")).is_err(),
            "invalid native scalar must reject: {attributes}"
        );
    }
    assert!(
        read(
            &xml::parse("<calcPr xmlns=\"urn:unrelated\"/>").expect("well-formed foreign element")
        )
        .is_err(),
        "foreign namespaces cannot supply calculation settings"
    );
    assert!(
        write(None, None, Some(&json!({"version":2,"xml":"<calcPr/>"}))).is_err(),
        "unsupported sources cannot be silently discarded"
    );
}
