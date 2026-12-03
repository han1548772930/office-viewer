//! Deferred migration contracts; no mutation is published until all sections map.
use super::*;

fn model(unequal: bool) -> Value {
    let columns = if unequal {
        "<w:col w:w=\"1500\" f:hint=\"keep\"/><w:col w:w=\"4500\"/>"
    } else {
        ""
    };
    let xml = format!(
        "<w:sectPr xmlns:w=\"{}\" xmlns:f=\"urn:future\"><w:cols w:num=\"2\" w:equalWidth=\"{}\">{columns}</w:cols></w:sectPr>",
        source_xml::WORD_NAMESPACE,
        u8::from(!unequal)
    );
    json!({"kind":"document","page":{"width":600,"height":800,"marginLeft":50,"marginRight":50,"marginTop":40,"marginBottom":40},
      "blocks":[{"id":"body","type":"paragraph","runs":[{"text":"Current"}],"style":{}}],"sectionSetup":{"columnCount":2},
      "metadata":{"source":{"sectionLayout":[{"sectionPropertiesXml":xml,"geometry":{"version":1,"columnCount":2,"unsupportedFeatures":[if unequal{OLD_WIDTHS}else{OLD_GAP}]}}]}}})
}

#[test]
fn known_legacy_explicit_definitions_recover_current_native_columns_and_inherited_namespace_attributes()
 {
    let mut value = model(true);
    assert_eq!(migrate(&mut value).unwrap(), 1);
    assert_eq!(
        value["sectionSetup"]["columnProperties"],
        json!([{"width":100.0,"paddingEnd":0.0},{"width":300.0,"paddingEnd":0.0}])
    );
    let source = value["sectionSetup"]["columnSource"]["xml"]
        .as_str()
        .unwrap();
    let root = current_columns(source, true).unwrap();
    assert!(root.children().any(|node| {
        node.attributes
            .iter()
            .any(|attribute| attribute.namespace == "urn:future" && attribute.value == "keep")
    }));
    assert_eq!(
        value["metadata"]["source"]["sectionLayout"][0]["geometry"]["unsupportedFeatures"],
        json!([])
    );
    assert!(super::super::Plan::new(&value).is_ok());
    assert_eq!(migrate(&mut value).unwrap(), 0);
}

#[test]
fn omitted_global_gap_is_migrated_to_the_schema_default_without_inventing_equal_width_children() {
    let mut value = model(false);
    assert_eq!(migrate(&mut value).unwrap(), 1);
    assert_eq!(value["sectionSetup"]["columnGap"], 48.0);
    assert!(value["sectionSetup"].get("columnProperties").is_none());
    assert!(super::super::Plan::new(&value).is_ok());
}

#[test]
fn current_complete_domain_intent_and_its_capsule_take_precedence_over_old_metadata_sources() {
    let mut value = model(true);
    value["sectionSetup"] = json!({"columnCount":2,"columnGap":20,"columnSource":{"version":1,"xml":format!("<w:cols xmlns:w=\"{}\" w:equalWidth=\"0\"><w:col w:w=\"3000\"/><w:col w:w=\"6000\"/></w:cols>",source_xml::WORD_NAMESPACE)}});
    let before = value["sectionSetup"].clone();
    assert_eq!(migrate(&mut value).unwrap(), 1);
    assert_eq!(value["sectionSetup"], before);
    let plan = super::super::Plan::new(&value).unwrap();
    assert!(
        plan.sections[0]
            .columns_xml()
            .contains("w:equalWidth=\"1\"")
    );
}

#[test]
fn ambiguous_author_edits_unknown_flags_and_missing_widths_keep_the_original_snapshot_rejected() {
    for kind in 0..4 {
        let mut value = model(true);
        match kind {
            0 => value["sectionSetup"]["columnGap"] = json!(18),
            1 => {
                value["metadata"]["source"]["sectionLayout"][0]["geometry"]["unsupportedFeatures"] =
                    json!([OLD_WIDTHS, "futureUnmappedLayout"])
            }
            2 => {
                let xml = value["metadata"]["source"]["sectionLayout"][0]["sectionPropertiesXml"]
                    .as_str()
                    .unwrap()
                    .replace(" w:w=\"1500\"", "");
                value["metadata"]["source"]["sectionLayout"][0]["sectionPropertiesXml"] =
                    json!(xml);
            }
            _ => value["sectionSetup"]["columnCount"] = json!(3),
        }
        let before = value.clone();
        assert!(migrate(&mut value).is_err());
        assert_eq!(value, before);
    }
}

#[test]
fn a_later_failure_cannot_publish_an_earlier_successful_section_migration() {
    let mut value = model(true);
    value["blocks"].as_array_mut().unwrap().push(
        json!({"id":"next","type":"sectionBreak","sectionBreak":{"type":"continuous","setup":{}}}),
    );
    let mut second = value["metadata"]["source"]["sectionLayout"][0].clone();
    second["geometry"]["unsupportedFeatures"] = json!(["unknown"]);
    value["metadata"]["source"]["sectionLayout"]
        .as_array_mut()
        .unwrap()
        .push(second);
    let before = value.clone();
    assert!(migrate(&mut value).is_err());
    assert_eq!(value, before);
}

#[test]
fn current_native_changes_replace_only_values_that_still_match_the_old_typed_baseline() {
    let mut value = model(false);
    value["sectionSetup"]["columnGap"] = json!(20);
    value["metadata"]["source"]["sectionLayout"][0]["geometry"]["columnGap"] = json!(20);
    let xml = value["metadata"]["source"]["sectionLayout"][0]["sectionPropertiesXml"]
        .as_str()
        .unwrap()
        .replace("w:num=\"2\"", "w:num=\"2\" w:space=\"450\"");
    value["metadata"]["source"]["sectionLayout"][0]["sectionPropertiesXml"] = json!(xml);
    assert_eq!(migrate(&mut value).unwrap(), 1);
    assert_eq!(value["sectionSetup"]["columnGap"], 30.0);
}

#[test]
fn legacy_canonical_word_scope_is_recovered_but_unknown_unbound_foreign_prefixes_are_not_guessed() {
    let mut value = model(false);
    value["metadata"]["source"]["sectionLayout"][0]["sectionPropertiesXml"] =
        json!("<w:sectPr><w:cols w:num=\"2\"/></w:sectPr>");
    assert_eq!(migrate(&mut value).unwrap(), 1);
    assert_eq!(value["sectionSetup"]["columnGap"], 48.0);
    let mut value = model(false);
    value["metadata"]["source"]["sectionLayout"][0]["sectionPropertiesXml"] =
        json!("<w:sectPr><w:cols w:num=\"2\" f:flag=\"keep\"/></w:sectPr>");
    let before = value.clone();
    assert!(migrate(&mut value).is_err());
    assert_eq!(value, before);
}
