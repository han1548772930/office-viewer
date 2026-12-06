//! Deferred snapshot -> Rust source migration -> native writer/parser contracts.
use super::*;
use serde_json::json;

fn model()->Value{
    json!({"kind":"document","id":"legacy-document","name":"Legacy","page":{"width":600,"height":800,"marginTop":40,"marginBottom":40,"marginLeft":50,"marginRight":50},
      "blocks":[{"id":"p","type":"paragraph","runs":[{"id":"r","text":"当前正文 😀","bold":true}],"style":{},"metadata":{"keep":"current"}}],"sectionSetup":{"columnCount":2},
      "comments":{"thread":{"id":"thread","messages":[{"text":"Current comment"}]}},
      "metadata":{"source":{"sectionLayout":[{"sectionPropertiesXml":"<w:sectPr xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:cols w:equalWidth=\"0\"><w:col w:w=\"1500\"/><w:col w:w=\"4500\"/></w:cols></w:sectPr>",
        "geometry":{"version":1,"columnCount":2,"unsupportedFeatures":["explicitSectionColumnWidths"]}}]}}})
}
fn normalize(model:&Value)->DocumentSnapshotNormalization{normalize_document_snapshot_bytes(&serde_json::to_vec(model).unwrap()).unwrap()}

#[test]
fn opening_a_legacy_snapshot_recovers_current_columns_without_rebuilding_body_or_resources(){
    let input=model();let output=normalize(&input);assert_eq!(output.migrated_sections,1);
    assert_eq!(output.snapshot["sectionSetup"]["columnProperties"],json!([{"width":100.0,"paddingEnd":0.0},{"width":300.0,"paddingEnd":0.0}]));
    for key in ["blocks","comments","id","name","page"]{assert_eq!(output.snapshot[key],input[key]);}
    assert_eq!(output.snapshot["metadata"]["geometryStatus"],"native-section-geometry");assert_eq!(normalize(&output.snapshot).migrated_sections,0);
}

#[test]
fn absent_gap_uses_schema_default_and_current_typed_baseline_can_recover_an_external_change(){
    let mut input=model();let section=&mut input["metadata"]["source"]["sectionLayout"][0];
    section["sectionPropertiesXml"]=json!("<w:sectPr><w:cols w:num=\"2\"/></w:sectPr>");section["geometry"]["unsupportedFeatures"]=json!(["implicitSectionColumnGap"]);
    assert_eq!(normalize(&input).snapshot["sectionSetup"]["columnGap"],48.0);
    input["sectionSetup"]["columnGap"]=json!(20);input["metadata"]["source"]["sectionLayout"][0]["geometry"]["columnGap"]=json!(20);
    input["metadata"]["source"]["sectionLayout"][0]["sectionPropertiesXml"]=json!("<w:sectPr><w:cols w:num=\"2\" w:space=\"450\"/></w:sectPr>");
    assert_eq!(normalize(&input).snapshot["sectionSetup"]["columnGap"],30.0);
}

#[test]
fn current_authored_equal_mode_and_its_column_capsule_cannot_be_replaced_by_older_metadata(){
    let mut input=model();input["sectionSetup"]=json!({"columnCount":2,"columnGap":30,"columnSource":{"version":1,
      "xml":"<w:cols xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" w:equalWidth=\"0\"><w:col w:w=\"3000\"/><w:col w:w=\"6000\"/></w:cols>"}});
    let output=normalize(&input);assert_eq!(output.snapshot["sectionSetup"],input["sectionSetup"]);assert_eq!(output.migrated_sections,1);
}

#[test]
fn strict_aliases_and_foreign_properties_are_retained_in_current_complete_column_sources(){
    let mut input=model();input["metadata"]["source"]["sectionLayout"][0]["sectionPropertiesXml"]=json!("<q:sectPr xmlns:q=\"http://purl.oclc.org/ooxml/wordprocessingml/main\" xmlns:f=\"urn:future\"><q:cols q:equalWidth=\"0\" f:flag=\"keep\"><q:col q:w=\"1500\"/><q:col q:w=\"4500\"/></q:cols></q:sectPr>");
    let output=normalize(&input);let xml=output.snapshot["sectionSetup"]["columnSource"]["xml"].as_str().unwrap();
    let native=office_io_common::chart_xml::parse(xml).unwrap();assert_eq!(native.attribute_ns("urn:future","flag"),Some("keep"));
    assert_eq!(output.snapshot["sectionSetup"]["columnProperties"][1]["width"],300.0);
}

#[test]
fn conflicts_unknown_flags_missing_width_and_ambiguous_marker_mappings_remain_rejected(){
    for kind in 0..5{let mut input=model();match kind{
      0=>input["sectionSetup"]["columnGap"]=json!(18),
      1=>input["metadata"]["source"]["sectionLayout"][0]["geometry"]["unsupportedFeatures"]=json!(["explicitSectionColumnWidths","futureBehavior"]),
      2=>input["metadata"]["source"]["sectionLayout"][0]["sectionPropertiesXml"]=json!("<w:sectPr><w:cols w:equalWidth=\"0\"><w:col/></w:cols></w:sectPr>"),
      3=>input["blocks"].as_array_mut().unwrap().push(json!({"id":"next","type":"sectionBreak","sectionBreak":{"type":"continuous"}})),
      _=>input["metadata"]["source"]["sectionLayout"][0]["geometry"]["unsupportedFeatures"]=json!("explicitSectionColumnWidths"),
    }
    assert!(normalize_document_snapshot_bytes(&serde_json::to_vec(&input).unwrap()).is_err());}
}

#[test]
fn snapshots_without_migration_flags_retain_all_current_data_and_invalid_root_inputs_fail_explicitly(){
    let mut input=model();input["metadata"]["source"]["sectionLayout"][0]["geometry"]["unsupportedFeatures"]=json!([]);
    let output=normalize(&input);assert_eq!(output.migrated_sections,0);assert_eq!(output.snapshot,input);
    for bytes in [b"null".as_slice(),b"{bad",b"{}",b"{\"kind\":\"workbook\",\"blocks\":[]}"]{assert!(normalize_document_snapshot_bytes(bytes).is_err());}
}

#[test]
fn opened_snapshot_exports_real_native_columns_and_reopens_through_the_existing_duke_parser(){
    let mut input=model();input["comments"]=json!({});let opened=normalize(&input);
    let bytes=office_writer::export_docx_bytes(&opened.snapshot.to_string()).unwrap().0;
    let data=serde_json::to_value(crate::parser::parse_office_bytes(&bytes,"legacy-opened.docx").unwrap()).unwrap();
    assert_eq!(data["payload"]["data"]["sectionLayout"][0]["geometry"]["columnProperties"],opened.snapshot["sectionSetup"]["columnProperties"]);
    assert!(data["payload"]["data"]["blocks"].to_string().contains("当前正文 😀"));
}

#[test]
fn the_browser_and_api_shared_legacy_fixture_is_normalized_by_the_actual_rust_reader(){
    let bytes=include_bytes!("../../../../tests/fixtures/docs/legacy-section-snapshot.json");
    let output=normalize_document_snapshot_bytes(bytes).unwrap();assert_eq!(output.migrated_sections,1);
    assert_eq!(output.snapshot["sectionSetup"]["columnProperties"],json!([{"width":100.0,"paddingEnd":20.0},{"width":240.0,"paddingEnd":0.0}]));
    let before:Value=serde_json::from_slice(bytes).unwrap();assert_eq!(output.snapshot["blocks"],before["blocks"]);
}
