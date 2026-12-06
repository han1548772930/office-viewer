//! Deferred catalog/native identity contracts. No tests run in this phase.
#[path = "sheet_table_totals_source_roundtrip_tests.rs"]
mod totals_sources;
use super::{model, encode, part, parsed, rewrite_part};
use office_io_common::conditional_format_xml::{self as xml, Element};
use serde_json::{Value, json};

fn fixture() -> Value {
    let mut value = model("table-custom-10");
    value["rangeThemes"] = json!({
        "table-custom-10":{"name":"table-custom-10","headerRowStyle":{"fill":"#112233","font":{"color":"#FFFFFF"}},"firstRowStyle":{"fill":"#ABCDEF"}},
        "table-custom-2":{"name":"table-custom-2","headerRowStyle":{"fill":"#445566"},"metadata":{"author":"unused <&> 主题"}}
    });
    value["rangeThemeOrder"] = json!(["table-custom-10","table-custom-2"]);
    value
}
fn data(value: &Value) -> &Value { &value["payload"]["data"] }
fn style_info(bytes: &[u8], number: usize) -> Element { part(bytes, &format!("xl/tables/table{number}.xml")).child("tableStyleInfo").unwrap().clone() }
fn source(color: &str) -> Value {
    json!({"styleXml":format!("<tableStyle xmlns=\"{}\" name=\"NativeUnused\"><tableStyleElement type=\"wholeTable\" dxfId=\"0\"/></tableStyle>",xml::MAIN_NAMESPACE),
        "differentialFormatsXml":[format!("<dxf xmlns=\"{}\"><font><color rgb=\"{color}\"/></font></dxf>",xml::MAIN_NAMESPACE)]})
}

#[test]
fn unused_catalog_themes_are_real_native_styles_and_reopen_without_any_table_instances() {
    let mut value = fixture(); value["tables"] = json!([]);
    let bytes = encode(&value); let styles = part(&bytes, "xl/styles.xml");
    assert_eq!(styles.child("tableStyles").unwrap().attrs["count"], "2");
    assert!(styles.child("tableStyles").unwrap().children.iter().any(|style| style.attrs["name"] == "table-custom-2"));
    let reopened = parsed(&bytes); assert_eq!(data(&reopened)["rangeThemes"], value["rangeThemes"]);
    assert_eq!(data(&reopened)["rangeThemeOrder"], value["rangeThemeOrder"]); assert_eq!(data(&reopened)["tables"], json!([]));
    assert!(data(&reopened).get("nativeTableThemes").is_none());
}

#[test]
fn two_tables_share_the_current_native_catalog_style_and_reopen_as_live_catalog_consumers() {
    let mut value = fixture(); let mut peer = value["tables"][0].clone();
    peer["id"] = json!("peer"); peer["name"] = json!("Peer"); peer["range"] = json!({"startRow":6,"endRow":8,"startCol":0,"endCol":1});
    value["tables"].as_array_mut().unwrap().push(peer);
    let bytes = encode(&value); assert_eq!(style_info(&bytes, 1).attrs["name"], style_info(&bytes, 2).attrs["name"]);
    assert_eq!(part(&bytes, "xl/styles.xml").child("tableStyles").unwrap().attrs["count"], "2");
    let reopened = parsed(&bytes);
    for table in data(&reopened)["tables"].as_array().unwrap() { assert_eq!(table["styleName"], "table-custom-10"); assert!(table.get("styleDefinition").is_none()); assert!(table.get("nativeStyleSource").is_none()); }
    assert_eq!(data(&reopened)["rangeThemes"], value["rangeThemes"]);
}

#[test]
fn an_independent_equal_inline_definition_is_not_guessed_to_be_a_catalog_binding() {
    let mut value = fixture(); value["tables"][0]["styleDefinition"] = value["rangeThemes"]["table-custom-10"].clone();
    let bytes = encode(&value); assert_ne!(style_info(&bytes, 1).attrs["name"], "table-custom-10");
    assert_eq!(part(&bytes, "xl/styles.xml").child("tableStyles").unwrap().attrs["count"], "3");
    let reopened = parsed(&bytes); assert_eq!(data(&reopened)["tables"][0]["styleDefinition"], value["tables"][0]["styleDefinition"]);
    assert_eq!(data(&reopened)["rangeThemes"], value["rangeThemes"]);
    assert!(data(&reopened).get("nativeTableThemes").is_none());
}

#[test]
fn the_frontend_derived_binding_is_checked_against_the_actual_authored_catalog() {
    let mut value = fixture(); value["tables"][0]["styleDefinition"] = value["rangeThemes"]["table-custom-10"].clone();
    value["tables"][0]["styleCatalogName"] = json!("table-custom-10");
    let bytes = encode(&value); assert_eq!(style_info(&bytes, 1).attrs["name"], "table-custom-10");
    assert!(data(&parsed(&bytes))["tables"][0].get("styleDefinition").is_none());
    value["tables"][0]["styleDefinition"]["headerRowStyle"]["fill"] = json!("#FFFFFF");
    assert!(office_writer::export_xlsx_bytes(&value.to_string()).is_err());
}

#[test]
fn native_edits_retire_only_the_stale_catalog_definition_and_preserve_the_current_style_source() {
    let bytes = encode(&fixture());
    let edited = rewrite_part(&bytes, "xl/styles.xml", |xml| xml.replace("FF112233", "FF654321"));
    let reopened = parsed(&edited); let current = data(&reopened);
    assert!(current["rangeThemes"].get("table-custom-10").is_none());
    assert!(current["rangeThemes"].get("table-custom-2").is_some());
    assert_eq!(current["rangeThemeOrder"], json!(["table-custom-2"]));
    assert!(current["nativeTableThemes"]["table-custom-10"]["differentialFormatsXml"].to_string().contains("FF654321"));
    assert!(current["tables"][0]["nativeStyleSource"].is_object());
    let mut again = fixture(); again["rangeThemes"] = current["rangeThemes"].clone(); again["rangeThemeOrder"] = current["rangeThemeOrder"].clone();
    again["nativeTableThemes"] = current["nativeTableThemes"].clone(); again["tables"][0] = current["tables"][0].clone(); again["tables"][0]["sheetId"] = json!("data");
    let output = encode(&again); assert!(part(&output, "xl/styles.xml").render().contains("FF654321"));
    assert!(data(&parsed(&output))["rangeThemes"].get("table-custom-10").is_none());
}

#[test]
fn an_externally_deleted_unused_style_is_not_resurrected_from_the_old_catalog_snapshot() {
    let bytes = rewrite_part(&encode(&fixture()), "xl/styles.xml", |source| {
        let mut root = xml::parse(&source).unwrap(); let styles = root.children.iter_mut().find(|node| node.name == "tableStyles").unwrap();
        styles.children.retain(|style| style.attrs.get("name").is_none_or(|name| name != "table-custom-2"));
        styles.set_attr("count", styles.children.len().to_string()); root.render()
    });
    let reopened = parsed(&bytes); assert!(data(&reopened)["rangeThemes"].get("table-custom-2").is_none());
    assert!(data(&reopened)["rangeThemes"].get("table-custom-10").is_some());
}

#[test]
fn external_table_flags_keep_current_native_semantics_when_the_catalog_definition_is_still_valid() {
    let mut value = fixture(); value["tables"][0]["showRowStripes"] = json!(true);
    let bytes = rewrite_part(&encode(&value), "xl/tables/table1.xml", |source| source.replace("showRowStripes=\"1\"", "showRowStripes=\"0\""));
    let reopened = parsed(&bytes); let table = &data(&reopened)["tables"][0];
    assert_eq!(table["showRowStripes"], false); assert_eq!(table["styleName"], "table-custom-10"); assert!(table.get("styleDefinition").is_none());
    assert!(table["nativeStyleSource"].is_object());
    assert_eq!(data(&reopened)["rangeThemes"], value["rangeThemes"]);
}

#[test]
fn unused_external_native_styles_keep_their_theme_and_palette_dependencies_through_reexport() {
    let mut value = fixture(); value["tables"] = json!([]); value["rangeThemes"] = json!({}); value["rangeThemeOrder"] = json!([]);
    let theme = include_str!("../../../tests/fixtures/sparklines/theme.xml"); let mut native = source("FF123456");
    native["differentialFormatsXml"] = json!([format!("<dxf xmlns=\"{}\"><font><color theme=\"4\"/></font><fill><patternFill patternType=\"solid\"><fgColor indexed=\"0\"/></patternFill></fill></dxf>",xml::MAIN_NAMESPACE)]);
    native["themeXml"] = json!(theme); native["indexedColors"] = json!(["FF445566"]);
    value["nativeTableThemes"] = json!({"NativeUnused":native}); let bytes = encode(&value); let reopened = parsed(&bytes);
    assert!(data(&reopened)["nativeTableThemes"]["NativeUnused"]["themeXml"].as_str().unwrap().contains("themeElements"));
    assert_eq!(data(&reopened)["nativeTableThemes"]["NativeUnused"]["indexedColors"], json!(["FF445566"]));
    let mut again = value; again["nativeTableThemes"] = data(&reopened)["nativeTableThemes"].clone();
    let output = encode(&again); assert!(part(&output, "xl/styles.xml").render().contains("indexed=\"0\""));
    assert!(part(&output, "xl/theme/theme1.xml").render().contains("themeElements"));
}

#[test]
fn same_named_catalog_and_independent_native_style_receive_distinct_native_identities() {
    let mut value = fixture(); value["nativeTableThemes"] = json!({"table-custom-10":source("FF998877")});
    let bytes = encode(&value); let selected = style_info(&bytes, 1).attrs["name"].clone(); assert_ne!(selected, "table-custom-10");
    let reopened = parsed(&bytes); assert_eq!(data(&reopened)["tables"][0]["styleName"], "table-custom-10");
    assert!(data(&reopened)["tables"][0].get("styleDefinition").is_none());
    assert!(data(&reopened)["nativeTableThemes"]["table-custom-10"]["differentialFormatsXml"].to_string().contains("FF998877"));
    assert_eq!(data(&reopened)["rangeThemes"], value["rangeThemes"]);
}

#[test]
fn unrelated_differentials_and_strict_namespace_conversion_do_not_stale_current_catalog_proofs() {
    let bytes = rewrite_part(&encode(&fixture()), "xl/styles.xml", |source| {
        let mut root = xml::parse(&source).unwrap(); let dxfs = root.children.iter_mut().find(|node| node.name == "dxfs").unwrap();
        dxfs.push(Element::new(xml::MAIN_NAMESPACE, "dxf")); dxfs.set_attr("count", dxfs.children.len().to_string());
        root.render().replace(xml::MAIN_NAMESPACE, xml::STRICT_MAIN_NAMESPACE)
    });
    let reopened = parsed(&bytes); assert_eq!(data(&reopened)["rangeThemes"], fixture()["rangeThemes"]);
    assert_eq!(data(&reopened)["tables"][0]["styleName"], "table-custom-10");
    assert!(data(&reopened)["tables"][0].get("styleDefinition").is_none());
}

#[test]
fn bad_catalog_order_and_mismatched_names_are_rejected_before_a_package_is_returned() {
    for order in [json!(["table-custom-10"]), json!(["table-custom-10","table-custom-10"]), json!(["table-custom-10","Missing"])] {
        let mut value = fixture(); value["rangeThemeOrder"] = order; assert!(office_writer::export_xlsx_bytes(&value.to_string()).is_err());
    }
    let mut value = fixture(); value["rangeThemes"]["table-custom-2"]["name"] = json!("Different");
    assert!(office_writer::export_xlsx_bytes(&value.to_string()).is_err());
}

#[test]
fn incomplete_unused_native_styles_do_not_discard_valid_table_metadata_or_restore_stale_catalogs() {
    let bytes = rewrite_part(&encode(&fixture()), "xl/styles.xml", |source| {
        let mut root = xml::parse(&source).unwrap();
        let styles = root.children.iter_mut().find(|node| node.name == "tableStyles").unwrap();
        let mut invalid = Element::new(xml::MAIN_NAMESPACE, "tableStyle"); invalid.set_attr("name", "IncompleteUnused");
        let mut part = Element::new(xml::MAIN_NAMESPACE, "tableStyleElement"); part.set_attr("type", "wholeTable"); part.set_attr("dxfId", "999999");
        invalid.push(part); styles.push(invalid); styles.set_attr("count", styles.children.len().to_string()); root.render()
    });
    let reopened = parsed(&bytes); let current = data(&reopened);
    assert_eq!(current["tables"].as_array().unwrap().len(), 1);
    assert_eq!(current["rangeThemes"], fixture()["rangeThemes"]);
    let retained = &current["nativeTableThemes"]["IncompleteUnused"];
    assert!(retained["styleXml"].as_str().unwrap().contains("999999"));
    assert!(!retained["differentialFormatsXml"].as_array().unwrap().is_empty());
    assert!(reopened.to_string().contains("TABLE_THEME_SOURCE_RETAINED"));
    let mut again = fixture(); again["nativeTableThemes"] = current["nativeTableThemes"].clone();
    assert!(office_writer::export_xlsx_bytes(&again.to_string()).is_err());
}

#[test]
fn unknown_catalog_versions_keep_current_native_styles_and_table_identities_without_guessing_author_definitions() {
    let bytes = rewrite_part(&encode(&fixture()), "xl/styles.xml", |source| {
        let mut root = xml::parse(&source).unwrap();
        let extension = root.children.iter_mut().find(|node| node.name == "extLst").unwrap();
        let catalog = extension.children.iter_mut().flat_map(|node| node.children.iter_mut()).find(|node| node.name == "catalog").unwrap();
        catalog.set_attr("version", "99"); root.render()
    });
    let reopened = parsed(&bytes); let current = data(&reopened);
    assert_eq!(current["tables"].as_array().unwrap().len(), 1);
    assert!(current.get("rangeThemes").is_none());
    assert!(current["nativeTableThemes"]["table-custom-2"].is_object());
    assert!(reopened.to_string().contains("TABLE_THEME_CATALOG_INVALID"));
}

#[test]
fn different_table_emphasis_uses_real_native_variants_and_restores_one_shared_author_catalog() {
    let mut value = fixture(); value["rangeThemes"]["table-custom-10"]["headerColumnStyle"] = json!({"fill":"#778899","border":{"left":{"style":"thin","color":"#112233"}}});
    value["tables"][0]["showFirstColumn"] = json!(true);
    let mut peer = value["tables"][0].clone(); peer["id"] = json!("Peer"); peer["name"] = json!("Peer");
    peer["range"] = json!({"startRow":6,"endRow":9,"startCol":0,"endCol":1}); peer["showFirstColumn"] = json!(false);
    value["tables"].as_array_mut().unwrap().push(peer);
    let bytes = encode(&value); let first = style_info(&bytes, 1); let second = style_info(&bytes, 2);
    assert_ne!(first.attrs["name"], second.attrs["name"]);
    let styles = part(&bytes, "xl/styles.xml");
    let edge = |name: &str| {
        let style = styles.child("tableStyles").unwrap().children.iter().find(|node| node.attrs["name"] == name).unwrap();
        let part = style.children.iter().find(|node| node.attrs["type"] == "firstColumn").unwrap();
        styles.child("dxfs").unwrap().children[part.attrs["dxfId"].parse::<usize>().unwrap()].clone()
    };
    let enabled = edge(&first.attrs["name"]); assert_eq!(enabled.child("font").unwrap().child("b").unwrap().attrs["val"], "1");
    let disabled = edge(&second.attrs["name"]); assert!(disabled.child("font").is_none()); assert!(disabled.child("fill").is_none()); assert!(disabled.child("border").is_some());
    let reopened = parsed(&bytes); assert_eq!(data(&reopened)["rangeThemes"], value["rangeThemes"]);
    assert_eq!(data(&reopened)["tables"][0]["showFirstColumn"], true); assert_eq!(data(&reopened)["tables"][1]["showFirstColumn"], false);
    for table in data(&reopened)["tables"].as_array().unwrap() { assert_eq!(table["styleName"], "table-custom-10"); assert!(table.get("styleDefinition").is_none()); assert!(table.get("nativeStyleSource").is_none()); }
    assert!(data(&reopened).get("nativeTableThemes").is_none());
}

#[test]
fn an_external_variant_edit_unbinds_only_that_table_while_the_shared_master_remains_valid() {
    let mut value = fixture(); value["tables"][0]["showFirstColumn"] = json!(true);
    let bytes = encode(&value); let name = style_info(&bytes, 1).attrs["name"].clone();
    let edited = rewrite_part(&bytes, "xl/styles.xml", |source| {
        let mut root = xml::parse(&source).unwrap();
        let style = root.children.iter_mut().find(|node| node.name == "tableStyles").unwrap().children.iter_mut().find(|node| node.attrs["name"] == name).unwrap();
        style.set_attr("vendorChange", "1"); root.render()
    });
    let reopened = parsed(&edited); let current = data(&reopened);
    assert_eq!(current["rangeThemes"], value["rangeThemes"]);
    assert_eq!(current["tables"][0]["styleName"], name);
    assert!(current["tables"][0]["nativeStyleSource"].is_object()); assert!(current["tables"][0].get("styleDefinition").is_none());
}

#[test]
fn table_metadata_roundtrips_as_current_table_owned_json_separate_from_column_metadata() {
    let mut value = fixture(); value["tables"][0]["meta"] = json!({"title":"A <&> 😀","noncharacters":"\u{fffe}\u{ffff}","literal":"\\ufffe","zero":0,"flag":false,"nested":[{"id":"table","value":null}]});
    value["tables"][0]["columns"][0]["publicSource"] = json!({"dataType":"string","meta":{"id":"column"},"style":{}});
    let bytes = encode(&value); let reopened = parsed(&bytes); let table = &data(&reopened)["tables"][0];
    assert_eq!(table["meta"], value["tables"][0]["meta"]); assert_eq!(table["columns"][0]["publicSource"]["meta"]["id"], "column");
    let mut again = fixture(); again["tables"][0]["meta"] = table["meta"].clone();
    assert_eq!(data(&parsed(&encode(&again)))["tables"][0]["meta"], value["tables"][0]["meta"]);
    let renamed = rewrite_part(&bytes, "xl/tables/table1.xml", |source| source.replace("displayName=\"Orders\"", "displayName=\"Renamed\""));
    assert_eq!(data(&parsed(&renamed))["tables"][0]["meta"], value["tables"][0]["meta"]);
}

#[test]
fn oversized_table_metadata_is_refused_before_returning_a_binary_package() {
    let mut value = fixture(); value["tables"][0]["meta"] = json!({"text":"x".repeat(1024 * 1024)});
    assert!(office_writer::export_xlsx_bytes(&value.to_string()).is_err());
    for invalid in [Value::Null, json!([]), json!("metadata"), json!(false)] {
        value["tables"][0]["meta"] = invalid; assert!(office_writer::export_xlsx_bytes(&value.to_string()).is_err());
    }
}

#[test]
fn a_workbook_without_the_optional_styles_part_has_no_catalog_instead_of_a_false_missing_styles_error() {
    let mut value = fixture(); value["tables"] = json!([]); value["rangeThemes"] = json!({}); value["rangeThemeOrder"] = json!([]);
    let bytes = rewrite_part(&encode(&value), "xl/_rels/workbook.xml.rels", |source| {
        let mut root = xml::parse(&source).unwrap();
        root.replace_children(|node| node.attrs.get("Type").is_some_and(|kind| kind.ends_with("/styles")), Vec::new()); root.render()
    });
    let sidecar = crate::table_sidecar::TableSidecar::read(&bytes);
    assert!(sidecar.failure.is_none()); assert!(sidecar.range_themes.is_empty()); assert!(sidecar.native_table_themes.is_empty());
}

#[test]
fn unreadable_present_styles_are_not_silently_dropped_from_a_workbook_with_unused_catalog_resources() {
    let mut value = fixture(); value["tables"] = json!([]);
    let bytes = rewrite_part(&encode(&value), "xl/styles.xml", |source| source.replace(xml::MAIN_NAMESPACE, "urn:unknown-spreadsheet"));
    let sidecar = crate::table_sidecar::TableSidecar::read(&bytes);
    assert!(sidecar.failure.as_deref().is_some_and(|error| error.contains("TABLE_THEME_INVALID")));
}
