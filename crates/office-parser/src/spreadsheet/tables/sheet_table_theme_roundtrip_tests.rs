//! Deferred real ZIP contracts; independent Office UI behavior is not asserted.
#[path = "sheet_table_theme_catalog_roundtrip_tests.rs"]
mod catalog;
use super::{parsed, rewrite_part};
use office_io_common::conditional_format_xml::{self as xml, Element};
use serde_json::{Value, json};
use std::io::{Cursor, Read};

fn model(theme: &str) -> Value {
    json!({"kind":"workbook","sheets":[{"id":"data","name":"Data","cells":{
        "0:0":{"row":0,"col":0,"value":"Item"},"0:1":{"row":0,"col":1,"value":"Amount"},
        "1:0":{"row":1,"col":0,"value":"East"},"1:1":{"row":1,"col":1,"value":10}
    }}],"tables":[{"id":"orders","name":"Orders","sheetId":"data","range":{"startRow":0,"startCol":0,"endRow":3,"endCol":1},
        "columns":[{"id":"item","name":"Item"},{"id":"amount","name":"Amount"}],"showHeaderRow":true,"showTotalsRow":false,"styleName":theme}]})
}
fn encode(value: &Value) -> Vec<u8> {
    office_writer::export_xlsx_bytes(&value.to_string())
        .unwrap()
        .0
}
fn part(bytes: &[u8], name: &str) -> Element {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut source = String::new();
    archive
        .by_name(name)
        .unwrap()
        .read_to_string(&mut source)
        .unwrap();
    xml::parse(&source).unwrap()
}
fn table(value: &Value) -> &Value {
    &value["payload"]["data"]["tables"][0]
}

#[test]
fn native_excel_table_date_format_survives_import_and_reexport() {
    let bytes =
        include_bytes!("../../../../../tests/fixtures/exchange/native-excel-slicer-timeline.xlsx");
    let original = parsed(bytes);
    let source = &table(&original)["officeSource"];
    assert!(
        source["differentialFormatsXml"]["0"]
            .as_str()
            .unwrap()
            .contains("numFmt"),
        "the native date column retains its style dependency"
    );
    let mut value = model("TableStyleMedium2");
    value["tables"][0] = table(&original).clone();
    value["tables"][0]["sheetId"] = json!("data");
    let output = encode(&value);
    let native = part(&output, "xl/tables/table1.xml");
    let date_column = native
        .descendants("tableColumn")
        .into_iter()
        .find(|column| column.attrs.get("name").is_some_and(|name| name == "Date"))
        .unwrap();
    let id = date_column.attrs["dataDxfId"].parse::<usize>().unwrap();
    let styles = part(&output, "xl/styles.xml");
    assert!(
        styles.child("dxfs").unwrap().children[id]
            .child("numFmt")
            .is_some(),
        "every written native format reference must resolve"
    );
    assert!(
        table(&parsed(&output))["officeSource"]["differentialFormatsXml"].is_object(),
        "reimport must retain the remapped dependency"
    );
}

#[test]
fn six_shared_palettes_emit_real_native_styles_differentials_sparse_last_row_and_author_definitions()
 {
    let colors: Vec<Value> = serde_json::from_str(include_str!("../../../../../packages/office-studio/src/features/sheet-tables/sheet-table-theme-colors.json")).unwrap();
    for color in colors {
        let name = color["name"].as_str().unwrap();
        let bytes = encode(&model(name));
        let styles = part(&bytes, "xl/styles.xml");
        let definitions = styles.child("tableStyles").unwrap();
        assert_eq!(definitions.attrs["count"], "1");
        let style = &definitions.children[0];
        assert!(style.children.iter().any(|part| {
            part.attrs
                .get("type")
                .is_some_and(|value| value == "headerRow")
        }));
        let header = style
            .children
            .iter()
            .find(|part| {
                part.attrs
                    .get("type")
                    .is_some_and(|value| value == "headerRow")
            })
            .unwrap();
        let dxf = &styles.child("dxfs").unwrap().children
            [header.attrs["dxfId"].parse::<usize>().unwrap()];
        assert_eq!(
            dxf.child("fill")
                .unwrap()
                .child("patternFill")
                .unwrap()
                .child("fgColor")
                .unwrap()
                .attrs["rgb"],
            format!(
                "FF{}",
                color["header"].as_str().unwrap().trim_start_matches('#')
            )
        );
        assert_eq!(
            dxf.child("border")
                .unwrap()
                .child("top")
                .unwrap()
                .child("color")
                .unwrap()
                .attrs["rgb"],
            "FF5F6574"
        );
        assert!(
            part(&bytes, "xl/worksheets/sheet1.xml")
                .render()
                .contains("r=\"A4\"")
        );
        let reopened = parsed(&bytes);
        assert_eq!(table(&reopened)["styleName"], name);
        assert_eq!(
            table(&reopened)["styleDefinition"]["headerRowStyle"]["fill"],
            color["header"]
        );
        assert!(table(&reopened).get("nativeStyleSource").is_none());
    }
}

#[test]
fn an_external_native_color_edit_invalidates_only_the_old_theme_and_retains_current_custom_resources_for_reexport()
 {
    let bytes = encode(&model("table-default-0"));
    let edited = rewrite_part(&bytes, "xl/styles.xml", |source| {
        source.replace("FF6280F9", "FF123456")
    });
    let current = parsed(&edited);
    let actual = table(&current);
    assert!(actual.get("styleDefinition").is_none());
    assert!(actual["nativeStyleSource"]["styleXml"].is_string());
    let mut value = model("ignored");
    value["tables"][0]["styleName"] = actual["styleName"].clone();
    value["tables"][0]["nativeStyleSource"] = actual["nativeStyleSource"].clone();
    let output = part(&encode(&value), "xl/styles.xml").render();
    assert!(output.contains("FF123456"));
    assert!(!output.contains("FF6280F9"));
}

#[test]
fn external_table_style_toggles_do_not_restore_stale_authored_flags() {
    let bytes = encode(&model("table-default-1"));
    let edited = rewrite_part(&bytes, "xl/tables/table1.xml", |source| {
        source.replace("showRowStripes=\"1\"", "showRowStripes=\"0\"")
    });
    let current = parsed(&edited);
    assert_eq!(table(&current)["showRowStripes"], false);
    assert!(table(&current).get("styleDefinition").is_none());
}

#[test]
fn public_column_json_is_retained_by_native_identity_separately_from_cell_types() {
    let mut value = model("table-default-2");
    value["tables"][0]["columns"][1]["publicSource"] = json!({"dataType":"list","meta":{"items":["East","😀"]},"style":{"vendor":{"visible":false}}});
    let current = parsed(&encode(&value));
    assert_eq!(
        table(&current)["columns"][1]["publicSource"],
        value["tables"][0]["columns"][1]["publicSource"]
    );
    assert_eq!(
        current["payload"]["data"]["sheets"][0]["cells"]
            .as_array()
            .unwrap()
            .iter()
            .find(|cell| cell["row"] == 1 && cell["col"] == 1)
            .unwrap()["value"]
            .as_f64(),
        Some(10.0)
    );
    value["tables"][0]["columns"][1]["publicSource"]["dataType"] = json!("invalid");
    assert!(office_writer::export_xlsx_bytes(&value.to_string()).is_err());
}

#[test]
fn explicit_custom_catalog_themes_emit_native_font_alignment_and_number_format_without_rewriting_the_caller()
 {
    let mut value = model("Custom");
    value["rangeThemes"] = json!({"Custom":{"name":"Custom","wholeStyle":{"font":{"family":"Arial","bold":true},"numberFormat":"0.000","horizontal":"right"},"headerRowStyle":{"fill":"rgb(1, 2, 3)"}}});
    let before = value.clone();
    let bytes = encode(&value);
    assert_eq!(value, before);
    let styles = part(&bytes, "xl/styles.xml").render();
    assert!(styles.contains("FF010203"));
    assert!(styles.contains("formatCode=\"0.000\""));
    assert!(styles.contains("horizontal=\"right\""));
    assert!(styles.contains("val=\"Arial\""));
    assert_eq!(table(&parsed(&bytes))["styleName"], "Custom");
}

#[test]
fn missing_custom_definitions_or_required_native_theme_dependencies_fail_instead_of_substituting_a_builtin()
 {
    assert!(office_writer::export_xlsx_bytes(&model("Missing").to_string()).is_err());
    let mut value = model("Source");
    value["tables"][0]["nativeStyleSource"] = json!({"styleXml":format!("<tableStyle xmlns=\"{}\" name=\"Source\"><tableStyleElement type=\"wholeTable\" dxfId=\"0\"/></tableStyle>",xml::MAIN_NAMESPACE),
        "differentialFormatsXml":[format!("<dxf xmlns=\"{}\"><font><color theme=\"1\"/></font></dxf>",xml::MAIN_NAMESPACE)]});
    assert!(office_writer::export_xlsx_bytes(&value.to_string()).is_err());
}

fn native_model(dxf: &str, theme: Option<&str>, palette: Option<Vec<&str>>) -> Value {
    let mut value = model("Source");
    value["tables"][0]["nativeStyleSource"] = json!({"styleXml":format!("<tableStyle xmlns=\"{}\" name=\"Source\"><tableStyleElement type=\"wholeTable\" dxfId=\"0\"/></tableStyle>",xml::MAIN_NAMESPACE),
        "differentialFormatsXml":[format!("<dxf xmlns=\"{}\">{dxf}</dxf>",xml::MAIN_NAMESPACE)]});
    if let Some(theme) = theme {
        value["tables"][0]["nativeStyleSource"]["themeXml"] = json!(theme);
    }
    if let Some(palette) = palette {
        value["tables"][0]["nativeStyleSource"]["indexedColors"] = json!(palette);
    }
    value
}

#[test]
fn retained_native_theme_resources_write_real_opc_parts_and_reopen_without_flattening_theme_links()
{
    for namespace in [
        "http://schemas.openxmlformats.org/drawingml/2006/main",
        "http://purl.oclc.org/ooxml/drawingml/main",
    ] {
        let theme = format!(
            "<a:theme xmlns:a=\"{namespace}\"><a:themeElements><a:clrScheme><a:accent1><a:srgbClr val=\"336699\"/></a:accent1></a:clrScheme><a:fontScheme><a:majorFont/><a:minorFont/></a:fontScheme></a:themeElements></a:theme>"
        );
        let value = native_model(
            "<font><color theme=\"4\" tint=\"0.25\"/><scheme val=\"major\"/></font>",
            Some(&theme),
            None,
        );
        let bytes = encode(&value);
        let styles = part(&bytes, "xl/styles.xml").render();
        assert!(styles.contains("theme=\"4\""));
        assert!(styles.contains("scheme"));
        assert_eq!(part(&bytes, "xl/theme/theme1.xml").namespace, namespace);
        let reopened = parsed(&bytes);
        let source = &table(&reopened)["nativeStyleSource"];
        assert!(source["themeXml"].as_str().unwrap().contains("336699"));
        let mut again = value;
        again["tables"][0]["nativeStyleSource"] = source.clone();
        assert!(
            part(&encode(&again), "xl/styles.xml")
                .render()
                .contains("theme=\"4\"")
        );
    }
}

#[test]
fn retained_indexed_table_colors_write_the_actual_palette_and_keep_indices_through_reopen() {
    let value = native_model(
        "<fill><patternFill patternType=\"solid\"><fgColor indexed=\"0\" tint=\"0.25\"/></patternFill></fill>",
        None,
        Some(vec!["123abc"]),
    );
    let bytes = encode(&value);
    let styles = part(&bytes, "xl/styles.xml");
    assert_eq!(
        styles
            .child("colors")
            .unwrap()
            .child("indexedColors")
            .unwrap()
            .children[0]
            .attrs["rgb"],
        "FF123ABC"
    );
    assert!(
        styles
            .child("dxfs")
            .unwrap()
            .render()
            .contains("indexed=\"0\"")
    );
    let reopened = parsed(&bytes);
    assert_eq!(
        table(&reopened)["nativeStyleSource"]["indexedColors"],
        json!(["FF123ABC"])
    );
    assert!(
        table(&reopened)["nativeStyleSource"]["differentialFormatsXml"][0]
            .as_str()
            .unwrap()
            .contains("indexed=\"0\"")
    );
}

#[test]
fn incompatible_native_table_themes_and_palettes_fail_without_silently_changing_source_colors() {
    let theme = "<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:themeElements><a:clrScheme><a:accent1><a:srgbClr val=\"336699\"/></a:accent1></a:clrScheme></a:themeElements></a:theme>";
    for themed in [true, false] {
        let mut value = if themed {
            native_model("<font><color theme=\"4\"/></font>", Some(theme), None)
        } else {
            native_model(
                "<font><color indexed=\"0\"/></font>",
                None,
                Some(vec!["FF123ABC"]),
            )
        };
        let mut peer = value["tables"][0].clone();
        peer["id"] = json!("peer");
        peer["name"] = json!("Peer");
        peer["styleName"] = json!("Other");
        peer["range"] = json!({"startRow":6,"endRow":8,"startCol":0,"endCol":1});
        if themed {
            peer["nativeStyleSource"]["themeXml"] = json!(theme.replace("336699", "654321"));
        } else {
            peer["nativeStyleSource"]["indexedColors"] = json!(["FF654321"]);
        }
        value["tables"].as_array_mut().unwrap().push(peer);
        let error = office_writer::export_xlsx_bytes(&value.to_string()).unwrap_err();
        assert!(error.to_string().contains(if themed {
            "TABLE_THEME_CONFLICT"
        } else {
            "TABLE_PALETTE_CONFLICT"
        }));
    }
}

#[test]
fn last_row_projection_reopens_original_direct_styles_instead_of_freezing_the_old_theme_as_authored_fill()
 {
    let mut value = model("table-default-0");
    value["sheets"][0]["cells"]["3:0"] =
        json!({"row":3,"col":0,"value":"last","style":{"fill":null},"authoredStyle":{}});
    value["sheets"][0]["cells"]["3:1"] = json!({"row":3,"col":1,"value":42,"style":{"fill":"#123456"},"authoredStyle":{"fill":"#123456"}});
    let bytes = encode(&value);
    let current = parsed(&bytes);
    let cells = current["payload"]["data"]["sheets"][0]["cells"]
        .as_array()
        .unwrap();
    let first = cells
        .iter()
        .find(|cell| cell["row"] == 3 && cell["col"] == 0)
        .unwrap();
    let second = cells
        .iter()
        .find(|cell| cell["row"] == 3 && cell["col"] == 1)
        .unwrap();
    assert_eq!(first["authoredStyle"], json!({}));
    assert_eq!(second["authoredStyle"], json!({"fill":"#123456"}));
    let header = cells
        .iter()
        .find(|cell| cell["row"] == 0 && cell["col"] == 0)
        .unwrap();
    assert_eq!(header["directStyleProperties"], json!([]));
}

#[test]
fn sparse_last_row_uses_the_real_workbook_default_font_instead_of_an_independent_default() {
    let mut value = model("table-default-0");
    value["defaultStyle"] = json!({"font":{"family":"Arial","size":20}});
    value["sheets"][0]["cells"]["3:1"] = json!({"row":3,"col":1,"value":42});
    let bytes = encode(&value);
    let current = parsed(&bytes);
    let cells = current["payload"]["data"]["sheets"][0]["cells"]
        .as_array()
        .unwrap();
    for col in 0..=1 {
        let cell = cells
            .iter()
            .find(|cell| cell["row"] == 3 && cell["col"] == col)
            .unwrap_or_else(|| {
                panic!(
                    "missing last row col {col}: {:?}; {}",
                    cells
                        .iter()
                        .map(|cell| (&cell["row"], &cell["col"]))
                        .collect::<Vec<_>>(),
                    part(&bytes, "xl/worksheets/sheet1.xml").render()
                )
            });
        assert_eq!(cell["style"]["font"]["name"], "Arial");
        assert_eq!(cell["style"]["font"]["sizePt"], 20);
        assert_eq!(cell["authoredStyle"], json!({}));
    }
    assert_eq!(current["payload"]["data"]["defaultFont"]["family"], "Arial");
}
