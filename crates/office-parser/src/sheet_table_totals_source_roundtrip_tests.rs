//! Deferred real ZIP contracts for current hidden footer author content.
use super::{fixture, data, encode, parsed, rewrite_part, part};
use serde_json::{Value, json};

fn model() -> Value {
    let mut value = fixture(); let formula = "=SUM(Orders[Amount])";
    value["tables"][0]["columns"][1]["totalsRowFormula"] = json!(formula);
    value["tables"][0]["columns"][1]["totalsRowFunction"] = json!("custom");
    value["tables"][0]["columns"][1]["totalsRowFormulaIsArray"] = json!(true);
    value["tables"][0]["totalsRowSource"] = json!({"version":1,"columns":{"amount":{
        "cell":{"id":"4:1","row":4,"col":1,"value":10,"formula":formula,"display":"10",
            "style":{"font":{"family":"Arial","size":12,"bold":false,"italic":true,"underline":false,"strike":false,"color":"#112233"},"fill":null,"horizontal":"general","vertical":"middle","wrap":false,"numberFormat":"General"},
            "authoredStyle":{"font":{"italic":true}},"authoredStyleReference":"HiddenNamed",
            "metadata":{"nativeFormula":{"type":"array","formula":formula,"attributes":{"aca":"1"}},"author":{"text":"A <&> 😀"}}},
        "columnFormula":formula,"formulaIsArray":true,"styles":{"HiddenNamed":{"fill":"#445566"}}
    }}});
    value
}
fn saved<'a>(reopened: &'a Value) -> &'a Value {
    let table = &data(reopened)["tables"][0]; let id = table["columns"][1]["id"].as_str().unwrap(); &table["totalsRowSource"]["columns"][id]
}

#[test]
fn hidden_author_content_uses_current_native_column_identity_without_inserting_a_worksheet_footer_cell() {
    let value = model(); let bytes = encode(&value); let reopened = parsed(&bytes);
    assert_eq!(saved(&reopened), &value["tables"][0]["totalsRowSource"]["columns"]["amount"]);
    assert!(!part(&bytes, "xl/worksheets/sheet1.xml").render().contains("r=\"B5\""));
    assert_eq!(part(&bytes, "xl/tables/table1.xml").attrs["totalsRowCount"], "0");
    assert_eq!(saved(&reopened)["cell"]["metadata"]["nativeFormula"]["attributes"]["aca"], "1");
}

#[test]
fn hidden_typed_rich_media_and_named_style_content_is_opaque_author_data_and_survives_another_binary_save() {
    let mut value = model(); let cell = &mut value["tables"][0]["totalsRowSource"]["columns"]["amount"]["cell"];
    cell["value"] = json!(false); cell["formula"] = Value::Null; cell["richText"] = json!([{"text":"rich 😀","bold":true}]);
    cell["image"] = json!({"id":"inline","data":"data:image/png;base64,iVBORw0KGgo=","alt":"typed"});
    cell["metadata"] = json!({"author":{"binarySafe":"\u{fffe}\\ufffe"}});
    value["tables"][0]["columns"][1]["totalsRowFormula"] = Value::Null;
    value["tables"][0]["columns"][1]["totalsRowFunction"] = json!("none"); value["tables"][0]["columns"][1]["totalsRowFormulaIsArray"] = json!(false);
    value["tables"][0]["totalsRowSource"]["columns"]["amount"]["columnFormula"] = Value::Null;
    value["tables"][0]["totalsRowSource"]["columns"]["amount"]["formulaIsArray"] = json!(false);
    let reopened = parsed(&encode(&value)); let current = &data(&reopened)["tables"][0];
    assert_eq!(saved(&reopened)["cell"]["value"], false); assert_eq!(saved(&reopened)["cell"]["richText"][0]["text"], "rich 😀");
    let mut again = value; again["tables"][0]["columns"] = current["columns"].clone(); again["tables"][0]["totalsRowSource"] = current["totalsRowSource"].clone();
    assert_eq!(saved(&parsed(&encode(&again))), saved(&reopened));
}

#[test]
fn hidden_content_refuses_stale_native_geometry_instead_of_falling_back_and_discarding_the_only_author_record() {
    let bytes = rewrite_part(&encode(&model()), "xl/tables/table1.xml", |xml| xml.replace("ref=\"A1:B4\"", "ref=\"A1:B5\""));
    assert!(crate::parser::parse_office_bytes(&bytes, "stale-hidden.xlsx").is_err());
}

#[test]
fn hidden_content_rejects_bad_source_identity_missing_styles_and_byte_limits_before_a_binary_result() {
    for kind in ["identity", "styles", "formula", "budget", "visible"] {
        let mut value = model(); let source = &mut value["tables"][0]["totalsRowSource"]["columns"]["amount"];
        match kind {
            "identity" => source["cell"]["col"] = json!(0), "styles" => { source.as_object_mut().unwrap().remove("styles"); },
            "formula" => source["columnFormula"] = json!("=Stale()"), "budget" => source["cell"]["metadata"]["oversized"] = json!("x".repeat(1024 * 1024)),
            "visible" => value["tables"][0]["showTotalsRow"] = json!(true), _ => unreachable!(),
        }
        assert!(office_writer::export_xlsx_bytes(&value.to_string()).is_err(), "{kind}");
    }
}

#[test]
fn derived_calendar_table_mirrors_do_not_duplicate_or_rebind_the_authored_hidden_footer() {
    let mut value = model(); let formula = "=YEAR(A2)";
    value["sheets"][0]["cells"]["1:1"]["formula"] = json!(formula);
    value["sheets"][0]["cells"]["1:1"]["metadata"] = json!({"chartDependencyFormulaSource":{
        "version":1,"formula":formula,"date1904":true,"dateResult":false,"aliasSheetId":"data"
    }});
    let bytes = encode(&value); let reopened = parsed(&bytes);
    let tables = data(&reopened)["tables"].as_array().unwrap();
    assert!(tables.len() > 1);
    let owners = tables.iter().filter(|table| table["totalsRowSource"].is_object()).collect::<Vec<_>>();
    assert_eq!(owners.len(), 1); assert_eq!(owners[0]["name"], "Orders");
    for table in tables.iter().filter(|table| table["name"] != "Orders") { assert!(table.get("totalsRowSource").is_none()); }
}
