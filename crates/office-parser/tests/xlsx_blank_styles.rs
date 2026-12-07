use office_parser::{DocumentModel, parse_excel_bytes};
use serde_json::{Value, json};

fn parse(sheet: Value) -> Value {
    let snapshot = json!({"kind":"workbook", "sheets":[sheet]});
    let (bytes, _) = office_writer::export_xlsx_bytes(&snapshot.to_string())
        .expect("regression fixture must be a writable workbook");
    let envelope = parse_excel_bytes(&bytes, "blank-styles.xlsx")
        .expect("styled blanks must survive the complete import pipeline");
    assert!(
        matches!(envelope.payload, DocumentModel::Spreadsheet(_)),
        "fixture must remain a workbook"
    );
    serde_json::to_value(envelope).expect("parser envelope is serializable")["payload"]["data"]["sheets"][0].clone()
}

#[test]
fn styled_blank_matches_the_same_xf_on_a_populated_cell() {
    let styles = [
        json!({"font":{"family":"Arial","size":16,"bold":true,"italic":true,"color":"#CC2233"}}),
        json!({"fill":"#F0E020"}),
        json!({"numberFormat":"0.00%"}),
        json!({"horizontal":"right","vertical":"top","wrap":true}),
        json!({"rotation":45,"indent":2,"shrinkToFit":true}),
        json!({"border":{"top":{"style":"thin","color":"#112233"},"bottom":{"style":"double","color":"#334455"},"left":{"style":"dashed","color":"#556677"},"right":{"style":"medium","color":"#778899"}}}),
        json!({"protection":{"locked":false,"hidden":true}}),
    ];
    for style in styles {
        let sheet = parse(json!({"id":"data","name":"Data","cells":{
            "0:0":{"row":0,"col":0,"value":12.5,"style":style},
            "13:11":{"row":13,"col":11,"value":null,"style":style}
        }}));
        let cells = sheet["cells"].as_array().expect("sparse cells");
        let value = cells
            .iter()
            .find(|cell| cell["row"] == 0 && cell["col"] == 0)
            .expect("valued cell retained");
        let blank = cells
            .iter()
            .find(|cell| cell["row"] == 13 && cell["col"] == 11)
            .expect("blank style retained at its authored coordinate");
        assert_eq!(
            blank["style"], value["style"],
            "blank and valued cells use the same style catalog: {style}"
        );
        assert_eq!(
            blank["dataType"], "blank",
            "format-only cells must not become strings or numbers"
        );
        assert!(
            blank["value"].is_null(),
            "restoration must not invent a cell value"
        );
        assert_eq!(
            sheet["dimensions"]["lastRow"], 13,
            "used geometry includes authored blanks"
        );
        assert_eq!(
            sheet["dimensions"]["lastCol"], 11,
            "far-right border must remain in bounds"
        );
    }
}

#[test]
fn blank_only_sheet_keeps_sparse_formatting_without_expanding_the_grid() {
    let sheet = parse(json!({"id":"empty","name":"Empty","cells":{
        "100:20":{"row":100,"col":20,"value":null,"style":{"fill":"#AABBCC","font":{"bold":true}}}
    }}));
    let cells = sheet["cells"].as_array().expect("cells");
    assert_eq!(
        cells.len(),
        1,
        "one distant style must not allocate the intervening grid"
    );
    assert_eq!(cells[0]["row"], 100, "blank row coordinate retained");
    assert_eq!(cells[0]["col"], 20, "blank column coordinate retained");
    assert_eq!(
        cells[0]["style"]["fill"], "#AABBCC",
        "blank background retained"
    );
}

#[test]
fn merged_and_unmerged_blank_borders_are_all_retained() {
    let mut cells = serde_json::Map::new();
    for row in 0..14 {
        for col in 0..12 {
            cells.insert(format!("{row}:{col}"), json!({"row":row,"col":col,
                "value": if col == 0 { json!(row + 1) } else { Value::Null },
                "style":{"border":{"bottom":{"style":"thin","color":"#000000"},"right":{"style":"thin","color":"#000000"}}}
            }));
        }
    }
    let sheet = parse(json!({"id":"table","name":"Table","cells":cells,
        "mergedRanges":[{"startRow":0,"startCol":0,"endRow":0,"endCol":11}]}));
    let cells = sheet["cells"].as_array().expect("cells");
    assert_eq!(
        cells.len(),
        168,
        "all cells in the authored form retain their format"
    );
    assert_eq!(
        cells
            .iter()
            .filter(|cell| cell["dataType"] == "blank")
            .count(),
        154,
        "merge members and empty form fields remain true blanks"
    );
    assert!(
        cells
            .iter()
            .all(|cell| cell["style"]["border"]["bottom"] == "thin"),
        "all authored bottom borders survive parsing"
    );
}
