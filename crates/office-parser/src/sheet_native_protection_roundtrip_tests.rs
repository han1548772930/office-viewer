//! Deferred real OPC worksheet protection round-trip contracts.
use serde_json::json;

#[test]
fn native_workbook_windows_survive_writer_parser_with_reordered_sheet_identity() {
    let input = json!({"kind":"workbook","activeSheetId":"a","nativeProtection":{"version":1,"flags":{"windows":true}},
        "metadata":{"nativeWorkbookViews":{"version":1,"sheetIds":["a","b"],"sourceXml":
            "<bookViews xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:v=\"urn:vendor\"><workbookView xWindow=\"-400\" yWindow=\"80\" windowWidth=\"16000\" windowHeight=\"8000\" firstSheet=\"1\" v:keep=\"yes\"/><workbookView activeTab=\"1\" minimized=\"1\" showSheetTabs=\"0\"/></bookViews>"}},
        "sheets":[{"id":"b","name":"Renamed B","cells":{}},{"id":"a","name":"A","cells":{}}]});
    let (bytes, _) =
        office_writer::export_xlsx_bytes(&input.to_string()).expect("write window source");
    let reopened =
        crate::parser::parse_office_bytes(&bytes, "windows.xlsx").expect("parse windows");
    let dto = serde_json::to_value(reopened).expect("DTO");
    let data = &dto["payload"]["data"];
    assert_eq!(
        data["nativeWorkbookViews"]["sheetIds"],
        json!(["Renamed B", "A"]),
        "parser rebinds source indexes to current native names"
    );
    assert_eq!(
        data["nativeProtection"]["flags"]["windows"], true,
        "window lock survives"
    );
    let source = data["nativeWorkbookViews"]["sourceXml"]
        .as_str()
        .expect("window source");
    let node = office_io_common::conditional_format_xml::parse(source).expect("window XML");
    assert_eq!(node.children.len(), 2, "both native windows survive");
    assert_eq!(
        node.children[0].attribute_ns("", "xWindow"),
        Some("-400"),
        "window placement survives"
    );
    assert_eq!(
        node.children[0].attribute_ns("", "activeTab"),
        Some("1"),
        "active sheet follows current model"
    );
    assert_eq!(
        node.children[0].attribute_ns("", "firstSheet"),
        Some("0"),
        "first tab follows renamed sheet identity"
    );
    assert_eq!(
        node.children[1].attribute_ns("", "activeTab"),
        Some("0"),
        "secondary window follows its original sheet"
    );
    assert!(
        source.contains("v:keep=\"yes\"") && source.contains("minimized=\"1\""),
        "vendor and window state survive"
    );
}

#[test]
fn edited_windows_preserve_retained_worksheet_views_and_create_independent_defaults() {
    let input = json!({
        "kind": "workbook", "activeSheetId": "a",
        "metadata": { "nativeWorkbookViews": {
            "version": 1, "sheetIds": ["a", "b"],
            "sourceXml": "<bookViews xmlns:v=\"urn:vendor\"><workbookView/><workbookView/><workbookView v:keep=\"3\"/></bookViews>",
            "windows": [
                { "sourceIndex": 0, "windowWidth": 11000 },
                { "sourceIndex": 2, "activeSheetId": "b", "windowWidth": 8000, "showSheetTabs": false,
                    "sheetViews": [{ "sheetId": "b", "zoomPercent": 145, "activeCell": "D3", "ranges": ["D3:E4", "H9"] }] },
                { "activeSheetId": "a", "minimized": true }
            ]
        } },
        "sheets": [
            { "id": "a", "name": "Primary", "cells": {}, "metadata": { "nativeSheetViews":
                "<sheetViews xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:v=\"urn:vendor\"><sheetView workbookViewId=\"1\" zoomScale=\"40\"/><sheetView workbookViewId=\"2\" zoomScale=\"175\" v:keep=\"yes\"><selection activeCell=\"B8\" sqref=\"B8\"/></sheetView></sheetViews>" } },
            { "id": "b", "name": "Secondary", "cells": {} }
        ]
    });
    let (bytes, _) =
        office_writer::export_xlsx_bytes(&input.to_string()).expect("write edited windows");
    let parsed = crate::parser::parse_office_bytes(&bytes, "edited-windows.xlsx")
        .expect("open edited windows");
    let result = serde_json::to_value(parsed).expect("parsed document DTO");
    let data = &result["payload"]["data"];
    let windows = &data["nativeWorkbookViews"]["windows"];
    assert_eq!(windows[0]["windowWidth"], 11000);
    assert_eq!(windows[1]["activeSheetId"], "Secondary");
    assert_eq!(windows[1]["showSheetTabs"], false);
    assert_eq!(windows[2]["minimized"], true);
    let source = data["nativeWorkbookViews"]["sourceXml"]
        .as_str()
        .expect("window source");
    assert!(
        source.contains("v:keep=\"3\""),
        "edited windows keep unmodeled source attributes"
    );
    let source = data["sheets"][0]["sourceAxisDimensions"]["nativeSheetViews"]
        .as_str()
        .expect("worksheet views");
    let root = office_io_common::conditional_format_xml::parse(source).expect("worksheet view XML");
    assert_eq!(
        root.children[1].attribute_ns("", "workbookViewId"),
        Some("1")
    );
    assert_eq!(root.children[1].attribute_ns("", "zoomScale"), Some("175"));
    assert_eq!(
        root.children[1].attribute_ns("urn:vendor", "keep"),
        Some("yes")
    );
    assert_eq!(
        root.children[1].children[0].attribute_ns("", "activeCell"),
        Some("B8")
    );
    assert_eq!(
        root.children[2].attribute_ns("", "workbookViewId"),
        Some("2")
    );
    assert_eq!(
        root.children[2].attribute_ns("", "zoomScale"),
        None,
        "new view has independent defaults"
    );
    let secondary_xml = data["sheets"][1]["sourceAxisDimensions"]["nativeSheetViews"]
        .as_str()
        .expect("second worksheet views");
    let views = office_io_common::conditional_format_xml::parse(secondary_xml).unwrap();
    let view = &views.children[1];
    assert_eq!(view.attribute_ns("", "zoomScale"), Some("145"));
    assert_eq!(view.attribute_ns("", "tabSelected"), Some("1"));
    assert_eq!(view.children[0].attribute_ns("", "activeCell"), Some("D3"));
    assert_eq!(view.children[0].attribute_ns("", "sqref"), Some("D3:E4 H9"));
}

#[test]
fn sheet_flags_credentials_and_vendor_attributes_survive_xlsx() {
    let protection = json!({"version":1,"flags":{"sheet":true,"objects":true,"formatRows":false,"selectLockedCells":true},
        "algorithmName":"SHA-512","saltValue":"AQIDBA==","hashValue":"BQYHCA==","spinCount":300,
        "legacyPasswordHash":"ABCD", "sourceXml":"<sheetProtection xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:v=\"urn:vendor\" v:keep=\"yes\" sheet=\"1\" password=\"FFFF\"/>"});
    let input = json!({"kind":"workbook","sheets":[{"id":"protected","name":"Data","nativeProtection":protection,"cells":{}}]});
    let (bytes, _) =
        office_writer::export_xlsx_bytes(&input.to_string()).expect("export native protection");
    let parsed = crate::parser::parse_office_bytes(&bytes, "protected.xlsx")
        .expect("parse native protection");
    let result = serde_json::to_value(parsed).expect("DTO");
    let saved = &result["payload"]["data"]["sheets"][0]["nativeProtection"];
    for key in [
        "flags",
        "algorithmName",
        "saltValue",
        "hashValue",
        "spinCount",
        "legacyPasswordHash",
    ] {
        assert_eq!(
            saved[key], protection[key],
            "native credential field {key} must survive"
        );
    }
    assert!(
        saved["sourceXml"]
            .as_str()
            .expect("source")
            .contains("v:keep=\"yes\""),
        "vendor attributes survive"
    );
    assert!(
        !saved["sourceXml"]
            .as_str()
            .expect("source")
            .contains("FFFF"),
        "typed hash replaces stale source hash"
    );
}

#[test]
fn invalid_native_flags_cannot_be_silently_dropped_by_writer() {
    for protection in [
        json!({"version":1,"flags":{"sheet":"true"}}),
        json!({"version":1,"flags":{"unknown":true}}),
        json!({"version":1,"flags":{},"legacyPasswordHash":"not a hash"}),
    ] {
        let input = json!({"kind":"workbook","sheets":[{"id":"s","name":"Data","nativeProtection":protection,"cells":{}}]});
        assert!(
            office_writer::export_xlsx_bytes(&input.to_string()).is_err(),
            "invalid native protection is rejected"
        );
    }
}

#[test]
fn workbook_and_revision_credentials_stay_independent_in_xlsx() {
    let protection = json!({"version":1,"flags":{"structure":true,"revisions":true},
        "workbook":{"legacyPasswordHash":"83AF"}, "revisions":{"legacyPasswordHash":"BACD"},
        "sourceXml":"<workbookProtection xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:v=\"urn:vendor\" v:keep=\"yes\" lockStructure=\"0\" workbookPassword=\"FFFF\"/>"});
    let input = json!({"kind":"workbook","nativeProtection":protection,"sheets":[{"id":"s","name":"Data","cells":{}}]});
    let (bytes, _) = office_writer::export_xlsx_bytes(&input.to_string()).expect("export workbook");
    let reopened =
        crate::parser::parse_office_bytes(&bytes, "workbook.xlsx").expect("parse workbook");
    let parsed = serde_json::to_value(reopened).expect("DTO");
    let saved = &parsed["payload"]["data"]["nativeProtection"];
    for key in ["flags", "workbook", "revisions"] {
        assert_eq!(saved[key], protection[key]);
    }
    let source = saved["sourceXml"].as_str().expect("protection XML");
    assert!(source.contains("v:keep=\"yes\""));
    assert!(!source.contains("FFFF"));
}

#[test]
fn both_editable_range_encodings_keep_sparse_rectangles_credentials_and_descriptors() {
    let ranges = json!([
        {"name":"Open","ranges":[{"startRow":0,"endRow":7,"startCol":1,"endCol":4}],
         "securityDescriptors":["SID <A> & B", "SID C"],
         "sourceXml":"<protectedRange xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:v=\"urn:vendor\" v:keep=\"yes\" name=\"old\" sqref=\"Z9\"/>"},
        {"name":"Budget","extended":true,"ranges":[{"startRow":8,"endRow":20,"startCol":0,"endCol":0},
            {"startRow":9,"endRow":1_048_575,"startCol":16_383,"endCol":16_383}],
         "credential":{"legacyPasswordHash":"83AF"}, "securityDescriptors":["opaque SID"]}
    ]);
    let input = json!({"kind":"workbook","sheets":[{"id":"s","name":"Data","cells":{},
        "nativeProtection":{"version":1,"flags":{"sheet":true}},"nativeEditableRanges":ranges}]});
    let (bytes, _) =
        office_writer::export_xlsx_bytes(&input.to_string()).expect("export exceptions");
    let reopened = crate::parser::parse_office_bytes(&bytes, "ranges.xlsx").expect("parse ranges");
    let dto = serde_json::to_value(reopened).expect("DTO");
    let saved = dto["payload"]["data"]["sheets"][0]["nativeEditableRanges"]
        .as_array()
        .expect("range list");
    assert_eq!(saved.len(), 2);
    for (actual, expected) in saved.iter().zip(ranges.as_array().expect("input ranges")) {
        for key in [
            "name",
            "ranges",
            "extended",
            "credential",
            "securityDescriptors",
        ] {
            assert_eq!(actual[key], expected[key], "typed field {key}");
        }
    }
    let source = saved[0]["sourceXml"].as_str().expect("ordinary source");
    assert!(source.contains("v:keep=\"yes\""));
    assert!(!source.contains("Z9"));
    let second = saved[1]["sourceXml"].as_str().expect("x14 source");
    assert!(second.contains("xm:sqref"));
    assert!(second.contains("XFD10:XFD1048576"));
}

#[test]
fn editable_range_exports_reject_same_namespace_name_collisions_and_out_of_grid_rectangles() {
    let rule = json!({"name":"R","ranges":[{"startRow":0,"endRow":0,"startCol":0,"endCol":0}]});
    let mut collision = rule.clone();
    collision["name"] = json!("r");
    let mut outside = rule.clone();
    outside["ranges"][0]["endCol"] = json!(16384);
    for rules in [json!([rule, collision]), json!([outside])] {
        let input = json!({"kind":"workbook","sheets":[{"id":"s","name":"Data","cells":{},"nativeEditableRanges":rules}]});
        assert!(office_writer::export_xlsx_bytes(&input.to_string()).is_err());
    }
}
