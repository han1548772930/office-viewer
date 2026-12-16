use super::*;
use serde_json::json;

fn workbook() -> Value {
    let mut cells = serde_json::Map::new();
    for (row, values) in [
        json!(["Region", "Date", "Amount"]),
        json!(["North", 46023, 10]),
        json!(["South", 46024, 15]),
        json!(["South", 46027, 30]),
    ]
    .iter()
    .enumerate()
    {
        for (column, value) in values.as_array().unwrap().iter().enumerate() {
            cells.insert(
                format!("{row}:{column}"),
                json!({"row":row,"col":column,"value":value}),
            );
        }
    }
    let source = json!({"subUnitId":"source","sheetName":"Data","range":{"startRow":0,"startCol":0,"endRow":3,"endCol":2}});
    let fields = json!([
        {"id":"0","sourceFieldId":"0","sourceColumn":0,"name":"Region","area":"row","position":0},
        {"id":"1","sourceFieldId":"1","sourceColumn":1,"name":"Date","area":"hidden","position":0},
        {"id":"2","sourceFieldId":"2","sourceColumn":2,"name":"Amount","area":"value","position":0,"aggregation":"sum"}
    ]);
    let pivots: Vec<_> = [0, 6]
        .into_iter()
        .enumerate()
        .map(|(index, row)| {
            json!({"id":format!("p{index}"),"name":format!("Report{index}"),"pivotCacheId":"shared",
        "source":source,"anchor":{"subUnitId":"reports","row":row,"col":0},"fields":fields,
        "outputRange":{"startRow":row,"startCol":0,"endRow":row+3,"endCol":1}})
        })
        .collect();
    json!({"kind":"workbook","id":"book","sheets":[{"id":"source","name":"Data","cells":cells},{"id":"reports","name":"Reports","cells":{}}],
        "pivotTables":pivots,"pivotCaches":[{"id":"shared","fields":[{"id":"0","sourceColumn":0},{"id":"1","sourceColumn":1}]}],
        "slicerCaches":[
            {"id":"regions","name":"RegionCache","type":"slicer","source":{"kind":"pivot","pivotCacheId":"shared","sourceFieldId":"0"},
             "connections":{"pivotTables":[{"subUnitId":"reports","pivotTableId":"p0"},{"subUnitId":"reports","pivotTableId":"p1"}]},
             "recordSelection":{"mode":"include","values":[{"type":"string","value":"South"}]}},
            {"id":"dates","name":"DateCache","type":"timeline","source":{"kind":"pivot","pivotCacheId":"shared","sourceFieldId":"1"},
             "connections":{"pivotTables":[{"subUnitId":"reports","pivotTableId":"p0"}]},"timelineDateRange":{"startDate":46023,"endDate":46026,"useWholeDay":true}}
        ],
        "slicers":[{"id":"region","name":"Regions","type":"slicer","hostSheetId":"reports","cacheId":"regions","caption":"Region","columnCount":2},
          {"id":"date","name":"Dates","type":"timeline","hostSheetId":"reports","cacheId":"dates","level":"month"}]})
}

#[test]
fn native_controls_share_pivot_cache_members_and_worksheet_drawing() {
    let mut package = Package::new();
    super::super::write(&workbook().to_string(), &mut package).unwrap();
    assert!(
        package
            .xml_bytes("xl/pivotCache/pivotCacheDefinition2.xml")
            .unwrap()
            .is_none(),
        "connected reports must share one native cache"
    );
    let book = part(&package, "xl/workbook.xml").unwrap();
    assert_eq!(book.child("pivotCaches").unwrap().children.len(), 1);
    let regions = part(&package, "xl/slicerCaches/slicerCache1.xml").unwrap();
    let items = regions.descendants("i");
    assert_eq!(items[0].attrs.get("s").map(String::as_str), Some("0"));
    assert_eq!(items[1].attrs.get("s").map(String::as_str), Some("1"));
    assert_eq!(regions.descendants("pivotTable").len(), 2);
    let date_cache = part(&package, "xl/pivotCache/pivotCacheDefinition1.xml").unwrap();
    let shared = date_cache.descendants("sharedItems");
    assert_eq!(shared[0].attrs["containsSemiMixedTypes"], "1");
    assert_eq!(shared[1].attrs["containsDate"], "1");
    assert_eq!(shared[1].attrs["containsNumber"], "0");
    assert_eq!(shared[2].attrs["containsNumber"], "1");
    assert_eq!(
        date_cache.descendants("d")[0].attrs["v"],
        "2026-01-01T00:00:00"
    );
    let dates = part(&package, "xl/timelineCaches/timelineCache2.xml").unwrap();
    assert_eq!(
        dates.descendants("selection")[0].attrs["endDate"],
        "2026-01-03T00:00:00"
    );
    let report = part(&package, "xl/pivotTables/pivotTable1.xml").unwrap();
    let fields = report.child("pivotFields").unwrap();
    assert!(
        fields.children[0]
            .descendants("item")
            .iter()
            .any(|node| node.attrs.get("t").map(String::as_str) == Some("default")),
        "default subtotal needs a native item"
    );
    assert!(
        fields.children[2].child("items").is_none(),
        "value-only fields cannot carry label items"
    );
    assert!(
        report.child("rowItems").is_none(),
        "do not write contradictory zero-count row layout"
    );
    assert_eq!(report.descendants("filter")[0].attrs["fld"], "1");
    let drawing = part(&package, "xl/drawings/drawing2.xml").unwrap();
    let ids: BTreeSet<_> = drawing
        .descendants("cNvPr")
        .into_iter()
        .map(|node| node.attrs["id"].clone())
        .collect();
    assert_eq!(ids.len(), 2);
    assert_eq!(drawing.descendants("graphicFrame").len(), 2);
    assert_eq!(
        part(&package, "xl/worksheets/sheet2.xml")
            .unwrap()
            .descendants("drawing")
            .len(),
        1
    );
}

#[test]
fn table_control_binds_prepared_native_ids_without_a_pivot_cache() {
    let mut value = workbook();
    value["pivotTables"] = json!([]);
    value["pivotCaches"] = json!([]);
    value["tables"] = json!([{"id":"table","name":"Sales","sheetId":"source","range":{"startRow":0,"startCol":0,"endRow":3,"endCol":2},
        "columns":[{"id":"region","name":"Region"},{"id":"date","name":"Date"},{"id":"amount","name":"Amount"}]}]);
    value["slicerCaches"] = json!([{"id":"regions","name":"TableCache","type":"slicer","source":{"kind":"table","tableId":"table","columnId":"region"}}]);
    value["slicers"] = json!([{"id":"control","name":"TableRegion","type":"slicer","hostSheetId":"reports","cacheId":"regions"}]);
    let mut package = Package::new();
    super::super::write(&value.to_string(), &mut package).unwrap();
    let cache = part(&package, "xl/slicerCaches/slicerCache1.xml").unwrap();
    let table = part(&package, "xl/tables/table1.xml").unwrap();
    assert!(cache.descendants("slicerCacheHideItemsWithNoData").is_empty());
    value["slicerCaches"][0]["options"] = json!({"hideItemsWithNoData":true});
    let mut filtered = Package::new();
    super::super::write(&value.to_string(), &mut filtered).unwrap();
    let filtered = part(&filtered, "xl/slicerCaches/slicerCache1.xml").unwrap();
    assert_eq!(filtered.descendants("tableSlicerCache").len(), 1);
    assert_eq!(filtered.descendants("slicerCacheHideItemsWithNoData")[0].attrs["count"], "0");
    assert!(
        cache
            .children
            .iter()
            .any(|node| node.name == "extLst" && node.namespace == X14),
        "slicer cache extensions use the cache schema namespace"
    );
    assert_eq!(
        cache.descendants("tableSlicerCache")[0].attrs["tableId"],
        table.attrs["id"]
    );
    assert_eq!(
        cache.descendants("tableSlicerCache")[0].attrs["column"],
        table.descendants("tableColumn")[0].attrs["id"]
    );
}

#[test]
fn date_output_preserves_calendar_seams_and_fractional_time() {
    for (serial, date1904, expected) in [
        (0.0, true, "1904-01-01T00:00:00"),
        (59.0, false, "1900-02-28T00:00:00"),
        (60.0, false, "1900-02-29T00:00:00"),
        (61.0, false, "1900-03-01T00:00:00"),
        (46023.5, false, "2026-01-01T12:00:00"),
    ] {
        assert_eq!(cache::date_text(serial, date1904).unwrap(), expected);
    }
    assert!(
        cache::date_text(f64::NAN, false).is_err(),
        "non-finite dates must fail export"
    );
}

#[test]
fn malformed_connections_are_rejected_before_publishing_a_file() {
    let mut value = workbook();
    value["slicerCaches"][0]["connections"]["pivotTables"][0]["pivotTableId"] = json!("missing");
    assert!(
        crate::export_xlsx_bytes(&value.to_string()).is_err(),
        "a missing connected report must not silently lose its control"
    );
}

#[test]
fn scalar_selection_and_timeline_keep_valid_author_configuration() {
    let mut value = workbook();
    value["slicerCaches"][0]["recordSelection"]["values"] = json!(["South"]);
    let mut package = Package::new();
    super::super::write(&value.to_string(), &mut package).unwrap();
    let cache = part(&package, "xl/slicerCaches/slicerCache1.xml").unwrap();
    assert_eq!(cache.descendants("i")[1].attrs["s"], "1");
    let book = part(&package, "xl/workbook.xml").unwrap();
    assert_eq!(book.child("pivotCaches").unwrap().attrs["count"], "1");
    for index in 1..=2 {
        let report = part(&package, &format!("xl/pivotTables/pivotTable{index}.xml")).unwrap();
        let author =
            office_io_common::pivot_report_author::read(&report.render(), "Data", [0, 0, 3, 2])
                .expect("slicer modifications must update the native proof")
                .expect("author configuration");
        assert_eq!(author["fields"][1]["area"], "hidden");
    }
}

#[test]
fn repeated_slicer_updates_keep_one_author_payload_without_hidden_fields() {
    let mut value = workbook();
    value["pivotTables"][0]["fields"][1]["area"] = json!("filter");
    value["slicerCaches"][1]
        .as_object_mut()
        .unwrap()
        .remove("timelineDateRange");
    value["pivotCaches"][0]["fields"]
        .as_array_mut()
        .unwrap()
        .push(json!({"id":"2","sourceColumn":2}));
    value["slicerCaches"].as_array_mut().unwrap().push(json!({
        "id":"amounts","name":"AmountCache","type":"slicer",
        "source":{"kind":"pivot","pivotCacheId":"shared","sourceFieldId":"2"},
        "connections":{"pivotTables":[{"subUnitId":"reports","pivotTableId":"p0"}]}
    }));
    value["slicers"].as_array_mut().unwrap().push(json!({
        "id":"amount","name":"Amounts","type":"slicer","hostSheetId":"reports","cacheId":"amounts"
    }));
    let mut package = Package::new();
    super::super::write(&value.to_string(), &mut package).unwrap();
    let mut report = part(&package, "xl/pivotTables/pivotTable1.xml").unwrap();
    assert_eq!(report.descendants("pivotReport").len(), 1);
    let author =
        office_io_common::pivot_report_author::read(&report.render(), "Data", [0, 0, 3, 2])
            .unwrap()
            .unwrap();
    assert_eq!(author["fields"][1]["area"], "filter");
    assert_eq!(author["fields"][2]["area"], "value");

    let list = report.child_mut("extLst").unwrap();
    list.push(list.children[0].clone());
    let error = office_io_common::pivot_report_author::read(&report.render(), "Data", [0, 0, 3, 2])
        .unwrap_err();
    assert!(error.contains("duplicate pivot report author configuration"));
}

#[test]
fn slicer_and_timeline_write_independent_frame_locks_and_visibility() {
    let mut value = workbook();
    for (index, visible) in [false, true].into_iter().enumerate() {
        value["slicers"][index]["visible"] = json!(visible);
        value["slicers"][index]["selectable"] = json!(!visible);
        value["slicers"][index]["lockedPosition"] = json!(!visible);
    }
    let mut package = Package::new();
    super::super::write(&value.to_string(), &mut package).unwrap();
    let drawing = part(&package, "xl/drawings/drawing2.xml").unwrap();
    let frames = drawing.descendants("graphicFrame");
    assert_eq!(frames.len(), 2);
    for frame in frames {
        let identity = &frame.descendants("cNvPr")[0];
        let locks = &frame.descendants("graphicFrameLocks")[0];
        let regions = identity.attrs["name"] == "Regions";
        assert_eq!(identity.attrs["hidden"], if regions { "1" } else { "0" });
        assert_eq!(locks.attrs["noSelect"], if regions { "0" } else { "1" });
        assert!(!locks.attrs.contains_key("noMove"));
    }
}

#[test]
fn timeline_local_frame_keeps_its_rotation_reflection_and_center() {
    let mut value = workbook();
    value["slicers"][1]["drawingGeometry"] = json!({"width":80,"height":40,
        "matrix":{"a":0,"b":1,"c":1,"d":0,"e":100,"f":200}});
    value["slicers"][1]["drawing"] = json!({"keepRatio":true});
    let mut package = Package::new();
    super::super::write(&value.to_string(), &mut package).unwrap();
    let drawing = part(&package, "xl/drawings/drawing2.xml").unwrap();
    let frame = drawing.descendants("graphicFrame").into_iter()
        .find(|frame| !frame.descendants("timeslicer").is_empty()).unwrap();
    let transform = &frame.descendants("xfrm")[0];
    assert_eq!(transform.attrs["rot"], "5400000");
    assert_eq!(transform.attrs["flipV"], "1");
    assert_eq!(transform.descendants("off")[0].attrs["x"], (80 * 9525).to_string());
    assert_eq!(transform.descendants("off")[0].attrs["y"], (220 * 9525).to_string());
    assert_eq!(frame.descendants("graphicFrameLocks")[0].attrs["noChangeAspect"], "1");
}

#[test]
fn native_control_groups_preserve_nested_order_and_frame_identity() {
    let mut value = workbook();
    let frame = json!({"width":360,"height":180,"matrix":{"a":1,"b":0,"c":0,"d":1,"e":0,"f":0}});
    value["sheets"][1]["drawingState"] = json!({"version":1,"revision":2,
        "rootOrder":[{"kind":"group","id":"outer"}],"groups":[
            {"id":"inner","frame":frame,"members":[{"kind":"timeline","id":"date"}]},
            {"id":"outer","frame":frame,"visible":false,"members":[{"kind":"group","id":"inner"},{"kind":"slicer","id":"region"}]}
        ]});
    let mut package = Package::new();
    super::super::write(&value.to_string(), &mut package).unwrap();
    let drawing = part(&package, "xl/drawings/drawing2.xml").unwrap();
    assert_eq!(drawing.children.len(), 1);
    use office_io_common::sheet_shape::native::child;
    let group = child(&drawing.children[0], "grpSp").unwrap();
    assert_eq!(child(group, "grpSp").unwrap().descendants("timeslicer").len(), 1);
    assert_eq!(group.descendants("slicer").len(), 1);
    let ids = group.descendants("cNvPr").into_iter().map(|node| node.attrs["id"].clone()).collect::<BTreeSet<_>>();
    assert_eq!(ids.len(), 4);
    assert_eq!(part(&package, "xl/slicers/slicer2.xml").unwrap().children.len(), 1);
}


#[test]
fn native_revision_uid_survives_renaming_without_serializing_local_ids() {
    let mut value = workbook();
    let uid = "{A1111111-2222-4333-8444-555555555555}";
    value["slicers"][0]["id"] = json!(format!("office-slicer:{uid}"));
    value["slicers"][0]["name"] = json!("Renamed");
    value["slicers"][1]["id"] = json!(r#"office-slicer:[2,"timeline","Dates"]"#);
    let mut package = Package::new();
    super::super::write(&value.to_string(), &mut package).unwrap();
    let views = part(&package, "xl/slicers/slicer2.xml").unwrap();
    assert_eq!(views.children[0].attribute_ns(XR10, "uid"), Some(uid));
    assert_eq!(views.children[0].attribute_ns(MC, "Ignorable"), Some("xr10"));
    let dates = part(&package, "xl/timelines/timeline2.xml").unwrap();
    assert!(dates.children[0].attribute_ns(XR10, "uid").is_none());
    value["slicers"][1]["id"] = json!(format!("office-slicer:{}", uid.to_lowercase()));
    assert!(super::super::write(&value.to_string(), &mut Package::new()).is_err());
}


#[test]
fn pivot_hide_option_writes_only_the_flat_slicer_extension() {
    let mut value = workbook();
    value["slicerCaches"][0]["options"] = json!({"hideItemsWithNoData":true,"crossFilter":"showItemsWithDataAtTop"});
    let mut package = Package::new();
    super::super::write(&value.to_string(), &mut package).unwrap();
    let root = part(&package, "xl/slicerCaches/slicerCache1.xml").unwrap();
    assert_eq!(root.descendants("tabular")[0].attrs["crossFilter"], "showItemsWithDataAtTop");
    let flags = root.descendants("slicerCacheHideItemsWithNoData");
    assert_eq!(flags.len(), 1);
    assert!(flags[0].is(X15, "slicerCacheHideItemsWithNoData"));
    assert_eq!(flags[0].attrs["count"], "0");
    let timeline = part(&package, "xl/timelineCaches/timelineCache2.xml").unwrap();
    assert!(timeline.descendants("slicerCacheHideItemsWithNoData").is_empty());
}


#[test]
fn timeline_selection_preserves_precise_upper_bound_in_cache_and_report() {
    for (range, upper, end, whole) in [
        (json!({"startDate":46023,"endDate":46026}), "lessThan", "46026", "0"),
        (json!({"startDate":46023.25,"endDate":46026.5,"useWholeDay":false}), "lessThan", "46026.5", "0"),
        (json!({"startDate":46023.25,"endDate":46026.5,"useWholeDay":true}), "lessThanOrEqual", "46026", "1"),
    ] {
        let mut value = workbook();
        value["slicerCaches"][1]["timelineDateRange"] = range;
        let mut package = Package::new();
        super::super::write(&value.to_string(), &mut package).unwrap();
        for path in ["xl/timelineCaches/timelineCache2.xml", "xl/pivotTables/pivotTable1.xml"] {
            let root = part(&package, path).unwrap();
            assert_eq!(root.descendants("pivotFilter")[0].attrs["useWholeDay"], whole);
            let custom = root.descendants("customFilter");
            assert_eq!(custom[1].attrs["operator"], upper);
            assert_eq!(custom[1].attrs["val"], end);
        }
    }
}

#[test]
fn timeline_condition_is_inclusive_and_exclusive_range_is_distinct() {
    let mut value = workbook();
    let cache = &mut value["slicerCaches"][1];
    cache.as_object_mut().unwrap().remove("timelineDateRange");
    cache["timelineDateCondition"] = json!({"operator":"between","expected":[46023.5,46025]});
    let mut package = Package::new();
    super::super::write(&value.to_string(), &mut package).unwrap();
    let root = part(&package, "xl/timelineCaches/timelineCache2.xml").unwrap();
    assert_eq!(root.descendants("pivotFilter")[0].attrs["useWholeDay"], "0");
    assert_eq!(root.descendants("customFilter")[1].attrs["operator"], "lessThanOrEqual");
    value["slicerCaches"][1]["timelineDateCondition"]["expected"] = json!([46025,46023]);
    assert!(super::super::write(&value.to_string(), &mut Package::new()).is_err());
}

#[test]
fn revision_ids_follow_the_originating_cache_when_paths_and_display_names_change() {
    let mut value = workbook();
    let first = "{AB111111-2222-4333-8444-555555555555}";
    let second = "{AB222222-2222-4333-8444-555555555555}";
    value["metadata"] = json!({"nativeSlicers":{"caches":[
        {"kind":"timeline", "partPath":"xl/timelineCaches/timelineCache5.xml", "uid":second},
        {"kind":"slicer", "partPath":"xl/slicerCaches/slicerCache8.xml", "uid":first}
    ]}});
    for index in 0..2 {
        let path = value["metadata"]["nativeSlicers"]["caches"][1-index]["partPath"].as_str().unwrap();
        let id = format!("office-slicer-cache:{path}");
        value["slicerCaches"][index]["id"] = json!(id);
        value["slicers"][index]["cacheId"] = json!(id);
    }
    let mut package = Package::new();
    super::super::write(&value.to_string(), &mut package).unwrap();
    for (part_path, expected) in [("xl/slicerCaches/slicerCache1.xml", first), ("xl/timelineCaches/timelineCache2.xml", second)] {
        let root = part(&package, part_path).unwrap();
        assert_eq!(root.attribute_ns(XR10, "uid"), Some(expected));
        assert_eq!(root.attribute_ns(MC, "Ignorable"), Some("xr10"));
    }
    value["metadata"]["nativeSlicers"]["caches"][0]["uid"] = json!(first.to_lowercase());
    assert!(super::super::write(&value.to_string(), &mut Package::new()).is_err());
}

#[test]
fn cache_selection_keeps_boolean_spelling_and_native_date_type_distinct() {
    let source = json!({"recordSelection":{"mode":"include","values":[
        {"type":"date","value":60.5},{"type":"boolean","value":true}
    ]}});
    for (kind, text, expected) in [("d", "1900-02-29T12:00:00", true), ("n", "60.5", false),
        ("s", "1900-02-29T12:00:00", false), ("b", "true", true), ("b", "1", true), ("b", "false", false)] {
        assert_eq!(cache::selected(&source, &node(MAIN, kind, &[("v", text)]), false), expected);
    }
}
