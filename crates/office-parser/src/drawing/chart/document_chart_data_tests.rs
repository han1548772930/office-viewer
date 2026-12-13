//! Draft data projection contracts. These do not substitute for Office/UI acceptance.
use super::*;
use std::collections::HashMap;

fn cache(tag: &str, numeric: bool, values: &[&str]) -> String {
    let kind = if numeric { "numLit" } else { "strLit" };
    let points = values
        .iter()
        .enumerate()
        .map(|(index, value)| format!("<c:pt idx=\"{index}\"><c:v>{value}</c:v></c:pt>"))
        .collect::<String>();
    format!(
        "<c:{tag}><c:{kind}><c:ptCount val=\"{}\"/>{points}</c:{kind}></c:{tag}>",
        values.len()
    )
}
fn source(plot: &str, body: &str) -> String {
    format!(
        "<c:chartSpace xmlns:c=\"{}\" xmlns:a=\"{}\" xmlns:x=\"urn:foreign\"><c:chart><c:plotArea><c:{plot}>{body}</c:{plot}></c:plotArea></c:chart></c:chartSpace>",
        chart_xml::CHART_NS,
        chart_xml::DRAWING_NS
    )
}
fn projection(source: &str, workbook: Option<&rxls::Workbook>) -> Projection {
    let payload = crate::native_chart::read(0, source, &HashMap::new())
        .unwrap()
        .payload;
    let mut root = chart_xml::parse(source).unwrap();
    crate::native_chart::normalize_native_vocabulary(&mut root);
    project(&root, workbook, &payload).unwrap()
}

#[test]
fn strict_cache_headers_series_order_and_each_category_owner_are_preserved() {
    let late = format!(
        "<c:ser><c:idx val=\"8\"/><c:order val=\"1\"/><c:tx><c:v>Late</c:v></c:tx>{}{}</c:ser>",
        cache("cat", false, &["X", "Y"]),
        cache("val", true, &["30", "40"])
    );
    let first = format!(
        "<c:ser><c:idx val=\"4\"/><c:order val=\"0\"/><c:tx><c:v>First</c:v></c:tx>{}{}<c:marker><c:symbol val=\"diamond\"/></c:marker></c:ser>",
        cache("cat", false, &["A", "B"]),
        cache("val", true, &["10", "20"])
    );
    let source = source(
        "lineChart",
        &format!("<x:ser><x:val/></x:ser>{late}{first}"),
    )
    .replace(chart_xml::CHART_NS, chart_xml::STRICT_CHART_NS)
    .replace(
        chart_xml::DRAWING_NS,
        "http://purl.oclc.org/ooxml/drawingml/main",
    );
    let value = projection(&source, None);
    assert_eq!(value.fields, ["Category", "First", "Category 2.1", "Late"]);
    assert_eq!(value.value_fields, [1, 3]);
    assert_eq!(value.series_to_category, json!({"1":[0],"3":[2]}));
    assert_eq!(
        value.records,
        vec![
            vec![json!("A"), json!(10.0), json!("X"), json!(30.0)],
            vec![json!("B"), json!(20.0), json!("Y"), json!(40.0)]
        ]
    );
    assert_eq!(
        value.options.series[&1]
            .point
            .as_ref()
            .unwrap()
            .shape
            .as_deref(),
        Some("diamond")
    );
}

#[test]
fn real_embedded_workbook_wins_over_cache_and_qualified_external_links_use_cache() {
    let model = json!({"kind":"workbook","name":"Data","sheets":[{"id":"data","name":"Data","visible":true,"rowCount":4,"columnCount":2,"cells":{"1:0":{"value":"Current"},"1:1":{"value":321}}}]});
    let (bytes, _) = office_writer::export_xlsx_bytes(&model.to_string()).unwrap();
    let workbook = rxls::Workbook::open(&bytes).unwrap();
    let source = source(
        "lineChart",
        "<c:ser><c:cat><c:strRef><c:f>'Data'!$A$2</c:f><c:strCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>Old</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>'Data'!$B$2</c:f><c:numCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>123</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>",
    );
    assert_eq!(
        projection(&source, Some(&workbook)).records[0],
        [json!("Current"), json!(321.0)]
    );
    let linked = source.replace("'Data'", "'[remote.xlsx]Data'");
    assert_eq!(
        projection(&linked, Some(&workbook)).records[0],
        [json!("Old"), json!(123.0)]
    );
}

#[test]
fn native_number_formats_follow_actual_projected_data_coordinates() {
    let model = json!({
        "kind":"workbook","name":"Data","date1904":true,"sheets":[{
            "id":"data","name":"Data","visible":true,"rowCount":4,"columnCount":2,
            "cells":{"1:0":{"value":1,"style":{"numberFormat":"yyyy-mm-dd"}},
                     "1:1":{"value":0.5,"style":{"numberFormat":"0.00%"}}}
        }]
    });
    let (bytes, _) =
        office_writer::export_xlsx_bytes(&model.to_string()).expect("editable chart workbook");
    let workbook = rxls::Workbook::open(&bytes).expect("embedded workbook is valid");
    let source = source(
        "lineChart",
        "<c:ser><c:cat><c:numRef><c:f>Data!$A$2</c:f></c:numRef></c:cat><c:val><c:numRef><c:f>Data!$B$2</c:f></c:numRef></c:val></c:ser>",
    );
    let root = chart_xml::parse(&source).expect("chart source");
    let payload = crate::native_chart::read(0, &source, &HashMap::new())
        .expect("native chart kind")
        .payload;
    let projected = project(&root, Some(&workbook), &payload).expect("real chart data bindings");
    let data = formatted_document_chart_data(&root, &workbook, &payload, &projected)
        .expect("formatted projection");
    assert_eq!(
        data["cells"],
        json!({"1:0":{"numberFormat":"yyyy-mm-dd"},"1:1":{"numberFormat":"0.00%"}})
    );
    assert_eq!(data["formattedRecords"][0][1], json!("50.00%"));
    assert_eq!(projected.records[0], [json!(1.0), json!(0.5)]);
}

#[test]
fn named_ranges_and_horizontal_multilevel_coordinates_keep_the_workbook_source() {
    let book = json!({"kind":"workbook","name":"Embedded","sheets":[
        {"id":"labels","name":"Team's Labels","visible":true,"rowCount":3,"columnCount":3,"cells":{
            "1:0":{"value":11,"style":{"numberFormat":"0.0"}}, "1:1":{"value":12,"style":{"numberFormat":"0.00"}},
            "2:0":{"value":21,"style":{"numberFormat":"0.000"}}, "2:1":{"value":22,"style":{"numberFormat":"0.0000"}}
        }},
        {"id":"metrics","name":"Metrics","visible":true,"rowCount":3,"columnCount":3,"cells":{
            "1:0":{"value":101}, "1:1":{"value":102}
        }}
    ], "metadata":{
        "definedNames":[{"name":"ChartLabels","refersTo":"='Team''s Labels'!$A$2:$B$3"}],
        "localDefinedNames":[{"sheetId":"metrics","name":"DataSeries","refersTo":"=Metrics!$A$2:$B$2"}]
    }});
    let (bytes, _) =
        office_writer::export_xlsx_bytes(&book.to_string()).expect("actual source XLSX");
    let workbook = rxls::Workbook::open(&bytes).expect("read source XLSX");
    let xml = source(
        "lineChart",
        "<c:ser><c:cat><c:multiLvlStrRef><c:f>chartlabels</c:f></c:multiLvlStrRef></c:cat><c:val><c:numRef><c:f>metrics!DataSeries</c:f></c:numRef></c:val></c:ser>",
    );
    let root = chart_xml::parse(&xml).expect("chart source XML");
    let payload = crate::native_chart::read(0, &xml, &HashMap::new())
        .expect("native chart")
        .payload;
    let projected =
        project(&root, Some(&workbook), &payload).expect("named data coordinate resolution");
    assert_eq!(
        projected.records,
        vec![
            vec![json!(11.0), json!(21.0), json!(101.0)],
            vec![json!(12.0), json!(22.0), json!(102.0)]
        ]
    );
    let mapped = formatted_document_chart_data(&root, &workbook, &payload, &projected)
        .expect("horizontal format projection");
    assert_eq!(mapped["cells"]["1:1"]["numberFormat"], "0.000");
    assert_eq!(mapped["cells"]["2:0"]["numberFormat"], "0.00");
}

#[test]
fn chart_grid_relocates_proven_cross_sheet_formulas_and_keeps_unmapped_dependencies_cached() {
    let model = json!({"kind":"workbook","name":"Embedded","sheets":[
        {"id":"lookup","name":"Lookup Data","visible":true,"rowCount":4,"columnCount":3,"cells":{
            "1:1":{"value":10}, "2:1":{"value":20}, "2:2":{"value":99}
        }},
        {"id":"results","name":"Results","visible":true,"rowCount":4,"columnCount":3,"cells":{
            "1:2":{"formula":"=SUM('Lookup Data'!$B$2:$B$3)","value":30,"cachedDataType":"number"},
            "2:2":{"formula":"='Lookup Data'!$C$3","value":99,"cachedDataType":"number"}
        }}
    ]});
    let (bytes, _) =
        office_writer::export_xlsx_bytes(&model.to_string()).expect("source formula workbook");
    let workbook = rxls::Workbook::open(&bytes).expect("embedded formula workbook");
    let xml = source(
        "lineChart",
        "<c:ser><c:cat><c:numRef><c:f>'Lookup Data'!$B$2:$B$3</c:f></c:numRef></c:cat><c:val><c:numRef><c:f>Results!$C$2:$C$3</c:f></c:numRef></c:val></c:ser>",
    );
    let root = chart_xml::parse(&xml).expect("cross-sheet chart");
    let payload = crate::native_chart::read(0, &xml, &HashMap::new())
        .expect("native chart bindings")
        .payload;
    let projected = project(&root, Some(&workbook), &payload).expect("workbook values");
    let data = formatted_document_chart_data(&root, &workbook, &payload, &projected)
        .expect("workbook formula projection");
    assert_eq!(
        data["cells"]["1:1"],
        json!({"formula":"=SUM($A$2:$A$3)","cachedDataType":"number"})
    );
    assert!(
        data["cells"].get("2:1").is_none(),
        "unmapped dependency has no false compact-grid reference"
    );
    assert_eq!(projected.records[1][1], json!(99.0));
}

#[test]
fn multi_level_cache_parent_spans_and_leaf_gaps_keep_independent_fields() {
    let source = source(
        "lineChart",
        &format!(
            "<c:ser><c:cat><c:multiLvlStrRef><c:multiLvlStrCache><c:ptCount val=\"3\"/><c:lvl><c:pt idx=\"0\"><c:v>A</c:v></c:pt><c:pt idx=\"2\"><c:v>C</c:v></c:pt></c:lvl><c:lvl><c:pt idx=\"0\"><c:v>North</c:v></c:pt><c:pt idx=\"2\"><c:v>South</c:v></c:pt></c:lvl></c:multiLvlStrCache></c:multiLvlStrRef></c:cat>{}</c:ser>",
            cache("val", true, &["1", "2", "3"])
        ),
    );
    let value = projection(&source, None);
    assert_eq!(
        value
            .options
            .mapping
            .as_ref()
            .unwrap()
            .category_indexes
            .as_deref(),
        Some([0, 1].as_slice())
    );
    assert_eq!(value.records[1], [json!("North"), Value::Null, json!(2.0)]);
    assert_eq!(value.series_to_category, json!({"2":[0,1]}));
}

#[test]
fn native_bubbles_keep_all_xy_size_vectors_and_duplicate_group_display_names() {
    let group = |order: usize, x: &str, y: &str, size: &str| {
        format!(
            "<c:ser><c:order val=\"{order}\"/><c:tx><c:v>Group</c:v></c:tx>{}{}{}</c:ser>",
            cache("xVal", true, &[x]),
            cache("yVal", true, &[y]),
            cache("bubbleSize", true, &[size])
        )
    };
    let source = source(
        "bubbleChart",
        &format!("{}{}", group(1, "20", "30", "4"), group(0, "2", "3", "1")),
    );
    let value = projection(&source, None);
    assert_eq!(
        &value.records[0][..3],
        &[json!(2.0), json!(3.0), json!(1.0)]
    );
    assert_eq!(
        &value.records[1][..3],
        &[json!(20.0), json!(30.0), json!(4.0)]
    );
    assert_ne!(value.records[0][3], value.records[1][3]);
    assert_eq!(value.options.named_series.len(), 2);
    for (index, series) in value.options.named_series.iter().enumerate() {
        assert_eq!(series.name, format!("native-series-{}", index + 1));
        assert_eq!(value.records[index][3], json!(series.name));
        let field = series.style.name_field.expect("native display name field");
        assert_eq!(value.fields[field], "Group");
        assert!(
            series.style.name.is_none(),
            "native headers remain dynamically bound"
        );
    }
    let mapping = value
        .options
        .mapping
        .as_ref()
        .unwrap()
        .bubble
        .as_ref()
        .unwrap();
    assert_eq!(
        (
            mapping.x_index,
            mapping.y_index,
            mapping.size_index,
            mapping.series_index
        ),
        (0, 1, Some(2), Some(3))
    );
}

#[test]
fn grouped_bubble_names_and_vectors_bind_to_current_embedded_workbook_cells() {
    let model = json!({"kind":"workbook","name":"Data","sheets":[{"id":"data","name":"Data","visible":true,
        "rowCount":4,"columnCount":3,"cells":{"0:0":{"value":"Live One"},"0:1":{"value":"Live Two"},
        "1:0":{"value":2},"1:1":{"value":3},"1:2":{"value":4},
        "2:0":{"value":20},"2:1":{"value":30},"2:2":{"value":40}}}]});
    let (bytes, _) = office_writer::export_xlsx_bytes(&model.to_string()).unwrap();
    let workbook = rxls::Workbook::open(&bytes).unwrap();
    let vector = |tag: &str, column: &str, row: usize| {
        format!(
            "<c:{tag}><c:numRef><c:f>'Data'!${column}${row}</c:f><c:numCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>999</c:v></c:pt></c:numCache></c:numRef></c:{tag}>"
        )
    };
    let group = |index: usize, header: &str| {
        format!(
            "<c:ser><c:order val=\"{index}\"/><c:tx><c:strRef><c:f>'Data'!${header}$1</c:f><c:strCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>Old</c:v></c:pt></c:strCache></c:strRef></c:tx>{}{}{}</c:ser>",
            vector("xVal", "A", index + 2),
            vector("yVal", "B", index + 2),
            vector("bubbleSize", "C", index + 2)
        )
    };
    let source = source(
        "bubbleChart",
        &format!("{}{}", group(0, "A"), group(1, "B")),
    );
    let value = projection(&source, Some(&workbook));
    assert_eq!(&value.fields[4..], &["Live One", "Live Two"]);
    assert_eq!(
        &value.records[0][..3],
        &[json!(2.0), json!(3.0), json!(4.0)]
    );
    assert_eq!(
        &value.records[1][..3],
        &[json!(20.0), json!(30.0), json!(40.0)]
    );
    let payload = crate::native_chart::read(0, &source, &HashMap::new())
        .unwrap()
        .payload;
    let root = chart_xml::parse(&source).unwrap();
    let refresh = serde_json::to_value(reference_plan(&root, &payload, &value).unwrap()).unwrap();
    assert_eq!(
        refresh.as_array().unwrap().len(),
        8,
        "each group has four source vectors"
    );
    for index in 0..2 {
        let series = format!("native-series-{}", index + 1);
        for (slot, field) in [index + 4, 1, 0, 2].into_iter().enumerate() {
            let reference = &refresh[index * 4 + slot];
            assert_eq!(
                reference["seriesName"], series,
                "a refresh must keep the group owner"
            );
            assert_eq!(
                reference["fields"],
                json!([field]),
                "wrong grouped chart destination"
            );
        }
    }
    let links =
        serde_json::to_value(bindings::project(&root, &workbook, &payload, &value).unwrap())
            .unwrap();
    for index in 0..2 {
        let header = links
            .as_array()
            .unwrap()
            .iter()
            .find(|link| link["fieldIndex"] == index + 4)
            .unwrap();
        assert_eq!(header["targetStartRow"], 0);
        assert_eq!(header["count"], 1);
        assert_eq!(header["sourceSheetName"], "Data");
        assert_eq!(header["sourceStartRow"], 0);
        assert_eq!(header["sourceStartCol"], index);
        for field in 0..3 {
            let vector = links
                .as_array()
                .unwrap()
                .iter()
                .find(|link| link["fieldIndex"] == field && link["targetStartRow"] == index + 1)
                .unwrap();
            assert_eq!(vector["sourceStartRow"], index + 1);
            assert_eq!(vector["sourceStartCol"], field);
            assert_eq!(vector["count"], 1);
        }
    }
}

#[test]
fn custom_errors_and_stock_mapping_use_real_projected_field_identities() {
    let source = source(
        "lineChart",
        &format!(
            "<c:ser>{}{}<c:errBars><c:errDir val=\"y\"/><c:errBarType val=\"both\"/><c:errValType val=\"cust\"/>{}{}</c:errBars></c:ser>",
            cache("cat", false, &["A"]),
            cache("val", true, &["10"]),
            cache("plus", true, &["2"]),
            cache("minus", true, &["1"])
        ),
    );
    let value = projection(&source, None);
    let error = &value.options.error_bars[0];
    assert_eq!(
        (error.series_index, error.plus_index, error.minus_index),
        (1, Some(2), Some(3))
    );
    assert_eq!(
        value.records[0],
        [json!("A"), json!(10.0), json!(2.0), json!(1.0)]
    );
    let stock = (0..3)
        .map(|index| {
            format!(
                "<c:ser><c:order val=\"{index}\"/>{}{}</c:ser>",
                cache("cat", false, &["Day"]),
                cache(
                    "val",
                    true,
                    &[match index {
                        0 => "12",
                        1 => "5",
                        _ => "8",
                    }]
                )
            )
        })
        .collect::<String>();
    let value = projection(&self::source("stockChart", &stock), None);
    let candle = value.options.mapping.unwrap().candlestick.unwrap();
    assert_eq!(
        (candle.high_index, candle.low_index, candle.close_index),
        (1, 3, 5)
    );
}

#[test]
fn cache_count_duplicate_ids_and_integer_overflow_are_rejected_without_partial_projection() {
    for content in [
        "<c:ptCount val=\"1\"/><c:pt idx=\"1\"><c:v>2</c:v></c:pt>",
        "<c:ptCount val=\"2\"/><c:pt idx=\"0\"><c:v>1</c:v></c:pt><c:pt idx=\"0\"><c:v>2</c:v></c:pt>",
        "<c:ptCount val=\"250001\"/>",
        "<c:pt idx=\"18446744073709551615\"><c:v>2</c:v></c:pt>",
    ] {
        let source = source(
            "lineChart",
            &format!(
                "<c:ser>{}<c:val><c:numLit>{content}</c:numLit></c:val></c:ser>",
                cache("cat", false, &["A"])
            ),
        );
        let root = chart_xml::parse(&source).unwrap();
        let payload = crate::native_chart::read(0, &source, &HashMap::new())
            .unwrap()
            .payload;
        assert!(project(&root, None, &payload).is_err());
    }
}

#[test]
fn a_native_empty_chart_is_an_editable_empty_data_owner() {
    let value = projection(&source("lineChart", ""), None);
    assert_eq!(value.fields, ["Category", "Value"]);
    assert!(value.records.is_empty());
    assert_eq!(value.value_fields, [1]);
}
