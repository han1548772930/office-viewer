use super::Kind;
use crate::{model::DocumentModel, parser};

// Excel 16.0 build 20228 authored this workbook with its native object model.
// The fixture only removes personal author properties from the generated file.
const EXCEL_SAMPLE: &[u8] =
    include_bytes!("../../../../../tests/fixtures/exchange/native-excel-slicer-timeline.xlsx");

#[test]
fn native_xlsx_slicer_reads_excel_tables_cache_links_and_real_drawing_anchors() {
    let envelope = parser::parse_excel_bytes(EXCEL_SAMPLE, "native-slicer-timeline.xlsx")
        .expect("Excel's native worksheet, table, control and pivot parts should parse");
    let DocumentModel::Spreadsheet(workbook) = envelope.payload else {
        panic!("Excel sample must parse to a workbook");
    };
    let source = workbook
        .native_slicers
        .expect("related native controls must reach the envelope");
    assert_eq!(source.views.len(), 3);
    assert_eq!(source.drawings.len(), 3);
    assert_eq!(source.caches.len(), 3);
    assert_eq!(source.parts.len(), 6);
    assert_eq!(source.extensions.len(), 6);
    let pivot = &workbook.pivot_tables[0];
    assert_eq!(pivot["name"], "SlicerReport");
    assert_eq!(
        pivot["pivotCacheId"],
        "office-pivot-cache:xl/pivotCache/pivotCacheDefinition1.xml"
    );
    let report_cache = source
        .caches
        .iter()
        .find(|cache| cache.name == "Slicer_RegionExpected")
        .expect("workbook's x14 slicerCache reference should bind the region cache");
    assert_eq!(report_cache.reports[0].office_sheet_id, 2);
    assert_eq!(report_cache.reports[0].name, "SlicerReport");
    assert_eq!(report_cache.field_index, Some(0));
    assert_eq!(
        report_cache.member_states[1]
            .value
            .as_ref()
            .and_then(|value| value.value.as_deref()),
        Some("South")
    );
    assert!(
        report_cache.member_states[1].selected,
        "Excel s=1 marks a selected member"
    );
    let table_cache = source
        .caches
        .iter()
        .find_map(|cache| cache.table.as_ref())
        .expect("workbook x15 extension should point to the table cache");
    assert_eq!(table_cache.office_table_id, 1);
    assert_eq!(table_cache.column, 1);
    let timeline = source
        .caches
        .iter()
        .find(|cache| cache.kind == Kind::Timeline)
        .expect("workbook's timeline cache relationship should be decoded");
    assert_eq!(timeline.field_index, Some(1));
    let timeline_state = timeline
        .timeline_state
        .as_ref()
        .expect("Excel timeline retains its bounds");
    assert_eq!(timeline_state.filter_type.as_deref(), Some("unknown"));
    assert_eq!(
        timeline_state
            .bounds
            .as_ref()
            .map(|range| range.start.as_str()),
        Some("2026-01-01T00:00:00")
    );
    let region = source
        .drawings
        .iter()
        .find(|drawing| drawing.name == "RegionReportControl")
        .expect("worksheet's drawing relationship should bind the PivotTable slicer shape");
    assert_eq!(region.anchor_type, "position");
    assert_eq!(region.from.as_ref().map(|marker| marker.column), Some(4));
    assert_eq!(region.frame.width, Some(2_032_000));
    assert_eq!(region.frame.x, Some(3_175_000));
    assert!(
        region.xml.contains("Fallback"),
        "native anchor should retain its compatibility drawing"
    );
    assert!(
        source
            .styles
            .iter()
            .any(|style| style.xml.contains("TimeSlicerStyleLight1")),
        "timeline style resources should remain available with their authored native identifiers"
    );
}

#[test]
fn table_slicer_drawing_properties_survive_native_zip_without_a_sidecar_reader() {
    use serde_json::json;
    for visible in [None, Some(true), Some(false)] {
        let value = json!({"kind":"workbook","sheets":[{"id":"s","name":"Data","cells":{
            "0:0":{"row":0,"col":0,"value":"Region"},"1:0":{"row":1,"col":0,"value":"South"}
        }}],"tables":[{"id":"table","name":"Sales","sheetId":"s",
            "range":{"startRow":0,"startCol":0,"endRow":1,"endCol":0},
            "columns":[{"id":"region","name":"Region"}],"showHeaderRow":true}],
            "slicerCaches":[{"id":"regions","name":"TableCache","type":"slicer",
                "source":{"kind":"table","tableId":"table","columnId":"region"}}],
            "slicers":[{"id":"control","name":"TableRegion","type":"slicer","hostSheetId":"s",
                "cacheId":"regions","drawing":{"keepRatio":visible},
                "drawingGeometry":{"width":80,"height":60,"matrix":{"a":1,"b":0,"c":0.5,"d":-1,"e":20,"f":90}},
                "visible":visible,"selectable":visible.map(|value| !value),"lockedPosition":true}]});
        let bytes = office_writer::export_xlsx_bytes(&value.to_string()).unwrap().0;
        let envelope = parser::parse_excel_bytes(&bytes, "slicer-layer.xlsx").unwrap();
        let DocumentModel::Spreadsheet(workbook) = envelope.payload else { panic!("expected XLSX") };
        let source = workbook.native_slicers.unwrap();
        let drawing = source.drawings.iter().find(|item| item.name == "TableRegion").unwrap();
        assert_eq!(drawing.keep_ratio, visible);
        let geometry = drawing.drawing_geometry.as_ref().expect("native grouped control");
        let m = &geometry.matrix;
        for (actual, expected) in [(m.a, 1.0), (m.b, 0.0), (m.c, 0.5), (m.d, -1.0), (m.e, 20.0), (m.f, 90.0)] {
            assert!((actual - expected).abs() < 0.001, "{actual} vs {expected}");
        }
        assert_eq!(drawing.visible, visible);
        assert_eq!(drawing.selectable, visible.map(|value| !value));
    }
}
