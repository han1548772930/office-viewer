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

#[test]
fn control_group_uses_one_branch_and_preserves_non_control_siblings() {
    use super::{DRAWING, DRAWING_SLICER, DRAWING_TIMELINE, MC, XDR, xml};
    let frame = |control: &str| format!(r#"<x:graphicFrame><a:graphic><a:graphicData>{control}</a:graphicData></a:graphic></x:graphicFrame>"#);
    let area = frame(r#"<s:slicer name="Area"/>"#);
    let date = frame(r#"<t:timeslicer name="Date"/>"#);
    let mut root = xml::parse(&format!(r#"<x:wsDr xmlns:x="{XDR}" xmlns:a="{DRAWING}" xmlns:mc="{MC}"
        xmlns:s="{DRAWING_SLICER}" xmlns:t="{DRAWING_TIMELINE}"><x:twoCellAnchor><x:grpSp>
        <x:pic name="keep"/><mc:AlternateContent><mc:Choice Requires="s">{area}</mc:Choice>
        <mc:Fallback>{area}</mc:Fallback></mc:AlternateContent>{date}<x:sp name="keepToo"/>
        </x:grpSp></x:twoCellAnchor></x:wsDr>"#)).unwrap();
    let mut frames = Vec::new();
    super::collect_controls(&root, None, None, &mut frames).unwrap();
    assert_eq!(frames.len(), 2);
    assert_eq!(frames[0].kind, Kind::Slicer);
    assert!(frames[0].fallback.is_some());
    assert_eq!(frames[1].kind, Kind::Timeline);
    assert!(frames[1].fallback.is_none());
    assert!(std::ptr::eq(frames[0].anchor, frames[1].anchor));
    let names = [("slicer", "Area"), ("timeline", "Date")].into_iter().collect();
    super::prune_controls(&mut root, &names);
    let output = root.render();
    assert!(output.contains("keepToo") && output.contains("x:pic"));
    assert!(!output.contains("graphicFrame") && !output.contains("AlternateContent"));
    assert_eq!(xml::parse(&output).unwrap().children[0].children[0].children.len(), 2);
}

#[test]
fn mixed_control_choice_keeps_real_objects_and_inherits_group_state_locally() {
    use super::{DRAWING, DRAWING_SLICER, MC, XDR, xml};
    let frame = |name: &str| format!(r#"<x:graphicFrame><a:graphic><a:graphicData>
        <s:slicer name="{name}"/></a:graphicData></a:graphic></x:graphicFrame>"#);
    let grouped = frame("Group" );
    let single = frame("Single");
    let mut root = xml::parse(&format!(r#"<x:wsDr xmlns:x="{XDR}" xmlns:a="{DRAWING}" xmlns:mc="{MC}" xmlns:s="{DRAWING_SLICER}">
        <mc:AlternateContent><mc:Choice Requires="s"><x:twoCellAnchor><x:grpSp>
        <x:nvGrpSpPr><x:cNvPr hidden="1"/><x:cNvGrpSpPr><a:grpSpLocks noSelect="1"/></x:cNvGrpSpPr></x:nvGrpSpPr>
        <mc:AlternateContent><mc:Choice Requires="s"><x:sp/>{grouped}<x:cxnSp/></mc:Choice>
          <mc:Fallback><x:pic name="ghost"/></mc:Fallback></mc:AlternateContent>
        <x:pic name="original"/></x:grpSp></x:twoCellAnchor></mc:Choice>
        <mc:Fallback><x:oneCellAnchor><x:pic name="fallback"/></x:oneCellAnchor></mc:Fallback></mc:AlternateContent>
        <x:oneCellAnchor>{single}</x:oneCellAnchor></x:wsDr>"#)).unwrap();
    let mut frames = Vec::new();
    super::collect_controls(&root, None, None, &mut frames).unwrap();
    assert!(frames[0].group_hidden && frames[0].group_no_select);
    assert!(!frames[1].group_hidden && !frames[1].group_no_select);
    let names = [("slicer", "Group"), ("slicer", "Single")].into_iter().collect();
    super::prune_controls(&mut root, &names);
    let rendered = root.render();
    assert!(!rendered.contains("AlternateContent") && !rendered.contains("ghost") && !rendered.contains("fallback"));
    let parsed = xml::parse(&rendered).unwrap();
    assert_eq!(parsed.children.len(), 1);
    let group = &parsed.children[0].children[0];
    assert_eq!(group.children.iter().map(|node| node.name.as_str()).collect::<Vec<_>>(),
        ["nvGrpSpPr", "sp", "cxnSp", "pic"]);
}
