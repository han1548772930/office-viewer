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

#[test]
fn control_requires_observes_prefix_scope_and_first_supported_choice() {
    use super::{DRAWING, DRAWING_SLICER, MC, XDR, xml};
    let frame = |name: &str| format!(r#"<x:graphicFrame><a:graphic><a:graphicData>
        <s:slicer name="{name}"/></a:graphicData></a:graphic></x:graphicFrame>"#);
    let first = frame("Skipped");
    let second = frame("Supported");
    let fallback = frame("Fallback");
    let mut root = xml::parse(&format!(r#"<x:wsDr xmlns:x="{XDR}" xmlns:a="{DRAWING}" xmlns:mc="{MC}"
      xmlns:s="{DRAWING_SLICER}" xmlns:v="urn:unknown"><x:twoCellAnchor><x:grpSp>
      <mc:AlternateContent><mc:Choice Requires="s v">{first}</mc:Choice>
        <mc:Choice Requires="a s">{second}<x:pic name="real"/></mc:Choice>
        <mc:Fallback><x:pic name="ghost"/></mc:Fallback></mc:AlternateContent>
      <mc:AlternateContent xmlns:support="{DRAWING_SLICER}"><mc:Choice xmlns:support="urn:unknown" Requires="support">{first}</mc:Choice>
        <mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>
      <mc:AlternateContent><mc:Choice Requires="s"><x:sp name="preserve"/></mc:Choice>
        <mc:Choice Requires="s">{first}</mc:Choice></mc:AlternateContent>
      </x:grpSp></x:twoCellAnchor></x:wsDr>"#)).unwrap();
    let mut frames = Vec::new();
    super::collect_controls(&root, None, None, &mut frames).unwrap();
    assert_eq!(frames.iter().map(|frame| super::attribute(frame.control, "name").unwrap()).collect::<Vec<_>>(),
        ["Supported", "Fallback"]);
    let names = [("slicer", "Supported"), ("slicer", "Fallback")].into_iter().collect();
    super::prune_controls(&mut root, &names);
    let output = root.render();
    assert!(output.contains("real") && output.contains("preserve"));
    assert!(!output.contains("ghost") && !output.contains("Supported") && !output.contains("name=\"Fallback\""));
}

#[test]
fn inactive_nested_slicer_name_does_not_unwrap_an_unrelated_alternate_drawing() {
    use super::{DRAWING, DRAWING_SLICER, MC, XDR, xml};
    let frame = r#"<x:graphicFrame><a:graphic><a:graphicData><s:slicer name="Area"/>
        </a:graphicData></a:graphic></x:graphicFrame>"#;
    let mut root = xml::parse(&format!(r#"<x:wsDr xmlns:x="{XDR}" xmlns:a="{DRAWING}" xmlns:mc="{MC}" xmlns:s="{DRAWING_SLICER}">
        <x:oneCellAnchor>{frame}</x:oneCellAnchor>
        <mc:AlternateContent><mc:Choice Requires="s"><x:twoCellAnchor>
          <mc:AlternateContent><mc:Choice Requires="s"><x:sp name="active"/></mc:Choice>
          <mc:Fallback>{frame}</mc:Fallback></mc:AlternateContent>
        </x:twoCellAnchor></mc:Choice><mc:Fallback><x:oneCellAnchor><x:pic name="backup"/></x:oneCellAnchor></mc:Fallback>
        </mc:AlternateContent></x:wsDr>"#)).unwrap();
    let original = root.children[1].render();
    let mut frames = Vec::new();
    super::collect_controls(&root, None, None, &mut frames).unwrap();
    assert_eq!(frames.len(), 1);
    let names = [("slicer", "Area")].into_iter().collect();
    super::prune_controls(&mut root, &names);
    assert_eq!(root.children.len(), 1);
    assert_eq!(root.children[0].render(), original);
    super::prune_controls(&mut root, &names);
    assert_eq!(root.children[0].render(), original);
}

#[test]
fn fallback_transform_is_owned_by_one_replacement_object_only() {
    use super::{DRAWING, MC, XDR, xml};
    let picture = |width| format!(r#"<x:pic><x:extLst><a:xfrm><a:ext cx="999" cy="999"/></a:xfrm></x:extLst>
        <x:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{width}" cy="78"/></a:xfrm></x:spPr></x:pic>"#);
    let fallback = |body: &str| xml::parse(&format!(r#"<mc:Fallback xmlns:x="{XDR}" xmlns:a="{DRAWING}" xmlns:mc="{MC}">
        <x:twoCellAnchor>{body}</x:twoCellAnchor></mc:Fallback>"#)).unwrap();
    let replacement = fallback(&picture(120));
    let transform = super::fallback_transform(&replacement).unwrap();
    assert_eq!(super::number::<i64>(&transform.children[1], "cx"), Some(120));
    for body in [picture(0), format!("{}{}", picture(1), picture(2)), format!("<x:grpSp>{}</x:grpSp>", picture(3))] {
        assert!(super::fallback_transform(&fallback(&body)).is_none());
    }
}

#[test]
fn grouped_control_resolves_local_replacement_without_reading_extension_frames() {
    use super::{DRAWING, DRAWING_TIMELINE, MC, XDR, xml};
    let fake = r#"<a:graphic><a:graphicData><t:timeslicer name="Fake"/></a:graphicData></a:graphic>"#;
    let root = xml::parse(&format!(r#"<x:oneCellAnchor xmlns:x="{XDR}" xmlns:a="{DRAWING}"
        xmlns:mc="{MC}" xmlns:t="{DRAWING_TIMELINE}"><x:grpSp>
        <x:grpSpPr><a:xfrm><a:off x="95250" y="190500"/><a:ext cx="190500" cy="190500"/>
        <a:chOff x="0" y="0"/><a:chExt cx="95250" cy="95250"/></a:xfrm></x:grpSpPr>
        <x:graphicFrame><x:extLst>{fake}<x:graphicFrame>{fake}</x:graphicFrame></x:extLst></x:graphicFrame>
        <mc:AlternateContent><mc:Choice Requires="t"><x:graphicFrame>
        <x:extLst>{fake}<x:cNvPr title="Wrong"/><x:cNvGraphicFramePr>
        <a:graphicFrameLocks noSelect="1"/></x:cNvGraphicFramePr></x:extLst>
        <x:nvGraphicFramePr><x:cNvPr title="Timeline"/><x:cNvGraphicFramePr>
        <a:graphicFrameLocks noSelect="0"/></x:cNvGraphicFramePr></x:nvGraphicFramePr>
        <x:xfrm><a:ext cx="0" cy="0"/></x:xfrm>
        <a:graphic><a:graphicData><t:timeslicer name="Date"/></a:graphicData></a:graphic></x:graphicFrame>
        </mc:Choice><mc:Fallback><x:pic><x:spPr><a:xfrm><a:off x="9525" y="19050"/>
        <a:ext cx="38100" cy="28575"/></a:xfrm></x:spPr></x:pic></mc:Fallback></mc:AlternateContent>
        </x:grpSp></x:oneCellAnchor>"#)).unwrap();
    let mut frames = Vec::new();
    super::collect_controls(&root, None, None, &mut frames).unwrap();
    assert_eq!(frames.len(), 1);
    let item = &frames[0];
    assert_eq!(super::attribute(item.control, "name"), Some("Date"));
    let (properties, locks) = super::control_metadata(item.frame);
    assert_eq!(super::attribute(properties.unwrap(), "title"), Some("Timeline"));
    assert_eq!(super::boolean(locks.unwrap(), "noSelect"), Some(false));
    let replacement = item.fallback.and_then(super::fallback_transform);
    let geometry = super::grouped_control(item.anchor, item.frame, replacement, false).unwrap().unwrap();
    assert_eq!((geometry.width, geometry.height), (4.0, 3.0));
    assert_eq!((geometry.matrix.e, geometry.matrix.f), (12.0, 24.0));
}


#[test]
fn alternate_position_and_size_require_one_complete_anchored_object() {
    use super::{XDR, MC, anchor_extent, anchor_position, replacement_anchor, xml};
    let element = |body: &str| xml::parse(&format!(r#"<mc:Fallback xmlns:mc="{MC}" xmlns:x="{XDR}">{body}</mc:Fallback>"#)).unwrap();
    let picture = r#"<x:absoluteAnchor><x:pos x="0" y="-50"/><x:ext cx="100" cy="200"/><x:pic/></x:absoluteAnchor>"#;
    let branch = element(picture);
    let anchor = replacement_anchor(&branch).unwrap();
    assert!(anchor_position(&anchor.children[0]));
    assert!(anchor_extent(&anchor.children[1]));
    let invalid = element(&picture.replace("cy=\"200\"", "cy=\"0\"").replace(" y=\"-50\"", ""));
    let incomplete = replacement_anchor(&invalid).unwrap();
    assert!(!anchor_position(&incomplete.children[0]));
    assert!(!anchor_extent(&incomplete.children[1]));
    assert!(replacement_anchor(&element(&picture.repeat(2))).is_none());
}

#[test]
fn multiple_replacements_follow_unique_nonvisual_ids_and_never_branch_order() {
    use super::{XDR, MC, DRAWING, DRAWING_SLICER, xml};
    let frame = |id| format!(r#"<x:graphicFrame><x:nvGraphicFramePr><x:cNvPr id="{id}"/></x:nvGraphicFramePr>
        <a:graphic><a:graphicData><s:slicer name="Sales{id}"/></a:graphicData></a:graphic></x:graphicFrame>"#);
    let picture = |id| format!(r#"<x:pic><x:nvPicPr><x:cNvPr id="{id}"/></x:nvPicPr>
        <x:spPr><a:xfrm><a:ext cx="{id}" cy="100"/></a:xfrm></x:spPr></x:pic>"#);
    for (extra, expected) in [(String::new(), Some(21)), (picture(21), None)] {
        let root = xml::parse(&format!(r#"<x:twoCellAnchor xmlns:x="{XDR}" xmlns:a="{DRAWING}" xmlns:mc="{MC}" xmlns:s="{DRAWING_SLICER}">
            <mc:AlternateContent><mc:Choice Requires="s">{}{}</mc:Choice>
            <mc:Fallback>{}{}{extra}</mc:Fallback></mc:AlternateContent></x:twoCellAnchor>"#,
            frame(21), frame(22), picture(22), picture(21))).unwrap();
        let mut frames = Vec::new();
        super::collect_controls(&root, None, None, &mut frames).unwrap();
        let widths: Vec<_> = frames.iter().map(|frame| frame.fallback.and_then(super::fallback_transform)
            .and_then(|node| super::number::<u32>(&node.children[0], "cx"))).collect();
        assert_eq!(widths, vec![expected, Some(22)]);
    }
}


#[test]
fn nested_replacement_keeps_distinct_group_spaces_separate() {
    use super::{XDR, MC, DRAWING, DRAWING_TIMELINE, xml};
    let group = |id, x, contents: &str| format!(r#"<x:grpSp>
        <x:nvGrpSpPr><x:cNvPr id="{id}"/></x:nvGrpSpPr>
        <x:grpSpPr><a:xfrm><a:off x="{x}" y="0"/><a:ext cx="95250" cy="95250"/>
        <a:chOff x="0" y="0"/><a:chExt cx="95250" cy="95250"/></a:xfrm></x:grpSpPr>
        {contents}</x:grpSp>"#);
    let frame = r#"<x:graphicFrame><x:nvGraphicFramePr><x:cNvPr id="12"/></x:nvGraphicFramePr>
        <a:graphic><a:graphicData><t:timeslicer name="Dates"/></a:graphicData></a:graphic></x:graphicFrame>"#;
    let picture = r#"<x:pic><x:nvPicPr><x:cNvPr id="12"/></x:nvPicPr>
        <x:spPr><a:xfrm><a:off x="9525" y="9525"/><a:ext cx="19050" cy="28575"/></a:xfrm></x:spPr></x:pic>"#;
    let choice = group(10, 9525, &group(11, 19050, frame));
    for (id, x, valid) in [(11, 19050, true), (14, 19050, false), (11, 0, false)] {
        let other = group(10, 9525, &group(id, x, picture));
        let root = xml::parse(&format!(r#"<x:twoCellAnchor xmlns:x="{XDR}" xmlns:a="{DRAWING}" xmlns:mc="{MC}" xmlns:t="{DRAWING_TIMELINE}">
            <mc:AlternateContent><mc:Choice Requires="t">{choice}</mc:Choice><mc:Fallback>{other}</mc:Fallback></mc:AlternateContent></x:twoCellAnchor>"#)).unwrap();
        let mut frames = Vec::new();
        super::collect_controls(&root, None, None, &mut frames).unwrap();
        let item = &frames[0];
        let local = item.fallback.and_then(super::fallback_transform);
        assert_eq!(local.is_some(), valid);
        if id == 11 && x == 0 {
            let (branch, geometry) = item.alternate_geometry.as_ref().unwrap();
            let world = super::outer_geometry(item.anchor, branch, geometry.clone()).unwrap();
            assert_eq!((world.matrix.e, world.matrix.f), (2.0, 1.0));
            assert_eq!((world.width, world.height), (2.0, 3.0));
        } else {
            assert!(item.alternate_geometry.is_none());
        }
        if valid {
            let world = super::grouped_control(item.anchor, item.frame, local, false).unwrap().unwrap();
            assert_eq!((world.matrix.e, world.matrix.f), (4.0, 1.0));
            assert_eq!((world.width, world.height), (2.0, 3.0));
        }
    }
}

#[test]
fn author_group_members_rebind_by_host_kind_and_unique_native_name() {
    let DocumentModel::Spreadsheet(book) = parser::parse_excel_bytes(EXCEL_SAMPLE, "controls.xlsx").unwrap().payload else {
        panic!("expected workbook");
    };
    let mut source = book.native_slicers.unwrap();
    let item = &source.drawings[0];
    let path = item.owner.clone();
    let sheet = item.office_sheet_id;
    let kind = item.kind.record_name();
    let mut state = serde_json::json!({"rootOrder":[{"kind":"group","id":"g"}],
        "groups":[{"members":[{"kind":kind,"id":"old"}]}],"controlBindings":{}});
    state["controlBindings"][format!("{kind}:old")] = serde_json::json!(item.name);
    let mut stale = state.clone();
    stale["controlBindings"][format!("{kind}:old")] = serde_json::json!("removed");
    assert!(source.bind_group_controls(&path, sheet, &mut stale).is_none());
    source.bind_group_controls(&path, sheet, &mut state).unwrap();
    assert!(state.get("controlBindings").is_none());
    assert!(state["groups"][0]["members"][0]["id"].as_str().unwrap().starts_with("office-slicer:"));
}

#[test]
fn unprojected_control_groups_merge_active_members_without_moving_the_siblings() {
    use super::{ControlOrder, DRAWING, DRAWING_SLICER, MC, XDR, xml};
    use serde_json::json;
    let DocumentModel::Spreadsheet(book) = parser::parse_excel_bytes(EXCEL_SAMPLE, "controls.xlsx").unwrap().payload else {
        panic!("expected workbook");
    };
    let mut source = book.native_slicers.unwrap();
    let item = source.drawings.iter().find(|item| item.kind == Kind::Slicer).unwrap();
    let path = item.owner.clone();
    let sheet = item.office_sheet_id;
    let name = xml::escape(&item.name);
    let group = |id, content: &str| format!(r#"<x:grpSp><x:nvGrpSpPr><x:cNvPr id="{id}" hidden="1"/></x:nvGrpSpPr>
        <x:grpSpPr><a:xfrm><a:off x="9525" y="0"/><a:ext cx="95250" cy="95250"/>
        <a:chOff x="0" y="0"/><a:chExt cx="95250" cy="95250"/></a:xfrm></x:grpSpPr>{content}</x:grpSp>"#);
    let control = group(12, &format!(r#"<mc:AlternateContent><mc:Choice Requires="s"><x:graphicFrame>
        <a:graphic><a:graphicData><s:slicer name="{name}"/></a:graphicData></a:graphic>
        </x:graphicFrame></mc:Choice><mc:Fallback><x:pic/></mc:Fallback></mc:AlternateContent>"#));
    let outer = group(9, &format!("<x:sp/>{control}<x:pic/>"));
    let root = xml::parse(&format!(r#"<x:wsDr xmlns:x="{XDR}" xmlns:a="{DRAWING}" xmlns:mc="{MC}" xmlns:s="{DRAWING_SLICER}">
        <x:absoluteAnchor>{outer}</x:absoluteAnchor></x:wsDr>"#)).unwrap();
    let key = format!("office-sheet-{sheet}-group-9");
    let mut roots = vec![json!({"kind":"group","id":key})];
    let mut groups = vec![json!({"id":key,"members":[{"kind":"shape","id":"a"},{"kind":"image","id":"b"}]})];
    ControlOrder::read(&root, sheet).unwrap().restore(&mut source, &path, &mut roots, &mut groups).unwrap();
    assert_eq!(groups.len(), 2);
    assert_eq!(groups[0]["members"][0]["id"], "a");
    assert_eq!(groups[0]["members"][1]["id"], groups[1]["id"]);
    assert_eq!(groups[0]["members"][2]["id"], "b");
    assert_eq!(groups[1]["members"][0]["kind"], "slicer");
    assert_eq!(groups[1]["members"].as_array().unwrap().len(), 1);
    assert_eq!(groups[1]["visible"], false);
    assert_eq!(groups[1]["frame"]["matrix"]["e"].as_f64(), Some(2.0));
}


#[test]
fn flat_hide_setting_requires_the_slicer_extension_and_no_olap_levels() {
    let source = format!(r#"<slicerCacheDefinition xmlns="{}" xmlns:x="{}" xmlns:x15="{}">
        <extLst><x:ext uri="{{470722E0-AACD-4C17-9CDC-17EF765DBC7E}}">
        <x15:slicerCacheHideItemsWithNoData count="0"/></x:ext></extLst>
        </slicerCacheDefinition>"#, super::xml::X14_NAMESPACE, super::xml::MAIN_NAMESPACE, super::X15);
    let read = |text: &str| super::hides_empty_items(&super::xml::parse(text).unwrap());
    assert!(read(&source));
    assert!(!read(&source.replace("470722E0", "00000000")));
    assert!(!read(&source.replace("count=\"0\"", "count=\"1\"")));
    assert!(!read(&source.replace(super::X15, "urn:unrelated")));
}


#[test]
fn timeline_cache_decodes_typed_comparisons_without_calendar_rounding() {
    let source = format!(r#"<pivotFilter xmlns="{}" fld="1" useWholeDay="0">
        <autoFilter xmlns="{}" ref="A1"><filterColumn colId="0"><customFilters and="1">
        <customFilter operator="greaterThanOrEqual" val="60.5"/>
        <customFilter operator="lessThan" val="61.25"/>
        </customFilters></filterColumn></autoFilter></pivotFilter>"#, super::X15, super::xml::MAIN_NAMESPACE);
    let read = |text: &str| super::timeline_comparison(&super::xml::parse(text).unwrap());
    let rule = read(&source).unwrap();
    assert!(rule.and);
    assert_eq!(rule.operators, ["greaterThanOrEqual", "lessThan"]);
    use super::TimelineOperand::{Calendar, Serial};
    assert_eq!(rule.values, [Serial(60.5), Serial(61.25)]);
    for iso in ["1900-02-29", "1904-01-01T00:00:00.000123456+00:00", "2026-01-01T08:00:00Z"] {
        let mixed = read(&source.replace("60.5", iso)).unwrap();
        assert_eq!(mixed.values, [Calendar(iso.to_owned()), Serial(61.25)]);
        assert_eq!(serde_json::to_value(mixed).unwrap()["values"], serde_json::json!([iso, 61.25]));
    }
    for invalid in ["1/2/2026", "=A1", "1900-01-01*", "-Inf"] {
        assert!(read(&source.replace("60.5", invalid)).is_none());
    }
    assert!(read(&source.replace("60.5", "NaN")).is_none());
    assert!(read(&source.replace("colId=\"0\"", "colId=\"7\"")).is_none());
}

#[test]
fn invalid_timeline_predicates_are_distinct_from_absent_predicates() {
    let filter = |body: &str| super::xml::parse(&format!(r#"<pivotFilter xmlns="{}" fld="1">{body}</pivotFilter>"#, super::X15)).unwrap();
    assert!(super::valid_timeline_filter(&filter(""), None));
    for body in ["<autoFilter/>", "<autoFilter/><autoFilter/>", r#"<autoFilter xmlns="urn:other"/>"#] {
        let node = filter(body);
        assert!(!super::valid_timeline_filter(&node, super::timeline_comparison(&node).as_ref()));
    }
}

#[test]
fn native_cache_identity_comes_from_the_revision_namespace_of_its_own_part() {
    let envelope = parser::parse_excel_bytes(EXCEL_SAMPLE, "cache-identity.xlsx").unwrap();
    let DocumentModel::Spreadsheet(book) = envelope.payload else { panic!("expected workbook"); };
    let source = book.native_slicers.unwrap();
    for cache in &source.caches {
        let part = source.parts.iter().find(|part| part.path == cache.part_path).unwrap();
        let root = super::xml::parse(&part.xml).unwrap();
        assert_eq!(cache.uid.as_deref(), root.attribute_ns("http://schemas.microsoft.com/office/spreadsheetml/2016/revision10", "uid"));
    }
}


#[test]
fn unbound_control_parts_preserve_excel_xml_twice_without_activating_a_control() {
    use serde_json::json;
    let source = serde_json::to_value(super::read(EXCEL_SAMPLE).unwrap().0.unwrap()).unwrap();
    let mut model = json!({"kind":"workbook","sheets":[{"id":"only","name":"Reports","cells":{}}],
        "metadata":{"nativeSlicers":source, "nativeSlicerUnbound":{
            "parts":[0,1],"drawings":[0],"extensions":[0],"styles":[0]}}});
    let mut previous = None;
    for _ in 0..2 {
        let (bytes, warnings) = office_writer::export_xlsx_bytes(&model.to_string()).unwrap();
        assert!(warnings.iter().any(|w| w.code == "XLSX_SLICER_SOURCE_RETAINED"));
        let envelope = parser::parse_excel_bytes(&bytes, "isolated.xlsx").unwrap();
        let DocumentModel::Spreadsheet(book) = envelope.payload else { panic!("expected workbook") };
        assert!(book.native_slicers.is_none());
        let sources = serde_json::to_value(book.unbound_slicer_sources).unwrap();
        assert_eq!(sources.as_array().unwrap().len(), 1);
        for group in ["parts", "drawings", "extensions", "styles"] {
            assert_eq!(sources[0]["fragments"][group][0]["xml"], source[group][0]["xml"]);
        }
        if let Some(prior) = previous { assert_eq!(sources, prior); }
        model["metadata"] = json!({"unboundSlicerSources":sources});
        previous = Some(sources);
    }
}

#[test]
fn strict_timeline_comparisons_require_consistent_spreadsheet_namespaces() {
    let strict = super::xml::STRICT_MAIN_NAMESPACE;
    let read = |auto: &str, column: &str, extra: &str| {
        let source = format!(r#"<pivotFilter xmlns="{}" fld="0">
          <autoFilter xmlns="{auto}"><filterColumn xmlns="{column}" colId="0">
            <customFilters><customFilter operator="greaterThan" val="60.25"/></customFilters>
          </filterColumn>{extra}</autoFilter></pivotFilter>"#, super::X15);
        super::timeline_comparison(&super::xml::parse(&source).unwrap())
    };
    for auto in [strict, super::X15] {
        let result = read(auto, strict, "").unwrap();
        assert_eq!(serde_json::to_value(&result.values).unwrap(), serde_json::json!([60.25]));
        assert_eq!(result.operators, ["greaterThan"]);
    }
    assert!(read(strict, super::xml::MAIN_NAMESPACE, "").is_none());
    assert!(read(strict, strict, r#"<filterColumn xmlns="urn:other"/>"#).is_none());
}

#[test]
fn absent_timeline_parts_keep_the_actual_relationship_and_surviving_anchors() {
    use std::io::{Cursor, Read, Write};
    use serde_json::json;
    let original = super::read(EXCEL_SAMPLE).unwrap().0.unwrap();
    let cache = original.caches.iter().find(|c| c.kind == Kind::Timeline).unwrap();
    let view = original.views.iter().find(|v| v.kind == Kind::Timeline).unwrap();
    for absent in [&cache.part_path, &view.part_path] {
        let mut zip = zip::ZipArchive::new(Cursor::new(EXCEL_SAMPLE)).unwrap();
        let mut output = zip::ZipWriter::new(Cursor::new(Vec::new()));
        for i in 0..zip.len() {
            let mut entry = zip.by_index(i).unwrap();
            let name = entry.name().unwrap().into_owned();
            if name == *absent { continue; }
            let mut bytes = Vec::new();
            entry.read_to_end(&mut bytes).unwrap();
            output.start_file(name, zip::write::SimpleFileOptions::default()).unwrap();
            output.write_all(&bytes).unwrap();
        }
        let bytes = output.finish().unwrap().into_inner();
        let source = super::read(&bytes).unwrap().0.unwrap();
        assert_eq!(source.drawings.len(), original.drawings.len());
        assert_eq!(source.caches.len() + source.views.len(), 5);
        assert_eq!(source.views.iter().filter(|v| v.kind == Kind::Slicer).count(), 2);
        let index = source.parts.iter().position(|part| part.missing_target.as_ref() == Some(absent)).unwrap();
        let part = &source.parts[index];
        assert_eq!(part.path, super::xlsx_parts::relationship_part_path(&part.owner));
        let fragment = super::xml::parse(&part.xml).unwrap();
        assert_eq!(fragment.name, "Relationship");
        assert_eq!(super::attribute(&fragment, "Id"), Some(part.relationship_id.as_str()));
        assert_eq!(super::xlsx_parts::resolve_target(&part.owner, super::attribute(&fragment, "Target").unwrap()).as_ref(), Some(absent));
        let mut model = json!({"kind":"workbook","sheets":[{"id":"one","name":"Reports","cells":{}}],
            "metadata":{"nativeSlicers":source,"nativeSlicerUnbound":{"parts":[index]}}});
        for _ in 0..2 {
            let (written, _) = office_writer::export_xlsx_bytes(&model.to_string()).unwrap();
            let (active, retained) = super::read(&written).unwrap();
            assert!(active.is_none());
            let retained = serde_json::to_value(retained).unwrap();
            assert_eq!(retained[0]["fragments"]["parts"][0]["xml"], part.xml);
            model["metadata"] = json!({"unboundSlicerSources":retained});
        }
    }
}

#[test]
fn hierarchy_and_damaged_table_cache_do_not_acquire_flat_filter_semantics() {
    let read = |body: &str| {
        let mut archive = super::Archive::new(std::io::Cursor::new(EXCEL_SAMPLE)).unwrap();
        let text = format!(r#"<slicerCacheDefinition xmlns="{}" xmlns:x="{}" xmlns:x15="{}"
            name="Cache" sourceName="Region">{body}</slicerCacheDefinition>"#,
            super::xml::X14_NAMESPACE, super::xml::STRICT_MAIN_NAMESPACE, super::X15);
        super::cache(&mut archive, Kind::Slicer, "xl/slicerCaches/one.xml",
            &super::xml::parse(&text).unwrap(), &Default::default()).unwrap()
    };
    let flat = r#"<extLst><x:ext uri="{470722E0-AACD-4C17-9CDC-17EF765DBC7E}">
        <x15:slicerCacheHideItemsWithNoData count="0"/></x:ext></extLst>"#;
    assert_eq!(read(flat).settings["hideItemsWithNoData"], "1");
    assert_eq!(read(flat).unsupported_filter, None);
    assert_eq!(read(&flat.replace("count=\"0\"", "count=\"1\"")).unsupported_filter, Some(true));
    for source in [r#"<data><olap pivotCacheId="7"><levels count="2"/></olap></data>"#,
        r#"<extLst><x:ext><x15:tableSlicerCache tableId="1"/></x:ext></extLst>"#] {
        assert_eq!(read(source).unsupported_filter, Some(true));
    }
}

#[test]
fn broken_timeline_reference_never_guesses_the_remaining_cache_by_position() {
    use serde_json::json;
    let original = super::read(EXCEL_SAMPLE).unwrap().0.unwrap();
    let cache = original.caches.iter().find(|c| c.kind == Kind::Timeline).unwrap();
    let part = original.parts.iter().find(|p| p.path == cache.part_path).unwrap();
    for id in ["", r#" r:id="noSuchLink""#] {
        let mut archive = super::Archive::new(std::io::Cursor::new(EXCEL_SAMPLE)).unwrap();
        let parts = super::xlsx_parts::workbook_parts(&mut archive).unwrap();
        let mut native = super::NativeSlicerSource::default();
        let mut budget = super::Budget { remaining: super::MAX_SOURCE_BYTES };
        let fragment = super::xml::parse(&format!(r#"<ext xmlns="{}" xmlns:x="{}" xmlns:r="{}">
            <x:timelineCacheRefs><x:timelineCacheRef{id}/></x:timelineCacheRefs></ext>"#,
            super::xml::MAIN_NAMESPACE, super::X15, super::REL)).unwrap();
        super::collect_related(&mut archive, &mut budget, &mut native, &parts.workbook_path,
            &parts.relationships, &[fragment], None, &Default::default()).unwrap();
        assert!(native.caches.is_empty());
        assert_eq!(native.parts.len(), 1);
        assert_eq!(native.parts[0].detached, Some(true));
        assert_eq!(native.parts[0].relationship_id, part.relationship_id);
        assert_eq!(native.parts[0].xml, part.xml);
        let model = json!({"kind":"workbook","sheets":[{"id":"one","name":"Reports","cells":{}}],
            "metadata":{"nativeSlicers":native,"nativeSlicerUnbound":{"parts":[0],"extensions":[0]}}});
        let (bytes, _) = office_writer::export_xlsx_bytes(&model.to_string()).unwrap();
        let (active, retained) = super::read(&bytes).unwrap();
        assert!(active.is_none());
        let retained = serde_json::to_value(retained).unwrap();
        assert_eq!(retained[0]["fragments"]["parts"][0]["xml"], part.xml);
        assert_eq!(retained[0]["fragments"]["extensions"][0]["xml"], native.extensions[0].xml);
    }
}

#[test]
fn invalid_report_edges_and_unresolved_cache_ids_remain_inert() {
    let mut archive = super::Archive::new(std::io::Cursor::new(EXCEL_SAMPLE)).unwrap();
    let original = super::read(EXCEL_SAMPLE).unwrap().0.unwrap();
    let linked = original.caches.iter().find(|c| c.kind == Kind::Slicer && c.table.is_none()).unwrap();
    let path = linked.pivot_cache_path.clone().unwrap();
    let paths = std::collections::BTreeMap::from([(7, path)]);
    let mut read = |reports: &str, id: u32, members: &str| {
        let text = format!(r#"<slicerCacheDefinition xmlns="{}" name="Cache" sourceName="{}">
            <pivotTables><pivotTable tabId="2" name="SlicerReport"/>{reports}</pivotTables>
            <data><tabular pivotCacheId="{id}">{members}</tabular></data></slicerCacheDefinition>"#,
            super::xml::X14_NAMESPACE, linked.source_name);
        super::cache(&mut archive, Kind::Slicer, "xl/slicerCaches/one.xml",
            &super::xml::parse(&text).unwrap(), &paths).unwrap()
    };
    assert_eq!(read("", 7, "").unsupported_filter, None);
    assert_eq!(read("", 8, "").unsupported_filter, Some(true));
    for report in [r#"<pivotTable name="Reports"/>"#, r#"<pivotTable tabId="2"/>"#] {
        assert_eq!(read(report, 7, "").unsupported_filter, Some(true));
    }
    for members in [r#"<items count="2"><i x="0"/></items>"#, "<items/><items/>", "<items><unknown/></items>"] {
        assert_eq!(read("", 7, members).unsupported_filter, Some(true));
    }
}

#[test]
fn last_control_relationship_removed_keeps_sheet_extension_and_anchor_inert() {
    use std::io::{Cursor, Read, Write};
    use serde_json::json;
    let original = super::read(EXCEL_SAMPLE).unwrap().0.unwrap();
    let timeline = original.views.iter().find(|view| view.kind == Kind::Timeline).unwrap();
    let part = original.parts.iter().find(|part| part.path == timeline.part_path).unwrap();
    let rel_path = super::xlsx_parts::relationship_part_path(&part.owner);
    let mut archive = zip::ZipArchive::new(Cursor::new(EXCEL_SAMPLE)).unwrap();
    let mut output = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).unwrap();
        let name = entry.name().unwrap().into_owned();
        let mut data = Vec::new();
        entry.read_to_end(&mut data).unwrap();
        if name == rel_path {
            let mut root = super::xml::parse(std::str::from_utf8(&data).unwrap()).unwrap();
            root.replace_children(|edge| super::attribute(edge, "Type").is_some_and(|kind| {
                kind == Kind::Timeline.relationship(false) || kind == Kind::Slicer.relationship(false)
            }), Vec::new());
            data = root.render().into_bytes();
        }
        output.start_file(name, zip::write::SimpleFileOptions::default()).unwrap();
        output.write_all(&data).unwrap();
    }
    let bytes = output.finish().unwrap().into_inner();
    let envelope = parser::parse_excel_bytes(&bytes, "lost-relationship.xlsx").unwrap();
    let DocumentModel::Spreadsheet(book) = envelope.payload else { panic!("expected workbook"); };
    let source = book.native_slicers.unwrap();
    assert!(source.views.iter().all(|view| view.office_sheet_id != timeline.office_sheet_id));
    let index = source.drawings.iter().position(|anchor| anchor.name == timeline.name
        && anchor.office_sheet_id == timeline.office_sheet_id).unwrap();
    assert!(source.detached_extensions.iter().any(|i| source.extensions[*i].owner == part.owner));
    let model = json!({"kind":"workbook","sheets":[{"id":"one","name":"Reports","cells":{}}],
        "metadata":{"nativeSlicers":source,"nativeSlicerUnbound":{"drawings":[index]}}});
    let (written, _) = office_writer::export_xlsx_bytes(&model.to_string()).unwrap();
    let (active, retained) = super::read(&written).unwrap();
    assert!(active.is_none());
    let fragments = serde_json::to_value(retained).unwrap();
    assert_eq!(fragments[0]["fragments"]["drawings"][0]["xml"], source.drawings[index].xml);
    assert!(fragments[0]["fragments"]["extensions"].as_array().unwrap().iter().any(|e| e["owner"] == part.owner));
}

#[test]
fn unrelated_valid_extension_of_same_type_does_not_get_detached() {
    let mut archive = super::Archive::new(std::io::Cursor::new(EXCEL_SAMPLE)).unwrap();
    let parts = super::xlsx_parts::workbook_parts(&mut archive).unwrap();
    let relation = parts.relationships.values().find(|edge| edge.type_uri == Kind::Timeline.relationship(true)).unwrap();
    let extension = |id: &str| super::xml::parse(&format!(r#"<ext xmlns="{}" xmlns:x="{}" xmlns:r="{}">
        <x:timelineCacheRefs><x:timelineCacheRef r:id="{id}"/></x:timelineCacheRefs></ext>"#,
        super::xml::MAIN_NAMESPACE, super::X15, super::REL)).unwrap();
    let mut source = super::NativeSlicerSource::default();
    let mut budget = super::Budget { remaining: super::MAX_SOURCE_BYTES };
    super::collect_related(&mut archive, &mut budget, &mut source, &parts.workbook_path,
        &parts.relationships, &[extension(&relation.id), extension("missing")], None, &Default::default()).unwrap();
    assert_eq!(source.detached_extensions.into_iter().collect::<Vec<_>>(), vec![1]);
    assert_eq!(source.parts.len(), 1);
    assert_eq!(source.parts[0].detached, None);
}
