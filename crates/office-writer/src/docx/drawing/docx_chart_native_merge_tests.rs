//! Native Word chart edits must keep foreign XML and bind current XLSX data.

use std::io::{Cursor, Read};

use serde_json::{Value, json};
use zip::ZipArchive;

use office_io_common::conditional_format_xml::{self as xml, Element};
use office_io_common::document_custom_xml;
use office_io_common::document_drawing_package;
use office_io_common::sheet_shape;

use super::super::Projection;

fn author() -> Value {
    json!({
        "id":"word-chart", "type":"bar", "title":"Original title",
        "data":{"fields":["Region","Amount"],"records":[["North",10],["South",20]]},
        "categoryField":0, "valueFields":[1], "options":{},
        "legend":{"visible":true,"position":"bottom"},
        "geometry":{"width":300,"height":180,"matrix":{"a":1,"b":0,"c":0,"d":1,"e":0,"f":0}},
        "placement":{"anchor":{"paragraphId":"body","runId":"chart-run"},"wrappingStyle":"inline"}
    })
}

fn projection(author: &Value) -> Projection {
    super::super::projected_source(author).expect("fixture has a supported real chart")
}

fn source(projection: &Projection, baseline: &Value) -> Value {
    let root = super::chart_index(&projection.package, &projection.graphic)
        .expect("fixture has one root chart");
    json!({
        "version":1, "baseline":baseline, "graphicDataXml":projection.graphic.render(),
        "package":projection.package,
        "nativeChartXml":super::chart_xml(&projection.package.parts[root])
            .expect("fixture chart XML is readable")
    })
}

fn foreign_source() -> Value {
    let baseline = author();
    let mut native = projection(&baseline);
    let root =
        super::chart_index(&native.package, &native.graphic).expect("fixture has one root chart");
    let mut chart =
        xml::parse(&super::chart_xml(&native.package.parts[root]).expect("fixture chart XML"))
            .expect("fixture XML parses");
    chart.set_attr("vendorMark", "keep-root");
    let series = chart
        .children
        .iter_mut()
        .find(|node| node.name == "chart")
        .and_then(|node| {
            node.children
                .iter_mut()
                .find(|node| node.name == "plotArea")
        })
        .and_then(|node| {
            node.children
                .iter_mut()
                .find(|node| node.name.ends_with("Chart"))
        })
        .and_then(|node| node.children.iter_mut().find(|node| node.name == "ser"))
        .expect("fixture has a real chart series");
    let paint = xml::parse(&format!(
        "<c:spPr xmlns:c=\"{}\" xmlns:a=\"{}\"><a:gradFill rotWithShape=\"1\">\
        <a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"112233\"/></a:gs>\
        <a:gs pos=\"100000\"><a:srgbClr val=\"abcdef\"/></a:gs></a:gsLst>\
        <a:lin ang=\"5400000\" scaled=\"0\"/></a:gradFill></c:spPr>",
        super::super::CHART_NS,
        sheet_shape::MAIN_NS,
    ))
    .expect("foreign gradient is valid DrawingML");
    series.replace_children(|node| node.name == "spPr", vec![paint]);
    let extension = xml::parse(&format!(
        "<c:ext xmlns:c=\"{}\" uri=\"vendor-keep\"><vendor:settings \
        xmlns:vendor=\"urn:word-chart-vendor\" xmlns:r=\"{}\" \
        r:id=\"rIdVendor\" value=\"keep-extension\"/></c:ext>",
        super::super::CHART_NS,
        sheet_shape::REL_NS,
    ))
    .expect("foreign extension is valid XML");
    if let Some(list) = chart.children.iter_mut().find(|node| node.name == "extLst") {
        list.push(extension);
    } else {
        let mut list = Element::prefixed(super::super::CHART_NS, "c", "extLst");
        list.push(extension);
        chart.push(list);
    }
    native.package.parts[root].data_base64 =
        document_custom_xml::encode_resource(chart.render().as_bytes());
    native.package.parts[root]
        .relationships
        .push(document_drawing_package::Relationship {
            id: "rIdVendor".into(),
            kind: "urn:word-chart-vendor/resource".into(),
            target: "/word/charts/vendor-style.xml".into(),
            external: false,
        });
    native.package.parts.push(document_drawing_package::Part {
        part_name: "word/charts/vendor-style.xml".into(),
        content_type: "application/xml".into(),
        data_base64: document_custom_xml::encode_resource(b"<vendor>original</vendor>"),
        relationships: Vec::new(),
    });
    source(&native, &baseline)
}

fn root_xml(projection: &Projection) -> String {
    let root = super::chart_index(&projection.package, &projection.graphic)
        .expect("merged chart has one real root");
    super::chart_xml(&projection.package.parts[root]).expect("merged chart XML")
}

fn workbook(projection: &Projection) -> Vec<u8> {
    let root = super::chart_index(&projection.package, &projection.graphic)
        .expect("merged chart has one root");
    let chart = xml::parse(&root_xml(projection)).expect("merged chart is valid XML");
    let id = chart
        .children
        .iter()
        .find(|node| node.name == "externalData")
        .and_then(|node| node.attribute_ns(sheet_shape::REL_NS, "id"))
        .expect("merged chart has active workbook data");
    let relation = projection.package.parts[root]
        .relationships
        .iter()
        .find(|relation| relation.id == id)
        .expect("active workbook relationship exists");
    let target = document_custom_xml::resolve_target(
        &projection.package.parts[root].part_name,
        &relation.target,
    )
    .expect("active workbook has a valid OPC target");
    let part = projection
        .package
        .parts
        .iter()
        .find(|part| part.part_name == target)
        .expect("active workbook bytes exist");
    document_drawing_package::decode(&part.data_base64).expect("workbook bytes decode")
}

fn zip_text(bytes: &[u8], name: &str) -> String {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).expect("actual Office ZIP");
    let mut output = String::new();
    archive
        .by_name(name)
        .expect("Office part exists")
        .read_to_string(&mut output)
        .expect("Office XML is UTF-8");
    output
}

#[test]
fn edited_title_keeps_foreign_gradient_extensions_and_dependency_bytes() {
    let source = foreign_source();
    let original: document_drawing_package::Package =
        serde_json::from_value(source["package"].clone()).expect("original package");
    let mut current = author();
    current["title"] = json!("Edited title");
    let edited = super::merge(&current, &source).expect("native title edit");
    let xml = root_xml(&edited);
    assert!(
        xml.contains("Edited title"),
        "current title must be visible to Word"
    );
    assert!(
        !xml.contains("Original title"),
        "retired title must not remain in the chart"
    );
    assert!(
        xml.contains("gradFill"),
        "a title edit must preserve native gradient paint"
    );
    assert!(xml.contains("112233"), "retain the original gradient stops");
    assert!(
        xml.contains("keep-extension"),
        "retain unknown native extension content"
    );
    assert!(
        xml.contains("keep-root"),
        "retain unknown native root attributes"
    );
    assert_eq!(
        edited.package.parts.len(),
        original.parts.len(),
        "a title change does not add a replacement workbook"
    );
    let root_before =
        super::chart_index(&original, &edited.graphic).expect("native chart before edit");
    let root_after =
        super::chart_index(&edited.package, &edited.graphic).expect("native chart after edit");
    assert_eq!(
        edited.package.parts[root_after].relationships.len(),
        original.parts[root_before].relationships.len(),
        "chart keeps the active workbook relation"
    );
    for part in original
        .parts
        .iter()
        .filter(|part| part.content_type != super::super::CHART_MIME)
    {
        let retained = edited
            .package
            .parts
            .iter()
            .find(|item| item.part_name == part.part_name)
            .expect("every original non-chart dependency remains available");
        assert_eq!(
            retained.data_base64, part.data_base64,
            "preserve original dependency bytes"
        );
        assert_eq!(retained.relationships.len(), part.relationships.len());
    }
}

#[test]
fn edited_data_updates_native_cache_and_the_active_real_workbook() {
    let source = foreign_source();
    let mut current = author();
    current["data"]["records"][0][1] = json!(9876);
    let edited = super::merge(&current, &source).expect("native data edit");
    let chart = root_xml(&edited);
    assert!(
        chart.contains(">9876<"),
        "Word's native numeric cache must have edited data"
    );
    assert!(
        chart.contains("gradFill"),
        "data edits must retain native series paint"
    );
    let cells = zip_text(&workbook(&edited), "xl/worksheets/sheet1.xml");
    assert!(
        cells.contains(">9876<"),
        "the active externalData XLSX must own edited values"
    );
    edited
        .package
        .validate()
        .expect("edited dependency graph stays complete");
}

#[test]
fn native_chart_workbook_contains_grid_formula_types_and_number_formats() {
    let mut current = author();
    current["data"] = json!({
        "fields":["Date","Amount"],
        "records":[[1,0.5],[null,null],[3,true]],
        "formattedRecords":[["1904-01-02","50.00%"],[null,null],["1904-01-04",null]],
        "date1904":true,
        "cells":{
            "1:0":{"numberFormat":"yyyy-mm-dd"},
            "1:1":{"formula":"=1/2","cachedDataType":"number","numberFormat":"0.00%"},
            "3:1":{"formula":"=TRUE()","cachedDataType":"boolean"}
        }
    });
    let binary = workbook(&projection(&current));
    let cells = zip_text(&binary, "xl/worksheets/sheet1.xml");
    let styles = zip_text(&binary, "xl/styles.xml");
    let properties = zip_text(&binary, "xl/workbook.xml");
    assert!(
        properties.contains("date1904=\"1\""),
        "the raw serial date system is retained"
    );
    assert!(
        cells.contains("<f>1/2</f><v>0.5</v>"),
        "the edit keeps both a real Excel formula and its numeric cache"
    );
    assert!(
        cells.contains("<c r=\"B4\" t=\"b\"><f>TRUE()</f><v>1</v></c>"),
        "formula cache remains a native boolean"
    );
    assert!(
        !cells.contains("<c r=\"B3\""),
        "an empty data record stays sparse"
    );
    assert!(
        styles.contains("formatCode=\"yyyy-mm-dd\"") && styles.contains("formatCode=\"0.00%\""),
        "Excel receives native number formats"
    );
}

#[test]
fn untouched_replay_keeps_exact_native_package_and_chart_xml() {
    let source = foreign_source();
    let replayed = super::replay(&source).expect("valid unchanged source");
    assert_eq!(
        root_xml(&replayed),
        source["nativeChartXml"].as_str().expect("native source")
    );
    assert_eq!(
        serde_json::to_value(&replayed.package).expect("package JSON"),
        source["package"]
    );
    assert!(
        replayed.warnings.is_empty(),
        "untouched replay does not invent projection warnings"
    );
}

#[test]
fn claimed_xml_must_match_the_actual_native_part_before_replay_or_edit() {
    let mut source = foreign_source();
    source["nativeChartXml"] = json!(
        source["nativeChartXml"]
            .as_str()
            .expect("source XML")
            .replace("keep-root", "forged-root")
    );
    assert!(
        super::replay(&source).is_err(),
        "unchanged author cannot bypass source verification"
    );
    let mut current = author();
    current["title"] = json!("Edited");
    assert!(
        super::merge(&current, &source).is_err(),
        "edited author cannot use unrelated XML"
    );
}

#[test]
fn graphical_reference_selects_its_relationship_instead_of_the_first_chart() {
    let baseline = author();
    let mut native = projection(&baseline);
    let root = super::chart_index(&native.package, &native.graphic).expect("root chart");
    let mut decoy = native.package.parts[root].clone();
    decoy.part_name = "word/charts/decoy.xml".into();
    let mut decoy_xml = xml::parse(&super::chart_xml(&decoy).expect("chart XML")).expect("XML");
    decoy_xml.set_attr("marker", "wrong-first-chart");
    decoy.data_base64 = document_custom_xml::encode_resource(decoy_xml.render().as_bytes());
    native.package.parts.push(decoy);
    native.package.relationships.insert(
        0,
        document_drawing_package::Relationship {
            id: "rIdDecoy".into(),
            kind: format!("{}/chart", sheet_shape::REL_NS),
            target: "/word/charts/decoy.xml".into(),
            external: false,
        },
    );
    let source = source(&native, &baseline);
    let mut current = baseline;
    current["title"] = json!("Correct referenced chart");
    let edited = super::merge(&current, &source).expect("edit referenced chart");
    assert!(root_xml(&edited).contains("Correct referenced chart"));
    assert!(!root_xml(&edited).contains("wrong-first-chart"));
    let decoy = edited
        .package
        .parts
        .iter()
        .find(|part| part.part_name == "word/charts/decoy.xml")
        .expect("unrelated chart remains retained");
    assert!(
        super::chart_xml(decoy)
            .expect("decoy XML")
            .contains("wrong-first-chart")
    );
}

#[test]
fn wrong_relationship_type_and_competing_chart_references_are_rejected() {
    let mut source = foreign_source();
    source["package"]["relationships"][0]["kind"] = json!(format!("{}/image", sheet_shape::REL_NS));
    assert!(
        super::replay(&source).is_err(),
        "a chart must never resolve an image relationship"
    );
    let mut source = foreign_source();
    source["graphicDataXml"] = json!(
        source["graphicDataXml"]
            .as_str()
            .expect("graphic XML")
            .replace(
                "</a:graphicData>",
                "<c:chart r:id=\"rIdDocumentChart\"/></a:graphicData>"
            )
    );
    assert!(
        super::replay(&source).is_err(),
        "a single chart author must have one physical chart"
    );
}

#[test]
fn edited_docx_contains_the_preserved_chart_and_its_current_embedded_xlsx() {
    let mut current = author();
    current["title"] = json!("Actual Word edit");
    current["data"]["records"][1][1] = json!(4321);
    current["metadata"] = json!({"officeDocumentChartSource":foreign_source()});
    let document = json!({
        "kind":"document","id":"doc","name":"Native chart edit",
        "page":{"width":816,"height":1056,"marginTop":72,"marginBottom":72,"marginLeft":72,"marginRight":72},
        "blocks":[{"id":"body","type":"paragraph","style":{"align":"left","lineHeight":1.5},
            "runs":[{"id":"chart-run","text":"\u{fffc}",
                "metadata":{"chartAtom":{"version":1,"chartId":"word-chart","runId":"chart-run"}}}]}],
        "charts":[current]
    });
    let (bytes, _) = crate::export_docx_bytes(&document.to_string()).expect("real DOCX export");
    let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).expect("DOCX is an OPC ZIP");
    let names = (0..archive.len())
        .map(|index| {
            archive
                .by_index(index)
                .expect("ZIP entry")
                .name()
                .expect("entry name")
                .into_owned()
        })
        .collect::<Vec<_>>();
    let mut found_chart = false;
    let mut active_workbook = None;
    for name in &names {
        let mut part = archive.by_name(name).expect("ZIP part");
        if name.ends_with(".xml") && name.contains("chart") && !name.contains("_rels") {
            let mut text = String::new();
            part.read_to_string(&mut text).expect("chart XML");
            if text.contains("Actual Word edit") {
                assert!(text.contains("keep-extension"));
                assert!(text.contains("gradFill"));
                let relationships = zip_text(&bytes, &document_custom_xml::relationship_part(name));
                let root = xml::parse(&text).expect("written chart XML");
                let id = root
                    .children
                    .iter()
                    .find(|node| node.name == "externalData")
                    .and_then(|node| node.attribute_ns(sheet_shape::REL_NS, "id"))
                    .expect("active workbook association");
                let relations = document_custom_xml::relationships(&relationships).unwrap();
                let mut bindings = relations.iter().filter(|relation| relation.id == id);
                let binding = bindings.next().expect("active relation");
                assert!(bindings.next().is_none());
                assert!(!binding.external);
                assert!(document_custom_xml::relationship_is(
                    &binding.kind,
                    "package"
                ));
                let path = document_custom_xml::resolve_target(name, &binding.target).unwrap();
                assert!(active_workbook.replace(path).is_none());
                let vendor = document_custom_xml::relationships(&relationships)
                    .expect("written chart relationship graph")
                    .into_iter()
                    .find(|relationship| relationship.id == "rIdVendor")
                    .expect("retained extension still owns its original relationship ID");
                assert!(
                    !vendor.external,
                    "the retained extension is backed by an actual DOCX part",
                );
                let target = document_custom_xml::resolve_target(name, &vendor.target)
                    .expect("rebound dependency target");
                assert_eq!(zip_text(&bytes, &target), "<vendor>original</vendor>");
                found_chart = true;
            }
        }
    }
    let target = active_workbook.expect("edited chart must reference its current workbook");
    let mut data = Vec::new();
    archive
        .by_name(&target)
        .unwrap()
        .read_to_end(&mut data)
        .unwrap();
    let found_workbook = zip_text(&data, "xl/worksheets/sheet1.xml").contains(">4321<");
    assert!(
        found_chart,
        "actual DOCX must contain the edited native chart with retained extensions"
    );
    assert!(
        found_workbook,
        "actual DOCX must contain an editable current data workbook"
    );
}

#[test]
fn successive_edits_reuse_only_the_exclusive_generated_workbook() {
    let baseline = author();
    let mut first = projection(&baseline);
    let root = super::chart_index(&first.package, &first.graphic).unwrap();
    let xml = xml::parse(&root_xml(&first)).unwrap();
    let (index, _) = super::reusable_workbook(&first.package, root, &xml, &first.package).unwrap();
    let path = first.package.parts[index].part_name.clone();
    let mut current = baseline.clone();
    current["data"]["records"][1][1] = json!(812);
    let second = super::merge(&current, &source(&first, &baseline)).unwrap();
    assert_eq!(second.package.parts.len(), first.package.parts.len());
    assert_eq!(second.package.parts[index].part_name, path);
    assert!(zip_text(&workbook(&second), "xl/worksheets/sheet1.xml").contains(">812<"));
    let mut next = current.clone();
    next["data"]["records"][1][1] = json!(916);
    let third = super::merge(&next, &source(&second, &current)).unwrap();
    assert_eq!(third.package.parts.len(), first.package.parts.len());
    assert!(zip_text(&workbook(&third), "xl/worksheets/sheet1.xml").contains(">916<"));

    let original = first.package.parts[index].data_base64.clone();
    first.package.parts[root]
        .relationships
        .push(document_drawing_package::Relationship {
            id: "rIdOtherOwner".into(),
            kind: format!("{}/package", sheet_shape::REL_NS),
            target: format!("/{path}"),
            external: false,
        });
    let isolated = super::merge(&current, &source(&first, &baseline)).unwrap();
    assert_eq!(isolated.package.parts.len(), first.package.parts.len() + 1);
    assert_eq!(isolated.package.parts[index].data_base64, original);
    assert!(zip_text(&workbook(&isolated), "xl/worksheets/sheet1.xml").contains(">812<"));
}

#[test]
fn edited_by_another_application_keeps_original_bytes_even_with_generated_name() {
    let baseline = author();
    let mut first = projection(&baseline);
    let index = first
        .package
        .parts
        .iter()
        .position(|part| part.part_name == "word/documentChartData.xlsx")
        .unwrap();
    let mut foreign = baseline.clone();
    foreign["data"]["records"][1][1] = json!(517);
    let bytes = workbook(&projection(&foreign));
    first.package.parts[index].data_base64 = document_custom_xml::encode_resource(&bytes);
    let mut current = baseline.clone();
    current["data"]["records"][1][1] = json!(618);
    let result = super::merge(&current, &source(&first, &baseline)).unwrap();
    assert_eq!(result.package.parts.len(), first.package.parts.len() + 1);
    assert_eq!(
        document_drawing_package::decode(&result.package.parts[index].data_base64).unwrap(),
        bytes
    );
    assert!(zip_text(&workbook(&result), "xl/worksheets/sheet1.xml").contains(">618<"));
}

#[test]
fn chart_replay_and_merge_require_the_claimed_workbook_to_be_active() {
    let baseline = author();
    let mut native = projection(&baseline);
    let mut value = source(&native, &baseline);
    assert!(super::replay(&value).is_ok());
    value["embeddedWorkbookPartName"] = json!("word/documentChartData.xlsx");
    assert!(super::replay(&value).is_ok());
    value["embeddedWorkbookPartName"] = json!("word/retired.xlsx");
    assert!(super::replay(&value).is_err());
    let mut edited = baseline.clone();
    edited["data"]["records"][0][1] = json!(105);
    assert!(super::merge(&edited, &value).is_err());
    let root = super::chart_index(&native.package, &native.graphic).unwrap();
    let part = &mut native.package.parts[root];
    let mut chart = xml::parse(&super::chart_xml(part).unwrap()).unwrap();
    let owner = chart
        .children
        .iter()
        .find(|child| child.name == "externalData")
        .unwrap()
        .clone();
    chart.push(owner);
    part.data_base64 = document_custom_xml::encode_resource(chart.render().as_bytes());
    assert!(super::replay(&source(&native, &baseline)).is_err());
}

#[test]
fn workbook_id_must_match_even_if_the_path_still_exists() {
    let baseline = author();
    let native = projection(&baseline);
    let root = super::chart_index(&native.package, &native.graphic).unwrap();
    let part = &native.package.parts[root];
    let chart = xml::parse(&super::chart_xml(part).unwrap()).unwrap();
    let mut value = source(&native, &baseline);
    let relation = part
        .relationships
        .iter()
        .find(|entry| document_custom_xml::relationship_is(&entry.kind, "package"))
        .unwrap();
    value["embeddedWorkbookPartName"] =
        json!(document_custom_xml::resolve_target(&part.part_name, &relation.target).unwrap());
    value["embeddedWorkbookRelationshipId"] = json!(relation.id);
    assert!(super::validate_workbook_owner(&value, &chart, part).is_ok());
    value["embeddedWorkbookRelationshipId"] = json!("retired");
    assert!(super::validate_workbook_owner(&value, &chart, part).is_err());
}

#[test]
fn linked_refresh_only_changes_chart_caches_and_requires_the_original_link() {
    let baseline = author();
    let mut native = projection(&baseline);
    let root = super::chart_index(&native.package, &native.graphic).unwrap();
    let old = xml::parse(&root_xml(&native)).unwrap();
    let (book, id) =
        super::reusable_workbook(&native.package, root, &old, &native.package).unwrap();
    let target = "https://office.example.test/data/Metrics.xlsx";
    let relation = native.package.parts[root]
        .relationships
        .iter_mut()
        .find(|entry| entry.id == id)
        .expect("chart package relationship");
    relation.external = true;
    relation.target = target.into();
    native.package.parts.remove(book);
    let mut edited = baseline.clone();
    edited["data"]["records"][1][1] = json!(916);
    let mut value = source(&native, &baseline);
    value["linkedWorkbookRelationshipId"] = json!(id);
    value["linkedWorkbookRefresh"] = json!({
        "version": 1, "relationshipId": id, "target": target, "data": edited["data"]
    });
    let result = super::merge(&edited, &value).expect("refresh linked chart");
    let updated = root_xml(&result);
    assert!(
        updated.contains(">916<"),
        "the native cache must contain the new value"
    );
    let formulas = |node: &xml::Element| {
        node.descendants("f")
            .iter()
            .map(|entry| entry.text.clone())
            .collect::<Vec<_>>()
    };
    assert_eq!(
        formulas(&old),
        formulas(&xml::parse(&updated).unwrap()),
        "keep external formulas"
    );
    assert_eq!(
        result.package.parts.len(),
        native.package.parts.len(),
        "no extra embedded workbook"
    );
    assert!(
        result
            .package
            .parts
            .iter()
            .flat_map(|part| &part.relationships)
            .any(|edge| edge.id == id && edge.external && edge.target == target),
        "keep the original link"
    );
    value["linkedWorkbookRefresh"]["target"] = json!("https://office.example.test/other.xlsx");
    assert!(
        super::merge(&edited, &value).is_err(),
        "reject a changed target"
    );
}

#[test]
fn direct_workbook_edit_keeps_the_native_sheet_formula_and_current_xlsx() {
    let baseline = author();
    let mut native = projection(&baseline);
    let root = super::chart_index(&native.package, &native.graphic).unwrap();
    let old = root_xml(&native);
    let xml = xml::parse(&old).unwrap();
    let (book, id) =
        super::reusable_workbook(&native.package, root, &xml, &native.package).unwrap();
    let mut edited = baseline.clone();
    edited["data"]["records"][1][1] = json!(915);
    let bytes = workbook(&projection(&edited));
    native.package.parts[book].data_base64 = document_custom_xml::encode_resource(&bytes);
    let mut source = source(&native, &baseline);
    source["embeddedWorkbookPartName"] = json!(native.package.parts[book].part_name);
    source["embeddedWorkbookRelationshipId"] = json!(id);
    source["embeddedWorkbookEdit"] =
        json!({"version":1,"partName":source["embeddedWorkbookPartName"],"data":edited["data"]});
    let result = super::merge(&edited, &source).unwrap();
    assert_eq!(result.package.parts.len(), native.package.parts.len());
    assert_eq!(workbook(&result), bytes);
    let updated = root_xml(&result);
    assert!(updated.contains(">915<"));
    // Compare decoded formula text. Sheet quotes may be rendered as XML entities.
    let formulas = |root: &xml::Element| {
        root.descendants("f")
            .into_iter()
            .filter(|node| node.is(super::super::CHART_NS, "f"))
            .map(|node| node.text.clone())
            .collect::<Vec<_>>()
    };
    let expected = formulas(&xml);
    assert!(!expected.is_empty());
    assert_eq!(formulas(&xml::parse(&updated).unwrap()), expected);
    let mut shared = source.clone();
    let mut alias = shared["package"]["parts"][root]["relationships"]
        .as_array()
        .unwrap()
        .iter()
        .find(|relation| relation["id"] == id)
        .unwrap()
        .clone();
    alias["id"] = json!("aliasWorkbook");
    shared["package"]["parts"][root]["relationships"]
        .as_array_mut()
        .unwrap()
        .push(alias);
    assert!(super::merge(&edited, &shared).is_err());
    source["embeddedWorkbookEdit"]["partName"] = json!("word/stale.xlsx");
    assert!(super::merge(&edited, &source).is_err());
}

#[test]
fn embedded_sheet_rename_without_value_changes_updates_native_formula() {
    let baseline = author();
    let projection = projection(&baseline);
    let root = super::chart_index(&projection.package, &projection.graphic).unwrap();
    let chart = xml::parse(&root_xml(&projection)).unwrap();
    let (book, id) =
        super::reusable_workbook(&projection.package, root, &chart, &projection.package).unwrap();
    let mut source = source(&projection, &baseline);
    let original = chart
        .descendants("f")
        .into_iter()
        .find(|node| node.is(super::super::CHART_NS, "f") && node.text.contains('!'))
        .unwrap()
        .text
        .clone();
    let suffix = original.split_once('!').unwrap().1;
    let renamed = format!("'Q1 O''Brien'!{suffix}");
    source["embeddedWorkbookPartName"] = json!(projection.package.parts[book].part_name);
    source["embeddedWorkbookRelationshipId"] = json!(id);
    source["dataReferences"] = json!([{"formula":renamed}]);
    source["embeddedWorkbookEdit"] = json!({"version":1,"partName":source["embeddedWorkbookPartName"],
        "data":baseline["data"],"formulaRenames":[{"original":original,"formula":renamed}]});
    let edited = super::merge(&baseline, &source).unwrap();
    let parsed = xml::parse(&root_xml(&edited)).unwrap();
    assert!(
        parsed
            .descendants("f")
            .iter()
            .any(|node| node.text == renamed)
    );
    assert_eq!(workbook(&edited), workbook(&projection));
    for invalid in [
        format!("'[Other.xlsx]Sheet'!{suffix}"),
        format!("'Data'!{suffix}+1"),
        "'Data'!$A$9999".into(),
    ] {
        source["dataReferences"][0]["formula"] = json!(invalid);
        source["embeddedWorkbookEdit"]["formulaRenames"][0]["formula"] = json!(invalid);
        assert!(super::merge(&baseline, &source).is_err());
    }
}
