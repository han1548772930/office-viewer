//! Real DOCX writer -> Duke-backed parser drafts for unified validation.
//! These have been written but have not been run or independently opened in Office.
use std::io::{Cursor, Read, Write};

use office_io_common::document_table_source::{
    TABLE_SOURCE_NAMESPACE, TABLE_SOURCE_PART, WORD_NAMESPACE,
};
use serde_json::{Value, json};
use zip::{ZipArchive, ZipWriter, write::SimpleFileOptions};

use crate::{
    document_format_sidecar::{Element, parse_xml},
    parser::parse_office_bytes,
};

fn cell(id: &str, text: &str) -> Value {
    json!({"id":id,"columnIndex":0,"rowSpan":1,"colSpan":1,"style":{},"blocks":[
        {"id":format!("{id}-paragraph"),"type":"paragraph","runs":[{"text":text}],"metadata":{}}
    ]})
}

fn model() -> Value {
    let mut merged = cell("stable-merged-cell", "Anchor");
    merged["rowSpan"] = json!(2);
    merged["style"] = json!({"fill":"#fff2cc","selectedDropdownOptionId":"chosen","authorCellSetting":{"value":7}});
    json!({"kind":"document","name":"Native tables","blocks":[{"id":"stable-table","type":"table","runs":[],"metadata":{
        "table":{"columnWidths":[60.25],"headerRowCount":0,"titleRow":false,
            "columnTypes":{"0":{"type":"dropdown","dropdownOptions":[{"id":"chosen","label":"Anchor","color":"#ff0000"}]}},
            "style":{"align":"center","indent":4.5,"layout":"fixed","authorTableSetting":"retained"},
            "rows":[{"id":"stable-first","height":31.25,"heightRule":"exact","allowSplit":false,"cells":[merged]},
                {"id":"stable-covered","heightRule":"auto","allowSplit":true,"cells":[]}]}
    }}]})
}

fn export(model: &Value) -> Vec<u8> {
    let (bytes, warnings) = office_writer::export_docx_bytes(&model.to_string()).unwrap();
    assert!(warnings.is_empty(), "{warnings:?}");
    bytes
}

fn reopen(bytes: &[u8]) -> Value {
    serde_json::to_value(parse_office_bytes(bytes, "native-tables.docx").unwrap()).unwrap()
}

fn part(bytes: &[u8], path: &str) -> String {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut xml = String::new();
    archive
        .by_name(path)
        .unwrap()
        .read_to_string(&mut xml)
        .unwrap();
    xml
}

fn rewrite_part(bytes: &[u8], path: &str, xml: &str) -> Vec<u8> {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let mut found = false;
    for index in 0..archive.len() {
        let mut source = archive.by_index(index).unwrap();
        let name = source.name().unwrap().into_owned();
        writer
            .start_file(&name, SimpleFileOptions::default())
            .unwrap();
        if name == path {
            found = true;
            writer.write_all(xml.as_bytes()).unwrap();
        } else {
            std::io::copy(&mut source, &mut writer).unwrap();
        }
    }
    assert!(found);
    writer.finish().unwrap().into_inner()
}

fn tables(envelope: &Value) -> Vec<&Value> {
    envelope["payload"]["data"]["blocks"]
        .as_array()
        .unwrap()
        .iter()
        .filter(|block| block["type"] == "table")
        .collect()
}

fn native_table(xml: &str) -> Element {
    let mut root = parse_xml(xml).unwrap();
    let body = root
        .children
        .iter_mut()
        .find(|node| node.name == "body")
        .unwrap();
    let index = body
        .children
        .iter()
        .position(|node| node.name == "tbl")
        .unwrap();
    body.children.remove(index)
}

#[test]
fn native_inserted_rows_are_independent_marks_and_removed_rows_do_not_shift_live_properties() {
    let mut document = model();
    let table = &mut document["blocks"][0]["metadata"]["table"];
    table["rows"] = json!([
        {"id":"row-a","height":24,"heightRule":"exact","cells":[cell("a","Earlier")]},
        {"id":"row-b","height":40,"heightRule":"exact","cells":[cell("b","Inserted")]},
        {"id":"row-c","height":34,"heightRule":"atLeast","cells":[cell("c","Later")]},
    ]);
    document["metadata"]["documentRevisions"] = json!({"version":1,"tracking":true,"changes":[],"unresolved":[],
        "tableRows":[{"id":"row-revision","kind":"insertion","tableId":"stable-table","rowId":"row-b",
            "author":"Row author","sourceAuthorId":"native&author"}]
    });
    let bytes = export(&document);
    let xml = part(&bytes, "word/document.xml");
    let table = native_table(&xml);
    let rows: Vec<_> = table
        .children
        .iter()
        .filter(|row| row.name == "tr")
        .collect();
    let marker = rows[1]
        .child("trPr")
        .and_then(|properties| properties.child("ins"))
        .expect("actual row marker");
    assert_eq!(marker.attribute("author"), Some("Row author"));
    assert_eq!(marker.attribute("oouserid"), Some("native&author"));
    let envelope = reopen(&bytes);
    let parsed = tables(&envelope);
    let details = &parsed[0]["details"]["nativeTableProperties"]["rows"];
    let proof = &details[1]["insertionRevision"];
    assert_eq!(proof["sourceAuthorId"], "native&author");
    let records = envelope["payload"]["data"]["documentRevisions"]["revisions"]
        .as_array()
        .expect("native revision records");
    assert_eq!(records.len(), 1, "a row revision has its own native scope");
    assert_eq!(records[0]["scope"], "table_row");
    assert_eq!(records[0]["sourceId"], proof["sourceId"]);
    assert!(
        records[0]["sourceRefs"][0]["nodeId"]
            .as_str()
            .is_some_and(|id| id.ends_with("/row/1/cell/0"))
    );
    assert!(
        details[1]["nativeProperties"]["propertiesXml"]
            .as_str()
            .is_some_and(|xml| !xml.contains("<w:ins"))
    );

    let edited = xml.replacen(
        "</w:trPr>",
        r#"<w:del w:id="80" w:author="Previous author"/></w:trPr>"#,
        1,
    );
    let reopened = reopen(&rewrite_part(&bytes, "word/document.xml", &edited));
    let parsed = tables(&reopened);
    let details = &parsed[0]["details"];
    assert_eq!(
        details["rowCount"], 2,
        "the active row count excludes the archived first row"
    );
    assert_eq!(
        details["nativeTableProperties"]["rows"]
            .as_array()
            .expect("live row sources")
            .len(),
        2
    );
    assert_eq!(
        details["nativeTableProperties"]["rows"][0]["insertionRevision"]["sourceAuthorId"],
        "native&author"
    );
    assert_eq!(
        details["officeTable"]["topologyMatches"], false,
        "pre-deletion authored indices are stale"
    );
    let records = reopened["payload"]["data"]["documentRevisions"]["revisions"]
        .as_array()
        .expect("pending native rows");
    assert!(
        records.iter().any(|record| record["kind"] == "deletion"
            && record["sourceIndex"] == 0
            && record["content"].is_array()),
        "the deleted row's native content remains in the review record"
    );
}

#[test]
fn pending_deleted_row_is_written_at_its_original_boundary_and_reopens_with_live_ids() {
    let mut document = model();
    document["blocks"][0]["metadata"]["table"]["rows"] = json!([
        {"id":"kept-first","height":24,"heightRule":"exact","cells":[cell("first","First")]},
        {"id":"kept-last","height":36,"heightRule":"atLeast","cells":[cell("last","Last")]},
    ]);
    document["metadata"]["documentRevisions"] = json!({
        "version":1,"tracking":true,"changes":[],"unresolved":[],
        "tableRows":[{"id":"row-removed","kind":"deletion","tableId":"stable-table","rowId":"retired",
            "beforeRowId":"kept-last","header":false,"author":"Previous editor","sourceAuthorId":"native&editor",
            "row":{"id":"retired","height":42,"heightRule":"exact","cells":[cell("retired-cell","Restorable")]}}]
    });
    let bytes = export(&document);
    let xml = part(&bytes, "word/document.xml");
    let table = native_table(&xml);
    let rows: Vec<_> = table
        .children
        .iter()
        .filter(|row| row.name == "tr")
        .collect();
    assert_eq!(rows.len(), 3, "pending deletion retains its physical row");
    let properties = rows[1].child("trPr").expect("physical row properties");
    assert_eq!(
        properties
            .child("del")
            .and_then(|marker| marker.attribute("oouserid")),
        Some("native&editor")
    );
    assert_eq!(
        properties
            .child("trHeight")
            .and_then(|height| height.attribute("val")),
        Some("630")
    );
    assert!(
        xml.contains(">Restorable</w:t>"),
        "a row mark owns ordinary cell text"
    );

    let envelope = reopen(&bytes);
    let blocks = tables(&envelope);
    let details = &blocks[0]["details"];
    assert_eq!(details["rowCount"], 2);
    assert_eq!(details["officeTable"]["nativeMatches"], true);
    assert_eq!(details["officeTable"]["data"]["rows"][1]["id"], "kept-last");
    let archive = &details["nativeTableProperties"]["deletedRows"][0];
    assert_eq!(archive["sourceIndex"], 1);
    assert_eq!(archive["beforeIndex"], 1);
    assert_eq!(archive["marker"]["sourceAuthorId"], "native&editor");
    assert_eq!(archive["cellTexts"], json!([["Restorable"]]));
    assert_eq!(
        envelope["payload"]["data"]["documentRevisions"]["revisions"][0]["sourceId"],
        archive["marker"]["sourceId"]
    );
}

#[test]
fn table_format_revision_preserves_the_prior_direct_properties_as_native_xml() {
    let mut document = model();
    document["metadata"]["documentRevisions"] = json!({"version":1,"tracking":true,"changes":[],"unresolved":[],
        "tableFormats":[{"id":"table-format","kind":"formatting","tableId":"stable-table","author":"Format editor",
            "sourceAuthorId":"native&format","before":{"align":"right","indent":12,"layout":"fixed","fill":"#ffeecc"}}]
    });
    let bytes = export(&document);
    let xml = part(&bytes, "word/document.xml");
    let table = native_table(&xml);
    let properties = table.child("tblPr").expect("current table properties");
    let marker = properties
        .child("tblPrChange")
        .expect("an actual native table property revision");
    assert_eq!(marker.attribute("author"), Some("Format editor"));
    assert_eq!(marker.attribute("oouserid"), Some("native&format"));
    let old = marker.child("tblPr").expect("native old table properties");
    assert_eq!(
        old.child("jc").and_then(|value| value.attribute("val")),
        Some("right")
    );
    assert_eq!(
        old.child("shd").and_then(|value| value.attribute("fill")),
        Some("FFEECC")
    );
    assert_eq!(
        properties
            .child("jc")
            .and_then(|value| value.attribute("val")),
        Some("center")
    );
    let envelope = reopen(&bytes);
    let records = &envelope["payload"]["data"]["documentRevisions"]["revisions"];
    let proof = &tables(&envelope)[0]["details"]["nativeTableProperties"]["formatRevision"];
    assert_eq!(records[0]["scope"], "table");
    assert_eq!(records[0]["sourceId"], proof["sourceId"]);
    assert_eq!(records[0]["properties"], proof["properties"]);
    assert_eq!(proof["prior"]["style"]["alignment"], "right");
    assert_eq!(proof["prior"]["backgroundColor"], "FFEECC");
}

#[test]
fn floating_table_positions_reopen_from_real_word_properties() {
    let mut document = model();
    let style = &mut document["blocks"][0]["metadata"]["table"]["style"];
    let positioning = json!({
        "horizontal": { "anchor": "page", "align": "inside" },
        "vertical": { "anchor": "margin", "offset": 0.0 },
        "distances": { "top": 4.0, "right": 8.0, "bottom": 12.0, "left": 16.0 },
        "allowOverlap": false,
    });
    style["positioning"] = positioning.clone();
    let bytes = export(&document);
    let table = native_table(&part(&bytes, "word/document.xml"));
    let properties = table.child("tblPr").expect("author table properties");
    let anchor = properties.child("tblpPr").expect("actual floating anchor");
    assert_eq!(anchor.attribute("tblpXSpec"), Some("inside"));
    assert_eq!(anchor.attribute("tblpY"), Some("0"));
    assert_eq!(anchor.attribute("leftFromText"), Some("240"));
    assert_eq!(
        properties
            .child("tblOverlap")
            .and_then(|node| node.attribute("val")),
        Some("never")
    );
    let envelope = reopen(&bytes);
    assert_eq!(
        tables(&envelope)[0]["details"]["nativeTableProperties"]["positioning"],
        positioning
    );
}

fn without_bookmarks(xml: &str) -> String {
    let tree = parse_xml(xml).unwrap();
    fn collect(node: &Element, ranges: &mut Vec<(usize, usize)>) {
        if matches!(node.name.as_str(), "bookmarkStart" | "bookmarkEnd") {
            ranges.push((node.start, node.end));
        } else {
            for child in &node.children {
                collect(child, ranges);
            }
        }
    }
    let mut ranges = Vec::new();
    collect(&tree, &mut ranges);
    ranges.sort_unstable_by(|left, right| right.0.cmp(&left.0));
    let mut result = xml.to_owned();
    for (start, end) in ranges {
        result.replace_range(start..end, "");
    }
    result
}

#[test]
fn native_cell_sdt_stays_around_the_physical_cell_and_restores_its_editable_blocks() {
    let mut document = model();
    let table = &mut document["blocks"][0]["metadata"]["table"];
    table["rows"] = json!([{"id":"ordinary-row","cells":[cell("cell-owner", "Cell text")]}]);
    document["contentControls"] = json!([{
        "id":"cell-control","type":"richText","placement":"block",
        "blockRange":{"blockIds":["cell-owner-paragraph"]},"blockId":"cell-owner-paragraph",
        "startOffset":0,"endOffset":9,"alias":"Editable cell","metadata":{"nativeTableCellControl":true}
    }]);
    let bytes = export(&document);
    let body = parse_xml(&part(&bytes, "word/document.xml"))
        .expect("written native story must be valid XML");
    let row = body
        .child("body")
        .and_then(|body| body.child("tbl"))
        .and_then(|table| table.child("tr"))
        .expect("ordinary table row must remain present");
    assert!(
        row.child("tc").is_none(),
        "the real tc must be owned by the SDT"
    );
    let control = row
        .child("sdt")
        .and_then(|sdt| sdt.child("sdtContent"))
        .and_then(|content| content.child("tc"))
        .expect("real cell-level SDT must enclose one native tc");
    assert!(
        control.child("p").is_some(),
        "the real cell text must remain editable"
    );
    let reopened = reopen(&bytes);
    let result = &reopened["payload"]["data"]["nativeContentControls"][0];
    assert_eq!(
        result["properties"]["metadata"]["nativeTableCellControl"],
        true
    );
    assert_eq!(result["blockIds"].as_array().map(Vec::len), Some(1));
}

#[test]
fn blank_physical_continuation_under_an_sdt_retains_a_real_edit_anchor() {
    let mut document = model();
    let owner = &mut document["blocks"][0]["metadata"]["table"]["rows"][0]["cells"][0];
    owner["style"]["nativeContinuationContent"] = json!({"1":{
        "version":1,"ownerCellId":"stable-merged-cell","rowId":"stable-covered","colSpan":1,
        "blocks":[{"id":"blank-continuation","type":"paragraph","runs":[{"text":""}]}]
    }});
    document["contentControls"] = json!([{
        "id":"continuation-sdt","type":"richText","placement":"block",
        "blockRange":{"blockIds":["blank-continuation"]},"blockId":"blank-continuation",
        "startOffset":0,"endOffset":0,"metadata":{"nativeTableCellControl":true}
    }]);
    let bytes = export(&document);
    let table = native_table(&part(&bytes, "word/document.xml"));
    let continued = table
        .children
        .iter()
        .filter(|child| child.name == "tr")
        .nth(1)
        .and_then(|row| row.child("sdt"))
        .and_then(|sdt| sdt.child("sdtContent"))
        .and_then(|sdt| sdt.child("tc"))
        .expect("the second physical tc is still wrapped");
    assert!(
        continued
            .child("tcPr")
            .and_then(|properties| properties.child("vMerge"))
            .is_some(),
        "the second physical tc must retain the vertical merge"
    );
    let reopened = reopen(&bytes);
    let raw = &reopened["payload"]["data"];
    let control = &raw["nativeContentControls"][0];
    assert_eq!(control["id"], "continuation-sdt");
    let block_id = control["blockIds"][0]
        .as_str()
        .expect("the SDT must identify its actual blank paragraph");
    let paragraph = tables(&reopened)[0]["children"]
        .as_array()
        .expect("reopened table cells")
        .iter()
        .filter_map(|cell| cell["children"].as_array())
        .flatten()
        .find(|paragraph| paragraph["id"] == block_id)
        .expect("editable continuation survives parser extraction");
    assert_eq!(paragraph["content"], "");
    assert_eq!(paragraph["details"]["nativeContentControlAnchor"], true);
}

#[test]
fn native_covered_rows_keep_authored_ids_column_types_and_precise_geometry() {
    let bytes = export(&model());
    assert!(part(&bytes, TABLE_SOURCE_PART).contains(TABLE_SOURCE_NAMESPACE));
    let envelope = reopen(&bytes);
    let table = tables(&envelope)[0];
    let details = &table["details"];
    let source = &details["officeTable"];
    assert_eq!(details["rowCount"], 2);
    assert_eq!(source["tableId"], "stable-table");
    assert_eq!(source["nativeMatches"], true);
    assert_eq!(source["topologyMatches"], true);
    assert_eq!(source["data"]["columnWidths"], json!([60.25]));
    assert_eq!(source["data"]["rows"][1]["id"], "stable-covered");
    assert_eq!(source["data"]["rows"][1]["cells"], json!([]));
    assert_eq!(
        source["data"]["columnTypes"]["0"]["dropdownOptions"][0]["id"],
        "chosen"
    );
    assert_eq!(
        details["nativeTableProperties"]["rows"]
            .as_array()
            .unwrap()
            .len(),
        2
    );
    let cells = table["children"].as_array().unwrap();
    assert_eq!(cells[0]["details"]["rowSpan"], 2);
    assert_eq!(cells[1]["details"]["style"]["vMergeContinuation"], true);
    assert_eq!(
        details["nativeTableProperties"]["rows"][0]["cells"][0]["nativeProperties"]["version"],
        1
    );
}

#[test]
fn legacy_horizontal_members_and_vertical_continuations_form_one_real_logical_anchor() {
    let mut input = model();
    let table = &mut input["blocks"][0]["metadata"]["table"];
    let mut left = cell("left", "Left");
    left["rowSpan"] = json!(2);
    let mut right = cell("right", "Right😀");
    right["rowSpan"] = json!(2);
    right["columnIndex"] = json!(1);
    table["columnWidths"] = json!([60, 80]);
    table["columnTypes"] = json!({});
    table["rows"][0]["cells"] = json!([left, right]);
    let bytes = export(&input);
    let xml = part(&bytes, "word/document.xml");
    let native = native_table(&xml);
    let mut insertions = Vec::new();
    for row in native.children.iter().filter(|node| node.name == "tr") {
        for (column, cell) in row
            .children
            .iter()
            .filter(|node| node.name == "tc")
            .enumerate()
        {
            let properties = cell.child("tcPr").unwrap();
            let position = properties.child("vMerge").unwrap().start;
            insertions.push((
                position,
                if column == 0 {
                    "<w:hMerge w:val=\"restart\"/>"
                } else {
                    "<w:hMerge/>"
                },
            ));
        }
    }
    assert_eq!(insertions.len(), 4);
    insertions.sort_unstable_by(|left, right| right.0.cmp(&left.0));
    let mut legacy = xml;
    for (position, tag) in insertions {
        legacy.insert_str(position, tag);
    }
    let parsed = reopen(&rewrite_part(&bytes, "word/document.xml", &legacy));
    let table = tables(&parsed)[0];
    assert_eq!(table["details"]["officeTable"]["topologyMatches"], false);
    let cells = table["children"].as_array().unwrap();
    assert_eq!(cells.len(), 2);
    assert_eq!(cells[0]["details"]["columnSpan"], 2);
    assert_eq!(cells[0]["details"]["rowSpan"], 2);
    assert_eq!(cells[0]["content"], "Left\nRight😀");
    assert_eq!(cells[1]["details"]["style"]["vMergeContinuation"], true);
    assert_eq!(cells[1]["details"]["columnSpan"], 2);
    let source =
        &table["details"]["nativeTableProperties"]["rows"][0]["cells"][0]["nativeProperties"];
    assert_eq!(source["rewriteProperties"], json!(["tcW", "tcBorders"]));
    assert_eq!(
        source["sourceHorizontalMerge"]["members"]
            .as_array()
            .unwrap()
            .len(),
        2
    );
    assert!(
        source["sourceHorizontalMerge"]["members"][1]["nativeProperties"]["propertiesXml"]
            .as_str()
            .unwrap()
            .contains("hMerge")
    );
}

#[test]
fn an_external_text_edit_keeps_the_authored_settings_current() {
    let bytes = export(&model());
    let xml = part(&bytes, "word/document.xml");
    assert!(xml.contains(">Anchor</w:t>"));
    let edited = rewrite_part(
        &bytes,
        "word/document.xml",
        &xml.replace(">Anchor</w:t>", ">External 文本😀</w:t>"),
    );
    let envelope = reopen(&edited);
    let table = tables(&envelope)[0];
    assert!(
        table["content"]
            .as_str()
            .unwrap()
            .contains("External 文本😀")
    );
    assert_eq!(table["details"]["officeTable"]["nativeMatches"], true);
    assert_eq!(
        table["details"]["officeTable"]["data"]["rows"][0]["cells"][0]["style"]["selectedDropdownOptionId"],
        "chosen"
    );
}

#[test]
fn external_native_width_and_row_height_changes_invalidate_only_the_native_baseline() {
    let bytes = export(&model());
    let xml = part(&bytes, "word/document.xml");
    assert!(xml.contains("<w:gridCol w:w=\"904\"/>"));
    let changed = xml
        .replace("<w:gridCol w:w=\"904\"/>", "<w:gridCol w:w=\"1200\"/>")
        .replace("w:val=\"469\"", "w:val=\"600\"");
    let envelope = reopen(&rewrite_part(&bytes, "word/document.xml", &changed));
    let table = tables(&envelope)[0];
    assert_eq!(table["details"]["officeTable"]["nativeMatches"], false);
    assert_eq!(table["details"]["officeTable"]["topologyMatches"], true);
    assert_eq!(
        table["details"]["style"]["columnWidthsTwips"],
        json!([1200])
    );
    assert_eq!(
        table["details"]["officeTable"]["data"]["style"]["authorTableSetting"],
        "retained"
    );
}

#[test]
fn removing_a_physical_row_retains_old_cell_metadata_only_as_stale_source() {
    let bytes = export(&model());
    let mut xml = part(&bytes, "word/document.xml");
    let table = native_table(&xml);
    let last = table
        .children
        .iter()
        .filter(|node| node.name == "tr")
        .last()
        .unwrap();
    xml.replace_range(last.start..last.end, "");
    let envelope = reopen(&rewrite_part(&bytes, "word/document.xml", &xml));
    let table = tables(&envelope)[0];
    assert_eq!(table["details"]["rowCount"], 1);
    assert_eq!(table["details"]["officeTable"]["nativeMatches"], false);
    assert_eq!(table["details"]["officeTable"]["topologyMatches"], false);
    assert_eq!(
        table["details"]["officeTable"]["data"]["rows"]
            .as_array()
            .unwrap()
            .len(),
        2
    );
}

#[test]
fn a_copied_native_source_key_does_not_duplicate_the_authored_table_identity() {
    let bytes = export(&model());
    let xml = part(&bytes, "word/document.xml");
    let table = native_table(&xml);
    let duplicate = without_bookmarks(&xml[table.start..table.end]);
    let mut edited = xml.clone();
    edited.insert_str(table.end, &duplicate);
    let envelope = reopen(&rewrite_part(&bytes, "word/document.xml", &edited));
    let tables = tables(&envelope);
    assert_eq!(tables.len(), 2);
    assert_eq!(
        tables[0]["details"]["officeTable"]["tableId"],
        "stable-table"
    );
    assert!(tables[1]["details"].get("officeTable").is_none());
    assert_ne!(tables[0]["id"], tables[1]["id"]);
    assert!(envelope.to_string().contains("duplicate source key"));
}

#[test]
fn nested_table_sources_and_synthetic_terminal_paragraphs_remain_distinct() {
    let mut outer = cell("outer-cell", "");
    outer["blocks"] = json!([{"id":"nested-table","type":"table","runs":[],"metadata":{"table":{
        "rows":[{"id":"nested-row","cells":[cell("nested-cell","Nested text")]}]}
    }}]);
    let model = json!({"kind":"document","blocks":[{"id":"outer-table","type":"table","runs":[],"metadata":{"table":{
        "columnWidths":[100],"rows":[{"id":"outer-row","cells":[outer]}]}
    }}]});
    let envelope = reopen(&export(&model));
    let outer = tables(&envelope)[0];
    let children = outer["children"][0]["children"].as_array().unwrap();
    let nested = children
        .iter()
        .find(|child| child["type"] == "table")
        .unwrap();
    assert_eq!(outer["details"]["officeTable"]["tableId"], "outer-table");
    assert_eq!(nested["details"]["officeTable"]["tableId"], "nested-table");
    assert_eq!(
        outer["details"]["nativeTableProperties"]["rows"][0]["cells"][0]["syntheticTail"],
        true
    );
    assert_eq!(
        nested["details"]["nativeTableProperties"]["rows"][0]["cells"][0]["syntheticTail"],
        false
    );
}

#[test]
fn external_table_xml_without_an_author_extension_still_retains_native_properties() {
    let xml = format!(
        "<w:document xmlns:w=\"{WORD_NAMESPACE}\" xmlns:future=\"urn:test:future\"><w:body><w:tbl><w:tblPr><w:jc w:val=\"right\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"1500\"/></w:tblGrid><w:tr><w:trPr/><w:tc><w:tcPr><future:setting future:val=\"kept\"/></w:tcPr><w:p><w:r><w:t>Native</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:sectPr/></w:body></w:document>"
    );
    let package = duke_pages::create_minimal_docx_package(Some(&xml));
    let bytes = duke_pages::package_to_bytes(&package).unwrap();
    let envelope = reopen(&bytes);
    let table = tables(&envelope)[0];
    assert!(table["details"].get("officeTable").is_none());
    let source =
        &table["details"]["nativeTableProperties"]["rows"][0]["cells"][0]["nativeProperties"];
    assert!(
        source["propertiesXml"]
            .as_str()
            .unwrap()
            .contains("setting")
    );
    assert!(
        source["namespaces"]
            .as_object()
            .unwrap()
            .values()
            .any(|value| value == "urn:test:future")
    );
}

#[test]
fn native_continuation_field_results_reopen_as_current_continuation_paragraphs() {
    let mut document = model();
    document["blocks"][0]["metadata"]["table"]["rows"][0]["cells"][0]["style"]["nativeContinuationContent"] = json!({"1":{
        "version":1,"ownerCellId":"stable-merged-cell","rowId":"stable-covered","colSpan":1,"blocks":[
            {"id":"continued-paragraph","type":"paragraph","runs":[{"text":"2026"}],"metadata":{"documentTextFields":{"version":1,"fields":[
                {"id":"continued-native-date","field":"DATE","instruction":"DATE","startOffset":0,"endOffset":4,"locked":true}
            ]}}}
        ]
    }});
    let envelope = reopen(&export(&document));
    let table = tables(&envelope)[0];
    let continuation = table["children"]
        .as_array()
        .unwrap()
        .iter()
        .find(|cell| cell["details"]["style"]["vMergeContinuation"] == true)
        .unwrap();
    assert!(continuation["content"].as_str().unwrap().contains("2026"));
    let paragraph = continuation["children"]
        .as_array()
        .unwrap()
        .iter()
        .find(|block| {
            block["details"]["documentTextFields"]["fields"][0]["id"] == "continued-native-date"
        })
        .unwrap();
    let field = &paragraph["details"]["documentTextFields"]["fields"][0];
    assert_eq!(field["id"], "continued-native-date");
    assert_eq!(field["cachedResult"], "2026");
    assert_eq!(field["locked"], true);
    assert_eq!(table["details"]["officeTable"]["nativeMatches"], true);
    assert!(
        table["details"]["officeTable"]["data"]["rows"][0]["cells"][0]["style"]
            .get("nativeContinuationContent")
            .is_none()
    );
}

// Batch 13 auxiliary-table interoperability drafts. They use the real DOCX
// writer and the sole Duke-backed parser; they remain unexecuted.
fn host_table(prefix: &str) -> Value {
    let rows = (0..3).map(|row| {
        let cells = (0..2).map(|column| {
            let mut cell = cell(&format!("{prefix}-cell-{row}-{column}"), &format!("{prefix} value {row},{column}"));
            cell["columnIndex"] = json!(column);
            cell["style"] = json!({"margin":{"top":2,"right":4,"bottom":6,"left":8},"fill":"#ddeeff"});
            cell
        }).collect::<Vec<_>>();
        json!({"id":format!("{prefix}-row-{row}"),"height":30.25 + f64::from(row),"heightRule":"atLeast","allowSplit":false,"cells":cells})
    }).collect::<Vec<_>>();
    json!({"id":prefix,"type":"table","runs":[],"metadata":{"table":{
        "rows":rows,"columnWidths":[80.25,110.5],"headerRowCount":1,"columnTypes":{"0":{"type":"text"}},
        "style":{"layout":"fixed","width":190.75,"authorHost":prefix}
    }}})
}

fn auxiliary_table_model() -> Value {
    let mut model = json!({"kind":"document","name":"Auxiliary native tables","blocks":[
        {"id":"body","type":"paragraph","runs":[{"id":"body-text","text":"Body untouched"},
            {"id":"fn-reference","text":"1","metadata":{"note":{"type":"footnote","noteId":"footnote-note"}}},
            {"id":"en-reference","text":"i","metadata":{"note":{"type":"endnote","noteId":"endnote-note"}}}]}
    ],"sectionHeaderFooters":{"first":{"differentFirstPage":true,"differentOddEven":true,"linkToPrevious":false}},
        "footnotes":{},"endnotes":{},"noteSettings":{"footnote":{},"endnote":{}}});
    let mut content = serde_json::Map::new();
    for story in [
        "header",
        "footer",
        "firstPageHeader",
        "firstPageFooter",
        "evenPageHeader",
        "evenPageFooter",
    ] {
        content.insert(story.into(), json!({"blocks":[host_table(story)]}));
    }
    model["sectionHeaderFooters"]["first"]["storyContent"] = Value::Object(content);
    for (kind, collection, reference) in [
        ("footnote", "footnotes", "fn-reference"),
        ("endnote", "endnotes", "en-reference"),
    ] {
        model[collection][format!("{kind}-note")] = json!({"id":format!("{kind}-note"),"referenceBlockId":"body","referenceRunId":reference,
            "content":{"blocks":[host_table(kind)]}});
        for decoration in ["separator", "continuationSeparator", "continuationNotice"] {
            model["noteSettings"][kind][decoration] =
                json!({"blocks":[host_table(&format!("{kind}-{decoration}"))]});
        }
    }
    model
}

fn auxiliary_tables(envelope: &Value) -> std::collections::BTreeMap<String, &Value> {
    fn visit<'a>(node: &'a Value, tables: &mut std::collections::BTreeMap<String, &'a Value>) {
        match node {
            Value::Object(object) => {
                if let Some(id) = node["details"]["officeTable"]["tableId"].as_str() {
                    assert!(
                        tables.insert(id.to_owned(), node).is_none(),
                        "one table source cannot acquire two owners: {id}"
                    );
                }
                for value in object.values() {
                    visit(value, tables);
                }
            }
            Value::Array(values) => {
                for value in values {
                    visit(value, tables);
                }
            }
            _ => {}
        }
    }
    let mut result = std::collections::BTreeMap::new();
    visit(&envelope["payload"]["data"]["blocks"], &mut result);
    result
}

#[test]
fn all_fourteen_auxiliary_table_hosts_keep_stable_native_tables_and_bulk_result_geometry() {
    let bytes = export(&auxiliary_table_model());
    let envelope = reopen(&bytes);
    let tables = auxiliary_tables(&envelope);
    assert_eq!(tables.len(), 14, "{envelope:#}");
    for (id, table) in tables {
        let source = &table["details"]["officeTable"];
        assert_eq!(source["nativeMatches"], true, "{id}");
        assert_eq!(source["topologyMatches"], true, "{id}");
        assert_eq!(source["data"]["rows"].as_array().unwrap().len(), 3, "{id}");
        assert_eq!(source["data"]["columnWidths"], json!([80.25, 110.5]));
        assert_eq!(source["data"]["rows"][2]["id"], format!("{id}-row-2"));
        assert_eq!(
            source["data"]["rows"][2]["cells"][1]["id"],
            format!("{id}-cell-2-1")
        );
        assert_eq!(source["data"]["headerRowCount"], 1);
        assert!(
            table["content"]
                .as_str()
                .unwrap()
                .contains(&format!("{id} value 2,1"))
        );
    }
    for path in [
        "word/header1.xml",
        "word/footer2.xml",
        "word/footnotes.xml",
        "word/endnotes.xml",
    ] {
        assert!(
            part(&bytes, path).contains("<w:tbl"),
            "tables must be real Word tables in {path}"
        );
    }
    assert!(part(&bytes, "word/document.xml").contains("Body untouched"));
}

#[test]
fn an_external_header_cell_edit_stays_current_without_changing_other_story_sources() {
    let bytes = export(&auxiliary_table_model());
    let xml = part(&bytes, "word/header1.xml");
    assert!(xml.contains("header value 1,1"));
    let changed = rewrite_part(
        &bytes,
        "word/header1.xml",
        &xml.replace("header value 1,1", "External header😀"),
    );
    let envelope = reopen(&changed);
    let tables = auxiliary_tables(&envelope);
    assert!(
        tables["header"]["content"]
            .as_str()
            .unwrap()
            .contains("External header😀")
    );
    assert_eq!(
        tables["header"]["details"]["officeTable"]["nativeMatches"],
        true
    );
    assert!(
        tables["footer"]["content"]
            .as_str()
            .unwrap()
            .contains("footer value 1,1")
    );
    assert!(
        tables["footnote"]["content"]
            .as_str()
            .unwrap()
            .contains("footnote value 1,1")
    );
    assert!(
        tables["endnote-separator"]["content"]
            .as_str()
            .unwrap()
            .contains("endnote-separator value 1,1")
    );
}

#[test]
fn an_external_header_grid_change_invalidates_only_that_hosts_authored_native_baseline() {
    let bytes = export(&auxiliary_table_model());
    let xml = part(&bytes, "word/header1.xml");
    let changed_xml = xml.replacen("w:w=\"1204\"", "w:w=\"2400\"", 1);
    assert_ne!(
        changed_xml, xml,
        "fixture must modify the actual 80.25px native grid width"
    );
    let changed = rewrite_part(&bytes, "word/header1.xml", &changed_xml);
    let envelope = reopen(&changed);
    let tables = auxiliary_tables(&envelope);
    assert_eq!(
        tables["header"]["details"]["officeTable"]["topologyMatches"],
        true
    );
    assert_eq!(
        tables["header"]["details"]["officeTable"]["nativeMatches"],
        false
    );
    for (id, table) in tables {
        if id != "header" {
            assert_eq!(
                table["details"]["officeTable"]["nativeMatches"], true,
                "{id}"
            );
        }
    }
}

#[test]
fn native_scoped_table_formats_round_trip_with_the_same_body_or_story_owner() {
    for story in [false, true] {
        let table = host_table("revision-table");
        let state = json!({"version":1,"tracking":true,"changes":[],"unresolved":[],"tableFormats":[
            {"id":"grid-format","kind":"formatting","scope":"grid","tableId":"revision-table",
             "author":"Grid author","sourceAuthorId":"source-grid","before":{"columnWidths":[60,90],"width":150}},
            {"id":"row-format","kind":"formatting","scope":"row","tableId":"revision-table","rowId":"revision-table-row-0",
             "author":"Row author","sourceAuthorId":"source-row","before":{"height":24,"heightRule":"exact","allowSplit":true}},
            {"id":"cell-format","kind":"formatting","scope":"cell","tableId":"revision-table","rowId":"revision-table-row-0",
             "cellId":"revision-table-cell-0-1","author":"Cell author","sourceAuthorId":"source-cell",
             "before":{"verticalAlign":"bottom","fill":"#ffee55"}}
        ]});
        let body = json!({"id":"body","type":"paragraph","runs":[{"id":"body-run","text":"Body"}]});
        let mut model = json!({"kind":"document","name":"Scoped table formats","blocks":[body],
            "metadata":{"documentRevisions":state}});
        let path = if story {
            model["sectionHeaderFooters"] =
                json!({"first":{"storyContent":{"header":{"blocks":[table]}}}});
            "word/header1.xml"
        } else {
            model["blocks"] = json!([table]);
            "word/document.xml"
        };
        let bytes = export(&model);
        let xml = part(&bytes, path);
        for tag in ["tblGridChange", "trPrChange", "tcPrChange"] {
            assert_eq!(
                xml.matches(&format!("<w:{tag} ")).count(),
                1,
                "one native owner for {tag} in {path}"
            );
        }
        assert!(
            xml.contains("oouserid=\"source-cell\""),
            "cell author remains native provenance"
        );
        let envelope = reopen(&bytes);
        let tables = auxiliary_tables(&envelope);
        let proof = &tables["revision-table"]["details"]["nativeTableProperties"];
        assert_eq!(
            proof["gridFormatRevision"]["prior"]["columnWidthsTwips"],
            json!([900, 1350])
        );
        assert_eq!(
            proof["rows"][0]["formatRevision"]["prior"]["style"]["heightTwips"],
            360
        );
        assert_eq!(
            proof["rows"][0]["formatRevision"]["sourceAuthorId"],
            "source-row"
        );
        assert_eq!(
            proof["rows"][0]["cells"][1]["formatRevision"]["sourceAuthorId"],
            "source-cell"
        );
        assert_eq!(
            proof["rows"][0]["cells"][1]["formatRevision"]["prior"]["style"]["verticalAlign"],
            "bottom"
        );
        let records = envelope["payload"]["data"]["documentRevisions"]["revisions"]
            .as_array()
            .expect("root change list");
        for scope in ["table_grid", "table_row", "table_cell"] {
            let change = records
                .iter()
                .find(|record| record["scope"] == scope)
                .expect("live format revision");
            assert_eq!(change["sourceRefs"][0]["partName"], path);
        }
    }
}

#[test]
fn deleted_merge_continuation_reopens_its_physical_row_without_duplicating_live_content() {
    let mut model = model();
    model["blocks"][0]["metadata"]["table"]["rows"][0]["cells"][0]["style"]["nativeContinuationContent"] = json!({
        "1":{"version":1,"ownerCellId":"stable-merged-cell","rowId":"stable-covered","colSpan":1,
             "blocks":[{"id":"live-continuation","type":"paragraph","runs":[{"text":"Live continuation"}]}]}
    });
    model["metadata"]["documentRevisions"] = json!({
        "version":1, "tracking":true, "changes":[], "unresolved":[], "tableRows":[{
            "id":"archived-continuation","kind":"deletion","tableId":"stable-table","rowId":"deleted-covered",
            "beforeRowId":"stable-covered","header":false,"author":"Row reviewer","sourceAuthorId":"native-row-reviewer",
            "row":{"id":"deleted-covered","cells":[]},
            "continuations":[{"ownerCellId":"stable-merged-cell","column":0,"colSpan":1,
                "content":{"version":1,"ownerCellId":"stable-merged-cell","rowId":"deleted-covered","colSpan":1,
                    "blocks":[{"id":"removed-continuation","type":"paragraph","runs":[{"text":"Archived continuation"}]}]}}]
        }]
    });
    let bytes = export(&model);
    let xml = part(&bytes, "word/document.xml");
    assert_eq!(
        xml.matches("Archived continuation").count(),
        1,
        "only the marked physical row writes the archive"
    );
    assert_eq!(
        xml.matches("Live continuation").count(),
        1,
        "the other continuation keeps its physical row"
    );
    assert!(xml.contains("oouserid=\"native-row-reviewer\""));
    let envelope = reopen(&bytes);
    let source = &tables(&envelope)[0]["details"]["nativeTableProperties"];
    assert_eq!(source["rows"].as_array().expect("live rows").len(), 2);
    assert_eq!(source["deletedRows"][0]["beforeIndex"], 1);
    assert_eq!(
        source["deletedRows"][0]["cellTexts"],
        json!([["Archived continuation"]])
    );
    assert_eq!(
        source["deletedRows"][0]["table"]["details"]["nativeTableProperties"]["rows"][0]["cells"]
            [0]["verticalMerge"],
        "continue",
    );
}

#[test]
fn deleted_merge_start_reopens_with_promoted_live_cell_and_nested_text_revisions() {
    let mut document = model();
    let mut active = cell("stable-merged-cell", "Promoted content");
    active["rowSpan"] = json!(2);
    active["style"]["nativeContinuationContent"] = json!({
        "1":{"version":1,"ownerCellId":"stable-merged-cell","rowId":"stable-covered","colSpan":1,
             "blocks":[{"id":"tail","type":"paragraph","runs":[{"text":"Tail content"}]}]}
    });
    document["blocks"][0]["metadata"]["table"]["rows"] = json!([
        {"id":"promoted","cells":[active]}, {"id":"stable-covered","cells":[]},
    ]);
    document["metadata"]["documentRevisions"] = json!({
        "version":1, "tracking":true, "changes":[], "unresolved":[], "tableRows":[{
            "id":"archive","kind":"deletion","tableId":"stable-table","rowId":"old-start",
            "beforeRowId":"promoted","header":false,"author":"Row reviewer",
            "row":{"id":"old-start","cells":[cell("stable-merged-cell", "😀Original")]},
            "mergeRestarts":["stable-merged-cell"],
            "paragraphFormats":[{
                "id":"nested-format","kind":"formatting","blockId":"stable-merged-cell-paragraph",
                "author":"Format reviewer","sourceAuthorId":"remote-format",
                "before":{"type":"paragraph","level":0,"style":{"align":"center","keepNext":true},"metadata":{}}
            }],
            "children":[
                {"id":"nested-delete","kind":"deletion","blockId":"stable-merged-cell-paragraph",
                 "author":"Text author","sourceAuthorId":"remote-text","startOffset":2,"endOffset":2,
                 "runs":[{"id":"deleted","text":"retired"}]},
                {"id":"nested-insert","kind":"insertion","blockId":"stable-merged-cell-paragraph",
                 "author":"Another author","startOffset":2,"endOffset":10}
            ]
        }]
    });
    document["blocks"][0]["metadata"]["table"]["rows"][0]["cells"][0]["blocks"][0]["id"] =
        json!("promoted-paragraph");
    let bytes = export(&document);
    let xml = part(&bytes, "word/document.xml");
    let table = native_table(&xml);
    let rows: Vec<_> = table
        .children
        .iter()
        .filter(|row| row.name == "tr")
        .collect();
    assert_eq!(
        rows.len(),
        3,
        "the archived anchor has its own physical row"
    );
    assert_eq!(
        rows[0]
            .child("trPr")
            .and_then(|props| props.child("del"))
            .and_then(|change| change.attribute("author")),
        Some("Row reviewer")
    );
    assert_eq!(
        rows[0]
            .child("tc")
            .and_then(|cell| cell.child("tcPr"))
            .and_then(|props| props.child("vMerge"))
            .and_then(|merge| merge.attribute("val")),
        Some("restart")
    );
    assert_eq!(xml.matches("Promoted content").count(), 1);
    let reopened = reopen(&bytes);
    let table = tables(&reopened)[0];
    let native = &table["details"]["nativeTableProperties"];
    assert_eq!(native["rows"][0]["cells"][0]["promotedFromDeletedRow"], 0);
    assert_eq!(table["children"][0]["details"]["rowSpan"], 2);
    let archive = &native["deletedRows"][0];
    assert_eq!(archive["cellTexts"], json!([["😀Original"]]));
    assert_eq!(
        archive["cellRevisions"][0][0][0]["sourceAuthorId"],
        "remote-text"
    );
    assert_eq!(archive["cellRevisions"][0][0][0]["startOffset"], 2);
    assert_eq!(archive["cellRevisions"][0][0][1]["endOffset"], 10);
    let format = &archive["cellFormats"][0][0];
    assert_eq!(format["author"], "Format reviewer");
    assert_eq!(format["sourceAuthorId"], "remote-format");
    assert!(
        format["properties"]["before"]
            .as_array()
            .expect("prior native paragraph properties")
            .iter()
            .any(|property| property["name"] == "w:keepNext"
                && property["attributes"]["w:val"] == "1"),
        "archived paragraph retains its explicit keep-with-next rule"
    );
}

#[test]
fn fully_archived_merge_keeps_both_physical_rows_in_the_docx() {
    let mut document = model();
    document["blocks"][0]["metadata"]["table"]["rows"] = json!([
        {"id":"remaining","cells":[cell("remaining-cell", "Live row")]},
    ]);
    document["metadata"]["documentRevisions"] = json!({
        "version":1, "tracking":true, "changes":[], "unresolved":[], "tableRows":[
            {"id":"archive-start","kind":"deletion","tableId":"stable-table","rowId":"old-start",
             "beforeRowId":"remaining","header":false,"author":"Row reviewer",
             "row":{"id":"old-start","cells":[cell("retired-merge", "Original")]},
             "mergeRestarts":["retired-merge"]},
            {"id":"archive-tail","kind":"deletion","tableId":"stable-table","rowId":"old-tail",
             "beforeRowId":"remaining","header":false,"author":"Row reviewer",
             "row":{"id":"old-tail","cells":[]},
             "continuations":[{"ownerCellId":"retired-merge","column":0,"colSpan":1,"detached":true,
                 "content":{"version":1,"ownerCellId":"retired-merge","rowId":"old-tail","colSpan":1,
                    "blocks":[{"id":"retired-tail","type":"paragraph","runs":[{"text":"Tail"}]}]}}]}
        ]
    });
    let bytes = export(&document);
    let reopened = reopen(&bytes);
    let table = tables(&reopened)[0];
    let native = &table["details"]["nativeTableProperties"];
    assert_eq!(native["rows"].as_array().expect("live rows").len(), 1);
    assert_eq!(native["rows"][0]["cells"][0]["verticalMerge"], Value::Null);
    let archived = native["deletedRows"].as_array().expect("native archive");
    let merges = archived.iter().map(|entry| &entry["table"]["details"]["nativeTableProperties"]["rows"][0]["cells"][0]["verticalMerge"]).collect::<Vec<_>>();
    assert_eq!(merges, vec![&json!("restart"), &json!("continue")]);
    assert_eq!(archived[0]["cellTexts"], json!([["Original"]]));
    assert_eq!(archived[1]["cellTexts"], json!([["Tail"]]));
}

#[test]
fn whole_deleted_table_round_trips_native_row_marks_in_body_and_header() {
    for story in [false, true] {
        let mut document = model();
        let mut archive = document["blocks"][0].clone();
        archive["metadata"]["table"]["rows"][0]["cells"][0]["style"]["nativeContinuationContent"] = json!({
            "1":{"version":1,"ownerCellId":"stable-merged-cell","rowId":"stable-covered","colSpan":1,
                "blocks":[{"id":"blank-physical-row","type":"paragraph","runs":[{"id":"empty-run","text":""}]}]}
        });
        let mut change = json!({
            "id":"removed-table","kind":"deletion","block":archive,"beforeBlockId":"live-body",
            "rows":[{"rowId":"stable-first","author":"Table author","sourceAuthorId":"user-first"},
                    {"rowId":"stable-covered","author":"Different author","sourceAuthorId":"user-last"}]
        });
        document["blocks"] =
            json!([{"id":"live-body","type":"paragraph","runs":[{"text":"Surviving body"}]}]);
        if story {
            change["host"] = json!({"kind":"story","sectionId":"first","story":"header"});
            change["beforeBlockId"] = json!("live-header");
            document["sectionHeaderFooters"] = json!({"first":{"storyContent":{"header":{"blocks":[
                {"id":"live-header","type":"paragraph","runs":[{"text":"Surviving header"}]}
            ]}}}});
        }
        document["metadata"]["documentRevisions"] = json!({
            "version":1, "tracking":true, "changes":[], "unresolved":[], "tableDeletions":[change]
        });
        let path = if story {
            "word/header1.xml"
        } else {
            "word/document.xml"
        };
        let bytes = export(&document);
        let xml = part(&bytes, path);
        assert_eq!(
            xml.matches("<w:del ").count(),
            2,
            "one native physical row marker for each row"
        );
        assert!(xml.contains("oouserid=\"user-first\"") && xml.contains("oouserid=\"user-last\""));
        let parsed = reopen(&bytes);
        let archived = if story {
            auxiliary_tables(&parsed)
                .remove("stable-table")
                .expect("header table archive")
        } else {
            tables(&parsed)[0]
        };
        let info = &archived["details"]["nativeTableProperties"];
        assert_eq!(
            info["wholeDeletion"]
                .as_array()
                .expect("all original row details")
                .len(),
            2
        );
        assert_eq!(
            info["wholeDeletion"][1]["marker"]["author"],
            "Different author"
        );
        let revisions = parsed["payload"]["data"]["documentRevisions"]["revisions"]
            .as_array()
            .expect("native review records");
        assert_eq!(
            revisions
                .iter()
                .filter(|revision| revision["scope"] == "table_row")
                .count(),
            2
        );
    }
}

#[test]
fn archived_row_reopens_a_closed_field_and_nested_table_in_body_and_header() {
    for story in [false, true] {
        let mut document = model();
        document["blocks"][0]["metadata"]["table"]["rows"] = json!([
            {"id":"live-row","cells":[cell("live-cell", "Live row")]}
        ]);
        let table = document["blocks"][0].clone();
        let mut field = cell("archived-cell", "2026");
        field["blocks"][0]["metadata"]["documentTextFields"] = json!({"version":1,"fields":[{
            "id":"retained-date", "field":"DATE", "instruction":"DATE", "startOffset":0,
            "endOffset":4, "locked":true
        }]});
        field["blocks"].as_array_mut().expect("archived cell blocks").extend([
            json!({"id":"inner-table","type":"table","runs":[],"metadata":{"table":{
                "columnWidths":[40],"rows":[{"id":"inner-row","cells":[cell("inner-cell", "Inner text")]}]
            }}}),
            json!({"id":"outer-tail","type":"paragraph","runs":[{"text":"After nested table"}]}),
        ]);
        document["metadata"]["documentRevisions"] = json!({
            "version":1,"tracking":true,"unresolved":[],"changes":[],"tableRows":[{
                "id":"removed-row","kind":"deletion","tableId":"stable-table","rowId":"retired",
                "beforeRowId":"live-row","header":false,"author":"Row reviewer",
                "row":{"id":"retired","cells":[field]},
                "children":[{"id":"inner-deletion","kind":"deletion","blockId":"inner-cell-paragraph",
                    "author":"Nested reviewer","startOffset":5,"endOffset":5,"runs":[{"text":" removed"}]}],
                "paragraphFormats":[{"id":"inner-format","kind":"formatting","blockId":"inner-cell-paragraph",
                    "author":"Nested formatter","before":{"type":"paragraph","level":0,"style":{"align":"right"},"metadata":{}}}]
            }]
        });
        if story {
            document["blocks"] =
                json!([{"id":"live-body","type":"paragraph","runs":[{"text":"Body"}]}]);
            document["sectionHeaderFooters"] =
                json!({"first":{"storyContent":{"header":{"blocks":[table]}}}});
        }
        let bytes = export(&document);
        let xml = part(
            &bytes,
            if story {
                "word/header1.xml"
            } else {
                "word/document.xml"
            },
        );
        assert!(
            xml.contains("DATE"),
            "the archived field is written as a native Word field"
        );
        assert!(
            xml.contains("Nested reviewer") && xml.contains("Nested formatter"),
            "the nested paragraph writes both revision markers"
        );
        let parsed = reopen(&bytes);
        let table = if story {
            auxiliary_tables(&parsed)
                .remove("stable-table")
                .expect("header table")
        } else {
            tables(&parsed)[0]
        };
        let archive = &table["details"]["nativeTableProperties"]["deletedRows"][0];
        let fragments = archive["table"]["children"][0]["children"]
            .as_array()
            .expect("the physical archived cell has authored blocks");
        let native_field = &fragments[0]["details"]["documentTextFields"]["fields"][0];
        assert_eq!(native_field["id"], "retained-date");
        assert_eq!(native_field["cachedResult"], "2026");
        assert_eq!(native_field["locked"], true);
        let nested = &fragments[1]["children"][0]["children"][0];
        assert_eq!(nested["content"], "Inner text");
        assert_eq!(
            nested["details"]["tableRowTextRevisions"][0]["text"],
            " removed"
        );
        assert_eq!(
            nested["details"]["officeParagraphFormatRevision"]["author"],
            "Nested formatter"
        );
        assert!(
            archive["structureXml"].is_string(),
            "the native row carries exact writeback evidence"
        );
        assert!(
            parsed["payload"]["data"]["nativeBookmarkSource"].is_null(),
            "field identity bookmarks do not become unresolved public bookmarks"
        );
    }
}

#[test]
fn table_spacing_preserves_zero_and_separates_row_exceptions_from_direct_values() {
    let mut document = model();
    let table = &mut document["blocks"][0]["metadata"]["table"];
    table["style"]["cellSpacing"] = json!(2.4);
    table["rows"][0]["cellSpacing"] = json!(0);
    table["rows"][0]["defaultCellSpacing"] = json!(5);
    table["rows"][0]["borderDefaults"] = json!({
        "insideHorizontal":{"width":2,"style":"dash","color":"#123456"}
    });
    let bytes = export(&document);
    let parsed = reopen(&bytes);
    let native = &tables(&parsed)[0]["details"]["nativeTableProperties"];
    assert_eq!(native["cellSpacingTwips"], 36, "table spacing uses twips");
    let row = &native["rows"][0];
    assert_eq!(row["cellSpacingTwips"], 0, "explicit zero must override defaults");
    let defaults = &row["tableExceptions"];
    assert_eq!(defaults["cellSpacingTwips"], 75, "row default must survive");
    assert_eq!(defaults["borders"]["insideH"]["sizeEighthPt"], 12, "border units");
    assert!(defaults["borders"]["left"].is_null(), "no synthetic border");
    assert!(native["rows"][1]["tableExceptions"].is_null(), "covered row stays independent");
}

#[test]
fn table_spacing_percent_keeps_source_and_clearing_removes_only_the_spacing() {
    let mut document = model();
    let style = &mut document["blocks"][0]["metadata"]["table"]["style"];
    style["nativeProperties"] = json!({
        "version":1,"namespaces":{"w":"http://schemas.openxmlformats.org/wordprocessingml/2006/main"},
        "propertiesXml":concat!(r#"<w:tblPr><w:tblCellSpacing w:w="1250" w:type="pct"/>"#,
                                 r#"<w:tblCaption w:val="remain"/></w:tblPr>"#),
        "baseline":{"tblCellSpacing":0}
    });
    style["cellSpacing"] = json!(0.0);
    let bytes = export(&document);
    let parsed = reopen(&bytes);
    let native = &tables(&parsed)[0]["details"]["nativeTableProperties"];
    assert_eq!(native["cellSpacingTwips"], 0, "percent spacing resolves to zero");
    assert!(part(&bytes, "word/document.xml").contains(r#"w:type="pct""#), "keep units");
    document["blocks"][0]["metadata"]["table"]["style"]["cellSpacing"] = Value::Null;
    let xml = part(&export(&document), "word/document.xml");
    assert!(!xml.contains("tblCellSpacing"), "cleared spacing must be absent");
    assert!(xml.contains("remain"), "unrelated caption must survive");
}

#[test]
fn sparse_cell_padding_writes_only_direct_edges_and_reopens_explicit_zero() {
    let mut document = model();
    let table = &mut document["blocks"][0]["metadata"]["table"];
    table["style"]["cellMargin"] = json!({"top":8,"right":7,"bottom":5,"left":6});
    let style = &mut table["rows"][0]["cells"][0]["style"];
    style["margin"] = json!({"top":99,"right":0,"bottom":99,"left":2.4});
    style["marginSides"] = json!(["right","left"]);
    let bytes = export(&document);
    let parsed = reopen(&bytes);
    let native = &tables(&parsed)[0]["details"]["nativeTableProperties"];
    let source = &native["rows"][0]["cells"][0];
    assert_eq!(
        source["directMarginTwips"],
        json!({"rightTwips":0,"leftTwips":36}),
        "inherited sides stay absent and explicit zero survives"
    );
}

#[test]
fn sparse_cell_padding_rejects_unknown_or_duplicated_edges() {
    for sides in [json!(["start"]), json!(["left","left"]), json!([])] {
        let mut document = model();
        let style = &mut document["blocks"][0]["metadata"]["table"]["rows"][0]["cells"][0]["style"];
        style["margin"] = json!({"top":1,"right":2,"bottom":3,"left":4});
        style["marginSides"] = sides;
        assert!(
            office_writer::export_docx_bytes(&document.to_string()).is_err(),
            "an invalid side mask must not silently turn into a full tcMar"
        );
    }
}

#[test]
fn percentage_width_and_unspecified_grid_are_independent_of_pixel_baseline() {
    let mut document = model();
    let style = &mut document["blocks"][0]["metadata"]["table"]["style"];
    style["preferredWidth"] = json!({"type":"pct", "value": 37.5});
    style["nativeGridTwips"] = json!([null]);
    let bytes = export(&document);
    let xml = part(&bytes, "word/document.xml");
    assert!(xml.contains("w:w=\"1875\""));
    assert!(xml.contains("w:type=\"pct\""));
    assert!(xml.contains("<w:gridCol/>"));
    let parsed = reopen(&bytes);
    let details = &tables(&parsed)[0]["details"];
    assert_eq!(details["nativeTableProperties"]["sparseGridTwips"], json!([null]));
    assert_eq!(details["style"]["preferredWidth"]["value"], 37.5);
    for invalid in [json!([]), json!([-1]), json!([1.25]), json!([null, 5])] {
        document["blocks"][0]["metadata"]["table"]["style"]["nativeGridTwips"] = invalid;
        assert!(office_writer::export_docx_bytes(&document.to_string()).is_err());
    }
}

#[test]
fn prior_native_grid_retains_missing_and_zero_without_replacing_live_grid() {
    let table = host_table("revision-table");
    let state = json!({"version":1,"tracking":true,"changes":[],"unresolved":[],"tableFormats":[
        {"id":"grid-sparse","kind":"formatting","scope":"grid","tableId":"revision-table",
         "author":"Grid author","before":{"columnWidths":[50,100],"nativeGridTwips":[null,0]}}
    ]});
    let document = json!({"kind":"document","name":"Grid revision","blocks":[table],
        "metadata":{"documentRevisions":state}});
    let bytes = export(&document);
    let parsed = reopen(&bytes);
    let proof = &tables(&parsed)[0]["details"]["nativeTableProperties"];
    assert_eq!(proof["gridFormatRevision"]["prior"]["columnWidthsTwips"], json!([null,0]));
    assert!(proof.get("sparseGridTwips").is_none());
}

#[test]
fn table_property_change_owns_percentage_width_independently_from_grid_change() {
    let mut document = model();
    document["metadata"]["documentRevisions"] = json!({"version":1,"tracking":true,"changes":[],"unresolved":[],"tableFormats":[
        {"id":"tbl-pr","kind":"formatting","scope":"table","tableId":"stable-table","author":"Table author",
         "before":{"preferredWidth":{"type":"pct","value":72.5}}},
        {"id":"tbl-grid","kind":"formatting","scope":"grid","tableId":"stable-table","author":"Grid author",
         "before":{"columnWidths":[80]}}
    ]});
    let bytes = export(&document);
    let parsed = reopen(&bytes);
    let proof = &tables(&parsed)[0]["details"]["nativeTableProperties"];
    assert_eq!(proof["formatRevision"]["prior"]["style"]["preferredWidth"], json!({"type":"pct","value":72.5}));
    assert_eq!(proof["gridFormatRevision"]["prior"]["columnWidthsTwips"], json!([1200]));
}

#[test]
fn native_cell_width_revision_preserves_original_unit_and_current_dxa() {
    let mut table = host_table("revision-table");
    table["metadata"]["table"]["rows"][0]["cells"][1]["style"]["preferredWidth"] = json!({"type":"dxa","value":1200});
    let state = json!({"version":1,"tracking":true,"changes":[],"unresolved":[],"tableFormats":[
        {"id":"cell-width","kind":"formatting","scope":"cell","tableId":"revision-table","rowId":"revision-table-row-0",
         "cellId":"revision-table-cell-0-1","author":"Cell author","before":{"preferredWidth":{"type":"pct","value":33.5}}}
    ]});
    let document = json!({"kind":"document","name":"Cell width revision","blocks":[table],
        "metadata":{"documentRevisions":state}});
    let bytes = export(&document);
    let parsed = reopen(&bytes);
    let details = &tables(&parsed)[0]["details"];
    let prior = &details["nativeTableProperties"]["rows"][0]["cells"][1]["formatRevision"]["prior"];
    assert_eq!(prior["style"]["preferredWidth"], json!({"type":"pct","value":33.5}));
}

#[test]
fn direct_cell_directions_and_legacy_flow_have_the_same_live_projection() {
    let mut document = model();
    let path = "word/document.xml";
    assert!(!part(&export(&document), path).contains("<w:textDirection"));
    for value in ["lrTb", "tbRl", "btLr", "lrTbV", "tbRlV", "tbLrV"] {
        document["blocks"][0]["metadata"]["table"]["rows"][0]["cells"][0]["style"]["textDirection"] = json!(value);
        let bytes = export(&document);
        let xml = part(&bytes, path);
        assert!(xml.contains(&format!(r#"<w:textDirection w:val="{value}""#)));
        let legacy = rewrite_part(&bytes, path, &xml.replace("w:textDirection", "w:textFlow"));
        for source in [&bytes, &legacy] {
            let parsed = reopen(source);
            let proof = &tables(&parsed)[0]["details"]["nativeTableProperties"];
            assert_eq!(proof["rows"][0]["cells"][0]["directTextDirection"], value);
        }
    }
    document["blocks"][0]["metadata"]["table"]["rows"][0]["cells"][0]["style"]["textDirection"] = json!("rotate");
    assert!(office_writer::export_docx_bytes(&document.to_string()).is_err());
}

#[test]
fn cell_direction_change_keeps_two_native_values_for_rejection() {
    let mut table = host_table("revision-table");
    table["metadata"]["table"]["rows"][0]["cells"][1]["style"]["textDirection"] = json!("tbRlV");
    let state = json!({"version":1,"tracking":true,"changes":[],"unresolved":[],"tableFormats":[
        {"id":"cell-direction","kind":"formatting","scope":"cell","tableId":"revision-table","rowId":"revision-table-row-0",
         "cellId":"revision-table-cell-0-1","author":"Cell author","before":{"textDirection":"lrTb"}}
    ]});
    let document = json!({"kind":"document","name":"Cell direction revision","blocks":[table],
        "metadata":{"documentRevisions":state}});
    let parsed = reopen(&export(&document));
    let cell = &tables(&parsed)[0]["details"]["nativeTableProperties"]["rows"][0]["cells"][1];
    assert_eq!(cell["directTextDirection"], "tbRlV");
    assert_eq!(cell["formatRevision"]["prior"]["directTextDirection"], "lrTb");
}

#[test]
fn cell_text_switches_distinguish_false_from_absent_in_both_property_sets() {
    let mut table = host_table("revision-table");
    table["metadata"]["table"]["rows"][0]["cells"][1]["style"] = json!({"tcHideMark":true,"tcFitText":false,"noWrap":true});
    let state = json!({"version":1,"tracking":true,"changes":[],"unresolved":[],"tableFormats":[
        {"id":"text-flags","kind":"formatting","scope":"cell","tableId":"revision-table","rowId":"revision-table-row-0",
         "cellId":"revision-table-cell-0-1","author":"Cell author","before":{"tcHideMark":false,"noWrap":false}}
    ]});
    let mut document = json!({"kind":"document","name":"Cell text flags","blocks":[table],
        "metadata":{"documentRevisions":state}});
    let bytes = export(&document);
    let parsed = reopen(&bytes);
    let cell = &tables(&parsed)[0]["details"]["nativeTableProperties"]["rows"][0]["cells"][1];
    assert_eq!(cell["directCellFlags"], json!({"tcHideMark":true,"tcFitText":false,"noWrap":true}));
    assert_eq!(cell["formatRevision"]["prior"]["directCellFlags"], json!({"tcHideMark":false,"noWrap":false}));
    document["blocks"][0]["metadata"]["table"]["rows"][0]["cells"][1]["style"]["tcHideMark"] = json!("on");
    assert!(office_writer::export_docx_bytes(&document.to_string()).is_err());
}


#[test]
fn manual_cell_breaks_keep_native_kind_and_sibling_text() {
    for (kind, word) in [("pageBreak", "page"), ("columnBreak", "column")] {
        let mut document = model();
        let mut owner = cell("boundary-owner", "Before");
        let blocks = owner["blocks"].as_array_mut().unwrap();
        blocks.push(json!({"id":"cell-break", "type":kind, "runs":[], "metadata":{}}));
        blocks.push(json!({"id":"after", "type":"paragraph", "runs":[{"text":"After"}]}));
        document["blocks"][0]["metadata"]["table"]["rows"] = json!([{
            "id":"boundary-row", "cells":[owner]
        }]);
        let bytes = export(&document);
        let xml = part(&bytes, "word/document.xml");
        let cell_xml = xml.split_once("<w:tc>").unwrap().1.split_once("</w:tc>").unwrap().0;
        let marker = format!(r#"<w:br w:type="{word}"/>"#);
        let (before, after) = cell_xml.split_once(marker.as_str()).unwrap();
        assert!(before.contains("Before") && after.contains("After"));
        let envelope = reopen(&bytes);
        let children = tables(&envelope)[0]["children"][0]["children"].as_array().unwrap();
        assert_eq!(children.len(), 3);
        assert_eq!(children[0]["content"], "Before");
        assert_eq!(children[1]["details"][kind], true);
        assert_eq!(children[1]["content"], "");
        assert_eq!(children[2]["content"], "After");
    }
}

#[test]
fn merged_side_edit_preserves_independent_continuation_xml() {
    let mut document = model();
    let style = &mut document["blocks"][0]["metadata"]["table"]["rows"][0]["cells"][0]["style"];
    style["margin"] = json!({"top":4,"right":8,"bottom":8,"left":0});
    style["marginSides"] = json!(["top", "left"]);
    style["borders"] = json!({
        "left":{"width":1,"style":"solid","color":"#abcdef"},
        "top":{"width":2,"style":"dot","color":"#123456"}
    });
    style["nativeContinuations"] = json!({"1":{
        "ownerCellId":"stable-merged-cell", "rowId":"stable-covered", "colSpan":1,
        "version":1, "namespaces":{"w":WORD_NAMESPACE},
        "baseline":{
            "tcMar":[null,null,3,0],
            "tcBorders":{
                "left":{"width":1,"color":"#abcdef","style":"solid"},
                "right":{"width":2,"color":"#111111","style":"solid"}
            }
        },
        "propertiesXml":concat!(
            r#"<w:tcPr><w:tcBorders><w:left w:val="double" w:sz="12"/>"#,
            r#"<w:right w:val="single"/><w:tl2br w:val="dashed"/></w:tcBorders>"#,
            r#"<w:tcMar><w:bottom w:w="60"/><w:left w:w="45"/></w:tcMar></w:tcPr>"#
        )
    }});
    let bytes = export(&document);
    let table = native_table(&part(&bytes, "word/document.xml"));
    let properties = table.children.iter().filter(|child| child.name == "tr").nth(1)
        .and_then(|row| row.child("tc")).and_then(|cell| cell.child("tcPr")).unwrap();
    let borders = properties.child("tcBorders").unwrap();
    assert_eq!(borders.child("left").unwrap().attribute("val"), Some("double"));
    assert_eq!(borders.child("top").unwrap().attribute("val"), Some("dotted"));
    assert!(borders.child("right").is_none());
    assert!(borders.child("tl2br").is_some());
    let parsed = reopen(&bytes);
    let native = &tables(&parsed)[0]["details"]["nativeTableProperties"];
    assert_eq!(native["rows"][1]["cells"][0]["directMarginTwips"],
        json!({"topTwips":60,"leftTwips":45}));
}

#[test]
fn repeat_header_stops_at_declared_row_inside_a_vertical_merge() {
    let mut document = model();
    document["blocks"][0]["metadata"]["table"]["headerRowCount"] = json!(1);
    let bytes = export(&document);
    let table = native_table(&part(&bytes, "word/document.xml"));
    let rows: Vec<_> = table.children.iter().filter(|node| node.name == "tr").collect();
    assert_eq!(rows.len(), 2);
    for (row, (header, merge)) in rows.iter().zip([("1", "restart"), ("0", "continue")]) {
        let flag = row.child("trPr").unwrap().child("tblHeader").unwrap();
        let properties = row.child("tc").unwrap().child("tcPr").unwrap();
        assert_eq!(flag.attribute("val"), Some(header));
        assert_eq!(properties.child("vMerge").unwrap().attribute("val"), Some(merge));
    }
    let parsed = reopen(&bytes);
    let raw = tables(&parsed)[0];
    assert_eq!(raw["details"]["officeTable"]["data"]["headerRowCount"], 1);
    // Repeated rows own a table_head container. Non-header cells stay direct children.
    let children = raw["children"].as_array().expect("reopened table children");
    assert_eq!(children.len(), 2);
    let header = &children[0];
    assert_eq!(header["type"], "table_head");
    assert_eq!(header["details"]["rowIndex"], 0);
    let cells = header["children"].as_array().expect("header cells");
    assert_eq!(cells.len(), 1);
    assert_eq!(cells[0]["details"]["rowSpan"], 2);
    let continuation = &children[1]["details"];
    assert_eq!(continuation["rowIndex"], 1);
    assert_eq!(continuation["columnIndex"], cells[0]["details"]["columnIndex"]);
    assert_eq!(continuation["style"]["vMergeContinuation"], true);
}

#[test]
fn row_default_margins_are_sparse_and_do_not_become_direct_cell_margins() {
    let mut document = model();
    let table = &mut document["blocks"][0]["metadata"]["table"];
    table["rows"][0]["cellMargin"] = json!({"left":0,"bottom":2.5});
    table["rows"][1]["cellMargin"] = json!({"right":12});
    let bytes = export(&document);
    let native = native_table(&part(&bytes, "word/document.xml"));
    let mut rows = native.children.iter().filter(|node| node.name == "tr");
    let first = rows.next().unwrap();
    let defaults = first.child("tblPrEx").unwrap().child("tblCellMar").unwrap();
    assert_eq!(defaults.child("left").unwrap().attribute("w"), Some("0"));
    assert_eq!(defaults.child("bottom").unwrap().attribute("w"), Some("38"));
    assert!(defaults.child("right").is_none());
    assert!(first.child("tc").unwrap().child("tcPr").unwrap().child("tcMar").is_none());
    let last = rows.next().unwrap().child("tblPrEx").unwrap().child("tblCellMar").unwrap();
    assert_eq!(last.child("right").unwrap().attribute("w"), Some("180"));
    let parsed = reopen(&bytes);
    let records = &tables(&parsed)[0]["details"]["nativeTableProperties"]["rows"];
    assert_eq!(records[0]["tableExceptions"]["cellMarginTwips"], json!({"leftTwips":0,"bottomTwips":38}));
    assert_eq!(records[1]["tableExceptions"]["cellMarginTwips"], json!({"rightTwips":180}));
}

#[test]
fn archived_row_reopens_embedded_picture_at_utf16_offset_in_body_and_header() {
    archived_picture_roundtrip(false, "inline");
}

#[test]
fn archived_row_reopens_text_revisions_on_both_sides_of_picture() {
    archived_picture_roundtrip(true, "inline");
}

#[test]
fn archived_row_reopens_anchored_pictures_beside_text_revisions() {
    for wrapping in ["wrapSquare", "wrapTopAndBottom", "behindText", "inFrontOfText"] {
        archived_picture_roundtrip(true, wrapping);
    }
}

fn archived_picture_roundtrip(with_revisions: bool, wrapping: &str) {
    let src = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==";
    for story in [false, true] {
        let mut document = model();
        document["blocks"][0]["metadata"]["table"]["rows"] = json!([
            {"id":"live-row","cells":[cell("live-cell", "Keep")]}
        ]);
        let mut removed = cell("retired-cell", "");
        removed["blocks"][0]["runs"] = json!([
            {"id":"left","text":"A😀"},
            {"id":"picture-run","text":"\u{fffc}","metadata":{"imageAtom":{"version":1,
                "imageId":"picture","runId":"picture-run","image":{"src":src,"alt":"Retired",
                "width":40,"height":30,"wrappingStyle":"inline"}}}},
            {"id":"right","text":"B"}
        ]);
        if wrapping != "inline" {
            let image = &mut removed["blocks"][0]["runs"][1]["metadata"]["imageAtom"]["image"];
            image["wrappingStyle"] = json!(wrapping);
            image["positionH"] = json!({"relativeFrom":1,"posOffset":-3});
            image["positionV"] = json!({"relativeFrom":1,"posOffset":8});
            image["distances"] = json!({"left":2,"top":3,"right":5,"bottom":6});
            image["layer"] = json!(17);
            if wrapping == "wrapSquare" {
                image["wrapSide"] = json!("largest");
            }
        }
        document["metadata"]["documentRevisions"] = json!({"version":1,"tracking":true,
            "changes":[],"unresolved":[],"tableRows":[{"kind":"deletion","id":"review-picture",
                "tableId":"stable-table","rowId":"removed","author":"Editor","beforeRowId":"live-row",
                "header":false,"row":{"id":"removed","cells":[removed]}}]});
        if with_revisions {
            document["metadata"]["documentRevisions"]["tableRows"][0]["children"] = json!([
                {"id":"prior","kind":"deletion","blockId":"retired-cell-paragraph","author":"Earlier",
                 "startOffset":3,"endOffset":3,"runs":[{"text":"old"}]},
                {"id":"later","kind":"insertion","blockId":"retired-cell-paragraph","author":"Later",
                 "startOffset":4,"endOffset":5}
            ]);
        }
        if story {
            let table = document["blocks"][0].take();
            document["blocks"] = json!([{"id":"body","type":"paragraph","runs":[{"text":"Body"}]}]);
            document["sectionHeaderFooters"] = json!({"first":{"storyContent":{"header":{"blocks":[table]}}}});
        }
        let bytes = export(&document);
        let xml = part(&bytes, if story { "word/header1.xml" } else { "word/document.xml" });
        assert!(xml.contains("w:del") && xml.contains("r:embed"));
        let parsed = reopen(&bytes);
        let table = if story { auxiliary_tables(&parsed).remove("stable-table").unwrap() } else { tables(&parsed)[0] };
        let row = &table["details"]["nativeTableProperties"]["deletedRows"][0];
        let paragraph = &row["table"]["children"][0]["children"][0];
        assert_eq!(paragraph["content"], "A😀\u{fffc}B");
        let run = paragraph["details"]["inlines"].as_array().unwrap().iter()
            .find(|item| item.get("documentImageRef").is_some()).unwrap();
        assert_eq!(run["start"], 3);
        assert_eq!(run["end"], 4);
        assert_eq!(run["documentImageRef"]["image"]["src"], src);
        assert_eq!(run["documentImageRef"]["imageId"], "picture");
        let image = &run["documentImageRef"]["image"];
        assert_eq!(image["wrappingStyle"], wrapping);
        if wrapping != "inline" {
            assert!(xml.contains("<wp:anchor "));
            assert_eq!(image["positionH"]["relativeFrom"], 1);
            assert_eq!(image["positionH"]["posOffset"].as_f64(), Some(-3.0));
            assert_eq!(image["positionV"]["posOffset"].as_f64(), Some(8.0));
            assert_eq!(image["distances"]["right"].as_f64(), Some(5.0));
            assert_eq!(image["layer"], 17);
            if wrapping == "wrapSquare" { assert_eq!(image["wrapSide"], "largest"); }
        }
        assert!(paragraph["details"].get("archivedDrawingTokens").is_none());
        if with_revisions {
            let edits = &paragraph["details"]["tableRowTextRevisions"];
            assert_eq!(edits[0]["startOffset"], 3);
            assert_eq!(edits[0]["endOffset"], 3);
            assert_eq!(edits[0]["text"], "old");
            assert_eq!(edits[1]["startOffset"], 4);
            assert_eq!(edits[1]["endOffset"], 5);
            assert_eq!(edits[1]["text"], "B");
            assert_eq!(row["cellRevisions"][0][0][1]["startOffset"], 4);
        }
    }
}


#[test]
fn archived_row_retains_positioned_tab_beside_a_regular_tab_in_body_and_header() {
    for story in [false, true] {
        let mut document = model();
        document["blocks"][0]["metadata"]["table"]["rows"] = json!([
            {"id":"live-row","cells":[cell("live-cell", "Keep")]}
        ]);
        let mut removed = cell("retired-cell", "");
        let tab = json!({"alignment":3,"relativeTo":"margin","leader":4});
        removed["blocks"][0]["runs"] = json!([
            {"id":"left","text":"A😀"},
            {"id":"aligned","text":"\t","metadata":{"univerTextStyle":{"positionedTab":tab}}},
            {"id":"right","text":"\tB"}
        ]);
        document["metadata"]["documentRevisions"] = json!({"version":1,"tracking":true,
            "changes":[],"unresolved":[],"tableRows":[{"kind":"deletion","id":"review-tab",
                "tableId":"stable-table","rowId":"removed","author":"Editor","beforeRowId":"live-row",
                "header":false,"row":{"id":"removed","cells":[removed]}}]});
        if story {
            let table = document["blocks"][0].take();
            document["blocks"] = json!([{"id":"body","type":"paragraph","runs":[{"text":"Body"}]}]);
            document["sectionHeaderFooters"] = json!({"first":{"storyContent":{"header":{"blocks":[table]}}}});
        }
        let bytes = export(&document);
        let xml = part(&bytes, if story { "word/header1.xml" } else { "word/document.xml" });
        assert!(xml.contains("w:del") && xml.contains("<w:ptab ") && xml.contains("<w:tab/>"));
        let parsed = reopen(&bytes);
        let table = if story { auxiliary_tables(&parsed).remove("stable-table").unwrap() } else { tables(&parsed)[0] };
        let row = &table["details"]["nativeTableProperties"]["deletedRows"][0];
        let paragraph = &row["table"]["children"][0]["children"][0];
        assert_eq!(paragraph["content"], "A😀\t\tB");
        let inlines = paragraph["details"]["inlines"].as_array().unwrap();
        let tabs = inlines.iter().filter(|item| item["sourceFormat"]["positionedTab"].is_object()).collect::<Vec<_>>();
        assert_eq!(tabs.len(), 1);
        assert_eq!(tabs[0]["start"], 3);
        assert_eq!(tabs[0]["end"], 4);
        assert_eq!(tabs[0]["sourceFormat"]["positionedTab"], tab);
    }
}


#[test]
fn whole_deleted_table_reopens_inline_picture_in_body_and_header() {
    whole_table_picture_roundtrip("inline");
}

#[test]
fn whole_deleted_table_reopens_floating_picture_in_body_and_header() {
    whole_table_picture_roundtrip("wrapSquare");
}

fn whole_table_picture_roundtrip(wrapping: &str) {
    let src = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==";
    for story in [false, true] {
        let mut document = model();
        let mut table = document["blocks"][0].take();
        let mut removed = cell("retired-cell", "");
        removed["blocks"][0]["runs"] = json!([
            {"id":"left","text":"A😀"},
            {"id":"picture-run","text":"\u{fffc}","metadata":{"imageAtom":{"version":1,
                "imageId":"picture","runId":"picture-run","image":{"src":src,"alt":"Retired",
                "width":40,"height":30,"wrappingStyle":"inline"}}}},
            {"id":"right","text":"B"}
        ]);
        if wrapping != "inline" {
            let image = &mut removed["blocks"][0]["runs"][1]["metadata"]["imageAtom"]["image"];
            image["wrappingStyle"] = json!(wrapping);
            image["positionH"] = json!({"relativeFrom":1,"posOffset":-3});
            image["positionV"] = json!({"relativeFrom":1,"posOffset":8});
            image["distances"] = json!({"left":2,"top":3,"right":5,"bottom":6});
            image["layer"] = json!(17);
            if wrapping == "wrapSquare" { image["wrapSide"] = json!("largest"); }
        }
        table["metadata"]["table"]["rows"] = json!([{"id":"retired","cells":[removed]}]);
        let mut change = json!({"id":"removed-table","kind":"deletion","block":table,
            "beforeBlockId":"live-body","rows":[{"rowId":"retired","author":"Editor"}]});
        document["blocks"] = json!([{"id":"live-body","type":"paragraph","runs":[{"text":"Body"}]}]);
        if story {
            change["host"] = json!({"kind":"story","sectionId":"first","story":"header"});
            change["beforeBlockId"] = json!("live-header");
            document["sectionHeaderFooters"] = json!({"first":{"storyContent":{"header":{"blocks":[
                {"id":"live-header","type":"paragraph","runs":[{"text":"Header"}]}
            ]}}}});
        }
        document["metadata"]["documentRevisions"] = json!({"version":1,"tracking":true,
            "changes":[],"unresolved":[],"tableDeletions":[change]});
        let bytes = export(&document);
        let xml = part(&bytes, if story { "word/header1.xml" } else { "word/document.xml" });
        assert_eq!(xml.matches("<w:del ").count(), 1);
        assert_eq!(xml.matches("r:embed=").count(), 1);
        let parsed = reopen(&bytes);
        let table = if story { auxiliary_tables(&parsed).remove("stable-table").unwrap() } else { tables(&parsed)[0] };
        let native = &table["details"]["nativeTableProperties"];
        assert_eq!(native["wholeDeletion"][0]["cellTexts"], json!([["A😀\u{fffc}B"]]));
        assert!(native.get("deletedRows").is_none());
        let paragraph = &table["children"][0]["children"][0];
        let images: Vec<_> = paragraph["details"]["inlines"].as_array().unwrap().iter()
            .filter(|item| item.get("documentImageRef").is_some()).collect();
        assert_eq!(images.len(), 1);
        assert_eq!(images[0]["start"], 3);
        assert_eq!(images[0]["end"], 4);
        assert_eq!(images[0]["documentImageRef"]["image"]["src"], src);
        assert_eq!(images[0]["documentImageRef"]["imageId"], "picture");
        let image = &images[0]["documentImageRef"]["image"];
        assert_eq!(image["wrappingStyle"], wrapping);
        if wrapping != "inline" {
            assert!(xml.contains("<wp:anchor "));
            assert_eq!(image["positionH"]["relativeFrom"], 1);
            assert_eq!(image["positionH"]["posOffset"].as_f64(), Some(-3.0));
            assert_eq!(image["positionV"]["posOffset"].as_f64(), Some(8.0));
            assert_eq!(image["distances"]["right"].as_f64(), Some(5.0));
            assert_eq!(image["layer"], 17);
            if wrapping == "wrapSquare" { assert_eq!(image["wrapSide"], "largest"); }
        }
        assert!(paragraph["details"].get("archivedDrawingTokens").is_none());
    }
}


#[test]
fn archived_row_picture_next_to_closed_field_preserves_both_offsets() {
    let src = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==";
    for before in [true, false] {
        let mut document = model();
        document["blocks"][0]["metadata"]["table"]["rows"] = json!([
            {"id":"live-row","cells":[cell("live-cell", "Keep")]}
        ]);
        let mut removed = cell("retired-cell", "2026");
        let picture = json!({"id":"picture-run","text":"\u{fffc}","metadata":{"imageAtom":{
            "version":1,"imageId":"retired-picture","runId":"picture-run",
            "image":{"src":src,"width":40,"height":30,"alt":"Adjacent","wrappingStyle":"inline"}}}});
        let block = &mut removed["blocks"][0];
        block["runs"].as_array_mut().unwrap().insert(if before { 0 } else { 1 }, picture);
        let start = usize::from(before);
        block["metadata"]["documentTextFields"] = json!({"version":1,"fields":[{
            "id":"retained-date","field":"DATE","instruction":"DATE","startOffset":start,
            "endOffset":start+4,"locked":true
        }]});
        document["metadata"]["documentRevisions"] = json!({"version":1,"tracking":true,
            "changes":[],"unresolved":[],"tableRows":[{"kind":"deletion","id":"review-picture",
                "tableId":"stable-table","rowId":"removed","author":"Editor","beforeRowId":"live-row",
                "header":false,"row":{"id":"removed","cells":[removed]}}]});
        let bytes = export(&document);
        let parsed = reopen(&bytes);
        let row = &tables(&parsed)[0]["details"]["nativeTableProperties"]["deletedRows"][0];
        let details = &row["table"]["children"][0]["children"][0]["details"];
        let field = &details["documentTextFields"]["fields"][0];
        assert_eq!(field["id"], "retained-date");
        assert_eq!(field["cachedResult"], "2026");
        assert_eq!(field["startOffset"], start);
        assert_eq!(field["endOffset"], start + 4);
        let image = details["inlines"].as_array().unwrap().iter()
            .find(|item| item.get("documentImageRef").is_some()).unwrap();
        assert_eq!(image["start"], if before { 0 } else { 4 });
        assert_eq!(image["documentImageRef"]["image"]["src"], src);
    }
}
