use std::io::{Cursor, Read, Write};

use office_io_common::sheet_rich_links;
use serde_json::{Value, json};

use crate::parser;

fn workbook() -> Value {
    json!({"kind":"workbook", "sheets":[
        {"id":"links", "name":"Links", "cells":{
            "A1":{"value":"one · 👩‍💻two", "richText":[
                {"text":"one", "font":{"bold":true}, "hyperlink":"https://example.test/one", "hyperlinkId":"first", "hyperlinkTooltip":"First tip"},
                {"text":" · "},
                {"text":"👩‍💻two", "hyperlink":"#gid=target&range=B2", "hyperlinkId":"second"}
            ]},
            "A2":{"value":"only", "richText":[{"text":"only", "hyperlink":"https://example.test/uniform", "hyperlinkId":"uniform", "hyperlinkTooltip":"Uniform tip"}]},
            "A3":{"value":"whole", "hyperlink":"https://example.test/legacy", "metadata":{"hyperlinkTooltip":"Whole tip"}}
        }},
        {"id":"target", "name":"Next Sheet", "cells":{}}
    ]})
}

fn parsed(bytes: &[u8]) -> Value {
    serde_json::to_value(parser::parse_office_bytes(bytes, "links.xlsx").expect("open writer XLSX"))
        .expect("serialize workbook payload")
}

fn worksheet(bytes: &[u8]) -> String {
    let mut zip = zip::ZipArchive::new(Cursor::new(bytes)).expect("workbook ZIP");
    let mut xml = String::new();
    zip.by_name("xl/worksheets/sheet1.xml").expect("worksheet part")
        .read_to_string(&mut xml).expect("UTF-8 worksheet XML");
    xml
}

fn rewrite_part(bytes: &[u8], path: &str, transform: impl Fn(&str) -> String) -> Vec<u8> {
    let mut zip = zip::ZipArchive::new(Cursor::new(bytes)).expect("workbook ZIP");
    let mut output = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..zip.len() {
        let mut entry = zip.by_index(index).expect("existing package entry");
        let name = entry.name().expect("entry file name").into_owned();
        let mut data = Vec::new();
        entry.read_to_end(&mut data).expect("read package entry");
        if name == path { data = transform(std::str::from_utf8(&data).expect("UTF-8 source part")).into_bytes(); }
        output.start_file(name, zip::write::SimpleFileOptions::default()).expect("start package entry");
        output.write_all(&data).expect("write package entry");
    }
    output.finish().expect("complete XLSX package").into_inner()
}

#[test]
fn range_links_roundtrip_and_only_a_whole_link_projects_to_native_hyperlink() {
    let (bytes, warnings) = office_writer::export_xlsx_bytes(&workbook().to_string()).expect("write hyperlinks");
    let xml = worksheet(&bytes);
    assert!(xml.contains(sheet_rich_links::EXTENSION_URI), "multi-link source is embedded in worksheet extension");
    assert!(!xml.contains("<hyperlink ref=\"A1\""), "partial links would change meaning as whole-cell native links");
    assert!(xml.contains("<hyperlink ref=\"A2\" r:id=\"rIdHyperlink1\" tooltip=\"Uniform tip\"/>"), "uniform link has the native projection");
    assert!(xml.contains("tooltip=\"Whole tip\""), "existing whole-cell link keeps native tooltip");
    assert!(warnings.iter().any(|warning| warning.code == "RICH_CELL_HYPERLINK_PROJECTION"), "limited native projection is disclosed");
    let data = parsed(&bytes);
    let cells = data["payload"]["data"]["sheets"][0]["cells"].as_array().expect("parsed cells");
    assert_eq!(cells[0]["richText"][0]["hyperlinkTooltip"], "First tip");
    assert_eq!(cells[0]["richText"][0]["font"]["bold"], true);
    assert!(cells[0]["richText"][1]["hyperlink"].is_null(), "the unlinked middle run stays plain");
    assert_eq!(cells[0]["richText"][2]["hyperlink"], "#'Next Sheet'!B2");
    assert_eq!(cells[0]["richText"][2]["hyperlinkId"], "second");
    assert_eq!(cells[0]["richText"][2]["text"], "👩‍💻two");
    assert!(cells[1]["hyperlink"].is_null(), "uniform projection restores the authored rich hyperlink");
    assert_eq!(cells[1]["richText"][0]["hyperlinkId"], "uniform");
    assert_eq!(cells[2]["hyperlinkTooltip"], "Whole tip");
}

#[test]
fn external_cell_text_or_native_link_edits_leave_current_xlsx_content_authoritative() {
    let (bytes, _) = office_writer::export_xlsx_bytes(&workbook().to_string()).expect("write hyperlinks");
    let edited = rewrite_part(&bytes, "xl/worksheets/sheet1.xml", |xml| xml.replace(">one</t>", ">edited</t>"));
    let edited = rewrite_part(&edited, "xl/worksheets/_rels/sheet1.xml.rels", |xml| {
        xml.replace("https://example.test/uniform", "https://example.test/native-edit")
    });
    let data = parsed(&edited);
    let cells = data["payload"]["data"]["sheets"][0]["cells"].as_array().expect("parsed cells");
    assert_eq!(cells[0]["value"], "edited · 👩‍💻two");
    assert!(cells[0]["richText"][0]["hyperlink"].is_null(), "stale offsets cannot attach an old link to new text");
    assert_eq!(cells[1]["hyperlink"], "https://example.test/native-edit");
    assert!(cells[1]["richText"][0]["hyperlink"].is_null(), "external hyperlink relationship wins over outdated project metadata");
}

#[test]
fn named_links_have_native_targets_and_runtime_unit_links_remain_guarded_author_data() {
    let input = json!({"kind":"workbook", "metadata":{"definedNames":[
        {"id":"report-name", "name":"Report", "refersTo":"Links!$B$2:$D$4"}
    ]}, "sheets":[{"id":"links", "name":"Links", "cells":{
        "A1":{"value":"Named report", "hyperlink":"#rangeid=report-name"},
        "A2":{"value":"partial report", "richText":[
            {"text":"partial "}, {"text":"report", "hyperlink":"#rangeid=report-name", "hyperlinkId":"named"}
        ]},
        "A3":{"value":"Remote", "hyperlink":"#gid=remote&range=B2&unitid=other-unit", "metadata":{"hyperlinkTooltip":"Open remote"}}
    }}]});
    let (bytes, warnings) = office_writer::export_xlsx_bytes(&input.to_string())
        .expect("write native named links and author runtime targets");
    let xml = worksheet(&bytes);
    assert!(xml.contains("<hyperlink ref=\"A1\" location=\"Report\""),
        "native Excel location uses the exported defined name, not the opaque runtime ID");
    assert!(!xml.contains("<hyperlink ref=\"A3\""),
        "a runtime unit ID cannot be misrepresented as an external file path");
    assert!(warnings.iter().any(|warning| warning.code == "RICH_CELL_HYPERLINK_PROJECTION"),
        "native projection limits remain visible to the export caller");
    let data = parsed(&bytes);
    let cells = data["payload"]["data"]["sheets"][0]["cells"].as_array().expect("parsed cells");
    assert_eq!(cells[0]["hyperlink"], "#Report", "the native name remains the link target");
    assert_eq!(cells[1]["richText"][1]["hyperlink"], "#Report", "the partial named span stays separate");
    assert_eq!(cells[2]["richText"][0]["hyperlink"], "#gid=remote&range=B2&unitid=other-unit",
        "the guarded author link can still navigate when its target unit is reopened");
    assert_eq!(cells[2]["richText"][0]["hyperlinkTooltip"], "Open remote",
        "the tooltip follows the preserved span");
}
