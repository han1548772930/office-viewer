//! Deferred projection/native-package drafts. No Office acceptance is implied.
use std::io::{Cursor, Read};

use office_io_common::{chart_xml, document_content_controls::CONTROL_SOURCE_PART};
use serde_json::{Value, json};

use super::prepare;

fn paragraph(id: &str, text: &str) -> Value {
    json!({"id":id,"type":"paragraph","level":0,"runs":[{"text":text}],"style":{},"metadata":{}})
}

fn structure(kind: &str, id: &str, children: Vec<Value>) -> Value {
    let mut result = json!({"id":id,"type":kind,"level":0,"runs":[],"style":{},"metadata":{},"children":children});
    if kind == "code" {
        result["code"] = json!({"language":"rust","showLineNumbers":true,"tabSize":4,"wrap":false});
    }
    if kind == "callout" {
        result["callout"] = json!({"icon":"💡","showIcon":true,"backgroundColor":"#eef6ff","borderColor":"#a8c7e8","borderWidth":1,"borderOpacity":0.5,
      "borderStyle":"dashed","borderRadius":6,"paddingTop":12,"paddingRight":12,"paddingBottom":12,"paddingLeft":12,"iconSize":18,"iconGap":10});
    }
    result
}

fn columns() -> Value {
    json!({"id":"columns","type":"columns","level":0,"runs":[],"style":{},"metadata":{},"columns":{"version":1,"gap":20,"horizontalPadding":8,
      "minHeight":81,"layout":"fixed","responsive":"shrink","columns":[
        {"id":"left","widthRatio":1,"blocks":[paragraph("left-p","Left native text")]},
        {"id":"right","widthRatio":2,"blocks":[paragraph("right-p","Right native text")]}]}})
}

fn model(blocks: Vec<Value>) -> Value {
    json!({"kind":"document","name":"Native structures","blocks":blocks})
}
fn bytes(model: &Value) -> Vec<u8> {
    crate::export_docx_bytes(&model.to_string()).unwrap().0
}
fn part(bytes: &[u8], path: &str) -> String {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut xml = String::new();
    archive
        .by_name(path)
        .unwrap()
        .read_to_string(&mut xml)
        .unwrap();
    xml
}
fn descriptors(bytes: &[u8]) -> Vec<Value> {
    let root = chart_xml::parse(&part(bytes, CONTROL_SOURCE_PART)).unwrap();
    root.children
        .iter()
        .map(|entry| serde_json::from_str(&entry.text).unwrap())
        .collect()
}

#[test]
fn all_four_containers_have_editable_native_tables_and_property_only_sdt_sources() {
    let input = model(vec![
        columns(),
        structure("quote", "quote", vec![paragraph("q", "Quote native text")]),
        structure(
            "callout",
            "callout",
            vec![paragraph("a", "Callout native text")],
        ),
        structure("code", "code", vec![paragraph("c", "Code native text\t😀")]),
    ]);
    let before = input.clone();
    let bytes = bytes(&input);
    let xml = part(&bytes, "word/document.xml");
    for text in [
        "Left native text",
        "Right native text",
        "Quote native text",
        "Callout native text",
        "Code native text",
    ] {
        assert!(xml.contains(text), "{text}");
    }
    let root = chart_xml::parse(&xml).unwrap();
    assert_eq!(root.descendants("tbl").len(), 4);
    let sources = descriptors(&bytes);
    assert_eq!(sources.len(), 4);
    for entry in sources {
        let source = &entry["properties"]["metadata"]["officeStructure"];
        assert_eq!(source["version"], 1);
        assert!(source["block"].get("children").is_none());
        assert!(source["block"].get("runs").is_none());
        for column in source["block"]["columns"]["columns"]
            .as_array()
            .into_iter()
            .flatten()
        {
            assert!(column.get("blocks").is_none());
        }
    }
    let sidecar = part(&bytes, CONTROL_SOURCE_PART);
    for text in [
        "Left native text",
        "Quote native text",
        "Callout native text",
        "Code native text",
    ] {
        assert!(!sidecar.contains(text));
    }
    assert_eq!(
        input, before,
        "serialization must not rewrite the caller's editable document"
    );
}

#[test]
fn independent_column_widths_spacing_and_minimum_height_are_real_word_properties() {
    let bytes = bytes(&model(vec![columns()]));
    let xml = part(&bytes, "word/document.xml");
    let root = chart_xml::parse(&xml).unwrap();
    let tables = root.descendants("tbl");
    let table = tables[0];
    let widths = table
        .child("tblGrid")
        .unwrap()
        .children
        .iter()
        .map(|node| {
            node.attribute_ns(super::super::source_xml::WORD_NAMESPACE, "w")
                .unwrap()
                .parse::<u32>()
                .unwrap()
        })
        .collect::<Vec<_>>();
    assert_eq!(widths[1] - 150, (widths[0] - 150) * 2);
    let height = table
        .child("tr")
        .unwrap()
        .child("trPr")
        .unwrap()
        .child("trHeight")
        .unwrap();
    assert_eq!(
        height.attribute_ns(super::super::source_xml::WORD_NAMESPACE, "hRule"),
        Some("atLeast")
    );
    assert_eq!(
        height.attribute_ns(super::super::source_xml::WORD_NAMESPACE, "val"),
        Some("1215")
    );
    assert!(
        xml.contains("w:w=\"270\""),
        "the inner half-gap and padding must be actual cell margins"
    );
}

#[test]
fn callout_icon_and_code_numbers_remain_actual_native_text_not_fallback_json() {
    let projected = prepare(model(vec![
        structure("callout", "callout", vec![paragraph("body", "Body")]),
        structure(
            "code",
            "code",
            vec![paragraph("one", "let x = 1;"), paragraph("two", "\tx + 1")],
        ),
    ]))
    .unwrap();
    let code = &projected["blocks"][1]["metadata"]["table"];
    let cells = code["rows"][0]["cells"].as_array().unwrap();
    assert_eq!(cells[0]["blocks"][0]["runs"][0]["text"], "1");
    assert_eq!(cells[0]["blocks"][1]["runs"][0]["text"], "2");
    assert_eq!(cells[1]["blocks"][0]["style"]["wordWrap"], false);
    assert_eq!(cells[1]["blocks"][0]["runs"][0]["fontFamily"], "Consolas");
    let xml = part(&bytes(&projected), "word/document.xml");
    assert!(
        !xml.contains("w:pos=\"480\""),
        "without real metrics the writer must not fabricate an 8px tab grid"
    );
    assert!(xml.contains("💡"));
    assert!(xml.contains("<w:tab/>"));
}

#[test]
fn nested_tables_images_lists_fields_heading_flags_and_user_sdts_share_the_existing_writers() {
    let mut heading = paragraph("heading", "Native heading");
    heading["type"] = json!("heading");
    heading["level"] = json!(1);
    heading["metadata"]["headingCollapsed"] = json!(false);
    let mut numbered = paragraph("numbered", "Numbered native text");
    numbered["type"] = json!("numbered");
    let mut field = paragraph("field", "42");
    field["metadata"]["documentTextFields"] = json!({"version":1,"fields":[{"id":"answer","field":"DOCVARIABLE","instruction":"DOCVARIABLE answer","startOffset":0,"endOffset":2}]});
    let image = json!({"id":"image","type":"image","runs":[],"metadata":{"image":{"src":"data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==","width":16,"height":16,"alt":"Native pixel"}}});
    let table = json!({"id":"nested","type":"table","runs":[],"metadata":{"table":{"rows":[{"cells":[{"rowSpan":1,"colSpan":1,"style":{},"blocks":[heading,numbered,field,image]}]}]}}});
    let mut input = model(vec![structure("quote", "quote", vec![table])]);
    input["contentControls"] = json!([{"id":"authored","type":"richText","placement":"inline","blockId":"numbered","startOffset":0,"endOffset":8,"tag":"author-tag","alias":"User control","lock":"sdtLocked"}]);
    let bytes = bytes(&input);
    let xml = part(&bytes, "word/document.xml");
    for contract in [
        "DOCVARIABLE answer",
        "collapsed",
        "author-tag",
        "User control",
        "sdtLocked",
    ] {
        assert!(xml.contains(contract), "{contract}");
    }
    let tree = chart_xml::parse(&xml).unwrap();
    for element in ["tbl", "drawing", "numPr"] {
        assert!(!tree.descendants(element).is_empty(), "{element}");
    }
    let archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    assert!(archive.file_names().any(|path| {
        path.expect("valid ZIP member name")
            .starts_with("word/media/")
    }));
}

#[test]
fn header_footer_notes_and_active_and_dormant_special_stories_are_projected_once() {
    let content = |id: &str| json!({"blocks":[structure("quote",id,vec![paragraph(&format!("{id}-p"),id)])],"runs":[],"paragraphs":[]});
    let mut active = content("separator");
    active["metadata"] = json!({"univerNoteDecorationSource":{"version":1,"kind":"footnote","type":"separator","noteId":"special-active"}});
    let mut dormant = content("dormant");
    dormant["metadata"] = json!({"univerNoteDecorationSource":{"version":1,"kind":"footnote","type":"continuationNotice","noteId":"special-dormant"}});
    let mut input = model(vec![paragraph("body", "Body")]);
    input["sectionHeaderFooters"] =
        json!({"first":{"storyContent":{"header":content("header"),"footer":content("footer")}}});
    input["footnotes"] = json!({"fn":{"id":"fn","content":content("note")}});
    input["noteSettings"] = json!({"footnote":{"separator":active.clone(),"metadata":{"officeDormantNoteDecorations":{"version":1,"contents":[active,dormant]}}}});
    let projected = prepare(input).unwrap();
    assert_eq!(projected["contentControls"].as_array().unwrap().len(), 5);
    assert_eq!(
        projected["footnotes"]["fn"]["content"]["blocks"][0]["type"],
        "table"
    );
    assert_eq!(
        projected["noteSettings"]["footnote"]["separator"],
        projected["noteSettings"]["footnote"]["metadata"]["officeDormantNoteDecorations"]["contents"]
            [0]
    );
    assert_eq!(
        projected["noteSettings"]["footnote"]["metadata"]["officeDormantNoteDecorations"]["contents"]
            [1]["blocks"][0]["type"],
        "table"
    );
}

#[test]
fn legacy_story_lock_endpoints_follow_authored_text_after_icon_and_line_number_insertion() {
    let story = json!({"blocks":[structure("callout","callout",vec![paragraph("locked","a😀b")]),structure("code","code",vec![paragraph("code-p","tail")])],
      "runs":[],"paragraphs":[],"locks":[{"id":"authored","lock":"contentLocked","startOffset":1,"endOffset":3},{"id":"end","lock":"sdtLocked","startOffset":5,"endOffset":9}]});
    let mut input = model(vec![paragraph("body", "Body")]);
    input["sectionHeaderFooters"] = json!({"first":{"storyContent":{"header":story}}});
    let projected = prepare(input).unwrap();
    let locks = &projected["sectionHeaderFooters"]["first"]["storyContent"]["header"]["locks"];
    assert_eq!(locks[0]["startOffset"], 4);
    assert_eq!(locks[0]["endOffset"], 6);
    assert_eq!(locks[1]["startOffset"], 10);
    assert_eq!(locks[1]["endOffset"], 14);
}

#[test]
fn legacy_story_lock_field_objects_use_the_same_projection_as_the_ordinary_lock_writer() {
    let mut page = paragraph("page", "123");
    page["metadata"]["documentTextFields"] = json!({"version":1,"fields":[{"id":"page-field","field":"PAGE","startOffset":0,"endOffset":3}]});
    let mut input = model(vec![paragraph("body", "Body")]);
    input["sectionHeaderFooters"] = json!({"first":{"storyContent":{"header":{"blocks":[page,structure("callout","callout",vec![paragraph("tail","x😀y")])],
      "runs":[],"paragraphs":[],"locks":[{"id":"tail","lock":"contentLocked","startOffset":3,"endOffset":5}]}}}});
    let projected = prepare(input).unwrap();
    let lock = &projected["sectionHeaderFooters"]["first"]["storyContent"]["header"]["locks"][0];
    assert_eq!(lock["startOffset"], 6);
    assert_eq!(lock["endOffset"], 8);
}

#[test]
fn retained_native_unknown_table_and_boundary_properties_survive_text_only_edits() {
    let mut quote = structure(
        "quote",
        "quote",
        vec![paragraph("text", "Current native text")],
    );
    let initial = prepare(model(vec![quote.clone()])).unwrap();
    let mut table = initial["blocks"][0]["metadata"]["table"].clone();
    for row in table["rows"].as_array_mut().unwrap() {
        for cell in row["cells"].as_array_mut().unwrap() {
            cell.as_object_mut().unwrap().remove("blocks");
        }
    }
    table["style"]["indent"] = json!(7);
    quote["metadata"]["officeStructureNative"] =
        json!({"version":1,"table":table,"author":super::author(&quote).unwrap()});
    quote["metadata"]["officeStructureBoundary"] = json!({"id":"old-boundary","type":"richText","tag":"office-structure:v1:quote","alias":"Source alias","lock":"sdtLocked",
      "rawSdtPr":"<w:sdtPr xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:f=\"urn:future\"><w:id w:val=\"91\"/><f:unmanaged f:hint=\"keep\"/></w:sdtPr>"});
    let projected = prepare(model(vec![quote])).unwrap();
    assert_eq!(
        projected["blocks"][0]["metadata"]["table"]["style"]["indent"],
        7
    );
    let xml = part(&bytes(&projected), "word/document.xml");
    for contract in [
        "Source alias",
        "sdtLocked",
        "unmanaged",
        "hint=\"keep\"",
        "Current native text",
    ] {
        assert!(xml.contains(contract));
    }
}

#[test]
fn a_changed_code_font_setting_applies_while_text_only_native_save_keeps_current_run_fonts() {
    for changed in [false, true] {
        let mut block = structure(
            "code",
            "code",
            vec![paragraph("text", "Word changed this font")],
        );
        block["children"][0]["runs"][0]["fontFamily"] = json!("Word native font");
        block["metadata"]["documentCodeFontFamily"] = json!("New code font");
        let mut baseline = super::author(&block).unwrap();
        if changed {
            baseline["metadata"]["documentCodeFontFamily"] = json!("Old code font");
        }
        block["metadata"]["officeStructureNative"] = json!({"version":1,"author":baseline,"table":super::layout::table(&block,650.0,&[1,1]).unwrap()});
        let projected = prepare(model(vec![block])).unwrap();
        let font = &projected["blocks"][0]["metadata"]["table"]["rows"][0]["cells"][1]["blocks"][0]
            ["runs"][0]["fontFamily"];
        assert_eq!(
            font,
            if changed {
                "New code font"
            } else {
                "Word native font"
            }
        );
    }
}

#[test]
fn deepest_authored_whole_block_control_is_the_parent_and_all_user_wrappers_remain() {
    let mut input = model(vec![structure(
        "quote",
        "quote",
        vec![paragraph("text", "Text")],
    )]);
    input["contentControls"] = json!([{"id":"outer","type":"richText","placement":"block","blockId":"text","blockRange":{"blockIds":["quote"]},"startOffset":0,"endOffset":4},
      {"id":"middle","parentId":"outer","type":"richText","placement":"block","blockId":"text","blockRange":{"blockIds":["quote"]},"startOffset":0,"endOffset":4},
      {"id":"inner","parentId":"middle","type":"richText","placement":"block","blockId":"text","blockRange":{"blockIds":["quote"]},"startOffset":0,"endOffset":4}]);
    let projected = prepare(input).unwrap();
    let controls = projected["contentControls"].as_array().unwrap();
    assert_eq!(controls.len(), 4);
    assert_eq!(controls.last().unwrap()["parentId"], "inner");
    assert_eq!(
        chart_xml::parse(&part(&bytes(&projected), "word/document.xml"))
            .unwrap()
            .descendants("sdt")
            .len(),
        4
    );
}

#[test]
fn object_only_empty_columns_have_real_owned_input_paragraphs() {
    let mut group = columns();
    group["columns"]["columns"][0]["blocks"] = json!([]);
    let projected = prepare(model(vec![group])).unwrap();
    let blocks = &projected["blocks"][0]["metadata"]["table"]["rows"][0]["cells"][0]["blocks"];
    assert_eq!(blocks.as_array().unwrap().len(), 1);
    assert_eq!(blocks[0]["type"], "paragraph");
    assert!(
        blocks[0]["id"]
            .as_str()
            .unwrap()
            .starts_with("office-structure:empty:")
    );
    assert!(!bytes(&projected).is_empty());
}

#[test]
fn invalid_multiple_owners_deep_trees_properties_and_surrogate_lock_boundaries_reject_atomically() {
    let mut duplicate = columns();
    duplicate["columns"]["columns"][1]["blocks"][0]["id"] = json!("left-p");
    assert!(prepare(model(vec![duplicate])).is_err());
    let mut nested = paragraph("deep", "Deep");
    for index in 0..66 {
        nested = structure("quote", &format!("q-{index}"), vec![nested]);
    }
    assert!(prepare(model(vec![nested])).is_err());
    let mut input = model(vec![structure(
        "quote",
        "huge",
        vec![paragraph("text", "Text")],
    )]);
    input["blocks"][0]["metadata"]["authorValue"] = json!("x".repeat(8 * 1024 * 1024));
    assert!(prepare(input).is_err());
    let mut input = model(vec![paragraph("body", "Body")]);
    input["sectionHeaderFooters"] = json!({"first":{"storyContent":{"header":{"blocks":[structure("callout","callout",vec![paragraph("text","a😀b")])],"locks":[{"id":"split","lock":"contentLocked","startOffset":2,"endOffset":3}]}}}});
    assert!(prepare(input).unwrap_err().message.contains("surrogate"));
}

#[test]
fn documents_without_modern_containers_keep_their_existing_writer_contract() {
    let input = json!({"kind":"document","blocks":[{"type":"paragraph","runs":[{"text":"No ID was required by the ordinary writer"}]}]});
    assert_eq!(prepare(input.clone()).unwrap(), input);
}

#[test]
fn changing_container_appearance_keeps_the_native_table_row_and_cell_property_capsules() {
    let mut block = structure("callout", "callout", vec![paragraph("text", "Body")]);
    let baseline = super::author(&block).unwrap();
    let mut table = super::layout::table(&block, 650.0, &[1, 1]).unwrap();
    table["style"]["nativeProperties"] = json!({"propertiesXml":"table future attributes"});
    table["rows"][0]["style"] =
        json!({"nativeProperties":{"propertiesXml":"row future attributes"}});
    table["rows"][0]["cells"][1]["style"]["nativeProperties"] =
        json!({"propertiesXml":"body cell future attributes"});
    block["metadata"]["officeStructureNative"] =
        json!({"version":1,"table":table,"author":baseline});
    block["callout"]["backgroundColor"] = json!("#abcdef");
    let projected = prepare(model(vec![block])).unwrap();
    let table = &projected["blocks"][0]["metadata"]["table"];
    assert_eq!(table["style"]["fill"], "#abcdef");
    assert_eq!(
        table["style"]["nativeProperties"]["propertiesXml"],
        "table future attributes"
    );
    assert_eq!(
        table["rows"][0]["style"]["nativeProperties"]["propertiesXml"],
        "row future attributes"
    );
    assert_eq!(
        table["rows"][0]["cells"][1]["style"]["nativeProperties"]["propertiesXml"],
        "body cell future attributes"
    );
}

#[test]
fn native_tab_sources_without_current_measurements_are_preserved_instead_of_replaced_by_fixed_widths()
 {
    let xml = "<w:pPr xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:f=\"urn:future\"><w:tabs f:hint=\"keep-root\"><w:tab f:hint=\"keep-stop\" w:val=\"right\" w:pos=\"730\"/></w:tabs><w:spacing w:line=\"240\"/></w:pPr>";
    for changed in [false, true] {
        let mut block = structure("code", "code", vec![paragraph("text", "Current text")]);
        let baseline = super::author(&block).unwrap();
        let table = super::layout::table(&block, 650.0, &[1, 1]).unwrap();
        block["metadata"]["officeStructureNative"] =
            json!({"version":1,"author":baseline,"table":table});
        if changed {
            block["code"]["tabSize"] = json!(8);
        }
        let projected = prepare(model(vec![block])).unwrap();
        let paragraph =
            &projected["blocks"][0]["metadata"]["table"]["rows"][0]["cells"][1]["blocks"][0];
        let result = super::code::properties(xml.to_owned(), paragraph, &mut Vec::new()).unwrap();
        assert_eq!(
            result, xml,
            "both raw cases retain the actual native source until a current font measurement is supplied"
        );
    }
}

#[test]
fn linked_or_unreferenced_stored_headers_do_not_allocate_unwritten_native_boundary_controls() {
    let mut input = model(vec![
        paragraph("body", "Body"),
        json!({"id":"next","type":"sectionBreak","runs":[],"metadata":{}}),
    ]);
    input["sectionHeaderFooters"] = json!({"first":{"storyContent":{"header":{"blocks":[structure("quote","live",vec![paragraph("live-p","Live")])]}}},
      "next":{"linkToPrevious":true,"storyContent":{"header":{"blocks":[structure("quote","linked-dormant",vec![paragraph("dormant-p","Dormant")])]}}}});
    let projected = prepare(input).unwrap();
    assert_eq!(projected["contentControls"].as_array().unwrap().len(), 1);
    assert_eq!(
        projected["sectionHeaderFooters"]["first"]["storyContent"]["header"]["blocks"][0]["type"],
        "table"
    );
    assert_eq!(
        projected["sectionHeaderFooters"]["next"]["storyContent"]["header"]["blocks"][0]["type"],
        "quote"
    );
}
