//! Deferred real DOCX shape writer -> one Duke parser contracts.
use serde_json::{Value, json};
use std::io::{Cursor, Read, Write};
fn model(wrap: &str) -> Value {
    let placement = if wrap == "inline" {
        json!({"anchor":{"paragraphId":"body","runId":"shape-run"},"wrappingStyle":wrap})
    } else {
        json!({"anchor":{"paragraphId":"body","runId":"shape-run"},"wrappingStyle":wrap,"positionH":{"relativeFrom":0,"posOffset":37},"positionV":{"relativeFrom":1,"posOffset":18},"distances":{"top":3,"bottom":4,"left":5,"right":6},"wrapSide":"both","allowOverlap":false})
    };
    json!({"kind":"document","id":"doc","name":"Native Word Shapes","page":{"width":816,"height":1056,"marginTop":72,"marginBottom":72,"marginLeft":72,"marginRight":72},"blocks":[{"id":"body","type":"paragraph","style":{"align":"left","lineHeight":1.5,"spaceBefore":0,"spaceAfter":0,"indent":0},"runs":[{"id":"before","text":"Before 😀 "},{"id":"shape-run","text":"\u{fffc}","metadata":{"shapeAtom":{"version":1,"shapeId":"shape","runId":"shape-run"}}},{"id":"after","text":" After"}]}],"shapes":[{"id":"shape","name":"Editable shape","geometry":{"width":120,"height":80,"matrix":{"a":1,"b":0,"c":0,"d":1,"e":0,"f":0}},"source":{"kind":"preset","preset":"roundRect","adjustments":{"adj":14000}},"shapeData":{"version":1,"fill":{"kind":"solid","color":"rgba(255,0,0,0.4)"},"text":{"text":"Actual 中文 😀","fontSize":16}},"placement":placement}]})
}
fn encode(model: &Value) -> Vec<u8> {
    office_writer::export_docx_bytes(&model.to_string())
        .unwrap()
        .0
}
fn payload(bytes: &[u8]) -> Value {
    serde_json::to_value(crate::parser::parse_document_bytes(bytes, "shape.docx").unwrap()).unwrap()
        ["payload"]["data"]
        .clone()
}
fn text(bytes: &[u8], path: &str) -> String {
    let mut zip = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut result = String::new();
    zip.by_name(path)
        .unwrap()
        .read_to_string(&mut result)
        .unwrap();
    result
}
fn rewrite(
    bytes: &[u8],
    mut edit: impl FnMut(String, Vec<u8>) -> Option<(String, Vec<u8>)>,
) -> Vec<u8> {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default()
        .compression_method(zip::CompressionMethod::Deflated);
    for index in 0..archive.len() {
        let mut part = archive.by_index(index).unwrap();
        let name = part.name().unwrap().into_owned();
        let mut bytes = Vec::new();
        part.read_to_end(&mut bytes).unwrap();
        if let Some((name, bytes)) = edit(name, bytes) {
            writer.start_file(name, options).unwrap();
            writer.write_all(&bytes).unwrap();
        }
    }
    writer.finish().unwrap().into_inner()
}
fn edit_text(bytes: &[u8], path: &str, edit: impl Fn(String) -> String) -> Vec<u8> {
    rewrite(bytes, |name, bytes| {
        let bytes = if name == path {
            edit(String::from_utf8(bytes).unwrap()).into_bytes()
        } else {
            bytes
        };
        Some((name, bytes))
    })
}
fn grouped_model() -> Value {
    let mut model = model("inline");
    let mut child = model["shapes"][0].clone();
    child["id"] = json!("second");
    child["geometry"]["matrix"]["e"] = json!(160);
    child["placement"]["anchor"]["runId"] = json!("second-run");
    model["shapes"].as_array_mut().unwrap().push(child);
    model["blocks"][0]["runs"].as_array_mut().unwrap().push(json!({"id":"second-run","text":"\u{fffc}","metadata":{"shapeAtom":{"version":1,"shapeId":"second","runId":"second-run"}}}));
    let frame = json!({"width":280,"height":80,"matrix":{"a":1,"b":0,"c":0,"d":1,"e":0,"f":0}});
    model["drawingState"] = json!({"version":1,"revision":2,"groups":[{"id":"nested","members":[{"kind":"shape","id":"shape"}],"frame":frame},{"id":"outer","members":[{"kind":"group","id":"nested"},{"kind":"shape","id":"second"}],"frame":frame}],"rootOrder":[{"kind":"group","id":"outer"}]});
    model
}
fn remove_source(bytes: &[u8]) -> Vec<u8> {
    let bytes = rewrite(bytes, |name, bytes| {
        (name != office_io_common::document_shape::SOURCE_PART).then_some((name, bytes))
    });
    edit_text(&bytes, "word/_rels/document.xml.rels", |source| {
        let mut root = office_io_common::conditional_format_xml::parse(&source).unwrap();
        root.replace_children(
            |node| node.attribute_ns("", "Id") == Some("rIdDocumentShapes"),
            Vec::new(),
        );
        root.render()
    })
}

#[test]
fn document_group_ink_is_a_native_editable_word_content_part() {
    use office_io_common::conditional_format_xml::parse;
    use office_io_common::document_custom_xml;
    use office_io_common::document_drawing_package::{Package, Part, Relationship};
    use office_io_common::sheet_shape;

    let member = parse(
        r#"<w14:contentPart xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"
        xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" r:id="rIdInk">
        <w14:nvContentPartPr><w14:cNvPr id="67" name="Grouped ink"/></w14:nvContentPartPr>
        <w14:xfrm><a:off x="0" y="0"/><a:ext cx="1143000" cy="762000"/></w14:xfrm>
        </w14:contentPart>"#,
    )
    .expect("parse Word ink member");
    let ink = r##"<ink xmlns="http://www.w3.org/2003/InkML"><definitions><brush xml:id="pen">
        <brushProperty name="color" value="#426AF0"/></brush></definitions>
        <trace brushRef="#pen">0 0, 50 100</trace></ink>"##;
    let package = Package {
        version: 1,
        owner_part: "word/document.xml".into(),
        relationships: vec![Relationship {
            id: "rIdInk".into(),
            kind: format!("{}/customXml", sheet_shape::REL_NS),
            target: "ink/ink1.xml".into(),
            external: false,
        }],
        parts: vec![Part {
            part_name: "word/ink/ink1.xml".into(),
            content_type: "application/inkml+xml".into(),
            data_base64: document_custom_xml::encode_resource(ink.as_bytes()),
            relationships: Vec::new(),
        }],
    };
    let (_, mut shape) =
        crate::office_ink::project_group_member(&member, &member, &package, "shape".into())
            .expect("decode Word ink")
            .expect("project supported ink");
    let mut document = grouped_model();
    shape.placement = Some(document["shapes"][0]["placement"].clone());
    let baseline = sheet_shape::semantic(&shape).expect("record projected shape");
    shape.metadata.as_mut().expect("retain native ink")["officeGroupedInkSource"]["baseline"] =
        baseline;
    document["shapes"][0] = json!(shape);
    let encoded = encode(&document);
    assert!(
        text(&encoded, "word/document.xml").contains("w14:contentPart"),
        "Word group retains a real native ink member"
    );
    let reopened = payload(&remove_source(&encoded));
    let shapes = reopened["documentShapes"]
        .as_array()
        .expect("restore native group shapes");
    let ink = shapes
        .iter()
        .find(|shape| shape["name"] == "Grouped ink")
        .expect("restore editable InkML shape");
    assert_eq!(ink["shapeData"]["stroke"]["fill"]["color"], "#426AF0");
    assert!(ink["metadata"]["officeGroupedInkSource"]["memberXml"].is_string());
}

#[test]
fn document_ink_path_paint_exports_as_editable_word_group() {
    let mut document = model("inline");
    let path = |start, end| {
        json!({
            "width":120,"height":80,"fill":"none","stroke":true,"extrusion":false,
            "commands":[{"kind":"move","values":start},{"kind":"line","values":end}],
        })
    };
    let shape = &mut document["shapes"][0];
    shape["source"] = json!({"kind":"custom","geometry":{
        "adjustments":[],"guides":[{"name":"OfficeStudioFreehand","formula":"val 1"}],
        "handles":[],"connections":[],"textRect":{"left":"l","top":"t","right":"r","bottom":"b"},
        "paths":[path([5,6],[100,55]),path([30,75],[90,8])],
    }});
    shape["shapeData"] = json!({"version":1,"fill":{"kind":"none"},"pathStrokes":[
        {"width":2,"join":"round","cap":"round","fill":{"kind":"solid","color":"#2845b4"}},
        {"width":8,"join":"round","cap":"square","fill":{"kind":"solid","color":"#ffcc11","opacity":0.5}},
    ]});
    let bytes = encode(&document);
    let xml = text(&bytes, "word/document.xml");
    assert!(
        xml.contains("<wpg:wgp") && xml.contains("2845B4") && xml.contains("FFCC11"),
        "the editable Word group carries both native paints"
    );
    let reopened = payload(&bytes);
    assert_eq!(
        reopened["documentShapes"][0]["shapeData"], document["shapes"][0]["shapeData"],
        "matching Word content restores the original layered ink author"
    );
}

#[test]
fn freehand_path_and_page_anchor_survive_native_reopen_without_project_source() {
    let mut document = model("inFrontOfText");
    let shape = &mut document["shapes"][0];
    shape["placement"]["positionV"] = json!({ "relativeFrom": 0, "posOffset": 90 });
    shape["source"] = json!({ "kind": "custom", "geometry": {
        "adjustments": [], "guides": [{ "name": "OfficeStudioFreehand", "formula": "val 1" }],
        "handles": [], "connections": [], "textRect": { "left": "l", "top": "t", "right": "r", "bottom": "b" },
        "paths": [{ "width": 120, "height": 80, "fill": "none", "stroke": true, "extrusion": false,
            "commands": [{ "kind": "move", "values": [4, 4] }, { "kind": "line", "values": [116, 76] }] }]
    } });
    shape["shapeData"] = json!({ "version": 1, "fill": { "kind": "none" },
        "stroke": { "fill": { "kind": "solid", "color": "#facc15", "opacity": 0.38 },
            "width": 8, "join": "round", "cap": "round" } });
    let bytes = encode(&document);
    let xml = text(&bytes, "word/document.xml");
    let native = office_io_common::conditional_format_xml::parse(&xml).expect("Word drawing XML");
    assert!(
        !native.descendants("custGeom").is_empty(),
        "ink must be a native editable path"
    );
    assert!(
        xml.contains("name=\"OfficeStudioFreehand\""),
        "native source retains the guide"
    );
    assert!(
        xml.contains("relativeFrom=\"page\""),
        "the native stroke keeps its page-relative position"
    );
    let reopened = payload(&remove_source(&bytes));
    let shape = &reopened["documentShapes"][0];
    assert_eq!(shape["source"]["kind"], "custom");
    assert_eq!(
        shape["source"]["geometry"]["guides"][0]["name"],
        "OfficeStudioFreehand"
    );
    assert_eq!(shape["placement"]["positionV"]["relativeFrom"], 0);
    assert_eq!(
        shape["placement"]["positionV"]["posOffset"].as_f64(),
        Some(90.0)
    );
}

#[test]
fn grouped_objects_and_text_are_written_inside_the_physical_controlled_cell() {
    let mut document = grouped_model();
    let paragraph = document["blocks"][0].clone();
    let length = paragraph["runs"]
        .as_array()
        .expect("fixture has runs")
        .iter()
        .filter_map(|run| run["text"].as_str())
        .map(|text| text.encode_utf16().count())
        .sum::<usize>();
    document["blocks"][0] = json!({
        "id":"controlled-table","type":"table","runs":[],"metadata":{"table":{"rows":[
            {"id":"row","cells":[{"id":"cell","rowSpan":1,"colSpan":1,"blocks":[paragraph]}]}
        ]}}
    });
    document["contentControls"] = json!([{
        "id":"physical-rich-cell","type":"richText","placement":"block",
        "blockRange":{"blockIds":["body"]},"blockId":"body","startOffset":0,"endOffset":length,
        "metadata":{"nativeTableCellControl":true}
    }]);
    document["shapes"][0]["shapeData"]["text"]["text"] = json!("Edited shape in a real cell");
    let bytes = encode(&document);
    let word = office_io_common::conditional_format_xml::parse(&text(&bytes, "word/document.xml"))
        .expect("valid document XML");
    let cell = word
        .descendants("sdtContent")
        .into_iter()
        .flat_map(|content| content.children)
        .find(|child| child.name == "tc")
        .expect("native SDT owns the whole physical cell");
    assert_eq!(
        cell.descendants("drawing").len(),
        1,
        "the nested WPG is one drawing"
    );
    assert_eq!(
        cell.descendants("wgp").len(),
        1,
        "write the real Word group"
    );
    let reopened = payload(&bytes);
    let control = &reopened["nativeContentControls"][0];
    assert_eq!(control["id"], "physical-rich-cell");
    assert_eq!(control["objectContentCount"], 1);
    assert_eq!(
        control["properties"]["metadata"]["nativeTableCellControl"],
        true
    );
    assert_eq!(reopened["documentShapes"].as_array().map(Vec::len), Some(2));
    assert_eq!(
        reopened["documentShapes"][0]["shapeData"]["text"]["text"],
        "Edited shape in a real cell"
    );
}

fn auxiliary_model() -> Value {
    let seed = model("inline");
    let mut model = seed.clone();
    model["shapes"] = json!([]);
    model["blocks"][0]["runs"] = json!([{"id":"plain-body","text":"Body only"},{"id":"fn-ref","text":"1","metadata":{"note":{"type":"footnote","noteId":"fn"}}},{"id":"en-ref","text":"i","metadata":{"note":{"type":"endnote","noteId":"en"}}}]);
    model["sectionHeaderFooters"] = json!({"first":{"differentFirstPage":true,"differentOddEven":true,"linkToPrevious":false,"storyContent":{}}});
    model["footnotes"] = json!({});
    model["endnotes"] = json!({});
    model["noteSettings"] = json!({"footnote":{},"endnote":{}});
    let insert = |model: &mut Value, id: String, host: Value| {
        let mut paragraph = seed["blocks"][0].clone();
        paragraph["id"] = json!(format!("{id}-p"));
        paragraph["runs"] = json!([{"id":format!("{id}-run"),"text":"\u{fffc}","metadata":{"shapeAtom":{"version":1,"shapeId":id,"runId":format!("{id}-run")}}}]);
        let mut author = seed["shapes"][0].clone();
        author["id"] = json!(id);
        author["shapeData"]["text"]["text"] = json!(format!("Shape in {id}"));
        author["placement"]["anchor"] =
            json!({"paragraphId":format!("{id}-p"),"runId":format!("{id}-run")});
        author["placement"]["host"] = host;
        model["shapes"].as_array_mut().unwrap().push(author);
        json!({"blocks":[paragraph]})
    };
    for story in [
        "header",
        "footer",
        "firstPageHeader",
        "firstPageFooter",
        "evenPageHeader",
        "evenPageFooter",
    ] {
        let content = insert(
            &mut model,
            story.into(),
            json!({"kind":"story","sectionId":"first","story":story}),
        );
        model["sectionHeaderFooters"]["first"]["storyContent"][story] = content;
    }
    for (kind, collection, note_id, reference) in [
        ("footnote", "footnotes", "fn", "fn-ref"),
        ("endnote", "endnotes", "en", "en-ref"),
    ] {
        let content = insert(
            &mut model,
            kind.into(),
            json!({"kind":"note","noteKind":kind,"noteId":note_id}),
        );
        model[collection][note_id] = json!({"id":note_id,"referenceBlockId":"body","referenceRunId":reference,"content":content});
        for decoration in ["separator", "continuationSeparator", "continuationNotice"] {
            let content = insert(
                &mut model,
                format!("{kind}-{decoration}"),
                json!({"kind":"noteDecoration","noteKind":kind,"decoration":decoration}),
            );
            model["noteSettings"][kind][decoration] = content;
        }
    }
    model
}
#[test]
fn native_inline_shape_contains_real_wps_geometry_and_editable_word_text() {
    let bytes = encode(&model("inline"));
    let word = text(&bytes, "word/document.xml");
    assert!(word.contains("<wps:wsp>"));
    assert!(word.contains("<wps:txbx><w:txbxContent>"));
    assert!(word.contains("Actual 中文 😀"));
    assert!(word.contains("prst=\"roundRect\""));
    assert!(word.contains("<wp:inline"));
    assert!(!word.contains("shape-run"));
    let data = payload(&bytes);
    assert_eq!(data["documentShapes"][0]["id"], "shape");
    assert_eq!(
        data["documentShapes"][0]["shapeData"]["text"]["text"],
        "Actual 中文 😀"
    );
    assert!(data["blocks"].as_array().unwrap().iter().any(|block| {
        block["details"]["inlines"].as_array().is_some_and(|runs| {
            runs.iter()
                .any(|run| run["documentShapeRef"]["shapeId"] == "shape")
        })
    }));
}
#[test]
fn all_four_floating_wrap_styles_keep_native_position_and_no_content_duplication() {
    for wrap in [
        "behindText",
        "inFrontOfText",
        "wrapSquare",
        "wrapTopAndBottom",
    ] {
        let bytes = encode(&model(wrap));
        let word = text(&bytes, "word/document.xml");
        assert!(word.contains("<wp:anchor"));
        assert!(
            word.contains(
                "<wp:positionH relativeFrom=\"page\"><wp:posOffset>352425</wp:posOffset>"
            )
        );
        assert!(word.contains(
            "<wp:positionV relativeFrom=\"paragraph\"><wp:posOffset>171450</wp:posOffset>"
        ));
        assert_eq!(word.matches("Actual 中文 😀").count(), 1);
        let data = payload(&bytes);
        assert_eq!(
            data["documentShapes"][0]["placement"]["wrappingStyle"],
            wrap
        );
        assert!(!data["blocks"].as_array().unwrap().iter().any(|block| {
            block["content"]
                .as_str()
                .is_some_and(|text| text.contains("Actual 中文"))
        }));
    }
}
#[test]
fn external_native_text_takes_precedence_over_old_shape_author() {
    let changed = edit_text(&encode(&model("inline")), "word/document.xml", |word| {
        word.replace("Actual 中文 😀", "External edit")
    });
    let data = payload(&changed);
    assert_eq!(
        data["documentShapes"][0]["shapeData"]["text"]["text"],
        "External edit"
    );
    assert_eq!(
        data["documentShapes"][0]["metadata"]["retainedShapeAuthors"][0]["shapeData"]["text"]["text"],
        "Actual 中文 😀"
    );
}
#[test]
fn deleting_the_real_native_drawing_never_recreates_it_from_author_source() {
    let changed = edit_text(&encode(&model("inline")), "word/document.xml", |word| {
        let start = word.find("<w:drawing").unwrap();
        let end = word[start..].find("</w:drawing>").unwrap() + start + "</w:drawing>".len();
        format!("{}{}", &word[..start], &word[end..])
    });
    let data = payload(&changed);
    assert!(data.get("documentShapes").is_none());
}
#[test]
fn shape_image_is_an_actual_media_relationship_and_missing_bytes_fail() {
    let mut model = model("wrapSquare");
    let png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==";
    model["shapes"][0]["shapeData"]["fill"] = json!({"kind":"picture","picture":{"mode":"stretch","resource":{"id":"pixel","name":"pixel","mimeType":"image/png","source":format!("data:image/png;base64,{png}"),"width":1,"height":1,"byteLength":70}}});
    let bytes = encode(&model);
    assert!(text(&bytes, "word/_rels/document.xml.rels").contains("shape536870912Image0.png"));
    let parsed = payload(&bytes);
    assert_eq!(
        parsed["documentShapes"][0]["shapeData"]["fill"],
        model["shapes"][0]["shapeData"]["fill"]
    );
    let missing = rewrite(&bytes, |name, bytes| {
        (!name.starts_with("word/media/shape")).then_some((name, bytes))
    });
    assert!(crate::parser::parse_document_bytes(&missing, "missing.docx").is_err());
}
#[test]
fn orphan_shape_author_or_placeholder_is_rejected_before_a_native_file_is_reported() {
    let mut orphan = model("inline");
    orphan["blocks"][0]["runs"]
        .as_array_mut()
        .unwrap()
        .remove(1);
    assert!(office_writer::export_docx_bytes(&orphan.to_string()).is_err());
    let mut no_author = model("inline");
    no_author["shapes"] = json!([]);
    assert!(office_writer::export_docx_bytes(&no_author.to_string()).is_err());
}
#[test]
fn native_shapes_keep_correct_emoji_utf16_boundaries_and_one_reference_atom() {
    let data = payload(&encode(&model("inline")));
    let runs = data["blocks"]
        .as_array()
        .unwrap()
        .iter()
        .flat_map(|block| block["details"]["inlines"].as_array().into_iter().flatten())
        .filter(|run| run["documentShapeRef"].is_object())
        .collect::<Vec<_>>();
    assert_eq!(runs.len(), 1);
    assert_eq!(runs[0]["text"], "\u{fffc}");
    assert_eq!(runs[0]["documentShapeRef"]["runId"], "shape-run");
    assert_eq!(runs[0]["start"], 10);
}
#[test]
fn parser_generated_shape_source_is_not_reported_as_user_custom_xml_data() {
    let parsed = payload(&encode(&model("inline")));
    assert!(!parsed["customXmlParts"].as_array().is_some_and(|parts| {
        parts
            .iter()
            .any(|part| part["partName"] == office_io_common::document_shape::SOURCE_PART)
    }));
}
#[test]
fn authored_word_groups_are_real_wpg_with_distinct_nested_group_element_and_exact_graph() {
    let mut model = grouped_model();
    model["drawingState"]["groups"][0]["name"] = json!("Nested & editable group");
    model["drawingState"]["groups"][0]["description"] = json!("Nested group description");
    model["drawingState"]["groups"][0]["visible"] = json!(false);
    model["drawingState"]["groups"][0]["selectable"] = json!(false);
    let bytes = encode(&model);
    let word = text(&bytes, "word/document.xml");
    let root = office_io_common::conditional_format_xml::parse(&word).unwrap();
    assert_eq!(root.descendants("wgp").len(), 1);
    assert_eq!(root.descendants("grpSp").len(), 1);
    assert_eq!(root.descendants("wsp").len(), 2);
    let top = &root.descendants("wgp")[0];
    assert!(top.children.iter().all(|node| node.name != "cNvPr"));
    let nested = &root.descendants("grpSp")[0];
    let properties = nested
        .children
        .iter()
        .find(|node| node.name == "cNvPr")
        .expect("the nested group owns an actual identity");
    assert_eq!(
        properties.attribute_ns("", "name"),
        Some("Nested & editable group")
    );
    assert_eq!(
        properties.attribute_ns("", "descr"),
        Some("Nested group description")
    );
    assert_eq!(properties.attribute_ns("", "hidden"), Some("1"));
    let nonvisual = nested
        .children
        .iter()
        .find(|node| node.name == "cNvGrpSpPr")
        .expect("the nested group owns its selection locks");
    assert_eq!(
        nonvisual.descendants("grpSpLocks")[0].attribute_ns("", "noSelect"),
        Some("1")
    );
    let parsed = payload(&bytes);
    assert_eq!(parsed["documentShapes"].as_array().unwrap().len(), 2);
    assert_eq!(parsed["documentDrawingState"], model["drawingState"]);
}
#[test]
fn grouped_shape_bookmarks_restore_each_actual_utf16_atom_position_without_visible_native_placeholder()
 {
    let bytes = encode(&grouped_model());
    let word = text(&bytes, "word/document.xml");
    assert!(word.contains("_OfficeShapeRef"));
    assert!(!word.contains('\u{fffc}'));
    let parsed = payload(&bytes);
    let refs = parsed["blocks"]
        .as_array()
        .unwrap()
        .iter()
        .flat_map(|block| block["details"]["inlines"].as_array().into_iter().flatten())
        .filter(|run| run["documentShapeRef"].is_object())
        .collect::<Vec<_>>();
    assert_eq!(refs.len(), 2);
    assert_eq!(refs[0]["start"], 10);
    assert_eq!(refs[1]["start"], 17);
    assert_eq!(refs[0]["documentShapeRef"]["shapeId"], "shape");
    assert_eq!(refs[1]["documentShapeRef"]["shapeId"], "second");
}
#[test]
fn foreign_shape_only_word_group_becomes_current_editable_children_and_graph() {
    let parsed = payload(&remove_source(&encode(&grouped_model())));
    assert_eq!(parsed["documentShapes"].as_array().unwrap().len(), 2);
    assert_eq!(
        parsed["documentDrawingState"]["groups"]
            .as_array()
            .unwrap()
            .len(),
        2
    );
    assert!(
        parsed["documentShapes"]
            .as_array()
            .unwrap()
            .iter()
            .all(|shape| shape.get("sheetId").is_none())
    );
    assert!(parsed.get("nativeDocumentDrawings").is_none());
}
#[test]
fn native_group_text_edits_replace_old_values_and_keep_old_authors_only_as_provenance() {
    let bytes = edit_text(&encode(&grouped_model()), "word/document.xml", |word| {
        word.replace("Actual 中文 😀", "New Word text")
    });
    let parsed = payload(&bytes);
    assert!(
        parsed["documentShapes"]
            .as_array()
            .unwrap()
            .iter()
            .all(|shape| shape["shapeData"]["text"]["text"] == "New Word text")
    );
    assert!(parsed["documentShapes"].as_array().unwrap().iter().all(
        |shape| shape["metadata"]["retainedShapeAuthors"][0]["shapeData"]["text"]["text"]
            == "Actual 中文 😀"
    ));
    assert_ne!(
        parsed["documentDrawingState"],
        grouped_model()["drawingState"]
    );
}
#[test]
fn deleting_a_native_group_does_not_restore_members_from_bookmarks_or_source_alone() {
    let bytes = edit_text(&encode(&grouped_model()), "word/document.xml", |word| {
        let start = word.find("<w:drawing").unwrap();
        let end = word[start..].find("</w:drawing>").unwrap() + start + "</w:drawing>".len();
        format!("{}{}", &word[..start], &word[end..])
    });
    let parsed = payload(&bytes);
    assert!(parsed.get("documentShapes").is_none());
    assert!(parsed.get("documentDrawingState").is_none());
}
#[test]
fn missing_private_bookmark_rebinds_to_the_existing_native_group_without_losing_children() {
    let bytes = edit_text(&encode(&grouped_model()), "word/document.xml", |word| {
        word.replace("_OfficeShapeRef536870913", "ExternalBookmark")
    });
    let parsed = payload(&bytes);
    let refs = parsed["blocks"]
        .as_array()
        .unwrap()
        .iter()
        .flat_map(|block| block["details"]["inlines"].as_array().into_iter().flatten())
        .filter(|run| run["documentShapeRef"].is_object())
        .collect::<Vec<_>>();
    assert_eq!(refs.len(), 2);
    assert_eq!(parsed["documentShapes"].as_array().unwrap().len(), 2);
}
#[test]
fn native_shape_percentage_uses_real_wp14_offset_and_current_external_value_wins() {
    let mut model = model("wrapSquare");
    model["shapes"][0]["placement"]["positionH"] = json!({"relativeFrom":0,"percent":37.5});
    model["shapes"][0]["placement"]["positionV"] = json!({"relativeFrom":0,"percent":-12.5});
    let bytes = encode(&model);
    let word = text(&bytes, "word/document.xml");
    assert!(word.contains("pctPosHOffset"));
    assert!(word.contains(">37500</wp14:pctPosHOffset>"));
    let parsed = payload(&bytes);
    assert_eq!(
        parsed["documentShapes"][0]["placement"]["positionH"]["percent"],
        37.5
    );
    let changed = edit_text(&bytes, "word/document.xml", |word| {
        word.replace(">37500</wp14:pctPosHOffset>", ">25000</wp14:pctPosHOffset>")
    });
    assert_eq!(
        payload(&changed)["documentShapes"][0]["placement"]["positionH"]["percent"],
        25.0
    );
}
#[test]
fn root_word_shape_has_no_duplicate_nonvisual_identity_and_connector_uses_word_tag() {
    let mut model = model("inline");
    model["shapes"][0]["shapeData"]["connector"] =
        json!({"start":{"x":0,"y":0},"end":{"x":120,"y":80},"routing":"straight"});
    let bytes = encode(&model);
    let root = office_io_common::conditional_format_xml::parse(&text(&bytes, "word/document.xml"))
        .unwrap();
    let shape = &root.descendants("wsp")[0];
    assert!(!shape.children.iter().any(|node| node.name == "cNvPr"));
    assert!(shape.children.iter().any(|node| node.name == "cNvCnPr"));
    assert!(shape.children.iter().all(|node| node.name != "cNvCxnSpPr"));
}
#[test]
fn all_fourteen_auxiliary_shape_hosts_keep_one_real_native_owner_and_marker() {
    let bytes = encode(&auxiliary_model());
    let parsed = payload(&bytes);
    assert_eq!(parsed["documentShapes"].as_array().unwrap().len(), 14);
    for path in [
        "word/header1.xml",
        "word/footer2.xml",
        "word/footnotes.xml",
        "word/endnotes.xml",
    ] {
        assert!(text(&bytes, path).contains("<wps:wsp>"), "{path}");
    }
    fn count(node: &Value) -> usize {
        match node {
            Value::Object(values) => {
                usize::from(values.get("documentShapeRef").is_some())
                    + values.values().map(count).sum::<usize>()
            }
            Value::Array(values) => values.iter().map(count).sum(),
            _ => 0,
        }
    }
    assert_eq!(count(&parsed["blocks"]), 14);
}
#[test]
fn changing_one_auxiliary_native_shape_keeps_other_hosts_original_authors() {
    let bytes = edit_text(&encode(&auxiliary_model()), "word/header1.xml", |word| {
        word.replace("Shape in header", "External header shape")
    });
    let parsed = payload(&bytes);
    let shapes = parsed["documentShapes"].as_array().unwrap();
    assert_eq!(
        shapes.iter().find(|shape| shape["id"] == "header").unwrap()["shapeData"]["text"]["text"],
        "External header shape"
    );
    assert_eq!(
        shapes.iter().find(|shape| shape["id"] == "footer").unwrap()["shapeData"]["text"]["text"],
        "Shape in footer"
    );
}
#[test]
fn shape_text_hyperlinks_are_real_word_relationships_and_survive_foreign_import() {
    let mut model = model("inline");
    model["shapes"][0]["shapeData"]["text"] = json!({"text":"Linked 中文","runs":[{"text":"Linked 中文","bold":true,"underline":true,"fontSize":18,"hyperlink":"https://example.org/shape"}]});
    let bytes = encode(&model);
    let word = text(&bytes, "word/document.xml");
    assert!(word.contains("<w:hyperlink r:id="));
    assert!(text(&bytes, "word/_rels/document.xml.rels").contains("https://example.org/shape"));
    let parsed = payload(&remove_source(&bytes));
    let run = &parsed["documentShapes"][0]["shapeData"]["text"]["runs"][0];
    assert_eq!(run["text"], "Linked 中文");
    assert_eq!(run["hyperlink"], "https://example.org/shape");
    assert_eq!(run["bold"], true);
    assert_eq!(run["underline"], true);
    assert_eq!(run["fontSize"], 18.0);
}
#[test]
fn percentage_position_cannot_compete_with_absolute_offset_in_direct_writer_input() {
    let mut model = model("wrapSquare");
    model["shapes"][0]["placement"]["positionH"] =
        json!({"relativeFrom":0,"percent":25,"posOffset":10});
    assert!(office_writer::export_docx_bytes(&model.to_string()).is_err());
}

fn placed_group_model() -> Value {
    let mut document = grouped_model();
    let second = document["blocks"][0]["runs"]
        .as_array_mut()
        .expect("group fixture has real paragraph runs")
        .pop()
        .expect("group fixture has its second member run");
    let style = document["blocks"][0]["style"].clone();
    document["blocks"]
        .as_array_mut()
        .expect("group fixture has real document blocks")
        .push(json!({
            "id": "group-anchor", "type": "paragraph", "style": style,
            "runs": [{"id": "anchor-prefix", "text": "Selected anchor "}, second]
        }));
    document["shapes"][0]["placement"]["wrappingStyle"] = json!("inline");
    document["shapes"][1]["placement"] = json!({
        "anchor": {"paragraphId": "group-anchor", "runId": "second-run"},
        "wrappingStyle": "behindText",
        "positionH": {"relativeFrom": 3, "align": 4},
        "positionV": {"relativeFrom": 1, "posOffset": 22},
        "layer": 6
    });
    document["drawingState"]["groups"][1]["placement"] = json!({
        "anchor": {"paragraphId": "group-anchor", "runId": "second-run"},
        "wrappingStyle": "wrapSquare",
        "positionH": {"relativeFrom": 0, "posOffset": 90},
        "positionV": {"relativeFrom": 0, "posOffset": 150},
        "wrapSide": "left", "distances": {"left": 4, "right": 8},
        "allowOverlap": false, "layoutInCell": true, "lockAnchor": true, "layer": 25
    });
    document
}

#[test]
fn authored_group_placement_exports_one_native_group_across_member_positioning_bases() {
    use office_io_common::conditional_format_xml as xml;

    let document = placed_group_model();
    let (bytes, warnings) = office_writer::export_docx_bytes(&document.to_string())
        .expect("an authored group owns one explicit placement for its composed frame");
    assert!(
        warnings
            .iter()
            .all(|warning| warning.code != "DOCUMENT_SHAPE_NATIVE_GROUP_HOST_PENDING"),
        "old individual positioning must not downgrade the current composed group"
    );
    let root = xml::parse(&text(&bytes, "word/document.xml"))
        .expect("exported document contains well-formed WordprocessingML");
    assert_eq!(
        root.descendants("wgp").len(),
        1,
        "emit one actual Word group"
    );
    assert_eq!(
        root.descendants("wsp").len(),
        2,
        "keep both editable shape children"
    );
    let anchors = root.descendants("anchor");
    assert_eq!(
        anchors.len(),
        1,
        "members do not keep independent floating drawings"
    );
    let anchor = &anchors[0];
    assert_eq!(anchor.attribute_ns("", "relativeHeight"), Some("25"));
    assert_eq!(anchor.attribute_ns("", "locked"), Some("1"));
    assert_eq!(anchor.attribute_ns("", "allowOverlap"), Some("0"));
    assert_eq!(
        anchor.descendants("positionH")[0].attribute_ns("", "relativeFrom"),
        Some("page")
    );
    assert_eq!(
        anchor.descendants("positionV")[0].attribute_ns("", "relativeFrom"),
        Some("page")
    );
    assert_eq!(anchor.descendants("posOffset")[0].text, "857250");
    assert_eq!(anchor.descendants("posOffset")[1].text, "1428750");
    assert_eq!(
        anchor.descendants("wrapSquare")[0].attribute_ns("", "wrapText"),
        Some("left")
    );
    let parsed = payload(&bytes);
    assert_eq!(parsed["documentDrawingState"], document["drawingState"]);
    for author in document["shapes"]
        .as_array()
        .expect("fixture shape authors")
    {
        let restored = parsed["documentShapes"]
            .as_array()
            .expect("restored shape authors")
            .iter()
            .find(|shape| shape["id"] == author["id"])
            .expect("every source member survives the actual native projection");
        assert_eq!(
            restored["placement"], author["placement"],
            "ungroup keeps original author positioning"
        );
        assert_eq!(restored["geometry"], author["geometry"]);
    }
}

#[test]
fn authored_group_is_emitted_at_the_selected_member_paragraph_and_keeps_earlier_bookmarks() {
    use office_io_common::conditional_format_xml as xml;

    let bytes = encode(&placed_group_model());
    let root = xml::parse(&text(&bytes, "word/document.xml"))
        .expect("exported document contains well-formed WordprocessingML");
    let body = root
        .children
        .iter()
        .find(|node| node.name == "body")
        .expect("Word document has an actual body");
    let paragraphs = body
        .children
        .iter()
        .filter(|node| node.name == "p")
        .collect::<Vec<_>>();
    assert_eq!(
        paragraphs.len(),
        2,
        "the group must not create synthetic visible paragraphs"
    );
    assert!(
        paragraphs[0].descendants("drawing").is_empty(),
        "earlier members retain only their position markers"
    );
    assert_eq!(
        paragraphs[0]
            .descendants("bookmarkStart")
            .iter()
            .filter(|node| node
                .attribute_ns(office_io_common::document_shape::WORD_NS, "name")
                .is_some_and(|name| name.starts_with("_OfficeShapeRef")))
            .count(),
        1
    );
    assert_eq!(
        paragraphs[1].descendants("wgp").len(),
        1,
        "the chosen anchor paragraph owns the group"
    );
    let parsed = payload(&bytes);
    let refs = parsed["blocks"]
        .as_array()
        .expect("restored document blocks")
        .iter()
        .flat_map(|block| block["details"]["inlines"].as_array().into_iter().flatten())
        .filter(|run| run["documentShapeRef"].is_object())
        .collect::<Vec<_>>();
    assert_eq!(
        refs.len(),
        2,
        "both real source atoms are restored exactly once"
    );
    assert_eq!(refs[0]["documentShapeRef"]["shapeId"], "shape");
    assert_eq!(refs[0]["start"], 10);
    assert_eq!(refs[1]["documentShapeRef"]["shapeId"], "second");
    assert_eq!(refs[1]["start"], 16);
}

#[test]
fn group_inline_and_percentage_placement_override_original_member_wrapping() {
    let mut document = placed_group_model();
    document["drawingState"]["groups"][1]["placement"] = json!({
        "anchor": {"paragraphId": "group-anchor", "runId": "second-run"},
        "wrappingStyle": "inline"
    });
    let word = text(&encode(&document), "word/document.xml");
    assert!(
        word.contains("<wp:inline"),
        "the explicit inline group enters text flow"
    );
    assert!(
        !word.contains("<wp:anchor"),
        "former floating members must not leak independent anchors"
    );
    document["drawingState"]["groups"][1]["placement"]["wrappingStyle"] = json!("inFrontOfText");
    document["drawingState"]["groups"][1]["placement"]["positionH"] =
        json!({"relativeFrom": 0, "percent": 37.5});
    document["drawingState"]["groups"][1]["placement"]["positionV"] =
        json!({"relativeFrom": 3, "align": 1});
    let word = text(&encode(&document), "word/document.xml");
    assert!(
        word.contains(">37500</wp14:pctPosHOffset>"),
        "group percentages keep the native wp14 contract"
    );
    assert!(
        word.contains("<wp:positionV relativeFrom=\"margin\"><wp:align>center</wp:align>"),
        "group alignment keeps its own position basis"
    );
}

#[test]
fn group_anchor_must_belong_to_one_actual_member_in_the_same_content_host() {
    let original = placed_group_model();
    let mut stale_anchor = original.clone();
    stale_anchor["drawingState"]["groups"][1]["placement"]["anchor"]["runId"] =
        json!("missing-run");
    assert!(
        office_writer::export_docx_bytes(&stale_anchor.to_string()).is_err(),
        "a stale group anchor cannot silently move the drawing to the first member"
    );
    let mut foreign_host = original.clone();
    foreign_host["drawingState"]["groups"][1]["placement"]["host"] =
        json!({"kind": "story", "sectionId": "first", "story": "header"});
    assert!(
        office_writer::export_docx_bytes(&foreign_host.to_string()).is_err(),
        "a body member cannot be exported through a header anchor"
    );
    let mut duplicate_owner = original;
    duplicate_owner["shapes"][0]["placement"]["anchor"] =
        duplicate_owner["shapes"][1]["placement"]["anchor"].clone();
    assert!(
        office_writer::export_docx_bytes(&duplicate_owner.to_string()).is_err(),
        "one group anchor cannot ambiguously name multiple members"
    );
}

#[test]
fn mixed_picture_shape_group_can_choose_the_picture_as_its_native_anchor() {
    use office_io_common::conditional_format_xml as xml;

    let mut document = model("wrapSquare");
    let png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==";
    let placement = json!({
        "anchor": {"paragraphId": "body", "runId": "picture-run"},
        "wrappingStyle": "inFrontOfText",
        "positionH": {"relativeFrom": 0, "posOffset": 70},
        "positionV": {"relativeFrom": 0, "posOffset": 120}
    });
    document["blocks"][0]["runs"].as_array_mut().expect("fixture paragraph runs").push(json!({
        "id": "picture-run", "text": "\u{fffc}",
        "metadata": {"imageAtom": {"version": 1, "imageId": "picture", "runId": "picture-run", "image": {
            "src": format!("data:image/png;base64,{png}"), "width": 40, "height": 30,
            "wrappingStyle": "inline", "drawingGeometry": {"width": 40, "height": 30,
                "matrix": {"a": 1, "b": 0, "c": 0, "d": 1, "e": 160, "f": 20}}
        }}}
    }));
    document["drawingState"] = json!({"version": 1, "revision": 1,
        "groups": [{"id": "mixed", "placement": placement,
            "members": [{"kind": "shape", "id": "shape"}, {"kind": "image", "id": "picture"}],
            "frame": {"width": 200, "height": 80, "matrix": {"a": 1, "b": 0, "c": 0, "d": 1, "e": 0, "f": 0}}
        }], "rootOrder": [{"kind": "group", "id": "mixed"}]
    });
    let bytes = encode(&document);
    let word = text(&bytes, "word/document.xml");
    let root = xml::parse(&word).expect("mixed native drawing has well-formed XML");
    let groups = root.descendants("wgp");
    assert_eq!(
        groups.len(),
        1,
        "the current composition stays an actual native group"
    );
    assert_eq!(groups[0].descendants("wsp").len(), 1);
    assert_eq!(groups[0].descendants("pic").len(), 1);
    assert!(
        word.contains("<wp:posOffset>666750</wp:posOffset>"),
        "group position comes from its picture anchor"
    );
    assert!(
        word.contains("<wp:posOffset>1143000</wp:posOffset>"),
        "group position does not come from the first shape"
    );
    assert!(
        text(&bytes, "word/_rels/document.xml.rels").contains("/image"),
        "the picture keeps a real media relationship"
    );
    assert_eq!(
        payload(&bytes)["documentDrawingState"],
        document["drawingState"]
    );
}

#[test]
fn grouped_block_picture_accepts_its_editor_anchor_without_moving_to_the_first_shape() {
    use office_io_common::conditional_format_xml as xml;

    let mut document = model("wrapSquare");
    let png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==";
    document["blocks"]
        .as_array_mut()
        .expect("fixture document blocks")
        .push(json!({
            "id": "picture", "type": "image", "runs": [], "metadata": {"image": {
                "src": format!("data:image/png;base64,{png}"), "width": 40, "height": 30,
                "wrappingStyle": "inline", "drawingGeometry": {"width": 40, "height": 30,
                    "matrix": {"a": 1, "b": 0, "c": 0, "d": 1, "e": 160, "f": 20}}
            }}
        }));
    document["drawingState"] = json!({"version": 1, "revision": 1,
        "groups": [{"id": "mixed", "placement": {
            "anchor": {"paragraphId": "picture", "runId": "block:picture"},
            "wrappingStyle": "inline"
        }, "members": [{"kind": "shape", "id": "shape"}, {"kind": "image", "id": "picture"}],
            "frame": {"width": 200, "height": 80, "matrix": {"a": 1, "b": 0, "c": 0, "d": 1, "e": 0, "f": 0}}
        }], "rootOrder": [{"kind": "group", "id": "mixed"}]
    });
    let bytes = encode(&document);
    let root = xml::parse(&text(&bytes, "word/document.xml"))
        .expect("grouped block picture keeps valid WordprocessingML");
    let body = root
        .children
        .iter()
        .find(|node| node.name == "body")
        .expect("Word document body");
    let paragraphs = body
        .children
        .iter()
        .filter(|node| node.name == "p")
        .collect::<Vec<_>>();
    assert_eq!(
        paragraphs.len(),
        2,
        "each real block retains its paragraph owner"
    );
    assert!(
        paragraphs[0].descendants("drawing").is_empty(),
        "the first shape does not steal the block picture's anchor"
    );
    assert_eq!(paragraphs[1].descendants("wgp").len(), 1);
    assert_eq!(paragraphs[1].descendants("pic").len(), 1);
    assert_eq!(
        payload(&bytes)["documentDrawingState"],
        document["drawingState"]
    );
}

#[test]
fn native_group_identity_and_locks_use_the_group_author_instead_of_its_first_child() {
    use office_io_common::conditional_format_xml as xml;

    let mut document = placed_group_model();
    document["shapes"][0]["description"] = json!("Child-only description");
    document["shapes"][0]["visible"] = json!(false);
    document["shapes"][0]["selectable"] = json!(false);
    let original = xml::parse(&text(&encode(&document), "word/document.xml"))
        .expect("default root group has valid XML");
    let original_properties = original.descendants("docPr");
    assert_eq!(
        original_properties[0].attribute_ns("", "name"),
        Some("outer")
    );
    assert_eq!(original_properties[0].attribute_ns("", "descr"), Some(""));
    assert_eq!(original_properties[0].attribute_ns("", "hidden"), Some("0"));
    assert_eq!(
        original.descendants("graphicFrameLocks")[0].attribute_ns("", "noSelect"),
        Some("0")
    );

    let group = &mut document["drawingState"]["groups"][1];
    group["name"] = json!("Named & grouped objects");
    group["description"] = json!("Group description");
    group["visible"] = json!(false);
    group["selectable"] = json!(false);
    let bytes = encode(&document);
    let edited = xml::parse(&text(&bytes, "word/document.xml"))
        .expect("authored root group properties have valid XML");
    let properties = edited.descendants("docPr");
    assert_eq!(
        properties[0].attribute_ns("", "name"),
        Some("Named & grouped objects")
    );
    assert_eq!(
        properties[0].attribute_ns("", "descr"),
        Some("Group description")
    );
    assert_eq!(properties[0].attribute_ns("", "hidden"), Some("1"));
    assert_eq!(
        edited.descendants("graphicFrameLocks")[0].attribute_ns("", "noSelect"),
        Some("1")
    );
    assert_eq!(
        payload(&bytes)["documentDrawingState"],
        document["drawingState"]
    );
}

#[test]
fn nested_group_properties_recover_from_native_xml_and_override_stale_private_metadata() {
    use office_io_common::conditional_format_xml as xml;
    use office_io_common::document_shape as contract;

    let mut document = grouped_model();
    let nested = &mut document["drawingState"]["groups"][0];
    nested["name"] = json!("Nested native group");
    nested["description"] = json!("Nested native description");
    nested["visible"] = json!(false);
    nested["selectable"] = json!(false);
    let bytes = encode(&document);
    let native_only = payload(&remove_source(&bytes));
    let recovered = native_only["documentDrawingState"]["groups"]
        .as_array()
        .expect("the physical nested hierarchy is recovered")
        .iter()
        .find(|group| group["name"] == "Nested native group")
        .expect("the nested native identity remains distinct from its root");
    assert_eq!(recovered["description"], "Nested native description");
    assert_eq!(recovered["visible"], false);
    assert_eq!(recovered["selectable"], false);

    let edited = edit_text(&bytes, "word/document.xml", |word| {
        let mut root = xml::parse(&word).expect("editable native document");
        fn edit(node: &mut xml::Element) {
            if node.is(contract::WPG_NS, "grpSp") {
                if let Some(identity) = node
                    .children
                    .iter_mut()
                    .find(|child| child.is(contract::WPG_NS, "cNvPr"))
                {
                    identity.set_attr("name", "Renamed in Word");
                    identity.set_attr("descr", "Description from Word");
                    identity.set_attr("hidden", "0");
                }
                if let Some(properties) = node
                    .children
                    .iter_mut()
                    .find(|child| child.is(contract::WPG_NS, "cNvGrpSpPr"))
                {
                    for locks in &mut properties.children {
                        if locks.name == "grpSpLocks" {
                            locks.set_attr("noSelect", "0");
                        }
                    }
                }
            }
            for child in &mut node.children {
                edit(child);
            }
        }
        edit(&mut root);
        root.render()
    });
    let parsed = payload(&edited);
    let groups = parsed["documentDrawingState"]["groups"]
        .as_array()
        .expect("native property edits preserve the actual group graph");
    let current = groups
        .iter()
        .find(|group| group["name"] == "Renamed in Word")
        .expect("current Word XML overrides the old private group author");
    assert_eq!(current["description"], "Description from Word");
    assert_eq!(current["visible"], true);
    assert_eq!(current["selectable"], true);
    assert!(
        groups
            .iter()
            .all(|group| group["name"] != "Nested native group"),
        "stale private metadata must not restore the previous native properties"
    );
}

#[test]
fn native_root_group_selection_lock_is_read_from_the_word_drawing_frame() {
    use office_io_common::conditional_format_xml as xml;
    use office_io_common::document_shape as contract;

    let bytes = remove_source(&encode(&grouped_model()));
    let bytes = edit_text(&bytes, "word/document.xml", |word| {
        let mut root = xml::parse(&word).expect("editable native document");
        fn lock_root(node: &mut xml::Element) {
            if node.is(contract::WP_NS, "cNvGraphicFramePr") {
                for locks in &mut node.children {
                    if locks.name == "graphicFrameLocks" {
                        locks.set_attr("noSelect", "1");
                    }
                }
            }
            if node.is(contract::WPG_NS, "wgp") {
                node.replace_children(|child| child.is(contract::WPG_NS, "cNvGrpSpPr"), Vec::new());
            }
            for child in &mut node.children {
                lock_root(child);
            }
        }
        lock_root(&mut root);
        root.render()
    });
    let parsed = payload(&bytes);
    let state = &parsed["documentDrawingState"];
    let root_id = &state["rootOrder"][0]["id"];
    let groups = state["groups"].as_array().expect("native group hierarchy");
    let parent = groups
        .iter()
        .find(|group| &group["id"] == root_id)
        .expect("the drawing frame belongs to the actual root group");
    assert_eq!(parent["selectable"], false);
    let nested = groups
        .iter()
        .find(|group| &group["id"] != root_id)
        .expect("nested group retains its own author properties");
    assert_eq!(
        nested["selectable"], true,
        "the parent lock must not overwrite the child's own property used by ungrouping"
    );
}
