use lopdf::Document;
use lopdf::content::Content;
use office_pdf::{PdfContentObjectSpec, PdfPageSpec};
use serde_json::{Value, json};

fn object(id: &str, kind: &str, body: Option<Value>) -> PdfContentObjectSpec {
    let mut value = json!({
        "id": id, "kind": kind, "bounds": [0.1,0.1,0.9,0.9], "angle": 0,
        "fill": null, "stroke": null, "lineWidth": 1, "text": "AB",
        "fontName": "Helvetica", "fontSize": 12, "bold": false, "italic": false,
        "textColor": [0,0,0], "alignment": "left", "wrap": true, "direction": "ltr",
        "horizontalScale": 150, "charSpacing": -1.25
    });
    if let Some(body) = body {
        value["text"] = json!("");
        value["body"] = body;
    }
    serde_json::from_value(value).expect("valid authorable text spacing fixture")
}

#[test]
fn native_save_keeps_root_run_cell_spacing_and_paints_shape_labels() {
    let objects = vec![
        object("box", "text", None),
        object("rectangle", "rectangle", None),
        object("ellipse", "ellipse", None),
        object(
            "paragraph",
            "paragraph",
            Some(json!({"kind":"paragraph","blocks":[{
                "id":"p","text":"AB","textRuns":[
                    {"start":0,"end":1,"textStyle":{"horizontalScale":75,"charSpacing":2}},
                    {"start":1,"end":2}
                ]
            }]})),
        ),
        object(
            "table",
            "table",
            Some(json!({"kind":"table","rowCount":1,"columnCount":2,
                "rowSizes":[1],"columnSizes":[1,1],"merges":[],
                "defaultCellStyle":{"horizontalScale":125,"charSpacing":0},
                "cells":[{"id":"left","text":"A"},{"id":"right","text":"B","style":{"horizontalScale":80,"charSpacing":1.5}}]
            })),
        ),
    ];
    let mut page = PdfPageSpec::new(None, 300.0, 400.0, 0);
    page.content_objects = Some(objects);
    let bytes = office_pdf::write_pdf(None, &[page], 32 * 1024 * 1024, 4 * 1024 * 1024)
        .expect("write standard PDF text spacing operators");
    let inspection = office_pdf::inspect_pdf_document(&bytes, 32 * 1024 * 1024)
        .expect("reopen native object metadata");
    assert_eq!(
        inspection.content_objects.len(),
        5,
        "every authored object survives native reopening"
    );
    for item in &inspection.content_objects {
        assert_eq!(
            item.object.horizontal_scale,
            Some(150.0),
            "root scale survives native saving"
        );
        assert_eq!(
            item.object.char_spacing,
            Some(-1.25),
            "negative spacing is not reset or clamped"
        );
    }
    let paragraph = inspection
        .content_objects
        .iter()
        .find(|item| item.object.id == "paragraph")
        .expect("reopened paragraph");
    let body = serde_json::to_value(&paragraph.object.body).expect("serialize authoring story");
    assert_eq!(
        body["blocks"][0]["textRuns"][0]["textStyle"]["horizontalScale"], 75.0,
        "run scale is independent of root state"
    );
    assert_eq!(
        body["blocks"][0]["textRuns"][0]["textStyle"]["charSpacing"], 2.0,
        "run spacing survives native metadata"
    );
    let document = Document::load_mem(&bytes).expect("read real PDF streams");
    let mut scale_values = Vec::new();
    let mut spacing_values = Vec::new();
    let mut painted_forms = 0;
    for stream in document
        .objects
        .values()
        .filter_map(|value| value.as_stream().ok())
    {
        if stream
            .dict
            .get(b"Subtype")
            .and_then(|value| value.as_name())
            .ok()
            != Some(b"Form".as_slice())
        {
            continue;
        }
        let content = stream
            .decompressed_content()
            .unwrap_or_else(|_| stream.content.clone());
        let operations = Content::decode(&content)
            .expect("decode standard Form operators")
            .operations;
        if operations
            .iter()
            .any(|operation| operation.operator == "Tm")
        {
            painted_forms += 1;
        }
        for operation in operations {
            if operation.operator == "Tz" {
                scale_values.push(operation.operands[0].as_float_f64().expect("numeric Tz"));
            } else if operation.operator == "Tc" {
                spacing_values.push(operation.operands[0].as_float_f64().expect("numeric Tc"));
            }
        }
    }
    assert_eq!(
        painted_forms, 5,
        "both shape labels and all text-bearing objects paint native text"
    );
    for value in [75.0, 80.0, 125.0, 150.0] {
        assert!(
            scale_values.contains(&value),
            "native appearance includes scale {value}"
        );
    }
    for value in [-1.25, 0.0, 1.5, 2.0] {
        assert!(
            spacing_values.contains(&value),
            "native appearance includes character spacing {value}"
        );
    }
}
