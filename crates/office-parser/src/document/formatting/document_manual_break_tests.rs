//! Actual writer/OPC/parser contracts for structural breaks in normal notes.
use serde_json::{Value, json};

fn paragraph(id: &str, text: &str) -> Value {
    json!({ "id": id, "type": "paragraph", "runs": [{ "id": format!("{id}-run"), "text": text }], "style": {}, "metadata": {} })
}

#[test]
fn footnote_and_endnote_manual_breaks_keep_their_real_part_identity_and_author_paragraphs() {
    for (kind, collection) in [("footnote", "footnotes"), ("endnote", "endnotes")] {
        for break_type in ["pageBreak", "columnBreak"] {
            let mut body = paragraph("body", "Reference");
            body["runs"].as_array_mut().unwrap().push(json!({ "id": "note-reference", "text": "1", "metadata": { "note": { "type": kind, "noteId": "author-note" } } }));
            let input = json!({ "kind": "document", "id": "manual-note-break", "name": "manual note break", "blocks": [body],
                "page": { "width": 400, "height": 300, "marginTop": 30, "marginBottom": 30, "marginLeft": 30, "marginRight": 30 },
                collection: { "author-note": { "id": "author-note", "referenceBlockId": "body", "referenceRunId": "note-reference", "content": {
                    "blocks": [{ "id": "note-break", "type": break_type, "runs": [], "style": {}, "metadata": {} }, paragraph("note-text", "Author note text")]
                } } } });
            let (bytes, warnings) = office_writer::export_docx_bytes(&input.to_string()).expect("real note DOCX must export");
            assert!(warnings.is_empty());
            let data = serde_json::to_value(super::parse_office_bytes(&bytes, "manual-note-break.docx").expect("real note DOCX must parse")).unwrap();
            let blocks = data["payload"]["data"]["blocks"].as_array().unwrap();
            let notes = blocks.iter().filter(|block| block["noteId"] == 1 && block["sourceRefs"].as_array().is_some_and(|sources|
                sources.iter().any(|source| source["story"] == kind))).collect::<Vec<_>>();
            assert_eq!(notes.len(), 2, "one boundary and one author paragraph: {kind}/{break_type}");
            let boundary = notes.iter().find(|block| block["details"][break_type] == true).expect("manual break must be a structural payload boundary");
            assert_eq!(boundary["content"], "");
            assert!(boundary["details"]["style"].is_object(), "native paragraph properties remain attached");
            let source = &boundary["sourceRefs"][0];
            assert_eq!(source["partName"], format!("word/{collection}.xml"));
            assert_eq!(source["nodeId"], boundary["id"], "the original extracted paragraph identity must remain stable");
            assert!(notes.iter().any(|block| block["content"] == "Author note text"));
            assert_eq!(notes.iter().filter(|block| block["content"] == "\n").count(), 0, "no phantom line-break paragraph is introduced");
        }
    }
}
