//! Native story wrappers must not take ownership of their physical SDT ranges.
use serde_json::{Value, json};

#[test]
fn structured_story_controls_resolve_to_physical_tables_and_paragraphs() {
    let stories = [
        "header",
        "footer",
        "firstPageHeader",
        "firstPageFooter",
        "evenPageHeader",
        "evenPageFooter",
    ];
    for story in stories {
        let input = json!({
            "kind": "document",
            "blocks": [{"id": "body", "type": "paragraph", "runs": [{"text": "Body"}]}],
            "sectionHeaderFooters": {"first": {"storyContent": {story: {
                "runs": [], "paragraphs": [], "blocks": [{
                    "id": "code-owner", "type": "code", "level": 0,
                    "runs": [], "style": {}, "metadata": {},
                    "code": {"language": "plain", "showLineNumbers": false, "tabSize": 4, "wrap": false},
                    "children": [{"id": "field-paragraph", "type": "paragraph", "level": 0,
                        "style": {}, "runs": [{"text": "cached.50 kg", "fontSize": 18}],
                        "metadata": {"documentTextFields": {"version": 1, "fields": [{
                            "id": "page-field", "field": "PAGE", "instruction": "PAGE \\# \"0.00\"",
                            "cachedResult": "cached", "startOffset": 0, "endOffset": 6
                        }]}}
                    }]
                }]
            }}}}
        });
        let (bytes, _) = office_writer::export_docx_bytes(&input.to_string())
            .expect("the real writer exports the structured field story");
        let envelope = crate::parser::parse_office_bytes(&bytes, "story-code.docx")
            .expect("the real parser reads the exported story");
        let envelope = serde_json::to_value(envelope).expect("the parser envelope is JSON data");
        let data = &envelope["payload"]["data"];
        let control = data["nativeContentControls"]
            .as_array()
            .expect("the actual native SDT list exists")
            .iter()
            .find(|control| control["properties"]["tag"] == "office-structure:v1:code")
            .expect("the code layout retains its native SDT");
        let ids = control["blockIds"]
            .as_array()
            .expect("a layout SDT owns a complete physical table");
        assert_eq!(
            ids.len(),
            1,
            "the code owns one native layout table in {story}"
        );
        fn find<'a>(blocks: &'a Value, id: &Value) -> Option<&'a Value> {
            for block in blocks.as_array()? {
                if &block["id"] == id {
                    return Some(block);
                }
                if let Some(found) = find(&block["children"], id) {
                    return Some(found);
                }
            }
            None
        }
        let table = find(&data["blocks"], &ids[0])
            .expect("the control points at a current extracted block");
        assert_eq!(
            table["type"], "table",
            "the range must target the table in {story}"
        );
        let range = &control["textRanges"][0];
        let paragraph = find(&table["children"], &range["blockId"])
            .expect("the native text anchor belongs to the actual table");
        assert_eq!(paragraph["content"], "cached.50 kg");
        assert_eq!(range["startOffset"], 0);
        assert_eq!(range["endOffset"], 12);
    }
}
