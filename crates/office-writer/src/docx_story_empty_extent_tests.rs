//! Native absent-story carriers do not reduce the authored body extent.
use office_io_common::{conditional_format_xml as native, document_watermark::WORD_NS};
use serde_json::{Value, json};
use std::io::{Cursor, Read};

fn model() -> Value {
    json!({
        "kind": "document", "name": "empty-story-extents",
        "blocks": [{ "id": "body", "type": "paragraph", "runs": [{ "text": "Body" }] }],
        "sectionHeaderFooters": { "first": {
            "header": "", "footer": "", "firstPageHeader": "", "firstPageFooter": "",
            "evenPageHeader": "", "evenPageFooter": "", "differentFirstPage": false,
            "differentOddEven": false, "linkToPrevious": false
        } }
    })
}
fn stories(value: &Value) -> Vec<native::Element> {
    let (bytes, warnings) = crate::export_docx_bytes(&value.to_string()).expect("real DOCX export");
    assert!(warnings.is_empty());
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).expect("native ZIP");
    let mut result = Vec::new();
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).expect("bounded native part");
        let name = entry.name().expect("native name").to_string();
        if (name.starts_with("word/header") || name.starts_with("word/footer"))
            && name.ends_with(".xml")
        {
            let mut xml = String::new();
            entry.read_to_string(&mut xml).expect("native XML");
            result.push(native::parse(&xml).expect("native story root"));
        }
    }
    result
}

#[test]
fn absent_headers_and_footers_keep_only_the_required_minimal_native_line() {
    let value = model();
    let before = value.clone();
    let parts = stories(&value);
    assert_eq!(value, before, "geometry must remain derived export data");
    let mut headers = 0;
    let mut footers = 0;
    for root in parts {
        if root.is(WORD_NS, "hdr") {
            headers += 1;
        } else {
            assert!(root.is(WORD_NS, "ftr"));
            footers += 1;
        }
        let spacing = &root.descendants("spacing")[0];
        assert_eq!(spacing.attribute_ns(WORD_NS, "line"), Some("1"));
        assert_eq!(spacing.attribute_ns(WORD_NS, "lineRule"), Some("exact"));
        assert!(
            root.descendants("t")
                .iter()
                .all(|text| text.text.is_empty())
        );
    }
    assert_eq!((headers, footers), (3, 3));
}

#[test]
fn explicit_empty_author_footer_preserves_its_paragraph_spacing() {
    let mut value = model();
    value["sectionHeaderFooters"]["first"]["storyContent"]["footer"] = json!({
        "blocks": [{ "id": "author-footer", "type": "paragraph", "runs": [{ "text": "" }],
            "style": { "spacingRule": "exact", "lineHeight": 24, "spaceBefore": 4, "spaceAfter": 5 } }],
        "runs": [], "paragraphs": []
    });
    let before = value.clone();
    let parts = stories(&value);
    assert_eq!(value, before);
    let footer = parts
        .iter()
        .find(|part| part.is(WORD_NS, "ftr"))
        .expect("author footer");
    let spacing = &footer.descendants("spacing")[0];
    assert_eq!(spacing.attribute_ns(WORD_NS, "line"), Some("360"));
    assert_eq!(spacing.attribute_ns(WORD_NS, "lineRule"), Some("exact"));
    assert_eq!(spacing.attribute_ns(WORD_NS, "before"), Some("60"));
    assert_eq!(spacing.attribute_ns(WORD_NS, "after"), Some("75"));
}
