//! Drafts for unified verification. Native source guards are exercised through
//! a real DOCX ZIP writer, including edited paragraphs and empty table cells.
use super::{NativeWatermarkStories, blocks_fingerprint};
use serde_json::{Value, json};
use std::io::{Cursor, Read};

const WORD: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const VML: &str = "urn:schemas-microsoft-com:vml";
fn shape() -> String {
    format!(
        "<v:shape xmlns:v=\"{VML}\" id=\"PowerPlusWaterMarkObject1\" style=\"position:absolute;width:200pt;height:40pt\"><v:textpath string=\"DRAFT\"/></v:shape>"
    )
}
fn paragraph(text: &str, index: usize) -> Value {
    json!({"id":format!("header-{index}"),"type":"paragraph","runs":[{"text":text}],"metadata":{"sourceRefs":[{"partName":"word/header1.xml","nodeId":format!("docx:fixture/word/header1.xml/{index}")} ]}})
}
fn model(body: &str, blocks: Vec<Value>, native: &str) -> Value {
    let old = vec![paragraph("Old header", 0)];
    json!({"kind":"document","name":"Native-watermark","blocks":[{"id":"body","type":"paragraph","runs":[{"text":"Body"}]}],
    "metadata":{"nativeDocumentWatermarkSource":{"nativeSource":{"version":1,"retained":[{"partName":"word/header1.xml","drawingId":"PowerPlusWaterMarkObject1","sourceXml":format!("<nativeWatermarkSource>{native}</nativeWatermarkSource>")} ]}}},
    "sectionHeaderFooters":{"first":{"header":"New header","linkToPrevious":false,"storyContent":{"header":{"blocks":blocks,"runs":[],"paragraphs":[],"metadata":{
        "officeStoryBlockSource":{"version":1,"partName":"word/header1.xml","nativeWatermarkBaseline":blocks_fingerprint(&json!(old)).unwrap()},
        "officeSource":{"version":1,"xml":format!("<w:hdr xmlns:w=\"{WORD}\" xmlns:v=\"{VML}\">{body}</w:hdr>"),"unsupportedFeatures":["pict"],"nativePackage":{"version":1,"ownerPart":"word/header1.xml","relationships":[],"parts":[]}}
    }}}}}})
}
fn header(model: &Value) -> String {
    let (bytes, _) = crate::export_docx_bytes(&model.to_string()).unwrap();
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut result = String::new();
    archive
        .by_name("word/header1.xml")
        .unwrap()
        .read_to_string(&mut result)
        .unwrap();
    result
}

#[test]
fn canonical_numbers_and_utf16_keys_match_ecmascript_before_the_native_hash() {
    // JS sort orders the astral surrogate pair before U+E000; serde's map order
    // and serde_json's 1.0 / exponential spelling do not implement that contract.
    let value = json!({"\u{e000}":1.0,"\u{1f600}":[-0.0,0.000001,1e21,1e-7,1000000000000000128.0]});
    let expected = "{\"😀\":[0,0.000001,1e+21,1e-7,1000000000000000100],\"\u{e000}\":1}";
    assert_eq!(
        blocks_fingerprint(&value).unwrap(),
        office_io_common::sheet_watermark::media_fingerprint(expected.as_bytes())
    );
}
#[test]
fn edited_vml_header_keeps_the_native_carrier_and_run_properties() {
    let native = shape();
    let body = format!(
        "<w:p><w:r><w:rPr><w:noProof/></w:rPr><w:pict>{native}</w:pict></w:r><w:r><w:t>Old header</w:t></w:r></w:p>"
    );
    let model = model(&body, vec![paragraph("New header", 0)], &native);
    let before = model.clone();
    let xml = header(&model);
    assert!(xml.contains("New header"));
    assert!(!xml.contains("Old header"));
    assert!(xml.contains("noProof"));
    assert_eq!(xml.matches("PowerPlusWaterMarkObject1").count(), 1);
    assert_eq!(model, before);
}
#[test]
fn complete_drawingml_source_is_kept_after_text_edit_without_a_second_projection() {
    let native = format!(
        "<w:drawing xmlns:w=\"{WORD}\" xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><wp:anchor><wp:docPr id=\"9\" name=\"Watermark retained\"/><a:graphic><a:graphicData uri=\"urn:future-watermark\"><a:solidFill><a:srgbClr val=\"ABCDEF\"/></a:solidFill></a:graphicData></a:graphic></wp:anchor></w:drawing>"
    );
    let body = format!("<w:p><w:r>{native}<w:t>Old header</w:t></w:r></w:p>");
    let mut value = model(&body, vec![paragraph("New header", 0)], &native);
    value["sectionHeaderFooters"]["first"]["storyContent"]["header"]["metadata"]["officeSource"]
        ["unsupportedFeatures"] = json!(["drawing"]);
    let xml = header(&value);
    assert_eq!(xml.matches("Watermark retained").count(), 1);
    assert!(xml.contains("ABCDEF"));
    assert!(xml.contains("New header"));
}
#[test]
fn native_only_watermark_gallery_keeps_its_real_sdt_wrapper() {
    let native = shape();
    let body = format!(
        "<w:sdt><w:sdtPr><w:id w:val=\"42\"/><w:docPartObj><w:docPartGallery w:val=\"Watermarks\"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent><w:p><w:r><w:pict>{native}</w:pict></w:r></w:p></w:sdtContent></w:sdt><w:p><w:r><w:t>Old header</w:t></w:r></w:p>"
    );
    let xml = header(&model(
        &body,
        vec![paragraph("", 0), paragraph("New header", 1)],
        &native,
    ));
    assert!(xml.contains("docPartGallery"));
    assert!(xml.contains("Watermarks"));
    assert_eq!(xml.matches("PowerPlusWaterMarkObject1").count(), 1);
    assert!(xml.contains("New header"));
}
#[test]
fn an_orphan_native_watermark_stays_inside_its_original_empty_table_cell() {
    let native = shape();
    let body = format!(
        "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"2000\"/></w:tblGrid><w:tr><w:tc><w:tcPr/><w:p><w:pPr><w:spacing w:before=\"0\"/></w:pPr><w:r><w:pict>{native}</w:pict></w:r></w:p></w:tc></w:tr></w:tbl>"
    );
    let table = json!({"id":"header-table","type":"table","runs":[],"metadata":{"sourceRefs":[{"partName":"word/header1.xml","nodeId":"docx:fixture/word/header1.xml/0"}],"table":{"rows":[{"id":"row-0","cells":[{"id":"cell-0","columnIndex":0,"rowSpan":1,"colSpan":1,"blocks":[],"style":{}}]}],"columnWidths":[130]}}});
    let mut value = model(&body, vec![table], &native);
    value["sectionHeaderFooters"]["first"]["storyContent"]["header"]["metadata"]["officeStoryBlockSource"]
        ["nativeWatermarkCellOwners"] = json!([{"tableNodeId":"docx:fixture/word/header1.xml/0","partName":"word/header1.xml","tableId":"header-table","rowId":"row-0","cellId":"cell-0","sourceRowIndex":0,"columnIndex":0}]);
    let xml = header(&value);
    let parsed = office_io_common::chart_xml::parse(&xml).unwrap();
    let cells = parsed.descendants("tc");
    assert_eq!(cells.len(), 1);
    assert_eq!(cells[0].descendants("shape").len(), 1);
    assert_eq!(xml.matches("PowerPlusWaterMarkObject1").count(), 1);
}
#[test]
fn stale_native_proofs_and_unrelated_native_objects_cannot_pass_the_rewrite_guard() {
    let native = shape();
    let body = format!("<w:p><w:r><w:pict>{native}</w:pict></w:r><w:r><w:drawing/></w:r></w:p>");
    let value = model(&body, vec![paragraph("New header", 0)], &native);
    assert!(
        crate::export_docx_bytes(&value.to_string())
            .unwrap_err()
            .message
            .contains("drawing")
    );
    let mut stale = value.clone();
    stale["metadata"]["nativeDocumentWatermarkSource"]["nativeSource"]["retained"][0]["sourceXml"] =
        json!(format!(
            "<nativeWatermarkSource>{}</nativeWatermarkSource>",
            native.replace("DRAFT", "CHANGED")
        ));
    assert!(
        crate::export_docx_bytes(&stale.to_string())
            .unwrap_err()
            .message
            .contains("不一致")
    );
    let stories = NativeWatermarkStories::new(&value).unwrap();
    let mut supplied = value["sectionHeaderFooters"]["first"]["storyContent"]["header"].clone();
    supplied["metadata"]["officeStoryBlockSource"]["nativeWatermarkBaseline"] =
        json!(blocks_fingerprint(&supplied["blocks"]).unwrap());
    assert!(stories.unchanged(&supplied).unwrap());
}
