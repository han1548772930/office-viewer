//! Implementation-stage contract drafts; execute in the unified validation gate.
use super::*;
use std::io::{Cursor, Write};
use zip::{ZipWriter, write::FileOptions};

fn package(parts: Vec<(&str, Vec<u8>)>) -> Vec<u8> {
    let mut output = ZipWriter::new(Cursor::new(Vec::new()));
    let options = FileOptions::<()>::default().compression_method(zip::CompressionMethod::Deflated);
    for (name, bytes) in parts { output.start_file(name, options).unwrap(); output.write_all(&bytes).unwrap(); }
    output.finish().unwrap().into_inner()
}
pub(super) fn section(references: &str) -> String {
    format!("<w:sectPr>{references}<w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\"/></w:sectPr>")
}
pub(super) fn reference(id: &str, kind: &str) -> String { format!("<w:headerReference w:type=\"{kind}\" r:id=\"{id}\"/>") }
fn document(sections: &[String]) -> String {
    let mut body = "<w:p><w:r><w:t>Real body 中文</w:t></w:r></w:p>".to_owned();
    for (index, section) in sections.iter().enumerate() {
        if index + 1 == sections.len() { body.push_str(section); }
        else { body.push_str(&format!("<w:p><w:pPr>{section}</w:pPr></w:p>")); }
    }
    format!("<w:document xmlns:w=\"{}\" xmlns:r=\"{}\"><w:body>{body}</w:body></w:document>", contract::WORD_NS, contract::REL_NS)
}
fn shape(id: &str, text: &str) -> String {
    format!("<v:shapetype id=\"_x0000_t136\" o:spt=\"136\"><v:path textpathok=\"t\"/><v:textpath on=\"t\" fitshape=\"t\"/></v:shapetype>\
        <v:shape id=\"{id}\" type=\"#_x0000_t136\" style=\"position:absolute;margin-left:0;margin-top:0;width:150pt;height:40pt;rotation:315;z-index:-251658752;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin\" fillcolor=\"silver\" stroked=\"f\">\
        <v:fill opacity=\".5\"/><v:textpath style=\"font-family:&quot;Calibri&quot;;font-size:1pt\" string=\"{text}\"/><w10:wrap type=\"none\" anchorx=\"margin\" anchory=\"margin\"/></v:shape>")
}
fn header(content: &str) -> String {
    format!("<w:hdr xmlns:w=\"{}\" xmlns:v=\"{VML}\" xmlns:o=\"{OFFICE}\" xmlns:w10=\"{WORD_VML}\" xmlns:r=\"{}\"><w:p><w:r><w:t>Header text stays</w:t></w:r></w:p><w:p><w:r><w:pict>{content}</w:pict></w:r></w:p></w:hdr>",
        contract::WORD_NS, contract::REL_NS)
}
pub(super) fn fixture(sections: Vec<String>, headers: Vec<(&str, String)>, extra: Vec<(&str, Vec<u8>)>) -> Vec<u8> {
    let relationships = headers.iter().enumerate().map(|(index, (part, _))| format!("<Relationship Id=\"h{index}\" Type=\"{}/header\" Target=\"{}\"/>",
        contract::REL_NS, part.strip_prefix("word/").unwrap())).collect::<String>();
    let mut parts = vec![
        ("_rels/.rels", format!("<Relationships xmlns=\"{}\"><Relationship Id=\"main\" Type=\"{}/officeDocument\" Target=\"word/document.xml\"/></Relationships>", opc::RELATIONSHIP_NAMESPACE, contract::REL_NS).into_bytes()),
        ("word/document.xml", document(&sections).into_bytes()),
        ("word/_rels/document.xml.rels", format!("<Relationships xmlns=\"{}\">{relationships}</Relationships>", opc::RELATIONSHIP_NAMESPACE).into_bytes()),
    ];
    parts.extend(headers.into_iter().map(|(part, xml)| (part, xml.into_bytes()))); parts.extend(extra); package(parts)
}
fn imported(bytes: &[u8], maximum: usize) -> DocumentWatermarkRestoration {
    restore(&mut ZipArchive::new(Cursor::new(bytes)).unwrap(), maximum).unwrap()
}
pub(super) fn xml_part(bytes: &[u8], name: &str) -> String {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).unwrap(); let mut xml = String::new();
    archive.by_name(name).unwrap().read_to_string(&mut xml).unwrap(); xml
}

#[test]
fn ordinary_word_text_watermark_without_author_sidecar_is_editable_and_does_not_duplicate_native_story_content() {
    let bytes = fixture(vec![section(&reference("h0", "default"))],
        vec![("word/header1.xml", header(&shape("PowerPlusWaterMarkObject357476642", "CONFIDENTIAL")))], vec![]);
    let result = crate::document_watermark::restore(&mut ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap()).unwrap();
    let payload = result.watermark.unwrap();
    let rule = &payload["author"]["rules"][0]; let text = &rule["watermark"]["config"]["text"];
    assert_eq!(rule["headerStories"], json!(["header"])); assert_eq!(rule["layer"], "behindText");
    assert_eq!(payload["sectionIndices"][rule["id"].as_str().unwrap()], 0);
    assert_eq!(text["content"], "CONFIDENTIAL"); assert_eq!(text["fontFamily"], "Calibri");
    assert_eq!(text["fitWidth"], 200.0); assert!((text["fitHeight"].as_f64().unwrap() - 160.0/3.0).abs() < 0.00001);
    assert_eq!(text["x"], 408.0); assert_eq!(text["y"], 528.0); assert_eq!(text["rotate"], 315.0); assert_eq!(text["opacity"], 0.5);
    let source = payload["nativeSource"]["imported"][0]["sourceXml"].as_str().unwrap();
    assert!(source.contains("shapetype")); assert!(source.contains("schemas-microsoft-com:vml"));
    let sanitized = result.sanitized_package.unwrap(); let header = xml_part(&sanitized, "word/header1.xml");
    assert!(header.contains("Header text stays")); assert!(!header.contains("PowerPlus")); assert!(!header.contains("w:pict"));
    assert!(xml_part(&sanitized, "word/document.xml").contains("Real body 中文"));
}

#[test]
fn default_first_and_even_headers_keep_native_section_inheritance_and_independent_author_ids() {
    let first = format!("{}{}{}", reference("h0", "default"), reference("h1", "first"), reference("h2", "even"));
    let bytes = fixture(vec![section(&first), section(&reference("h3", "default"))], vec![
        ("word/header1.xml", header(&shape("PowerPlusWaterMarkObjectA", "DEFAULT"))),
        ("word/headerFirst.xml", header(&shape("PowerPlusWaterMarkObjectB", "FIRST"))),
        ("word/headerEven.xml", header(&shape("PowerPlusWaterMarkObjectC", "EVEN"))),
        ("word/header2.xml", header(&shape("PowerPlusWaterMarkObjectD", "SECOND"))),
    ], vec![]);
    let payload = imported(&bytes, 256).watermark.unwrap();
    let rules = payload["author"]["rules"].as_array().unwrap();
    assert_eq!(rules.len(), 6); assert_eq!(payload["projections"].as_array().unwrap().len(), 4);
    let ids = rules.iter().map(|rule| rule["id"].as_str().unwrap()).collect::<BTreeSet<_>>(); assert_eq!(ids.len(), 6);
    for rule in rules {
        let index = payload["sectionIndices"][rule["id"].as_str().unwrap()].as_u64().unwrap();
        let story = rule["headerStories"][0].as_str().unwrap(); let text = rule["watermark"]["config"]["text"]["content"].as_str().unwrap();
        assert_eq!(text, match (index, story) { (_, "firstPageHeader") => "FIRST", (_, "evenPageHeader") => "EVEN", (0, _) => "DEFAULT", _ => "SECOND" });
    }
}

#[test]
fn one_unmappable_owner_prevents_partial_sanitization_of_a_shared_native_header_shape() {
    let incomplete = "<w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/></w:sectPr>".to_owned();
    let bytes = fixture(vec![section(&reference("h0", "default")), incomplete],
        vec![("word/header1.xml", header(&shape("PowerPlusWaterMarkObjectShared", "SOURCE")))], vec![]);
    let result = imported(&bytes, 256); let payload = result.watermark.unwrap();
    assert!(payload["author"]["rules"].as_array().unwrap().is_empty()); assert!(result.sanitized_package.is_none());
    assert!(payload["nativeSource"]["retained"][0]["reason"].as_str().unwrap().contains("missingNativePageMargins"));
    assert!(xml_part(&bytes, "word/header1.xml").contains("PowerPlusWaterMarkObjectShared"));
}

#[test]
fn ordinary_header_shapes_and_names_without_a_compatible_native_text_path_are_not_removed() {
    let content = shape("HeaderLogo", "LOGO") + &shape("PowerPlusWaterMarkObjectWarped", "WARPED").replace("_x0000_t136", "_x0000_t139").replace("o:spt=\"136\"", "o:spt=\"139\"");
    let bytes = fixture(vec![section(&reference("h0", "default"))], vec![("word/header1.xml", header(&content))], vec![]);
    let result = imported(&bytes, 256); let payload = result.watermark.unwrap();
    assert!(payload["author"]["rules"].as_array().unwrap().is_empty()); assert!(result.sanitized_package.is_none());
    assert!(payload["nativeSource"]["retained"].as_array().unwrap().iter().any(|value| value["reason"].as_str().unwrap().contains("nonPlainOrUnfittedVmlTextPath")));
    assert!(!payload["nativeSource"]["retained"].as_array().unwrap().iter().any(|value| value["drawingId"] == "HeaderLogo"));
}

#[test]
fn native_vml_picture_watermark_uses_current_internal_media_and_rebuilds_centre_rotation() {
    let png = opc::decode_resource("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+j4c8AAAAASUVORK5CYII=").unwrap();
    let image = "<v:shape id=\"WordPictureWatermark42\" style=\"position:absolute;width:75pt;height:30pt;rotation:90;z-index:-3;mso-position-horizontal:center;mso-position-horizontal-relative:page;mso-position-vertical:center;mso-position-vertical-relative:page\"><v:imagedata r:id=\"image\"/></v:shape>";
    let relationships = format!("<Relationships xmlns=\"{}\"><Relationship Id=\"image\" Type=\"{}/image\" Target=\"media/picture.png\"/></Relationships>", opc::RELATIONSHIP_NAMESPACE, contract::REL_NS);
    let bytes = fixture(vec![section(&reference("h0", "default"))], vec![("word/header1.xml", header(image))],
        vec![("word/_rels/header1.xml.rels", relationships.into_bytes()), ("word/media/picture.png", png.clone())]);
    let result = imported(&bytes, 256); let payload = result.watermark.unwrap(); let image = &payload["author"]["rules"][0]["watermark"]["config"]["image"];
    assert_eq!(image["width"], 100.0); assert_eq!(image["height"], 40.0); assert_eq!(image["x"], 428.0); assert_eq!(image["y"], 478.0);
    assert_eq!(image["resource"]["byteLength"], png.len()); assert_eq!(image["resource"]["width"], 1); assert_eq!(image["resource"]["mimeType"], "image/png");
    assert_eq!(payload["projections"][0]["mediaSignature"], media_fingerprint(&png));
    let sanitized = result.sanitized_package.unwrap();
    assert!(xml_part(&sanitized, "word/_rels/header1.xml.rels").contains("image"));
    assert!(!xml_part(&sanitized, "word/header1.xml").contains("WordPictureWatermark42"));
}

#[test]
fn grouped_and_alternate_vml_have_explicit_retained_reasons_and_keep_their_native_bytes() {
    for (wrapper, reason) in [("group", "groupedVmlWatermark"), ("alternate", "alternateContentNeedsNativeProof")] {
        let content = if wrapper == "group" { format!("<v:group style=\"position:absolute;left:12pt\">{}</v:group>", shape("PowerPlusWaterMarkObjectGrouped", "NATIVE")) }
            else { format!("<mc:AlternateContent xmlns:mc=\"{MC}\"><mc:Fallback>{}</mc:Fallback></mc:AlternateContent>", shape("PowerPlusWaterMarkObjectFallback", "NATIVE")) };
        let bytes = fixture(vec![section(&reference("h0", "default"))], vec![("word/header1.xml", header(&content))], vec![]);
        let result = imported(&bytes, 256); let payload = result.watermark.unwrap();
        assert!(result.sanitized_package.is_none()); assert!(payload["author"]["rules"].as_array().unwrap().is_empty());
        assert!(payload["nativeSource"]["retained"][0]["reason"].as_str().unwrap().contains(reason));
    }
}

#[test]
fn exhausted_author_budget_keeps_native_watermarks_instead_of_publishing_an_unbounded_model() {
    let bytes = fixture(vec![section(&reference("h0", "default"))], vec![("word/header1.xml", header(&shape("PowerPlusWaterMarkObjectBudget", "NATIVE")))], vec![]);
    let result = imported(&bytes, 0); let payload = result.watermark.unwrap();
    assert!(result.sanitized_package.is_none()); assert!(payload["author"]["rules"].as_array().unwrap().is_empty());
    assert!(payload["nativeSource"]["retained"][0]["reason"].as_str().unwrap().contains("nativeRuleBudget"));
}
