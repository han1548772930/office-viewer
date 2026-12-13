//! Deferred native character-style, DTO and parser contracts.

use serde_json::{Value, json};

use super::{DocumentTocStyleSource, WORD, read_document_toc_style_source};
use crate::document_format_sidecar;
use crate::model::{DocumentOfficeSourcePayload, DocumentOfficeXmlPartPayload};

const DRAWING: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";

fn source(styles: &str, theme: Option<&str>) -> DocumentOfficeSourcePayload {
    DocumentOfficeSourcePayload {
        version: 1,
        styles: Some(DocumentOfficeXmlPartPayload {
            part_name: "word/styles.xml".into(),
            xml: styles.into(),
        }),
        theme: theme.map(|xml| DocumentOfficeXmlPartPayload {
            part_name: "word/theme/theme1.xml".into(),
            xml: xml.into(),
        }),
        numbering: None,
        resource_errors: Vec::new(),
        origin: None,
        legacy_origins: Vec::new(),
    }
}

fn read(source: &DocumentOfficeSourcePayload) -> Result<DocumentTocStyleSource, String> {
    let sheet = document_format_sidecar::read_document_style_sheet(Some(source))?;
    read_document_toc_style_source(Some(source), &sheet)?
        .ok_or_else(|| "declared styles must have a typed source context".into())
}

#[test]
fn character_hyperlink_is_selected_before_a_same_named_paragraph_style() {
    let styles = format!(
        r#"<w:styles xmlns:w="{WORD}">
        <w:style w:type="paragraph" w:styleId="ParagraphLink"><w:name w:val="Hyperlink"/>
            <w:rPr><w:rFonts w:ascii="WrongParagraphFont"/></w:rPr></w:style>
        <w:style w:type="character" w:styleId="CustomLink"><w:name w:val="hYpErLiNk"/>
            <w:rPr><w:rFonts w:ascii="Georgia"/><w:color w:val="FF0000"/><w:u/>
            <w:sz w:val="72"/><w:b/></w:rPr></w:style></w:styles>"#
    );
    let input = source(&styles, None);
    let before = serde_json::to_value(&input).expect("retained source is serializable");
    let result = serde_json::to_value(read(&input).expect("customized font is resolved"))
        .expect("typed source is serializable");
    assert_eq!(result["hyperlinkStyleId"], "CustomLink");
    assert_eq!(result["hyperlinkFont"], json!({"fontFamily":"Georgia"}));
    assert_eq!(
        serde_json::to_value(&input).expect("source remains serializable"),
        before
    );
}

#[test]
fn resolved_inheritance_and_theme_slots_use_the_existing_native_style_engine() {
    let styles = format!(
        r#"<s:styles xmlns:s="{WORD}">
        <s:style s:type="character" s:styleId="Base"><s:rPr><s:rFonts
            s:asciiTheme="minorHAnsi" s:eastAsiaTheme="minorEastAsia" s:hint="eastAsia"/>
            <s:color s:val="0000FF"/></s:rPr></s:style>
        <s:style s:type="character" s:styleId="Hyperlink"><s:basedOn s:val="Base"/>
            <s:rPr><s:u/></s:rPr></s:style></s:styles>"#
    );
    let theme = format!(
        r#"<t:theme xmlns:t="{DRAWING}"><t:themeElements><t:fontScheme>
        <t:minorFont><t:latin typeface="Georgia"/><t:ea typeface="宋体"/></t:minorFont>
        </t:fontScheme></t:themeElements></t:theme>"#
    );
    let input = source(&styles, Some(&theme));
    let result = serde_json::to_value(read(&input).expect("inherited theme is resolved"))
        .expect("font context is serializable");
    assert_eq!(
        result["hyperlinkFont"],
        json!({"fontFamily":"Georgia",
        "eastAsiaFontFamily":"宋体","eastAsiaFontTheme":"minorEastAsia","fontHint":"eastAsia"})
    );
    assert_eq!(
        input.styles.as_ref().expect("styles are retained").xml,
        styles
    );
    assert_eq!(input.theme.as_ref().expect("theme is retained").xml, theme);
}

#[test]
fn absent_resources_and_unfonted_character_styles_do_not_manufacture_a_font() {
    let empty = duke_pages::parse::ParsedStyleSheet::empty();
    assert!(
        read_document_toc_style_source(None, &empty)
            .expect("absent resource is legal")
            .is_none(),
        "a missing styles part does not become an authored character style"
    );
    for content in [
        "",
        r#"<w:style w:type="paragraph" w:styleId="Hyperlink"/>"#,
        r#"<w:style w:type="character" w:styleId="Hyperlink"/>"#,
        r#"<w:style w:type="character" w:styleId="Hyperlink"><w:rPr><w:u/><w:color w:val="0000FF"/></w:rPr></w:style>"#,
    ] {
        let input = source(
            &format!(r#"<w:styles xmlns:w="{WORD}">{content}</w:styles>"#),
            None,
        );
        let result = read(&input).expect("a legal absent font is resolved");
        assert!(
            result.hyperlink_font.is_none(),
            "underline and color cannot create a font override"
        );
        assert!(
            result.unresolved.is_none(),
            "legal absence is distinct from parsing failure"
        );
    }
}

#[test]
fn strict_and_default_namespaces_preserve_the_selected_character_font() {
    for namespace in [WORD, "http://purl.oclc.org/ooxml/wordprocessingml/main"] {
        let styles = format!(
            r#"<styles xmlns="{namespace}" xmlns:q="{namespace}">
            <style q:type="character" q:styleId="Hyperlink"><rPr><rFonts q:hAnsi="Verdana"/>
            </rPr></style></styles>"#
        );
        let input = source(&styles, None);
        let result = read(&input).expect("canonical namespace adapter resolves the style");
        assert_eq!(
            result
                .hyperlink_font
                .expect("selected font exists")
                .font_family
                .as_deref(),
            Some("Verdana")
        );
        assert_eq!(
            input.styles.expect("native styles are retained").xml,
            styles
        );
    }
}

#[test]
fn cyclic_duplicate_and_missing_inheritance_never_become_font_defaults() {
    for content in [
        r#"<w:style w:type="character" w:styleId="Hyperlink"><w:basedOn w:val="Hyperlink"/></w:style>"#,
        r#"<w:style w:type="character" w:styleId="Hyperlink"><w:basedOn w:val="Missing"/></w:style>"#,
        r#"<w:style w:type="character" w:styleId="Hyperlink"/><w:style w:type="character" w:styleId="Hyperlink"/>"#,
        r#"<w:style w:type="character" w:styleId="Hyperlink"><w:basedOn w:val="Base"/><w:basedOn w:val="Base"/></w:style><w:style w:type="character" w:styleId="Base"/>"#,
        r#"<w:style w:type="character" w:styleId="Hyperlink"><w:basedOn/></w:style>"#,
    ] {
        let input = source(
            &format!(r#"<w:styles xmlns:w="{WORD}">{content}</w:styles>"#),
            None,
        );
        assert!(
            read(&input).is_err(),
            "invalid selected inheritance must be diagnosed"
        );
    }
    let legal = format!(
        r#"<w:styles xmlns:w="{WORD}"><w:style w:type="character" w:styleId="Hyperlink">
        <w:rPr><w:rFonts w:ascii="Georgia"/></w:rPr></w:style></w:styles>"#
    );
    let input = source(&legal, None);
    assert!(
        read_document_toc_style_source(Some(&input), &duke_pages::parse::ParsedStyleSheet::empty())
            .is_err(),
        "a declared font that the authoritative resolver missed must not become absence"
    );
}

#[test]
fn malformed_or_failed_native_resources_keep_their_diagnostic() {
    for styles in [
        "<!DOCTYPE styles><styles/>",
        "<w:styles>",
        "<w:styles xmlns:w=\"urn:other\"/>",
    ] {
        assert!(
            read(&source(styles, None)).is_err(),
            "malformed native styles cannot create a font context"
        );
    }
    let mut input = source(&format!(r#"<w:styles xmlns:w="{WORD}"/>"#), None);
    input
        .resource_errors
        .push("declared resource\ncould not be read".into());
    assert_eq!(
        read_document_toc_style_source(Some(&input), &duke_pages::parse::ParsedStyleSheet::empty())
            .expect_err("failed resource is rejected"),
        "declared resource\ncould not be read"
    );
}

fn native_docx(styles: &str) -> Vec<u8> {
    use std::io::{Cursor, Read, Write};
    use zip::write::SimpleFileOptions;
    use zip::{ZipArchive, ZipWriter};

    let blank = json!({"kind":"document","name":"Character style","blocks":[{
        "id":"p","type":"paragraph","runs":[{"text":"Native content"}],"style":{},"metadata":{}}]});
    let bytes = office_writer::export_docx_bytes(&blank.to_string())
        .expect("blank native package")
        .0;
    let mut input = ZipArchive::new(Cursor::new(bytes)).expect("writer output is ZIP");
    let mut output = ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..input.len() {
        let mut part = input.by_index(index).expect("native part exists");
        let name = part.name().expect("native part name is valid");
        output
            .start_file(name.as_ref(), SimpleFileOptions::default())
            .expect("native part is writable");
        if name == "word/styles.xml" {
            output
                .write_all(styles.as_bytes())
                .expect("native styles can be written");
        } else {
            let mut data = Vec::new();
            part.read_to_end(&mut data)
                .expect("native part can be read");
            output.write_all(&data).expect("native part can be copied");
        }
    }
    output
        .finish()
        .expect("native package can be finished")
        .into_inner()
}

#[test]
fn native_parser_emits_a_typed_character_font_and_retains_original_resources() {
    let styles = format!(
        r#"<w:styles xmlns:w="{WORD}"><w:style w:type="character" w:styleId="Hyperlink">
        <w:rPr><w:rFonts w:ascii="Georgia" w:eastAsia="宋体"/><w:u/></w:rPr></w:style></w:styles>"#
    );
    let bytes = native_docx(&styles);
    let envelope = crate::parser::parse_office_bytes(&bytes, "character-font.docx")
        .expect("native parser opens DOCX");
    let parsed = serde_json::to_value(envelope).expect("parser DTO is serializable");
    let data = &parsed["payload"]["data"];
    assert_eq!(
        data["documentTocStyleSource"],
        json!({"version":1,"hyperlinkStyleId":"Hyperlink",
        "hyperlinkFont":{"fontFamily":"Georgia","eastAsiaFontFamily":"宋体"}})
    );
    assert_eq!(data["officeSource"]["styles"]["xml"], styles);
}

#[test]
fn invalid_native_character_inheritance_is_a_warning_with_retained_source() {
    let styles = format!(
        r#"<w:styles xmlns:w="{WORD}"><w:style w:type="character" w:styleId="Hyperlink">
        <w:basedOn w:val="Missing"/></w:style></w:styles>"#
    );
    let bytes = native_docx(&styles);
    let envelope = crate::parser::parse_office_bytes(&bytes, "unresolved-font.docx")
        .expect("native content remains readable");
    let parsed: Value = serde_json::to_value(envelope).expect("parser DTO is serializable");
    assert!(
        parsed["payload"]["data"]["documentTocStyleSource"]["unresolved"]
            .as_str()
            .is_some_and(|reason| reason.contains("unresolved inherited style ID")),
        "a failed declared character style remains distinguishable from absence"
    );
    assert_eq!(
        parsed["payload"]["data"]["officeSource"]["styles"]["xml"],
        styles
    );
}
