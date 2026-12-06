//! Declare author font defaults before Word supplies locale-dependent themes.

use office_io_common::conditional_format_xml::{self as native, Element};
use office_io_common::document_watermark;

use crate::ExportError;
use crate::opc::Package;
use crate::xml;

const DRAWING: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const WORD: &str = document_watermark::WORD_NS;
const REL_BASE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

fn child<'node>(node: &'node Element, name: &str) -> Option<&'node Element> {
    node.children.iter().find(|node| node.is(WORD, name))
}

fn child_mut<'node>(node: &'node mut Element, name: &str) -> Option<&'node mut Element> {
    node.children.iter_mut().find(|node| node.is(WORD, name))
}

fn word_xml(value: &str) -> Result<Element, ExportError> {
    native::parse(&format!(
        "<w:settings xmlns:w=\"{WORD}\">{value}</w:settings>"
    ))
    .map_err(ExportError::invalid)
}

pub(super) fn prepare(package: &mut Package) -> Result<(), ExportError> {
    let mut fonts = ("Aptos".to_owned(), "Aptos".to_owned(), "Aptos".to_owned());
    package.rewrite_xml("word/styles.xml", |xml| {
        let mut root = native::parse(xml).map_err(ExportError::invalid)?;
        if let Some(run) = child_mut(&mut root, "docDefaults")
            .and_then(|node| child_mut(node, "rPrDefault"))
            .and_then(|node| child_mut(node, "rPr"))
        {
            if let Some(node) = child_mut(run, "rFonts") {
                fonts.0 = node.attribute_ns(WORD, "ascii").unwrap_or("Aptos").into();
                fonts.1 = node
                    .attribute_ns(WORD, "eastAsia")
                    .unwrap_or(&fonts.0)
                    .into();
                fonts.2 = node.attribute_ns(WORD, "cs").unwrap_or(&fonts.0).into();
                if node.attribute_ns(WORD, "cs").is_none()
                    && node.attribute_ns(WORD, "cstheme").is_none()
                {
                    node.set_attr_ns(WORD, "w:cs", &fonts.2);
                }
            }
            if let Some(lang) = child_mut(run, "lang") {
                let value = lang.attribute_ns(WORD, "val").unwrap_or("zh-CN").to_owned();
                if lang.attribute_ns(WORD, "eastAsia").is_none() {
                    lang.set_attr_ns(WORD, "w:eastAsia", &value);
                }
                if lang.attribute_ns(WORD, "bidi").is_none() {
                    lang.set_attr_ns(WORD, "w:bidi", &value);
                }
            }
        }
        Ok(root.render())
    })?;
    if !package.contains_part("word/theme/theme1.xml") {
        package.add_xml(
            "word/theme/theme1.xml",
            "application/vnd.openxmlformats-officedocument.theme+xml",
            theme(&fonts),
        )?;
        package.add_relationship(
            Some("word/document.xml"),
            "rIdOfficeWatermarkTheme",
            &format!("{REL_BASE}theme"),
            "theme/theme1.xml",
            false,
        )?;
    }
    if !package.contains_part("word/settings.xml") {
        package.add_xml(
            "word/settings.xml",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml",
            format!("<w:settings xmlns:w=\"{WORD}\"/>"),
        )?;
        package.add_relationship(
            Some("word/document.xml"),
            "rIdOfficeWatermarkSettings",
            &format!("{REL_BASE}settings"),
            "settings.xml",
            false,
        )?;
    }
    package.rewrite_xml("word/settings.xml", |xml| {
        let mut root = native::parse(xml).map_err(ExportError::invalid)?;
        // The model's existing tab stop and compatibility options take precedence.
        let defaults = word_xml(
            "<w:defaultTabStop w:val=\"720\"/><w:characterSpacingControl w:val=\"doNotCompress\"/>\
             <w:compat><w:useFELayout/><w:compatSetting w:name=\"compatibilityMode\" \
             w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"12\"/>\
             <w:compatSetting w:name=\"useWord2013TrackBottomHyphenation\" \
             w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"1\"/></w:compat>\
             <w:themeFontLang w:val=\"en-US\" w:eastAsia=\"zh-CN\"/>\
             <w:decimalSymbol w:val=\".\"/><w:listSeparator w:val=\",\"/>",
        )?;
        for node in defaults.children {
            if child(&root, &node.name).is_none() {
                root.push(node);
            }
        }
        Ok(root.render())
    })
}

fn theme(fonts: &(String, String, String)) -> String {
    let latin = xml::escape(&fonts.0);
    let east_asia = xml::escape(&fonts.1);
    let bidi = xml::escape(&fonts.2);
    let family = format!(
        "<a:latin typeface=\"{latin}\"/><a:ea typeface=\"{east_asia}\"/><a:cs typeface=\"{bidi}\"/>"
    );
    let colors = [
        ("dk1", "000000"),
        ("lt1", "FFFFFF"),
        ("dk2", "44546A"),
        ("lt2", "E7E6E6"),
        ("accent1", "4472C4"),
        ("accent2", "ED7D31"),
        ("accent3", "A5A5A5"),
        ("accent4", "FFC000"),
        ("accent5", "5B9BD5"),
        ("accent6", "70AD47"),
        ("hlink", "0563C1"),
        ("folHlink", "954F72"),
    ];
    let mut scheme = String::new();
    for (name, color) in colors {
        scheme.push_str(&format!(
            "<a:{name}><a:srgbClr val=\"{color}\"/></a:{name}>"
        ));
    }
    let fill = "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>";
    let line = format!("<a:ln w=\"9525\">{fill}<a:prstDash val=\"solid\"/></a:ln>");
    let effect = "<a:effectStyle><a:effectLst/></a:effectStyle>";
    format!(
        "<a:theme xmlns:a=\"{DRAWING}\" name=\"Office Studio\"><a:themeElements>\
         <a:clrScheme name=\"Office Studio\">{scheme}</a:clrScheme>\
         <a:fontScheme name=\"Office Studio\"><a:majorFont>{family}</a:majorFont>\
         <a:minorFont>{family}</a:minorFont></a:fontScheme>\
         <a:fmtScheme name=\"Office Studio\"><a:fillStyleLst>{fill}{fill}{fill}</a:fillStyleLst>\
         <a:lnStyleLst>{line}{line}{line}</a:lnStyleLst>\
         <a:effectStyleLst>{effect}{effect}{effect}</a:effectStyleLst>\
         <a:bgFillStyleLst>{fill}{fill}{fill}</a:bgFillStyleLst></a:fmtScheme>\
         </a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>"
    )
}
