//! Retain independently resolved previous pPr and auditable native revision evidence.
//! ONLYOFFICE core 17bd0351, OOXML/DocxFormat/Logic/ParagraphProperty.cpp,
//! CPPrChange stores prior paragraph properties independently of current text.

use std::collections::BTreeMap;
use std::collections::HashMap;

use duke_pages::parse;
use duke_pages::parse::ParseContext;
use duke_pages::parse::ParsedStyleSheet;
use office_io_common::conditional_format_xml;
use serde_json::Value;
use serde_json::json;

use crate::document_format_sidecar;
use crate::document_format_sidecar::Element;
use crate::document_native_xml;

fn properties(
    node: &Element,
    xml: &str,
    namespaces: &BTreeMap<String, String>,
) -> Result<Vec<Value>, String> {
    fn children(node: &conditional_format_xml::Element) -> Vec<duke_pages::WordProperty> {
        node.children
            .iter()
            .filter(|child| child.name != "pPrChange")
            .map(|child| {
                let attributes = child
                    .attrs
                    .iter()
                    .filter(|(key, _)| !key.starts_with("xmlns"))
                    .map(|(key, value)| (key.clone(), value.clone()))
                    .collect();
                // Match the native revision DTO exactly. Empty attributes/children
                // are omitted there; a second JSON shape prevents safe promotion.
                duke_pages::WordProperty {
                    name: child.qualified_name.clone(),
                    attributes,
                    children: children(child),
                }
            })
            .collect()
    }
    let complete = document_native_xml::complete_fragment(xml, node, namespaces)?;
    children(&conditional_format_xml::parse(&complete)?)
        .into_iter()
        .map(|property| serde_json::to_value(property).map_err(|error| error.to_string()))
        .collect()
}

fn has_change(node: &Element) -> bool {
    node.name.ends_with("Change")
        || matches!(node.name.as_str(), "ins" | "del" | "moveFrom" | "moveTo")
        || node.children.iter().any(has_change)
}

fn format_change_attributes(
    xml: &str,
    change: &Element,
    scope: &BTreeMap<String, String>,
) -> Result<Option<conditional_format_xml::Element>, String> {
    const WORD: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const STRICT_WORD: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";
    const XMLNS: &str = "http://www.w3.org/2000/xmlns/";
    let fragment = document_native_xml::complete_fragment(xml, change, scope)?;
    let node = conditional_format_xml::parse(&fragment)?;
    let word = node.namespace.as_str();
    // ONLYOFFICE core 17bd0351, ParagraphProperty.cpp CPPrChange, carries
    // oouserid as an unqualified source author identifier.
    let accepted = [WORD, STRICT_WORD].contains(&word)
        && node.attrs.keys().all(|name| {
            let namespace = node.attribute_namespaces.get(name).map(String::as_str);
            namespace == Some(XMLNS)
                || (name == "oouserid" && namespace.is_none_or(str::is_empty))
                || (namespace == Some(word)
                    && matches!(name.rsplit(':').next(), Some("id" | "author" | "date")))
        })
        && node.attribute_ns(word, "id").is_some()
        && node.attribute_ns("", "oouserid").is_none_or(|id| {
            !id.trim().is_empty() && id.len() <= 1024 && !id.chars().any(char::is_control)
        });
    Ok(accepted.then_some(node))
}

pub(super) fn read(
    root: &Element,
    xml: &str,
    namespaces: &BTreeMap<String, String>,
    styles: &ParsedStyleSheet,
    headings: &super::heading_source::Styles,
    tabs: &super::tab_source::Styles,
    borders: &super::paragraph_borders::Styles,
    wrap: &document_format_sidecar::ParagraphWordWrap,
) -> Result<Option<Value>, String> {
    let Some(current) = root.child("pPr") else {
        return Ok(None);
    };
    let changes: Vec<_> = current
        .children
        .iter()
        .filter(|child| child.name == "pPrChange")
        .collect();
    let [change] = changes.as_slice() else {
        return Ok(None);
    };
    let Some(previous) = change.child("pPr") else {
        return Ok(None);
    };
    if change.children.len() != 1
        || has_change(previous)
        || current
            .children
            .iter()
            .any(|child| child.name != "pPrChange" && has_change(child))
        || previous.child("sectPr").is_some()
        || current.child("sectPr").is_some()
    {
        return Ok(None);
    }
    let scope = super::scope(change, &super::scope(current, namespaces));
    let Some(change_attributes) = format_change_attributes(xml, change, &scope)? else {
        return Ok(None);
    };
    let word = change_attributes.namespace.as_str();
    let previous_xml = document_native_xml::complete_fragment(xml, previous, &scope)?;
    let previous_xml = document_format_sidecar::canonical_resource(&previous_xml, "w:pPr")?;
    let previous_paragraph = format!(
        "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">{previous_xml}</w:p>"
    );
    let prior = document_format_sidecar::parse_xml(&previous_paragraph)?;
    let prior_properties = prior
        .child("pPr")
        .ok_or("Prior paragraph properties are missing")?;
    let parts = HashMap::new();
    let assets = HashMap::new();
    let context = ParseContext {
        relationships: HashMap::new(),
        content_types: Default::default(),
        parts: &parts,
        binary_assets: &assets,
        style_sheet: styles,
        warnings: Default::default(),
    };
    let style = parse::parse_paragraph_style(&previous_paragraph, &context).unwrap_or_default();
    // List/section transitions need the structural revision model, not a pPr snapshot.
    if style.numbering.is_some() {
        return Ok(None);
    }
    let style_id = style.style_id.as_deref();
    let mut details = json!({ "kind": "paragraph", "style": style,
        "sourceFormat": super::property(Some(prior_properties), "pPr", &previous_paragraph, style_id, namespaces),
        "officeParagraphSpacingSource": super::paragraph_spacing::inherited(styles, style_id) });
    let word_wrap = prior_properties
        .child("wordWrap")
        .map(|node| !matches!(node.attribute("val"), Some("0" | "false" | "off")))
        .or_else(|| wrap.resolve(style_id.unwrap_or("")));
    if let Some(word_wrap) = word_wrap {
        details["style"]["wordWrap"] = json!(word_wrap);
    }
    if let Some(name) = style_id.and_then(|id| headings.name(id)) {
        details["sourceFormat"]["paragraphStyleName"] = json!(name);
    }
    if let Some(value) =
        super::heading_source::read(&prior, &previous_paragraph, namespaces, headings, style_id)?
    {
        details["headingCollapsed"] = json!(value);
    }
    if let Some(value) =
        super::paragraph_borders::read(&prior, &previous_paragraph, namespaces, borders, style_id)?
    {
        details["officeParagraphBorders"] = value;
    }
    if let Some(value) = super::tab_source::read(
        &prior,
        &previous_paragraph,
        namespaces,
        tabs,
        style_id,
        style.tab_stops.as_deref(),
    )? {
        if value["directionSpecified"].as_bool() == Some(true) {
            details["style"]["direction"] = value["direction"].clone();
        }
        details["officeParagraphTabs"] = value;
    }
    let clean = format!(
        "{}{}",
        &xml[current.start..change.start],
        &xml[change.end..current.end]
    );
    Ok(Some(
        json!({ "version": 1, "sourceId": change_attributes.attribute_ns(word, "id"), "author": change_attributes.attribute_ns(word, "author"),
        "date": change_attributes.attribute_ns(word, "date"), "sourceAuthorId": change_attributes.attribute_ns("", "oouserid"),
        "properties": { "before": properties(previous, xml, &scope)?, "after": properties(current, xml, namespaces)? },
        "currentPropertiesXml": &xml[current.start..current.end], "cleanPropertiesXml": clean,
        "previous": { "type": "paragraph", "details": details, "content": "" } }),
    ))
}

#[cfg(test)]
mod tests {
    use std::collections::HashMap;

    use duke_pages::OoxmlPackage;
    use duke_pages::OoxmlPart;
    use duke_pages::parse;

    use crate::document_format_sidecar;
    use crate::document_native_xml;

    #[test]
    fn previous_properties_resolve_against_real_styles_and_keep_native_tabs_and_wrap() {
        let styles_xml = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:styleId="Old"><w:pPr><w:jc w:val="center"/><w:keepNext/><w:wordWrap w:val="0"/><w:tabs><w:tab w:val="right" w:pos="720"/></w:tabs></w:pPr></w:style></w:styles>"#;
        let styles = parse::parse_style_sheet(&OoxmlPackage {
            parts: HashMap::from([(
                "word/styles.xml".into(),
                OoxmlPart {
                    name: "word/styles.xml".into(),
                    content: styles_xml.into(),
                },
            )]),
            binary_assets: HashMap::new(),
            warnings: Vec::new(),
        });
        let xml = r#"<w:p><w:pPr><w:jc w:val="right"/><w:pPrChange w:id="4" w:author="Mira" oouserid="source&amp;id"><w:pPr><w:pStyle w:val="Old"/><w:kinsoku w:val="0"/></w:pPr></w:pPrChange></w:pPr><w:r><w:t>Current</w:t></w:r></w:p>"#;
        let root = document_format_sidecar::parse_xml(xml).expect("paragraph source");
        let proof = super::read(
            &root,
            xml,
            &document_native_xml::standard_word_namespaces(),
            &styles,
            &Default::default(),
            &super::super::tab_source::Styles::from_xml(styles_xml).expect("tabs"),
            &Default::default(),
            &document_format_sidecar::read_word_wrap_xml(styles_xml).expect("wrap styles"),
        )
        .expect("prior properties")
        .expect("one independent paragraph change");
        let prior = &proof["previous"]["details"];
        assert_eq!(
            prior["style"]["align"], "center",
            "old named-style cascade must resolve independently"
        );
        assert_eq!(prior["style"]["keepNext"], true);
        assert_eq!(prior["style"]["wordWrap"], false);
        assert!(
            prior["officeParagraphTabs"].is_object(),
            "native tab evidence is needed after rejection"
        );
        assert!(
            prior["sourceFormat"]["propertiesXml"]
                .as_str()
                .expect("old XML")
                .contains("kinsoku"),
            "unmodeled properties must survive"
        );
        assert_eq!(
            proof["cleanPropertiesXml"],
            "<w:pPr><w:jc w:val=\"right\"/></w:pPr>"
        );
        assert_eq!(
            proof["properties"]["before"][0]["attributes"]["w:val"],
            "Old"
        );
        assert_eq!(proof["sourceAuthorId"], "source&id");
    }

    #[test]
    fn nested_revision_or_section_properties_are_not_silently_promoted() {
        let styles = parse::empty_style_sheet();
        for prior in [
            "<w:pPr><w:pPrChange w:id=\"9\"><w:pPr/></w:pPrChange></w:pPr>",
            "<w:pPr><w:sectPr/></w:pPr>",
        ] {
            let xml =
                format!("<w:p><w:pPr><w:pPrChange w:id=\"4\">{prior}</w:pPrChange></w:pPr></w:p>");
            let root = document_format_sidecar::parse_xml(&xml).expect("well-formed source");
            assert!(
                super::read(
                    &root,
                    &xml,
                    &document_native_xml::standard_word_namespaces(),
                    &styles,
                    &Default::default(),
                    &Default::default(),
                    &Default::default(),
                    &Default::default()
                )
                .expect("retained source")
                .is_none(),
                "unsupported nested/structural history must remain unresolved"
            );
        }
    }
}
