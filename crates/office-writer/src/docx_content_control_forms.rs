//! Native ONLYOFFICE form properties, retaining unknown source extensions.
//! Vocabulary: fixed x2t Sdt.cpp CFormPr/CTextFormPr, recorded in
//! third_party/onlyoffice-text-form/NOTICE. Model state remains authoritative.
use serde_json::Value;

use super::{ContentControl, get, source_xml};
use crate::ExportError;

/// ONLYOFFICE CSdtPicture in fixed x2t Sdt.cpp (17bd0351dd86be42e98382086938e18969a4e7ab)
/// reads and writes `w:signature` alongside the picture's layout attributes.
/// Layout attributes remain sourced; the authored signature-form marker is
/// emitted as a native property rather than only an application-side cache.
pub(super) fn preserve_picture_properties(
    control: &ContentControl,
    source: &source_xml::Element,
    generated: &mut source_xml::Element,
) {
    if control.kind != "picture" {
        return;
    }
    let source_picture = source.children().find(|node| node.is_word("picture"));
    for property in &mut generated.content {
        let source_xml::Content::Element(picture) = property else {
            continue;
        };
        if !picture.is_word("picture") {
            continue;
        }
        if let Some(source_picture) = source_picture {
            *picture = source_picture.clone();
        }
        if let Some(signature) =
            get(get(&control.value, "metadata"), "nativeSignatureForm").as_bool()
        {
            picture.set_word_attribute("signature", if signature { "1" } else { "0" });
        }
        return;
    }
}

fn take_property(root: &mut source_xml::Element, local: &str) -> source_xml::Element {
    let found = root.content.iter().position(
        |content| matches!(content, source_xml::Content::Element(node) if node.is_word(local)),
    );
    let node = found.and_then(|index| match root.content.remove(index) {
        source_xml::Content::Element(node) => Some(node),
        _ => None,
    });
    root.content.retain(
        |content| !matches!(content, source_xml::Content::Element(node) if node.is_word(local)),
    );
    node.unwrap_or_else(|| source_xml::Element::word(local))
}

fn clear_attributes(node: &mut source_xml::Element, names: &[&str]) {
    node.attributes.retain(|attribute| {
        attribute.namespace != source_xml::WORD_NAMESPACE
            || !names.contains(&attribute.local.as_str())
    });
}

fn append(root: &mut source_xml::Element, mut node: source_xml::Element) {
    node.empty = node.content.is_empty();
    root.content.push(source_xml::Content::Element(node));
}

fn text_attribute(
    node: &mut source_xml::Element,
    model: &Value,
    key: &str,
    native: &str,
) -> Result<(), ExportError> {
    let value = get(model, key);
    if value.is_null() {
        return Ok(());
    }
    let value = value
        .as_str()
        .ok_or_else(|| ExportError::invalid(format!("DOCX form {key} must be text")))?;
    node.set_word_attribute(native, value);
    Ok(())
}

pub(super) fn merge(
    root: &mut source_xml::Element,
    control: &ContentControl,
) -> Result<(), ExportError> {
    let mut form = take_property(root, "formPr");
    let value = get(&control.value, "form");
    if !value.is_null() {
        if !value.is_object() {
            return Err(ExportError::invalid(
                "DOCX form properties must be an object",
            ));
        }
        clear_attributes(&mut form, &["key", "label", "helpText", "required"]);
        for key in ["key", "label", "helpText"] {
            text_attribute(&mut form, value, key, key)?;
        }
        if let Some(required) = get(value, "required").as_bool() {
            form.set_word_attribute("required", if required { "1" } else { "0" });
        } else if !get(value, "required").is_null() {
            return Err(ExportError::invalid("DOCX form required must be boolean"));
        }
        append(root, form);
    }
    let mut text_form = take_property(root, "textFormPr");
    let value = get(&control.value, "textForm");
    if value.is_null() {
        return Ok(());
    }
    if !value.is_object() || control.kind != "text" {
        return Err(ExportError::invalid(
            "DOCX text-form properties require a text control",
        ));
    }
    clear_attributes(&mut text_form, &["multiLine"]);
    if let Some(multi_line) = get(&control.value, "multiLine").as_bool() {
        text_form.set_word_attribute("multiLine", if multi_line { "1" } else { "0" });
    }
    let mut maximum_node = take_property(&mut text_form, "maxCharacters");
    let mut format_node = take_property(&mut text_form, "format");
    let mut comb_node = take_property(&mut text_form, "comb");
    let comb = get(value, "comb");
    if !comb.is_null() {
        if !comb.is_object() {
            return Err(ExportError::invalid(
                "DOCX comb properties must be an object",
            ));
        }
        clear_attributes(&mut comb_node, &["width", "wRule", "sym", "font"]);
        let width = get(comb, "widthTwips");
        if !width.is_null() {
            let width = width
                .as_i64()
                .filter(|value| (-31680..=31680).contains(value))
                .ok_or_else(|| ExportError::invalid("DOCX comb width is out of range"))?;
            comb_node.set_word_attribute("width", width.to_string());
        }
        for (key, attribute) in [
            ("widthRule", "wRule"),
            ("placeholderSymbol", "sym"),
            ("placeholderFont", "font"),
        ] {
            text_attribute(&mut comb_node, comb, key, attribute)?;
        }
        append(&mut text_form, comb_node);
        let border = get(comb, "border");
        if !border.is_null() {
            let mut node = take_property(&mut text_form, "combBorder");
            clear_attributes(&mut node, &["val", "color", "sz"]);
            let style = match get(border, "style").as_str().unwrap_or("solid") {
                "solid" => "single",
                "none" => "nil",
                "dashed" => "dashed",
                "dotted" => "dotted",
                "double" => "double",
                _ => return Err(ExportError::invalid("DOCX comb border style is invalid")),
            };
            node.set_word_attribute("val", style);
            if let Some(color) = get(border, "color").as_str() {
                node.set_word_attribute("color", color.trim_start_matches('#'));
            }
            if !get(border, "widthPt").is_null() {
                let width = get(border, "widthPt")
                    .as_f64()
                    .filter(|width| width.is_finite() && (0.0..=12.0).contains(width))
                    .ok_or_else(|| ExportError::invalid("DOCX comb border width is invalid"))?;
                node.set_word_attribute("sz", (width * 8.0).round().to_string());
            }
            append(&mut text_form, node);
        }
    } else {
        take_property(&mut text_form, "combBorder");
    }
    let maximum = get(value, "maxCharacters");
    if !maximum.is_null() {
        let maximum = maximum
            .as_i64()
            .filter(|value| (-1..=1_000_000).contains(value))
            .ok_or_else(|| ExportError::invalid("DOCX text-form maximum is out of range"))?;
        maximum_node.set_word_attribute("val", maximum.to_string());
        append(&mut text_form, maximum_node);
    }
    let format = get(value, "format");
    if !format.is_null() {
        let kind = get(format, "type")
            .as_str()
            .filter(|kind| ["none", "digit", "letter", "mask", "regExp"].contains(kind))
            .ok_or_else(|| ExportError::invalid("DOCX text-form format is invalid"))?;
        clear_attributes(&mut format_node, &["type", "val", "symbols"]);
        format_node.set_word_attribute("type", kind);
        text_attribute(&mut format_node, format, "value", "val")?;
        text_attribute(&mut format_node, format, "symbols", "symbols")?;
        append(&mut text_form, format_node);
    }
    append(root, text_form);
    Ok(())
}
