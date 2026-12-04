//! Authored proofing overrides for the native Word text-run properties.

use serde_json::Value;

use super::{ExportError, get, source_xml};
use source_xml::{Content, Element};

fn checked_tag(value: &Value) -> Result<&str, ExportError> {
    let Some(tag) = value.as_str() else {
        return Err(ExportError::invalid("Invalid Word proofing language"));
    };
    let mut components = tag.split('-');
    if tag.len() > 80
        || components.next().is_none_or(|head| {
            !(2..=8).contains(&head.len()) || !head.bytes().all(|byte| byte.is_ascii_alphabetic())
        })
        || components.any(|part| {
            part.is_empty()
                || part.len() > 8
                || !part.bytes().all(|byte| byte.is_ascii_alphanumeric())
        })
    {
        return Err(ExportError::invalid("Invalid Word proofing language tag"));
    }
    Ok(tag)
}

fn overlay(properties: &mut Element, name: &str, value: Element) {
    if let Some(slot) = properties
        .content
        .iter_mut()
        .find(|item| matches!(item, Content::Element(element) if element.is_word(name)))
    {
        *slot = Content::Element(value);
    } else {
        properties.content.push(Content::Element(value));
    }
}

pub(super) fn apply(run: &Value, properties: &mut Element) -> Result<(), ExportError> {
    let proofing = get(get(run, "metadata"), "documentProofing");
    if proofing.is_null() {
        return Ok(());
    }
    let Some(proofing) = proofing.as_object() else {
        return Err(ExportError::invalid("Invalid Word proofing settings"));
    };
    let mut language = properties
        .child("lang")
        .cloned()
        .unwrap_or_else(|| Element::word("lang"));
    let mut changed = false;
    for (key, attribute) in [
        ("language", "val"),
        ("eastAsia", "eastAsia"),
        ("bidi", "bidi"),
    ] {
        if let Some(tag) = proofing.get(key) {
            language.set_word_attribute(attribute, checked_tag(tag)?);
            changed = true;
        }
    }
    if changed {
        overlay(properties, "lang", language);
    }
    if let Some(value) = proofing.get("noProof") {
        let Some(skip) = value.as_bool() else {
            return Err(ExportError::invalid("Invalid Word proofing exclusion"));
        };
        let mut element = Element::word("noProof");
        if !skip {
            element.set_word_attribute("val", "0");
        }
        overlay(properties, "noProof", element);
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    #[test]
    fn explicit_language_preserves_other_scripts_and_clears_inherited_no_proof() {
        let mut properties = Element::word("rPr");
        let mut lang = Element::word("lang");
        lang.set_word_attribute("val", "en-US");
        lang.set_word_attribute("eastAsia", "ja-JP");
        properties.content.push(Content::Element(lang));
        properties
            .content
            .push(Content::Element(Element::word("noProof")));
        apply(&json!({ "metadata": { "documentProofing": { "language": "fr-FR", "noProof": false } } }), &mut properties)
            .expect("valid language settings");
        let xml = properties.render(None);
        assert!(
            xml.contains("w:val=\"fr-FR\""),
            "new proofing language must be written"
        );
        assert!(
            xml.contains("w:eastAsia=\"ja-JP\""),
            "existing script language must survive"
        );
        assert!(
            xml.contains("<w:noProof w:val=\"0\"/>"),
            "direct false overrides inherited noProof"
        );
        assert_eq!(
            xml.matches("<w:lang").count(),
            1,
            "run property must not be duplicated"
        );
    }
}
