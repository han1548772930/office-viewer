//! Native footnote columns use the Word 2013 element with the WordprocessingML
//! decimal attribute. Author provenance and inherited defaults retain one owner.
use office_io_common::document_note_source::{NOTE_EXTENSION_NAMESPACE, WORD_2013_NAMESPACE};
use serde_json::Value;

use super::super::{get, source_xml};
use crate::ExportError;

pub(super) fn section_columns(footnotes: &Value, defaults: &Value) -> Result<String, ExportError> {
    let own_count = get(footnotes, "columnCount").as_u64();
    let Some(count) = own_count.or_else(|| get(defaults, "columnCount").as_u64()) else {
        return Ok(String::new());
    };
    if count > 4 {
        return Err(ExportError::invalid("脚注列数需要在 0 到 4 之间。"));
    }
    let provenance = get(get(footnotes, "metadata"), "officeNoteColumnsSource");
    if !provenance.is_null() && get(provenance, "version").as_u64() != Some(1) {
        return Err(ExportError::invalid("脚注列数来源版本无效。"));
    }
    let mut element = if let Some(xml) = get(provenance, "xml").as_str() {
        source_xml::parse_xml(xml, false).map_err(ExportError::invalid)?
    } else {
        source_xml::Element {
            name: "w15:footnoteColumns".into(),
            namespace: WORD_2013_NAMESPACE.into(),
            local: "footnoteColumns".into(),
            attributes: Vec::new(),
            content: Vec::new(),
            empty: true,
        }
    };
    if element.namespace != WORD_2013_NAMESPACE || element.local != "footnoteColumns" {
        return Err(ExportError::invalid("脚注列数来源根节点无效。"));
    }
    element.attributes.retain(|attribute| {
        !(attribute.local == "val"
            && (attribute.namespace == WORD_2013_NAMESPACE
                || attribute.namespace == source_xml::WORD_NAMESPACE))
            && !(attribute.namespace == NOTE_EXTENSION_NAMESPACE
                && attribute.local == "inheritedColumnsFromDocument")
    });
    let prefix = super::namespace_prefix(&mut element, "w15", WORD_2013_NAMESPACE);
    element.name = format!("{prefix}:footnoteColumns");
    let value_prefix = super::namespace_prefix(&mut element, "w", source_xml::WORD_NAMESPACE);
    element.attributes.push(source_xml::Attribute {
        name: format!("{value_prefix}:val"),
        namespace: source_xml::WORD_NAMESPACE.into(),
        local: "val".into(),
        value: count.to_string(),
    });
    if own_count.is_none() {
        super::extension_attribute(&mut element, "inheritedColumnsFromDocument", "1");
    }
    Ok(element.render(None))
}

#[cfg(test)]
mod tests {
    use office_io_common::conditional_format_xml as native;
    use serde_json::json;

    use super::*;

    #[test]
    fn footnote_columns_decimal_attribute_is_in_the_word_namespace() {
        for count in 0..=4 {
            let xml = section_columns(&json!({ "columnCount": count }), &Value::Null)
                .expect("all native footnote column counts must be writable");
            let element =
                native::parse(&xml).expect("native footnote columns must be namespace complete");
            assert!(
                element.is(WORD_2013_NAMESPACE, "footnoteColumns"),
                "the Office 2013 element must retain its schema namespace"
            );
            assert_eq!(
                element.attribute_ns(source_xml::WORD_NAMESPACE, "val"),
                Some(count.to_string().as_str()),
                "Word requires the w:val decimal attribute"
            );
            assert_eq!(
                element.attribute_ns(WORD_2013_NAMESPACE, "val"),
                None,
                "the invalid legacy w15:val must not corrupt a Word document"
            );
        }
        assert!(
            section_columns(&json!({ "columnCount": 5 }), &Value::Null).is_err(),
            "native column counts above four must be rejected"
        );
    }

    #[test]
    fn footnote_columns_preserve_author_extensions_and_inherited_defaults() {
        let source = format!(
            "<col:footnoteColumns xmlns:col=\"{WORD_2013_NAMESPACE}\" xmlns:author=\"urn:author\" col:val=\"3\" author:keep=\"payload\"/>"
        );
        let settings = json!({ "columnCount": 2, "metadata": { "officeNoteColumnsSource": { "version": 1, "xml": source } } });
        let xml = section_columns(&settings, &json!({ "columnCount": 4 }))
            .expect("explicit author columns override defaults");
        let explicit = native::parse(&xml).expect("source extension namespaces must remain valid");
        assert_eq!(
            explicit.attribute_ns("urn:author", "keep"),
            Some("payload"),
            "unmapped author properties must survive native normalization"
        );
        assert_eq!(
            explicit.attribute_ns(source_xml::WORD_NAMESPACE, "val"),
            Some("2"),
            "the current author count must replace a legacy source value"
        );
        assert_eq!(
            explicit.attribute_ns(NOTE_EXTENSION_NAMESPACE, "inheritedColumnsFromDocument"),
            None,
            "an explicit override must retain its ownership"
        );
        let inherited = native::parse(
            &section_columns(&Value::Null, &json!({ "columnCount": 1 }))
                .expect("document defaults must reach native sections"),
        )
        .expect("inherited column metadata must be namespace complete");
        assert_eq!(
            inherited.attribute_ns(NOTE_EXTENSION_NAMESPACE, "inheritedColumnsFromDocument"),
            Some("1"),
            "the importer must distinguish inherited columns from an explicit override"
        );
    }
}
