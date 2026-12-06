use office_io_common::document_note_source::{NOTE_EXTENSION_NAMESPACE, WORD_2013_NAMESPACE};
use std::collections::BTreeMap;

const WORD_NS: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

#[test]
fn footnote_columns_import_the_required_word_decimal_attribute() {
    for count in 0..=4 {
        let xml = format!(
            "<w:sectPr xmlns:w=\"{WORD_NS}\" xmlns:w15=\"{WORD_2013_NAMESPACE}\"><w15:footnoteColumns w:val=\"{count}\"/></w:sectPr>"
        );
        let (settings, _, warnings) =
            super::read_section(Some(&xml), &BTreeMap::new(), "word/document.xml", None)
                .expect("real Word footnote column values must import");
        assert_eq!(
            settings
                .and_then(|settings| settings.footnote)
                .and_then(|footnote| footnote.column_count),
            Some(count),
            "the required w:val attribute must reach the author model"
        );
        assert!(
            warnings.is_empty(),
            "canonical Word columns must not produce a compatibility warning"
        );
    }
    let invalid = format!(
        "<w:sectPr xmlns:w=\"{WORD_NS}\" xmlns:w15=\"{WORD_2013_NAMESPACE}\"><w15:footnoteColumns w:val=\"5\"/></w:sectPr>"
    );
    assert!(
        super::read_section(Some(&invalid), &BTreeMap::new(), "word/document.xml", None).is_err(),
        "invalid native column counts must not be silently removed"
    );
}

#[test]
fn footnote_columns_keep_inherited_owner_and_accept_legacy_source_values() {
    let xml = format!(
        "<w:sectPr xmlns:w=\"{WORD_NS}\" xmlns:w15=\"{WORD_2013_NAMESPACE}\" xmlns:officeNote=\"{NOTE_EXTENSION_NAMESPACE}\"><w15:footnoteColumns w:val=\"2\" officeNote:inheritedColumnsFromDocument=\"1\"/></w:sectPr>"
    );
    let (settings, _, warnings) =
        super::read_section(Some(&xml), &BTreeMap::new(), "word/document.xml", Some(2))
            .expect("inherited document columns must import with provenance");
    let footnote = settings
        .and_then(|settings| settings.footnote)
        .expect("native column provenance needs a section note slot");
    assert_eq!(
        footnote.column_count, None,
        "a matching inherited value must not become an explicit section override"
    );
    assert!(footnote.metadata.expect("native source metadata must survive")["officeNoteColumnsSource"]["baseline"]["inheritedFromDocument"].as_bool() == Some(true), "the native inherited owner must survive save and reopen");
    assert!(
        warnings.is_empty(),
        "matching native defaults must not be reported as stale"
    );
    let legacy = format!(
        "<w:sectPr xmlns:w=\"{WORD_NS}\" xmlns:w15=\"{WORD_2013_NAMESPACE}\"><w15:footnoteColumns w15:val=\"1\"/></w:sectPr>"
    );
    let (settings, _, _) =
        super::read_section(Some(&legacy), &BTreeMap::new(), "word/document.xml", None)
            .expect("previous Office Studio sources must remain importable for normalization");
    assert_eq!(
        settings
            .and_then(|settings| settings.footnote)
            .and_then(|footnote| footnote.column_count),
        Some(1),
        "legacy authored counts must retain their value"
    );
}

#[test]
fn native_no_endnote_keeps_true_false_and_legacy_section_values() {
    for (property, expected) in [
        ("<w:noEndnote/>", true),
        ("<w:noEndnote w:val=\"true\"/>", true),
        ("<w:noEndnote w:val=\"0\"/>", false),
        ("<w:noEndnote w:val=\"false\"/>", false),
        ("<w:suppressEndnotes/>", true),
        ("<w:suppressEndnotes w:val=\"0\"/>", false),
    ] {
        let xml = format!("<w:sectPr xmlns:w=\"{WORD_NS}\">{property}</w:sectPr>");
        let (_, suppression, warnings) =
            super::read_section(Some(&xml), &BTreeMap::new(), "word/document.xml", None)
                .expect("native and previous author suppression must import");
        assert_eq!(
            suppression,
            Some(expected),
            "native section value: {property}"
        );
        assert!(
            warnings.is_empty(),
            "unambiguous section values have no warning"
        );
    }
}

#[test]
fn duplicate_conflicting_and_invalid_native_endnote_suppression_is_rejected() {
    for properties in [
        "<w:noEndnote/><w:noEndnote/>",
        "<w:noEndnote/><w:noEndnote w:val=\"0\"/>",
        "<w:noEndnote/><w:suppressEndnotes/>",
        "<w:noEndnote w:val=\"0\"/><w:suppressEndnotes/>",
        "<w:suppressEndnotes/><w:suppressEndnotes/>",
        "<w:noEndnote w:val=\"invalid\"/>",
    ] {
        let xml = format!("<w:sectPr xmlns:w=\"{WORD_NS}\">{properties}</w:sectPr>");
        assert!(
            super::read_section(Some(&xml), &BTreeMap::new(), "word/document.xml", None).is_err(),
            "ambiguous suppression must not overwrite author settings: {properties}"
        );
    }
}
