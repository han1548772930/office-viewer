//! Unexecuted contracts for native compatibility preservation and overlay.

use super::{WORD, from_settings, to_xml};
use crate::conditional_format_xml as native;

#[test]
fn mode_overlay_keeps_unknown_flags_attributes_and_extensions() {
    let source = format!(
        r#"<x:settings xmlns:x="{WORD}" xmlns:e="urn:example"><x:compat><x:useFELayout/><x:compatSetting x:name="compatibilityMode" x:uri="http://schemas.microsoft.com/office/word" x:val="14" e:tag="keep"/><e:custom e:enabled="true"/></x:compat></x:settings>"#
    );
    let mut value = from_settings(Some(&source)).expect("valid authored settings");
    assert_eq!(value.mode, Some(14));
    value.mode = Some(15);
    let written = to_xml(&value).expect("overlay writes");
    let parsed = native::parse(&written).expect("written namespace bindings are complete");
    let modes = parsed
        .children
        .iter()
        .filter(|node| super::is_mode(node))
        .collect::<Vec<_>>();
    assert_eq!(modes.len(), 1);
    assert_eq!(modes[0].attribute_ns(WORD, "val"), Some("15"));
    assert_eq!(modes[0].attribute_ns("urn:example", "tag"), Some("keep"));
    assert!(
        parsed
            .children
            .iter()
            .any(|node| node.is(WORD, "useFELayout")),
        "unmodeled legacy options survive"
    );
    assert!(
        parsed
            .children
            .iter()
            .any(|node| node.is("urn:example", "custom")),
        "extension children survive"
    );
    value.mode = None;
    let cleared = native::parse(&to_xml(&value).expect("clear mode")).expect("clear XML");
    assert!(
        !cleared.children.iter().any(super::is_mode),
        "an absent authored mode removes only the mode override"
    );
    assert!(
        cleared
            .children
            .iter()
            .any(|node| node.is("urn:example", "custom")),
        "clear must retain extensions"
    );
}

#[test]
fn absent_and_strict_sources_keep_their_semantics() {
    let empty = from_settings(None).expect("absence is valid");
    assert_eq!(empty.mode, None);
    let node = native::parse(&to_xml(&empty).expect("explicit empty compat")).expect("compat");
    assert!(
        node.is(WORD, "compat") && node.children.is_empty(),
        "absence does not silently upgrade the authored document"
    );
    let strict = format!(
        r#"<s:settings xmlns:s="{}"><s:compat><s:compatSetting s:name="compatibilityMode" s:uri="http://schemas.microsoft.com/office/word" s:val="12"/></s:compat></s:settings>"#,
        super::STRICT_WORD
    );
    let value = from_settings(Some(&strict)).expect("strict source");
    assert_eq!(value.mode, Some(12));
    assert!(
        !to_xml(&value)
            .expect("transitional output")
            .contains(super::STRICT_WORD),
        "the output package uses the transitional vocabulary"
    );
}

#[test]
fn invalid_and_duplicate_native_modes_fail_without_dropping_data() {
    for value in ["-1", "4294967296", "invalid"] {
        let xml = format!(
            r#"<w:settings xmlns:w="{WORD}"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="{value}"/></w:compat></w:settings>"#
        );
        assert!(
            from_settings(Some(&xml)).is_err(),
            "invalid native mode must be diagnosable: {value}"
        );
    }
    let xml = format!(r#"<w:settings xmlns:w="{WORD}"><w:compat/><w:compat/></w:settings>"#);
    assert!(
        from_settings(Some(&xml)).is_err(),
        "multiple owners cannot be silently merged"
    );
    let setting = r#"<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="14"/>"#;
    let xml = format!(
        r#"<w:settings xmlns:w="{WORD}"><w:compat>{setting}{setting}</w:compat></w:settings>"#
    );
    assert!(
        from_settings(Some(&xml)).is_err(),
        "duplicate modes cannot be silently chosen"
    );
}

#[test]
fn native_hanging_tab_settings_distinguish_implicit_on_off_and_absence() {
    for (attribute, expected) in [
        ("", true),
        (" x:val=\"1\"", true),
        (" x:val=\"true\"", true),
        (" x:val=\"on\"", true),
        (" x:val=\"0\"", false),
        (" x:val=\"false\"", false),
        (" x:val=\"off\"", false),
    ] {
        let xml = format!(
            r#"<x:settings xmlns:x="{WORD}" xmlns:e="urn:example"><x:compat><x:noTabHangInd{attribute} e:val="false"/><e:noTabHangInd e:val="invalid"/></x:compat></x:settings>"#
        );
        let value = from_settings(Some(&xml)).expect("valid namespaced native on/off value");
        assert_eq!(
            value.no_tab_hang_ind,
            Some(expected),
            "native value {attribute}"
        );
        let output = to_xml(&value).expect("native setting writes");
        let reparsed = from_settings(Some(&format!(
            r#"<w:settings xmlns:w="{WORD}">{output}</w:settings>"#
        )))
        .expect("written setting reopens");
        assert_eq!(reparsed.no_tab_hang_ind, Some(expected));
    }
    assert_eq!(
        from_settings(None)
            .expect("missing settings")
            .no_tab_hang_ind,
        None
    );
    let strict = format!(
        r#"<x:settings xmlns:x="{}"><x:compat><x:noTabHangInd x:val="0"/></x:compat></x:settings>"#,
        super::STRICT_WORD
    );
    assert_eq!(
        from_settings(Some(&strict))
            .expect("strict setting")
            .no_tab_hang_ind,
        Some(false)
    );
}

#[test]
fn hanging_tab_overlay_preserves_old_snapshots_foreign_children_and_other_settings() {
    let source = format!(
        r#"<x:settings xmlns:x="{WORD}" xmlns:e="urn:example"><x:compat><x:useFELayout/><x:noTabHangInd e:owner="retained"><e:child/></x:noTabHangInd><e:flag/><x:compatSetting x:name="compatibilityMode" x:uri="http://schemas.microsoft.com/office/word" x:val="14"/></x:compat></x:settings>"#
    );
    let mut value = from_settings(Some(&source)).expect("source settings");
    for enabled in [false, true] {
        value.no_tab_hang_ind = Some(enabled);
        let output =
            native::parse(&to_xml(&value).expect("typed overlay")).expect("complete fragment");
        let flag = output
            .children
            .iter()
            .find(|node| node.is(WORD, "noTabHangInd"))
            .expect("single native flag");
        assert_eq!(
            flag.attribute_ns(WORD, "val"),
            Some(if enabled { "1" } else { "0" })
        );
        assert_eq!(flag.attribute_ns("urn:example", "owner"), Some("retained"));
        assert!(
            flag.children
                .iter()
                .any(|node| node.is("urn:example", "child")),
            "foreign children survive the overlay"
        );
        assert!(
            output
                .children
                .iter()
                .any(|node| node.is(WORD, "useFELayout")),
            "unrelated legacy flags remain"
        );
        assert_eq!(super::mode(&output).expect("mode is still valid"), Some(14));
    }
    value.no_tab_hang_ind = None;
    let unchanged = native::parse(&to_xml(&value).expect("old snapshot keeps its native setting"))
        .expect("native fragment");
    assert_eq!(
        super::grid_flag(&unchanged, "noTabHangInd").expect("retained flag"),
        Some(true)
    );
    let mut inserted = from_settings(None).expect("new settings");
    inserted.mode = Some(14);
    inserted.no_tab_hang_ind = Some(false);
    let output = native::parse(&to_xml(&inserted).expect("typed off without retained XML"))
        .expect("fragment");
    assert_eq!(
        super::grid_flag(&output, "noTabHangInd").expect("new flag"),
        Some(false)
    );
    assert_eq!(
        output.children[0].name, "noTabHangInd",
        "native flags precede mode settings"
    );
}

#[test]
fn malformed_duplicate_and_non_boolean_hanging_tab_settings_are_rejected() {
    for flag in [
        r#"<w:noTabHangInd w:val="invalid"/>"#,
        r#"<w:noTabHangInd w:val=""/>"#,
        r#"<w:noTabHangInd/><w:noTabHangInd w:val="0"/>"#,
    ] {
        let xml =
            format!(r#"<w:settings xmlns:w="{WORD}"><w:compat>{flag}</w:compat></w:settings>"#);
        assert!(
            from_settings(Some(&xml)).is_err(),
            "invalid known native flag {flag} must not be guessed"
        );
    }
    for value in [
        serde_json::Value::Null,
        serde_json::json!(0),
        serde_json::json!("true"),
    ] {
        let invalid = serde_json::json!({"version":1,"noTabHangInd":value});
        assert!(
            serde_json::from_value::<super::DocumentCompatibility>(invalid).is_err(),
            "the typed DTO accepts boolean or omitted flags only"
        );
    }
}

#[test]
fn table_grid_adjustment_is_an_independent_namespaced_flag() {
    let settings = format!(
        r#"<w:settings xmlns:w="{WORD}" xmlns:f="urn:other"><w:compat>
        <w:noTabHangInd w:val="0"/><f:adjustLineHeightInTable/><w:adjustLineHeightInTable/>
        </w:compat></w:settings>"#
    );
    let mut source = from_settings(Some(&settings)).unwrap();
    assert_eq!(source.adjust_line_height_in_table, Some(true));
    source.adjust_line_height_in_table = Some(false);
    let emitted = to_xml(&source).unwrap();
    let new = format!(r#"<w:settings xmlns:w="{WORD}">{emitted}</w:settings>"#);
    let reopened = from_settings(Some(&new)).unwrap();
    assert_eq!(reopened.adjust_line_height_in_table, Some(false));
    assert_eq!(reopened.no_tab_hang_ind, Some(false));
    assert!(from_settings(Some(&settings.replace("f:adjust", "w:adjust"))).is_err());
}

#[test]
fn manual_break_spacing_can_be_overridden_without_losing_other_flags() {
    let xml = format!(
        r#"<w:settings xmlns:w="{WORD}"><w:compat><w:doNotExpandShiftReturn/><w:noTabHangInd/></w:compat></w:settings>"#
    );
    let mut value = from_settings(Some(&xml)).expect("implicit Word on value");
    assert_eq!(value.do_not_expand_shift_return, Some(true));
    value.do_not_expand_shift_return = Some(false);
    let output = to_xml(&value).expect("manual break spacing writes");
    let reopened = from_settings(Some(&format!(
        r#"<w:settings xmlns:w="{WORD}">{output}</w:settings>"#
    )))
    .expect("manual break spacing reopens");
    assert_eq!(reopened.do_not_expand_shift_return, Some(false));
    assert_eq!(reopened.no_tab_hang_ind, Some(true));
}
