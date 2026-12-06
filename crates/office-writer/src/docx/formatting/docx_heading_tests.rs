use serde_json::json;

use super::*;

fn flag(value: bool) -> Value {
    json!({ "metadata": { "headingCollapsed": value } })
}

#[test]
fn fresh_flags_have_word_val_and_local_ignorable_namespaces_even_for_nested_stories() {
    for value in [false, true] {
        let xml = properties(
            format!("<w:pPr xmlns:w=\"{WORD_NAMESPACE}\"><w:jc w:val=\"center\"/></w:pPr>"),
            &flag(value),
        )
        .unwrap();
        let root = source_xml::parse_xml(&xml, false).unwrap();
        let collapsed = root
            .children()
            .find(|node| node.namespace == HEADING_NAMESPACE && node.local == "collapsed")
            .unwrap();
        assert_eq!(
            collapsed.attribute("val"),
            Some(if value { "1" } else { "0" })
        );
        assert_eq!(root.child("jc").unwrap().attribute("val"), Some("center"));
        assert!(root.attributes.iter().any(|attribute| {
            attribute.namespace == MC_NAMESPACE
                && attribute.local == "Ignorable"
                && attribute
                    .value
                    .split_whitespace()
                    .any(|value| value == "w15")
        }));
    }
}

#[test]
fn toggling_source_preserves_unknown_attributes_foreign_same_local_names_and_other_properties() {
    let xml = format!(
        r#"<w:pPr xmlns:w="{WORD_NAMESPACE}" xmlns:h="{HEADING_NAMESPACE}" xmlns:f="http://schemas.microsoft.com/office/word/2013/foreign" xmlns:mc="{MC_NAMESPACE}" mc:Ignorable="f" f:paragraphHint="keep"><w:tabs><w:tab w:val="right" w:pos="720"/></w:tabs><f:collapsed f:val="foreign"/><h:collapsed f:val="extension" f:hint="keep" w:val="1"/><w:pPrChange><w:pPr><h:collapsed w:val="1"/></w:pPr></w:pPrChange></w:pPr>"#
    );
    let result = properties(xml.clone(), &flag(false)).unwrap();
    let root = source_xml::parse_xml(&result, false).unwrap();
    let collapsed = root
        .children()
        .find(|node| node.namespace == HEADING_NAMESPACE && node.local == "collapsed")
        .unwrap();
    assert_eq!(collapsed.attribute("val"), Some("0"));
    assert!(
        collapsed
            .attributes
            .iter()
            .any(|attribute| attribute.local == "val" && attribute.value == "extension")
    );
    assert!(result.contains("paragraphHint=\"keep\""));
    assert!(result.contains("hint=\"keep\""));
    assert!(result.contains("foreign"));
    assert!(result.contains("w:pos=\"720\""));
    assert!(result.contains("Ignorable=\"f w15\""));
    assert_eq!(properties(xml.clone(), &json!({})).unwrap(), xml);
}

#[test]
fn canonical_prefix_conflicts_do_not_rebind_source_extensions_or_lose_the_authored_flag() {
    let xml = format!(
        r#"<w:pPr xmlns:w="{WORD_NAMESPACE}" xmlns:w15="http://schemas.microsoft.com/office/word/2013/foreign" xmlns:mc="http://schemas.microsoft.com/office/word/2013/other"><w15:collapsed w15:val="foreign"/><mc:other/></w:pPr>"#
    );
    let result = properties(xml, &flag(true)).unwrap();
    assert!(result.contains("xmlns:w15_="));
    assert!(result.contains("xmlns:mc_="));
    assert!(result.contains("<w15_:collapsed w:val=\"1\"/>"));
    assert!(result.contains("<w15:collapsed w15:val=\"foreign\"/>"));
}

#[test]
fn invalid_or_duplicate_author_flags_fail_before_a_package_can_claim_success() {
    let xml = format!(
        r#"<w:pPr xmlns:w="{WORD_NAMESPACE}" xmlns:h="{HEADING_NAMESPACE}"><h:collapsed/><h:collapsed w:val="0"/></w:pPr>"#
    );
    assert!(
        properties(xml, &flag(false))
            .unwrap_err()
            .to_string()
            .contains("DUPLICATE")
    );
    assert!(
        properties(
            format!("<w:pPr xmlns:w=\"{WORD_NAMESPACE}\"/>"),
            &json!({ "metadata": { "headingCollapsed": "false" } })
        )
        .is_err()
    );
}
