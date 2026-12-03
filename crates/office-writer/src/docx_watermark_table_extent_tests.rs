//! Word reserves the carrier and outer borders beyond an empty fixed row.
use super::{Plan, project, trim_empty_continuation_extent};
use office_io_common::conditional_format_xml::{self as native, Element};
use office_io_common::document_watermark::WORD_NS;
use std::collections::{BTreeMap, BTreeSet};

fn fixture(body: &str, table_borders: &str, cell_borders: &str) -> Element {
    native::parse(&format!(r#"<w:tbl xmlns:w="{WORD_NS}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">
      <w:tblPr><w:tblBorders>{table_borders}</w:tblBorders></w:tblPr>
      <w:tr><w:trPr><w:trHeight w:val="2400" w:hRule="exact"/></w:trPr>
      <w:tc><w:tcPr><w:tcBorders>{cell_borders}</w:tcBorders></w:tcPr><w:p>{body}</w:p></w:tc></w:tr></w:tbl>"#))
      .expect("bounded native table fixture")
}
fn height(table: &Element) -> String {
    table.descendants("trHeight")[0]
        .attribute_ns(WORD_NS, "val")
        .expect("native row extent")
        .into()
}

#[test]
fn blank_continuation_accounts_for_half_borders_and_cell_nil_overrides() {
    for (table_borders, cell_borders, expected) in [
        ("", "", "2399"),
        (
            r#"<w:top w:val="single" w:sz="6"/><w:bottom w:val="single" w:sz="6"/>"#,
            "",
            "2384",
        ),
        (
            r#"<w:top w:val="single" w:sz="6"/><w:bottom w:val="single" w:sz="6"/>"#,
            r#"<w:top w:val="nil"/><w:bottom w:val="none"/>"#,
            "2399",
        ),
    ] {
        let mut table = fixture("", table_borders, cell_borders);
        trim_empty_continuation_extent(&mut table)
            .expect("apply measured empty continuation compensation");
        assert_eq!(height(&table), expected);
        assert_eq!(
            table.descendants("trHeight")[0].attribute_ns(WORD_NS, "hRule"),
            Some("exact")
        );
    }
}

#[test]
fn minimum_height_continuation_keeps_auto_growth_and_accounts_for_complete_borders() {
    for (table_borders, cell_borders, expected) in [
        ("", "", "2399"),
        (
            r#"<w:top w:val="single" w:sz="6"/><w:bottom w:val="single" w:sz="6"/>"#,
            "",
            "2369",
        ),
        (
            r#"<w:top w:val="single" w:sz="6"/><w:bottom w:val="single" w:sz="6"/>"#,
            r#"<w:top w:val="nil"/><w:bottom w:val="none"/>"#,
            "2399",
        ),
    ] {
        let mut table = fixture("", table_borders, cell_borders);
        let mut row_height = table.descendants("trHeight")[0].clone();
        row_height.set_attr_ns(WORD_NS, "w:hRule", "atLeast");
        let properties = &mut table.children[1].children[0];
        properties.replace_children(|node| node.is(WORD_NS, "trHeight"), vec![row_height]);
        trim_empty_continuation_extent(&mut table)
            .expect("compensate native minimum continuation without clipping its content");
        assert_eq!(height(&table), expected);
        assert_eq!(
            table.descendants("trHeight")[0].attribute_ns(WORD_NS, "hRule"),
            Some("atLeast"),
            "a minimum-height author row must remain able to grow in native Word"
        );
    }
}

#[test]
fn authored_text_images_fields_and_unsplit_tables_keep_their_native_extent() {
    for body in [
        r#"<w:r><w:t>Author</w:t></w:r>"#,
        r#"<w:r><w:drawing><wp:inline><wp:docPr id="1" name="Author"/></wp:inline></w:drawing></w:r>"#,
        r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#,
    ] {
        let mut table = fixture(body, "", "");
        let original = table.fingerprint();
        trim_empty_continuation_extent(&mut table).expect("inspect original author row");
        assert_eq!(
            table.fingerprint(),
            original,
            "author content is not an empty continuation"
        );
    }
    let table = fixture("", "", "");
    let original = table.fingerprint();
    let output = project(
        &mut Plan::default(),
        &table,
        Vec::new(),
        &BTreeMap::new(),
        false,
        &BTreeSet::new(),
        &mut BTreeSet::new(),
    )
    .expect("project without physical boundaries");
    assert_eq!(output.len(), 1);
    assert_eq!(
        output[0].fingerprint(),
        original,
        "no physical continuation means no carrier extent to subtract"
    );
}
