//! ZIP contracts for table pages that have no new author text at their boundary.
//! Word Fields.Update, Repaginate and physical note pagination remain separate checks.

use std::collections::BTreeSet;

use office_io_common::chart_xml::{self, Node};
use office_io_common::document_content_controls as controls;
use office_io_common::document_table_source as tables;
use office_io_common::document_watermark as watermark;
use office_io_common::document_watermark_page_flow as flow;
use serde_json::{Value, json};

const DOCUMENT_PART: &str = "word/document.xml";

#[derive(Clone, Copy, Debug)]
enum TextOwner {
    FirstFragment,
    LastFragment,
}

#[derive(Clone, Copy, Debug)]
enum ControlOwner {
    Table,
    Cell,
    Row,
}

fn tall_table(height_rule: &str) -> Value {
    let mut input = super::one_table();
    let row = &mut input["blocks"][0]["metadata"]["table"]["rows"][0];
    row["height"] = json!(300);
    row["heightRule"] = json!(height_rule);
    row["allowSplit"] = json!(true);
    input
}

fn completed_cursor(consumed_height: f64, text_owner: TextOwner) -> Value {
    let mut cursor = super::cursor("table", 0, "row", consumed_height, Vec::new(), false);
    if matches!(text_owner, TextOwner::FirstFragment) {
        cursor["complete"] = json!(["left-p", "right-p"]);
    }
    cursor
}

fn table_anchor(page: u32, owner: &str, cursor: Value) -> Value {
    let mut anchor = super::anchor("table", 0, page, owner);
    anchor["blockKind"] = json!("table");
    anchor["tableContinuation"] = cursor;
    anchor
}

fn conditional_anchor(page: u32, owner: &str, cursor: Value) -> Value {
    let mut anchor = table_anchor(page, owner, cursor);
    anchor["carrier"] = json!("headerPageField");
    anchor["headerStory"] = json!("header");
    anchor["pageNumber"] = json!(page + 1);
    anchor
}

fn use_conditional_pages(input: &mut Value, text_owner: TextOwner) {
    input["sectionHeaderFooters"]["first"]["differentFirstPage"] = json!(false);
    input["sectionHeaderFooters"]["first"]["differentOddEven"] = json!(false);
    super::set_anchors(
        input,
        vec![
            conditional_anchor(1, "document", completed_cursor(100.0, text_owner)),
            conditional_anchor(2, "document", completed_cursor(220.0, text_owner)),
        ],
    );
}

fn merged_header_table() -> Value {
    let mut header = super::cell("header", 0, "Header");
    header["rowSpan"] = json!(2);
    super::table(
        "table",
        vec![
            json!({"id":"head","cells":[header]}),
            json!({"id":"covered","cells":[]}),
            json!({"id":"body-row","height":300,"heightRule":"exact","allowSplit":true,
                "cells":[super::cell("body-cell",0,"A😀BCDEFG")]}),
        ],
        vec![180.0],
        1,
    )
}

fn merged_header_anchors(owner: &str) -> Vec<Value> {
    let mut anchors = Vec::new();
    for (page, height) in [(1, 100.0), (2, 220.0)] {
        let mut cursor = super::cursor("table", 2, "body-row", height, Vec::new(), true);
        cursor["complete"] = json!(["body-cell-p"]);
        anchors.push(conditional_anchor(page, owner, cursor));
    }
    anchors
}

fn native_root(bytes: &[u8], path: &str) -> Node {
    chart_xml::parse(&super::part(bytes, path)).expect("writer part must contain valid XML")
}

fn page_break_carriers(root: &Node) -> Vec<&Node> {
    let paragraphs = super::word_nodes(root, "p");
    paragraphs
        .into_iter()
        .filter(|paragraph| {
            let properties = paragraph.children.iter().find(|node| {
                node.namespace.as_deref() == Some(watermark::WORD_NS) && node.name == "pPr"
            });
            properties.is_some_and(|properties| {
                properties.children.iter().any(|node| {
                    node.namespace.as_deref() == Some(watermark::WORD_NS)
                        && node.name == "pageBreakBefore"
                        && node.attribute_ns(watermark::WORD_NS, "val") == Some("1")
                })
            })
        })
        .collect()
}

fn enabled_header_rows(table: &Node) -> usize {
    super::word_nodes(table, "tblHeader")
        .iter()
        .filter(|node| {
            !matches!(
                node.attribute_ns(watermark::WORD_NS, "val"),
                Some("0" | "false" | "off")
            )
        })
        .count()
}

fn merged_header_text(table: &Node) -> String {
    let rows = super::word_nodes(table, "tr");
    assert!(
        rows.len() >= 2,
        "the merged title must retain both physical source rows"
    );
    format!("{}{}", super::visible(rows[0]), super::visible(rows[1]))
}

fn reference_operand(instruction: &str) -> Option<&str> {
    let mut words = instruction.split_whitespace();
    if words.next() == Some("REF") {
        words.next()
    } else {
        None
    }
}

fn reference_names(root: &Node) -> BTreeSet<String> {
    let mut names = BTreeSet::new();
    for field in super::word_nodes(root, "fldSimple") {
        if let Some(name) = field
            .attribute_ns(watermark::WORD_NS, "instr")
            .and_then(reference_operand)
        {
            names.insert(name.to_owned());
        }
    }
    for instruction in super::word_nodes(root, "instrText") {
        if let Some(name) = reference_operand(&instruction.text) {
            names.insert(name.to_owned());
        }
    }
    names
}

fn bookmark_cache(root: &Node, name: &str) -> Option<String> {
    if root.namespace.as_deref() == Some(watermark::WORD_NS) && root.name == "sdtPr" {
        return None;
    }
    for (index, child) in root.children.iter().enumerate() {
        if child.namespace.as_deref() != Some(watermark::WORD_NS)
            || child.name != "bookmarkStart"
            || child.attribute_ns(watermark::WORD_NS, "name") != Some(name)
        {
            continue;
        }
        let id = child.attribute_ns(watermark::WORD_NS, "id")?;
        let end = root.children[index + 1..].iter().position(|node| {
            node.namespace.as_deref() == Some(watermark::WORD_NS)
                && node.name == "bookmarkEnd"
                && node.attribute_ns(watermark::WORD_NS, "id") == Some(id)
        })? + index
            + 1;
        let mut text = String::new();
        for value in &root.children[index + 1..end] {
            text.push_str(&super::visible(value));
        }
        return Some(text);
    }
    for child in &root.children {
        if let Some(cache) = bookmark_cache(child, name) {
            return Some(cache);
        }
    }
    None
}

fn assert_repeated_control_references(root: &Node, fragments: &[&Node], title: &str) {
    let mut source_names = BTreeSet::new();
    for fragment in &fragments[1..] {
        let names = reference_names(fragment);
        assert!(
            !names.is_empty(),
            "repeated control values must contain real REF fields"
        );
        let mut cached_title = String::new();
        for field in super::word_nodes(fragment, "fldSimple") {
            let Some(name) = field
                .attribute_ns(watermark::WORD_NS, "instr")
                .and_then(reference_operand)
            else {
                continue;
            };
            assert_eq!(
                field.attribute_ns(watermark::WORD_NS, "dirty"),
                Some("1"),
                "Word must update the repeated REF from its original control value"
            );
            let starts = super::word_nodes(root, "bookmarkStart");
            let starts = starts
                .iter()
                .filter(|node| node.attribute_ns(watermark::WORD_NS, "name") == Some(name))
                .collect::<Vec<_>>();
            assert_eq!(starts.len(), 1, "REF must name one actual author range");
            let id = starts[0]
                .attribute_ns(watermark::WORD_NS, "id")
                .expect("the referenced author range must retain its native bookmark identity");
            let ends = super::word_nodes(root, "bookmarkEnd");
            let end_count = ends
                .iter()
                .filter(|node| node.attribute_ns(watermark::WORD_NS, "id") == Some(id))
                .count();
            assert_eq!(
                end_count, 1,
                "the actual REF source range must have one matching end"
            );
            let source = bookmark_cache(fragments[0], name)
                .expect("REF source must be a paired value range in the first native header");
            let cache = super::visible(field);
            assert_eq!(
                cache, source,
                "REF must cache the complete original author runs"
            );
            cached_title.push_str(&cache);
        }
        assert_eq!(
            cached_title, title,
            "all repeated REF caches must reproduce the full title"
        );
        if source_names.is_empty() {
            source_names = names;
        } else {
            assert_eq!(
                names, source_names,
                "later pages must reference the same source values"
            );
        }
    }
    for name in source_names {
        let source = bookmark_cache(root, &name)
            .expect("the REF bookmark must close outside the SDT definition");
        assert!(
            !source.is_empty(),
            "the source value bookmark must contain real author text"
        );
    }
}

fn assert_row_heights(fragments: &[&Node], expected: &[u32], height_rule: &str) {
    assert_eq!(
        fragments.len(),
        expected.len(),
        "each cursor must create one new table page"
    );
    let mut actual = Vec::new();
    for fragment in fragments {
        let row = super::word_nodes(fragment, "tr")
            .last()
            .copied()
            .expect("each physical table fragment must retain its current row");
        let height = super::word_nodes(row, "trHeight")
            .first()
            .copied()
            .expect("a measured current-row fragment needs its own native height");
        let twips = height
            .attribute_ns(watermark::WORD_NS, "val")
            .expect("native row height needs a value")
            .parse::<u32>()
            .expect("native row height must be integral twips");
        actual.push(twips);
        assert_eq!(
            height.attribute_ns(watermark::WORD_NS, "hRule"),
            Some(height_rule),
            "physical fragments must retain the source row's height rule"
        );
    }
    assert_eq!(
        actual.as_slice(),
        expected,
        "cumulative consumed heights must be subtracted once"
    );
}

fn conditional_source_names(bytes: &[u8]) -> BTreeSet<String> {
    let source = super::source(bytes);
    let mut names = BTreeSet::new();
    for inverse in &source.page_flows {
        if !inverse.part_name.starts_with("word/header") {
            continue;
        }
        let header = native_root(bytes, &inverse.part_name);
        let instructions = super::word_nodes(&header, "instrText");
        let mut has_page = false;
        let mut has_picture = false;
        for instruction in instructions {
            let mut words = instruction.text.split_whitespace();
            while let Some(word) = words.next() {
                match word {
                    "PAGE" => has_page = true,
                    "INCLUDEPICTURE" => has_picture = true,
                    "PAGEREF" => {
                        names.insert(
                            words
                                .next()
                                .expect("PAGEREF must name its actual source bookmark")
                                .to_owned(),
                        );
                    }
                    _ => {}
                }
            }
        }
        assert!(
            has_page && has_picture,
            "conditional art must use PAGE and INCLUDEPICTURE"
        );
        assert!(
            super::word_nodes(&header, "fldChar")
                .iter()
                .any(|node| { node.attribute_ns(watermark::WORD_NS, "fldLock") == Some("1") }),
            "the complete embedded INCLUDEPICTURE result must remain locked"
        );
    }
    assert!(
        !names.is_empty(),
        "conditional pages must have native PAGEREF operands"
    );
    names
}

fn assert_bookmark_carriers(root: &Node, names: &BTreeSet<String>) {
    let carriers = page_break_carriers(root);
    assert_eq!(
        carriers.len(),
        names.len(),
        "each physical page needs a source carrier"
    );
    let mut placed = BTreeSet::new();
    for carrier in carriers {
        let starts = super::word_nodes(carrier, "bookmarkStart");
        assert_eq!(
            starts.len(),
            1,
            "each carrier must own one source boundary bookmark"
        );
        let name = starts[0]
            .attribute_ns(watermark::WORD_NS, "name")
            .expect("source bookmark needs a native name");
        assert!(
            names.contains(name),
            "the header must reference this real page carrier"
        );
        assert!(
            placed.insert(name.to_owned()),
            "a source page bookmark must be placed once"
        );
        let id = starts[0]
            .attribute_ns(watermark::WORD_NS, "id")
            .expect("source bookmark needs a native identity");
        let ends = super::word_nodes(carrier, "bookmarkEnd");
        assert_eq!(
            ends.len(),
            1,
            "a point bookmark must close inside its carrier"
        );
        assert_eq!(ends[0].attribute_ns(watermark::WORD_NS, "id"), Some(id));
        assert!(
            super::visible(carrier).is_empty(),
            "source carriers must not invent author text"
        );
    }
    assert_eq!(
        &placed, names,
        "every header PAGEREF must resolve to a physical page carrier"
    );
    for table in super::word_nodes(root, "tbl") {
        assert!(
            super::word_nodes(table, "bookmarkStart")
                .iter()
                .all(|node| {
                    node.attribute_ns(watermark::WORD_NS, "name")
                        .is_none_or(|name| !names.contains(name))
                }),
            "table offset zero must not place PAGEREF in the source table's first paragraph"
        );
    }
}

fn assert_single_control(current: &Node, original: &Node) {
    let current_controls = super::word_nodes(current, "sdt");
    let original_controls = super::word_nodes(original, "sdt");
    assert_eq!(
        current_controls.len(),
        1,
        "empty fragments must not clone native SDT owners"
    );
    assert_eq!(
        original_controls.len(),
        1,
        "the fixture must contain one native SDT owner"
    );
    let current_ids = super::word_nodes(current_controls[0], "id");
    let original_ids = super::word_nodes(original_controls[0], "id");
    assert_eq!(
        current_ids.len(),
        1,
        "the native SDT must retain its single identity"
    );
    assert_eq!(original_ids.len(), 1);
    assert_eq!(
        current_ids[0].attribute_ns(watermark::WORD_NS, "val"),
        original_ids[0].attribute_ns(watermark::WORD_NS, "val"),
        "the surviving SDT must keep the original native identity"
    );
    assert_eq!(
        super::visible(current_controls[0]),
        super::visible(original_controls[0])
    );
}

#[test]
fn textless_table_cursors_split_two_cumulative_row_heights_and_restore_complete_source() {
    for height_rule in ["exact", "atLeast"] {
        let mut input = tall_table(height_rule);
        super::set_anchors(
            &mut input,
            vec![
                table_anchor(
                    1,
                    "document",
                    completed_cursor(100.0, TextOwner::FirstFragment),
                ),
                table_anchor(
                    2,
                    "document",
                    completed_cursor(220.0, TextOwner::FirstFragment),
                ),
            ],
        );
        let bytes = super::export(&input);
        super::full_inverse(&bytes);
        let root = native_root(&bytes, DOCUMENT_PART);
        let fragments = super::word_nodes(&root, "tbl");
        let expected = if height_rule == "atLeast" { &[1500, 1769, 1169] } else { &[1500, 1784, 1184] };
        assert_row_heights(&fragments, expected, height_rule);
        assert_eq!(super::visible(fragments[0]), "A😀BCDEFGA😀BCDEFG");
        assert!(
            fragments[1..]
                .iter()
                .all(|table| super::visible(table).is_empty()),
            "completed source text must stay in its first fragment"
        );
        let carriers = page_break_carriers(&root);
        assert_eq!(
            carriers.len(),
            2,
            "two textless pages need two real page breaks"
        );
        for carrier in carriers {
            assert_eq!(super::word_nodes(carrier, "drawing").len(), 1);
        }
        assert!(
            super::word_nodes(&root, "lastRenderedPageBreak").is_empty(),
            "textless table pages must use physical carriers rather than source text hints"
        );
        let source = super::source(&bytes);
        let inverse = source
            .page_flows
            .iter()
            .find(|inverse| inverse.part_name == DOCUMENT_PART)
            .unwrap();
        assert_eq!(
            inverse.derived_drawing_ids.len(),
            2,
            "both textless carrier drawings leave with the complete inverse"
        );
        let original = chart_xml::parse(
            &flow::restore(&super::part(&bytes, DOCUMENT_PART), inverse)
                .unwrap()
                .unwrap(),
        )
        .unwrap();
        assert!(super::word_nodes(&original, "drawing").is_empty());
        for projection in &source.projections {
            let native = native_root(&bytes, &projection.part_name);
            let matching = super::word_nodes(&native, "drawing")
                .into_iter()
                .filter(|node| {
                    watermark::drawing_identity(node)
                        == Some((
                            projection.drawing_id.as_str(),
                            projection.relationship_id.as_str(),
                        ))
                })
                .collect::<Vec<_>>();
            assert_eq!(matching.len(), 1);
            assert_eq!(
                watermark::native_signature(matching[0]),
                projection.native_signature,
                "{} native drawing proof",
                projection.drawing_id
            );
        }
        for (path, expected) in &source.physical_layout_sources {
            let current = super::part(&bytes, path);
            let original = source
                .page_flows
                .iter()
                .find(|flow| &flow.part_name == path)
                .map(|inverse| flow::restore(&current, inverse).unwrap().unwrap())
                .unwrap_or(current);
            assert_eq!(
                watermark::layout_source_signature(
                    &chart_xml::parse(&original).unwrap(),
                    &source.projections
                ),
                *expected,
                "{path} original physical layout proof"
            );
        }
        super::compare_parts(
            &super::sanitized(&bytes),
            &super::baseline(&input),
            &[DOCUMENT_PART, "word/styles.xml", tables::TABLE_SOURCE_PART],
        );
    }
}

#[test]
fn conditional_textless_bookmarks_are_on_page_break_carriers_and_inverse_restores_headers() {
    let mut input = tall_table("exact");
    use_conditional_pages(&mut input, TextOwner::FirstFragment);
    let bytes = super::export(&input);
    super::full_inverse(&bytes);
    let root = native_root(&bytes, DOCUMENT_PART);
    let names = conditional_source_names(&bytes);
    assert_eq!(
        names.len(),
        2,
        "each continuation must have an independent PAGEREF source"
    );
    assert_bookmark_carriers(&root, &names);
    assert_row_heights(
        &super::word_nodes(&root, "tbl"),
        &[1500, 1784, 1184],
        "exact",
    );
    assert!(
        super::word_nodes(&root, "drawing").is_empty(),
        "conditional drawings must remain in their native header story"
    );
    super::compare_parts(
        &super::sanitized(&bytes),
        &super::baseline(&input),
        &[
            DOCUMENT_PART,
            "word/header1.xml",
            "word/styles.xml",
            tables::TABLE_SOURCE_PART,
        ],
    );
}

#[test]
fn empty_conditional_header_has_a_minimum_line_and_restores_the_full_author_style() {
    let mut input = tall_table("exact");
    use_conditional_pages(&mut input, TextOwner::FirstFragment);
    input["sectionHeaderFooters"]["first"]["header"] = json!("");
    let bytes = super::export(&input);
    super::full_inverse(&bytes);
    let header = native_root(&bytes, "word/header1.xml");
    let spacing = super::word_nodes(&header, "spacing");
    assert_eq!(
        spacing[0].attribute_ns(watermark::WORD_NS, "line"),
        Some("1")
    );
    assert_eq!(
        spacing[0].attribute_ns(watermark::WORD_NS, "lineRule"),
        Some("exact")
    );
    assert!(super::word_nodes(&header, "fldChar").len() > 10);
    super::compare_parts(
        &super::sanitized(&bytes),
        &super::baseline(&input),
        &["word/header1.xml"],
    );
}

#[test]
fn bound_table_cell_and_row_sdts_keep_one_native_owner_on_either_side_of_blank_fragments() {
    for owner in [ControlOwner::Table, ControlOwner::Cell, ControlOwner::Row] {
        for text_owner in [TextOwner::FirstFragment, TextOwner::LastFragment] {
            let mut input = tall_table("exact");
            match owner {
                ControlOwner::Table => {
                    super::bound(&mut input, "block", "richText", "left-p", 0);
                    input["contentControls"][0]["blockRange"] = json!({"blockIds":["table"]});
                }
                ControlOwner::Cell => {
                    super::bound(&mut input, "block", "richText", "left-p", 9);
                    input["contentControls"][0]["blockRange"] = json!({"blockIds":["left-p"]});
                    input["contentControls"][0]["metadata"] =
                        json!({"nativeTableCellControl":true});
                }
                ControlOwner::Row => {
                    super::bound(&mut input, "row", "richText", "left-p", 0);
                    input["contentControls"][0]["tableRowRange"] =
                        json!({"tableId":"table","rowIds":["row"]});
                }
            }
            use_conditional_pages(&mut input, text_owner);
            let baseline = super::baseline(&input);
            let bytes = super::export(&input);
            super::full_inverse(&bytes);
            let root = native_root(&bytes, DOCUMENT_PART);
            assert_single_control(&root, &native_root(&baseline, DOCUMENT_PART));
            assert_row_heights(
                &super::word_nodes(&root, "tbl"),
                match text_owner {
                    TextOwner::FirstFragment => &[1500, 1784, 1184],
                    TextOwner::LastFragment => &[1500, 1784, 1200],
                },
                "exact",
            );
            assert_eq!(
                super::word_nodes(&root, "tc").len(),
                6,
                "{owner:?}/{text_owner:?}"
            );
            let bindings = super::word_nodes(&root, "dataBinding");
            assert_eq!(bindings.len(), 1, "one bound SDT must keep one binding");
            assert_eq!(
                bindings[0].attribute_ns(watermark::WORD_NS, "xpath"),
                Some("/root/value")
            );
            assert!(
                super::word_nodes(&root, "lock").iter().any(|node| {
                    node.attribute_ns(watermark::WORD_NS, "val") == Some("sdtContentLocked")
                }),
                "blank continuations must not weaken the original control lock"
            );
            assert_bookmark_carriers(&root, &conditional_source_names(&bytes));
            super::compare_parts(
                &super::sanitized(&bytes),
                &baseline,
                &[
                    DOCUMENT_PART,
                    controls::CONTROL_SOURCE_PART,
                    tables::TABLE_SOURCE_PART,
                ],
            );
        }
    }
}

#[test]
fn textless_atomic_and_repeating_controls_stay_single_while_the_table_physically_splits() {
    for kind in [
        "date",
        "dropDownList",
        "checkbox",
        "repeatingSection",
        "repeatingSectionItem",
    ] {
        let mut input = tall_table("exact");
        input["contentControls"] = json!([{
            "id":"atomic", "type":kind, "placement":"inline", "blockId":"left-p",
            "startOffset":0, "endOffset":9, "lock":"sdtContentLocked"
        }]);
        use_conditional_pages(&mut input, TextOwner::FirstFragment);
        let baseline = super::baseline(&input);
        let bytes = super::export(&input);
        super::full_inverse(&bytes);
        let root = native_root(&bytes, DOCUMENT_PART);
        assert_single_control(&root, &native_root(&baseline, DOCUMENT_PART));
        assert_row_heights(
            &super::word_nodes(&root, "tbl"),
            &[1500, 1784, 1184],
            "exact",
        );
        assert_bookmark_carriers(&root, &conditional_source_names(&bytes));
        super::compare_parts(
            &super::sanitized(&bytes),
            &baseline,
            &[
                DOCUMENT_PART,
                controls::CONTROL_SOURCE_PART,
                tables::TABLE_SOURCE_PART,
            ],
        );
    }
}

#[test]
fn repeated_merged_headers_keep_one_bound_atomic_or_repeating_native_control_and_full_inverse() {
    for kind in [
        "bound",
        "date",
        "checkbox",
        "repeatingSection",
        "repeatingSectionItem",
    ] {
        let mut input = super::pages();
        input["blocks"] = json!([merged_header_table()]);
        if kind == "bound" {
            super::bound(&mut input, "inline", "richText", "header-p", 6);
            input["customXmlParts"][0]["xml"] = json!("<root><value>Header</value></root>");
        } else {
            input["contentControls"] = json!([{
                "id":"header-control", "type":kind, "placement":"inline", "blockId":"header-p",
                "startOffset":0, "endOffset":6, "lock":"sdtContentLocked"
            }]);
        }
        super::set_anchors(&mut input, merged_header_anchors("document"));
        let baseline = super::baseline(&input);
        let bytes = super::export(&input);
        super::full_inverse(&bytes);
        let root = native_root(&bytes, DOCUMENT_PART);
        let original = native_root(&baseline, DOCUMENT_PART);
        assert_single_control(&root, &original);
        let original_table = super::word_nodes(&original, "tbl")
            .first()
            .copied()
            .expect("the repeated-title fixture must contain its source table");
        let title = merged_header_text(original_table);
        assert_eq!(
            super::word_nodes(&root, "dataBinding").len(),
            usize::from(kind == "bound"),
            "repeated {kind} headers must not create another binding or control identity"
        );
        let fragments = super::word_nodes(&root, "tbl");
        assert_row_heights(&fragments, &[1500, 1784, 1184], "exact");
        for (index, fragment) in fragments.iter().enumerate() {
            assert_eq!(super::word_nodes(fragment, "tr").len(), 3);
            assert_eq!(super::word_nodes(fragment, "vMerge").len(), 2);
            assert_eq!(
                merged_header_text(fragment),
                title,
                "every repeated {kind} title must retain its complete native cache"
            );
            if index > 0 {
                assert_eq!(enabled_header_rows(fragment), 2);
                assert_eq!(super::visible(fragment), title);
                assert!(
                    super::word_nodes(fragment, "sdt").is_empty(),
                    "the repeated cache must not become another live {kind} control"
                );
            }
        }
        assert_repeated_control_references(&root, &fragments, &title);
        assert_bookmark_carriers(&root, &conditional_source_names(&bytes));
        let mut paths = vec![
            DOCUMENT_PART,
            "word/styles.xml",
            controls::CONTROL_SOURCE_PART,
            tables::TABLE_SOURCE_PART,
        ];
        if kind == "bound" {
            paths.push("customXml/item.xml");
        }
        super::compare_parts(&super::sanitized(&bytes), &baseline, &paths);
    }
}

#[test]
fn textless_note_tables_repeat_complete_merged_headers_without_cloning_notes_or_references() {
    for (collection, kind) in [("footnotes", "footnote"), ("endnotes", "endnote")] {
        let mut input = super::plain();
        input["blocks"][0]["runs"]
            .as_array_mut()
            .expect("body fixture must have runs")
            .push(json!({"id":"reference","text":"1","metadata":{
                "note":{"type":kind,"noteId":"note"}
            }}));
        let table = merged_header_table();
        input[collection] = json!({"note":{
            "id":"note","referenceBlockId":"body","referenceRunId":"reference",
            "content":{"blocks":[table]}
        }});
        input["noteSettings"] = json!({"footnote":{},"endnote":{}});
        super::set_anchors(&mut input, merged_header_anchors(collection));
        let baseline = super::baseline(&input);
        let bytes = super::export(&input);
        super::full_inverse(&bytes);
        let path = format!("word/{collection}.xml");
        let root = native_root(&bytes, &path);
        let notes = super::word_nodes(&root, kind)
            .into_iter()
            .filter(|node| {
                !matches!(
                    node.attribute_ns(watermark::WORD_NS, "id"),
                    Some("-1" | "0")
                )
            })
            .collect::<Vec<_>>();
        assert_eq!(
            notes.len(),
            1,
            "a continued table must keep its original native note"
        );
        let fragments = super::word_nodes(notes[0], "tbl");
        assert_row_heights(&fragments, &[1500, 1784, 1184], "exact");
        for (index, fragment) in fragments.iter().enumerate() {
            assert_eq!(super::word_nodes(fragment, "tr").len(), 3);
            assert_eq!(super::word_nodes(fragment, "vMerge").len(), 2);
            assert_eq!(super::visible(fragment).matches("Header").count(), 1);
            if index > 0 {
                assert_eq!(enabled_header_rows(fragment), 2);
                assert_eq!(super::visible(fragment), "Header");
            }
        }
        assert_bookmark_carriers(notes[0], &conditional_source_names(&bytes));
        assert!(
            super::word_nodes(notes[0], "drawing").is_empty(),
            "note watermarks must stay in the conditional header story"
        );
        assert_eq!(
            super::word_nodes(
                &native_root(&bytes, DOCUMENT_PART),
                &format!("{kind}Reference")
            )
            .len(),
            1,
            "continuation pages must not manufacture another note reference"
        );
        super::compare_parts(
            &super::sanitized(&bytes),
            &baseline,
            &[
                DOCUMENT_PART,
                &path,
                "word/styles.xml",
                tables::TABLE_SOURCE_PART,
            ],
        );
    }
}

#[test]
fn textless_table_anchors_reject_foreign_cursor_addresses_and_unmeasured_boundaries() {
    let mut input = tall_table("exact");
    use_conditional_pages(&mut input, TextOwner::FirstFragment);
    for (key, value) in [
        ("blockId", json!("foreign-table")),
        ("offset", json!(1)),
        ("pageIndex", json!(0)),
        ("lineTop", Value::Null),
        ("owner", json!("header")),
    ] {
        let mut invalid = input.clone();
        invalid["officeDocumentWatermarkPageAnchors"]["anchors"][0][key] = value;
        assert!(
            office_writer::export_docx_bytes(&invalid.to_string()).is_err(),
            "invalid table anchor {key} must fail before any native package is returned"
        );
    }
    for (key, value) in [
        ("tableId", json!("foreign-table")),
        ("row", json!(9)),
        ("rowId", json!("foreign-row")),
        ("consumedHeight", json!(-1)),
        ("complete", json!(["foreign-paragraph"])),
        ("complete", json!(["left-p", "left-p"])),
        ("paragraphs", json!([{"blockId":"left-p","offset":2}])),
    ] {
        let mut invalid = input.clone();
        let invalid_cursor =
            &mut invalid["officeDocumentWatermarkPageAnchors"]["anchors"][0]["tableContinuation"];
        invalid_cursor[key] = value;
        if key == "paragraphs" {
            invalid_cursor["complete"] = json!([]);
        }
        assert!(
            office_writer::export_docx_bytes(&invalid.to_string()).is_err(),
            "invalid source cursor {key} must not become an unrelated or guessed page cut"
        );
    }
}

#[test]
fn changed_conditional_source_bookmarks_keep_native_art_and_reject_the_entire_inverse() {
    let mut input = tall_table("exact");
    use_conditional_pages(&mut input, TextOwner::FirstFragment);
    let bytes = super::export(&input);
    let names = conditional_source_names(&bytes);
    let name = names
        .first()
        .expect("conditional fixture must have a source bookmark");
    for path in [DOCUMENT_PART, "word/header1.xml"] {
        let original = super::part(&bytes, path);
        let changed = original.replace(name, "_OfficeWatermarkExternalEdit");
        assert_ne!(
            changed, original,
            "{path} must contain this actual source name"
        );
        super::stale_preserves_native(&bytes, path, changed);
    }
}

#[test]
fn unpainted_table_tail_keeps_all_real_height_cuts_and_one_watermark() {
    for rule in ["exact", "atLeast"] {
        let mut input = tall_table(rule);
        super::set_anchors(
            &mut input,
            vec![table_anchor(
                1,
                "document",
                completed_cursor(100.0, TextOwner::FirstFragment),
            )],
        );
        input["officeDocumentWatermarkPageAnchors"]["flowCuts"] = json!([{
            "blockId":"table","pageIndex":2,"owner":"document","blockKind":"table","lineTop":42.5,
            "tableContinuation":completed_cursor(220.0, TextOwner::FirstFragment)
        }]);
        let bytes = super::export(&input);
        let root = native_root(&bytes, DOCUMENT_PART);
        let heights = super::word_nodes(&root, "trHeight")
            .iter()
            .map(|node| {
                node.attribute_ns(watermark::WORD_NS, "val")
                    .unwrap()
                    .parse::<i32>()
                    .unwrap()
            })
            .collect::<Vec<_>>();
        assert_eq!(
            heights,
            if rule == "atLeast" { vec![1500, 1769, 1169] } else { vec![1500, 1784, 1184] },
            "the authored first fragment retains 1500 twips; empty atLeast continuations budget full borders, exact continuations half borders, plus one carrier twip"
        );
        assert_eq!(page_break_carriers(&root).len(), 2);
        assert_eq!(
            super::source(&bytes).projections.len(),
            1,
            "the extra physical cut must not add artwork"
        );
        super::full_inverse(&bytes);
        super::compare_parts(
            &super::sanitized(&bytes),
            &super::baseline(&input),
            &[DOCUMENT_PART],
        );
        for (key, value) in [
            ("blockId", json!("unrelated")),
            ("pageIndex", json!(0)),
            ("owner", json!("endnotes")),
        ] {
            let mut stale = input.clone();
            stale["officeDocumentWatermarkPageAnchors"]["flowCuts"][0][key] = value;
            assert!(
                office_writer::export_docx_bytes(&stale.to_string()).is_err(),
                "foreign flow cut {key} must fail"
            );
        }
    }
}
