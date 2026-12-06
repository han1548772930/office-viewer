//! Native ZIP drafts for authored blank pages, structural minimums and physical
//! separator-only pages. Actual Word pagination is an independent acceptance step.
use std::collections::BTreeSet;

use office_io_common::chart_xml;
use office_io_common::chart_xml::Node;
use office_io_common::document_watermark as watermark;
use serde_json::{Value, json};

fn input(blocks: Vec<Value>) -> Value {
    let mut input = super::pages();
    input["blocks"] = json!(blocks);
    input["sectionHeaderFooters"] = json!({"first":{"header":"Native Header","footer":"Footer",
        "differentFirstPage":false,"differentOddEven":false,"linkToPrevious":false}});
    input
}

fn boundary(id: &str, kind: &str) -> Value {
    let mut block = json!({"id":id,"type":kind,"runs":[],"style":{},"metadata":{}});
    if kind == "sectionBreak" {
        block["sectionBreak"] = json!({"type":"nextPage"});
    }
    block
}

fn conditional(block: &str, page: u32, owner: &str) -> Value {
    let mut anchor = super::anchor(block, 0, page, owner);
    anchor["carrier"] = json!("headerPageField");
    anchor["headerStory"] = json!("header");
    anchor["pageNumber"] = json!(page + 1);
    anchor
}

fn break_anchor(block: &str, kind: &str, side: &str, transition: &str, page: u32) -> Value {
    let mut anchor = conditional(block, page, "document");
    anchor["blockKind"] = json!("break");
    anchor["breakSource"] = json!({"kind":kind,"side":side,"transition":transition});
    anchor
}

fn native_root(bytes: &[u8], path: &str) -> Node {
    chart_xml::parse(&super::part(bytes, path)).expect("exported native part must be parseable")
}

fn page_breaks(root: &Node) -> usize {
    super::word_nodes(root, "br")
        .iter()
        .filter(|node| node.attribute_ns(watermark::WORD_NS, "type") == Some("page"))
        .count()
}

fn conditional_names(bytes: &[u8]) -> BTreeSet<String> {
    let mut names = BTreeSet::new();
    for inverse in super::source(bytes).page_flows {
        if !inverse.part_name.starts_with("word/header") {
            continue;
        }
        let root = native_root(bytes, &inverse.part_name);
        for instruction in super::word_nodes(&root, "instrText") {
            let mut words = instruction.text.split_whitespace();
            while let Some(word) = words.next() {
                if word == "PAGEREF" {
                    names.insert(
                        words
                            .next()
                            .expect("PAGEREF needs its source name")
                            .to_owned(),
                    );
                }
            }
        }
    }
    names
}

fn has_name(node: &Node, name: &str) -> bool {
    super::word_nodes(node, "bookmarkStart")
        .iter()
        .any(|node| node.attribute_ns(watermark::WORD_NS, "name") == Some(name))
}

#[test]
fn consecutive_breaks_have_real_before_and_after_carriers_without_extra_page_tokens() {
    let mut input = input(vec![
        boundary("first", "pageBreak"),
        boundary("last", "pageBreak"),
    ]);
    super::set_anchors(
        &mut input,
        vec![
            break_anchor("first", "pageBreak", "before", "page", 0),
            break_anchor("last", "pageBreak", "before", "page", 1),
            break_anchor("last", "pageBreak", "after", "page", 2),
        ],
    );
    let bytes = super::export(&input);
    super::full_inverse(&bytes);
    let root = native_root(&bytes, "word/document.xml");
    assert_eq!(
        page_breaks(&root),
        2,
        "each original explicit page token must remain once"
    );
    let paragraphs = super::word_nodes(&root, "p");
    assert_eq!(
        paragraphs.len(),
        5,
        "three carriers surround the two authored break paragraphs"
    );
    let names = conditional_names(&bytes);
    assert_eq!(
        names.len(),
        3,
        "every requested physical page needs its own source bookmark"
    );
    for name in names {
        let carrier = paragraphs
            .iter()
            .find(|node| has_name(node, &name))
            .expect("each header PAGEREF must resolve to an actual body paragraph");
        assert_eq!(
            page_breaks(carrier),
            0,
            "the carrier itself must not create a page token"
        );
        assert!(
            super::word_nodes(carrier, "t").is_empty(),
            "a carrier must not add author text"
        );
        let spacing = super::word_nodes(carrier, "spacing");
        assert_eq!(
            spacing[0].attribute_ns(watermark::WORD_NS, "line"),
            Some("1")
        );
        assert_eq!(
            spacing[0].attribute_ns(watermark::WORD_NS, "lineRule"),
            Some("exact")
        );
    }
    let clean = super::sanitized(&bytes);
    super::compare_parts(
        &clean,
        &super::baseline(&input),
        &["word/document.xml", "word/styles.xml"],
    );
}

#[test]
fn reused_page_and_section_boundaries_normalize_once_and_restore_the_original_source() {
    for preceding in [true, false] {
        let mut pair = vec![
            boundary("section", "sectionBreak"),
            boundary("page", "pageBreak"),
        ];
        if !preceding {
            pair.reverse();
        }
        let mut blocks = vec![super::paragraph("before", "Before")];
        blocks.extend(pair);
        blocks.push(super::paragraph("after", "After"));
        let mut input = input(blocks);
        let adjustment = if preceding {
            json!({"blockId":"page","owner":"document","precedingSectionId":"section"})
        } else {
            json!({"blockId":"page","owner":"document","followingSectionId":"section"})
        };
        input["officeDocumentWatermarkPageAnchors"] = json!({"anchors":[],
            "unprojectedPages":[],"breakAdjustments":[adjustment]});
        let bytes = super::export(&input);
        super::full_inverse(&bytes);
        let root = native_root(&bytes, "word/document.xml");
        assert_eq!(
            page_breaks(&root),
            0,
            "only the genuinely reused page token is removed"
        );
        assert_eq!(
            super::word_nodes(&root, "sectPr").len(),
            2,
            "section properties remain native"
        );
        assert_eq!(super::visible(&root), "BeforeAfter");
        let clean = super::sanitized(&bytes);
        super::compare_parts(&clean, &super::baseline(&input), &["word/document.xml"]);
        assert_eq!(page_breaks(&native_root(&clean, "word/document.xml")), 1);
    }
}

#[test]
fn same_page_column_sources_preserve_the_native_column_break() {
    let mut input = input(vec![
        boundary("column", "columnBreak"),
        super::paragraph("tail", "Tail"),
    ]);
    input["sectionSetup"] = json!({"columnCount":2,"columnGap":16});
    super::set_anchors(
        &mut input,
        vec![break_anchor("column", "columnBreak", "before", "column", 0)],
    );
    let bytes = super::export(&input);
    let root = native_root(&bytes, "word/document.xml");
    assert_eq!(page_breaks(&root), 0);
    assert_eq!(
        super::word_nodes(&root, "br")
            .iter()
            .filter(|node| node.attribute_ns(watermark::WORD_NS, "type") == Some("column"))
            .count(),
        1
    );
    super::full_inverse(&bytes);
    super::compare_parts(
        &super::sanitized(&bytes),
        &super::baseline(&input),
        &["word/document.xml"],
    );
}

fn decorated(kind: &str) -> Value {
    let mut block =
        json!({"id":"structure","type":kind,"runs":[],"children":[],"style":{},"metadata":{}});
    if kind == "code" {
        block["code"] = json!({"language":"plain","showLineNumbers":false,"tabSize":4,"wrap":true});
    } else if kind == "callout" {
        block["callout"] = json!({"icon":"x","showIcon":false,"backgroundColor":"#eef6ff",
            "borderColor":"#a8c7e8","borderWidth":1,"borderOpacity":1,"borderStyle":"solid",
            "borderRadius":6,"paddingTop":12,"paddingBottom":12,"paddingLeft":12,"paddingRight":12,
            "iconSize":18,"iconGap":10});
    }
    block
}

fn columns(height: f64, stacked: bool, empty: bool) -> Value {
    let blocks = |id: &str| {
        if empty {
            Vec::new()
        } else {
            vec![super::paragraph(&format!("{id}-p"), id)]
        }
    };
    let column = |id: &str| {
        json!({"id":id,"widthRatio":1,"minWidth":if stacked{300}else{0},
            "blocks":blocks(id)})
    };
    json!({"id":"structure","type":"columns","runs":[],"metadata":{},"style":{},
        "columns":{"version":1,"minHeight":height,"horizontalPadding":8,"gap":16,"layout":"fixed",
            "responsive":if stacked{"stack"}else{"shrink"},
            "columns":[column("left"),column("right")]}})
}

fn structure_anchor(
    kind: &str,
    row: u32,
    column: Option<&str>,
    height: f64,
    consumed: f64,
    page: u32,
) -> Value {
    let mut anchor = conditional("structure", page, "document");
    let mut source = json!({"kind":kind,"row":row,"rowHeight":height,
        "consumedHeight":consumed,"contentComplete":true});
    if let Some(column) = column {
        source["columnId"] = json!(column);
    }
    anchor["blockKind"] = json!("structure");
    anchor["structureSource"] = source;
    anchor
}

#[test]
fn all_empty_structures_resolve_rust_owned_native_input_paragraphs() {
    for kind in ["quote", "callout", "code", "columns"] {
        let block = if kind == "columns" {
            columns(72.0, false, true)
        } else {
            decorated(kind)
        };
        let mut input = input(vec![block]);
        super::set_anchors(
            &mut input,
            vec![structure_anchor(kind, 0, None, 72.0, 0.0, 0)],
        );
        let bytes = super::export(&input);
        let root = native_root(&bytes, "word/document.xml");
        assert_eq!(
            super::word_nodes(&root, "sdt").len(),
            1,
            "the native container keeps one owner: {kind}"
        );
        for name in conditional_names(&bytes) {
            assert!(
                has_name(super::word_nodes(&root, "sdt")[0], &name),
                "the bookmark belongs to the actual generated input paragraph"
            );
        }
        assert!(
            super::visible(&root).is_empty(),
            "empty structures must not manufacture author text"
        );
        super::full_inverse(&bytes);
        super::compare_parts(
            &super::sanitized(&bytes),
            &super::baseline(&input),
            &["word/document.xml", "word/styles.xml"],
        );
    }
}

#[test]
fn horizontal_minimum_rows_split_into_complete_physical_sources_without_duplicate_text() {
    let mut input = input(vec![columns(600.0, false, false)]);
    super::set_anchors(
        &mut input,
        vec![
            structure_anchor("columns", 0, None, 600.0, 200.0, 1),
            structure_anchor("columns", 0, None, 600.0, 400.0, 2),
        ],
    );
    let bytes = super::export(&input);
    let root = native_root(&bytes, "word/document.xml");
    assert_eq!(super::word_nodes(&root, "tbl").len(), 3);
    assert_eq!(
        super::word_nodes(&root, "sdt").len(),
        1,
        "the structural control must remain single"
    );
    assert_eq!(
        super::visible(&root),
        "leftright",
        "completed author content remains only in the first source fragment"
    );
    let heights = super::word_nodes(&root, "trHeight")
        .iter()
        .map(|node| {
            node.attribute_ns(watermark::WORD_NS, "val")
                .expect("physical row height")
                .to_owned()
        })
        .collect::<Vec<_>>();
    assert_eq!(
        heights,
        ["3000", "2999", "2999"],
        "borderless empty continuations include their one-twip carriers"
    );
    let names = conditional_names(&bytes);
    assert_eq!(names.len(), 2);
    for name in names {
        assert!(
            super::word_nodes(&root, "p")
                .iter()
                .any(|paragraph| has_name(paragraph, &name)
                    && super::word_nodes(paragraph, "pageBreakBefore")
                        .iter()
                        .any(|node| node.attribute_ns(watermark::WORD_NS, "val") == Some("1"))),
            "a continuation bookmark must be on its real page carrier"
        );
    }
    super::full_inverse(&bytes);
    super::compare_parts(
        &super::sanitized(&bytes),
        &super::baseline(&input),
        &["word/document.xml", "word/styles.xml"],
    );
}

#[test]
fn stacked_column_sources_resolve_each_author_row_and_preserve_total_minimum_height() {
    let mut input = input(vec![columns(600.0, true, false)]);
    super::set_anchors(
        &mut input,
        vec![
            structure_anchor("columns", 0, Some("left"), 616.0, 200.0, 1),
            structure_anchor("columns", 1, Some("right"), 600.0, 0.0, 2),
            structure_anchor("columns", 1, Some("right"), 600.0, 200.0, 3),
        ],
    );
    let bytes = super::export(&input);
    let root = native_root(&bytes, "word/document.xml");
    assert_eq!(super::visible(&root), "leftright");
    assert_eq!(super::word_nodes(&root, "sdt").len(), 1);
    let total = super::word_nodes(&root, "trHeight")
        .iter()
        .map(|node| {
            node.attribute_ns(watermark::WORD_NS, "val")
                .expect("physical row height")
                .parse::<u32>()
                .expect("integral twips")
        })
        .sum::<u32>();
    assert_eq!(
        total + 2,
        18_240,
        "two 600px rows retain the first row's 16px gap and both one-twip empty continuation carriers exactly once"
    );
    super::full_inverse(&bytes);
    super::compare_parts(
        &super::sanitized(&bytes),
        &super::baseline(&input),
        &["word/document.xml"],
    );
}

fn note_input(kind: &str, collection: &str, decoration: &str) -> Value {
    let mut input = input(vec![super::paragraph("body", "Reference")]);
    input["blocks"][0]["runs"]
        .as_array_mut()
        .expect("body runs")
        .push(json!({"id":"reference",
        "text":"1","metadata":{"note":{"type":kind,"noteId":"note"}}}));
    input[collection] = json!({"note":{"id":"note","referenceBlockId":"body",
        "referenceRunId":"reference",
        "content":{"blocks":[super::paragraph("note-source","Unique normal note")]}}});
    input["noteSettings"] = json!({});
    input["noteSettings"][kind] = json!({});
    input["noteSettings"][kind][decoration] =
        json!({"blocks":[super::paragraph("decoration-source","Separator source")]});
    let mut anchor = conditional("note-source", 0, collection);
    anchor["noteDecorationSource"] = json!({"noteKind":kind,"noteId":"note","decoration":decoration,
        "sourcePageIndex":2,"sourcePageNumber":3,"physicalPageDelta":-2,"pageNumberDelta":-2});
    super::set_anchors(&mut input, vec![anchor]);
    input
}

#[test]
fn separator_only_pages_reference_a_unique_normal_note_with_nested_pageref_arithmetic() {
    for (kind, collection) in [("footnote", "footnotes"), ("endnote", "endnotes")] {
        for decoration in ["separator", "continuationNotice"] {
            let input = note_input(kind, collection, decoration);
            let bytes = super::export(&input);
            let path = format!("word/{collection}.xml");
            let root = native_root(&bytes, &path);
            let normal = super::word_nodes(&root, kind)
                .into_iter()
                .filter(|note| note.attribute_ns(watermark::WORD_NS, "type").is_none())
                .collect::<Vec<_>>();
            assert_eq!(normal.len(), 1, "the source is one real normal note");
            assert_eq!(super::visible(normal[0]), "Unique normal note");
            for name in conditional_names(&bytes) {
                assert!(
                    has_name(normal[0], &name),
                    "the source bookmark must not belong to a repeating special story"
                );
            }
            let source = super::source(&bytes);
            let header = source
                .page_flows
                .iter()
                .find(|flow| flow.part_name.starts_with("word/header"))
                .expect("a conditional page field needs a header inverse");
            let header_root = native_root(&bytes, &header.part_name);
            let instructions = super::word_nodes(&header_root, "instrText")
                .iter()
                .map(|node| node.text.as_str())
                .collect::<Vec<_>>()
                .join("");
            assert!(
                instructions.contains("PAGEREF")
                    && instructions.contains(" = ")
                    && instructions.contains(" - 2 "),
                "the target must follow its source PAGEREF and measured delta"
            );
            super::full_inverse(&bytes);
            super::compare_parts(
                &super::sanitized(&bytes),
                &super::baseline(&input),
                &["word/document.xml", &path],
            );
        }
    }
}

#[test]
fn final_unpainted_empty_page_has_one_disposable_carrier_and_keeps_author_breaks() {
    let mut input = input(vec![
        boundary("first", "pageBreak"),
        boundary("last", "pageBreak"),
    ]);
    super::set_anchors(
        &mut input,
        vec![break_anchor("last", "pageBreak", "before", "page", 1)],
    );
    input["officeDocumentWatermarkPageAnchors"]["breakAdjustments"] = json!([
        {"blockId":"last","owner":"document","retainTrailingPage":true}
    ]);
    let bytes = super::export(&input);
    let root = native_root(&bytes, "word/document.xml");
    assert_eq!(page_breaks(&root), 2);
    assert_eq!(
        super::word_nodes(&root, "p").len(),
        4,
        "two breaks, one painted source carrier and one final unpainted carrier"
    );
    assert_eq!(conditional_names(&bytes).len(), 1);
    super::full_inverse(&bytes);
    super::compare_parts(
        &super::sanitized(&bytes),
        &super::baseline(&input),
        &["word/document.xml"],
    );
}

#[test]
fn complete_structure_minimum_tail_uses_measured_cuts_without_extending_conditional_scope() {
    let mut input = input(vec![columns(400.0, false, false)]);
    super::set_anchors(
        &mut input,
        vec![structure_anchor("columns", 0, None, 400.0, 160.0, 1)],
    );
    input["officeDocumentWatermarkPageAnchors"]["flowCuts"] = json!([{
        "blockId":"structure","pageIndex":2,"owner":"document","blockKind":"structure","lineTop":20,
        "structureSource":{"kind":"columns","row":0,"rowHeight":400,"consumedHeight":320,"contentComplete":true}
    }]);
    let bytes = super::export(&input);
    let root = native_root(&bytes, "word/document.xml");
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
        vec![2400, 2399, 1199],
        "borderless empty rows include each preceding carrier's one-twip extent"
    );
    assert_eq!(
        super::visible(&root),
        "leftright",
        "author text remains once in the completed first fragment"
    );
    assert_eq!(conditional_names(&bytes).len(), 1);
    super::full_inverse(&bytes);
    super::compare_parts(
        &super::sanitized(&bytes),
        &super::baseline(&input),
        &["word/document.xml"],
    );
}

#[test]
fn normal_note_pageref_uses_its_validated_main_reference_page_and_retains_one_native_owner() {
    for (kind, collection) in [("footnote", "footnotes"), ("endnote", "endnotes")] {
        let mut input = note_input(kind, collection, "separator");
        let mut anchor = conditional("note-source", 1, collection);
        anchor["noteReferenceSource"] = json!({"noteKind":kind,"noteId":"note","referenceBlockId":"body","referenceRunId":"reference",
            "sourcePageIndex":0,"sourcePageNumber":1,"physicalPageDelta":1,"pageNumberDelta":1});
        super::set_anchors(&mut input, vec![anchor]);
        let bytes = super::export(&input);
        let source = super::source(&bytes);
        let header = source
            .page_flows
            .iter()
            .find(|flow| flow.part_name.starts_with("word/header"))
            .unwrap();
        let root = native_root(&bytes, &header.part_name);
        let instruction = super::word_nodes(&root, "instrText")
            .iter()
            .map(|node| node.text.as_str())
            .collect::<Vec<_>>()
            .join("");
        assert!(instruction.contains("PAGEREF") && instruction.contains(" + 1 "));
        let path = format!("word/{collection}.xml");
        assert_eq!(
            super::word_nodes(&native_root(&bytes, &path), "bookmarkStart").len(),
            1
        );
        super::full_inverse(&bytes);
        super::compare_parts(
            &super::sanitized(&bytes),
            &super::baseline(&input),
            &["word/document.xml", &path],
        );
        for (key, value) in [
            ("noteId", json!("other")),
            ("referenceBlockId", json!("note-source")),
            ("referenceRunId", json!("missing")),
            ("sourcePageIndex", json!(1)),
            ("pageNumberDelta", json!(0)),
        ] {
            let mut stale = input.clone();
            stale["officeDocumentWatermarkPageAnchors"]["anchors"][0]["noteReferenceSource"][key] =
                value;
            assert!(
                office_writer::export_docx_bytes(&stale.to_string()).is_err(),
                "stale note reference {key} must fail"
            );
        }
    }
}

#[test]
fn invalid_break_structure_and_decoration_sources_fail_before_output() {
    let broken = input(vec![boundary("break", "pageBreak")]);
    let valid = break_anchor("break", "pageBreak", "before", "page", 0);
    for (key, value) in [
        ("kind", json!("columnBreak")),
        ("side", json!("middle")),
        ("transition", json!("column")),
    ] {
        let mut input = broken.clone();
        let mut anchor = valid.clone();
        anchor["breakSource"][key] = value;
        super::set_anchors(&mut input, vec![anchor]);
        assert!(
            office_writer::export_docx_bytes(&input.to_string()).is_err(),
            "invalid break {key} must fail"
        );
    }
    for (key, value) in [
        ("row", json!(9)),
        ("columnId", json!("wrong")),
        ("contentComplete", json!(false)),
        ("consumedHeight", json!(-1)),
        ("rowHeight", json!(100)),
    ] {
        let mut input = input(vec![columns(600.0, true, false)]);
        let mut anchor = structure_anchor("columns", 0, Some("left"), 616.0, 200.0, 1);
        anchor["structureSource"][key] = value;
        super::set_anchors(&mut input, vec![anchor]);
        assert!(
            office_writer::export_docx_bytes(&input.to_string()).is_err(),
            "invalid structure {key} must fail"
        );
    }
    for (key, value) in [
        ("noteId", json!("missing")),
        ("noteKind", json!("endnote")),
        ("physicalPageDelta", json!(-1)),
        ("pageNumberDelta", json!(0)),
        ("decoration", json!("unknown")),
    ] {
        let mut input = note_input("footnote", "footnotes", "separator");
        input["officeDocumentWatermarkPageAnchors"]["anchors"][0]["noteDecorationSource"][key] =
            value;
        assert!(
            office_writer::export_docx_bytes(&input.to_string()).is_err(),
            "invalid decoration {key} must fail"
        );
    }
}

#[test]
fn external_break_bookmark_separator_or_header_edits_refuse_the_complete_old_inverse() {
    let mut input = input(vec![boundary("break", "pageBreak")]);
    super::set_anchors(
        &mut input,
        vec![break_anchor("break", "pageBreak", "after", "page", 1)],
    );
    let bytes = super::export(&input);
    let document = super::part(&bytes, "word/document.xml");
    let edited = document.replacen("_OfficeWatermarkPage_", "_ExternalWatermarkPage_", 1);
    assert_ne!(
        document, edited,
        "the fixture must edit a real native source bookmark"
    );
    super::stale_preserves_native(&bytes, "word/document.xml", edited);
    let header = super::source(&bytes)
        .page_flows
        .into_iter()
        .find(|flow| flow.part_name.starts_with("word/header"))
        .expect("a conditional header needs its actual inverse")
        .part_name;
    let original = super::part(&bytes, &header);
    super::stale_preserves_native(&bytes, &header, original.replacen("PAGEREF", "PAGEREFX", 1));
    let input = note_input("footnote", "footnotes", "separator");
    let bytes = super::export(&input);
    let path = "word/footnotes.xml";
    let original = super::part(&bytes, path);
    let edited = original.replacen("Separator source", "Edited separator source", 1);
    assert_ne!(
        original, edited,
        "the fixture must edit the actual special-story source"
    );
    super::stale_preserves_native(&bytes, path, edited);
}
