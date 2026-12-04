//! Writer -> complete note inverse -> production Parser contracts.
use super as page_flows;
use office_io_common::{
    conditional_format_xml as native, document_watermark as contract,
    document_watermark_page_flow as flow,
};
use serde_json::{Value, json};
use std::collections::BTreeMap;

fn fixture(kind: &str, painted: bool) -> Value {
    let mut input = page_flows::plain();
    input["blocks"] = json!([page_flows::paragraph("reference", "Note reference")]);
    input["blocks"][0]["runs"]
        .as_array_mut()
        .unwrap()
        .push(json!({"id":"note-reference", "text":"1",
        "metadata":{"note":{"type":kind, "noteId":"note"}}}));
    input["page"] = json!({"width":320, "height":200, "marginTop":20, "marginBottom":20,
        "marginLeft":20, "marginRight":20});
    input["sectionHeaderFooters"] = json!({"first":{"linkToPrevious":false}});
    input[format!("{kind}s")] = json!({"note":{"id":"note", "referenceBlockId":"reference",
        "referenceRunId":"note-reference", "content":{"blocks":[
            {"id":"break-0", "type":"pageBreak", "runs":[]},
            {"id":"break-1", "type":"pageBreak", "runs":[]},
            page_flows::paragraph("author", &format!("{kind} author"))]}}});
    input["noteSettings"] = json!({(kind):{"separator":{"blocks":[]},
        "continuationSeparator":{"blocks":[]}, "continuationNotice":{"blocks":[]}}});
    let projections = json!([
        {"noteKind":kind, "noteId":"note", "blockId":"break-0", "beforePageIndex":0,
            "afterPageIndex":1, "beforePageNumber":1, "afterPageNumber":2, "columnWidth":280,
            "availableHeight":79.99, "beforeTop":70, "afterTop":50,
            "pageWidth":320, "pageHeight":200},
        {"noteKind":kind, "noteId":"note", "blockId":"break-1", "beforePageIndex":1,
            "afterPageIndex":2, "beforePageNumber":2, "afterPageNumber":3, "columnWidth":280,
            "availableHeight":99.99, "beforeTop":50, "afterTop":50,
            "pageWidth":320, "pageHeight":200}
    ]);
    if painted {
        input["watermark"]["rules"][0]["scope"] =
            json!({"kind":"pages", "startPage":3, "endPage":3});
        let mut selected = page_flows::anchor("author", 0, 2, &format!("{kind}s"));
        selected["width"] = json!(320);
        selected["height"] = json!(200);
        selected["carrier"] = json!("headerPageField");
        selected["headerStory"] = json!("header");
        selected["pageNumber"] = json!(3);
        page_flows::set_anchors(&mut input, vec![selected]);
        input["officeDocumentWatermarkPageAnchors"]["noteBreakProjections"] = projections;
    } else {
        input.as_object_mut().unwrap().remove("watermark");
        input
            .as_object_mut()
            .unwrap()
            .remove("officeDocumentWatermarkTiles");
        input["officeDocumentNoteBreakProjections"] = projections;
    }
    input
}

fn author_baseline(input: &Value) -> Vec<u8> {
    let mut author = input.clone();
    for key in [
        "watermark",
        "officeDocumentWatermarkTiles",
        "officeDocumentWatermarkPageAnchors",
        "officeDocumentNoteBreakProjections",
    ] {
        author.as_object_mut().unwrap().remove(key);
    }
    page_flows::export(&author)
}

#[test]
fn projected_endnote_mode_restores_author_compatibility_before_parser_hydration() {
    let mut input = fixture("endnote", false);
    input["sectionSetup"] =
        json!({"marginHeader":5,"marginFooter":5,"columnCount":2,"columnGap":48});
    input["metadata"] = json!({ "documentCompatibility": { "version": 1, "mode": 14,
        "sourceXml": "<w:compat xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:e=\"urn:author\"><w:useFELayout/><e:flag e:value=\"keep\"/></w:compat>" } });
    let bytes = page_flows::export(&input);
    let settings = page_flows::part(&bytes, "word/settings.xml");
    let native = office_io_common::document_compatibility::from_settings(Some(&settings))
        .expect("physical settings");
    assert_eq!(
        native.mode,
        Some(15),
        "derived full-width endnotes retain the existing modern native projection"
    );
    let parsed = page_flows::reopen(&bytes);
    assert_eq!(
        parsed["documentCompatibility"]["mode"], 14,
        "the live model reads restored author settings, not the physical output projection"
    );
    let source = parsed["documentCompatibility"]["sourceXml"]
        .as_str()
        .expect("compatibility source");
    assert!(
        source.contains("useFELayout") && source.contains("keep"),
        "the selective inverse retains other compatibility flags and extensions"
    );
}

#[test]
fn ordinary_note_break_projection_restores_both_notes_without_inventing_empty_watermark() {
    for kind in ["footnote", "endnote"] {
        let input = fixture(kind, false);
        let bytes = page_flows::export(&input);
        let restored = page_flows::restore(&bytes);
        assert!(
            restored.warnings.is_empty(),
            "fresh note flow must preserve all source guards: {:?}",
            restored.warnings
        );
        assert!(
            restored.watermark.is_none(),
            "ordinary notes must not publish an empty author watermark"
        );
        let clean = restored
            .sanitized_package
            .expect("fresh complete native note flow must restore");
        let baseline = author_baseline(&input);
        page_flows::compare_parts(
            &clean,
            &baseline,
            &[
                "word/document.xml",
                &format!("word/{kind}s.xml"),
                "word/styles.xml",
                "word/settings.xml",
            ],
        );
        let parsed = page_flows::reopen(&bytes);
        assert!(
            parsed["documentWatermark"].is_null(),
            "production Parser must keep ordinary notes independent of watermark author state"
        );
        let notes = parsed[format!("{kind}s")]
            .as_array()
            .expect("production Parser note payload");
        assert_eq!(notes.len(), 1);
        assert_eq!(
            notes[0]["text"],
            page_flows::reopen(&baseline)[format!("{kind}s")][0]["text"]
        );
        assert!(
            notes[0]["text"]
                .as_str()
                .unwrap()
                .contains(&format!("{kind} author"))
        );
    }
}

#[test]
fn watermarked_note_break_projection_shares_one_complete_guarded_note_inverse() {
    for kind in ["footnote", "endnote"] {
        let input = fixture(kind, true);
        let bytes = page_flows::export(&input);
        page_flows::full_inverse(&bytes);
        let restored = page_flows::restore(&bytes);
        assert!(
            restored.warnings.is_empty(),
            "fresh note plus native conditional header must restore: {:?}",
            restored.warnings
        );
        assert_eq!(
            restored.watermark.unwrap()["author"]["rules"][0]["id"],
            "author"
        );
        let owner = format!("word/{kind}s.xml");
        let proof = page_flows::source(&bytes);
        let inverse = proof
            .page_flows
            .iter()
            .find(|flow| flow.part_name == owner)
            .unwrap();
        assert_eq!(
            inverse.replacements.len(),
            1,
            "all source bookmarks and note line carriers share the whole-note inverse"
        );
        let clean = restored.sanitized_package.unwrap();
        page_flows::compare_parts(
            &clean,
            &author_baseline(&input),
            &["word/document.xml", &owner, "word/styles.xml"],
        );
    }
}

#[test]
fn ordinary_note_break_projection_never_replays_old_author_over_current_native_edits() {
    let input = fixture("endnote", false);
    let bytes = page_flows::export(&input);
    let xml = page_flows::part(&bytes, "word/endnotes.xml");
    for changed in [
        xml.replace("endnote author", "native author edit"),
        xml.replace("w:line=\"600\"", "w:line=\"601\""),
        xml.replace("w:id=\"1\"", "w:id=\"99\""),
    ] {
        assert_ne!(changed, xml);
        let edited = page_flows::rewrite(
            &bytes,
            BTreeMap::from([("word/endnotes.xml".into(), changed.into_bytes())]),
            None,
        );
        let restored = page_flows::restore(&edited);
        assert!(
            restored.sanitized_package.is_none(),
            "a native author/line/identity edit must preserve \
             the complete current native note graph"
        );
        assert!(
            restored.watermark.is_none(),
            "stale ordinary note state cannot invent a watermark author"
        );
        assert!(
            !restored.warnings.is_empty(),
            "stale note flow must remain visible in parser diagnostics"
        );
        assert!(page_flows::source(&edited).author.rules.is_empty());
        assert!(!page_flows::part(&edited, contract::PART_NAME).is_empty());
    }
}

#[test]
fn fullwidth_endnote_sections_restore_author_columns_and_note_breaks_through_production_parser() {
    for columns in [2, 3] {
        for painted in [false, true] {
            let mut input = fixture("endnote", painted);
            input["sectionSetup"] = json!({"columnCount":columns,"columnGap":48,
                "marginHeader":5,"marginFooter":5});
            let bytes = page_flows::export(&input);
            page_flows::full_inverse(&bytes);
            let source = page_flows::source(&bytes);
            let native_body = page_flows::part(&bytes, "word/document.xml");
            let native_notes = page_flows::part(&bytes, "word/endnotes.xml");
            assert_eq!(
                native_body.contains("<w:pageBreakBefore w:val=\"1\"/>"),
                !painted
            );
            assert_eq!(native_notes.contains("<w:br w:type=\"page\"/>"), painted);
            let body = source
                .page_flows
                .iter()
                .find(|inverse| inverse.part_name == "word/document.xml")
                .expect("complete author body inverse");
            let settings_inverse = source
                .page_flows
                .iter()
                .find(|inverse| inverse.part_name == "word/settings.xml")
                .expect("complete selective compatibility inverse");
            assert_eq!(body.replacements.len(), 1);
            assert_eq!(body.replacements[0].path, vec![0]);
            let restored = page_flows::restore(&bytes);
            assert!(
                restored.warnings.is_empty(),
                "fresh fullwidth notes retain every source guard: {:?}",
                restored.warnings
            );
            assert_eq!(
                restored.watermark.is_some(),
                painted,
                "native note sections must preserve the actual watermark author state"
            );
            let clean = restored
                .sanitized_package
                .expect("fresh complete native graph");
            assert_eq!(
                flow::signature(
                    &native::parse(&page_flows::part(&clean, "word/settings.xml"))
                        .expect("sanitized native settings")
                ),
                settings_inverse.original_signature,
                "compatibility projection and native body inverse restore together"
            );
            let expected = flow::restore(&page_flows::part(&bytes, "word/document.xml"), body)
                .expect("complete inverse")
                .expect("fresh original body");
            assert_eq!(
                flow::signature(
                    &native::parse(&page_flows::part(&clean, "word/document.xml"))
                        .expect("sanitized body")
                ),
                body.original_signature
            );
            assert!(
                expected.contains("Note reference"),
                "original body author text must remain"
            );
            let parsed = page_flows::reopen(&bytes);
            let sections = parsed["sectionLayout"]
                .as_array()
                .expect("production native sections");
            assert_eq!(
                sections.len(),
                1,
                "derived endnote section must leave the author model"
            );
            assert_eq!(sections[0]["geometry"]["columnCount"], columns);
            let notes = parsed["endnotes"]
                .as_array()
                .expect("production endnote model");
            assert_eq!(notes.len(), 1);
            assert!(
                notes[0]["text"]
                    .as_str()
                    .expect("endnote author text")
                    .contains("endnote author")
            );
            assert_eq!(parsed["documentWatermark"].is_null(), !painted);
        }
    }
}

#[test]
fn leading_endnote_pages_reject_partial_inverse_after_editing_either_native_part() {
    let mut input = fixture("endnote", false);
    input["sectionSetup"] = json!({"columnCount":2,"columnGap":48});
    let bytes = page_flows::export(&input);
    let body = page_flows::part(&bytes, "word/document.xml");
    let notes = page_flows::part(&bytes, "word/endnotes.xml");
    assert!(body.contains("<w:pageBreakBefore w:val=\"1\"/>"));
    assert!(!notes.contains("<w:br w:type=\"page\"/>"));
    let fresh = page_flows::restore(&bytes);
    let clean = fresh
        .sanitized_package
        .expect("both native parts have a fresh inverse");
    assert!(!page_flows::part(&clean, "word/document.xml").contains("w:pageBreakBefore"));
    assert_eq!(
        page_flows::part(&clean, "word/endnotes.xml")
            .matches("<w:br w:type=\"page\"/>")
            .count(),
        2
    );
    for (part, changed) in [
        (
            "word/document.xml",
            body.replace("Note reference", "Edited body"),
        ),
        (
            "word/endnotes.xml",
            notes.replace("endnote author", "Edited endnote"),
        ),
    ] {
        assert_ne!(changed, page_flows::part(&bytes, part));
        let edited = page_flows::rewrite(
            &bytes,
            BTreeMap::from([(part.into(), changed.into_bytes())]),
            None,
        );
        let stale = page_flows::restore(&edited);
        assert!(stale.sanitized_package.is_none());
        assert!(stale.watermark.is_none() && !stale.warnings.is_empty());
    }
}

#[test]
fn fullwidth_endnote_suppression_restores_all_real_author_sections_and_destination() {
    let mut input = fixture("endnote", false);
    input["sectionSetup"] = json!({"columnCount":2,"columnGap":48,"suppressEndnotes":true});
    input["noteSettings"]["endnote"]["position"] = json!("sectEnd");
    input["blocks"]
        .as_array_mut()
        .expect("author body")
        .extend([
            json!({"id":"second","type":"sectionBreak","runs":[],
            "sectionBreak":{"type":"nextPage","setup":{"columnCount":3,"columnGap":48}}}),
            page_flows::paragraph("second-body", "Following author body"),
            json!({"id":"third","type":"sectionBreak","runs":[],
            "sectionBreak":{"type":"continuous","setup":{"columnCount":1}}}),
            page_flows::paragraph("third-body", "Final author body"),
        ]);
    let bytes = page_flows::export(&input);
    page_flows::full_inverse(&bytes);
    let result = page_flows::restore(&bytes);
    assert!(
        result.warnings.is_empty(),
        "fresh section graph must restore: {:?}",
        result.warnings
    );
    assert!(
        result.watermark.is_none(),
        "ordinary section-end notes must not invent author watermarks"
    );
    assert!(
        result.sanitized_package.is_some(),
        "the complete body and note graph must restore together"
    );
    let parsed = page_flows::reopen(&bytes);
    let sections = parsed["sectionLayout"]
        .as_array()
        .expect("production author sections");
    assert_eq!(sections.len(), 3);
    assert_eq!(
        sections[0]["suppressEndnotes"], true,
        "the native noEndnote author property survives guarded reopening"
    );
    assert_eq!(
        sections
            .iter()
            .map(|section| section["geometry"]["columnCount"]
                .as_u64()
                .expect("author column count"))
            .collect::<Vec<_>>(),
        vec![2, 3, 1]
    );
    assert!(
        parsed["blocks"]
            .to_string()
            .contains("Following author body"),
        "the note destination must not consume a following author section"
    );
    assert!(
        parsed["blocks"].to_string().contains("Final author body"),
        "all body sections survive production reopening"
    );
}

#[test]
fn fullwidth_endnote_body_inverse_preserves_current_native_text_columns_and_comments_on_stale_source()
 {
    let mut input = fixture("endnote", false);
    input["sectionSetup"] = json!({"columnCount":3,"columnGap":48});
    let bytes = page_flows::export(&input);
    let xml = page_flows::part(&bytes, "word/document.xml");
    for changed in [
        xml.replace("Note reference", "Current native author"),
        xml.replacen("w:num=\"3\"", "w:num=\"2\"", 1),
        xml.replace("</w:body>", "<!--current native edit--></w:body>"),
    ] {
        assert_ne!(
            changed, xml,
            "each stale-source test must actually change native content"
        );
        let edited = page_flows::rewrite(
            &bytes,
            BTreeMap::from([("word/document.xml".into(), changed.clone().into_bytes())]),
            None,
        );
        let restored = page_flows::restore(&edited);
        assert!(
            restored.sanitized_package.is_none(),
            "current native edits must prevent every body/note inverse from publishing"
        );
        assert!(
            restored.watermark.is_none(),
            "ordinary notes must retain an empty watermark author"
        );
        assert!(
            !restored.warnings.is_empty(),
            "stale native source must remain visible to callers"
        );
        assert_eq!(page_flows::part(&edited, "word/document.xml"), changed);
    }
}

#[test]
fn fullwidth_endnote_settings_edits_reject_the_complete_inverse_through_production_parser() {
    for painted in [false, true] {
        let mut input = fixture("endnote", painted);
        input["sectionSetup"] = json!({"columnCount":2,"columnGap":48});
        let bytes = page_flows::export(&input);
        let settings = page_flows::part(&bytes, "word/settings.xml");
        for changed in [
            settings.replace("w:val=\"15\"", "w:val=\"12\""),
            settings.replace("</w:compat>", "<!--current settings edit--></w:compat>"),
            settings.replace("</w:settings>", "<?native settings?></w:settings>"),
        ] {
            assert_ne!(
                changed, settings,
                "each settings test must change current content"
            );
            let edited = page_flows::rewrite(
                &bytes,
                BTreeMap::from([("word/settings.xml".into(), changed.clone().into_bytes())]),
                None,
            );
            let result = page_flows::restore(&edited);
            assert!(
                result.sanitized_package.is_none(),
                "a stale settings token rejects body, notes and settings as one complete inverse"
            );
            assert!(
                result
                    .warnings
                    .iter()
                    .any(|warning| warning.contains("DOCX_WATERMARK_PAGE_FLOW_NATIVE_CHANGED")),
                "native settings changes require a diagnosis even without author watermarks: {:?}",
                result.warnings
            );
            assert_eq!(
                page_flows::part(&edited, "word/settings.xml"),
                changed,
                "current native settings are preserved on rejected restoration"
            );
        }
    }
}
