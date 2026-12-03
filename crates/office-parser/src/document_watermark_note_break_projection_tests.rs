//! Writer -> complete note inverse -> production Parser contracts.
use super as page_flows;
use office_io_common::document_watermark as contract;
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
