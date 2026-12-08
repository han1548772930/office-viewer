//! Real writer -> native OPC rewrite -> production reader contracts.

use std::collections::BTreeMap;
use std::io::{Cursor, Read, Write};

use office_io_common::conditional_format_xml as native;
use office_io_common::document_watermark::{self as watermark, Source};
use office_io_common::document_watermark_package_proof as proof;
use office_io_common::document_watermark_page_flow as flow;
use serde_json::{Value, json};
use zip::write::SimpleFileOptions;
use zip::{ZipArchive, ZipWriter};

fn fixture(bound: bool) -> Value {
    let mut input = super::model(json!({"kind":"pages","startPage":1,"endPage":8}));
    input["blocks"][0]["runs"] = json!([
        {"text":"A😀", "bold":true,"fontFamily":"Arial","fontSize":11},
        {"text":"BCDEFG", "bold":true,"fontFamily":"Arial","fontSize":11}
    ]);
    input["officeDocumentWatermarkPageAnchors"] = json!({"anchors":[
        {"ruleId":"author","pageIndex":1,"sectionId":"first","width":400,"height":300,
         "blockId":"body","offset":3,"owner":"document","lineTop":42.5}
    ],"unprojectedPages":[]});
    if bound {
        input["customXmlParts"] = json!([{"partName":"customXml/item.xml",
            "xml":"<root><value>A😀BCDEFG</value></root>",
            "storeItemID":"{12345678-1234-1234-1234-123456789abc}"}]);
        input["contentControls"] = json!([{"id":"bound","type":"text","placement":"inline",
            "blockId":"body","startOffset":0,"endOffset":9,"lock":"sdtContentLocked",
            "dataBinding":{"xpath":"/root/value",
                "storeItemID":"{12345678-1234-1234-1234-123456789abc}"}}]);
    }
    input
}

fn baseline(input: &Value) -> Vec<u8> {
    let mut input = input.clone();
    for field in [
        "watermark",
        "officeDocumentWatermarkTiles",
        "officeDocumentWatermarkPageAnchors",
    ] {
        input.as_object_mut().expect("document model").remove(field);
    }
    super::export(&input)
}

fn signature(xml: &str) -> String {
    flow::signature(&native::parse(xml).expect("native package XML"))
}

fn word_rewrite(bytes: &[u8]) -> Vec<u8> {
    let mapping = BTreeMap::from([
        (
            "word/header1.xml".to_owned(),
            "word/renamed-header.xml".to_owned(),
        ),
        (
            "word/_rels/header1.xml.rels".to_owned(),
            "word/_rels/renamed-header.xml.rels".to_owned(),
        ),
        (
            watermark::PART_NAME.to_owned(),
            "customXml/item-author.xml".to_owned(),
        ),
        (
            proof::PART_NAME.to_owned(),
            "customXml/item-proof.xml".to_owned(),
        ),
        (
            "word/media/officeDocumentWatermark1.png".to_owned(),
            "word/media/image9.png".to_owned(),
        ),
    ]);
    let source =
        Source::from_xml(&super::part(bytes, watermark::PART_NAME)).expect("real writer source");
    let projection = source.projections.first().expect("real writer projection");
    let media_id = &projection.relationship_id;
    let mut input = ZipArchive::new(Cursor::new(bytes)).expect("writer ZIP");
    let mut output = ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..input.len() {
        let mut entry = input.by_index(index).expect("writer ZIP entry");
        if entry.is_dir() {
            continue;
        }
        let name = entry.name().expect("writer part name").into_owned();
        let mut bytes = Vec::new();
        entry.read_to_end(&mut bytes).expect("writer part bytes");
        let text = String::from_utf8(bytes.clone());
        if name.ends_with(".xml") || name.ends_with(".rels") {
            let mut xml = text.expect("writer XML UTF-8");
            for (from, to) in [
                ("header1.xml", "renamed-header.xml"),
                ("officeDocumentWatermark.xml", "item-author.xml"),
                ("officeDocumentWatermarkPackageProof.xml", "item-proof.xml"),
                ("officeDocumentWatermark1.png", "image9.png"),
            ] {
                xml = xml.replace(from, to);
            }
            if name != watermark::PART_NAME && name != proof::PART_NAME {
                xml = xml
                    .replace(&format!("Id=\"{media_id}\""), "Id=\"rIdOfficeChanged99\"")
                    .replace(
                        &format!("r:embed=\"{media_id}\""),
                        "r:embed=\"rIdOfficeChanged99\"",
                    );
                if name == projection.part_name {
                    // The frozen image-subset SaveAs2 pair made exactly these
                    // drawing metadata edits while rebinding the same PNG bytes.
                    let doc_pr = format!(r#"<wp:docPr id="{}""#, projection.drawing_id);
                    let property = xml.find(&doc_pr).expect("projected watermark docPr");
                    let anchor = xml[..property]
                        .rfind("<wp:anchor ")
                        .expect("watermark anchor");
                    let drawing = xml[..anchor]
                        .rfind("<w:drawing ")
                        .expect("watermark drawing");
                    let opening = &xml[drawing..anchor];
                    let updated = opening.replace(r#" officeNoteMc:Ignorable="ov officeNote""#, "");
                    assert_ne!(
                        updated, opening,
                        "fixture exercises the Word markup rewrite"
                    );
                    xml.insert_str(anchor + "<wp:anchor ".len(), concat!(
                        r#"xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" "#,
                        r#"wp14:anchorId="1D6D392E" wp14:editId="02376E3C" "#,
                    ));
                    xml.replace_range(drawing..anchor, &updated);
                }
                xml = xml
                    .replace("w:styleId=\"Normal\"", "w:styleId=\"word-normal\"")
                    .replace("w:val=\"Normal\"", "w:val=\"word-normal\"");
                // Style names are semantic identities and are never renamed.
                xml = xml.replace("<w:name w:val=\"word-normal\"", "<w:name w:val=\"Normal\"");
                if name == "word/document.xml" {
                    xml = xml
                        .replace("<w:p>", "<w:p w:rsidR=\"00112233\">")
                        .replace(" xml:space=\"preserve\"", "")
                        .replace(
                            "<w:t>BCDEFG</w:t>",
                            "<w:lastRenderedPageBreak/><w:t>BCDEFG</w:t>",
                        )
                        .replace("<w:b w:val=\"1\"/>", "<w:b/>");
                }
            }
            bytes = xml.into_bytes();
        }
        let target = mapping.get(&name).map(String::as_str).unwrap_or(&name);
        output
            .start_file(
                target,
                SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated),
            )
            .expect("rewritten native part");
        output.write_all(&bytes).expect("rewritten native bytes");
    }
    output.finish().expect("rewritten native ZIP").into_inner()
}

#[test]
fn package_proof_restores_real_writer_flow_after_native_ids_defaults_and_parts_are_rewritten() {
    for bound in [false, true] {
        let input = fixture(bound);
        let original = super::export(&input);
        let current = word_rewrite(&original);
        let result = super::restore(&current);
        assert!(
            result.native_guards_accepted,
            "equivalence must pass the unchanged native guards before author replay: {:?}",
            result.warnings
        );
        assert!(
            result.warnings.is_empty(),
            "verified Office rewrites add no fallback warning"
        );
        assert_eq!(
            result.watermark.as_ref().expect("author restored")["author"]["rules"][0]["id"],
            "author",
            "physical author scope survives native OPC rewrites"
        );
        let sanitized = result.sanitized_package.expect("complete guarded inverse");
        let expected = baseline(&input);
        for path in ["word/document.xml", "word/styles.xml"] {
            assert_eq!(
                signature(&super::part(&sanitized, path)),
                signature(&super::part(&expected, path)),
                "{path} must restore all author text and original styles, bound={bound}"
            );
        }
        let reopened = super::reopen(&current);
        assert_eq!(
            reopened["documentWatermark"]["author"]["rules"][0]["id"], "author",
            "production Office reader must publish the verified author state"
        );
        assert!(
            !reopened["blocks"]
                .to_string()
                .contains("Office Studio Author Watermark"),
            "native projection cannot reappear as duplicate author content"
        );
    }
}

/// Run after the independent Word matrix has produced its actual SaveAs2 files.
#[test]
#[ignore = "requires OFFICE_DOCS_WORD_REPORT from the independent Word matrix"]
fn word_saveas2_artifacts_restore_author_projection() {
    let path = std::env::var("OFFICE_DOCS_WORD_REPORT").expect("Word matrix report path");
    let report: Value =
        serde_json::from_str(&std::fs::read_to_string(&path).expect("Word matrix report bytes"))
            .expect("Word matrix report JSON");
    let mut failed = Vec::new();
    let mut cases = Vec::new();
    for row in report["cases"].as_array().expect("Word matrix cases") {
        let id = row["id"].as_str().expect("Word case identity");
        if std::env::var("OFFICE_DOCS_WORD_CASES")
            .ok()
            .is_some_and(|cases| !cases.split(',').any(|case| case == id))
        {
            continue;
        }
        let path = row["roundtripPath"]
            .as_str()
            .expect("actual Word SaveAs2 path");
        let bytes = std::fs::read(path).expect("actual Word SaveAs2 bytes");
        let result = super::restore(&bytes);
        eprintln!(
            "{id}: accepted={}, warnings={:?}",
            result.native_guards_accepted, result.warnings
        );
        cases.push(json!({
            "id": id,
            "roundtripPath": path,
            "nativeGuardsAccepted": result.native_guards_accepted,
            "sanitizedPackageProduced": result.sanitized_package.is_some(),
            "warnings": result.warnings,
        }));
        if !result.native_guards_accepted {
            failed.push(id.to_owned());
        }
    }
    if let Ok(output) = std::env::var("OFFICE_DOCS_WORD_RESTORE_OUTPUT") {
        let evidence = json!({ "wordReport": path, "cases": cases });
        std::fs::write(
            output,
            serde_json::to_vec_pretty(&evidence).expect("native Word restoration evidence"),
        )
        .expect("native Word restoration evidence path");
    }
    assert!(
        failed.is_empty(),
        "Word normalization must retain authored structures: {failed:?}"
    );
}

#[test]
fn package_proof_rejects_real_native_content_format_geometry_and_media_changes_after_relocation() {
    let current = word_rewrite(&super::export(&fixture(false)));
    let original_main = super::part(&current, "word/document.xml");
    for changed in [
        original_main.replace("BCDEFG", "native author edit"),
        original_main.replace("w:h=\"4500\"", "w:h=\"4510\""),
        original_main.replace("<w:b/>", "<w:b w:val=\"0\"/>"),
        original_main.replace(
            "<w:lastRenderedPageBreak/>",
            "<w:lastRenderedPageBreak xmlns:ext=\"urn:author\" ext:keep=\"changed\"/>",
        ),
    ] {
        assert_ne!(
            changed, original_main,
            "each negative fixture must change native semantics"
        );
        let edited = super::rewrite(
            &current,
            BTreeMap::from([("word/document.xml".into(), changed.into_bytes())]),
            None,
        );
        let result = super::restore(&edited);
        assert!(
            !result.native_guards_accepted && result.sanitized_package.is_none(),
            "stale native content cannot publish even a partial inverse: {:?}",
            result.warnings
        );
        assert_eq!(
            result.watermark.expect("stale author result")["author"]["rules"],
            json!([]),
            "current Office edits remain authoritative"
        );
    }
    let edited = super::rewrite(
        &current,
        BTreeMap::from([(
            "word/media/image9.png".into(),
            b"changed media bytes".to_vec(),
        )]),
        None,
    );
    let result = super::restore(&edited);
    assert!(
        !result.native_guards_accepted && result.sanitized_package.is_none(),
        "changed media cannot be authorized by the retained graph proof"
    );
}

#[test]
fn package_proof_budget_omission_preserves_full_large_docx_and_strict_bound_store_reopen() {
    let mut input = fixture(true);
    let padding = "x".repeat(7 * 1024 * 1024);
    input["customXmlParts"][0]["xml"] = json!(format!(
        "<root><value>A😀BCDEFG</value><padding>{padding}</padding></root>"
    ));
    input["customXmlParts"]
        .as_array_mut()
        .expect("custom XML sources")
        .push(json!({
            "partName":"customXml/large-native.xml", "xml":format!("<retained>{padding}</retained>")
        }));
    let (bytes, warnings) = office_writer::export_docx_bytes(&input.to_string())
        .expect("complete large DOCX must export despite auxiliary proof budget");
    assert!(
        warnings
            .iter()
            .any(|warning| warning.code == proof::LIMIT_CODE),
        "budget omission must be reported to the exporting caller"
    );
    let mut archive = ZipArchive::new(Cursor::new(&bytes)).expect("complete large DOCX ZIP");
    assert!(
        archive.by_name(proof::PART_NAME).is_err(),
        "there is no incomplete proof envelope"
    );
    assert_eq!(
        super::part(&bytes, "customXml/large-native.xml"),
        format!("<retained>{padding}</retained>"),
        "large native author bytes remain intact"
    );
    let result = super::restore(&bytes);
    assert!(
        result.native_guards_accepted && result.warnings.is_empty(),
        "unchanged native source still passes full bound-store guards: {:?}",
        result.warnings
    );
    let reopened = super::reopen(&bytes);
    assert_eq!(
        reopened["documentWatermark"]["author"]["rules"][0]["id"], "author",
        "the production reader must retain author state without auxiliary evidence"
    );
    let retained = reopened["customXmlParts"]
        .as_array()
        .expect("retained large author data stores");
    assert!(
        retained
            .iter()
            .any(|part| part["partName"] == "customXml/large-native.xml"
                && part["xml"]
                    .as_str()
                    .is_some_and(|xml| xml.contains(&padding))),
        "strict reopen cannot drop the unbound large native author store"
    );
}
