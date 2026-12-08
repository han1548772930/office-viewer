//! SDT descriptors remain valid across native Office property normalization.
use serde_json::json;
use std::io::{Cursor, Read, Write};
use zip::write::SimpleFileOptions;
use zip::{ZipArchive, ZipWriter};

use super::{controls, edit, export, model, reopen};

#[test]
fn word_property_order_and_empty_end_keep_current_structure_descriptors() {
    let bytes = edit(&export(&model()), "word/document.xml", |xml| {
        let mut result = xml;
        for id in 1..=4 {
            for kind in ["columns", "quote", "callout", "code"] {
                let source =
                    format!("<w:id w:val=\"{id}\"/><w:tag w:val=\"office-structure:v1:{kind}\"/>");
                let reordered =
                    format!("<w:tag w:val=\"office-structure:v1:{kind}\"/><w:id w:val=\"{id}\"/>");
                result = result.replace(&source, &reordered);
            }
        }
        result.replace("</w:sdtPr>", "</w:sdtPr><w:sdtEndPr/>")
    });
    let data = reopen(&bytes);
    let sources = controls(&data);
    assert_eq!(
        sources.len(),
        4,
        "all four native structure wrappers remain"
    );
    for source in sources {
        assert_eq!(
            source["properties"]["metadata"]["officeStructure"]["version"],
            json!(1),
            "Word's property order and empty end marker must not discard the structure descriptor"
        );
    }
}

#[test]
fn current_locks_and_aliases_still_invalidate_structure_descriptors() {
    for property in [
        "<w:alias w:val=\"User changed\"/>",
        "<w:lock w:val=\"sdtContentLocked\"/>",
    ] {
        let bytes = edit(&export(&model()), "word/document.xml", |xml| {
            xml.replacen(
                "</w:sdtPr>",
                &format!("{property}</w:sdtPr><w:sdtEndPr/>"),
                1,
            )
        });
        let data = reopen(&bytes);
        let sources = controls(&data);
        assert_eq!(
            sources
                .iter()
                .filter(|source| source["properties"]["metadata"]["officeStructure"].is_null())
                .count(),
            1,
            "a real native control edit must retain current native content instead of stale author properties"
        );
    }
}

fn relocate_source(bytes: &[u8], duplicate: bool) -> Vec<u8> {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).expect("source package");
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..archive.len() {
        let mut part = archive.by_index(index).expect("source entry");
        let mut name = part.name().expect("source name").into_owned();
        let mut bytes = Vec::new();
        part.read_to_end(&mut bytes).expect("source bytes");
        if name == "customXml/office-content-controls.xml" {
            if duplicate {
                writer
                    .start_file(&name, SimpleFileOptions::default())
                    .expect("original source entry");
                writer.write_all(&bytes).expect("original source bytes");
            }
            name = "customXml/item42.xml".into();
        } else if name == "word/_rels/document.xml.rels" {
            let xml = String::from_utf8(bytes).expect("UTF-8 relationships");
            bytes = xml
                .replace(
                    "../customXml/office-content-controls.xml",
                    "../customXml/item42.xml",
                )
                .into_bytes();
        }
        writer
            .start_file(name, SimpleFileOptions::default())
            .expect("current entry");
        writer.write_all(&bytes).expect("current bytes");
    }
    writer.finish().expect("current package").into_inner()
}

#[test]
fn related_word_renamed_property_source_restores_structure_without_watermark_proof() {
    let data = reopen(&relocate_source(&export(&model()), false));
    let sources = controls(&data);
    assert_eq!(sources.len(), 4, "all native structures remain represented");
    assert!(
        sources
            .iter()
            .all(|source| source["properties"]["metadata"]["officeStructure"]["version"] == 1),
        "a related renamed custom-XML part remains the descriptor owner without any watermark proof"
    );
}

#[test]
fn duplicate_authored_property_sources_do_not_choose_an_arbitrary_descriptor() {
    let bytes = relocate_source(&export(&model()), true);
    let error = crate::parser::parse_office_bytes(&bytes, "ambiguous-controls.docx")
        .expect_err("ambiguous authored property sources must reject the import atomically");
    assert!(
        format!("{error:?}")
            .contains("DOCX_SDT_SOURCE_INVALID: more than one authored property source"),
        "the parser must report the ambiguous ownership rather than an unrelated error"
    );
}
