use std::io::{Cursor, Write};

use office_parser::{DocumentModel, ParseErrorCode};
use serde_json::json;
use zip::write::FileOptions;

#[test]
fn native_parser_and_workbook_entry_return_the_same_typed_csv_model() {
    let bytes = b"Name,Score\nA,10\n";
    let parsed = office_parser::parse_office_bytes(bytes, "scores.csv")
        .expect("general parser accepts delimited workbook input");
    let workbook = office_parser::parse_excel_bytes(bytes, "scores.csv")
        .expect("spreadsheet parser accepts delimited workbook input");
    assert_eq!(parsed.format, "csv");
    assert!(
        matches!(&parsed.payload, DocumentModel::Spreadsheet(_)),
        "CSV must produce an editable spreadsheet model"
    );
    assert_eq!(
        serde_json::to_value(parsed.payload).expect("the general CSV payload is serializable"),
        serde_json::to_value(workbook.payload).expect("the workbook CSV payload is serializable")
    );

    let error = office_parser::parse_document_bytes(bytes, "scores.csv")
        .expect_err("the word-processing parser must reject a spreadsheet");
    assert!(
        matches!(error.error.code, ParseErrorCode::UnsupportedFormat),
        "wrong-format errors preserve their structured code"
    );
}

fn docx_with_native_objects(count: u8) -> Vec<u8> {
    let mut package = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = FileOptions::<()>::default().compression_method(zip::CompressionMethod::Deflated);
    let relationship_namespace = "http://schemas.openxmlformats.org/package/2006/relationships";
    let office_relationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let mut relationships = format!(r#"<Relationships xmlns="{relationship_namespace}">"#);
    let mut objects = String::new();
    for index in 0..count {
        let part = format!("embeddings/ole{index}.bin");
        relationships.push_str(&format!(
            r#"<Relationship Id="rId{index}" Type="{office_relationship}/oleObject" Target="{part}"/>"#,
        ));
        objects.push_str(&format!(
            r#"<w:p><w:r><w:object><o:OLEObject Type="Embed" ProgID="StaticMetafile" r:id="rId{index}"/></w:object></w:r></w:p>"#,
        ));
        package
            .start_file(format!("word/{part}"), options)
            .expect("OLE ZIP entry");
        // Each opaque part fits individually. Distinct contents consume the aggregate quota.
        let chunk = [index; 64 * 1024];
        for _ in 0..(13 * 16) {
            package
                .write_all(&chunk)
                .expect("compressed opaque OLE content");
        }
    }
    relationships.push_str("</Relationships>");
    let content_types = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#;
    let package_relationships = format!(
        r#"<Relationships xmlns="{relationship_namespace}"><Relationship Id="rId1" Type="{office_relationship}/officeDocument" Target="word/document.xml"/></Relationships>"#,
    );
    let document = format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="{office_relationship}" xmlns:o="urn:schemas-microsoft-com:office:office"><w:body>{objects}</w:body></w:document>"#,
    );
    for (path, xml) in [
        ("[Content_Types].xml", content_types),
        ("_rels/.rels", &package_relationships),
        ("word/_rels/document.xml.rels", &relationships),
        ("word/document.xml", &document),
    ] {
        package.start_file(path, options).expect("XML ZIP entry");
        package.write_all(xml.as_bytes()).expect("XML content");
    }
    package.finish().expect("valid OPC ZIP").into_inner()
}

#[test]
fn native_only_ole_writes_original_bytes_and_reopens_in_word_story() {
    use std::io::Read;
    use zip::ZipArchive;

    let rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    let xml = format!(
        r#"<w:object xmlns:w="{word}" xmlns:r="{rel}" xmlns:o="urn:schemas-microsoft-com:office:office"><o:OLEObject Type="Embed" ProgID="Package" r:id="rId7"/></w:object>"#
    );
    let source = json!({
        "version":1, "objectXml":xml, "program":"Package", "nativePackageOnly":true,
        "package":{
            "version":1, "ownerPart":"word/document.xml",
            "relationships":[{"id":"rId7","kind":format!("{rel}/oleObject"),
                "target":"embeddings/ole7.bin","external":false}],
            "parts":[{"partName":"word/embeddings/ole7.bin",
                "contentType":"application/vnd.openxmlformats-officedocument.oleObject",
                "dataBase64":"AAECAwQ="}]
        }
    });
    let model = json!({"kind":"document","id":"native-only","name":"Retained",
        "blocks":[{"id":"p","type":"paragraph","runs":[{"text":"before"},
            {"id":"ole","text":"\u{fffc}","metadata":{"officeNativeEmbeddedSource":source}},
            {"text":"after"}]}]});
    let (bytes, _) = office_writer::export_docx_bytes(&model.to_string())
        .expect("native-only package can be exported without an extracted file");
    let mut archive = ZipArchive::new(Cursor::new(&bytes)).expect("DOCX package is a ZIP");
    let mut links = String::new();
    archive
        .by_name("word/_rels/document.xml.rels")
        .expect("document relationships")
        .read_to_string(&mut links)
        .expect("relationship text");
    assert!(
        links.contains("/oleObject"),
        "retain a real OLE relationship"
    );
    let mut found = false;
    for index in 0..archive.len() {
        let mut part = archive.by_index(index).expect("valid OPC entry");
        if part.size() == 5 {
            let mut data = Vec::new();
            part.read_to_end(&mut data).expect("read original binary");
            found |= data == [0, 1, 2, 3, 4];
        }
    }
    assert!(found, "original binary must remain in the document package");
    let parsed = office_parser::parse_document_bytes(&bytes, "retained.docx")
        .expect("saved native object reopens");
    let dto = serde_json::to_string(&parsed.payload).expect("serializable document");
    assert!(
        dto.contains("officeNativeEmbeddedSource") && dto.contains("AAECAwQ="),
        "the object must still be accessible from the re-opened story"
    );
}

#[test]
fn docx_large_ole_preserves_the_object_when_extraction_does_not_fit() {
    let bytes = docx_with_native_objects(4);
    let parsed = office_parser::parse_document_bytes(&bytes, "retained-ole.docx")
        .expect("52 MiB fits the native closure budget even when extraction is limited");
    assert!(
        parsed.diagnostics.warnings.iter().any(|warning| {
            warning.contains("OFFICE_NATIVE_ATTACHMENT_RETAINED") && warning.contains("rId3")
        }),
        "the native-only occurrence must be identifiable by its story relationship"
    );
}

#[test]
fn docx_embedded_data_budget_is_reported_separately_from_a_broken_file() {
    let bytes = docx_with_native_objects(5);
    let error = office_parser::parse_document_bytes(&bytes, "large-ole.docx")
        .expect_err("65 MiB of native dependencies exceeds the aggregate quota");
    assert!(
        matches!(error.error.code, ParseErrorCode::ParserFailure),
        "well-formed OPC exhausted the document parser resources: {error:?}"
    );
    assert_eq!(
        error.error.message,
        "Embedded objects exceed the document parser resource limit"
    );
    assert_eq!(
        error.error.details.as_deref(),
        Some("OFFICE_NATIVE_EMBED_LIMIT: native object parts exceed 64 MiB")
    );

    let damaged = office_parser::parse_document_bytes(&bytes[..128], "broken.docx")
        .expect_err("truncation removes the ZIP central directory");
    assert!(
        matches!(damaged.error.code, ParseErrorCode::InvalidOfficeFile),
        "an actually broken DOCX retains the invalid-file diagnostic: {damaged:?}"
    );
}
