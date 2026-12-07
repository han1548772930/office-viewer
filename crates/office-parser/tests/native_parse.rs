use std::io::{Cursor, Write};

use office_parser::{DocumentModel, ParseErrorCode};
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

#[test]
fn docx_embedded_data_budget_is_reported_separately_from_a_broken_file() {
    let mut package = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = FileOptions::<()>::default().compression_method(zip::CompressionMethod::Deflated);
    let relationship_namespace = "http://schemas.openxmlformats.org/package/2006/relationships";
    let office_relationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let mut relationships = format!(r#"<Relationships xmlns="{relationship_namespace}">"#);
    let mut objects = String::new();
    for index in 0..4u8 {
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
    let bytes = package.finish().expect("valid OPC ZIP").into_inner();

    let error = office_parser::parse_document_bytes(&bytes, "large-ole.docx")
        .expect_err("52 MiB of unique attachments exceeds the aggregate quota");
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
        Some("OFFICE_NATIVE_EMBED_LIMIT: attachment files exceed 50 MiB")
    );

    let damaged = office_parser::parse_document_bytes(&bytes[..128], "broken.docx")
        .expect_err("truncation removes the ZIP central directory");
    assert!(
        matches!(damaged.error.code, ParseErrorCode::InvalidOfficeFile),
        "an actually broken DOCX retains the invalid-file diagnostic: {damaged:?}"
    );
}
