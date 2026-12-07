//! Resolve XLSX catalog XFs through the same rxls reader used for live cells.

use std::collections::BTreeSet;
use std::fmt::Write as _;
use std::io::{Cursor, Write as _};
use zip::ZipWriter;
use zip::write::SimpleFileOptions;

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELATION: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_RELATION: &str = "http://schemas.openxmlformats.org/package/2006/relationships";

pub(crate) fn style_package(
    styles: &str,
    theme: Option<&str>,
    ids: &BTreeSet<u16>,
) -> std::io::Result<Vec<u8>> {
    let mut cells = format!("<worksheet xmlns=\"{MAIN}\"><sheetData>");
    for (index, id) in ids.iter().enumerate() {
        let row = index + 1;
        write!(
            cells,
            "<row r=\"{row}\"><c r=\"A{row}\" s=\"{id}\"><v>1</v></c></row>"
        )
        .map_err(std::io::Error::other)?;
    }
    cells.push_str("</sheetData></worksheet>");
    let workbook = format!(
        "<workbook xmlns=\"{MAIN}\" xmlns:r=\"{RELATION}\"><sheets><sheet name=\"Styles\" sheetId=\"1\" r:id=\"sheet\"/></sheets></workbook>"
    );
    let root_rel = format!(
        "<Relationships xmlns=\"{PACKAGE_RELATION}\"><Relationship Id=\"book\" Type=\"{RELATION}/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>"
    );
    let mut book_rel = format!(
        "<Relationships xmlns=\"{PACKAGE_RELATION}\"><Relationship Id=\"sheet\" Type=\"{RELATION}/worksheet\" Target=\"worksheets/sheet1.xml\"/><Relationship Id=\"styles\" Type=\"{RELATION}/styles\" Target=\"styles.xml\"/>"
    );
    if theme.is_some() {
        write!(
            book_rel,
            "<Relationship Id=\"theme\" Type=\"{RELATION}/theme\" Target=\"theme/theme1.xml\"/>"
        )
        .map_err(std::io::Error::other)?;
    }
    book_rel.push_str("</Relationships>");
    let content_types = concat!(
        r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">"#,
        r#"<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>"#,
        r#"<Default Extension="xml" ContentType="application/xml"/>"#,
        r#"<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>"#,
        "</Types>",
    );
    let mut archive = ZipWriter::new(Cursor::new(Vec::new()));
    let mut part = |name: &str, contents: &str| -> std::io::Result<()> {
        archive.start_file(name, SimpleFileOptions::default())?;
        archive.write_all(contents.as_bytes())
    };
    part("[Content_Types].xml", content_types)?;
    part("_rels/.rels", &root_rel)?;
    part("xl/workbook.xml", &workbook)?;
    part("xl/_rels/workbook.xml.rels", &book_rel)?;
    part("xl/worksheets/sheet1.xml", &cells)?;
    part("xl/styles.xml", styles)?;
    if let Some(theme) = theme {
        part("xl/theme/theme1.xml", theme)?;
    }
    Ok(archive.finish()?.into_inner())
}
