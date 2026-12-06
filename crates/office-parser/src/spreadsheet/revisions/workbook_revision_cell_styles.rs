//! Resolve deleted-cell XFs through the existing XLSX reader. Revision logs
//! refer to styles in the workbook catalog even after all live cells using
//! those styles have been removed.

use std::collections::BTreeSet;
use std::fmt::Write as _;
use std::io::{Cursor, Write as _};

use office_io_common::workbook_revisions::WorkbookRevisions;
use zip::ZipWriter;
use zip::write::SimpleFileOptions;

pub(super) fn restore(source: &mut WorkbookRevisions) {
    let mut ids = BTreeSet::new();
    for entry in source.entries.iter().filter(|entry| entry.can_reject) {
        if let Some(axis) = &entry.row_column {
            ids.extend(axis.removed_cells.iter().filter_map(|cell| cell.style_id));
        }
        if let Some(styles) = &entry.cell_styles {
            ids.extend([styles.before, styles.after]);
        }
    }
    if ids.is_empty() {
        return;
    }
    if let Some(styles) = &source.styles_xml
        && let Ok(projection) = style_package(styles, source.theme_xml.as_deref(), &ids)
        && let Ok(workbook) = crate::workbook_reader::open(&projection)
        && let Some(sheet) = workbook.sheets.first()
    {
        for (row, id) in ids.into_iter().enumerate() {
            if let Some(style) = sheet
                .cell_style(row as u32, 0)
                .or_else(|| (id == 0).then(|| sheet.default_cell_style()).flatten())
                && let Ok(style) = serde_json::to_value(crate::parser::style_payload(style))
            {
                source.restored_styles.insert(id, style);
            }
        }
    }
    for entry in &mut source.entries {
        if let Some(styles) = &entry.cell_styles {
            entry.can_reject &= source.restored_styles.contains_key(&styles.before)
                && source.restored_styles.contains_key(&styles.after);
        }
        if let Some(change) = &entry.row_column {
            entry.can_reject &= change.removed_cells.iter().all(|cell| {
                cell.style_id
                    .is_none_or(|id| source.restored_styles.contains_key(&id))
            });
        }
    }
}

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELATION: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_RELATION: &str = "http://schemas.openxmlformats.org/package/2006/relationships";

fn style_package(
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
