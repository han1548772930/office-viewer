//! Resolve native workbook external-reference parts, without opening their targets.

use std::io::Cursor;

use office_io_common::sheet_external_links::{self, ExternalLinks, ExternalRelationship};
use zip::ZipArchive;

use crate::xlsx_parts;

pub(crate) fn read(bytes: &[u8]) -> Result<Option<ExternalLinks>, String> {
    let mut zip = ZipArchive::new(Cursor::new(bytes)).map_err(|error| error.to_string())?;
    let workbook = xlsx_parts::workbook_parts(&mut zip)?.workbook_path;
    let xml = xlsx_parts::required_xml_part(&mut zip, &workbook)?;
    let (update_mode, order) = sheet_external_links::read_declarations(&xml)?;
    if update_mode.is_none() && order.is_empty() {
        return Ok(None);
    }
    let relations = xlsx_parts::relationships(&xlsx_parts::required_xml_part(
        &mut zip,
        &xlsx_parts::relationship_part_path(&workbook),
    )?)?;
    let mut result = ExternalLinks::default();
    result.update_mode = update_mode;
    let mut bytes_used: usize = 0;
    for id in order {
        let relation = relations
            .iter()
            .find(|rel| rel.id == id && rel.kind == "externalLink" && !rel.external)
            .ok_or("Missing internal workbook externalLink relationship")?;
        let path = xlsx_parts::resolve_target(&workbook, &relation.target)
            .ok_or("Invalid external link part path")?;
        let xml = xlsx_parts::required_xml_part(&mut zip, &path)?;
        bytes_used = bytes_used.saturating_add(xml.len());
        if bytes_used > sheet_external_links::MAX_LINK_BYTES {
            return Err("Workbook link data exceeds the package budget".into());
        }
        let mut part = sheet_external_links::read_link(&xml)?;
        let rel_path = xlsx_parts::relationship_part_path(&path);
        if zip.file_names().any(|name| name == rel_path) {
            let rel_xml = xlsx_parts::required_xml_part(&mut zip, &rel_path)?;
            bytes_used = bytes_used.saturating_add(rel_xml.len());
            if bytes_used > sheet_external_links::MAX_LINK_BYTES {
                return Err("Workbook link relationships exceed the package budget".into());
            }
            for rel in xlsx_parts::relationships(&rel_xml)? {
                if !rel.external {
                    return Err(
                        "External link part contains an unsupported internal resource relationship"
                            .into(),
                    );
                }
                part.relationships.push(ExternalRelationship::new(
                    rel.id,
                    rel.type_uri,
                    rel.target,
                ));
            }
        }
        result.links.push(part);
    }
    result.validate()?;
    Ok(Some(result))
}
