//! Resolve native workbook external-reference parts, without opening their targets.

use std::io::Cursor;

use office_io_common::sheet_external_links::{self, ExternalLinks, ExternalRelationship};
use zip::ZipArchive;

use crate::xlsx_parts;
use crate::sheet_defined_name_attributes::NameAttributes;

pub(crate) fn read(bytes: &[u8]) -> Result<(Option<ExternalLinks>, NameAttributes), String> {
    let mut zip = ZipArchive::new(Cursor::new(bytes)).map_err(|error| error.to_string())?;
    let parts = xlsx_parts::workbook_parts(&mut zip)?;
    let workbook = &parts.workbook_path;
    let xml = xlsx_parts::required_xml_part(&mut zip, workbook)?;
    let attributes = NameAttributes::read(&xml, &parts)?;
    let (update_mode, order) = sheet_external_links::read_declarations(&xml)?;
    if update_mode.is_none() && order.is_empty() {
        return Ok((None, attributes));
    }
    let relations = xlsx_parts::relationships(&xlsx_parts::required_xml_part(
        &mut zip,
        &xlsx_parts::relationship_part_path(workbook),
    )?)?;
    let mut result = ExternalLinks::default();
    result.update_mode = update_mode;
    let mut bytes_used: usize = 0;
    for id in order {
        let relation = relations
            .iter()
            .find(|rel| rel.id == id && rel.kind == "externalLink" && !rel.external)
            .ok_or("Missing internal workbook externalLink relationship")?;
        let path = xlsx_parts::resolve_target(workbook, &relation.target)
            .ok_or("Invalid external link part path")?;
        let bytes_left = sheet_external_links::MAX_LINK_BYTES.saturating_sub(bytes_used);
        let max_part = bytes_left.min(sheet_external_links::MAX_LINK_PART_BYTES) as u64;
        let xml = xlsx_parts::required_xml_part_bounded(&mut zip, &path, max_part)?;
        bytes_used = bytes_used.saturating_add(xml.len());
        if bytes_used > sheet_external_links::MAX_LINK_BYTES {
            return Err("Workbook link data exceeds the package budget".into());
        }
        let mut part = sheet_external_links::read_link(&xml)?;
        let rel_path = xlsx_parts::relationship_part_path(&path);
        if zip.index_for_name(&rel_path).is_some() {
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
    Ok((Some(result), attributes))
}

#[cfg(test)]
mod tests {
    use std::io::{Cursor, Read};

    use serde_json::json;

    #[test]
    fn xlsx_external_link_order_cache_formula_and_target_survive_reopen() {
        let path_kind = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath";
        let link = |target: &str, label: &str, value: &str| json!({
            "relationshipId":"rIdSource", "relationships":[{"id":"rIdSource","kind":path_kind,"target":target}],
            "sheetNames":[label],"definedNames":[{"name":"Amount","refersTo":"$A$1","sheetId":0}],
            "sheets":[{"sheetId":0,"cells":[{"row":0,"col":0,"kind":"n","value":value},
                {"row":1,"col":0,"kind":"e","value":"#N/A"},{"row":1,"col":1,"kind":"b","value":"1"}]}]
        });
        let catalog = json!({"updateMode":"never","links":[link("../data/B.xlsx", "Source B", "99"),
            link("../data/A%20%C3%A9.xlsx", "Source A", "15.5")]});
        let (bytes, _) = office_writer::export_xlsx_bytes(&json!({"kind":"workbook","name":"Linked",
            "externalLinks": catalog, "sheets":[{"id":"live","name":"Live","cells":{
                "A1":{"value":15.5,"dataType":"formula","cachedDataType":"number","formula":"='[2]Source A'!A1"}
            }}]}).to_string()).expect("write workbook with native links");
        let mut zip = zip::ZipArchive::new(Cursor::new(&bytes)).expect("open XLSX package");
        let mut relationships = String::new();
        zip.by_name("xl/externalLinks/_rels/externalLink2.xml.rels").expect("native relationships")
            .read_to_string(&mut relationships).expect("relationship XML");
        assert!(relationships.contains("TargetMode=\"External\""), "link targets are not internal parts");
        assert!(relationships.contains("../data/A%20%C3%A9.xlsx"), "the source path remains encoded");
        let value = serde_json::to_value(crate::parser::parse_office_bytes(&bytes, "linked.xlsx").expect("reopen native XLSX"))
            .expect("serialized workbook");
        let data = &value["payload"]["data"];
        assert_eq!(data["externalLinks"], catalog, "native order and cached values are authoritative");
        assert_eq!(data["sheets"][0]["cells"][0]["formula"], "'[2]Source A'!A1",
            "the raw XLSX expression retains its second external-link slot");
        assert_eq!(data["sheets"][0]["cells"][0]["value"], 15.5);
    }
}
