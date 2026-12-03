//! Restore editable watermark author data only after observing its actual
//! worksheet/drawing/media relationships and current native projection.
use std::io::{Cursor, Read};
use std::collections::BTreeMap;
use zip::ZipArchive;
use office_io_common::{conditional_format_xml::{self as xml, Element}, sheet_watermark as contract};
use crate::{model::WorkbookPayload, xlsx_parts::{self, WorkbookParts}};

const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const STRICT_REL_NS: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";
const DRAWING_MAIN: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
fn invalid(message: &str) -> String { format!("SHEET_WATERMARK_SOURCE_INVALID: {message}") }

fn relationship(archive: &mut ZipArchive<Cursor<&[u8]>>, owner: &str, id: &str, kind: &str) -> Result<String, String> {
    let path = xlsx_parts::relationship_part_path(owner);
    let text = xlsx_parts::required_xml_part(archive, &path)?;
    let relations = xlsx_parts::relationships(&text)?;
    let relation = relations.iter().find(|relation| relation.id == id).ok_or_else(|| invalid("missing drawing or image relationship"))?;
    if relation.external || relation.kind != kind { return Err(invalid("watermark native resource must be an internal typed relationship")); }
    xlsx_parts::resolve_target(owner, &relation.target).ok_or_else(|| invalid("watermark relationship escapes the package"))
}
fn relation_id<'a>(node: &'a Element, name: &str) -> Result<&'a str, String> {
    node.attribute_ns(REL_NS, name).or_else(|| node.attribute_ns(STRICT_REL_NS, name)).ok_or_else(|| invalid("missing relationship ID"))
}
fn child_ns<'a>(node: &'a Element, namespace: &str, name: &str) -> Option<&'a Element> {
    node.children.iter().find(|child| child.is(namespace, name))
}
fn read_source(archive: &mut ZipArchive<Cursor<&[u8]>>, parts: &WorkbookParts) -> Result<Option<contract::WatermarkSource>, String> {
    let mut found = None; let mut total = 0usize;
    for path in &parts.custom_xml {
        let mut file = archive.by_name(path).map_err(|error| invalid(&error.to_string()))?;
        if file.size() > contract::MAX_SOURCE_BYTES as u64 {
            let mut prefix = vec![0; 4096]; let length = file.read(&mut prefix).map_err(|error| invalid(&error.to_string()))?;
            if String::from_utf8_lossy(&prefix[..length]).contains(contract::NAMESPACE) || path == contract::PART_NAME { return Err("SHEET_WATERMARK_LIMIT: author source exceeds 32 MiB".into()); }
            continue;
        }
        let mut bytes = Vec::new(); file.take(contract::MAX_SOURCE_BYTES as u64 + 1).read_to_end(&mut bytes).map_err(|error| invalid(&error.to_string()))?;
        if bytes.len() > contract::MAX_SOURCE_BYTES { return Err("SHEET_WATERMARK_LIMIT: author source exceeds 32 MiB".into()); }
        total = total.saturating_add(bytes.len()); if total > 64 * 1024 * 1024 { return Err("SHEET_WATERMARK_LIMIT: custom source inspection exceeds 64 MiB".into()); }
        let text = office_io_common::document_custom_xml::decode_xml_text(&bytes, contract::MAX_SOURCE_BYTES)?;
        if !text.0.contains(contract::NAMESPACE) { continue; }
        let source = contract::WatermarkSource::from_xml(&text.0)?;
        if found.replace(source).is_some() { return Err(invalid("duplicate watermark sources")); }
    }
    Ok(found)
}

pub(crate) fn restore(bytes: &[u8], workbook: &mut WorkbookPayload) -> Result<(), String> {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).map_err(|error| invalid(&error.to_string()))?;
    let parts = xlsx_parts::workbook_parts(&mut archive)?;
    let Some(source) = read_source(&mut archive, &parts)? else { return Ok(()); };
    let sheets = parts.sheets.iter().chain(&parts.chart_sheets).map(|sheet| (sheet.office_sheet_id, sheet)).collect::<BTreeMap<_, _>>();
    let mut media_fingerprints = BTreeMap::<String, String>::new();
    let mut media_bytes = 0usize;
    let mut proven = 0usize;
    for projection in &source.projections {
        // Native deletion of an author worksheet does not delete the watermark
        // on the other admitted sheets. A reused native ID must still prove it.
        let Some(sheet) = sheets.get(&projection.office_sheet_id) else { continue; };
        let worksheet = xml::parse(&xlsx_parts::required_xml_part(&mut archive, &sheet.path)?)?;
        let drawings = worksheet.children.iter().filter(|node| node.is_main("drawing")).collect::<Vec<_>>();
        if drawings.len() != 1 { return Err(invalid("missing or duplicate worksheet drawing owner")); }
        let drawing_path = relationship(&mut archive, &sheet.path, relation_id(drawings[0], "id")?, "drawing")?;
        let drawing = xml::parse(&xlsx_parts::required_xml_part(&mut archive, &drawing_path)?)?;
        if !drawing.is(contract::DRAWING_NS, "wsDr") { return Err(invalid("invalid native drawing root")); }
        let anchors = drawing.children.iter().filter(|anchor| anchor.is(contract::DRAWING_NS, "absoluteAnchor") && anchor.children.iter()
            .filter(|node| node.is(contract::DRAWING_NS, "sp")).any(|shape| child_ns(shape, contract::DRAWING_NS, "nvSpPr").and_then(|node| child_ns(node, contract::DRAWING_NS, "cNvPr"))
                .is_some_and(|node| node.attribute_ns("", "id").and_then(|value| value.parse::<u32>().ok()) == Some(projection.shape_id)
                    && node.attribute_ns("", "name") == Some(contract::SHAPE_NAME)))).collect::<Vec<_>>();
        if anchors.len() != 1 || anchors[0].fingerprint() != projection.fingerprint { return Err(invalid("native watermark geometry or fill changed; stale author configuration was not applied")); }
        let blips = anchors[0].children.iter().filter_map(|shape| child_ns(shape, contract::DRAWING_NS, "spPr")).filter_map(|properties| child_ns(properties, DRAWING_MAIN, "blipFill"))
            .flat_map(|fill| fill.children.iter().filter(|node| node.is(DRAWING_MAIN, "blip"))).collect::<Vec<_>>();
        if blips.len() != 1 { return Err(invalid("missing or duplicate watermark bitmap")); }
        let image_path = relationship(&mut archive, &drawing_path, relation_id(blips[0], "embed")?, "image")?;
        if !media_fingerprints.contains_key(&image_path) {
            let file = archive.by_name(&image_path).map_err(|error| invalid(&error.to_string()))?;
            if file.size() > 8 * 1024 * 1024 { return Err("SHEET_WATERMARK_LIMIT: native tile exceeds 8 MiB".into()); }
            let mut image = Vec::new(); file.take(8 * 1024 * 1024 + 1).read_to_end(&mut image).map_err(|error| invalid(&error.to_string()))?;
            if image.len() > 8 * 1024 * 1024 { return Err("SHEET_WATERMARK_LIMIT: native tile exceeds 8 MiB".into()); }
            media_bytes = media_bytes.saturating_add(image.len());
            if media_bytes > 64 * 1024 * 1024 { return Err("SHEET_WATERMARK_LIMIT: distinct native tiles exceed 64 MiB".into()); }
            contract::png_dimensions(&image)?;
            media_fingerprints.insert(image_path.clone(), contract::media_fingerprint(&image));
        }
        if media_fingerprints.get(&image_path) != Some(&projection.media_fingerprint) { return Err(invalid("native watermark bitmap changed; stale author configuration was not applied")); }
        proven += 1;
    }
    if proven == 0 { return Err(invalid("no current native watermark projection proves the author source")); }
    workbook.watermark = Some(source.watermark);
    Ok(())
}
