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
const DRAWING_2014: &str = "http://schemas.microsoft.com/office/drawing/2014/main";
const CREATION_ID_EXTENSION: &str = "{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}";
const V1_TILE_RELATIONSHIP_ID: &str = "rIdWatermarkTile";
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

fn child_ns_mut<'a>(node: &'a mut Element, namespace: &str, name: &str) -> Option<&'a mut Element> {
    node.children.iter_mut().find(|child| child.is(namespace, name))
}

fn is_watermark(shape: &Element) -> bool {
    shape.is(contract::DRAWING_NS, "sp")
        && child_ns(shape, contract::DRAWING_NS, "nvSpPr")
            .and_then(|node| child_ns(node, contract::DRAWING_NS, "cNvPr"))
            .and_then(|properties| properties.attribute_ns("", "name")) == Some(contract::SHAPE_NAME)
}

fn only_attributes(node: &Element, allowed: &[&str]) -> bool {
    node.attrs.keys().all(|key| key == "xmlns" || key.starts_with("xmlns:") || allowed.contains(&key.as_str()))
}

fn guid(value: &str) -> bool {
    let Some(value) = value.strip_prefix('{').and_then(|value| value.strip_suffix('}')) else { return false; };
    let mut groups = value.split('-');
    [8, 4, 4, 4, 12].into_iter().all(|length| {
        groups.next().is_some_and(|group| group.len() == length && group.bytes().all(|byte| byte.is_ascii_hexdigit()))
    }) && groups.next().is_none()
}

fn excel_creation_id_list(list: &Element) -> bool {
    let [extension] = list.children.as_slice() else { return false; };
    let [creation_id] = extension.children.as_slice() else { return false; };
    list.is(DRAWING_MAIN, "extLst") && only_attributes(list, &[]) && list.text.trim().is_empty()
        && extension.is(DRAWING_MAIN, "ext") && only_attributes(extension, &["uri"]) && extension.text.trim().is_empty()
        && extension.attribute_ns("", "uri") == Some(CREATION_ID_EXTENSION)
        && creation_id.is(DRAWING_2014, "creationId") && only_attributes(creation_id, &["id"])
        && creation_id.children.is_empty() && creation_id.text.trim().is_empty()
        && creation_id.attribute_ns("", "id").is_some_and(guid)
}

fn native_image_relationship(drawing: &mut Element, projection: &contract::WatermarkProjection) -> Result<String, String> {
    let mut anchors = drawing.children.iter_mut().filter(|anchor| anchor.children.iter().any(is_watermark));
    let anchor = anchors.next().filter(|anchor| anchor.is(contract::DRAWING_NS, "absoluteAnchor"))
        .ok_or_else(|| invalid("missing absolute watermark anchor"))?;
    if anchors.next().is_some() { return Err(invalid("duplicate native watermark anchors")); }
    let mut shapes = anchor.children.iter_mut().filter(|shape| is_watermark(shape));
    let shape = shapes.next().ok_or_else(|| invalid("missing native watermark shape"))?;
    if shapes.next().is_some() { return Err(invalid("duplicate native watermark shapes")); }

    // Excel can reassign shape and relationship IDs and add non-visual
    // metadata on resave. Reconstruct the v1 writer's fingerprint without
    // changing the relationship used to check the actual embedded image.
    for attribute in ["macro", "textlink"] {
        if shape.attribute_ns("", attribute) == Some("") { shape.remove_attr(attribute); }
    }
    let properties = child_ns_mut(shape, contract::DRAWING_NS, "nvSpPr")
        .and_then(|node| child_ns_mut(node, contract::DRAWING_NS, "cNvPr"))
        .ok_or_else(|| invalid("missing watermark non-visual properties"))?;
    if !properties.attribute_ns("", "id").and_then(|value| value.parse::<u32>().ok()).is_some_and(|id| id > 0) {
        return Err(invalid("invalid native watermark shape ID"));
    }
    properties.set_attr("id", projection.shape_id.to_string());
    if matches!(properties.children.as_slice(), [list] if excel_creation_id_list(list)) {
        properties.replace_children(excel_creation_id_list, Vec::new());
    }
    let blip = child_ns_mut(shape, contract::DRAWING_NS, "spPr")
        .and_then(|properties| child_ns_mut(properties, DRAWING_MAIN, "blipFill"))
        .and_then(|fill| child_ns_mut(fill, DRAWING_MAIN, "blip"))
        .ok_or_else(|| invalid("missing watermark bitmap"))?;
    let mut embeds = blip.attrs.keys().filter(|key| {
        key.rsplit(':').next() == Some("embed")
            && matches!(blip.attribute_namespaces.get(*key).map(String::as_str), Some(REL_NS | STRICT_REL_NS))
    });
    let key = embeds.next().cloned().ok_or_else(|| invalid("missing watermark bitmap relationship ID"))?;
    if embeds.next().is_some() { return Err(invalid("duplicate watermark bitmap relationship IDs")); }
    let image_id = blip.attrs.insert(key, V1_TILE_RELATIONSHIP_ID.into())
        .ok_or_else(|| invalid("missing watermark bitmap relationship ID"))?;
    if anchor.fingerprint() != projection.fingerprint {
        return Err(invalid("native watermark geometry or fill changed; stale author configuration was not applied"));
    }
    Ok(image_id)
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
        let mut drawing = xml::parse(&xlsx_parts::required_xml_part(&mut archive, &drawing_path)?)?;
        if !drawing.is(contract::DRAWING_NS, "wsDr") { return Err(invalid("invalid native drawing root")); }
        let image_id = native_image_relationship(&mut drawing, projection)?;
        let image_path = relationship(&mut archive, &drawing_path, &image_id, "image")?;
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
