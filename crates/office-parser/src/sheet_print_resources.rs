//! Current VML header/footer drawing and its image relationships, retained as
//! native resources until a Canvas semantics adapter can render them.
use std::io::{Cursor, Read};
use std::collections::BTreeMap;
use zip::ZipArchive;
use office_io_common::{sheet_print as contract, document_custom_xml as opc, conditional_format_xml as xml};
use crate::xlsx_parts;

fn invalid(detail: &str) -> String { format!("SHEET_PRINT_SOURCE_INVALID: {detail}") }
fn bytes(archive: &mut ZipArchive<Cursor<&[u8]>>,path: &str) -> Result<Vec<u8>,String> {
    let file = archive.by_name(path).map_err(|e| invalid(&e.to_string()))?;
    if file.size() > opc::MAX_PART_BYTES as u64 { return Err("SHEET_PRINT_LIMIT: native header resource exceeds 8 MiB".into()); }
    let mut bytes = Vec::new(); file.take(opc::MAX_PART_BYTES as u64 + 1).read_to_end(&mut bytes).map_err(|e| invalid(&e.to_string()))?;
    if bytes.len() > opc::MAX_PART_BYTES { return Err("SHEET_PRINT_LIMIT: native header resource exceeds 8 MiB".into()); } Ok(bytes)
}
fn types(archive: &mut ZipArchive<Cursor<&[u8]>>) -> Result<(BTreeMap<String,String>,BTreeMap<String,String>),String> {
    let text = xlsx_parts::required_xml_part(archive,"[Content_Types].xml")?; let root = xml::parse(&text)?;
    if !root.is("http://schemas.openxmlformats.org/package/2006/content-types","Types") { return Err(invalid("invalid package content types")); }
    let mut defaults = BTreeMap::new(); let mut overrides = BTreeMap::new();
    for child in &root.children {
        let kind = child.attribute_ns("","ContentType").ok_or_else(|| invalid("missing content type"))?;
        if child.is(&root.namespace,"Override") {
            let path = child.attribute_ns("","PartName").and_then(|name| xlsx_parts::resolve_target("",name)).ok_or_else(|| invalid("invalid content type override path"))?;
            if overrides.insert(path.to_ascii_lowercase(),kind.into()).is_some() { return Err(invalid("duplicate content type override")); }
        } else if child.is(&root.namespace,"Default") {
            let extension = child.attribute_ns("","Extension").ok_or_else(|| invalid("missing content type extension"))?;
            if defaults.insert(extension.to_ascii_lowercase(),kind.into()).is_some() { return Err(invalid("duplicate default content type")); }
        }
    } Ok((defaults,overrides))
}
pub(super) fn read_header_footer(archive: &mut ZipArchive<Cursor<&[u8]>>,owner: &str,native: &contract::NativePrint,node_name: &str) -> Result<Option<contract::HeaderFooterDrawing>,String> {
    let Some(node) = native.node(node_name)? else { return Ok(None); };
    let id = node.attribute_ns(contract::REL_NAMESPACE,"id").or_else(|| node.attribute_ns(contract::STRICT_REL_NAMESPACE,"id")).ok_or_else(|| invalid("native header drawing has no relationship"))?;
    let relations = xlsx_parts::relationships(&xlsx_parts::required_xml_part(archive,&xlsx_parts::relationship_part_path(owner))?)?;
    let relation = relations.iter().find(|relation| relation.id == id).ok_or_else(|| invalid("missing native header drawing relationship"))?;
    let kind = if node_name == "legacyDrawingHF" {"vmlDrawing"} else {"drawing"};
    if relation.external || relation.kind != kind { return Err(invalid("native header drawing must be an internal typed drawing relationship")); }
    let path = xlsx_parts::resolve_target(owner,&relation.target).ok_or_else(|| invalid("native header drawing escapes its package"))?;
    let (text,_,_) = opc::decode_xml_text(&bytes(archive,&path)?,opc::MAX_PART_BYTES)?;
    let text = opc::normalize_xml_encoding(text);
    let relationships_path = xlsx_parts::relationship_part_path(&path);
    let relations = match archive.by_name(&relationships_path) {
        Ok(_) => Some(()), Err(zip::result::ZipError::FileNotFound) => None, Err(error) => return Err(invalid(&error.to_string())),
    };
    let relations = if relations.is_some() { xlsx_parts::relationships(&xlsx_parts::required_xml_part(archive,&relationships_path)?)? } else { Vec::new() };
    let (defaults,overrides) = types(archive)?;
    let mut images = Vec::new(); let mut retained = text.len();
    for relation in relations {
        if relation.kind != "image" { return Err(invalid("native header drawing has an unsupported non-image relationship; its source must not be discarded")); }
        if relation.external {
            images.push(contract::HeaderFooterImage {relationship_id:relation.id,extension:"bin".into(),content_type:String::new(),data_base64:String::new(),
                fingerprint:office_io_common::sheet_watermark::media_fingerprint(relation.target.as_bytes()),external_target:Some(relation.target)});
        } else {
            let target = xlsx_parts::resolve_target(&path,&relation.target).ok_or_else(|| invalid("native header image escapes the package"))?;
            let extension = target.rsplit_once('.').map(|(_,ext)| ext.to_ascii_lowercase()).filter(|ext| !ext.is_empty() && ext.len() <= 16 && ext.bytes().all(|b| b.is_ascii_alphanumeric())).unwrap_or_else(|| "bin".into());
            let kind = overrides.get(&target.to_ascii_lowercase()).or_else(|| defaults.get(&extension)).filter(|kind| kind.starts_with("image/")).ok_or_else(|| invalid("native header image has no valid image content type"))?.clone();
            let data = bytes(archive,&target)?; let encoded = opc::encode_resource(&data); retained = retained.saturating_add(encoded.len());
            if retained > contract::MAX_NATIVE_BYTES { return Err("SHEET_PRINT_LIMIT: native header drawing resources exceed 16 MiB".into()); }
            images.push(contract::HeaderFooterImage {relationship_id:relation.id,extension,content_type:kind,data_base64:encoded,fingerprint:office_io_common::sheet_watermark::media_fingerprint(&data),external_target:None});
        }
    }
    let source = contract::HeaderFooterDrawing {relationship_id:id.into(),drawing_xml:text,images}; source.validate()?;
    if source.is_drawingml()? != (node_name == "drawingHF") { return Err(invalid("native header drawing format disagrees with the worksheet relationship owner")); }
    Ok(Some(source))
}
