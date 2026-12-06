//! Bounded native SmartArt OPC reader. Typed relIds, current part content and
//! current resources are authoritative before any optional author restoration.
use office_io_common::{
    conditional_format_xml::{self as xml, Element},
    document_custom_xml as opc,
    sheet_shape::Resource,
    smart_art_instructions::{invalid, limit},
    smart_art_native as native,
};
use serde_json::Value;
use std::{
    collections::{BTreeMap, BTreeSet},
    io::{Read, Seek},
};
use zip::ZipArchive;

pub(crate) struct ParsedDiagram {
    pub(crate) smart_art: Value,
    pub(crate) source: native::NativeSource,
    pub(crate) resources: Vec<Resource>,
    pub(crate) unmapped: Vec<String>,
}
const TYPE_NS: &str = "http://schemas.openxmlformats.org/package/2006/content-types";
const STRICT_TYPE_NS: &str = "http://purl.oclc.org/ooxml/package/content-types";
fn bytes<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    path: &str,
    maximum: usize,
) -> Result<Vec<u8>, String> {
    let file = archive
        .by_name(path)
        .map_err(|e| invalid(&format!("missing related part {path}: {e}")))?;
    if file.size() > maximum as u64 {
        return Err(limit("diagram part exceeds byte budget"));
    }
    let mut bytes = Vec::new();
    file.take(maximum as u64 + 1)
        .read_to_end(&mut bytes)
        .map_err(|e| invalid(&e.to_string()))?;
    if bytes.len() > maximum {
        return Err(limit("diagram part exceeds byte budget"));
    }
    Ok(bytes)
}
fn text<R: Read + Seek>(archive: &mut ZipArchive<R>, path: &str) -> Result<String, String> {
    opc::decode_xml_text(&bytes(archive, path, 16 * 1024 * 1024)?, 16 * 1024 * 1024)
        .map(|value| value.0)
}
fn relations<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    owner: &str,
) -> Result<Vec<opc::CustomXmlRelationship>, String> {
    let path = opc::relationship_part(owner);
    let exists = match archive.by_name(&path) {
        Ok(_) => true,
        Err(zip::result::ZipError::FileNotFound) => false,
        Err(e) => return Err(invalid(&e.to_string())),
    };
    if !exists {
        return Ok(Vec::new());
    }
    opc::relationships(&text(archive, &path)?)
}
fn content_types<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
) -> Result<(BTreeMap<String, String>, BTreeMap<String, String>), String> {
    let root = xml::parse(&text(archive, "[Content_Types].xml")?)?;
    if root.name != "Types" || !matches!(root.namespace.as_str(), TYPE_NS | STRICT_TYPE_NS) {
        return Err(invalid("invalid package content-types root"));
    }
    let mut defaults = BTreeMap::new();
    let mut overrides = BTreeMap::new();
    for node in &root.children {
        if node.namespace != root.namespace {
            continue;
        }
        let mime = node
            .attribute_ns("", "ContentType")
            .filter(|mime| opc::valid_content_type(mime))
            .ok_or_else(|| invalid("invalid diagram content type"))?;
        match node.name.as_str() {
            "Default" => {
                let extension = node
                    .attribute_ns("", "Extension")
                    .filter(|v| !v.is_empty())
                    .ok_or_else(|| invalid("missing extension content type"))?;
                if defaults
                    .insert(extension.to_ascii_lowercase(), mime.into())
                    .is_some()
                {
                    return Err(invalid("duplicate extension content type"));
                }
            }
            "Override" => {
                let path = node
                    .attribute_ns("", "PartName")
                    .ok_or_else(|| invalid("missing part content type"))?;
                let path = opc::resolve_target("", path)?;
                if overrides
                    .insert(path.to_ascii_lowercase(), mime.into())
                    .is_some()
                {
                    return Err(invalid("duplicate part content type"));
                }
            }
            _ => return Err(invalid("unknown package content-type declaration")),
        }
    }
    Ok((defaults, overrides))
}
fn mime<'a>(
    path: &str,
    types: &'a (BTreeMap<String, String>, BTreeMap<String, String>),
) -> Result<&'a str, String> {
    types
        .1
        .get(&path.to_ascii_lowercase())
        .or_else(|| {
            path.rsplit('.')
                .next()
                .and_then(|extension| types.0.get(&extension.to_ascii_lowercase()))
        })
        .map(String::as_str)
        .ok_or_else(|| invalid("related diagram part is missing a content type"))
}
fn relationship<'a>(
    rels: &'a [opc::CustomXmlRelationship],
    id: &str,
    kind: &str,
) -> Result<&'a opc::CustomXmlRelationship, String> {
    let relation = rels
        .iter()
        .find(|relation| relation.id == id)
        .ok_or_else(|| invalid("diagram relIds references a missing relationship"))?;
    if relation.external || !opc::relationship_is(&relation.kind, kind) {
        return Err(invalid(
            "diagram relIds relationship has the wrong type or an external target",
        ));
    }
    Ok(relation)
}
fn used(node: &Element, ids: &mut BTreeSet<String>) {
    for (name, value) in &node.attrs {
        if node.attribute_namespaces.get(name).is_some_and(|ns| {
            ns == office_io_common::sheet_shape::REL_NS
                || ns == "http://purl.oclc.org/ooxml/officeDocument/relationships"
        }) {
            ids.insert(value.clone());
        }
    }
    for child in &node.children {
        used(child, ids);
    }
}
fn resources<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    owner: &str,
    root: &Element,
    rels: &[opc::CustomXmlRelationship],
    types: &(BTreeMap<String, String>, BTreeMap<String, String>),
) -> Result<Vec<Resource>, String> {
    let mut ids = BTreeSet::new();
    used(root, &mut ids);
    if ids.len() > 10000 {
        return Err(limit("diagram relationships exceed 10000"));
    }
    let mut resources = Vec::new();
    let mut total = 0usize;
    for id in ids {
        let relation = rels
            .iter()
            .find(|relation| relation.id == id)
            .ok_or_else(|| invalid("diagram contains a missing resource relationship"))?;
        let kind = if opc::relationship_is(&relation.kind, "image") {
            "image"
        } else if opc::relationship_is(&relation.kind, "hyperlink") {
            "hyperlink"
        } else {
            return Err(invalid(
                "diagram resource requires an additional typed adapter",
            ));
        };
        if relation.external {
            if kind == "image"
                && !relation.target.starts_with("https://")
                && !relation.target.starts_with("http://")
            {
                return Err(invalid("linked diagram image requires an HTTP target"));
            }
            resources.push(Resource {
                id,
                kind: kind.into(),
                target: Some(relation.target.clone()),
                mime_type: None,
                data_base64: None,
            });
            continue;
        }
        if kind != "image" {
            return Err(invalid(
                "internal diagram hyperlink requires a location adapter",
            ));
        }
        let path = opc::resolve_target(owner, &relation.target)?;
        let mime = mime(&path, types)?;
        if !mime.starts_with("image/") {
            return Err(invalid(
                "diagram image relationship points to a non-image part",
            ));
        }
        let value = bytes(archive, &path, 8 * 1024 * 1024)?;
        total = total.saturating_add(value.len());
        if total > 32 * 1024 * 1024 {
            return Err(limit("diagram media exceeds 32 MiB"));
        }
        resources.push(Resource {
            id,
            kind: kind.into(),
            target: None,
            mime_type: Some(mime.into()),
            data_base64: Some(opc::encode_resource(&value)),
        });
    }
    Ok(resources)
}
fn part<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    path: &str,
    expected_mime: &str,
    types: &(BTreeMap<String, String>, BTreeMap<String, String>),
) -> Result<native::DiagramPart, String> {
    if !mime(path, types)?.eq_ignore_ascii_case(expected_mime) {
        return Err(invalid(
            "diagram typed relationship has a mismatched part content type",
        ));
    }
    let source = text(archive, path)?;
    let root = xml::parse(&source)?;
    let rels = relations(archive, path)?;
    let resources = resources(archive, path, &root, &rels, types)?;
    Ok(native::DiagramPart {
        xml: source,
        resources,
    })
}
pub(crate) fn parts<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    owner: &str,
    graphic_data: &Element,
) -> Result<Option<(native::DiagramParts, native::RelationshipIds)>, String> {
    let Some(ids) = native::RelationshipIds::from_graphic_data(graphic_data)? else {
        return Ok(None);
    };
    let owner = opc::canonical_part_name(owner)?;
    let rels = relations(archive, &owner)?;
    let types = content_types(archive)?;
    let path =
        |id: &str, kind: &str| opc::resolve_target(&owner, &relationship(&rels, id, kind)?.target);
    let data_path = path(&ids.data, "diagramData")?;
    let layout_path = path(&ids.layout, "diagramLayout")?;
    let style_path = path(&ids.quick_style, "diagramQuickStyle")?;
    let colors_path = path(&ids.colors, "diagramColors")?;
    let data = part(archive, &data_path, native::DATA_CONTENT_TYPE, &types)?;
    let data_root = xml::parse(&data.xml)?;
    let drawing = if let Some(cache_id) = native::cache_relationship_id(&data_root)? {
        let data_rels = relations(archive, &data_path)?;
        let (base, relation) =
            if let Some(relation) = data_rels.iter().find(|relation| relation.id == cache_id) {
                (data_path.as_str(), relation)
            } else {
                (
                    owner.as_str(),
                    rels.iter()
                        .find(|relation| relation.id == cache_id)
                        .ok_or_else(|| {
                            invalid("diagram cache relation is missing from its native owners")
                        })?,
                )
            };
        if relation.external || relation.kind != native::DRAWING_REL {
            return Err(invalid("diagram cache relation has an invalid type/target"));
        }
        let path = opc::resolve_target(base, &relation.target)?;
        Some(part(archive, &path, native::DRAWING_CONTENT_TYPE, &types)?)
    } else {
        None
    };
    let parts = native::DiagramParts {
        data,
        layout: part(archive, &layout_path, native::LAYOUT_CONTENT_TYPE, &types)?,
        quick_style: part(archive, &style_path, native::STYLE_CONTENT_TYPE, &types)?,
        colors: part(archive, &colors_path, native::COLORS_CONTENT_TYPE, &types)?,
        drawing,
    };
    parts.validate()?;
    Ok(Some((parts, ids)))
}
pub(crate) fn read<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    owner: &str,
    graphic_data: &Element,
    viewport: (f64, f64),
    theme_xml: Option<String>,
) -> Result<Option<ParsedDiagram>, String> {
    let Some((parts, ids)) = parts(archive, owner, graphic_data)? else {
        return Ok(None);
    };
    let resources = parts.proof_resources(&ids)?;
    let parsed = native::read(parts, viewport, theme_xml)?;
    Ok(Some(ParsedDiagram {
        smart_art: parsed.smart_art,
        source: parsed.source,
        resources,
        unmapped: parsed.unmapped,
    }))
}
