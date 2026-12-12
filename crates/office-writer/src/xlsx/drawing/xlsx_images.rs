//! Worksheet images enter the same native drawing owner as charts and shapes.
use super::{SheetInput, WorkbookInput};
use crate::{ExportError, opc::Package};
use office_io_common::{
    conditional_format_xml::{self as xml, Element},
    sheet_image as contract, sheet_shape as shapes,
};
use serde_json::Value;
use std::collections::BTreeMap;
#[path = "xlsx_cell_images.rs"]
mod cell_images;
#[path = "xlsx_picture_links.rs"]
mod picture_links;
pub(super) fn prepare_cells(workbook: &mut WorkbookInput) -> Result<Vec<contract::CellBodyProjection>, ExportError> { cell_images::prepare(workbook) }
pub(super) fn validate(workbook: &WorkbookInput) -> Result<(), ExportError> {
    let mut count = 0usize;
    let mut bytes = 0usize;
    for sheet in &workbook.sheets {
        let mut ids = std::collections::BTreeSet::new();
        for image in &sheet.images {
            contract::validate(image).map_err(ExportError::invalid)?;
            count += 1;
            bytes = bytes.saturating_add(
                serde_json::to_vec(image)
                    .map_err(|error| ExportError::invalid(error.to_string()))?
                    .len(),
            );
            if !ids.insert(image["id"].as_str().unwrap()) {
                return Err(ExportError::invalid(
                    "SHEET_IMAGE_NATIVE_INVALID: duplicate image ID",
                ));
            }
        }
    }
    if count > shapes::MAX_SHAPES || bytes > shapes::MAX_BYTES {
        return Err(ExportError::invalid(
            "SHEET_IMAGE_NATIVE_LIMIT: image authors exceed count/byte budget",
        ));
    }
    Ok(())
}
pub(super) fn rewrite(node: &mut Element, mapping: &BTreeMap<String, String>) {
    let keys = node
        .attribute_namespaces
        .iter()
        .filter(|(_, namespace)| namespace.as_str() == shapes::REL_NS)
        .map(|(key, _)| key.clone())
        .collect::<Vec<_>>();
    for key in keys {
        if let Some(value) = node.attrs.get_mut(&key) {
            if let Some(next) = mapping.get(value) {
                *value = next.clone();
            }
        }
    }
    for child in &mut node.children {
        rewrite(child, mapping);
    }
}
pub(super) fn resources(
    package: &mut Package,
    path: &str,
    native_id: u32,
    resources: &mut [shapes::Resource],
) -> Result<BTreeMap<String, String>, ExportError> {
    let mut mapping = BTreeMap::new();
    for (index, resource) in resources.iter_mut().enumerate() {
        if resource.kind != "image" && resource.kind != "hyperlink" {
            return Err(ExportError::invalid(
                "SHEET_IMAGE_NATIVE_INVALID: image resource needs a typed adapter",
            ));
        }
        let relation = format!("rIdPicture{native_id}Resource{index}");
        if let Some(base64) = &resource.data_base64 {
            let mime = resource.mime_type.as_deref().ok_or_else(|| {
                ExportError::invalid("SHEET_IMAGE_NATIVE_INVALID: media has no MIME")
            })?;
            let extension = contract::mime_extension(mime).map_err(ExportError::invalid)?;
            let bytes = office_io_common::document_custom_xml::decode_resource(base64)
                .map_err(|error| ExportError::invalid(error.to_string()))?;
            if bytes.len() > 8 * 1024 * 1024 {
                return Err(ExportError::invalid(
                    "SHEET_IMAGE_NATIVE_LIMIT: media exceeds 8 MiB",
                ));
            }
            let file = format!(
                "picture{}Object{native_id}Resource{index}.{extension}",
                path.rsplit('/')
                    .next()
                    .unwrap_or("drawing")
                    .replace('.', "_")
            );
            package.add_binary(&format!("xl/media/{file}"), mime, bytes)?;
            package.add_relationship(
                Some(path),
                &relation,
                &format!("{}/image", shapes::REL_NS),
                &format!("../media/{file}"),
                false,
            )?;
        } else {
            package.add_relationship(
                Some(path),
                &relation,
                &format!("{}/{}", shapes::REL_NS, resource.kind),
                resource.target.as_deref().ok_or_else(|| {
                    ExportError::invalid(
                        "SHEET_IMAGE_NATIVE_INVALID: external resource has no target",
                    )
                })?,
                true,
            )?;
        }
        mapping.insert(resource.id.clone(), relation.clone());
        resource.id = relation;
    }
    Ok(mapping)
}
pub(super) fn write_sheet(
    sheet: &SheetInput,
    sheet_index: usize,
    first_id: u32,
    package: &mut Package,
    path: &str,
    source: &mut contract::Source,
) -> Result<String, ExportError> {
    let mut out = String::new();
    let axes = super::dimensions::prepare(sheet)?;
    let mut owners = BTreeMap::new();
    for body in &mut source.cell_bodies {
        if body.office_sheet_id == (sheet_index + 1) as u32 {
            owners.insert((body.row as u64, body.col as u64),
                (&mut body.native_ids, picture_links::picture_links(&body.author)));
        }
    }
    for (index, image) in sheet.images.iter().enumerate() {
        let native_id = first_id
            .checked_add(
                u32::try_from(index).map_err(|_| ExportError::invalid("picture ID overflow"))?,
            )
            .ok_or_else(|| ExportError::invalid("picture ID overflow"))?;
        let mut projected = image.clone();
        if image.get("officeImageGeometry").is_none()
            && image.get("drawingGeometry").is_none()
            && image.get("anchorType").and_then(Value::as_str) != Some("2")
        {
            let point = |anchor: &Value| -> Result<(f64, f64), ExportError> {
                let row = anchor
                    .get("row")
                    .and_then(Value::as_u64)
                    .filter(|value| *value <= 1048575)
                    .ok_or_else(|| ExportError::invalid("invalid picture row"))?
                    as u32;
                let column = anchor
                    .get("column")
                    .and_then(Value::as_u64)
                    .filter(|value| *value <= 16383)
                    .ok_or_else(|| ExportError::invalid("invalid picture column"))?
                    as u32;
                let (x, y) = axes.pixel_extent(sheet, row, column)?;
                Ok((
                    x + shapes::number(anchor, "offsetX", 0.0).map_err(ExportError::invalid)?,
                    y + shapes::number(anchor, "offsetY", 0.0).map_err(ExportError::invalid)?,
                ))
            };
            let (x, y) = point(&image["anchor"])?;
            projected["absolutePosition"] = serde_json::json!({"left":x,"top":y});
            if image.get("anchorType").and_then(Value::as_str) == Some("1") {
                let (right, bottom) = point(&image["endAnchor"])?;
                projected["size"] = serde_json::json!({"width":(right-x).max(0.000001),"height":(bottom-y).max(0.000001)});
            }
            projected["officeImageGeometry"] =
                serde_json::to_value(contract::geometry(&projected).map_err(ExportError::invalid)?)
                    .map_err(|error| ExportError::invalid(error.to_string()))?;
            projected["size"] = image["size"].clone();
            if let Some(position) = image.get("absolutePosition") {
                projected["absolutePosition"] = position.clone();
            } else {
                projected
                    .as_object_mut()
                    .unwrap()
                    .remove("absolutePosition");
            }
        }
        let geometry = contract::geometry(&projected).map_err(ExportError::invalid)?;
        let (child, parent) =
            shapes::geometry::split_affine(&geometry).map_err(ExportError::invalid)?;
        let body_id = if parent.is_some() {
            native_id
                .checked_add(0x80000000)
                .ok_or_else(|| ExportError::invalid("affine picture ID overflow"))?
        } else {
            native_id
        };
        if parent.is_some() {
            projected["officeImageGeometry"] = serde_json::to_value(child)
                .map_err(|error| ExportError::invalid(error.to_string()))?;
            if let Some(native) = projected
                .get_mut("metadata")
                .and_then(|metadata| metadata.get_mut("officeImageSource"))
            {
                native["flattenedGroup"] = serde_json::json!(true);
            }
        }
        let mut native = contract::write(&projected, body_id).map_err(ExportError::invalid)?;
        let mut anchor = xml::parse(&native.anchor).map_err(ExportError::invalid)?;
        if let Some(owner) = image.get("metadata").and_then(|metadata| metadata.get("officeCellBodyImage")) {
            let row = owner.get("row").and_then(Value::as_u64).ok_or_else(|| ExportError::invalid("cell image has no row"))?;
            let col = owner.get("col").and_then(Value::as_u64).ok_or_else(|| ExportError::invalid("cell image has no column"))?;
            let (ids, links) = owners.get_mut(&(row, col))
                .ok_or_else(|| ExportError::invalid("cell image has no author body owner"))?;
            if let Some(link) = owner["drawingId"].as_str().and_then(|id| links.get(id)) {
                picture_links::attach(&mut anchor, &mut native.resources, link)?;
            }
            ids.push(native_id);
        }
        if let Some(parent) = parent {
            let picture = anchor
                .children
                .iter()
                .find(|node| shapes::native::drawing(node, "pic"))
                .ok_or_else(|| ExportError::invalid("affine image has no actual picture"))?;
            let body = shapes::geometry::affine_group(
                &parent,
                native_id,
                &anchor.detached_child(picture).render(),
            )
            .map_err(ExportError::invalid)?;
            let author:shapes::Shape=serde_json::from_value(serde_json::json!({"id":"affine-picture","source":{"kind":"preset","preset":"rect"},"geometry":geometry})).map_err(|error|ExportError::invalid(error.to_string()))?;
            anchor = xml::parse(
                &shapes::geometry::anchor(&author, &body, &geometry)
                    .map_err(ExportError::invalid)?,
            )
            .map_err(ExportError::invalid)?;
        }
        let mapping = resources(package, path, native_id, &mut native.resources)?;
        rewrite(&mut anchor, &mapping);
        let fingerprint =
            shapes::fingerprint(&anchor, &native.resources).map_err(ExportError::invalid)?;
        let mut author = image.clone();
        author
            .as_object_mut()
            .unwrap()
            .remove("officeImageGeometry");
        source.projections.push(contract::Projection {
            office_sheet_id: (sheet_index + 1) as u32,
            native_id,
            fingerprint,
            author,
            parent_native_id: None,
        });
        out.push_str(&anchor.render());
    }
    Ok(out)
}
pub(super) fn finish(source: contract::Source, package: &mut Package) -> Result<(), ExportError> {
    if source.projections.is_empty() && source.backgrounds.is_empty() && source.cell_bodies.is_empty() {
        return Ok(());
    }
    package.add_xml(
        contract::SOURCE_PART,
        "application/xml",
        source.to_xml().map_err(ExportError::invalid)?,
    )?;
    package.add_relationship(
        Some("xl/workbook.xml"),
        "rIdOfficeSheetImages",
        office_io_common::document_custom_xml::CUSTOM_XML_RELATIONSHIP,
        &format!("../{}", contract::SOURCE_PART),
        false,
    )
}
pub(super) fn bind_group_proofs(
    drawing: &str,
    index: usize,
    source: &mut contract::Source,
    package: &Package,
    path: &str,
) -> Result<(), ExportError> {
    let root = xml::parse(drawing).map_err(ExportError::invalid)?;
    for anchor in &root.children {
        if !anchor
            .children
            .iter()
            .any(|node| shapes::native::drawing(node, "grpSp"))
        {
            continue;
        }
        let ids = shapes::native::anchor_ids(anchor).map_err(ExportError::invalid)?;
        let Some(parent) = ids.first().copied() else {
            continue;
        };
        let dependencies = package.drawing_dependencies(path, anchor)?;
        let resources = dependencies
            .image_resources()
            .map_err(ExportError::invalid)?;
        let fingerprint = shapes::fingerprint(anchor, &resources).map_err(ExportError::invalid)?;
        for projection in source.projections.iter_mut().filter(|projection| {
            projection.office_sheet_id == (index + 1) as u32 && ids.contains(&projection.native_id)
        }) {
            projection.parent_native_id = Some(parent);
            projection.fingerprint = fingerprint.clone();
        }
    }
    Ok(())
}
pub(super) fn background(
    sheet: &SheetInput,
    index: usize,
    package: &mut Package,
    path: &str,
    source: &mut contract::Source,
) -> Result<Option<String>, ExportError> {
    let Some(value) = sheet.background_image.as_ref() else {
        return Ok(None);
    };
    let resource = if let Some(resource) = value.get("resource") {
        contract::resource(resource).map_err(ExportError::invalid)?
    } else {
        let source = value
            .get("source")
            .and_then(Value::as_str)
            .filter(|source| source.starts_with("https://") || source.starts_with("http://"))
            .ok_or_else(|| {
                ExportError::invalid(
                    "SHEET_IMAGE_NATIVE_INVALID: background source is not resolvable",
                )
            })?;
        shapes::Resource {
            id: "background".into(),
            kind: "image".into(),
            target: Some(source.into()),
            mime_type: None,
            data_base64: None,
        }
    };
    let relationship = "rIdBackgroundImage";
    if let Some(data) = &resource.data_base64 {
        let mime = resource
            .mime_type
            .as_deref()
            .ok_or_else(|| ExportError::invalid("background image has no MIME"))?;
        let extension = contract::mime_extension(mime).map_err(ExportError::invalid)?;
        let file = format!("background{}.{}", index + 1, extension);
        package.add_binary(
            &format!("xl/media/{file}"),
            mime,
            office_io_common::document_custom_xml::decode_resource(data)
                .map_err(ExportError::invalid)?,
        )?;
        package.add_relationship(
            Some(path),
            relationship,
            &format!("{}/image", shapes::REL_NS),
            &format!("../media/{file}"),
            false,
        )?;
    } else {
        package.add_relationship(
            Some(path),
            relationship,
            &format!("{}/image", shapes::REL_NS),
            resource
                .target
                .as_deref()
                .ok_or_else(|| ExportError::invalid("background image has no target"))?,
            true,
        )?;
    }
    let mut actual = resource;
    actual.id = relationship.into();
    let node=xml::parse(&format!("<picture xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"{}\" r:id=\"{relationship}\"/>",shapes::REL_NS)).map_err(ExportError::invalid)?;
    let fingerprint = shapes::fingerprint(&node, &[actual]).map_err(ExportError::invalid)?;
    source.backgrounds.push(contract::BackgroundProjection {
        office_sheet_id: (index + 1) as u32,
        fingerprint,
        author: value.clone(),
    });
    Ok(Some(format!("<picture r:id=\"{relationship}\"/>")))
}
