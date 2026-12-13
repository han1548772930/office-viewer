//! Worksheet shapes share the existing chart/watermark drawing owner and IDs.
use super::{SheetInput, WorkbookInput};
use crate::{ExportError, ExportWarning, opc::Package};
use office_io_common::{
    conditional_format_xml::{self as xml, Element},
    sheet_shape as contract,
};
use std::collections::{BTreeMap, BTreeSet};
#[path = "xlsx_shape_groups.rs"]
mod groups;
#[path = "../chart/xlsx_retained_charts.rs"]
mod retained_charts;
fn retained(sheet: &SheetInput) -> Result<Vec<contract::native::NativeAnchor>, ExportError> {
    let Some(value) = sheet
        .metadata
        .as_ref()
        .and_then(|m| m.get("nativeDrawingAnchors"))
    else {
        return Ok(Vec::new());
    };
    serde_json::from_value(value.clone())
        .map_err(|e| ExportError::invalid(contract::invalid(&e.to_string())))
}
pub(super) fn has_drawings(sheet: &SheetInput) -> bool {
    !sheet.shapes.is_empty()
        || sheet
            .metadata
            .as_ref()
            .and_then(|m| m.get("nativeDrawingAnchors"))
            .and_then(serde_json::Value::as_array)
            .is_some_and(|a| !a.is_empty())
}
pub(super) fn native_object_count(sheet: &SheetInput) -> Result<usize, ExportError> {
    let mut count = 0usize;
    for shape in &sheet.shapes {
        count = count.saturating_add(shape.native_slots().map_err(ExportError::invalid)?);
    }
    for item in retained(sheet)? {
        let anchor = xml::parse(&item.anchor_xml).map_err(ExportError::invalid)?;
        count = count.saturating_add(
            contract::native::anchor_ids(&anchor)
                .map_err(ExportError::invalid)?
                .len(),
        );
    }
    count = count.saturating_add(
        sheet
            .drawing_state
            .as_ref()
            .and_then(|s| s.get("groups"))
            .and_then(serde_json::Value::as_array)
            .map_or(0, Vec::len),
    );
    Ok(count)
}
pub(super) fn merge_theme(
    workbook: &WorkbookInput,
    mut selected: Option<String>,
) -> Result<Option<String>, ExportError> {
    fn merge(selected: &mut Option<String>, theme: &str) -> Result<(), ExportError> {
        let node = xml::parse(theme).map_err(ExportError::invalid)?;
        if !contract::native::main(&node, "theme") {
            return Err(ExportError::invalid(contract::invalid(
                "invalid native shape theme",
            )));
        }
        fn external_resource(node: &Element) -> bool {
            node.attribute_namespaces.values().any(|ns| {
                ns == contract::REL_NS
                    || ns == "http://purl.oclc.org/ooxml/officeDocument/relationships"
            }) || node.children.iter().any(external_resource)
        }
        if external_resource(&node) {
            return Err(ExportError::invalid(contract::invalid(
                "native shape theme requires related-resource adaptation",
            )));
        }
        if let Some(current) = selected {
            if xml::parse(current)
                .map_err(ExportError::invalid)?
                .fingerprint()
                != node.fingerprint()
            {
                return Err(ExportError::invalid(
                    "SHEET_SHAPE_NATIVE_THEME_CONFLICT: shape and workbook resources require different authoritative themes",
                ));
            }
        } else {
            *selected = Some(theme.into());
        }
        Ok(())
    }
    for sheet in &workbook.sheets {
        for shape in &sheet.shapes {
            for key in ["officeShapeSource", "officeSmartArtSource"] {
                if let Some(theme) = shape
                    .metadata
                    .as_ref()
                    .and_then(|m| m.get(key))
                    .and_then(|m| m.get("themeXml"))
                    .and_then(serde_json::Value::as_str)
                {
                    merge(&mut selected, theme)?;
                }
            }
        }
        for group in sheet
            .drawing_state
            .as_ref()
            .and_then(|state| state.get("groups"))
            .and_then(serde_json::Value::as_array)
            .into_iter()
            .flatten()
        {
            if let Some(theme) = group
                .get("metadata")
                .and_then(|metadata| metadata.get("officeSheetGroupSource"))
                .and_then(|source| source.get("themeXml"))
                .and_then(serde_json::Value::as_str)
            {
                merge(&mut selected, theme)?;
            }
        }
        for source in retained(sheet)? {
            if let Some(theme) = source.theme_xml {
                merge(&mut selected, &theme)?;
            }
        }
    }
    for chart in workbook.charts.iter().flatten() {
        if let Some(theme) = chart
            .metadata
            .as_ref()
            .and_then(|metadata| metadata.get("officeChartSource"))
            .and_then(|source| source.get("themeXml"))
            .and_then(serde_json::Value::as_str)
        {
            merge(&mut selected, theme)?;
        }
    }
    Ok(selected)
}

pub(super) fn validate(workbook: &WorkbookInput) -> Result<(), ExportError> {
    let mut bytes = 0usize;
    let mut count = 0usize;
    for sheet in &workbook.sheets {
        let mut ids = BTreeSet::new();
        for shape in &sheet.shapes {
            shape.validate().map_err(ExportError::invalid)?;
            if shape.sheet_id.as_deref() != Some(sheet.id.as_str()) || !ids.insert(&shape.id) {
                return Err(ExportError::invalid(
                    "SHEET_SHAPE_NATIVE_INVALID: duplicate shape or mismatched worksheet owner",
                ));
            }
            bytes = bytes.saturating_add(
                serde_json::to_vec(shape)
                    .map_err(|e| ExportError::invalid(e.to_string()))?
                    .len(),
            );
            count = count.saturating_add(shape.native_slots().map_err(ExportError::invalid)?);
            if bytes > contract::MAX_BYTES || count > contract::MAX_SHAPES {
                return Err(ExportError::invalid(contract::limit(
                    "workbook shapes exceed count/byte budget",
                )));
            }
        }
        for item in retained(sheet)? {
            if item.version != 1 {
                return Err(ExportError::invalid(contract::invalid(
                    "invalid retained drawing version",
                )));
            }
            let anchor = xml::parse(&item.anchor_xml).map_err(ExportError::invalid)?;
            if !["absoluteAnchor", "oneCellAnchor", "twoCellAnchor"]
                .iter()
                .any(|name| contract::native::drawing(&anchor, name))
                || !anchor
                    .children
                    .iter()
                    .any(|n| contract::native::drawing(n, "grpSp"))
            {
                return Err(ExportError::invalid(contract::invalid(
                    "invalid retained group anchor",
                )));
            }
            count = count.saturating_add(
                contract::native::anchor_ids(&anchor)
                    .map_err(ExportError::invalid)?
                    .len(),
            );
            bytes = bytes.saturating_add(
                serde_json::to_vec(&item)
                    .map_err(|e| ExportError::invalid(e.to_string()))?
                    .len(),
            );
            if bytes > contract::MAX_BYTES || count > contract::MAX_SHAPES {
                return Err(ExportError::invalid(contract::limit(
                    "retained drawings exceed workbook budget",
                )));
            }
        }
    }
    Ok(())
}
fn rewrite_relationships(node: &mut Element, mapping: &BTreeMap<String, String>) {
    let fields = node
        .attrs
        .keys()
        .filter(|key| {
            node.attribute_namespaces.get(*key).is_some_and(|ns| {
                ns == contract::REL_NS
                    || ns == "http://purl.oclc.org/ooxml/officeDocument/relationships"
            })
        })
        .cloned()
        .collect::<Vec<_>>();
    for key in fields {
        if let Some(value) = node.attrs.get_mut(&key) {
            if let Some(id) = mapping.get(value) {
                *value = id.clone();
            }
        }
    }
    for child in &mut node.children {
        rewrite_relationships(child, mapping);
    }
}
fn write_resources(
    package: &mut Package,
    path: &str,
    native_id: u32,
    resources: &mut [contract::Resource],
) -> Result<BTreeMap<String, String>, ExportError> {
    let mut mapping = BTreeMap::new();
    for (index, resource) in resources.iter_mut().enumerate() {
        let old = resource.id.clone();
        let id = format!("rIdShape{native_id}Resource{}", index + 1);
        if mapping.insert(old, id.clone()).is_some() {
            return Err(ExportError::invalid(contract::invalid(
                "duplicate shape relationship",
            )));
        }
        match resource.kind.as_str() {
            "image" => {
                if let Some(data) = &resource.data_base64 {
                    if resource.target.is_some() {
                        return Err(ExportError::invalid(contract::invalid(
                            "image has both internal/external targets",
                        )));
                    }
                    let mime = resource.mime_type.as_deref().ok_or_else(|| {
                        ExportError::invalid(contract::invalid("image is missing MIME type"))
                    })?;
                    let extension = match mime {
                        "image/png" => "png",
                        "image/jpeg" => "jpg",
                        "image/gif" => "gif",
                        "image/bmp" => "bmp",
                        "image/webp" => "webp",
                        "image/x-emf" | "image/emf" => "emf",
                        "image/x-wmf" | "image/wmf" => "wmf",
                        "image/svg+xml" => "svg",
                        "image/tiff" => "tiff",
                        _ => {
                            return Err(ExportError::invalid(contract::invalid(
                                "unsupported shape image MIME",
                            )));
                        }
                    };
                    let bytes = office_io_common::document_custom_xml::decode_resource(data)
                        .map_err(ExportError::invalid)?;
                    let file = format!(
                        "shape{}Object{native_id}Image{}.{extension}",
                        path.rsplit('/')
                            .next()
                            .unwrap_or("drawing")
                            .replace('.', "_"),
                        index + 1
                    );
                    package.add_binary(&format!("xl/media/{file}"), mime, bytes)?;
                    package.add_relationship(
                        Some(path),
                        &id,
                        &format!("{}/image", contract::REL_NS),
                        &format!("../media/{file}"),
                        false,
                    )?;
                } else {
                    let target = resource
                        .target
                        .as_ref()
                        .filter(|target| {
                            target.starts_with("https://") || target.starts_with("http://")
                        })
                        .ok_or_else(|| {
                            ExportError::invalid(contract::invalid(
                                "external image requires HTTP target",
                            ))
                        })?;
                    package.add_relationship(
                        Some(path),
                        &id,
                        &format!("{}/image", contract::REL_NS),
                        target,
                        true,
                    )?;
                }
            }
            "hyperlink" => {
                let target = resource.target.as_ref().ok_or_else(|| {
                    ExportError::invalid(contract::invalid("missing shape hyperlink"))
                })?;
                package.add_relationship(
                    Some(path),
                    &id,
                    &format!("{}/hyperlink", contract::REL_NS),
                    target,
                    true,
                )?;
            }
            _ => {
                return Err(ExportError::invalid(contract::invalid(
                    "unsupported shape resource relationship",
                )));
            }
        }
        resource.id = id;
    }
    Ok(mapping)
}
fn replay_ink(
    shape: &contract::Shape,
    native_id: u32,
    ids: &BTreeMap<String, u32>,
    sheet: &SheetInput,
    package: &mut Package,
    owner: &str,
) -> Result<Option<contract::NativeShape>, ExportError> {
    let grouped = sheet
        .drawing_state
        .as_ref()
        .and_then(|state| state["groups"].as_array())
        .into_iter()
        .flatten()
        .filter_map(|group| group["members"].as_array())
        .flatten()
        .any(|item| item["kind"] == "shape" && item["id"].as_str() == Some(shape.id.as_str()));
    if grouped {
        use crate::drawing_group_ink::{self, Host};
        let Some((member, source)) = drawing_group_ink::replay(shape, native_id, Host::Workbook)? else {
            return Ok(None);
        };
        let frame = &shape.geometry;
        let mut anchor = xml::parse(
            &contract::geometry::anchor(shape, &member.render(), frame).map_err(ExportError::invalid)?
        ).map_err(ExportError::invalid)?;
        package.materialize_drawing_dependencies(
            owner, &mut anchor, &source,
            &format!("xl/nativeObjects/ink/{owner}/{native_id}"),
            &format!("rIdInk{native_id}"),
        )?;
        return Ok(Some(contract::NativeShape { anchor: anchor.render(), resources: Vec::new(), unmapped: Vec::new() }));
    }
    let Some(source) = shape.metadata.as_ref().and_then(|metadata| metadata.get("officeSheetInkSource"))
    else { return Ok(None); };
    if source["baseline"] != contract::semantic(shape).map_err(ExportError::invalid)? {
        return Ok(None);
    }
    let invalid = |message| ExportError::invalid(contract::invalid(message));
    if source["version"].as_u64() != Some(1) {
        return Err(invalid("invalid native ink source version"));
    }
    let xml = source["anchorXml"]
        .as_str()
        .ok_or_else(|| invalid("missing native ink anchor"))?;
    let mut anchor = xml::parse(xml).map_err(ExportError::invalid)?;
    let [old_id] = contract::native::anchor_ids(&anchor).map_err(ExportError::invalid)?[..] else {
        return Err(invalid("native ink has no unique nonvisual owner"));
    };
    if source["nativeId"].as_u64() != Some(u64::from(old_id))
        || !anchor
            .children
            .iter()
            .any(|node| node.name == "contentPart")
    {
        return Err(invalid("native ink anchor does not match its source"));
    }
    let source: office_io_common::document_drawing_package::Package =
        serde::Deserialize::deserialize(&source["package"])
            .map_err(|error| ExportError::invalid(error.to_string()))?;
    contract::native::remap_anchor_ids(
        &mut anchor,
        &BTreeMap::from([(old_id, native_id)]),
        &BTreeMap::new(),
        ids,
    )
    .map_err(ExportError::invalid)?;
    package.materialize_drawing_dependencies(
        owner,
        &mut anchor,
        &source,
        &format!("xl/nativeObjects/ink/{owner}/{native_id}"),
        &format!("rIdInk{native_id}"),
    )?;
    Ok(Some(contract::NativeShape {
        anchor: anchor.render(),
        resources: Vec::new(),
        unmapped: Vec::new(),
    }))
}

pub(super) fn write_sheet(
    sheet: &SheetInput,
    sheet_index: usize,
    chart_count: usize,
    package: &mut Package,
    path: &str,
    source: &mut contract::Source,
    warnings: &mut Vec<ExportWarning>,
) -> Result<String, ExportError> {
    fn allocate(
        shape: &contract::Shape,
        next: &mut u32,
        ids: &mut BTreeMap<String, u32>,
    ) -> Result<(), ExportError> {
        if ids.insert(shape.id.clone(), *next).is_some() {
            return Err(ExportError::invalid(contract::invalid(
                "shape/cache native identities conflict",
            )));
        }
        *next = next
            .checked_add(1)
            .ok_or_else(|| ExportError::invalid(contract::limit("drawing ID overflow")))?;
        for child in &shape.office_smart_art_shapes {
            allocate(child, next, ids)?;
        }
        Ok(())
    }
    let mut ids = BTreeMap::new();
    let mut allocation = u32::try_from(chart_count + 1)
        .map_err(|_| ExportError::invalid(contract::limit("drawing ID overflow")))?;
    for shape in &sheet.shapes {
        allocate(shape, &mut allocation, &mut ids)?;
    }
    let mut out = String::new();
    let mut resource_proof = Vec::new();
    for shape in &sheet.shapes {
        if let Some(smart_art) =
            crate::xlsx_smart_art::write_shape(package, path, shape, ids[&shape.id], &ids)?
        {
            let native_id = ids[&shape.id];
            let theme_fingerprint = shape
                .metadata
                .as_ref()
                .and_then(|metadata| metadata.get("officeSmartArtSource"))
                .and_then(|source| source.get("themeXml"))
                .and_then(serde_json::Value::as_str)
                .map(xml::parse)
                .transpose()
                .map_err(ExportError::invalid)?
                .map(|node| node.fingerprint());
            source.projections.push(contract::Projection {
                office_sheet_id: (sheet_index + 1) as u32,
                native_id,
                fingerprint: smart_art.fingerprint,
                author: shape.clone(),
                theme_fingerprint,
            });
            for code in smart_art.native.unmapped {
                warnings.push(ExportWarning::new(
                    "SHEET_SMART_ART_NATIVE_PROJECTION",
                    format!("{}: {} ({code})", sheet.name, shape.id),
                ));
            }
            out.push_str(&smart_art.native.anchor);
            continue;
        }
        let native_id = ids[&shape.id];
        let mut native = if let Some(ink) =
            replay_ink(shape, native_id, &ids, sheet, package, path)?
        {
            ink
        } else if let Some(presentation) = shape
            .metadata
            .as_ref()
            .and_then(|metadata| metadata.get("nativePresentationImage"))
        {
            let mut image = presentation.clone();
            image["id"] = serde_json::json!(shape.id);
            if let Some(name) = &shape.name {
                image["name"] = serde_json::json!(name);
            }
            if let Some(description) = &shape.description {
                image["description"] = serde_json::json!(description);
            }
            if let Some(visible) = shape.visible {
                image["visible"] = serde_json::json!(visible);
            }
            let frame = shape
                .office_shape_transform
                .as_ref()
                .unwrap_or(&shape.geometry);
            image["officeImageGeometry"] = serde_json::to_value(frame)
                .map_err(|error| ExportError::invalid(error.to_string()))?;
            image["size"] = serde_json::json!({"width":frame.width,"height":frame.height});
            if let Some(resource) = shape
                .shape_data
                .as_ref()
                .and_then(|data| data.get("fill")?.get("picture")?.get("resource"))
            {
                image["resource"] = resource.clone();
            }
            let placement = shape.placement.as_ref();
            let marker = |value: &serde_json::Value| {
                serde_json::json!({"row":value["row"],"column":value["column"],
                "offsetX":value["columnOffset"],"offsetY":value["rowOffset"]})
            };
            match placement
                .and_then(|value| value["kind"].as_str())
                .unwrap_or("none")
            {
                "position" => {
                    image["anchorType"] = serde_json::json!("0");
                    image["anchor"] = marker(
                        &placement
                            .ok_or_else(|| ExportError::invalid("OLE placement is missing"))?["from"],
                    );
                }
                "both" => {
                    let placement = placement
                        .ok_or_else(|| ExportError::invalid("OLE placement is missing"))?;
                    image["anchorType"] = serde_json::json!("1");
                    image["anchor"] = marker(&placement["from"]);
                    image["endAnchor"] = marker(&placement["to"]);
                }
                "none" => {
                    image["anchorType"] = serde_json::json!("2");
                    image["absolutePosition"] =
                        serde_json::json!({"left":frame.matrix.e,"top":frame.matrix.f});
                }
                _ => {
                    return Err(ExportError::invalid(
                        "Native OLE image placement kind is invalid",
                    ));
                }
            }
            office_io_common::sheet_image::write(&image, native_id).map_err(ExportError::invalid)?
        } else {
            contract::path_strokes::write(shape, native_id, &ids, &mut allocation)
                .map_err(ExportError::invalid)?
        };
        let mut anchor = xml::parse(&native.anchor).map_err(ExportError::invalid)?;
        let mapping = write_resources(package, path, native_id, &mut native.resources)?;
        rewrite_relationships(&mut anchor, &mapping);
        let fingerprint =
            contract::fingerprint(&anchor, &native.resources).map_err(ExportError::invalid)?;
        for resource in &native.resources {
            resource_proof.push((
                resource.id.clone(),
                resource.fingerprint().map_err(ExportError::invalid)?,
            ));
        }
        let theme_fingerprint = shape
            .metadata
            .as_ref()
            .and_then(|m| m.get("officeShapeSource"))
            .and_then(|m| m.get("themeXml"))
            .and_then(serde_json::Value::as_str)
            .map(xml::parse)
            .transpose()
            .map_err(ExportError::invalid)?
            .map(|node| node.fingerprint());
        source.projections.push(contract::Projection {
            office_sheet_id: u32::try_from(sheet_index + 1)
                .map_err(|_| ExportError::invalid(contract::limit("worksheet ID overflow")))?,
            native_id,
            fingerprint,
            author: shape.clone(),
            theme_fingerprint,
        });
        for code in native.unmapped {
            warnings.push(ExportWarning::new(
                "SHEET_SHAPE_NATIVE_PROJECTION",
                format!(
                    "{}: {} ({code}); exact author retained with its native fingerprint",
                    sheet.name, shape.id
                ),
            ));
        }
        out.push_str(&anchor.render());
    }
    let mut next_id = allocation;
    let mut raw = retained(sheet)?
        .into_iter()
        .map(|source| {
            let anchor = xml::parse(&source.anchor_xml).map_err(ExportError::invalid)?;
            Ok((source, anchor))
        })
        .collect::<Result<Vec<_>, ExportError>>()?;
    let mut declared = BTreeMap::new();
    for (_, anchor) in &raw {
        for old in contract::native::anchor_ids(anchor).map_err(ExportError::invalid)? {
            if declared.insert(old, next_id).is_some() {
                return Err(ExportError::invalid(contract::invalid(
                    "duplicate retained group ID across anchors",
                )));
            }
            next_id = next_id
                .checked_add(1)
                .ok_or_else(|| ExportError::invalid(contract::limit("drawing ID overflow")))?;
        }
    }
    for (retained_source, anchor) in &mut raw {
        contract::native::remap_anchor_ids(
            anchor,
            &declared,
            &retained_source.native_id_to_shape_id,
            &ids,
        )
        .map_err(ExportError::invalid)?;
        let mut resources = std::mem::take(&mut retained_source.resources);
        if let Some(source) = &retained_source.package {
            let prefix = format!(
                "xl/drawings/native{}Object{next_id}",
                path.rsplit('/')
                    .next()
                    .unwrap_or("drawing")
                    .replace('.', "_")
            );
            let materialized = package.materialize_drawing_dependencies(
                path,
                anchor,
                source,
                &prefix,
                &format!("rIdNative{next_id}"),
            )?;
            resources = materialized
                .image_resources()
                .map_err(ExportError::invalid)?;
            retained_source.package = Some(materialized);
        } else {
            let mapping = write_resources(package, path, next_id, &mut resources)?;
            rewrite_relationships(anchor, &mapping);
        }
        next_id = next_id
            .checked_add(1)
            .ok_or_else(|| ExportError::invalid(contract::limit("drawing ID overflow")))?;
        for resource in &resources {
            resource_proof.push((
                resource.id.clone(),
                resource.fingerprint().map_err(ExportError::invalid)?,
            ));
        }
        let mut preserved = retained_source.clone();
        preserved.anchor_xml = anchor.render();
        preserved.resources = resources;
        preserved.native_id_to_shape_id = preserved
            .native_id_to_shape_id
            .into_iter()
            .map(|(id, owner)| {
                (
                    id.parse::<u32>()
                        .ok()
                        .and_then(|id| declared.get(&id))
                        .map(u32::to_string)
                        .unwrap_or(id),
                    owner,
                )
            })
            .collect();
        let native_id = contract::native::anchor_ids(anchor)
            .map_err(ExportError::invalid)?
            .first()
            .copied()
            .ok_or_else(|| ExportError::invalid("retained group has no native ID"))?;
        let fingerprint =
            contract::fingerprint(anchor, &preserved.resources).map_err(ExportError::invalid)?;
        source
            .retained_anchors
            .push(contract::RetainedAnchorProjection {
                office_sheet_id: (sheet_index + 1) as u32,
                native_id,
                fingerprint,
                source: preserved,
            });
        out.push_str(&anchor.render());
        warnings.push(ExportWarning::new("SHEET_SHAPE_NATIVE_GROUP_PENDING",format!("{}: grouped native drawings/resources retained; full Canvas/group editing remains pending",sheet.name)));
    }
    resource_proof.sort();
    Ok(out)
}
pub(super) fn compose_groups(
    sheet: &SheetInput,
    drawing: String,
    controls: &super::slicer::ControlFrames,
    sheet_index: usize,
    first_id: u32,
    source: &mut contract::Source,
    image_source: &office_io_common::sheet_image::Source,
    charts: &[(&super::ChartInput, usize)],
    package: &mut Package,
    path: &str,
) -> Result<String, ExportError> {
    let drawing = retained_charts::integrate(drawing, sheet_index, source, charts, package, path)?;
    let Some(mut state) = sheet.drawing_state.clone() else {
        return Ok(drawing);
    };
    for (index, group) in state
        .get_mut("groups")
        .and_then(serde_json::Value::as_array_mut)
        .into_iter()
        .flatten()
        .enumerate()
    {
        let Some(native) = group
            .get_mut("metadata")
            .and_then(|metadata| metadata.get_mut("officeSheetGroupSource"))
        else {
            continue;
        };
        let mut container = Element::prefixed(contract::DRAWING_NS, "xdr", "groupSource");
        container.push(
            xml::parse(
                native
                    .get("propertiesXml")
                    .and_then(serde_json::Value::as_str)
                    .ok_or_else(|| {
                        ExportError::invalid("native group has no retained properties")
                    })?,
            )
            .map_err(ExportError::invalid)?,
        );
        if let Some(nonvisual) = native
            .get("nonvisualXml")
            .and_then(serde_json::Value::as_str)
        {
            container.push(xml::parse(nonvisual).map_err(ExportError::invalid)?);
        }
        for extension in native
            .get("extensionsXml")
            .and_then(serde_json::Value::as_array)
            .into_iter()
            .flatten()
        {
            container.push(
                xml::parse(
                    extension.as_str().ok_or_else(|| {
                        ExportError::invalid("native group extension must be XML")
                    })?,
                )
                .map_err(ExportError::invalid)?,
            );
        }
        let native_id = first_id
            .checked_add(index as u32)
            .ok_or_else(|| ExportError::invalid("native group ID overflow"))?;
        if let Some(value) = native.get("package") {
            let retained: office_io_common::document_drawing_package::Package =
                serde_json::from_value(value.clone())
                    .map_err(|error| ExportError::invalid(error.to_string()))?;
            let retained = package.materialize_drawing_dependencies(
                path,
                &mut container,
                &retained,
                &format!("xl/drawings/group{}Object{native_id}", sheet_index + 1),
                &format!("rIdGroup{native_id}"),
            )?;
            native["resources"] =
                serde_json::to_value(retained.image_resources().map_err(ExportError::invalid)?)
                    .map_err(|error| ExportError::invalid(error.to_string()))?;
            native["package"] = serde_json::to_value(retained)
                .map_err(|error| ExportError::invalid(error.to_string()))?;
        } else {
            let mut retained: Vec<contract::Resource> = serde_json::from_value(
                native
                    .get("resources")
                    .cloned()
                    .unwrap_or_else(|| serde_json::json!([])),
            )
            .map_err(|error| ExportError::invalid(error.to_string()))?;
            let mapping = write_resources(package, path, native_id, &mut retained)?;
            rewrite_relationships(&mut container, &mapping);
            native["resources"] = serde_json::to_value(retained)
                .map_err(|error| ExportError::invalid(error.to_string()))?;
        }
        native["propertiesXml"] = serde_json::json!(container.children[0].render());
        if let Some(nonvisual) = container
            .children
            .iter()
            .find(|node| contract::native::drawing(node, "nvGrpSpPr"))
        {
            native["nonvisualXml"] = serde_json::json!(nonvisual.render());
        }
        native["extensionsXml"] = serde_json::json!(
            container
                .children
                .iter()
                .filter(|node| contract::native::drawing(node, "extLst")
                    || contract::native::main(node, "extLst"))
                .map(Element::render)
                .collect::<Vec<_>>()
        );
    }
    let root = xml::parse(&drawing).map_err(ExportError::invalid)?;
    let dependencies = package.drawing_dependencies(path, &root)?;
    let resources = dependencies
        .relationships
        .iter()
        .map(|relationship| {
            let value = serde_json::to_vec(&(relationship, &dependencies.parts))
                .map_err(|error| ExportError::invalid(error.to_string()))?;
            Ok((
                relationship.id.clone(),
                office_io_common::sheet_watermark::media_fingerprint(&value),
            ))
        })
        .collect::<Result<Vec<_>, ExportError>>()?;
    let mut drawing = groups::compose(
        &state,
        controls,
        drawing,
        first_id,
        resources,
        source,
        image_source,
        charts,
        sheet_index,
    )?;
    if let Some(projection) = source
        .groups
        .last_mut()
        .filter(|projection| projection.office_sheet_id == (sheet_index + 1) as u32)
    {
        let root = xml::parse(&drawing).map_err(ExportError::invalid)?;
        let dependencies = package.drawing_dependencies(path, &root)?;
        projection.resource_fingerprints = dependencies
            .relationships
            .iter()
            .map(|relationship| {
                Ok((
                    relationship.id.clone(),
                    office_io_common::sheet_watermark::media_fingerprint(
                        &serde_json::to_vec(&(relationship, &dependencies.parts))
                            .map_err(|error| ExportError::invalid(error.to_string()))?,
                    ),
                ))
            })
            .collect::<Result<Vec<_>, ExportError>>()?;
    }
    Ok(std::mem::take(&mut drawing))
}
pub(super) fn finish(source: contract::Source, package: &mut Package) -> Result<(), ExportError> {
    if source.projections.is_empty()
        && source.retained_anchors.is_empty()
        && source.groups.is_empty()
    {
        return Ok(());
    }
    package.add_xml(
        contract::SOURCE_PART,
        "application/xml",
        source.to_xml().map_err(ExportError::invalid)?,
    )?;
    package.add_relationship(
        Some("xl/workbook.xml"),
        "rIdOfficeSheetShapes",
        office_io_common::document_custom_xml::CUSTOM_XML_RELATIONSHIP,
        &format!("../{}", contract::SOURCE_PART),
        false,
    )
}
