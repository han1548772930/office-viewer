//! A Word group is one actual drawing with real child shapes. Empty native
//! bookmarks retain each source atom's paragraph position without visible text.
use std::collections::{BTreeMap, BTreeSet};

use office_io_common::conditional_format_xml::{self as xml, Element};
use office_io_common::{document_shape as contract, sheet_shape as shapes};
use serde_json::{Value, json};

use super::{WriteContext, charts, images, native_package, text};
use crate::{ExportError, ExportWarning};
#[path = "docx_group_placement.rs"]
mod placement;

#[derive(Default)]
pub(super) struct Plan {
    by_member: BTreeMap<String, String>,
    by_image: BTreeMap<String, String>,
    by_chart: BTreeMap<String, String>,
    image_authors: BTreeMap<String, Value>,
    image_ids: BTreeMap<String, u32>,
    used_images: BTreeSet<String>,
    groups: BTreeMap<String, Group>,
    emitted: BTreeSet<String>,
    pub skipped: usize,
}
#[derive(Clone)]
struct Group {
    id: String,
    native_id: u32,
    native_ids: BTreeMap<String, u32>,
    leaves: Vec<String>,
    images: Vec<String>,
    charts: Vec<String>,
    definitions: BTreeMap<String, Value>,
    state: Value,
    placement: Option<placement::Placement>,
}
fn member(value: &Value) -> Result<(&str, &str), ExportError> {
    Ok((
        value
            .get("kind")
            .and_then(Value::as_str)
            .ok_or_else(|| super::invalid("missing group member kind"))?,
        value
            .get("id")
            .and_then(Value::as_str)
            .ok_or_else(|| super::invalid("missing group member identity"))?,
    ))
}
impl Plan {
    pub fn new(
        model: &Value,
        authors: &BTreeMap<String, Value>,
        chart_authors: &BTreeMap<String, Value>,
        next: &mut u32,
    ) -> Result<Self, ExportError> {
        let mut plan = Self::default();
        let Some(state) = model.get("drawingState") else {
            return Ok(plan);
        };
        plan.image_authors = images::collect(model)?;
        let values = state
            .get("groups")
            .and_then(Value::as_array)
            .filter(|groups| groups.len() <= shapes::MAX_SHAPES)
            .ok_or_else(|| super::invalid("invalid Word drawing group collection"))?;
        let mut definitions = BTreeMap::new();
        let mut native_ids = BTreeMap::new();
        for value in values {
            let id = value
                .get("id")
                .and_then(Value::as_str)
                .ok_or_else(|| super::invalid("missing Word drawing group ID"))?;
            if definitions.insert(id.into(), value.clone()).is_some() {
                return Err(super::invalid("duplicate Word drawing group ID"));
            }
            native_ids.insert(id.to_owned(), *next);
            *next = next
                .checked_add(1)
                .ok_or_else(|| super::invalid("native group ID overflow"))?;
        }
        fn collect(
            id: &str,
            definitions: &BTreeMap<String, Value>,
            visiting: &mut BTreeSet<String>,
            used: &mut BTreeSet<String>,
            leaves: &mut Vec<String>,
            images: &mut Vec<String>,
            charts: &mut Vec<String>,
        ) -> Result<bool, ExportError> {
            if visiting.len() >= 128
                || !visiting.insert(id.into())
                || !used.insert(format!("group:{id}"))
            {
                return Err(super::invalid(
                    "cyclic, excessive or multiply owned Word drawing group",
                ));
            }
            let group = definitions
                .get(id)
                .ok_or_else(|| super::invalid("missing Word drawing group"))?;
            let mut supported = true;
            for value in group
                .get("members")
                .and_then(Value::as_array)
                .filter(|values| !values.is_empty())
                .ok_or_else(|| super::invalid("Word group has no members"))?
            {
                let (kind, id) = member(value)?;
                if kind == "group" {
                    supported &= collect(id, definitions, visiting, used, leaves, images, charts)?;
                } else if ["shape", "image", "chart"].contains(&kind) {
                    if !used.insert(format!("{kind}:{id}")) {
                        return Err(super::invalid(
                            "native object belongs to multiple Word groups",
                        ));
                    }
                    match kind {
                        "shape" => leaves.push(id.into()),
                        "image" => images.push(id.into()),
                        _ => charts.push(id.into()),
                    }
                } else {
                    supported = false;
                }
            }
            visiting.remove(id);
            Ok(supported)
        }
        let mut used = BTreeSet::new();
        for value in state
            .get("rootOrder")
            .and_then(Value::as_array)
            .ok_or_else(|| super::invalid("invalid Word drawing root order"))?
        {
            let (kind, id) = member(value)?;
            if kind != "group" {
                continue;
            }
            let prior_members = used.clone();
            let mut leaves = Vec::new();
            let mut images = Vec::new();
            let mut charts = Vec::new();
            let mut supported = collect(
                id,
                &definitions,
                &mut BTreeSet::new(),
                &mut used,
                &mut leaves,
                &mut images,
                &mut charts,
            )?;
            let mut members = Vec::with_capacity(leaves.len() + images.len() + charts.len());
            for id in &leaves {
                members.push((
                    "shape",
                    authors.get(id).ok_or_else(|| {
                        super::invalid("Word group member has no actual shape author")
                    })?,
                ));
            }
            for id in &images {
                members.push((
                    "image",
                    plan.image_authors.get(id).ok_or_else(|| {
                        super::invalid("Word group picture has no actual image owner")
                    })?,
                ));
            }
            for id in &charts {
                members.push((
                    "chart",
                    chart_authors.get(id).ok_or_else(|| {
                        super::invalid("Word group chart has no actual chart owner")
                    })?,
                ));
            }
            let group_placement = placement::resolve(&definitions[id], &members)?;
            let first = leaves
                .first()
                .and_then(|id| authors.get(id))
                .or_else(|| images.first().and_then(|id| plan.image_authors.get(id)))
                .or_else(|| charts.first().and_then(|id| chart_authors.get(id)));
            if group_placement.is_none() {
                if let Some(first) = first {
                    let placement = &first["placement"];
                    for id in &leaves {
                        let author = authors.get(id).ok_or_else(|| {
                            super::invalid("Word group member has no actual shape author")
                        })?;
                        let other = &author["placement"];
                        supported &= other.get("host") == placement.get("host");
                        for key in [
                            "wrappingStyle",
                            "positionH",
                            "positionV",
                            "distances",
                            "wrapSide",
                            "layer",
                            "allowOverlap",
                            "layoutInCell",
                            "lockAnchor",
                        ] {
                            supported &= other.get(key) == placement.get(key);
                        }
                    }
                    for id in &images {
                        let author = plan.image_authors.get(id).ok_or_else(|| {
                            super::invalid("Word group picture has no actual image owner")
                        })?;
                        let other = &author["placement"];
                        supported &= other.get("host") == placement.get("host");
                        for key in [
                            "wrappingStyle",
                            "positionH",
                            "positionV",
                            "distances",
                            "wrapSide",
                            "layer",
                        ] {
                            supported &= other.get(key) == placement.get(key);
                        }
                    }
                    for id in &charts {
                        let author = chart_authors.get(id).ok_or_else(|| {
                            super::invalid("Word group chart has no actual chart owner")
                        })?;
                        let other = &author["placement"];
                        supported &= other.get("host") == placement.get("host");
                        for key in [
                            "wrappingStyle",
                            "positionH",
                            "positionV",
                            "distances",
                            "wrapSide",
                            "layer",
                            "allowOverlap",
                            "layoutInCell",
                            "lockAnchor",
                        ] {
                            supported &= other.get(key) == placement.get(key);
                        }
                    }
                } else {
                    supported = false;
                }
            }
            if !supported {
                plan.skipped += 1;
                continue;
            }
            let included = definitions
                .iter()
                .filter(|(id, _)| {
                    used.contains(&format!("group:{id}"))
                        && !prior_members.contains(&format!("group:{id}"))
                })
                .map(|(id, value)| (id.clone(), value.clone()))
                .collect::<BTreeMap<_, _>>();
            let group_state = json!({"version":1,"revision":state.get("revision").and_then(Value::as_u64).unwrap_or(0),"groups":included.values().cloned().collect::<Vec<_>>(),"rootOrder":[{"kind":"group","id":id}]});
            let group = Group {
                id: id.into(),
                native_id: native_ids[id],
                native_ids: included
                    .keys()
                    .map(|id| (id.clone(), native_ids[id]))
                    .collect(),
                leaves: leaves.clone(),
                images: images.clone(),
                charts: charts.clone(),
                definitions: included,
                state: group_state,
                placement: group_placement,
            };
            for leaf in leaves {
                plan.by_member.insert(leaf, id.into());
            }
            for image in images {
                plan.by_image.insert(image.clone(), id.into());
                plan.image_ids.insert(image, *next);
                *next = next
                    .checked_add(1)
                    .ok_or_else(|| super::invalid("picture native ID overflow"))?;
            }
            for chart in charts {
                plan.by_chart.insert(chart, id.into());
            }
            plan.groups.insert(id.into(), group);
        }
        Ok(plan)
    }
}
fn bounds(value: &Value) -> Result<(f64, f64, f64, f64), ExportError> {
    let frame: shapes::Affine = serde_json::from_value(value.clone())
        .map_err(|error| super::invalid(&error.to_string()))?;
    frame.validate().map_err(ExportError::invalid)?;
    let m = &frame.matrix;
    let points = [
        (0.0, 0.0),
        (frame.width, 0.0),
        (0.0, frame.height),
        (frame.width, frame.height),
    ]
    .map(|(x, y)| (m.a * x + m.c * y + m.e, m.b * x + m.d * y + m.f));
    let left = points.iter().map(|p| p.0).fold(f64::INFINITY, f64::min);
    let top = points.iter().map(|p| p.1).fold(f64::INFINITY, f64::min);
    let right = points.iter().map(|p| p.0).fold(f64::NEG_INFINITY, f64::max);
    let bottom = points.iter().map(|p| p.1).fold(f64::NEG_INFINITY, f64::max);
    Ok((
        left,
        top,
        (right - left).max(0.000001),
        (bottom - top).max(0.000001),
    ))
}
pub(super) fn bind(
    context: &mut WriteContext<'_>,
    anchor: &mut Element,
    resources: &mut [shapes::Resource],
    native_id: u32,
) -> Result<(), ExportError> {
    let mut mapping = BTreeMap::new();
    for (index, resource) in resources.iter_mut().enumerate() {
        let relation = if let Some(bytes) = &resource.data_base64 {
            let mime = resource
                .mime_type
                .as_deref()
                .ok_or_else(|| super::invalid("group image has no MIME type"))?;
            let ext = match mime {
                "image/png" => "png",
                "image/jpeg" => "jpg",
                "image/gif" => "gif",
                "image/bmp" => "bmp",
                "image/webp" => "webp",
                "image/svg+xml" => "svg",
                "image/x-emf" | "image/emf" => "emf",
                "image/x-wmf" | "image/wmf" => "wmf",
                _ => {
                    return Err(super::invalid(
                        "group media needs a native file type adapter",
                    ));
                }
            };
            let file = format!("shape{native_id}Group{index}.{ext}");
            context.package.add_binary(
                &format!("word/media/{file}"),
                mime,
                office_io_common::document_custom_xml::decode_resource(bytes)
                    .map_err(ExportError::invalid)?,
            )?;
            context.relationship(
                &format!("{}/image", shapes::REL_NS),
                &format!("/word/media/{file}"),
                false,
            )?
        } else {
            context.relationship(
                &format!("{}/{}", shapes::REL_NS, resource.kind),
                resource
                    .target
                    .as_deref()
                    .ok_or_else(|| super::invalid("group resource has no target"))?,
                true,
            )?
        };
        mapping.insert(resource.id.clone(), relation.clone());
        resource.id = relation;
    }
    super::replace_relationships(anchor, &mapping);
    Ok(())
}
fn replay(
    context: &mut WriteContext<'_>,
    group: &Group,
    authors: &[Value],
) -> Result<Option<String>, ExportError> {
    let Some(source) = group.definitions[&group.id]
        .get("metadata")
        .and_then(|metadata| metadata.get("officeDocumentGroupSource"))
    else {
        return Ok(None);
    };
    if source.get("version").and_then(Value::as_u64) != Some(1) {
        return Err(super::invalid("invalid native Word group source version"));
    }
    let graphics = authors
        .iter()
        .map(|author| {
            author["id"]
                .as_str()
                .map(|id| (id.to_owned(), contract::semantic(author)))
                .ok_or_else(|| super::invalid("group member has no stable identity"))
        })
        .collect::<Result<BTreeMap<_, _>, _>>()?;
    let groups = group
        .definitions
        .iter()
        .map(|(id, value)| {
            let mut value = value.clone();
            let value_map = value.as_object_mut().unwrap();
            value_map.remove("metadata");
            value_map.remove("host");
            (id.clone(), value)
        })
        .collect::<BTreeMap<_, _>>();
    let mut baseline = json!({"authors":graphics,"groups":groups});
    if !group.images.is_empty() {
        baseline["images"] = json!(
            group
                .images
                .iter()
                .map(|id| (
                    id.clone(),
                    contract::semantic(&context.shapes.groups.image_authors[id])
                ))
                .collect::<BTreeMap<_, _>>()
        );
    }
    if !group.charts.is_empty() {
        baseline["charts"] = json!(
            group
                .charts
                .iter()
                .map(|id| (
                    id.clone(),
                    contract::semantic(&context.shapes.chart_authors[id])
                ))
                .collect::<BTreeMap<_, _>>()
        );
    }
    if source.get("baseline") != Some(&baseline) {
        return Ok(None);
    }
    let mut drawing = xml::parse(
        source
            .get("drawingXml")
            .and_then(Value::as_str)
            .ok_or_else(|| super::invalid("missing native Word group XML"))?,
    )
    .map_err(ExportError::invalid)?;
    let mut resources: Vec<shapes::Resource> = serde_json::from_value(
        source
            .get("resources")
            .cloned()
            .ok_or_else(|| super::invalid("missing native Word group resources"))?,
    )
    .map_err(|error| super::invalid(&error.to_string()))?;
    let child_ids: BTreeMap<String, String> = serde_json::from_value(
        source
            .get("childIds")
            .cloned()
            .ok_or_else(|| super::invalid("missing native Word group child identities"))?,
    )
    .map_err(|error| super::invalid(&error.to_string()))?;
    let group_ids: BTreeMap<String, String> = serde_json::from_value(
        source
            .get("groupIds")
            .cloned()
            .ok_or_else(|| super::invalid("missing native Word group identities"))?,
    )
    .map_err(|error| super::invalid(&error.to_string()))?;
    let image_sources: BTreeMap<String, String> =
        serde_json::from_value(source.get("imageIds").cloned().unwrap_or_else(|| json!({})))
            .map_err(|error| super::invalid(&error.to_string()))?;
    let chart_sources: BTreeMap<String, String> =
        serde_json::from_value(source.get("chartIds").cloned().unwrap_or_else(|| json!({})))
            .map_err(|error| super::invalid(&error.to_string()))?;
    fn remap(
        node: &mut Element,
        group: &Group,
        children: &BTreeMap<String, String>,
        groups: &BTreeMap<String, String>,
        images: &BTreeMap<String, String>,
        charts: &BTreeMap<String, String>,
        ids: &BTreeMap<String, u32>,
        image_ids: &BTreeMap<String, u32>,
        chart_ids: &BTreeMap<String, u32>,
    ) -> Result<(), ExportError> {
        if node.name == "cNvPr"
            && [contract::WPS_NS, contract::WPG_NS].contains(&node.namespace.as_str())
        {
            let previous = node
                .attribute_ns("", "id")
                .ok_or_else(|| super::invalid("native Word group item has no ID"))?;
            let id = if node.namespace == contract::WPG_NS {
                groups
                    .get(previous)
                    .and_then(|id| group.native_ids.get(id))
                    .or_else(|| charts.get(previous).and_then(|id| chart_ids.get(id)))
                    .or_else(|| children.get(previous).and_then(|id| ids.get(id)))
            } else {
                children.get(previous).and_then(|id| ids.get(id))
            };
            if let Some(id) = id {
                node.set_attr("id", id.to_string());
            }
        } else if shapes::native::main(node, "stCxn") || shapes::native::main(node, "endCxn") {
            if let Some(id) = node
                .attribute_ns("", "id")
                .and_then(|id| children.get(id))
                .and_then(|id| ids.get(id))
            {
                node.set_attr("id", id.to_string());
            }
        } else if node.is(
            "http://schemas.openxmlformats.org/drawingml/2006/picture",
            "cNvPr",
        ) {
            let previous = node
                .attribute_ns("", "id")
                .ok_or_else(|| super::invalid("group picture has no identity"))?;
            if let Some(id) = images.get(previous).and_then(|id| image_ids.get(id)) {
                node.set_attr("id", id.to_string());
            }
        }
        for child in &mut node.children {
            remap(
                child, group, children, groups, images, charts, ids, image_ids, chart_ids,
            )?;
        }
        Ok(())
    }
    remap(
        &mut drawing,
        group,
        &child_ids,
        &group_ids,
        &image_sources,
        &chart_sources,
        &context.shapes.ids,
        &context.shapes.groups.image_ids,
        &context.shapes.chart_ids,
    )?;
    native_package::identities(context, &mut drawing, group.native_id, None)?;
    if let Some(package) = source.get("package") {
        let package: office_io_common::document_drawing_package::Package =
            serde::Deserialize::deserialize(package)
                .map_err(|error| super::invalid(&error.to_string()))?;
        native_package::bind(context, &mut drawing, &package, group.native_id)?;
    } else {
        bind(context, &mut drawing, &mut resources, group.native_id)?;
    }
    let package = context
        .package
        .drawing_dependencies(&context.relationship_owner, &drawing)?;
    let resources = package.image_resources().map_err(ExportError::invalid)?;
    let fingerprint = shapes::fingerprint(&drawing, &resources).map_err(ExportError::invalid)?;
    let child_ids = group
        .leaves
        .iter()
        .map(|id| (id.clone(), context.shapes.ids[id]))
        .collect();
    let images = group
        .images
        .iter()
        .map(|id| context.shapes.groups.image_authors[id].clone())
        .collect();
    let image_ids = group
        .images
        .iter()
        .map(|id| (id.clone(), context.shapes.groups.image_ids[id]))
        .collect();
    let charts = group
        .charts
        .iter()
        .map(|id| context.shapes.chart_authors[id].clone())
        .collect();
    let chart_ids = group
        .charts
        .iter()
        .map(|id| (id.clone(), context.shapes.chart_ids[id]))
        .collect();
    context
        .shapes
        .source
        .groups
        .push(contract::GroupProjection {
            part_name: context.relationship_owner.clone(),
            native_id: group.native_id,
            fingerprint,
            resources,
            authors: authors.to_vec(),
            images,
            image_ids,
            charts,
            chart_ids,
            state: group.state.clone(),
            child_ids,
            theme_fingerprint: None,
            package_fingerprint: Some(package.fingerprint().map_err(ExportError::invalid)?),
        });
    Ok(Some(format!("<w:r>{}</w:r>", drawing.render())))
}
pub(super) fn run(context: &mut WriteContext<'_>, id: &str) -> Result<Option<String>, ExportError> {
    let Some(group_id) = context.shapes.groups.by_member.get(id).cloned() else {
        return Ok(None);
    };
    let bookmark_id = context.shapes.ids[id];
    let bookmark = format!(
        "<w:bookmarkStart w:id=\"{bookmark_id}\" w:name=\"_OfficeShapeRef{bookmark_id}\"/><w:bookmarkEnd w:id=\"{bookmark_id}\"/>"
    );
    emit(context, group_id, &format!("shape:{id}"), bookmark)
}
pub(super) fn image(
    context: &mut WriteContext<'_>,
    id: &str,
) -> Result<Option<String>, ExportError> {
    let Some(group_id) = context.shapes.groups.by_image.get(id).cloned() else {
        return Ok(None);
    };
    if !context.shapes.groups.used_images.insert(id.into()) {
        return Err(super::invalid(
            "group picture has more than one actual content owner",
        ));
    }
    let bookmark_id = context.shapes.groups.image_ids[id];
    let bookmark = format!(
        "<w:bookmarkStart w:id=\"{bookmark_id}\" w:name=\"_OfficeShapeRef{bookmark_id}\"/><w:bookmarkEnd w:id=\"{bookmark_id}\"/>"
    );
    emit(context, group_id, &format!("image:{id}"), bookmark)
}
pub(super) fn chart(
    context: &mut WriteContext<'_>,
    id: &str,
) -> Result<Option<String>, ExportError> {
    let Some(group_id) = context.shapes.groups.by_chart.get(id).cloned() else {
        return Ok(None);
    };
    let native_id = context.shapes.chart_ids[id];
    let bookmark = format!(
        "<w:bookmarkStart w:id=\"{native_id}\" w:name=\"_OfficeShapeRef{native_id}\"/><w:bookmarkEnd w:id=\"{native_id}\"/>"
    );
    emit(context, group_id, &format!("chart:{id}"), bookmark)
}
fn emit(
    context: &mut WriteContext<'_>,
    group_id: String,
    member_key: &str,
    bookmark: String,
) -> Result<Option<String>, ExportError> {
    let group = context.shapes.groups.groups[&group_id].clone();
    if group
        .placement
        .as_ref()
        .is_some_and(|placement| placement.member_key != member_key)
    {
        return Ok(Some(bookmark));
    }
    if !context.shapes.groups.emitted.insert(group_id) {
        return Ok(Some(bookmark));
    }
    let replay_authors = group
        .leaves
        .iter()
        .map(|id| {
            let mut author = context.shapes.authors[id].clone();
            for key in [
                "officeShapeGeometry",
                "officeShapeTransform",
                "officeShapeUnmapped",
                "officeSmartArtShapes",
            ] {
                author.as_object_mut().unwrap().remove(key);
            }
            author
        })
        .collect::<Vec<_>>();
    if let Some(native) = replay(context, &group, &replay_authors)? {
        return Ok(Some(format!("{native}{bookmark}")));
    }
    let mut objects = BTreeMap::new();
    let mut resources = Vec::new();
    let mut authors = Vec::new();
    let mut child_ids = BTreeMap::new();
    for child in &group.leaves {
        let author = context.shapes.authors[child].clone();
        let shape: shapes::Shape = serde_json::from_value(author.clone())
            .map_err(|error| super::invalid(&error.to_string()))?;
        let native_id = context.shapes.ids[child];
        if let Some((mut member, source)) = crate::drawing_group_ink::replay(
            &shape, native_id, crate::drawing_group_ink::Host::Document,
        )? {
            super::native_package::bind(context, &mut member, &source, native_id)?;
            objects.insert(child.clone(), member.render());
            let mut author = author;
            for key in ["officeShapeGeometry", "officeShapeTransform", "officeShapeUnmapped", "officeSmartArtShapes"] {
                author.as_object_mut().unwrap().remove(key);
            }
            authors.push(author);
            child_ids.insert(child.clone(), native_id);
            continue;
        }
        let replayed = if shape
            .shape_data
            .as_ref()
            .and_then(|data| data.get("smartArt"))
            .is_none()
        {
            super::replay(context, &author, child, native_id, false)?
        } else {
            None
        };
        if let Some(output) = replayed {
            let drawing = xml::parse(&output).map_err(ExportError::invalid)?;
            let graphic = drawing
                .descendants("graphicData")
                .into_iter()
                .find(|node| shapes::native::main(node, "graphicData"))
                .ok_or_else(|| super::invalid("native group member has no actual graphicData"))?;
            let mut object =
                graphic.children.first().cloned().ok_or_else(|| {
                    super::invalid("native group member has no actual native body")
                })?;
            if object.is(contract::WPG_NS, "wgp") {
                object.name = "grpSp".into();
                object.qualified_name = "wpg:grpSp".into();
            }
            let namespace = if object.namespace == contract::WPG_NS {
                contract::WPG_NS
            } else {
                contract::WPS_NS
            };
            let prefix = if namespace == contract::WPG_NS {
                "wpg"
            } else {
                "wps"
            };
            let mut identity = Element::prefixed(namespace, prefix, "cNvPr");
            identity.set_attr("id", native_id.to_string());
            identity.set_attr("name", shape.name.as_deref().unwrap_or(child));
            object.insert_before(|_| true, identity);
            objects.insert(child.clone(), graphic.detached_child(&object).render());
            let mut author = author;
            for key in [
                "officeShapeGeometry",
                "officeShapeTransform",
                "officeShapeUnmapped",
                "officeSmartArtShapes",
            ] {
                author.as_object_mut().unwrap().remove(key);
            }
            authors.push(author);
            child_ids.insert(child.clone(), native_id);
            continue;
        }
        if let Some(diagram) = crate::smart_art_package::write(
            context.package,
            &context.relationship_owner,
            &shape,
            native_id,
        )? {
            let graphic = xml::parse(&diagram.graphic_data).map_err(ExportError::invalid)?;
            objects.insert(
                child.clone(),
                charts::native_frame(context, &author, native_id, &graphic)?.render(),
            );
            let mut author = author;
            for key in [
                "officeShapeGeometry",
                "officeShapeTransform",
                "officeShapeUnmapped",
                "officeSmartArtShapes",
            ] {
                author.as_object_mut().unwrap().remove(key);
            }
            authors.push(author);
            child_ids.insert(child.clone(), native_id);
            for code in diagram.unmapped {
                context.warnings.push(ExportWarning::new(
                    "DOCUMENT_SMART_ART_NATIVE_PROJECTION",
                    format!("{child}: {code}"),
                ));
            }
            continue;
        }
        let mut native = shapes::path_strokes::write(
            &shape, native_id, &context.shapes.ids, &mut context.shapes.next_id,
        ).map_err(ExportError::invalid)?;
        let mut anchor = xml::parse(&native.anchor).map_err(ExportError::invalid)?;
        bind(context, &mut anchor, &mut native.resources, native_id)?;
        let body = anchor
            .children
            .iter()
            .find(|node| {
                shapes::native::drawing(node, "sp")
                    || shapes::native::drawing(node, "cxnSp")
                    || shapes::native::drawing(node, "grpSp")
            })
            .ok_or_else(|| super::invalid("group shape has no native content"))?;
        let body = super::to_word_object(&anchor.detached_child(body), true)?;
        let mut body=xml::parse(&format!("<w:drawing xmlns:w=\"{}\" xmlns:wps=\"{}\" xmlns:wpg=\"{}\" xmlns:a=\"{}\" xmlns:r=\"{}\">{body}</w:drawing>",contract::WORD_NS,contract::WPS_NS,contract::WPG_NS,shapes::MAIN_NS,shapes::REL_NS)).map_err(ExportError::invalid)?;
        text::apply(context, &mut body, &author)?;
        text::independent(context, &mut body, &author, native_id)?;
        objects.insert(
            child.clone(),
            body.detached_child(
                body.children
                    .first()
                    .ok_or_else(|| super::invalid("missing native group shape"))?,
            )
            .render(),
        );
        resources.extend(native.resources);
        let mut author = author;
        for key in [
            "officeShapeGeometry",
            "officeShapeTransform",
            "officeShapeUnmapped",
            "officeSmartArtShapes",
        ] {
            author.as_object_mut().unwrap().remove(key);
        }
        authors.push(author);
        child_ids.insert(child.clone(), native_id);
        for code in native
            .unmapped
            .into_iter()
            .filter(|code| code != "SHEET_SHAPE_NATIVE_STRUCTURED_TEXT_PENDING")
        {
            context.warnings.push(ExportWarning::new(
                "DOCUMENT_SHAPE_NATIVE_PROJECTION",
                format!("{child}: {code}"),
            ));
        }
    }
    let image_authors = group
        .images
        .iter()
        .map(|id| context.shapes.groups.image_authors[id].clone())
        .collect::<Vec<_>>();
    let mut image_ids = BTreeMap::new();
    for owner in &image_authors {
        let id = owner["id"]
            .as_str()
            .ok_or_else(|| super::invalid("group picture has no actual identity"))?;
        let native_id = context.shapes.groups.image_ids[id];
        let picture = images::picture(context, owner, native_id)?;
        objects.insert(format!("image:{id}"), picture.render());
        image_ids.insert(id.into(), native_id);
    }
    let chart_authors = group
        .charts
        .iter()
        .map(|id| context.shapes.chart_authors[id].clone())
        .collect::<Vec<_>>();
    let mut chart_ids = BTreeMap::new();
    for author in &chart_authors {
        let id = author["id"]
            .as_str()
            .ok_or_else(|| super::invalid("group chart has no actual identity"))?;
        let native_id = context.shapes.chart_ids[id];
        let graphic = charts::graphic(context, author, native_id)?;
        let frame = charts::native_frame(context, author, native_id, &graphic)?;
        objects.insert(format!("chart:{id}"), frame.render());
        chart_ids.insert(id.to_owned(), native_id);
    }
    fn build(
        id: &str,
        root: bool,
        group: &Group,
        objects: &mut BTreeMap<String, String>,
    ) -> Result<String, ExportError> {
        let value = &group.definitions[id];
        let (left, top, width, height) = bounds(&value["frame"])?;
        let (x, y, w, h) = (
            shapes::emu(left).map_err(ExportError::invalid)?,
            shapes::emu(top).map_err(ExportError::invalid)?,
            shapes::emu(width).map_err(ExportError::invalid)?.max(1),
            shapes::emu(height).map_err(ExportError::invalid)?.max(1),
        );
        let native_id = group.native_ids[id];
        let name = value.get("name").and_then(Value::as_str).unwrap_or(id);
        let description = value
            .get("description")
            .and_then(Value::as_str)
            .unwrap_or("");
        let hidden = u8::from(value.get("visible").and_then(Value::as_bool) == Some(false));
        let no_select = u8::from(value.get("selectable").and_then(Value::as_bool) == Some(false));
        let mut children = String::new();
        for value in value["members"].as_array().unwrap() {
            let (kind, id) = member(value)?;
            if kind == "group" {
                children.push_str(&build(id, false, group, objects)?);
            } else {
                let key = if ["image", "chart"].contains(&kind) {
                    format!("{kind}:{id}")
                } else {
                    id.to_owned()
                };
                children.push_str(&objects.remove(&key).ok_or_else(|| {
                    super::invalid("missing or multiply owned native group object")
                })?);
            }
        }
        Ok(format!(
            "<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id=\"{native_id}\" name=\"{}\" descr=\"{}\" hidden=\"{hidden}\"/><xdr:cNvGrpSpPr><a:grpSpLocks noSelect=\"{no_select}\"/></xdr:cNvGrpSpPr></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x=\"{}\" y=\"{}\"/><a:ext cx=\"{w}\" cy=\"{h}\"/><a:chOff x=\"{x}\" y=\"{y}\"/><a:chExt cx=\"{w}\" cy=\"{h}\"/></a:xfrm></xdr:grpSpPr>{children}</xdr:grpSp>",
            xml::escape(name),
            xml::escape(description),
            if root { 0 } else { x },
            if root { 0 } else { y }
        ))
    }
    let body = build(&group.id, true, &group, &mut objects)?;
    let (_, _, width, height) = bounds(&group.definitions[&group.id]["frame"])?;
    let anchor=xml::parse(&format!("<xdr:absoluteAnchor xmlns:xdr=\"{}\" xmlns:a=\"{}\" xmlns:r=\"{}\"><xdr:ext cx=\"{}\" cy=\"{}\"/>{body}</xdr:absoluteAnchor>",shapes::DRAWING_NS,shapes::MAIN_NS,shapes::REL_NS,shapes::emu(width).map_err(ExportError::invalid)?.max(1),shapes::emu(height).map_err(ExportError::invalid)?.max(1))).map_err(ExportError::invalid)?;
    let mut parent: shapes::Shape = if let Some(id) = group.leaves.first() {
        serde_json::from_value(context.shapes.authors[id].clone())
            .map_err(|error| super::invalid(&error.to_string()))?
    } else if let Some(image) = image_authors.first() {
        images::proxy(image)?
    } else {
        charts::proxy(
            chart_authors
                .first()
                .ok_or_else(|| super::invalid("native group has no actual leaf owner"))?,
        )?
    };
    let definition = &group.definitions[&group.id];
    parent.name = Some(
        definition
            .get("name")
            .and_then(Value::as_str)
            .unwrap_or(&group.id)
            .to_owned(),
    );
    parent.description = definition
        .get("description")
        .and_then(Value::as_str)
        .map(str::to_owned);
    parent.visible = definition.get("visible").and_then(Value::as_bool);
    parent.selectable = definition.get("selectable").and_then(Value::as_bool);
    if let Some(placement) = &group.placement {
        parent.placement = Some(placement.value.clone());
    }
    let drawing = super::word_drawing(&parent, group.native_id, &anchor)?;
    let node = xml::parse(&drawing).map_err(ExportError::invalid)?;
    let package = context
        .package
        .drawing_dependencies(&context.relationship_owner, &node)?;
    let resources = package.image_resources().map_err(ExportError::invalid)?;
    let fingerprint = shapes::fingerprint(&node, &resources).map_err(ExportError::invalid)?;
    context
        .shapes
        .source
        .groups
        .push(contract::GroupProjection {
            part_name: context.relationship_owner.clone(),
            native_id: group.native_id,
            fingerprint,
            resources,
            authors,
            images: image_authors,
            image_ids,
            charts: chart_authors,
            chart_ids,
            state: group.state,
            child_ids,
            theme_fingerprint: None,
            package_fingerprint: Some(package.fingerprint().map_err(ExportError::invalid)?),
        });
    Ok(Some(format!("<w:r>{drawing}</w:r>{bookmark}")))
}
pub(super) fn finish(context: &WriteContext<'_>) -> Result<(), ExportError> {
    if context.shapes.groups.used_images.len() != context.shapes.groups.by_image.len() {
        return Err(super::invalid(
            "group image is missing its actual block or inline atom",
        ));
    }
    if context.shapes.groups.emitted.len() != context.shapes.groups.groups.len() {
        return Err(super::invalid(
            "Word drawing group was not emitted at its actual member anchor",
        ));
    }
    Ok(())
}
pub(super) fn native_ids(context: &WriteContext<'_>) -> Vec<u32> {
    context
        .shapes
        .groups
        .image_ids
        .values()
        .copied()
        .chain(
            context
                .shapes
                .groups
                .groups
                .values()
                .flat_map(|group| group.native_ids.values().copied()),
        )
        .collect()
}
