//! A chart extracted from an otherwise unknown native group still has one
//! real drawing owner. Overlay its current editable frame/data into that owner.
use crate::ExportError;
use crate::opc::Package;
use crate::xlsx::ChartInput;
use office_io_common::conditional_format_xml::{self as xml, Element};
use office_io_common::sheet_shape as contract;
use std::collections::{BTreeMap, BTreeSet};

pub(super) fn integrate(
    drawing: String,
    index: usize,
    source: &mut contract::Source,
    charts: &[(&ChartInput, usize)],
    package: &Package,
    path: &str,
) -> Result<String, ExportError> {
    let mut root = xml::parse(&drawing).map_err(ExportError::invalid)?;
    let mut direct = BTreeMap::new();
    for (anchor_index, anchor) in root.children.iter().enumerate() {
        let bodies = anchor.descendants("graphicFrame");
        let Some(body) = bodies
            .iter()
            .find(|node| !node.descendants("chart").is_empty())
        else {
            continue;
        };
        let Some(native_id) = contract::native::anchor_ids(anchor)
            .map_err(ExportError::invalid)?
            .first()
            .copied()
            .map(|id| id as usize)
        else {
            continue;
        };
        if let Some((chart, _)) = native_id
            .checked_sub(1)
            .and_then(|position| charts.get(position))
        {
            direct.insert(
                chart.id.clone(),
                (anchor_index, native_id as u32, anchor.detached_child(body)),
            );
        }
    }
    let mut consumed = BTreeSet::new();
    let mut links = BTreeMap::<u32, u32>::new();
    for projection in source
        .retained_anchors
        .iter_mut()
        .filter(|projection| projection.office_sheet_id == (index + 1) as u32)
    {
        let Some(anchor) = root.children.iter_mut().find(|anchor| {
            contract::native::anchor_ids(anchor)
                .is_ok_and(|ids| ids.first() == Some(&projection.native_id))
        }) else {
            continue;
        };
        fn walk(
            node: &mut Element,
            parent: &contract::Matrix,
            owners: &BTreeMap<String, String>,
            direct: &BTreeMap<String, (usize, u32, Element)>,
            charts: &[(&ChartInput, usize)],
            consumed: &mut BTreeSet<usize>,
            links: &mut BTreeMap<u32, u32>,
        ) -> Result<(), ExportError> {
            let world = if contract::native::drawing(node, "grpSp") {
                contract::native_groups::multiply(
                    parent,
                    &contract::native_groups::transform(node)
                        .map_err(ExportError::invalid)?
                        .0,
                )
            } else {
                parent.clone()
            };
            if contract::native::drawing(node, "graphicFrame")
                && !node.descendants("chart").is_empty()
            {
                let previous = node
                    .descendants("cNvPr")
                    .first()
                    .and_then(|node| node.attribute_ns("", "id"))
                    .and_then(|value| value.parse::<u32>().ok())
                    .ok_or_else(|| {
                        ExportError::invalid("retained chart has no drawing identity")
                    })?;
                let Some(id) = owners.get(&previous.to_string()) else {
                    return Ok(());
                };
                let Some((anchor_index, native_id, body)) = direct.get(id) else {
                    return Ok(());
                };
                if !consumed.insert(*anchor_index) {
                    return Err(ExportError::invalid(
                        "a chart has multiple retained drawing owners",
                    ));
                }
                let chart = charts
                    .iter()
                    .find_map(|(chart, _)| (chart.id == *id).then_some(*chart))
                    .ok_or_else(|| ExportError::invalid("retained chart has no typed author"))?;
                let mut frame =
                    chart
                        .drawing_geometry
                        .clone()
                        .unwrap_or_else(|| contract::Affine {
                            width: chart.size.width,
                            height: chart.size.height,
                            matrix: contract::Matrix {
                                a: 1.0,
                                b: 0.0,
                                c: 0.0,
                                d: 1.0,
                                e: chart.position.x,
                                f: chart.position.y,
                            },
                        });
                frame.matrix = contract::native_groups::multiply(
                    &contract::geometry::inverse(&world).map_err(ExportError::invalid)?,
                    &frame.matrix,
                );
                let (child, parent) =
                    contract::geometry::split_affine(&frame).map_err(ExportError::invalid)?;
                let mut body = body.clone();
                if let Some(properties) = body
                    .children
                    .iter_mut()
                    .find(|node| contract::native::drawing(node, "nvGraphicFramePr"))
                    .and_then(|node| {
                        node.children
                            .iter_mut()
                            .find(|node| contract::native::drawing(node, "cNvPr"))
                    })
                {
                    properties.set_attr("id", native_id.to_string());
                }
                let mut transform = xml::parse(&format!(
                    "<a:root xmlns:a=\"{}\">{}</a:root>",
                    contract::MAIN_NS,
                    contract::geometry::transform(&child).map_err(ExportError::invalid)?
                ))
                .map_err(ExportError::invalid)?
                .children
                .remove(0);
                transform.namespace = contract::DRAWING_NS.into();
                transform.qualified_name = "xdr:xfrm".into();
                body.replace_children(
                    |node| contract::native::drawing(node, "xfrm"),
                    vec![transform],
                );
                links.insert(previous, *native_id);
                *node = if let Some(parent) = parent {
                    xml::parse(
                        &contract::geometry::affine_group(&parent, previous, &body.render())
                            .map_err(ExportError::invalid)?,
                    )
                    .map_err(ExportError::invalid)?
                } else {
                    body
                };
                return Ok(());
            }
            for child in &mut node.children {
                walk(child, &world, owners, direct, charts, consumed, links)?;
            }
            Ok(())
        }
        let identity = contract::Matrix {
            a: 1.0,
            b: 0.0,
            c: 0.0,
            d: 1.0,
            e: 0.0,
            f: 0.0,
        };
        walk(
            anchor,
            &identity,
            &projection.source.native_id_to_shape_id,
            &direct,
            charts,
            &mut consumed,
            &mut links,
        )?;
    }
    fn connections(node: &mut Element, links: &BTreeMap<u32, u32>) {
        if contract::native::main(node, "stCxn") || contract::native::main(node, "endCxn") {
            if let Some(next) = node
                .attribute_ns("", "id")
                .and_then(|value| value.parse::<u32>().ok())
                .and_then(|id| links.get(&id))
            {
                node.set_attr("id", next.to_string());
            }
        }
        for child in &mut node.children {
            connections(child, links);
        }
    }
    connections(&mut root, &links);
    for projection in source
        .retained_anchors
        .iter_mut()
        .filter(|projection| projection.office_sheet_id == (index + 1) as u32)
    {
        let Some(anchor) = root.children.iter().find(|anchor| {
            contract::native::anchor_ids(anchor)
                .is_ok_and(|ids| ids.first() == Some(&projection.native_id))
        }) else {
            continue;
        };
        let dependencies = package.drawing_dependencies(path, anchor)?;
        projection.source.anchor_xml = anchor.render();
        projection.source.resources = dependencies
            .image_resources()
            .map_err(ExportError::invalid)?;
        projection.source.package = Some(dependencies);
        projection.fingerprint = contract::fingerprint(anchor, &projection.source.resources)
            .map_err(ExportError::invalid)?;
        let previous = std::mem::take(&mut projection.source.native_id_to_shape_id);
        for (key, value) in previous {
            let key = key
                .parse::<u32>()
                .ok()
                .and_then(|id| links.get(&id))
                .map(u32::to_string)
                .unwrap_or(key);
            projection.source.native_id_to_shape_id.insert(key, value);
        }
    }
    let mut next = root.clone();
    next.children.clear();
    next.content.clear();
    for (anchor_index, anchor) in root.children.into_iter().enumerate() {
        if !consumed.contains(&anchor_index) {
            next.push(anchor);
        }
    }
    Ok(next.render())
}
