//! Edit individual native properties while preserving unrelated Office data.
use super::*;

fn changed(current: &Value, baseline: &Value, key: &str) -> bool {
    current.get(key) != baseline.get(key)
}
fn fill(node: &Element) -> bool {
    [
        "noFill",
        "solidFill",
        "gradFill",
        "blipFill",
        "pattFill",
        "grpFill",
    ]
    .iter()
    .any(|name| main(node, name))
}
fn rename_relationships(node: &mut Element, ids: &BTreeMap<String, String>) {
    let keys = node
        .attribute_namespaces
        .iter()
        .filter(|(_, namespace)| namespace.as_str() == REL_NS)
        .map(|(name, _)| name.clone())
        .collect::<Vec<_>>();
    for key in keys {
        if let Some(value) = node.attrs.get_mut(&key) {
            if let Some(id) = ids.get(value) {
                *value = id.clone();
            }
        }
    }
    for child in &mut node.children {
        rename_relationships(child, ids);
    }
}

pub(super) fn merge(
    shape: &Shape,
    id: u32,
    ids: &BTreeMap<String, u32>,
    source: &NativeSource,
) -> Result<NativeShape, String> {
    let current = semantic(shape)?;
    let baseline = &source.baseline;
    if !baseline.is_object() {
        return Err(invalid("native edit has no semantic baseline"));
    }
    for key in current
        .as_object()
        .unwrap()
        .keys()
        .chain(baseline.as_object().unwrap().keys())
    {
        if changed(&current, baseline, key)
            && ![
                "geometry",
                "placement",
                "source",
                "shapeData",
                "name",
                "description",
                "visible",
                "selectable",
            ]
            .contains(&key.as_str())
        {
            return Err(invalid(&format!(
                "native edit requires a typed adapter for {key}"
            )));
        }
    }
    let data = current.get("shapeData").unwrap_or(&Value::Null);
    let prior = baseline.get("shapeData").unwrap_or(&Value::Null);
    for key in data
        .as_object()
        .into_iter()
        .flatten()
        .map(|(key, _)| key)
        .chain(prior.as_object().into_iter().flatten().map(|(key, _)| key))
    {
        if changed(data, prior, key)
            && ![
                "version",
                "fill",
                "stroke",
                "effects",
                "text",
                "connector",
                "isTextBox",
            ]
            .contains(&key.as_str())
        {
            return Err(invalid(&format!(
                "native edit requires a typed adapter for shapeData.{key}"
            )));
        }
    }
    // Remove only the replay hook. The canonical writer remains the authority
    // for edited geometry, paints, connector bindings and text.
    let mut generated = shape.clone();
    if let Some(metadata) = generated.metadata.as_mut().and_then(Value::as_object_mut) {
        metadata.remove("officeShapeSource");
    }
    let mut generated = super::super::write(&generated, id, ids)?;
    let mut projected = xml::parse(&generated.anchor)?;
    let mut mapping = BTreeMap::new();
    for (index, resource) in generated.resources.iter_mut().enumerate() {
        let next = format!("rIdNativeEdit{id}Resource{}", index + 1);
        mapping.insert(resource.id.clone(), next.clone());
        resource.id = next;
    }
    rename_relationships(&mut projected, &mapping);
    let projected_body = projected
        .children
        .iter()
        .find(|node| drawing(node, "sp") || drawing(node, "cxnSp"))
        .ok_or_else(|| invalid("native edit produced no shape body"))?;
    let mut anchor = xml::parse(&source.anchor_xml)?;
    let original = anchor
        .children
        .iter()
        .find(|node| drawing(node, "sp") || drawing(node, "cxnSp"))
        .ok_or_else(|| invalid("native edit source has no shape body"))?;
    let mut body = anchor.detached_child(original);
    let connector_changed = changed(data, prior, "connector");
    fn rebind(
        node: &mut Element,
        id: u32,
        source: &NativeSource,
        ids: &BTreeMap<String, u32>,
        connector_changed: bool,
    ) -> Result<(), String> {
        if drawing(node, "cNvPr") {
            node.set_attr("id", id.to_string());
        }
        if !connector_changed && (main(node, "stCxn") || main(node, "endCxn")) {
            let target = node
                .attribute_ns("", "id")
                .and_then(|value| source.native_id_to_shape_id.get(value))
                .and_then(|value| ids.get(value))
                .ok_or_else(|| invalid("native connector target was removed"))?;
            node.set_attr("id", target.to_string());
        }
        for child in &mut node.children {
            rebind(child, id, source, ids, connector_changed)?;
        }
        Ok(())
    }
    rebind(&mut body, id, source, ids, connector_changed)?;
    let was_connector = drawing(&body, "cxnSp");
    let is_connector = drawing(projected_body, "cxnSp");
    if was_connector != is_connector {
        body.name = projected_body.name.clone();
        body.qualified_name = projected_body.qualified_name.clone();
        body.replace_children(
            |node| drawing(node, "nvSpPr") || drawing(node, "nvCxnSpPr"),
            projected_body
                .children
                .iter()
                .filter(|node| drawing(node, "nvSpPr") || drawing(node, "nvCxnSpPr"))
                .cloned()
                .collect(),
        );
    } else {
        for node in body
            .children
            .iter_mut()
            .filter(|node| drawing(node, "nvSpPr") || drawing(node, "nvCxnSpPr"))
        {
            if let Some(properties) = node.children.iter_mut().find(|node| drawing(node, "cNvPr")) {
                for (key, field) in [
                    ("name", "name"),
                    ("descr", "description"),
                    ("hidden", "visible"),
                ] {
                    if changed(&current, baseline, field) {
                        let value = projected_body
                            .descendants("cNvPr")
                            .first()
                            .and_then(|node| node.attribute_ns("", key))
                            .map(str::to_owned);
                        properties.attrs.remove(key);
                        properties.attribute_namespaces.remove(key);
                        if let Some(value) = value {
                            properties.set_attr(key, value);
                        }
                    }
                }
            }
            for properties in node
                .children
                .iter_mut()
                .filter(|node| drawing(node, "cNvSpPr") || drawing(node, "cNvCxnSpPr"))
            {
                if connector_changed {
                    let next = projected_body
                        .descendants(if is_connector {
                            "cNvCxnSpPr"
                        } else {
                            "cNvSpPr"
                        })
                        .into_iter()
                        .next();
                    properties.replace_children(
                        |node| main(node, "stCxn") || main(node, "endCxn"),
                        next.iter()
                            .flat_map(|node| node.children.iter())
                            .filter(|node| main(node, "stCxn") || main(node, "endCxn"))
                            .cloned()
                            .collect(),
                    );
                }
                if changed(&current, baseline, "selectable") {
                    let lock = if is_connector {
                        "cxnSpLocks"
                    } else {
                        "spLocks"
                    };
                    let next = projected_body.descendants(lock).into_iter().next();
                    if let Some(existing) =
                        properties.children.iter_mut().find(|node| main(node, lock))
                    {
                        existing.attrs.remove("noSelect");
                        existing.attribute_namespaces.remove("noSelect");
                        if let Some(value) = next
                            .as_ref()
                            .and_then(|node| node.attribute_ns("", "noSelect"))
                        {
                            existing.set_attr("noSelect", value);
                        }
                    } else if let Some(next) = next {
                        properties.push(next);
                    }
                }
                if changed(data, prior, "isTextBox") {
                    properties.attrs.remove("txBox");
                    properties.attribute_namespaces.remove("txBox");
                    if data.get("isTextBox").and_then(Value::as_bool) == Some(true) {
                        properties.set_attr("txBox", "1");
                    }
                }
            }
        }
    }
    let frame = shape
        .office_shape_transform
        .as_ref()
        .unwrap_or(&shape.geometry);
    let geometry_changed = changed(&current, baseline, "geometry")
        || changed(&current, baseline, "placement")
        || source.flattened_group;
    let properties = body
        .children
        .iter_mut()
        .find(|node| drawing(node, "spPr"))
        .ok_or_else(|| invalid("native edit source has no shape properties"))?;
    let next = child(projected_body, "spPr")
        .ok_or_else(|| invalid("native edit has no projected properties"))?;
    if geometry_changed {
        properties.replace_children(
            |node| main(node, "xfrm"),
            next.children
                .iter()
                .filter(|node| main(node, "xfrm"))
                .cloned()
                .collect(),
        );
    }
    if changed(&current, baseline, "source")
        || geometry_changed && shape.office_shape_geometry.is_some()
    {
        properties.replace_children(
            |node| main(node, "prstGeom") || main(node, "custGeom"),
            next.children
                .iter()
                .filter(|node| main(node, "prstGeom") || main(node, "custGeom"))
                .cloned()
                .collect(),
        );
    }
    if changed(data, prior, "fill") {
        properties.replace_children(
            fill,
            next.children
                .iter()
                .filter(|node| fill(node))
                .cloned()
                .collect(),
        );
    }
    if changed(data, prior, "stroke") || connector_changed {
        properties.replace_children(
            |node| main(node, "ln"),
            next.children
                .iter()
                .filter(|node| main(node, "ln"))
                .cloned()
                .collect(),
        );
    }
    if changed(data, prior, "effects") {
        let effect = |node: &Element| {
            ["effectLst", "effectDag", "scene3d", "sp3d"]
                .iter()
                .any(|name| main(node, name))
        };
        properties.replace_children(
            effect,
            next.children
                .iter()
                .filter(|node| effect(node))
                .cloned()
                .collect(),
        );
    }
    properties.order_children(&[
        "xfrm",
        "prstGeom",
        "custGeom",
        "noFill",
        "solidFill",
        "gradFill",
        "blipFill",
        "pattFill",
        "grpFill",
        "ln",
        "effectLst",
        "effectDag",
        "scene3d",
        "sp3d",
        "extLst",
    ]);
    if changed(data, prior, "text") {
        body.replace_children(
            |node| drawing(node, "txBody"),
            projected_body
                .children
                .iter()
                .filter(|node| drawing(node, "txBody"))
                .cloned()
                .collect(),
        );
    }
    body.order_children(&["nvSpPr", "nvCxnSpPr", "spPr", "style", "txBody", "extLst"]);
    let rendered = if geometry_changed {
        geometry::anchor(shape, &body.render(), frame)?
    } else {
        anchor.replace_children(
            |node| drawing(node, "sp") || drawing(node, "cxnSp"),
            vec![body],
        );
        anchor.render()
    };
    let mut used = std::collections::BTreeSet::new();
    fn references(node: &Element, used: &mut std::collections::BTreeSet<String>) {
        for (key, value) in &node.attrs {
            if node
                .attribute_namespaces
                .get(key)
                .is_some_and(|namespace| namespace == REL_NS)
            {
                used.insert(value.clone());
            }
        }
        for child in &node.children {
            references(child, used);
        }
    }
    references(&xml::parse(&rendered)?, &mut used);
    let mut resources = source.resources.clone();
    resources.extend(generated.resources);
    resources.retain(|resource| used.contains(&resource.id));
    let mut unmapped = source.unresolved.clone();
    unmapped.extend(generated.unmapped);
    unmapped.sort();
    unmapped.dedup();
    Ok(NativeShape {
        anchor: rendered,
        resources,
        unmapped,
    })
}
