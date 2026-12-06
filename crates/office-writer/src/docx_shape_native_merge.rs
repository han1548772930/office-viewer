//! Apply author changes to current native Word shapes without discarding
//! unrelated fields, table cells, revisions, effects or extension markup.
use super::*;

fn property<'a>(value: &'a Value, key: &str) -> &'a Value {
    value
        .get("shapeData")
        .and_then(|data| data.get(key))
        .unwrap_or(&Value::Null)
}
fn changed(author: &Value, baseline: &Value, key: &str) -> bool {
    property(author, key) != property(baseline, key)
}
fn object_mut(drawing: &mut Element) -> Result<&mut Element, ExportError> {
    let wp = drawing
        .children
        .iter_mut()
        .find(|node| {
            node.namespace == contract::WP_NS && ["inline", "anchor"].contains(&node.name.as_str())
        })
        .ok_or_else(|| invalid("native Word object has no actual placement"))?;
    let graphic = wp
        .children
        .iter_mut()
        .find(|node| shapes::native::main(node, "graphic"))
        .ok_or_else(|| invalid("native Word object has no graphic"))?;
    let data = graphic
        .children
        .iter_mut()
        .find(|node| shapes::native::main(node, "graphicData"))
        .ok_or_else(|| invalid("native Word object has no graphicData"))?;
    data.children
        .first_mut()
        .ok_or_else(|| invalid("native Word object has no graphical content"))
}
fn child_mut<'a>(node: &'a mut Element, name: &str) -> Option<&'a mut Element> {
    node.children.iter_mut().find(|node| node.name == name)
}
fn replace_properties(target: &mut Element, generated: &Element, names: &[&str]) {
    target.replace_children(
        |node| names.contains(&node.name.as_str()) && node.namespace == shapes::MAIN_NS,
        generated
            .children
            .iter()
            .filter(|node| names.contains(&node.name.as_str()) && node.namespace == shapes::MAIN_NS)
            .cloned()
            .collect(),
    );
}
pub(super) fn merge(
    context: &mut WriteContext<'_>,
    author: &Value,
    baseline: &Value,
    native_id: u32,
    drawing: &mut Element,
) -> Result<(), ExportError> {
    let mut shape: shapes::Shape =
        serde_json::from_value(author.clone()).map_err(|error| invalid(&error.to_string()))?;
    // The Word native source is authoritative here. A shared XDR source from a
    // group must not short-circuit this fresh geometry/paint projection.
    if let Some(metadata) = shape.metadata.as_mut().and_then(Value::as_object_mut) {
        metadata.remove("officeShapeSource");
    }
    let mut generated =
        shapes::write(&shape, native_id, &context.shapes.ids).map_err(ExportError::invalid)?;
    let mut anchor = xml::parse(&generated.anchor).map_err(ExportError::invalid)?;
    groups::bind(context, &mut anchor, &mut generated.resources, native_id)?;
    let mut projected =
        xml::parse(&word_drawing(&shape, native_id, &anchor)?).map_err(ExportError::invalid)?;
    if changed(author, baseline, "text") {
        text::apply(context, &mut projected, author)?;
    }
    let geometry_changed = author.get("geometry") != baseline.get("geometry")
        || author
            .get("metadata")
            .and_then(|metadata| metadata.get("officeDocumentShapeSource"))
            .and_then(|source| source.get("flattenedGroup"))
            .and_then(Value::as_bool)
            == Some(true);
    let source_changed = author.get("source") != baseline.get("source");
    let projected_object = object_mut(&mut projected)?.clone();
    let current = object_mut(drawing)?;
    if current.is(contract::WPS_NS, "wsp") {
        if let (Some(properties), Some(generated)) = (
            child_mut(current, "spPr"),
            projected_object
                .children
                .iter()
                .find(|node| node.name == "spPr"),
        ) {
            if geometry_changed {
                replace_properties(properties, generated, &["xfrm"]);
            }
            if source_changed {
                replace_properties(properties, generated, &["prstGeom", "custGeom"]);
            }
            if changed(author, baseline, "fill") {
                replace_properties(
                    properties,
                    generated,
                    &[
                        "noFill",
                        "solidFill",
                        "gradFill",
                        "blipFill",
                        "pattFill",
                        "grpFill",
                    ],
                );
            }
            if changed(author, baseline, "stroke") || changed(author, baseline, "connector") {
                replace_properties(properties, generated, &["ln"]);
            }
            if changed(author, baseline, "effects") {
                replace_properties(
                    properties,
                    generated,
                    &["effectLst", "effectDag", "scene3d", "sp3d"],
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
        }
        if changed(author, baseline, "text") {
            current.replace_children(
                |node| {
                    ["txbx", "linkedTxbx", "bodyPr"].contains(&node.name.as_str())
                        && node.namespace == contract::WPS_NS
                },
                projected_object
                    .children
                    .iter()
                    .filter(|node| {
                        ["txbx", "linkedTxbx", "bodyPr"].contains(&node.name.as_str())
                            && node.namespace == contract::WPS_NS
                    })
                    .cloned()
                    .collect(),
            );
        }
        if changed(author, baseline, "connector")
            || author.get("selectable") != baseline.get("selectable")
        {
            current.replace_children(
                |node| {
                    ["cNvSpPr", "cNvCnPr"].contains(&node.name.as_str())
                        && node.namespace == contract::WPS_NS
                },
                projected_object
                    .children
                    .iter()
                    .filter(|node| {
                        ["cNvSpPr", "cNvCnPr"].contains(&node.name.as_str())
                            && node.namespace == contract::WPS_NS
                    })
                    .cloned()
                    .collect(),
            );
        }
        current.order_children(&[
            "cNvPr",
            "cNvSpPr",
            "cNvCnPr",
            "spPr",
            "style",
            "extLst",
            "txbx",
            "linkedTxbx",
            "bodyPr",
        ]);
    } else if current.is(contract::WPG_NS, "wgp") {
        // Unknown mixed groups remain real native groups. Applying a new outer
        // viewport transforms every original native member together, including
        // picture/chart/contentPart members the shape engine does not own.
        if geometry_changed {
            let old_width = baseline
                .get("geometry")
                .and_then(|value| value.get("width"))
                .and_then(Value::as_f64)
                .unwrap_or(shape.geometry.width);
            let old_height = baseline
                .get("geometry")
                .and_then(|value| value.get("height"))
                .and_then(Value::as_f64)
                .unwrap_or(shape.geometry.height);
            let transform =
                shapes::geometry::transform(&shape.geometry).map_err(ExportError::invalid)?;
            let mut transform = xml::parse(&format!(
                "<root xmlns:a=\"{}\">{transform}</root>",
                shapes::MAIN_NS
            ))
            .map_err(ExportError::invalid)?
            .children
            .into_iter()
            .next()
            .ok_or_else(|| invalid("missing group transform"))?;
            for (tag, x, y) in [
                ("chOff", 0, 0),
                (
                    "chExt",
                    shapes::emu(old_width).map_err(ExportError::invalid)?.max(1),
                    shapes::emu(old_height)
                        .map_err(ExportError::invalid)?
                        .max(1),
                ),
            ] {
                let mut item = Element::prefixed(shapes::MAIN_NS, "a", tag);
                item.set_attr(if tag == "chOff" { "x" } else { "cx" }, x.to_string());
                item.set_attr(if tag == "chOff" { "y" } else { "cy" }, y.to_string());
                transform.push(item);
            }
            let mut original = current.clone();
            original.name = "grpSp".into();
            original.qualified_name = "wpg:grpSp".into();
            let mut identity = Element::prefixed(contract::WPG_NS, "wpg", "cNvPr");
            let nested_id = context.shapes.next_id;
            context.shapes.next_id = nested_id
                .checked_add(1)
                .ok_or_else(|| invalid("native group ID overflow"))?;
            identity.set_attr("id", nested_id.to_string());
            identity.set_attr("name", "Native group content");
            original.insert_before(|_| true, identity);
            let mut outer = Element::prefixed(contract::WPG_NS, "wpg", "wgp");
            outer.push(Element::prefixed(contract::WPG_NS, "wpg", "cNvGrpSpPr"));
            let mut properties = Element::prefixed(contract::WPG_NS, "wpg", "grpSpPr");
            properties.push(transform);
            outer.push(properties);
            outer.push(original);
            *current = outer;
        }
        if changed(author, baseline, "text") || source_changed {
            return Err(invalid(
                "whole native group content must be edited through its real member owners",
            ));
        }
        let generated_properties = projected_object
            .children
            .iter()
            .find(|node| node.name == "spPr");
        fn paint_members(
            node: &mut Element,
            generated: &Element,
            fill: bool,
            stroke: bool,
            effects: bool,
        ) {
            if node.name == "spPr"
                && [
                    contract::WPS_NS,
                    "http://schemas.openxmlformats.org/drawingml/2006/picture",
                ]
                .contains(&node.namespace.as_str())
            {
                if fill && node.namespace == contract::WPS_NS {
                    replace_properties(
                        node,
                        generated,
                        &[
                            "noFill",
                            "solidFill",
                            "gradFill",
                            "blipFill",
                            "pattFill",
                            "grpFill",
                        ],
                    );
                }
                if stroke {
                    replace_properties(node, generated, &["ln"]);
                }
                if effects {
                    replace_properties(
                        node,
                        generated,
                        &["effectLst", "effectDag", "scene3d", "sp3d"],
                    );
                }
                node.order_children(&[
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
            }
            for child in &mut node.children {
                paint_members(child, generated, fill, stroke, effects);
            }
        }
        if let Some(properties) = generated_properties {
            paint_members(
                current,
                properties,
                changed(author, baseline, "fill"),
                changed(author, baseline, "stroke"),
                changed(author, baseline, "effects"),
            );
        }
        if author.get("selectable") != baseline.get("selectable") {
            if let Some(nonvisual) = current
                .children
                .iter_mut()
                .find(|node| node.is(contract::WPG_NS, "cNvGrpSpPr"))
            {
                let mut locks = Element::prefixed(shapes::MAIN_NS, "a", "grpSpLocks");
                locks.set_attr(
                    "noSelect",
                    if author.get("selectable").and_then(Value::as_bool) == Some(false) {
                        "1"
                    } else {
                        "0"
                    },
                );
                nonvisual
                    .replace_children(|node| shapes::native::main(node, "grpSpLocks"), vec![locks]);
            }
        }
    } else {
        return Err(invalid(
            "native drawing object needs its typed edit adapter",
        ));
    }
    let semantic = contract::semantic(author);
    let source_placement = semantic.get("placement") != baseline.get("placement");
    if source_placement || geometry_changed {
        let next = projected
            .children
            .iter()
            .find(|node| {
                node.namespace == contract::WP_NS
                    && ["inline", "anchor"].contains(&node.name.as_str())
            })
            .ok_or_else(|| invalid("projected Word placement is missing"))?;
        let previous = drawing
            .children
            .iter_mut()
            .find(|node| {
                node.namespace == contract::WP_NS
                    && ["inline", "anchor"].contains(&node.name.as_str())
            })
            .unwrap();
        if source_placement {
            previous.name = next.name.clone();
            previous.qualified_name = next.qualified_name.clone();
            for key in [
                "simplePos",
                "relativeHeight",
                "behindDoc",
                "locked",
                "layoutInCell",
                "allowOverlap",
                "distT",
                "distB",
                "distL",
                "distR",
            ] {
                previous.remove_attr(key);
                if let Some(value) = next.attrs.get(key) {
                    previous.set_attr(key, value);
                }
            }
            previous.replace_children(
                |node| {
                    node.namespace == contract::WP_NS
                        && [
                            "simplePos",
                            "positionH",
                            "positionV",
                            "wrapNone",
                            "wrapSquare",
                            "wrapTopAndBottom",
                            "wrapTight",
                            "wrapThrough",
                        ]
                        .contains(&node.name.as_str())
                },
                next.children
                    .iter()
                    .filter(|node| {
                        node.namespace == contract::WP_NS
                            && [
                                "simplePos",
                                "positionH",
                                "positionV",
                                "wrapNone",
                                "wrapSquare",
                                "wrapTopAndBottom",
                            ]
                            .contains(&node.name.as_str())
                    })
                    .cloned()
                    .collect(),
            );
        }
        if geometry_changed {
            previous.replace_children(
                |node| node.is(contract::WP_NS, "extent"),
                next.children
                    .iter()
                    .filter(|node| node.is(contract::WP_NS, "extent"))
                    .cloned()
                    .collect(),
            );
        }
        previous.order_children(&[
            "simplePos",
            "positionH",
            "positionV",
            "extent",
            "effectExtent",
            "wrapNone",
            "wrapSquare",
            "wrapTight",
            "wrapThrough",
            "wrapTopAndBottom",
            "docPr",
            "cNvGraphicFramePr",
            "graphic",
            "sizeRelH",
            "sizeRelV",
        ]);
    }
    for code in generated
        .unmapped
        .into_iter()
        .filter(|code| code != "SHEET_SHAPE_NATIVE_STRUCTURED_TEXT_PENDING")
    {
        context
            .warnings
            .push(ExportWarning::new("DOCUMENT_SHAPE_NATIVE_PROJECTION", code));
    }
    if author
        .get("shapeData")
        .and_then(|data| data.get("text"))
        .and_then(|text| text.get("geometry"))
        .is_some()
    {
        text::independent(context, drawing, author, native_id)?;
    }
    Ok(())
}
