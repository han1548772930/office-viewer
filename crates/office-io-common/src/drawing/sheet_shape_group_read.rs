//! Native shape groups share one affine decoder in the Sheets and Docs hosts.
//! Only actual shapes/connectors enter this adapter. Other drawing types keep
//! their complete native owner until their corresponding typed adapter runs.
use super::native::{child, drawing, main};
use super::{
    Affine, DRAWING_NS, MAX_BYTES, MAX_SHAPES, Matrix, REL_NS, Resource, Shape, invalid, limit,
    native, semantic,
};
use crate::conditional_format_xml::Element;
use serde_json::{Value, json};
use std::collections::{BTreeMap, BTreeSet};

pub struct GroupRead {
    pub shapes: Vec<Shape>,
    pub images: Vec<Value>,
    pub charts: Vec<Value>,
    pub groups: Vec<Value>,
    pub root: Value,
}
fn identity() -> Matrix {
    Matrix {
        a: 1.0,
        b: 0.0,
        c: 0.0,
        d: 1.0,
        e: 0.0,
        f: 0.0,
    }
}
fn references(node: &Element, out: &mut BTreeSet<String>) {
    for (name, value) in &node.attrs {
        if node
            .attribute_namespaces
            .get(name)
            .is_some_and(|namespace| namespace == REL_NS)
        {
            out.insert(value.clone());
        }
    }
    for child in &node.children {
        references(child, out);
    }
}
pub fn multiply(left: &Matrix, right: &Matrix) -> Matrix {
    Matrix {
        a: left.a * right.a + left.c * right.b,
        b: left.b * right.a + left.d * right.b,
        c: left.a * right.c + left.c * right.d,
        d: left.b * right.c + left.d * right.d,
        e: left.a * right.e + left.c * right.f + left.e,
        f: left.b * right.e + left.d * right.f + left.f,
    }
}
fn number(node: &Element, key: &str, default: f64) -> Result<f64, String> {
    node.attribute_ns("", key)
        .map(|value| {
            value
                .parse::<f64>()
                .ok()
                .filter(|v| v.is_finite() && v.abs() <= 1e16)
                .ok_or_else(|| invalid("invalid native group coordinate"))
        })
        .transpose()
        .map(|value| value.unwrap_or(default))
}
fn vector(node: &Element, name: &str, x: &str, y: &str) -> Result<(f64, f64), String> {
    let value = child(node, name).ok_or_else(|| invalid("native group transform is incomplete"))?;
    Ok((
        number(value, x, 0.0)? / 9525.0,
        number(value, y, 0.0)? / 9525.0,
    ))
}
pub fn transform(group: &Element) -> Result<(Matrix, Affine), String> {
    let properties =
        child(group, "grpSpPr").ok_or_else(|| invalid("native group has no properties"))?;
    let node = child(properties, "xfrm").ok_or_else(|| invalid("native group has no transform"))?;
    let (x, y) = vector(node, "off", "x", "y")?;
    let (w, h) = vector(node, "ext", "cx", "cy")?;
    let (cx, cy) = vector(node, "chOff", "x", "y")?;
    let (cw, ch) = vector(node, "chExt", "cx", "cy")?;
    if [w, h, cw, ch].iter().any(|v| *v <= 0.0) {
        return Err(invalid("native group has a nonpositive coordinate basis"));
    }
    let (sin, cos) = (number(node, "rot", 0.0)? / 60000.0).to_radians().sin_cos();
    let sx = if node
        .attribute_ns("", "flipH")
        .is_some_and(|v| v == "1" || v == "true")
    {
        -1.0
    } else {
        1.0
    };
    let sy = if node
        .attribute_ns("", "flipV")
        .is_some_and(|v| v == "1" || v == "true")
    {
        -1.0
    } else {
        1.0
    };
    let (a, b, c, d) = (cos * sx, sin * sx, -sin * sy, cos * sy);
    let frame = Affine {
        width: w,
        height: h,
        matrix: Matrix {
            a,
            b,
            c,
            d,
            e: x + w / 2.0 - a * w / 2.0 - c * h / 2.0,
            f: y + h / 2.0 - b * w / 2.0 - d * h / 2.0,
        },
    };
    frame.validate()?;
    let map = multiply(
        &frame.matrix,
        &Matrix {
            a: w / cw,
            b: 0.0,
            c: 0.0,
            d: h / ch,
            e: -cx * w / cw,
            f: -cy * h / ch,
        },
    );
    Ok((map, frame))
}
fn chart_frame(
    node: &Element,
    parent: &Matrix,
    anchor_extent: Option<(f64, f64)>,
) -> Result<Affine, String> {
    let transform = child(node, "xfrm").ok_or_else(|| invalid("native chart has no transform"))?;
    member_frame(transform, parent, anchor_extent)
}

pub fn ink_frame(part: &Element) -> Result<Affine, String> {
    let transform = part.children.iter().find(|node| {
        node.name == "xfrm" && (node.namespace == part.namespace || main(node, "xfrm"))
    }).ok_or_else(|| invalid("group ink has no transform"))?;
    member_frame(transform, &identity(), None)
}

fn member_frame(
    transform: &Element,
    parent: &Matrix,
    anchor_extent: Option<(f64, f64)>,
) -> Result<Affine, String> {
    let (x, y) = vector(transform, "off", "x", "y")?;
    let (mut width, mut height) = vector(transform, "ext", "cx", "cy")?;
    // Excel stores direct absolute chart frames with a zero local extent.
    // Their containing anchor owns the actual size; grouped children continue
    // to require a nonzero local coordinate frame.
    if width == 0.0 && height == 0.0 {
        if let Some((w, h)) = anchor_extent {
            width = w;
            height = h;
        }
    }
    let (sin, cos) = (number(transform, "rot", 0.0)? / 60000.0)
        .to_radians()
        .sin_cos();
    let sx = if transform
        .attribute_ns("", "flipH")
        .is_some_and(|value| value == "1" || value == "true")
    {
        -1.0
    } else {
        1.0
    };
    let sy = if transform
        .attribute_ns("", "flipV")
        .is_some_and(|value| value == "1" || value == "true")
    {
        -1.0
    } else {
        1.0
    };
    let (a, b, c, d) = (cos * sx, sin * sx, -sin * sy, cos * sy);
    let mut frame = Affine {
        width,
        height,
        matrix: Matrix {
            a,
            b,
            c,
            d,
            e: x + width / 2.0 - a * width / 2.0 - c * height / 2.0,
            f: y + height / 2.0 - b * width / 2.0 - d * height / 2.0,
        },
    };
    frame.matrix = multiply(parent, &frame.matrix);
    frame.validate()?;
    Ok(frame)
}
/** Current chart frame geometry is independent from whether the containing
 * group's author proof matches. Changing a native transform always wins. */
pub fn chart_frames(anchor: &Element) -> Result<Vec<(u32, Affine)>, String> {
    fn walk(
        node: &Element,
        parent: &Matrix,
        anchor_extent: Option<(f64, f64)>,
        result: &mut Vec<(u32, Affine)>,
    ) -> Result<(), String> {
        let matrix = if drawing(node, "grpSp") {
            multiply(parent, &transform(node)?.0)
        } else {
            parent.clone()
        };
        if drawing(node, "graphicFrame") && !node.descendants("chart").is_empty() {
            let id = node
                .descendants("cNvPr")
                .first()
                .and_then(|node| node.attribute_ns("", "id"))
                .and_then(|value| value.parse::<u32>().ok())
                .ok_or_else(|| invalid("native chart has no drawing identity"))?;
            result.push((id, chart_frame(node, &matrix, anchor_extent)?));
            return Ok(());
        }
        for child in &node.children {
            walk(child, &matrix, None, result)?;
        }
        Ok(())
    }
    let mut result = Vec::new();
    let mut parent = identity();
    if drawing(anchor, "absoluteAnchor") {
        if let Some(position) = child(anchor, "pos") {
            parent.e = number(position, "x", 0.0)? / 9525.0;
            parent.f = number(position, "y", 0.0)? / 9525.0;
        }
    }
    // Group transforms already own their absolute offset. The outer anchor is
    // a bounds declaration and must not be applied a second time.
    if anchor.children.iter().any(|node| drawing(node, "grpSp")) {
        parent = identity();
    }
    if !drawing(anchor, "absoluteAnchor")
        && !anchor.children.iter().any(|node| drawing(node, "grpSp"))
    {
        return Ok(result);
    }
    let extent = if drawing(anchor, "absoluteAnchor")
        && !anchor.children.iter().any(|node| drawing(node, "grpSp"))
    {
        Some(vector(anchor, "ext", "cx", "cy")?)
    } else {
        None
    };
    for node in &anchor.children {
        walk(node, &parent, extent, &mut result)?;
    }
    Ok(result)
}
pub fn supported(group: &Element) -> bool {
    drawing(group, "grpSp")
        && group.children.iter().all(|node| {
            drawing(node, "nvGrpSpPr")
                || drawing(node, "grpSpPr")
                || drawing(node, "extLst")
                || main(node, "extLst")
                || drawing(node, "sp")
                || drawing(node, "cxnSp")
                || drawing(node, "pic")
                || native::grouped_ink_part(node).is_some()
                || drawing(node, "graphicFrame")
                    && (!node.descendants("chart").is_empty()
                        || !node.descendants("relIds").is_empty())
                || drawing(node, "grpSp") && supported(node)
        })
        && child(group, "grpSpPr").is_some_and(|properties| child(properties, "xfrm").is_some())
}
pub fn read(
    anchor: &Element,
    sheet_id: &str,
    resources: Vec<Resource>,
    ids: &BTreeMap<String, String>,
    prefix: &str,
) -> Result<GroupRead, String> {
    read_with_embedded_shapes(anchor, sheet_id, resources, ids, prefix, &BTreeMap::new())
}
pub fn read_with_embedded_shapes(
    anchor: &Element,
    sheet_id: &str,
    resources: Vec<Resource>,
    ids: &BTreeMap<String, String>,
    prefix: &str,
    embedded: &BTreeMap<u32, Shape>,
) -> Result<GroupRead, String> {
    let group = anchor
        .children
        .iter()
        .find(|node| drawing(node, "grpSp"))
        .ok_or_else(|| invalid("missing native shape group"))?;
    if !supported(group) {
        return Err(invalid(
            "native group includes drawing types requiring another typed adapter",
        ));
    }
    let mut result = GroupRead {
        shapes: Vec::new(),
        images: Vec::new(),
        charts: Vec::new(),
        groups: Vec::new(),
        root: Value::Null,
    };
    let mut seen = BTreeSet::new();
    fn visit(
        group: &Element,
        parent: &Matrix,
        sheet_id: &str,
        resources: &[Resource],
        ids: &BTreeMap<String, String>,
        prefix: &str,
        embedded: &BTreeMap<u32, Shape>,
        seen: &mut BTreeSet<u32>,
        bytes: &mut usize,
        out: &mut GroupRead,
    ) -> Result<Value, String> {
        let nv = child(group, "nvGrpSpPr")
            .and_then(|node| child(node, "cNvPr"))
            .ok_or_else(|| invalid("native group has no identity"))?;
        let native_id = nv
            .attribute_ns("", "id")
            .and_then(|value| value.parse::<u32>().ok())
            .filter(|id| *id > 0)
            .ok_or_else(|| invalid("invalid native group identity"))?;
        if !seen.insert(native_id) || seen.len() > MAX_SHAPES {
            return Err(invalid("duplicate or excessive native group identity"));
        }
        let id = format!("{prefix}-group-{native_id}");
        let (map, mut frame) = transform(group)?;
        frame.matrix = multiply(parent, &frame.matrix);
        frame.validate()?;
        let world = multiply(parent, &map);
        let mut members = Vec::new();
        for node in &group.children {
            if drawing(node, "grpSp") {
                members.push(visit(
                    node, &world, sheet_id, resources, ids, prefix, embedded, seen, bytes, out,
                )?);
                continue;
            }
            let ink = native::grouped_ink_part(node);
            if ink.is_none()
                && !drawing(node, "sp")
                && !drawing(node, "cxnSp")
                && !drawing(node, "pic")
                && !drawing(node, "graphicFrame")
            {
                continue;
            }
            let mut holder = Element::prefixed(DRAWING_NS, "xdr", "absoluteAnchor");
            holder.push(node.clone());
            let native_id = if let Some(ink) = ink {
                native::ink_identity(ink)
                    .and_then(|identity| identity.attribute_ns("", "id"))
                    .and_then(|value| value.parse::<u32>().ok())
                    .filter(|id| *id > 0)
                    .ok_or_else(|| invalid("native group ink has no identity"))?
            } else if drawing(node, "pic") || drawing(node, "graphicFrame") {
                node.descendants("cNvPr")
                    .first()
                    .and_then(|node| node.attribute_ns("", "id"))
                    .and_then(|value| value.parse::<u32>().ok())
                    .filter(|id| *id > 0)
                    .ok_or_else(|| invalid("native group object has no identity"))?
            } else {
                native::native_id(&holder)?
            };
            if !seen.insert(native_id) || seen.len() > MAX_SHAPES {
                return Err(invalid(
                    "duplicate or excessive native group child identity",
                ));
            }
            let mut used_resources = BTreeSet::new();
            references(node, &mut used_resources);
            if let Some(author) = embedded.get(&native_id) {
                let mut shape = author.clone();
                shape.geometry.matrix = multiply(&world, &shape.geometry.matrix);
                shape.geometry.validate()?;
                shape.sheet_id = Some(sheet_id.into());
                let frame = &shape.geometry;
                let m = &frame.matrix;
                let width = frame.width * m.a.hypot(m.b);
                let height = frame.height * m.c.hypot(m.d);
                shape.placement = Some(
                    json!({"kind":"none","left":m.a*frame.width/2.0+m.c*frame.height/2.0+m.e-width/2.0,"top":m.b*frame.width/2.0+m.d*frame.height/2.0+m.f-height/2.0,"width":width,"height":height}),
                );
                if ink.is_some() {
                    let baseline = semantic(&shape)?;
                    if let Some(source) = shape.metadata.as_mut()
                        .and_then(|metadata| metadata.get_mut("officeGroupedInkSource")) {
                        source["baseline"] = baseline;
                    }
                }
                *bytes = bytes.saturating_add(
                    serde_json::to_vec(&shape)
                        .map_err(|error| invalid(&error.to_string()))?
                        .len(),
                );
                if *bytes > MAX_BYTES {
                    return Err(limit("native group authors exceed 32 MiB"));
                }
                members.push(json!({"kind":"shape","id":shape.id}));
                out.shapes.push(shape);
                continue;
            }
            if ink.is_some() {
                return Err(invalid("group ink content part requires a typed projection"));
            }
            if drawing(node, "graphicFrame") {
                let id = ids
                    .get(&native_id.to_string())
                    .cloned()
                    .ok_or_else(|| invalid("native chart has no parsed chart owner"))?;
                let frame = chart_frame(node, &world, None)?;
                members.push(json!({"kind":"chart","id":id}));
                out.charts
                    .push(json!({"id":id,"nativeId":native_id,"geometry":frame}));
                continue;
            }
            if drawing(node, "pic") {
                let id = ids
                    .get(&native_id.to_string())
                    .cloned()
                    .unwrap_or_else(|| format!("{prefix}-image-{native_id}"));
                let mut image = crate::sheet_image::read(
                    &holder,
                    resources
                        .iter()
                        .filter(|resource| used_resources.contains(&resource.id))
                        .cloned()
                        .collect(),
                    &id,
                )?;
                let mut geometry = crate::sheet_image::geometry(&image)?;
                geometry.matrix = multiply(&world, &geometry.matrix);
                geometry.validate()?;
                image["drawingGeometry"] =
                    serde_json::to_value(&geometry).map_err(|error| invalid(&error.to_string()))?;
                image["anchorType"] = json!("2");
                image["absolutePosition"] =
                    json!({"left":geometry.matrix.e,"top":geometry.matrix.f});
                image["metadata"]["officeImageSource"]["baseline"] =
                    crate::sheet_image::semantic(&image);
                image["metadata"]["officeImageSource"]["flattenedGroup"] = json!(true);
                *bytes = bytes.saturating_add(
                    serde_json::to_vec(&image)
                        .map_err(|error| invalid(&error.to_string()))?
                        .len(),
                );
                if *bytes > MAX_BYTES {
                    return Err(limit("native group authors exceed 32 MiB"));
                }
                members.push(json!({"kind":"image","id":id}));
                out.images.push(image);
                continue;
            }
            let mut shape = native::read(
                &holder,
                sheet_id,
                resources
                    .iter()
                    .filter(|resource| used_resources.contains(&resource.id))
                    .cloned()
                    .collect(),
                ids,
            )?;
            shape.geometry.matrix = multiply(&world, &shape.geometry.matrix);
            shape.geometry.validate()?;
            let m = &shape.geometry.matrix;
            let points = [
                (0.0, 0.0),
                (shape.geometry.width, 0.0),
                (0.0, shape.geometry.height),
                (shape.geometry.width, shape.geometry.height),
            ]
            .map(|(x, y)| (m.a * x + m.c * y + m.e, m.b * x + m.d * y + m.f));
            let left = points.iter().map(|p| p.0).fold(f64::INFINITY, f64::min);
            let top = points.iter().map(|p| p.1).fold(f64::INFINITY, f64::min);
            let right = points.iter().map(|p| p.0).fold(f64::NEG_INFINITY, f64::max);
            let bottom = points.iter().map(|p| p.1).fold(f64::NEG_INFINITY, f64::max);
            shape.placement = Some(
                json!({"kind":"none","left":left,"top":top,"width":(right-left).max(0.000001),"height":(bottom-top).max(0.000001)}),
            );
            let baseline = semantic(&shape)?;
            if let Some(source) = shape
                .metadata
                .as_mut()
                .and_then(|metadata| metadata.get_mut("officeShapeSource"))
            {
                source["baseline"] = baseline;
                source["flattenedGroup"] = json!(true);
            }
            *bytes = bytes.saturating_add(
                serde_json::to_vec(&shape)
                    .map_err(|error| invalid(&error.to_string()))?
                    .len(),
            );
            if *bytes > MAX_BYTES {
                return Err(limit("native group authors exceed 32 MiB"));
            }
            members.push(json!({"kind":"shape","id":shape.id}));
            out.shapes.push(shape);
        }
        if members.is_empty() {
            return Err(invalid("native group has no real shape members"));
        }
        let properties = child(group, "grpSpPr").unwrap();
        let nonvisual = child(group, "nvGrpSpPr").unwrap();
        let extensions = group
            .children
            .iter()
            .filter(|node| drawing(node, "extLst") || main(node, "extLst"))
            .map(|node| group.detached_child(node).render())
            .collect::<Vec<_>>();
        let mut refs = BTreeSet::new();
        references(properties, &mut refs);
        references(nonvisual, &mut refs);
        for node in group
            .children
            .iter()
            .filter(|node| drawing(node, "extLst") || main(node, "extLst"))
        {
            references(node, &mut refs);
        }
        let group_resources = resources
            .iter()
            .filter(|resource| refs.contains(&resource.id))
            .collect::<Vec<_>>();
        let selectable = !nonvisual.descendants("grpSpLocks").iter().any(|node| {
            node.attribute_ns("", "noSelect")
                .is_some_and(|value| value == "1" || value == "true")
        });
        let visible = !nv
            .attribute_ns("", "hidden")
            .is_some_and(|value| value == "1" || value == "true");
        out.groups.push(json!({"id":id,"name":nv.attribute_ns("","name").unwrap_or(&id),"description":nv.attribute_ns("","descr").unwrap_or(""),"visible":visible,"selectable":selectable,"members":members,"frame":frame,"metadata":{"nativeGroupName":nv.attribute_ns("","name"),"nativeGroupId":native_id,"officeSheetGroupSource":{"version":1,"propertiesXml":group.detached_child(properties).render(),"nonvisualXml":group.detached_child(nonvisual).render(),"extensionsXml":extensions,"resources":group_resources}}}));
        Ok(json!({"kind":"group","id":id}))
    }
    result.root = visit(
        group,
        &identity(),
        sheet_id,
        &resources,
        ids,
        prefix,
        embedded,
        &mut seen,
        &mut 0usize,
        &mut result,
    )?;
    Ok(result)
}
#[cfg(test)]
#[path = "../spreadsheet/sheet_chart_frame_tests.rs"]
mod chart_frame_tests;
#[cfg(test)]
#[path = "sheet_shape_group_tests.rs"]
mod tests;
