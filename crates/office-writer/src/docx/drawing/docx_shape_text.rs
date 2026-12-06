//! Word text-box contents use the same paragraph/table/run writer as the body.
//! The DrawingML text preview is only the shared Canvas projection; a supplied
//! text.document owns its complete editable Word content.
use super::*;

pub(super) fn apply(
    context: &mut WriteContext<'_>,
    drawing: &mut Element,
    author: &Value,
) -> Result<(), ExportError> {
    let Some(document) = author
        .get("shapeData")
        .and_then(|data| data.get("text"))
        .and_then(|text| text.get("document"))
    else {
        return Ok(());
    };
    if document.get("kind").and_then(Value::as_str) != Some("document") {
        return Err(invalid("shape text must own a complete document model"));
    }
    let blocks = document
        .get("blocks")
        .and_then(Value::as_array)
        .ok_or_else(|| invalid("shape text document has no block tree"))?;
    fn guard(blocks: &[Value], depth: usize) -> Result<(), ExportError> {
        if depth > 64 || blocks.len() > shapes::MAX_SHAPES {
            return Err(invalid("shape text document exceeds structural budget"));
        }
        for block in blocks {
            if block.get("type").and_then(Value::as_str) == Some("sectionBreak") {
                return Err(invalid(
                    "a Word text-box story cannot contain body section breaks",
                ));
            }
            if let Some(children) = block.get("children").and_then(Value::as_array) {
                guard(children, depth + 1)?;
            }
        }
        Ok(())
    }
    guard(blocks, 0)?;
    let width = author
        .get("shapeData")
        .and_then(|data| data.get("text"))
        .and_then(|text| text.get("geometry"))
        .and_then(|geometry| geometry.get("width"))
        .and_then(Value::as_f64)
        .or_else(|| {
            author
                .get("geometry")
                .and_then(|geometry| geometry.get("width"))
                .and_then(Value::as_f64)
        })
        .unwrap_or(1.0);
    let padding = author
        .get("shapeData")
        .and_then(|data| data.get("text"))
        .and_then(|text| text.get("padding"));
    let horizontal = padding.map_or(0.0, |padding| {
        padding.get("left").and_then(Value::as_f64).unwrap_or(0.0)
            + padding.get("right").and_then(Value::as_f64).unwrap_or(0.0)
    });
    let available = ((width - horizontal).max(1.0) * 15.0).round() as i64;
    let defaults = context.run_defaults;
    let story_defaults = context.story_defaults.clone();
    context.story_defaults = document.get("defaultStyle").cloned().unwrap_or(Value::Null);
    context.run_defaults = super::super::default_style::RunDefaultEffects::for_model(document);
    let written = context.blocks(blocks, Some(available));
    context.run_defaults = defaults;
    context.story_defaults = story_defaults;
    let mut contents = written?;
    // CT_TxbxContent ends in a paragraph, including when the last author block
    // is a real table. An empty paragraph here is a schema terminator.
    if blocks.is_empty()
        || blocks
            .last()
            .is_some_and(|block| block.get("type").and_then(Value::as_str) == Some("table"))
    {
        contents.push_str("<w:p/>");
    }
    let body = xml::parse(&format!("<wps:txbx xmlns:wps=\"{}\" xmlns:w=\"{}\" xmlns:a=\"{}\" xmlns:wp=\"{}\" xmlns:r=\"{}\" xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><w:txbxContent>{contents}</w:txbxContent></wps:txbx>", contract::WPS_NS, contract::WORD_NS, shapes::MAIN_NS, contract::WP_NS, shapes::REL_NS)).map_err(ExportError::invalid)?;
    fn replace(node: &mut Element, body: &Element) -> bool {
        if node.is(contract::WPS_NS, "wsp") {
            node.replace_children(
                |child| {
                    child.is(contract::WPS_NS, "txbx") || child.is(contract::WPS_NS, "linkedTxbx")
                },
                vec![body.clone()],
            );
            node.order_children(&[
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
            return true;
        }
        for child in &mut node.children {
            if replace(child, body) {
                return true;
            }
        }
        false
    }
    if !replace(drawing, &body) {
        return Err(invalid(
            "rich text document requires its actual Word shape text-box host",
        ));
    }
    Ok(())
}
/// WPS has no txXfrm child in its schema. An independent text frame therefore
/// becomes a real transparent Word text box beside the real shape in one WPG.
pub(super) fn independent(
    context: &mut WriteContext<'_>,
    drawing: &mut Element,
    author: &Value,
    native_id: u32,
) -> Result<(), ExportError> {
    let Some(local) = author
        .get("shapeData")
        .and_then(|data| data.get("text"))
        .and_then(|text| text.get("geometry"))
    else {
        return Ok(());
    };
    let local: shapes::Affine =
        serde_json::from_value(local.clone()).map_err(|error| invalid(&error.to_string()))?;
    local.validate().map_err(ExportError::invalid)?;
    let shape: shapes::Affine = serde_json::from_value(author["geometry"].clone())
        .map_err(|error| invalid(&error.to_string()))?;
    let mut frame = local;
    frame.matrix = shapes::native_groups::multiply(&shape.matrix, &frame.matrix);
    frame.validate().map_err(ExportError::invalid)?;
    let (text_frame, parent) =
        shapes::geometry::split_affine(&frame).map_err(ExportError::invalid)?;
    let transform = shapes::geometry::transform(&text_frame).map_err(ExportError::invalid)?;
    let text_id = context.shapes.next_id;
    context.shapes.next_id = text_id
        .checked_add(1)
        .ok_or_else(|| invalid("independent text-box ID overflow"))?;
    let parent_id = if parent.is_some() {
        let id = context.shapes.next_id;
        context.shapes.next_id = id
            .checked_add(1)
            .ok_or_else(|| invalid("independent text group ID overflow"))?;
        Some(id)
    } else {
        None
    };
    let base_id = context.shapes.next_id;
    context.shapes.next_id = base_id
        .checked_add(1)
        .ok_or_else(|| invalid("independent shape ID overflow"))?;
    fn rewrite(
        node: &mut Element,
        shape: &shapes::Affine,
        frame: &shapes::Affine,
        transform: &str,
        parent: Option<&shapes::Affine>,
        parent_id: Option<u32>,
        native_id: u32,
        text_id: u32,
        base_id: u32,
    ) -> Result<bool, ExportError> {
        if node.is(contract::WPS_NS, "wsp") {
            let body = node
                .children
                .iter()
                .filter(|node| {
                    node.is(contract::WPS_NS, "txbx") || node.is(contract::WPS_NS, "bodyPr")
                })
                .map(Element::render)
                .collect::<String>();
            let mut base = node.clone();
            let nested = base
                .children
                .iter()
                .any(|node| node.is(contract::WPS_NS, "cNvPr"));
            base.replace_children(
                |node| node.is(contract::WPS_NS, "txbx") || node.is(contract::WPS_NS, "linkedTxbx"),
                Vec::new(),
            );
            if !nested {
                let mut identity = Element::prefixed(contract::WPS_NS, "wps", "cNvPr");
                identity.set_attr("id", base_id.to_string());
                identity.set_attr("name", "Shape geometry");
                base.insert_before(|_| true, identity);
            }
            let mut text=xml::parse(&format!("<wps:wsp xmlns:wps=\"{}\" xmlns:w=\"{}\" xmlns:a=\"{}\" xmlns:r=\"{}\"><wps:cNvPr id=\"{text_id}\" name=\"Independent shape text\"/><wps:cNvSpPr txBox=\"1\"/><wps:spPr>{transform}<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></wps:spPr>{body}</wps:wsp>",contract::WPS_NS,contract::WORD_NS,shapes::MAIN_NS,shapes::REL_NS)).map_err(ExportError::invalid)?;
            if let Some(parent) = parent {
                let xdr =
                    shapes::geometry::affine_group(parent, parent_id.unwrap(), &text.render())
                        .map_err(ExportError::invalid)?;
                let xdr = xml::parse(&format!(
                    "<root xmlns:xdr=\"{}\" xmlns:a=\"{}\">{xdr}</root>",
                    shapes::DRAWING_NS,
                    shapes::MAIN_NS
                ))
                .map_err(ExportError::invalid)?;
                let converted = to_word_object(
                    xdr.children
                        .first()
                        .ok_or_else(|| invalid("missing independent text affine group"))?,
                    true,
                )?;
                let converted = xml::parse(&format!(
                    "<root xmlns:wpg=\"{}\">{converted}</root>",
                    contract::WPG_NS
                ))
                .map_err(ExportError::invalid)?;
                text = converted.detached_child(
                    converted
                        .children
                        .first()
                        .ok_or_else(|| invalid("missing independent Word text group"))?,
                );
            }
            let mut left = f64::INFINITY;
            let mut top = f64::INFINITY;
            let mut right = f64::NEG_INFINITY;
            let mut bottom = f64::NEG_INFINITY;
            for frame in [shape, frame] {
                for (x, y) in [
                    (0.0, 0.0),
                    (frame.width, 0.0),
                    (0.0, frame.height),
                    (frame.width, frame.height),
                ] {
                    let m = &frame.matrix;
                    let px = m.a * x + m.c * y + m.e;
                    let py = m.b * x + m.d * y + m.f;
                    left = left.min(px);
                    right = right.max(px);
                    top = top.min(py);
                    bottom = bottom.max(py);
                }
            }
            let (w, h) = (
                shapes::emu((right - left).max(0.000001))
                    .map_err(ExportError::invalid)?
                    .max(1),
                shapes::emu((bottom - top).max(0.000001))
                    .map_err(ExportError::invalid)?
                    .max(1),
            );
            let (x, y) = (
                shapes::emu(left).map_err(ExportError::invalid)?,
                shapes::emu(top).map_err(ExportError::invalid)?,
            );
            let tag = if nested { "grpSp" } else { "wgp" };
            let mut group = Element::prefixed(contract::WPG_NS, "wpg", tag);
            if nested {
                let mut identity = Element::prefixed(contract::WPG_NS, "wpg", "cNvPr");
                identity.set_attr("id", native_id.to_string());
                identity.set_attr("name", "Shape with independent text");
                group.push(identity);
                if let Some(identity) = base
                    .children
                    .iter_mut()
                    .find(|node| node.is(contract::WPS_NS, "cNvPr"))
                {
                    identity.set_attr("id", base_id.to_string());
                }
            }
            group.push(Element::prefixed(contract::WPG_NS, "wpg", "cNvGrpSpPr"));
            let transform=xml::parse(&format!("<wpg:grpSpPr xmlns:wpg=\"{}\" xmlns:a=\"{}\"><a:xfrm><a:off x=\"{}\" y=\"{}\"/><a:ext cx=\"{w}\" cy=\"{h}\"/><a:chOff x=\"{x}\" y=\"{y}\"/><a:chExt cx=\"{w}\" cy=\"{h}\"/></a:xfrm></wpg:grpSpPr>",contract::WPG_NS,shapes::MAIN_NS,if nested{x}else{0},if nested{y}else{0})).map_err(ExportError::invalid)?;
            group.push(transform);
            group.push(base);
            group.push(text);
            *node = group;
            Ok(true)
        } else {
            for child in &mut node.children {
                if rewrite(
                    child, shape, frame, transform, parent, parent_id, native_id, text_id, base_id,
                )? {
                    return Ok(true);
                }
            }
            Ok(false)
        }
    }
    if !rewrite(
        drawing,
        &shape,
        &frame,
        &transform,
        parent.as_ref(),
        parent_id,
        native_id,
        text_id,
        base_id,
    )? {
        return Err(invalid(
            "independent text geometry has no real Word shape host",
        ));
    }
    fn bind_uri(node: &mut Element) {
        if shapes::native::main(node, "graphicData")
            && node
                .children
                .iter()
                .any(|child| child.is(contract::WPG_NS, "wgp"))
        {
            node.set_attr("uri", contract::WPG_NS);
        }
        for child in &mut node.children {
            bind_uri(child);
        }
    }
    bind_uri(drawing);
    fn viewport(node: &mut Element) {
        if node.namespace == contract::WP_NS && ["inline", "anchor"].contains(&node.name.as_str()) {
            let group = node
                .children
                .iter()
                .find(|node| shapes::native::main(node, "graphic"))
                .and_then(|graphic| {
                    graphic
                        .children
                        .iter()
                        .find(|node| shapes::native::main(node, "graphicData"))
                })
                .and_then(|data| {
                    data.children
                        .iter()
                        .find(|node| node.is(contract::WPG_NS, "wgp"))
                });
            let extent = group
                .and_then(|group| {
                    group
                        .children
                        .iter()
                        .find(|node| node.is(contract::WPG_NS, "grpSpPr"))
                })
                .and_then(|properties| {
                    properties
                        .children
                        .iter()
                        .find(|node| shapes::native::main(node, "xfrm"))
                })
                .and_then(|transform| {
                    transform
                        .children
                        .iter()
                        .find(|node| shapes::native::main(node, "ext"))
                })
                .map(|extent| {
                    (
                        extent.attribute_ns("", "cx").unwrap_or("1").to_owned(),
                        extent.attribute_ns("", "cy").unwrap_or("1").to_owned(),
                    )
                });
            if let Some((width, height)) = extent {
                if let Some(extent) = node
                    .children
                    .iter_mut()
                    .find(|node| node.is(contract::WP_NS, "extent"))
                {
                    extent.set_attr("cx", width);
                    extent.set_attr("cy", height);
                }
            }
        }
        for child in &mut node.children {
            viewport(child);
        }
    }
    viewport(drawing);
    Ok(())
}
