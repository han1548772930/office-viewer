//! Replay unchanged grouped InkML using its actual child transform and OPC assets.

use office_io_common::conditional_format_xml::{self as xml, Element};
use office_io_common::document_drawing_package::Package;
use office_io_common::sheet_shape::{self as shapes, Shape};
use serde_json::Value;

use crate::ExportError;

const WORD_NS: &str = "http://schemas.microsoft.com/office/word/2010/wordml";
const SHEET_NS: &str = "http://schemas.microsoft.com/office/excel/2010/spreadsheetDrawing";
const MC_NS: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";

pub(crate) enum Host {
    Workbook,
    Document,
}

pub(crate) fn replay(
    shape: &Shape,
    native_id: u32,
    host: Host,
) -> Result<Option<(Element, Package)>, ExportError> {
    let Some(source) = shape
        .metadata
        .as_ref()
        .and_then(|data| data.get("officeGroupedInkSource"))
    else {
        return Ok(None);
    };
    let baseline = &source["baseline"];
    if baseline["source"] != shape.source
        || Some(&baseline["shapeData"]) != shape.shape_data.as_ref()
        || shape.office_shape_transform.is_some()
    {
        return Ok(None);
    }
    let invalid = || ExportError::invalid("Invalid native grouped ink source");
    if source["version"].as_u64() != Some(1) {
        return Err(invalid());
    }
    let mut node = xml::parse(source["memberXml"].as_str().ok_or_else(invalid)?)
        .map_err(ExportError::invalid)?;
    let Some(part) = shapes::native::grouped_ink_part(&node) else {
        return Err(invalid());
    };
    let expected = source["nativeId"].as_u64().ok_or_else(invalid)?;
    let actual = shapes::native::ink_identity(part)
        .and_then(|identity| identity.attribute_ns("", "id"))
        .and_then(|id| id.parse().ok());
    if actual != Some(expected) {
        return Err(invalid());
    }
    let eligible = match host {
        Host::Workbook => node.is(MC_NS, "AlternateContent") && part.namespace == SHEET_NS,
        Host::Document => node.is(WORD_NS, "contentPart"),
    };
    if !eligible {
        return Ok(None);
    }

    // The group writer places all members in the same coordinate space.
    let matrix = &shape.geometry.matrix;
    if (matrix.a * matrix.c + matrix.b * matrix.d).abs()
        > 1e-8 * matrix.a.hypot(matrix.b) * matrix.c.hypot(matrix.d)
    {
        return Ok(None);
    }
    let transform = shapes::geometry::transform(&shape.geometry).map_err(ExportError::invalid)?;
    let wrapper = xml::parse(&format!(
        "<a:r xmlns:a=\"{}\">{transform}</a:r>",
        shapes::MAIN_NS
    ))
    .map_err(ExportError::invalid)?;
    let transform = wrapper.detached_child(&wrapper.children[0]);
    replace_member_properties(&mut node, shape, native_id, &transform)?;
    let source = serde::Deserialize::deserialize(&source["package"])
        .map_err(|error| ExportError::invalid(error.to_string()))?;
    Ok(Some((node, source)))
}

fn replace_member_properties(
    node: &mut Element,
    shape: &Shape,
    native_id: u32,
    transform: &Element,
) -> Result<(), ExportError> {
    if shapes::native::ink_content_part(node) {
        let mut replacement = transform.clone();
        replacement.namespace = node.namespace.clone();
        replacement.qualified_name = node
            .qualified_name
            .split_once(':')
            .map_or_else(|| "xfrm".to_owned(), |(prefix, _)| format!("{prefix}:xfrm"));
        node.replace_children(|child| child.name == "xfrm", vec![replacement]);
    }
    if shapes::native::drawing(node, "spPr") {
        node.replace_children(
            |child| shapes::native::main(child, "xfrm"),
            vec![transform.clone()],
        );
    }
    if shapes::native::drawing_identity(node) {
        node.set_attr("id", native_id.to_string());
        node.set_attr("name", shape.name.as_deref().unwrap_or(&shape.id));
        node.set_attr("descr", shape.description.as_deref().unwrap_or_default());
        node.set_attr(
            "hidden",
            if shape.visible == Some(false) {
                "1"
            } else {
                "0"
            },
        );
    }
    if node.name == "contentPartLocks" {
        node.set_attr(
            "noSelect",
            if shape.selectable == Some(false) {
                "1"
            } else {
                "0"
            },
        );
    } else if node.name == "cNvContentPartPr"
        && shape.selectable == Some(false)
        && !node
            .children
            .iter()
            .any(|child| child.name == "contentPartLocks")
    {
        let mut locks = Element::prefixed(
            "http://schemas.microsoft.com/office/drawing/2010/main",
            "a14",
            "contentPartLocks",
        );
        locks.set_attr("noSelect", "1");
        node.push(locks);
    }
    for child in &mut node.children {
        replace_member_properties(child, shape, native_id, transform)?;
    }
    Ok(())
}
