//! VML picture frames retain their OPC relationships, crop and group geometry.
//! Relationship precedence and 16.16 crop units follow ONLYOFFICE
//! core/OOXML/PPTXFormat/DrawingConverter/ASCOfficeDrawingConverter.cpp at
//! 17bd0351dd86be42e98382086938e18969a4e7ab.

use std::collections::BTreeSet;

use office_io_common::conditional_format_xml::Element;
use office_io_common::document_custom_xml;
use office_io_common::document_drawing_package::STRICT_REL_NS;
use office_io_common::sheet_image;
use office_io_common::sheet_shape::{Affine, MAIN_NS, REL_NS, Resource};
use serde_json::{Value, json};

use super::{OFFICE_NS, attr, child, style};

pub(super) fn image_relationship(node: &Element) -> Option<(&Element, &str)> {
    if node.namespace != super::NS || !matches!(node.name.as_str(), "shape" | "rect") {
        return None;
    }
    let data = child(node, "imagedata")?;
    if attr(data, "type") == Some("tile")
        || node.children.iter().any(|item| {
            item.is(OFFICE_NS, "OLEObject")
                || item.is(OFFICE_NS, "signatureline")
                || item.is(super::EXCEL_NS, "ClientData")
                    && !matches!(attr(item, "ObjectType"), None | Some("Shape" | "Pict"))
        })
    {
        return None;
    }
    let id = data
        .attribute_ns(REL_NS, "id")
        .or_else(|| data.attribute_ns(STRICT_REL_NS, "id"))
        .or_else(|| data.attribute_ns(OFFICE_NS, "relid"))
        .or_else(|| data.attribute_ns(REL_NS, "pict"))
        .or_else(|| data.attribute_ns(STRICT_REL_NS, "pict"))?;
    Some((data, id))
}

/// Use the native drawing resource loaders for VML relationship IDs.
pub(crate) fn relationship_holder(group: &Element) -> Option<Element> {
    let mut pending = vec![group];
    let mut ids = BTreeSet::new();
    while let Some(node) = pending.pop() {
        if super::is_group(node) {
            pending.extend(&node.children);
        } else if let Some((_, id)) = image_relationship(node) {
            ids.insert(id);
        }
    }
    if ids.is_empty() {
        return None;
    }
    let mut holder = Element::prefixed(MAIN_NS, "a", "graphic");
    for id in ids {
        let mut blip = Element::prefixed(MAIN_NS, "a", "blip");
        blip.set_attr_ns(REL_NS, "r:embed", id);
        holder.push(blip);
    }
    Some(holder)
}

fn crop(data: &Element, name: &str) -> Option<f64> {
    let Some(raw) = attr(data, name) else {
        return Some(0.0);
    };
    let raw = raw.trim();
    let (raw, divisor) = raw
        .strip_suffix('%')
        .map(|value| (value, 100.0))
        .or_else(|| raw.strip_suffix('f').map(|value| (value, 65_536.0)))
        .unwrap_or((raw, 1.0));
    let value = raw.trim().parse::<f64>().ok()? / divisor;
    (-1.0..=1.0).contains(&value).then_some(value)
}

pub(super) fn project_picture(
    node: &Element,
    frame: &Affine,
    id: &str,
    resources: &[Resource],
    max_source_bytes: usize,
) -> Option<Value> {
    let (data, relationship) = image_relationship(node)?;
    let resource = resources
        .iter()
        .find(|resource| resource.kind == "image" && resource.id == relationship)?;
    let mime = resource.mime_type.as_deref().unwrap_or("image/png");
    sheet_image::mime_extension(mime).ok()?;
    let (source, byte_length) = if let Some(base64) = &resource.data_base64 {
        let length = document_custom_xml::resource_byte_length(base64).ok()?;
        if length == 0
            || length > 8 * 1024 * 1024
            || base64.len() + mime.len() + 13 > max_source_bytes
        {
            return None;
        }
        (format!("data:{mime};base64,{base64}"), length)
    } else {
        let target = resource.target.as_ref()?;
        if target.len() > max_source_bytes
            || !(target.starts_with("http://") || target.starts_with("https://"))
        {
            return None;
        }
        (target.clone(), 0)
    };
    let left = crop(data, "cropleft")?;
    let right = crop(data, "cropright")?;
    let top = crop(data, "croptop")?;
    let bottom = crop(data, "cropbottom")?;
    let source_width = frame.width / (1.0 - left - right);
    let source_height = frame.height / (1.0 - top - bottom);
    if !source_width.is_finite()
        || !source_height.is_finite()
        || source_width <= 0.0
        || source_height <= 0.0
    {
        return None;
    }
    let name = attr(node, "id").unwrap_or("Office image");
    let alt = attr(node, "alt")
        .or_else(|| data.attribute_ns(OFFICE_NS, "title"))
        .unwrap_or("");
    let style = style(node, None);
    let visible =
        style.get("visibility") != Some(&"hidden") && style.get("display") != Some(&"none");
    let mut value = json!({
        "id":id, "name":name, "altText":alt, "description":alt,
        "visible":visible, "selectable":true, "keepRatio":true, "opacity":1.0,
        "size":{"width":frame.width,"height":frame.height},
        "anchor":{"row":0,"column":0,"offsetX":0,"offsetY":0},
        "anchorType":"2", "drawingGeometry":frame,
        "absolutePosition":{"left":frame.matrix.e,"top":frame.matrix.f},
        "resource":{"id":format!("{id}-media"),"name":name,"mimeType":mime,
            "source":source,"width":source_width,"height":source_height,"byteLength":byte_length},
    });
    if [left, right, top, bottom].iter().any(|value| *value != 0.0) {
        value["crop"] = json!({"left":source_width*left,"right":source_width*right,
            "top":source_height*top,"bottom":source_height*bottom});
    }
    Some(value)
}
