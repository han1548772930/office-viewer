//! DrawingML uses one line style per shape. Preserve path-specific paint by
//! writing independently styled children in the source shape's coordinate space.

use std::collections::BTreeMap;

use serde_json::{Map, Value, json};

use super::{Affine, Matrix, NativeShape, Shape, geometry, invalid, paint};
use crate::conditional_format_xml as xml;

pub(super) fn count(shape: &Shape) -> Result<usize, String> {
    let Some(data) = &shape.shape_data else {
        return Ok(0);
    };
    if data.get("stroke").is_some() {
        return Ok(0);
    }
    let Some(strokes) = data.get("pathStrokes") else {
        return Ok(0);
    };
    let strokes = strokes
        .as_array()
        .ok_or_else(|| invalid("invalid path stroke styles"))?;
    if strokes.is_empty() {
        return Ok(0);
    }
    Ok(paths(shape)?.len())
}

fn source_geometry(shape: &Shape) -> Result<&Value, String> {
    shape
        .office_shape_geometry
        .as_ref()
        .or_else(|| shape.source.get("geometry"))
        .ok_or_else(|| invalid("per-path stroke requires custom geometry"))
}

fn paths(shape: &Shape) -> Result<&[Value], String> {
    source_geometry(shape)?
        .get("paths")
        .and_then(Value::as_array)
        .filter(|paths| !paths.is_empty() && paths.len() <= 1024)
        .map(Vec::as_slice)
        .ok_or_else(|| invalid("invalid independently styled paths"))
}

/// Write an authored drawing and reserve consecutive identities for any
/// independently styled native children it needs.
pub fn write(
    shape: &Shape,
    native_id: u32,
    ids: &BTreeMap<String, u32>,
    next_id: &mut u32,
) -> Result<NativeShape, String> {
    if count(shape)? == 0 {
        return super::write(shape, native_id, ids);
    }
    shape.validate()?;
    let data = shape
        .shape_data
        .as_ref()
        .ok_or_else(|| invalid("missing path stroke paint"))?;
    let strokes = data["pathStrokes"]
        .as_array()
        .ok_or_else(|| invalid("invalid path stroke paint"))?;
    let frame = shape
        .office_shape_transform
        .as_ref()
        .unwrap_or(&shape.geometry);
    let mut child = Shape {
        id: shape.id.clone(),
        geometry: Affine {
            width: frame.width,
            height: frame.height,
            matrix: Matrix {
                a: 1.0,
                b: 0.0,
                c: 0.0,
                d: 1.0,
                e: 0.0,
                f: 0.0,
            },
        },
        source: json!({"kind":"custom","adjustments":shape.source.get("adjustments")}),
        sheet_id: None,
        name: None,
        description: None,
        visible: None,
        selectable: None,
        placement: None,
        shape_data: None,
        metadata: None,
        office_shape_geometry: None,
        office_shape_transform: None,
        office_shape_unmapped: Vec::new(),
        office_smart_art_shapes: Vec::new(),
    };
    let template: Map<String, Value> = source_geometry(shape)?
        .as_object()
        .ok_or_else(|| invalid("invalid path stroke geometry"))?
        .iter()
        .filter(|(key, _)| *key != "paths")
        .map(|(key, value)| (key.clone(), value.clone()))
        .collect();
    let mut resources = Vec::new();
    let mut unmapped = shape.office_shape_unmapped.clone();
    let fill = paint::fill(
        data.get("fill").unwrap_or(&json!({"kind":"none"})),
        &mut resources,
    )?;
    let text = paint::text(data.get("text"), &mut resources, &mut unmapped)?;
    let effects = paint::effects(data.get("effects"), &mut unmapped, &mut resources)?;
    let fallback = json!({"width":1,"fill":{"kind":"solid","color":"#000000"}});
    let local_transform = geometry::transform(&child.geometry)?;
    let name = xml::escape(shape.name.as_deref().unwrap_or("Ink"));
    let description = xml::escape(shape.description.as_deref().unwrap_or_default());
    let hidden = if shape.visible == Some(false) {
        " hidden=\"1\""
    } else {
        ""
    };
    let mut body = String::new();
    for (index, path) in paths(shape)?.iter().enumerate() {
        let child_id = *next_id;
        *next_id = next_id
            .checked_add(1)
            .ok_or_else(|| invalid("ink drawing ID overflow"))?;
        let mut definition = template.clone();
        definition.insert("paths".into(), Value::Array(vec![path.clone()]));
        if shape.office_shape_geometry.is_some() {
            child.office_shape_geometry = Some(Value::Object(definition));
        } else {
            child.source["geometry"] = Value::Object(definition);
        }
        let geometry = geometry::write(&child)?;
        let stroke = paint::stroke(
            Some(strokes.get(index).unwrap_or(&fallback)),
            None,
            &mut resources,
        )?;
        let text = if index == 0 { text.as_str() } else { "" };
        body.push_str(&format!(
            "<xdr:sp><xdr:nvSpPr><xdr:cNvPr id=\"{child_id}\" name=\"{name} {}\"{hidden}/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr>{local_transform}{geometry}{fill}{stroke}</xdr:spPr>{text}</xdr:sp>",
            index + 1,
        ));
    }
    let body = geometry::affine_group_with_properties(
        frame,
        native_id,
        &name,
        &description,
        hidden,
        &effects,
        &body,
    )?;
    Ok(NativeShape {
        anchor: geometry::anchor(shape, &body, frame)?,
        resources,
        unmapped,
    })
}
