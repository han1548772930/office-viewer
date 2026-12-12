//! Worksheet OLE relationships bind to the same native IDs and geometry as
//! the normal DrawingML writer. The retained source owns opaque attachments.

use office_io_common::conditional_format_xml::{self as xml, Element};
use office_io_common::document_drawing_package as native;
use office_io_common::office_embed::{EmbeddedAnchor, SHEET_DRAWING_KEY};
use office_io_common::sheet_shape::{self as shapes, Affine};
use serde_json::Value;
use std::collections::{BTreeMap, BTreeSet};

use super::dimensions::{self, WorksheetAxisPlan};
use super::{MAIN_NS, SheetInput};
use crate::embedded_office_package;
use crate::opc::Package;
use crate::ExportError;

fn invalid(message: &str) -> ExportError {
    ExportError::invalid(format!("OFFICE_NATIVE_EMBED_INVALID: {message}"))
}

pub(super) struct SheetObjects {
    pub objects: String,
    pub legacy_drawing: Option<String>,
}

const VML_NS: &str = "urn:schemas-microsoft-com:vml";
const OFFICE_VML_NS: &str = "urn:schemas-microsoft-com:office:office";
const EXCEL_VML_NS: &str = "urn:schemas-microsoft-com:office:excel";

fn rewrite_legacy(node: &mut Element, identity: u32, frame: &Affine,
    anchor: &Element, types: &BTreeMap<String, String>) {
    if node.is(VML_NS, "shape") {
        node.set_attr("id", format!("_x0000_s{identity}"));
        if node.attribute_ns(OFFICE_VML_NS, "spid").is_some() {
            node.set_attr_ns(OFFICE_VML_NS, "o:spid", format!("_x0000_s{identity}"));
            node.set_attr("xmlns:o", OFFICE_VML_NS);
        }
        if let Some(id) = node.attribute_ns("", "type").and_then(|value| value.strip_prefix('#'))
            .and_then(|name| types.get(name)).cloned() { node.set_attr("type", format!("#{id}")); }
        let matrix = &frame.matrix;
        let width = frame.width * matrix.a.hypot(matrix.b);
        let height = frame.height * matrix.c.hypot(matrix.d);
        let x = matrix.a * frame.width / 2.0 + matrix.c * frame.height / 2.0 + matrix.e - width / 2.0;
        let y = matrix.b * frame.width / 2.0 + matrix.d * frame.height / 2.0 + matrix.f - height / 2.0;
        let style = node.attribute_ns("", "style").unwrap_or_default();
        let mut entries = style.split(';').filter(|entry| !entry.split_once(':').is_some_and(|(name, _)|
            matches!(name.trim(), "width" | "height" | "margin-left" | "margin-top" | "rotation")))
            .filter(|entry| !entry.trim().is_empty()).map(str::to_owned).collect::<Vec<_>>();
        entries.extend([format!("width:{}pt", width * 0.75), format!("height:{}pt", height * 0.75),
            format!("margin-left:{}pt", x * 0.75), format!("margin-top:{}pt", y * 0.75),
            format!("rotation:{}", matrix.b.atan2(matrix.a).to_degrees())]);
        node.set_attr("style", entries.join(";"));
    } else if node.is(EXCEL_VML_NS, "Anchor") {
        let mut coordinates = Vec::new();
        for marker in &anchor.children {
            for name in ["col", "colOff", "row", "rowOff"] {
                if let Some(value) = marker.children.iter().find(|node| shapes::native::drawing(node, name)) {
                    let value = value.text.parse::<f64>().unwrap_or(0.0);
                    coordinates.push(if name.ends_with("Off") { value / 9525.0 } else { value }.to_string());
                }
            }
        }
        node.set_text(coordinates.join(", "));
    } else if node.is(EXCEL_VML_NS, "ClientData") {
        node.replace_children(|node| node.is(EXCEL_VML_NS, "MoveWithCells") || node.is(EXCEL_VML_NS, "SizeWithCells"), Vec::new());
        for (attribute, name) in [("moveWithCells", "MoveWithCells"), ("sizeWithCells", "SizeWithCells")] {
            if anchor.attribute_ns("", attribute) == Some("1") { node.push(Element::prefixed(EXCEL_VML_NS, "x", name)); }
        }
    }
    for child in &mut node.children { rewrite_legacy(child, identity, frame, anchor, types); }
}

fn sheet(node: &Element, name: &str) -> bool {
    node.name == name && matches!(node.namespace.as_str(), MAIN_NS
        | "http://purl.oclc.org/ooxml/spreadsheetml/main")
}

fn index_at(plan: &WorksheetAxisPlan, input: &SheetInput, coordinate: f64,
    horizontal: bool) -> Result<(u32, f64), ExportError> {
    let maximum = if horizontal { 16383 } else { 1048575 };
    let extent = |index| -> Result<f64, ExportError> {
        let (width, height) = if horizontal { plan.pixel_extent(input, 1, index)? }
            else { plan.pixel_extent(input, index, 1)? };
        Ok(if horizontal { width } else { height })
    };
    let mut low = 0;
    let mut high = maximum;
    while low < high {
        let middle = low + (high - low + 1) / 2;
        if extent(middle)? <= coordinate { low = middle; } else { high = middle - 1; }
    }
    Ok((low, coordinate - extent(low)?))
}

fn marker(plan: &WorksheetAxisPlan, input: &SheetInput, name: &str,
    x: f64, y: f64) -> Result<Element, ExportError> {
    let (column, column_offset) = index_at(plan, input, x, true)?;
    let (row, row_offset) = index_at(plan, input, y, false)?;
    let mut result = Element::prefixed(MAIN_NS, "x", name);
    for (name, value) in [("col", i64::from(column)),
        ("colOff", shapes::emu(column_offset).map_err(ExportError::invalid)?),
        ("row", i64::from(row)),
        ("rowOff", shapes::emu(row_offset).map_err(ExportError::invalid)?)] {
        let mut child = Element::prefixed(shapes::DRAWING_NS, "xdr", name);
        child.set_text(value.to_string());
        result.push(child);
    }
    Ok(result)
}

fn object_anchor(plan: &WorksheetAxisPlan, input: &SheetInput, frame: &Affine,
    placement: Option<&Value>) -> Result<Element, ExportError> {
    frame.validate().map_err(ExportError::invalid)?;
    let matrix = &frame.matrix;
    let points = [(0.0, 0.0), (frame.width, 0.0), (0.0, frame.height),
        (frame.width, frame.height)].map(|(x, y)| (matrix.a * x + matrix.c * y + matrix.e,
            matrix.b * x + matrix.d * y + matrix.f));
    let left = points.iter().map(|point| point.0).fold(f64::INFINITY, f64::min);
    let top = points.iter().map(|point| point.1).fold(f64::INFINITY, f64::min);
    let right = points.iter().map(|point| point.0).fold(f64::NEG_INFINITY, f64::max);
    let bottom = points.iter().map(|point| point.1).fold(f64::NEG_INFINITY, f64::max);
    let kind = placement.and_then(|value| value.get("kind")).and_then(Value::as_str).unwrap_or("none");
    let mut anchor = Element::prefixed(MAIN_NS, "x", "anchor");
    anchor.set_attr("moveWithCells", if kind == "none" { "0" } else { "1" });
    anchor.set_attr("sizeWithCells", if kind == "both" { "1" } else { "0" });
    anchor.push(marker(plan, input, "from", left, top)?);
    anchor.push(marker(plan, input, "to", right, bottom)?);
    Ok(anchor)
}

pub(super) fn write_sheet(input: &SheetInput, index: usize, source: &shapes::Source,
    package: &mut Package, owner: &str, placeholders: &[office_io_common::sheet_cell_notes::CellNote]) -> Result<Option<SheetObjects>, ExportError> {
    let objects = input.shapes.iter().filter(|shape| shape.metadata.as_ref()
        .is_some_and(|metadata| metadata.get("officeNativeEmbeddedSource").is_some()));
    let mut root = Element::prefixed(MAIN_NS, "x", "oleObjects");
    root.set_attr("xmlns:x", MAIN_NS);
    root.set_attr("xmlns:xdr", shapes::DRAWING_NS);
    root.set_attr("xmlns:r", native::REL_NS);
    let mut legacy = Element::new("", "xml");
    let mut legacy_layout: Option<Element> = None;
    let mut legacy_blocks = BTreeSet::new();
    let legacy_path = format!("xl/drawings/oleLegacy{}.vml", index + 1);
    let mut plan = None;
    for (sequence, shape) in objects.enumerate() {
        if sequence >= 1024 { return Err(invalid("worksheet exceeds 1024 OLE objects")); }
        let metadata = shape.metadata.as_ref().ok_or_else(|| invalid("object metadata is missing"))?;
        let retained = &metadata["officeNativeEmbeddedSource"];
        if retained["version"].as_u64() != Some(1) { return Err(invalid("unsupported native object source")); }
        let text = retained["objectXml"].as_str().filter(|text| text.len() <= native::MAX_PART_BYTES)
            .ok_or_else(|| invalid("worksheet OLE source XML is missing or too large"))?;
        let mut object = xml::parse(text).map_err(ExportError::invalid)?;
        if !sheet(&object, "oleObject") { return Err(invalid("source is not a worksheet OLE object")); }
        let projection = source.projections.iter().find(|projection|
            projection.office_sheet_id == (index + 1) as u32 && projection.author.id == shape.id)
            .ok_or_else(|| invalid("OLE carrier has no actual DrawingML projection"))?;
        let native_id = projection.native_id;
        let mut retained_package: native::Package = serde_json::from_value(retained["package"].clone())
            .map_err(|error| invalid(&error.to_string()))?;
        crate::embedded_ole_workbook::apply(retained, &object, &mut retained_package)?;
        let prefix = format!("xl/nativeObjects/sheet{}/object{native_id}", index + 1);
        package.materialize_drawing_dependencies(owner, &mut object, &retained_package,
            &prefix, &format!("rIdOle{native_id}"))?;
        object.set_attr("shapeId", native_id.to_string());
        let anchor = EmbeddedAnchor::from_metadata(metadata, SHEET_DRAWING_KEY)
            .map_err(ExportError::invalid)?;
        if let Some(model) = anchor.as_ref().and_then(EmbeddedAnchor::snapshot_model) {
            let (path, program) = embedded_office_package::write(package,
                &format!("xl/nativeObjects/sheet{}", index + 1), native_id as usize, model)?;
            let relationship = format!("rIdOleChild{native_id}");
            package.add_relationship(Some(owner), &relationship,
                embedded_office_package::PACKAGE_RELATIONSHIP, &format!("/{path}"), false)?;
            let keys = object.attribute_namespaces.iter().filter(|(_, namespace)|
                namespace.as_str() == native::REL_NS || namespace.as_str() == native::STRICT_REL_NS)
                .map(|(name, _)| name.clone()).collect::<Vec<_>>();
            for key in keys { object.remove_attr(&key); }
            object.set_attr_ns(native::REL_NS, "r:id", relationship);
            object.set_attr("progId", program);
            object.remove_attr("link");
            object.remove_attr("oleUpdate");
            object.set_attr("autoLoad", "0");
        }
        if plan.is_none() { plan = Some(dimensions::prepare(input)?); }
        let axis = plan.as_ref().ok_or_else(|| invalid("worksheet axes were not prepared"))?;
        let frame = shape.office_shape_transform.as_ref().unwrap_or(&shape.geometry);
        let new_anchor = object_anchor(axis, input, frame, shape.placement.as_ref())?;
        if let Some(text) = retained["legacyDrawingXml"].as_str() {
            let mut drawing = xml::parse(text).map_err(ExportError::invalid)?;
            let retained_package: native::Package = serde_json::from_value(retained["legacyPackage"].clone())
                .map_err(|error| invalid(&error.to_string()))?;
            package.materialize_drawing_dependencies(&legacy_path, &mut drawing, &retained_package,
                &format!("xl/nativeObjects/sheet{}/legacy{native_id}", index + 1),
                &format!("rIdOleLegacy{native_id}"))?;
            let mut types = BTreeMap::new();
            for node in &mut drawing.children {
                if node.is(VML_NS, "shapetype") {
                    if let Some(old) = node.attribute_ns("", "id").map(str::to_owned) {
                        let id = format!("_OfficeOleType{native_id}_{old}");
                        types.insert(old, id.clone()); node.set_attr("id", id);
                    }
                }
            }
            rewrite_legacy(&mut drawing, native_id, frame, &new_anchor, &types);
            legacy_blocks.insert(native_id / 1024);
            for mut node in drawing.children {
                if node.is(OFFICE_VML_NS, "shapelayout") {
                    node.replace_children(|node| node.is(OFFICE_VML_NS, "idmap"), Vec::new());
                    if let Some(layout) = &mut legacy_layout {
                        for child in node.children {
                            if !layout.children.iter().any(|existing| existing.fingerprint() == child.fingerprint()) {
                                layout.push(child);
                            }
                        }
                    } else { legacy_layout = Some(node); }
                } else { legacy.push(node); }
            }
        }
        let properties = object.children.iter().position(|node| sheet(node, "objectPr"));
        if let Some(position) = properties {
            object.children[position].replace_children(|node| sheet(node, "anchor"), vec![new_anchor]);
        } else {
            let mut properties = Element::prefixed(MAIN_NS, "x", "objectPr");
            properties.push(new_anchor);
            object.push(properties);
        }
        root.push(object);
    }
    if !input.cell_notes.is_empty() || !placeholders.is_empty() {
        let max_shape_id = source.projections.iter().filter(|item| item.office_sheet_id == (index + 1) as u32)
            .map(|item| item.native_id).max().unwrap_or_default();
        let axes = match plan {
            Some(axes) => axes,
            None => dimensions::prepare(input)?,
        };
        super::cell_notes::append_vml(input, &axes, placeholders, &mut legacy, &mut legacy_blocks, max_shape_id)?;
    }
    if root.children.is_empty() && legacy.children.is_empty() { return Ok(None); }
    let legacy_drawing = if legacy.children.is_empty() { None } else {
        let mut layout = legacy_layout.unwrap_or_else(|| Element::prefixed(OFFICE_VML_NS, "o", "shapelayout"));
        layout.set_attr_ns(VML_NS, "v:ext", "edit");
        let mut idmap = Element::prefixed(OFFICE_VML_NS, "o", "idmap");
        idmap.set_attr_ns(VML_NS, "v:ext", "edit");
        idmap.set_attr("data", legacy_blocks.iter().map(u32::to_string).collect::<Vec<_>>().join(","));
        layout.push(idmap);
        let mut root = Element::new("", "xml");
        for (prefix, namespace) in [("xmlns:v", VML_NS), ("xmlns:o", OFFICE_VML_NS), ("xmlns:x", EXCEL_VML_NS)] {
            root.set_attr(prefix, namespace);
        }
        root.push(layout);
        for node in legacy.children { root.push(node); }
        package.add_xml(&legacy_path, "application/vnd.openxmlformats-officedocument.vmlDrawing", root.render())?;
        package.add_relationship(Some(owner), "rIdOLELegacy",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing",
            &format!("/{legacy_path}"), false)?;
        Some("<legacyDrawing r:id=\"rIdOLELegacy\"/>".into())
    };
    Ok(Some(SheetObjects { objects: if root.children.is_empty() { String::new() } else { root.render() }, legacy_drawing }))
}
