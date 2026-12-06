//! Project MS-ODRAWXML Ink Content Parts onto the shared custom shape model.
//! The native DrawingML package continues to own the original InkML data.
use std::collections::BTreeMap;

use office_io_common::{
    conditional_format_xml::{self as xml, Element},
    document_custom_xml as opc,
    document_drawing_package::{self as native, Package},
};
use serde_json::{Value, json};

use office_io_common::sheet_shape::{self as shapes, Affine, Matrix, Shape};

const NS: &str = "http://www.w3.org/2003/InkML";
const XML_NS: &str = "http://www.w3.org/XML/1998/namespace";
const VML_NS: &str = "urn:schemas-microsoft-com:vml";
const MAX_POINTS: usize = 32_768;
const MAX_STROKES: usize = 512;

fn attr<'a>(element: &'a Element, key: &str) -> Option<&'a str> {
    element.attribute_ns("", key)
}

pub(crate) fn vml_polyline(element: &Element) -> bool {
    element.is(VML_NS, "polyline")
}

fn length(value: &str) -> Option<f64> {
    let value = value.trim();
    let unit = value
        .find(|character: char| character.is_ascii_alphabetic())
        .unwrap_or(value.len());
    let number = value[..unit].parse::<f64>().ok()?;
    let scale = match &value[unit..] {
        "" | "px" => 1.0,
        "in" => 96.0,
        "cm" => 96.0 / 2.54,
        "mm" => 96.0 / 25.4,
        "pt" => 96.0 / 72.0,
        "pc" => 16.0,
        _ => return None,
    };
    (number.is_finite() && number.abs() < 1e7).then_some(number * scale)
}

/// Standalone VML polylines use the same points and common-property model
/// as ONLYOFFICE CPolyLine::ReadAttributes (core/OOXML/DocxFormat/Logic/Vml.cpp).
pub(crate) fn project_vml(element: &Element) -> Option<(Affine, Value, Value, bool)> {
    if !vml_polyline(element)
        || element
            .children
            .iter()
            .any(|node| !node.is(VML_NS, "stroke"))
    {
        return None;
    }
    let list = |text: &str| -> Option<Vec<f64>> {
        let values = text
            .split(|value: char| value.is_ascii_whitespace() || value == ',')
            .filter(|value| !value.is_empty())
            .take(MAX_POINTS * 2 + 1);
        values.map(length).collect()
    };
    let raw = list(attr(element, "points")?)?;
    if raw.len() < 4 || raw.len() > MAX_POINTS * 2 || raw.len() % 2 != 0 {
        return None;
    }
    let style = attr(element, "style")
        .unwrap_or("")
        .split(';')
        .filter_map(|item| item.split_once(':'))
        .map(|(key, value)| (key.trim(), value.trim()))
        .collect::<BTreeMap<_, _>>();
    let position = |key| style.get(key).and_then(|value| length(value));
    let origin = attr(element, "coordorigin")
        .and_then(list)
        .unwrap_or_else(|| vec![0.0, 0.0]);
    let bounds = attr(element, "coordsize").and_then(list);
    let points = raw
        .chunks_exact(2)
        .map(|point| {
            if let (Some([w, h]), [left, top], Some(width), Some(height)) = (
                bounds.as_deref(),
                origin.as_slice(),
                position("width"),
                position("height"),
            ) && *w > 0.0
                && *h > 0.0
            {
                [(point[0] - left) * width / w, (point[1] - top) * height / h]
            } else {
                [point[0], point[1]]
            }
        })
        .collect::<Vec<_>>();
    let stroke = element
        .children
        .iter()
        .find(|node| node.is(VML_NS, "stroke"));
    let weight = stroke
        .and_then(|node| attr(node, "weight"))
        .or_else(|| attr(element, "strokeweight"))
        .and_then(length)
        .unwrap_or(96.0 / 72.0)
        .clamp(0.01, 1000.0);
    let mut limits = [
        f64::INFINITY,
        f64::INFINITY,
        f64::NEG_INFINITY,
        f64::NEG_INFINITY,
    ];
    for [x, y] in &points {
        limits[0] = limits[0].min(*x);
        limits[1] = limits[1].min(*y);
        limits[2] = limits[2].max(*x);
        limits[3] = limits[3].max(*y);
    }
    let radius = weight / 2.0;
    let (left, top) = (limits[0] - radius, limits[1] - radius);
    let (width, height) = (limits[2] - left + radius, limits[3] - top + radius);
    let offset = (
        position("margin-left")
            .or_else(|| position("left"))
            .unwrap_or(0.0),
        position("margin-top")
            .or_else(|| position("top"))
            .unwrap_or(0.0),
    );
    let angle = style
        .get("rotation")
        .and_then(|value| value.parse::<f64>().ok())
        .filter(|value| value.is_finite())
        .unwrap_or(0.0)
        .to_radians();
    let (sin, cos) = angle.sin_cos();
    let geometry = Affine {
        width,
        height,
        matrix: Matrix {
            a: cos,
            b: sin,
            c: -sin,
            d: cos,
            e: offset.0 + left + width / 2.0 - cos * width / 2.0 + sin * height / 2.0,
            f: offset.1 + top + height / 2.0 - sin * width / 2.0 - cos * height / 2.0,
        },
    };
    geometry.validate().ok()?;
    let commands = points.iter().enumerate().map(|(index, [x, y])|
        json!({"kind":if index == 0 {"move"} else {"line"}, "values":[x-left,y-top]})).collect::<Vec<_>>();
    let enabled = |value| !matches!(value, Some("false" | "f" | "0"));
    let fill = enabled(attr(element, "filled")) && attr(element, "fillcolor").is_some();
    let stroked =
        enabled(attr(element, "stroked")) && enabled(stroke.and_then(|node| attr(node, "on")));
    let solid = |color: &str| json!({"kind":"solid","color":color});
    let foreground = stroke
        .and_then(|node| attr(node, "color"))
        .or_else(|| attr(element, "strokecolor"))
        .unwrap_or("#000000");
    let source = geometry_source(
        width,
        height,
        commands,
        if fill { "norm" } else { "none" },
        stroked,
    );
    let paint = json!({"version":1,"fill":if fill {solid(attr(element,"fillcolor")?)} else {json!({"kind":"none"})},
        "stroke":{"width":weight,"fill":if stroked {solid(foreground)} else {json!({"kind":"none"})},
            "join":match stroke.and_then(|node| attr(node,"joinstyle")) {Some("bevel")=>"bevel",Some("round")=>"round",_=>"miter"},
            "cap":match stroke.and_then(|node| attr(node,"endcap")) {Some("round")=>"round",Some("square")=>"square",_=>"flat"}}});
    let floating = style
        .get("position")
        .is_some_and(|value| *value == "absolute");
    Some((geometry, source, paint, floating))
}

fn geometry_source(
    width: f64,
    height: f64,
    commands: Vec<Value>,
    fill: &str,
    stroke: bool,
) -> Value {
    custom_geometry(vec![geometry_path(width, height, commands, fill, stroke)])
}

fn geometry_path(width: f64, height: f64, commands: Vec<Value>, fill: &str, stroke: bool) -> Value {
    json!({"width":width,"height":height,"commands":commands,"fill":fill,"stroke":stroke,"extrusion":false})
}

fn custom_geometry(paths: Vec<Value>) -> Value {
    json!({"kind":"custom","geometry":{"adjustments":[],"guides":[{"name":"OfficeStudioFreehand","formula":"val 1"}],
        "handles":[],"connections":[],"textRect":{"left":"l","top":"t","right":"r","bottom":"b"},
        "paths":paths}})
}

fn child<'a>(element: &'a Element, name: &str) -> Option<&'a Element> {
    element.children.iter().find(|node| node.is(NS, name))
}

pub(crate) fn content_part(element: &Element) -> bool {
    shapes::native::ink_content_part(element)
}

pub(crate) fn sheet_content_part(anchor: &Element) -> Option<&Element> {
    let mut parts = Vec::new();
    ink_parts(anchor, &mut parts);
    parts.first().copied()
}

pub(crate) fn sheet_identity(anchor: &Element) -> Option<u32> {
    let part = anchor.children.iter().find(|node| content_part(node))?;
    part.descendants("cNvPr")
        .iter()
        .find(|node| shapes::native::drawing_identity(node))
        .and_then(|node| attr(node, "id")?.parse::<u32>().ok())
        .filter(|id| *id != 0)
}

pub(crate) fn group_parts(group: &Element) -> impl Iterator<Item = (&Element, &Element)> {
    fn collect<'a>(group: &'a Element, members: &mut Vec<(&'a Element, &'a Element)>) {
        for child in &group.children {
            if let Some(part) = shapes::native::grouped_ink_part(child) {
                members.push((child, part));
            } else if shapes::native::drawing(child, "grpSp")
                || child.is(office_io_common::document_shape::WPG_NS, "grpSp")
            {
                collect(child, members);
            }
        }
    }
    let mut members = Vec::new();
    collect(group, &mut members);
    members.into_iter()
}

pub(crate) fn read_group_members(
    group: &Element,
    ids: &BTreeMap<String, String>,
    mut dependencies: impl FnMut(&Element) -> Result<Package, String>,
) -> Result<BTreeMap<u32, Shape>, String> {
    let mut shapes = BTreeMap::new();
    for (member, part) in group_parts(group) {
        let id = shapes::native::ink_identity(part)
            .and_then(|identity| attr(identity, "id"))
            .ok_or("Group ink has no native identity")?;
        let author = ids
            .get(id)
            .cloned()
            .ok_or("Group ink has no model identity")?;
        let assets = dependencies(member)?;
        let (id, shape) = project_group_member(member, part, &assets, author)?
            .ok_or("Group ink references an unsupported content part")?;
        if shapes.insert(id, shape).is_some() {
            return Err("Duplicate group ink identity".into());
        }
    }
    Ok(shapes)
}

pub(crate) fn project_group_member(
    member: &Element,
    part: &Element,
    package: &Package,
    author_id: String,
) -> Result<Option<(u32, Shape)>, String> {
    let Some(identity) = shapes::native::ink_identity(part) else {
        return Ok(None);
    };
    let id = attr(identity, "id")
        .and_then(|value| value.parse::<u32>().ok())
        .filter(|id| *id > 0)
        .ok_or("Invalid native group ink identity")?;
    let geometry = shapes::native_groups::ink_frame(part)?;
    let Some((source, paint)) = project(part, package, geometry.width, geometry.height)? else {
        return Ok(None);
    };
    let mut retained = member.clone();
    if let Some((prefix, _)) = part.qualified_name.split_once(':') {
        retained.set_attr(&format!("xmlns:{prefix}"), part.namespace.clone());
    }
    let shape = serde_json::from_value(json!({
        "id":author_id,"geometry":geometry,"source":source,"shapeData":paint,
        "name":attr(identity,"name"),"description":attr(identity,"descr"),
        "visible":!attr(identity,"hidden").is_some_and(|value| matches!(value,"1" | "true")),
        "selectable":!part.descendants("contentPartLocks").iter()
            .any(|locks| attr(locks,"noSelect").is_some_and(|value| matches!(value,"1" | "true"))),
        "metadata":{"officeGroupedInkSource":{"version":1,"memberXml":retained.render(),
            "nativeId":id,"package":package}},
    }))
    .map_err(|error| format!("Invalid group ink projection: {error}"))?;
    Ok(Some((id, shape)))
}

pub(crate) fn project_sheet(
    anchor: &Element,
    package: &Package,
    id: u32,
    sheet_id: &str,
    author_id: String,
    extent: Option<(f64, f64)>,
) -> Result<Option<Shape>, String> {
    let Some(part) = sheet_content_part(anchor) else {
        return Ok(None);
    };
    let transform = part.children.iter().find(|node| node.name == "xfrm");
    let source_extent =
        transform.and_then(|xfrm| xfrm.children.iter().find(|node| node.name == "ext"));
    let position = shapes::native::child(anchor, "pos").or_else(|| {
        transform.and_then(|xfrm| xfrm.children.iter().find(|node| node.name == "off"))
    });
    let coordinate = |element: Option<&Element>, field| {
        element
            .and_then(|element| attr(element, field))
            .and_then(|value| value.parse::<f64>().ok())
            .filter(|value| value.is_finite() && value.abs() <= 9.525e12)
            .map(|value| value / 9525.0)
    };
    let (width, height) = extent
        .or_else(|| {
            let ext = shapes::native::child(anchor, "ext").or(source_extent);
            Some((coordinate(ext, "cx")?, coordinate(ext, "cy")?))
        })
        .unwrap_or((80.0, 30.0));
    let (width, height) = (width.max(0.01), height.max(0.01));
    let Some((source, shape_data)) = project(anchor, package, width, height)? else {
        return Ok(None);
    };
    let left = coordinate(position, "x").unwrap_or(0.0);
    let top = coordinate(position, "y").unwrap_or(0.0);
    let identity = part
        .descendants("cNvPr")
        .into_iter()
        .find(|node| attr(node, "id").is_some_and(|value| value.parse::<u32>().ok() == Some(id)));
    let geometry = Affine {
        width,
        height,
        matrix: Matrix {
            a: 1.0,
            b: 0.0,
            c: 0.0,
            d: 1.0,
            e: left,
            f: top,
        },
    };
    let marker = |name| -> Result<Value, String> {
        let node = shapes::native::child(anchor, name).ok_or("Ink drawing has no anchor marker")?;
        let read = |name| {
            shapes::native::child(node, name)
                .and_then(|node| node.text.parse::<f64>().ok())
                .unwrap_or(0.0)
        };
        let (row, col) = (read("row"), read("col"));
        let (row_offset, column_offset) = (read("rowOff"), read("colOff"));
        if ![row, col, row_offset, column_offset]
            .into_iter()
            .all(|value| value.is_finite() && value >= 0.0)
            || row > 1_048_575.0
            || col > 16_383.0
            || row.fract() != 0.0
            || col.fract() != 0.0
        {
            return Err("Invalid InkML worksheet drawing marker".into());
        }
        Ok(
            json!({"row":row as u32,"column":col as u32,"rowOffset":row_offset/9525.0,"columnOffset":column_offset/9525.0}),
        )
    };
    let placement = if shapes::native::drawing(anchor, "twoCellAnchor") {
        json!({"kind":"both","from":marker("from")?,"to":marker("to")?})
    } else if shapes::native::drawing(anchor, "oneCellAnchor") {
        json!({"kind":"position","from":marker("from")?,"width":width,"height":height})
    } else {
        json!({"kind":"none","left":left,"top":top,"width":width,"height":height})
    };
    let mut shape = Shape {
        id: author_id,
        sheet_id: Some(sheet_id.into()),
        geometry,
        source,
        placement: Some(placement),
        name: identity
            .as_ref()
            .and_then(|node| attr(node, "name"))
            .map(str::to_owned),
        description: identity
            .as_ref()
            .and_then(|node| attr(node, "descr"))
            .map(str::to_owned),
        visible: Some(
            !identity
                .as_ref()
                .and_then(|node| attr(node, "hidden"))
                .is_some_and(|value| matches!(value, "1" | "true")),
        ),
        selectable: Some(true),
        shape_data: Some(shape_data),
        metadata: None,
        office_shape_geometry: None,
        office_shape_transform: None,
        office_shape_unmapped: Vec::new(),
        office_smart_art_shapes: Vec::new(),
    };
    let baseline = shapes::semantic(&shape)?;
    shape.metadata = Some(
        json!({"officeSheetInkSource":{"version":1,"anchorXml":anchor.render(),"nativeId":id,"package":package,"baseline":baseline}}),
    );
    shape.validate()?;
    Ok(Some(shape))
}

fn ink_parts<'a>(node: &'a Element, output: &mut Vec<&'a Element>) {
    if content_part(node) {
        output.push(node);
    } else {
        for child in &node.children {
            ink_parts(child, output);
        }
    }
}

#[derive(Clone, Copy, PartialEq)]
enum Difference {
    Absolute,
    First,
    Second,
}

#[derive(Default)]
struct Coordinate {
    position: Option<f64>,
    velocity: Option<f64>,
    acceleration: Option<f64>,
    mode: Option<Difference>,
}

impl Coordinate {
    fn advance(&mut self, mode: Option<Difference>, input: Option<f64>) -> Option<f64> {
        let mode = mode.or(self.mode).unwrap_or(Difference::Absolute);
        let value = match mode {
            Difference::Absolute => {
                let next = input.or(self.position)?;
                self.velocity = None;
                self.acceleration = None;
                next
            }
            Difference::First => {
                let velocity = input.or(self.velocity)?;
                self.velocity = Some(velocity);
                self.acceleration = None;
                self.position? + velocity
            }
            Difference::Second => {
                let acceleration = input.or(self.acceleration)?;
                let velocity = self.velocity? + acceleration;
                self.velocity = Some(velocity);
                self.acceleration = Some(acceleration);
                self.position? + velocity
            }
        };
        self.mode = Some(mode);
        self.position = Some(value);
        (value.is_finite() && value.abs() <= 1e12).then_some(value)
    }
}

enum Sample {
    Value(f64),
    Previous,
    Flag,
}

fn take_space(input: &mut &str) {
    *input = input.trim_start_matches(|value: char| value.is_ascii_whitespace());
}

fn sample(input: &mut &str) -> Option<(Option<Difference>, Sample)> {
    take_space(input);
    let mut chars = input.chars();
    let mode = match chars.next()? {
        '!' => Some(Difference::Absolute),
        '\'' => Some(Difference::First),
        '"' => Some(Difference::Second),
        _ => None,
    };
    if mode.is_some() {
        *input = chars.as_str();
        take_space(input);
    }
    let sign = if let Some(rest) = input.strip_prefix('-') {
        *input = rest;
        take_space(input);
        -1.0
    } else {
        1.0
    };
    let first = input.as_bytes().first().copied()?;
    if matches!(first, b'T' | b'F' | b'?' | b'*') {
        *input = &input[1..];
        return Some((
            mode,
            if first == b'*' {
                Sample::Previous
            } else {
                Sample::Flag
            },
        ));
    }
    if let Some(rest) = input.strip_prefix('#') {
        let end = rest.bytes().take_while(u8::is_ascii_hexdigit).count();
        let value = u64::from_str_radix(&rest[..end], 16).ok()? as f64;
        *input = &rest[end..];
        return Some((mode, Sample::Value(sign * value)));
    }
    let bytes = input.as_bytes();
    let mut end = bytes
        .iter()
        .take_while(|digit| digit.is_ascii_digit())
        .count();
    if bytes.get(end) == Some(&b'.') {
        end += 1;
        end += bytes[end..]
            .iter()
            .take_while(|digit| digit.is_ascii_digit())
            .count();
    }
    if matches!(bytes.get(end), Some(b'e' | b'E')) {
        end += 1;
        if matches!(bytes.get(end), Some(b'+' | b'-')) {
            end += 1;
        }
        end += bytes[end..]
            .iter()
            .take_while(|digit| digit.is_ascii_digit())
            .count();
    }
    let value = input[..end].parse::<f64>().ok()?;
    *input = &input[end..];
    Some((mode, Sample::Value(sign * value)))
}

fn trace(
    input: &str,
    x: usize,
    y: usize,
    channels: usize,
    budget: &mut usize,
) -> Option<Vec<[f64; 2]>> {
    let mut points = Vec::new();
    let mut x_state = Coordinate::default();
    let mut y_state = Coordinate::default();
    let mut rows = input.split(',').peekable();
    while let Some(mut row) = rows.next() {
        take_space(&mut row);
        if row.is_empty() && rows.peek().is_none() {
            break;
        }
        *budget = budget.checked_sub(1)?;
        let mut point = [0.0; 2];
        for index in 0..channels {
            let (mode, value) = sample(&mut row)?;
            let (state, output) = if index == x {
                (&mut x_state, &mut point[0])
            } else if index == y {
                (&mut y_state, &mut point[1])
            } else {
                continue;
            };
            let value = match value {
                Sample::Value(value) => Some(value),
                Sample::Previous => None,
                Sample::Flag => return None,
            };
            *output = state.advance(mode, value)?;
        }
        while !row.trim().is_empty() {
            sample(&mut row)?;
        }
        points.push(point);
    }
    (!points.is_empty()).then_some(points)
}

fn key(value: Option<&str>) -> Option<&str> {
    value?.strip_prefix('#').filter(|value| !value.is_empty())
}

#[derive(Clone, Debug, PartialEq)]
struct Brush {
    color: String,
    opacity: f64,
    width: f64,
    rectangle: bool,
}

impl Brush {
    fn from_node(node: Option<&Element>) -> Self {
        let property = |name| {
            node.and_then(|node| {
                node.children
                    .iter()
                    .find(|item| item.is(NS, "brushProperty") && attr(item, "name") == Some(name))
            })
        };
        let width = property("width")
            .and_then(|node| {
                let value = attr(node, "value")?.parse::<f64>().ok()?;
                let multiplier = match attr(node, "units").unwrap_or("cm") {
                    "cm" => 96.0 / 2.54,
                    "mm" => 96.0 / 25.4,
                    "in" => 96.0,
                    "pt" => 96.0 / 72.0,
                    "px" => 1.0,
                    _ => return None,
                };
                (value.is_finite() && value > 0.0).then_some(value * multiplier)
            })
            .unwrap_or(0.053 * 96.0 / 2.54)
            .clamp(0.01, 1000.0);
        let color = property("color")
            .and_then(|node| attr(node, "value"))
            .filter(|value| {
                value.strip_prefix('#').is_some_and(|rgb| {
                    rgb.len() == 6 && rgb.bytes().all(|byte| byte.is_ascii_hexdigit())
                })
            })
            .unwrap_or("#000000")
            .to_owned();
        let transparency = property("transparency")
            .and_then(|node| attr(node, "value"))
            .and_then(|value| value.parse::<u8>().ok())
            .unwrap_or(0);
        let rectangle = property("tip").and_then(|node| attr(node, "value")) == Some("rectangle");
        Self {
            width,
            color,
            opacity: 1.0 - f64::from(transparency) / 255.0,
            rectangle,
        }
    }

    fn paint(&self) -> Value {
        json!({"width":self.width,"join":"round","cap":if self.rectangle {"square"} else {"round"},
            "fill":{"kind":"solid","color":self.color,"opacity":self.opacity}})
    }
}

struct Stroke {
    points: Vec<[f64; 2]>,
    brush: Brush,
}

fn collect_strokes(
    node: &Element,
    context: Option<&str>,
    brush: Option<&str>,
    definitions: &BTreeMap<&str, &Element>,
    strokes: &mut Vec<Stroke>,
    budget: &mut usize,
) -> Option<()> {
    let context = key(attr(node, "contextRef")).or(context);
    let brush = key(attr(node, "brushRef")).or(brush);
    for child_node in &node.children {
        if child_node.is(NS, "traceGroup") {
            collect_strokes(child_node, context, brush, definitions, strokes, budget)?;
        } else if child_node.is(NS, "trace") && attr(child_node, "type") != Some("penUp") {
            if strokes.len() >= MAX_STROKES {
                return None;
            }
            let context = key(attr(child_node, "contextRef"))
                .or(context)
                .and_then(|id| definitions.get(id).copied());
            let source = context.and_then(|node| child(node, "inkSource"));
            let chart = source.and_then(|node| child(node, "traceFormat"));
            let (x, y, channels) = if let Some(chart) = chart {
                let channels = chart
                    .children
                    .iter()
                    .filter(|node| node.is(NS, "channel"))
                    .collect::<Vec<_>>();
                let index = |name| {
                    channels
                        .iter()
                        .position(|node| attr(node, "name") == Some(name))
                };
                (index("X")?, index("Y")?, channels.len())
            } else {
                (0, 1, 2)
            };
            if channels > 64 {
                return None;
            }
            let brush = key(attr(child_node, "brushRef"))
                .or(brush)
                .or_else(|| context.and_then(|node| key(attr(node, "brushRef"))))
                .and_then(|id| definitions.get(id).copied())
                .filter(|node| node.is(NS, "brush"));
            strokes.push(Stroke {
                points: trace(&child_node.text, x, y, channels, budget)?,
                brush: Brush::from_node(brush),
            });
        }
    }
    Some(())
}

pub(crate) fn project(
    drawing: &Element,
    package: &Package,
    width: f64,
    height: f64,
) -> Result<Option<(Value, Value)>, String> {
    let mut parts = Vec::new();
    ink_parts(drawing, &mut parts);
    let [part] = parts.as_slice() else {
        return Ok(None);
    };
    let Some(id) = part
        .attribute_ns(native::REL_NS, "id")
        .or_else(|| part.attribute_ns(native::STRICT_REL_NS, "id"))
    else {
        return Ok(None);
    };
    let Some(link) = package
        .relationships
        .iter()
        .find(|link| link.id == id && !link.external && link.kind.ends_with("/customXml"))
    else {
        return Ok(None);
    };
    let path = opc::resolve_target(package.owner_part.trim_start_matches('/'), &link.target)?;
    let Some(data) = package.parts.iter().find(|part| {
        part.content_type == "application/inkml+xml"
            && part
                .part_name
                .trim_start_matches('/')
                .eq_ignore_ascii_case(&path)
    }) else {
        return Ok(None);
    };
    let bytes = native::decode(&data.data_base64)?;
    let (text, _, _) = opc::decode_xml_text(&bytes, native::MAX_PART_BYTES)?;
    let root = xml::parse(&text)?;
    if !root.is(NS, "ink") {
        return Err("Invalid InkML root".into());
    }
    let mut definitions = BTreeMap::new();
    if let Some(section) = child(&root, "definitions") {
        for node in &section.children {
            if let Some(id) = node.attribute_ns(XML_NS, "id") {
                if definitions.insert(id, node).is_some() {
                    return Err("Duplicate InkML definition".into());
                }
            }
        }
    }
    let mut strokes = Vec::new();
    let mut budget = MAX_POINTS;
    collect_strokes(&root, None, None, &definitions, &mut strokes, &mut budget)
        .ok_or("Invalid or oversized InkML trace")?;
    if strokes.is_empty() {
        return Ok(None);
    }
    Ok(Some(project_strokes(&strokes, width, height)))
}

fn project_strokes(strokes: &[Stroke], width: f64, height: f64) -> (Value, Value) {
    let mut bounds = [
        f64::INFINITY,
        f64::INFINITY,
        f64::NEG_INFINITY,
        f64::NEG_INFINITY,
    ];
    for point in strokes.iter().flat_map(|stroke| &stroke.points) {
        bounds[0] = bounds[0].min(point[0]);
        bounds[1] = bounds[1].min(point[1]);
        bounds[2] = bounds[2].max(point[0]);
        bounds[3] = bounds[3].max(point[1]);
    }
    const VIEWPORT: f64 = 100_000.0;
    let max_width = strokes
        .iter()
        .map(|stroke| stroke.brush.width)
        .fold(0.0, f64::max);
    let margin = (max_width / 2.0 / width.min(height).max(1.0)).clamp(0.0, 0.2) * VIEWPORT;
    let point = |value, start, end| {
        if start == end {
            VIEWPORT / 2.0
        } else {
            margin + (value - start) / (end - start) * (VIEWPORT - 2.0 * margin)
        }
    };
    let mut paths = Vec::new();
    let mut paints = Vec::new();
    for layer in
        strokes.chunk_by(|left, right| left.brush == right.brush && left.brush.opacity == 1.0)
    {
        let brush = &layer[0].brush;
        let mut commands = Vec::new();
        for stroke in layer {
            for (index, [x, y]) in stroke.points.iter().copied().enumerate() {
                let x = point(x, bounds[0], bounds[2]);
                let y = point(y, bounds[1], bounds[3]);
                commands
                    .push(json!({"kind":if index == 0 { "move" } else { "line" }, "values":[x,y]}));
                if stroke.points.len() == 1 {
                    commands.push(json!({"kind":"line","values":[x + 0.01,y]}));
                }
            }
        }
        paths.push(geometry_path(VIEWPORT, VIEWPORT, commands, "none", true));
        paints.push(brush.paint());
    }
    let paint = if paints.len() == 1 {
        json!({"version":1,"fill":{"kind":"none"},"stroke":paints.pop()})
    } else {
        json!({"version":1,"fill":{"kind":"none"},"pathStrokes":paints})
    };
    (custom_geometry(paths), paint)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn compact_explicit_and_differential_traces_keep_channel_state() {
        let mut points = 4;
        assert_eq!(
            trace("100 200,'20'-40,\"5\"-4,3 6", 0, 1, 2, &mut points).unwrap(),
            vec![
                [100.0, 200.0],
                [120.0, 160.0],
                [145.0, 116.0],
                [173.0, 78.0]
            ]
        );
        assert!(trace("'10'20", 0, 1, 2, &mut 1).is_none());
        assert!(trace("1 2,3 4", 0, 1, 2, &mut 1).is_none());
    }

    #[test]
    fn vml_polyline_supports_units_and_the_vml_coordinate_space() {
        let element = xml::parse(
            r##"<v:polyline xmlns:v="urn:schemas-microsoft-com:vml"
            style="position:absolute;left:12pt;top:24pt;width:96px;height:48px"
            coordorigin="10,20" coordsize="100,100" points="10,20 110,120"
            strokecolor="#234567" strokeweight="1.5pt"><v:stroke endcap="round"/></v:polyline>"##,
        )
        .unwrap();
        let (geometry, source, paint, floating) = project_vml(&element).unwrap();
        assert!(floating);
        assert_eq!((geometry.width, geometry.height), (98.0, 50.0));
        assert_eq!((geometry.matrix.e, geometry.matrix.f), (15.0, 31.0));
        assert_eq!(
            source["geometry"]["paths"][0]["commands"][1]["values"],
            json!([97.0, 49.0])
        );
        assert_eq!(paint["stroke"]["fill"]["color"], "#234567");
    }
}
