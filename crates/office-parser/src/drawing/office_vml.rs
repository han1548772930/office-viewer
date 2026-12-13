//! Project legacy VML shapes onto the existing editor geometry and paint.

use std::collections::BTreeMap;

use office_io_common::chart_color;
use office_io_common::conditional_format_xml::Element;
use office_io_common::sheet_shape::{self as shape, Affine, Matrix, Shape};
use serde_json::{Value, json};

use crate::office_ink;
use crate::office_vml_geometry::{self as geometry, NS, attr, child};

#[path = "office_vml_media.rs"]
pub(crate) mod media;
#[path = "office_vml_presets.rs"]
mod presets;
#[path = "office_vml_shadow.rs"]
mod shadow_matrix;
#[path = "office_vml_text.rs"]
mod text;

const OFFICE_NS: &str = "urn:schemas-microsoft-com:office:office";
const EXCEL_NS: &str = "urn:schemas-microsoft-com:office:excel";
const WORD_NS: &str = "urn:schemas-microsoft-com:office:word";

type Style<'a> = BTreeMap<&'a str, &'a str>;

pub(crate) struct Projection {
    pub(crate) frame: Affine,
    pub(crate) source: Value,
    pub(crate) paint: Value,
    pub(crate) floating: bool,
    pub(crate) visible: bool,
}

pub(crate) fn templates(root: &Element) -> BTreeMap<&str, &Element> {
    let mut templates = BTreeMap::new();
    let mut nodes = vec![root.children.iter()];
    while let Some(children) = nodes.last_mut() {
        if let Some(node) = children.next() {
            if node.is(NS, "shapetype")
                && let Some(id) = attr(node, "id")
            {
                templates.insert(id, node);
            }
            nodes.push(node.children.iter());
        } else {
            nodes.pop();
        }
    }
    templates
}

pub(crate) fn candidate(node: &Element) -> bool {
    node.namespace == NS
        && matches!(
            node.name.as_str(),
            "shape" | "polyline" | "rect" | "roundrect" | "oval" | "line" | "curve"
        )
        && !node.children.iter().any(|child| {
            child.is(NS, "imagedata")
                || child.is(NS, "fill")
                    && child.attrs.keys().any(|attribute| {
                        child
                            .attribute_namespaces
                            .get(attribute)
                            .is_some_and(|namespace| {
                                namespace == shape::REL_NS
                                    || namespace
                                        == "http://purl.oclc.org/ooxml/officeDocument/relationships"
                            })
                    })
                || child.is(OFFICE_NS, "OLEObject")
                || child.is(OFFICE_NS, "signatureline")
                || child.is(EXCEL_NS, "ClientData")
                    && !matches!(attr(child, "ObjectType"), None | Some("Shape"))
        })
}

pub(crate) fn is_group(node: &Element) -> bool {
    node.is(NS, "group")
}

fn length(value: &str) -> Option<f64> {
    let value = value.trim();
    let units = [
        ("pt", 96.0 / 72.0),
        ("px", 1.0),
        ("in", 96.0),
        ("pc", 16.0),
        ("mm", 96.0 / 25.4),
        ("cm", 96.0 / 2.54),
    ];
    let (number, scale) = units
        .into_iter()
        .find_map(|(unit, scale)| Some((value.strip_suffix(unit)?, scale)))
        .unwrap_or((value, 1.0));
    let parsed = number.parse::<f64>().ok()? * scale;
    (parsed.is_finite() && parsed.abs() <= 1e7).then_some(parsed)
}

fn style<'a>(node: &'a Element, template: Option<&'a Element>) -> Style<'a> {
    template
        .into_iter()
        .chain(std::iter::once(node))
        .filter_map(|node| attr(node, "style"))
        .flat_map(|style| style.split(';'))
        .filter_map(|value| value.split_once(':'))
        .map(|(name, value)| (name.trim(), value.trim()))
        .collect()
}

fn number(style: &Style<'_>, name: &str) -> Option<f64> {
    style.get(name).and_then(|value| length(value))
}

fn degrees(value: &str) -> Option<f64> {
    let (number, scale) = if let Some(value) = value.strip_suffix("fd") {
        (value, 65_536.0)
    } else {
        (value.strip_suffix("deg").unwrap_or(value), 1.0)
    };
    let result = number.parse::<f64>().ok()? / scale;
    result.is_finite().then_some(result.rem_euclid(360.0))
}

fn frame(style: &Style<'_>, left: f64, top: f64, width: f64, height: f64) -> Option<Affine> {
    let angle = style
        .get("rotation")
        .and_then(|value| degrees(value))
        .unwrap_or(0.0);
    let flip = style.get("flip").copied().unwrap_or("");
    let sx = if flip.contains('x') { -1.0 } else { 1.0 };
    let sy = if flip.contains('y') { -1.0 } else { 1.0 };
    let (sin, cos) = angle.to_radians().sin_cos();
    let (a, b, c, d) = (cos * sx, sin * sx, -sin * sy, cos * sy);
    let geometry = Affine {
        width,
        height,
        matrix: Matrix {
            a,
            b,
            c,
            d,
            e: left + width / 2.0 - (a * width + c * height) / 2.0,
            f: top + height / 2.0 - (b * width + d * height) / 2.0,
        },
    };
    geometry.validate().ok()?;
    Some(geometry)
}

fn enabled(value: Option<&str>) -> bool {
    !matches!(value, Some("false" | "f" | "0"))
}

fn fraction(value: &str) -> Option<f64> {
    let (number, divisor) = if let Some(value) = value.strip_suffix('%') {
        (value, 100.0)
    } else if let Some(value) = value.strip_suffix('f') {
        (value, 65_536.0)
    } else {
        (value, 1.0)
    };
    let value = number.trim().parse::<f64>().ok()? / divisor;
    value.is_finite().then_some(value.clamp(0.0, 1.0))
}

fn color(value: Option<&str>, fallback: &str) -> String {
    let value = value.unwrap_or(fallback);
    let value = value
        .split_once(" [")
        .map_or(value, |(color, _)| color)
        .trim();
    chart_color::rgba(value)
        .map(|(rgb, alpha)| chart_color::css_rgba(rgb, alpha))
        .unwrap_or_else(|_| fallback.to_owned())
}

// The VML color, fixed-point opacity and offset become an outer shadow in
// ONLYOFFICE's ASCOfficeDrawingConverter.cpp at 17bd0351dd86be42e98382086938e18969a4e7ab.
fn shadow(node: &Element, frame: &Affine) -> Option<Value> {
    if !enabled(attr(node, "on")) {
        return None;
    }
    let (x, y) = attr(node, "offset").unwrap_or("2pt,2pt").split_once(',')?;
    let offset = |value: &str, extent: f64| match value.trim().strip_suffix('%') {
        Some(percent) => percent
            .trim()
            .parse::<f64>()
            .ok()
            .map(|part| part * extent / 100.0),
        None => length(value),
    };
    let x = offset(x, frame.width)?;
    let y = offset(y, frame.height)?;
    let distance = x.hypot(y);
    if !distance.is_finite() || distance > 1e7 {
        return None;
    }
    let mut shadow = json!({"kind":"outer","color":color(attr(node,"color"),"#808080"),
        "opacity":attr(node,"opacity").and_then(fraction).unwrap_or(1.0),
        "blur":0,"distance":distance,"angle":y.atan2(x).to_degrees().rem_euclid(360.0),
        "rotateWithShape":false});
    if let Some(matrix) = attr(node, "matrix") {
        shadow_matrix::apply(&mut shadow, matrix);
    }
    Some(shadow)
}

fn fill(element: Option<&Element>, foreground: Option<&str>) -> Value {
    let property = |key| element.and_then(|node| attr(node, key));
    let foreground = color(property("color").or(foreground), "#ffffff");
    let opacity = property("opacity").and_then(fraction).unwrap_or(1.0);
    let kind = match property("type") {
        Some("gradient") => "linear",
        Some("gradientRadial") => "radial",
        _ => return json!({"kind":"solid","color":foreground,"opacity":opacity}),
    };
    let background = color(property("color2"), "#ffffff");
    let end_opacity = property("opacity2")
        .or_else(|| element.and_then(|node| node.attribute_ns(OFFICE_NS, "opacity2")))
        .and_then(fraction)
        .unwrap_or(1.0);
    let mut stops = vec![json!({"position":0.0,"color":foreground,"opacity":opacity})];
    if let Some(colors) = property("colors") {
        for entry in colors.split(';').take(254) {
            if let Some((position, value)) = entry.trim().split_once(char::is_whitespace)
                && let Some(position) = fraction(position)
                && position > 0.0
                && position < 1.0
            {
                stops.push(json!({"position":position,"color":color(Some(value),"#ffffff"),"opacity":opacity+(end_opacity-opacity)*position}));
            }
        }
    }
    stops.push(json!({"position":1.0,"color":background,"opacity":end_opacity}));
    // VML's angle is measured from the vertical. DrawingML starts at the x axis.
    let angle = (270.0 - property("angle").and_then(degrees).unwrap_or(0.0)).rem_euclid(360.0);
    let mut gradient = json!({"kind":kind,"angle":angle,"stops":stops});
    if kind == "radial" {
        let [x, y] = property("focusposition")
            .and_then(|value| {
                let (x, y) = value.split_once(',')?;
                Some([fraction(x)?, fraction(y)?])
            })
            .unwrap_or([0.5, 0.5]);
        gradient["focus"] = json!({"left":x,"top":y,"right":1.0-x,"bottom":1.0-y});
    }
    json!({"kind":"gradient","gradient":gradient})
}

fn arrow(node: Option<&Element>, end: &str) -> Option<Value> {
    let node = node?;
    let kind = match attr(node, &format!("{end}arrow"))? {
        "block" => "triangle",
        "classic" => "stealth",
        "open" => "open",
        "diamond" => "diamond",
        "oval" => "oval",
        _ => return None,
    };
    let size = |property: &str, small: &str, large: &str| match attr(node, property) {
        Some(value) if value == small => "small",
        Some(value) if value == large => "large",
        _ => "medium",
    };
    Some(
        json!({"kind":kind,"width":size(&format!("{end}arrowwidth"),"narrow","wide"),
        "length":size(&format!("{end}arrowlength"),"short","long")}),
    )
}

fn stroke(
    element: Option<&Element>,
    color_source: Option<&str>,
    weight: f64,
    enabled: bool,
) -> Value {
    let property = |key| element.and_then(|node| attr(node, key));
    let dash = match property("dashstyle")
        .unwrap_or("")
        .to_ascii_lowercase()
        .as_str()
    {
        "shortdash" => "systemDash",
        "shortdot" => "roundDot",
        "shortdashdot" => "systemDashDot",
        "shortdashdotdot" => "systemDashDotDot",
        "dot" => "squareDot",
        "dash" => "dash",
        "dashdot" => "dashDot",
        "longdash" => "longDash",
        "longdashdot" => "longDashDot",
        "longdashdotdot" => "longDashDotDot",
        _ => "solid",
    };
    let fill = if enabled {
        json!({"kind":"solid","color":color(property("color").or(color_source),"#000000"),
            "opacity":property("opacity").and_then(fraction).unwrap_or(1.0)})
    } else {
        json!({"kind":"none"})
    };
    let mut stroke = json!({"width":weight,"fill":fill,"dash":dash,
        "join":match property("joinstyle") {Some("round")=>"round",Some("bevel")=>"bevel",_=>"miter"},
        "cap":match property("endcap") {Some("round")=>"round",Some("square")=>"square",_=>"flat"}});
    for (property, name) in [("start", "startArrow"), ("end", "endArrow")] {
        if let Some(arrow) = arrow(element, property) {
            stroke[name] = arrow;
        }
    }
    stroke
}

fn simple_segment(node: &Element, style: &Style<'_>, weight: f64) -> Option<(Affine, Value)> {
    let read = |key| {
        let (x, y) = attr(node, key)?.split_once(',')?;
        Some([length(x)?, length(y)?])
    };
    let start = read("from")?;
    let end = read("to")?;
    let controls = if node.name == "curve" {
        Some([read("control1")?, read("control2")?])
    } else {
        None
    };
    let mut points = vec![start, end];
    points.extend(controls.into_iter().flatten());
    let (left, right, top, bottom) = points.into_iter().fold(
        (start[0], start[0], start[1], start[1]),
        |(l, r, t, b), [x, y]| (l.min(x), r.max(x), t.min(y), b.max(y)),
    );
    let margin = weight / 2.0;
    let (width, height) = (right - left + weight, bottom - top + weight);
    let geometry = frame(style, left - margin, top - margin, width, height)?;
    let local = |[x, y]: [f64; 2]| [x - left + margin, y - top + margin];
    let at = local(end);
    let segment = if let Some([first, second]) = controls {
        let [x1, y1] = local(first);
        let [x2, y2] = local(second);
        json!({"kind":"cubic","values":[x1,y1,x2,y2,at[0],at[1]]})
    } else {
        json!({"kind":"line","values":at})
    };
    let source = json!({"kind":"custom","geometry":{"adjustments":[],"guides":[],"handles":[],
        "connections":[],"textRect":{"left":"l","top":"t","right":"r","bottom":"b"},
        "paths":[{"width":width,"height":height,"fill":"none","stroke":true,"extrusion":false,
            "commands":[{"kind":"move","values":local(start)},segment]}]}});
    Some((geometry, source))
}

pub(crate) fn project(node: &Element, templates: &BTreeMap<&str, &Element>) -> Option<Projection> {
    if !candidate(node) {
        return None;
    }
    let type_id = attr(node, "type").and_then(|value| value.strip_prefix('#'));
    let template = type_id.and_then(|id| templates.get(id).copied());
    let raw_type = node
        .attribute_ns(OFFICE_NS, "spt")
        .or_else(|| template.and_then(|node| node.attribute_ns(OFFICE_NS, "spt")))
        .or_else(|| type_id.and_then(|id| id.strip_prefix("_x0000_t")))
        .and_then(|value| value.parse::<u16>().ok());
    let text_path = child(node, "textpath")
        .filter(|path| enabled(attr(path, "on")))
        .and_then(|path| Some((path, presets::warp(raw_type?)?)));
    let style = style(node, template);
    let floating = style.get("position") == Some(&"absolute");
    let visible =
        style.get("visibility") != Some(&"hidden") && style.get("display") != Some(&"none");
    if node.name == "polyline" {
        let (frame, source, paint, _) = office_ink::project_vml(node)?;
        return Some(Projection {
            frame,
            source,
            paint,
            floating,
            visible,
        });
    }
    let property = |key| attr(node, key).or_else(|| template.and_then(|node| attr(node, key)));
    let fill_element =
        child(node, "fill").or_else(|| template.and_then(|node| child(node, "fill")));
    let stroke_element =
        child(node, "stroke").or_else(|| template.and_then(|node| child(node, "stroke")));
    let path_element =
        child(node, "path").or_else(|| template.and_then(|node| child(node, "path")));
    let segment = matches!(node.name.as_str(), "line" | "curve");
    let filled = !segment
        && enabled(property("filled"))
        && enabled(fill_element.and_then(|node| attr(node, "on")))
        && enabled(path_element.and_then(|node| attr(node, "fillok")));
    let stroked = enabled(property("stroked"))
        && enabled(stroke_element.and_then(|node| attr(node, "on")))
        && enabled(path_element.and_then(|node| attr(node, "strokeok")));
    let weight = stroke_element
        .and_then(|node| attr(node, "weight"))
        .or_else(|| property("strokeweight"))
        .and_then(length)
        .unwrap_or(96.0 / 72.0)
        .clamp(0.01, 1000.0);
    let (frame, source) = if segment {
        simple_segment(node, &style, weight)?
    } else {
        let width = number(&style, "width")?;
        let height = number(&style, "height")?;
        let left = number(&style, "margin-left")
            .or_else(|| number(&style, "left"))
            .unwrap_or_default();
        let top = number(&style, "margin-top")
            .or_else(|| number(&style, "top"))
            .unwrap_or_default();
        let frame = frame(&style, left, top, width, height)?;
        let source = match node.name.as_str() {
            _ if text_path.is_some() => json!({"kind":"preset","preset":"rect"}),
            "rect" => json!({"kind":"preset","preset":"rect"}),
            "roundrect" => json!({"kind":"preset","preset":"roundRect",
                "adjustments":{"adj":property("arcsize").and_then(fraction).unwrap_or(0.2) * 50_000.0}}),
            "oval" => json!({"kind":"preset","preset":"ellipse"}),
            _ => {
                let origin = property("coordorigin")
                    .map(geometry::pair)
                    .unwrap_or(Some([0.0; 2]))?;
                let size = property("coordsize")
                    .map(geometry::pair)
                    .unwrap_or(Some([21600.0; 2]))?;
                if size.iter().any(|extent| *extent < 0.000001) {
                    return None;
                }
                match geometry::project(node, template, origin, size, filled, stroked) {
                    Some(source) => source,
                    None if property("path").is_none()
                        && path_element.and_then(|path| attr(path, "v")).is_none() =>
                    {
                        json!({"kind":"preset","preset":presets::shape(raw_type?)?})
                    }
                    None => return None,
                }
            }
        };
        (frame, source)
    };
    let mut paint = json!({"version":1,"fill":if filled {fill(fill_element,property("fillcolor"))} else {json!({"kind":"none"})},
        "stroke":stroke(stroke_element,property("strokecolor"),weight,stroked)});
    if let Some(shadow) = child(node, "shadow")
        .or_else(|| template.and_then(|node| child(node, "shadow")))
        .and_then(|node| shadow(node, &frame))
    {
        paint["effects"] = json!({"shadow":shadow});
    }
    if let Some(textbox) = child(node, "textbox") {
        paint["text"] = text::project(textbox)?;
        paint["isTextBox"] = json!(node.name == "rect" || raw_type == Some(202));
    } else if let Some((path, preset)) = text_path {
        let mut warp = text::project_warp(path, preset, frame.height)?;
        warp["fill"] = if filled {
            fill(fill_element, property("fillcolor").or(Some("#ffffff")))
        } else {
            json!({"kind":"none"})
        };
        if stroked {
            warp["stroke"] = paint["stroke"].clone();
        }
        paint["text"] = warp;
        paint["isTextBox"] = json!(true);
        paint["fill"] = json!({"kind":"none"});
        paint["stroke"]["fill"] = json!({"kind":"none"});
    } else if child(node, "textpath").is_some_and(|path| enabled(attr(path, "on"))) {
        return None;
    }
    Some(Projection {
        frame,
        source,
        paint,
        floating,
        visible,
    })
}

pub(crate) fn document_placement(
    node: &Element,
    frame: &mut Affine,
    sequence: usize,
    floating: bool,
) -> Value {
    let mut placement = json!({"anchor":{"paragraphId":"native-vml","runId":format!("native-vml-{sequence}")},"wrappingStyle":"inline"});
    if !floating {
        return placement;
    }
    let style = style(node, None);
    let wrap = node.children.iter().find(|node| node.is(WORD_NS, "wrap"));
    let relative = |key: &str, vertical: bool| match style.get(key).copied().unwrap_or("") {
        "page" => 0,
        "margin" => 3,
        "char" | "line" => 2,
        "left-margin-area" if !vertical => 6,
        "right-margin-area" if !vertical => 7,
        "top-margin-area" if vertical => 4,
        "bottom-margin-area" if vertical => 5,
        "inner-margin-area" => {
            if vertical {
                6
            } else {
                4
            }
        }
        "outer-margin-area" => {
            if vertical {
                7
            } else {
                5
            }
        }
        _ => 1,
    };
    let wrap_name = match wrap.and_then(|node| attr(node, "type")) {
        Some("square" | "tight" | "through") => "wrapSquare",
        Some("topAndBottom") => "wrapTopAndBottom",
        _ if number(&style, "z-index").is_some_and(|z| z < 0.0) => "behindText",
        _ => "inFrontOfText",
    };
    let matrix = &mut frame.matrix;
    let left = matrix.e + (matrix.a * frame.width + matrix.c * frame.height - frame.width) / 2.0;
    let top = matrix.f + (matrix.b * frame.width + matrix.d * frame.height - frame.height) / 2.0;
    placement["wrappingStyle"] = json!(wrap_name);
    placement["positionH"] =
        json!({"relativeFrom":relative("mso-position-horizontal-relative",false),"posOffset":left});
    placement["positionV"] =
        json!({"relativeFrom":relative("mso-position-vertical-relative",true),"posOffset":top});
    if wrap_name == "wrapSquare" {
        placement["wrapSide"] = json!(match wrap.and_then(|node| attr(node, "side")) {
            Some("left") => "left",
            Some("right") => "right",
            Some("largest") => "largest",
            _ => "both",
        });
    }
    matrix.e -= left;
    matrix.f -= top;
    placement
}

pub(crate) struct Group {
    pub(crate) leaves: Vec<GroupMember>,
    pub(crate) groups: Vec<Value>,
    pub(crate) root: Value,
}

pub(crate) enum GroupMember {
    Shape(Shape),
    Image(Value),
}

pub(crate) fn group_frame(node: &Element) -> Option<(Affine, bool)> {
    let style = style(node, None);
    let left = number(&style, "margin-left")
        .or_else(|| number(&style, "left"))
        .unwrap_or_default();
    let top = number(&style, "margin-top")
        .or_else(|| number(&style, "top"))
        .unwrap_or_default();
    Some((
        frame(
            &style,
            left,
            top,
            number(&style, "width")?,
            number(&style, "height")?,
        )?,
        style.get("position") == Some(&"absolute"),
    ))
}

struct GroupProjector<'a> {
    templates: &'a BTreeMap<&'a str, &'a Element>,
    prefix: &'a str,
    resources: &'a [shape::Resource],
    leaves: Vec<GroupMember>,
    groups: Vec<Value>,
    visited: usize,
    remaining_image_bytes: usize,
}

impl GroupProjector<'_> {
    fn visit(&mut self, node: &Element, frame: Affine, depth: usize) -> Option<Value> {
        if depth >= 32 {
            return None;
        }
        let style = style(node, None);
        let visible =
            style.get("visibility") != Some(&"hidden") && style.get("display") != Some(&"none");
        let id = format!("{}-group-{}", self.prefix, self.visited);
        let [x, y] = attr(node, "coordorigin")
            .map(geometry::pair)
            .unwrap_or(Some([0.0; 2]))?;
        let [width, height] = attr(node, "coordsize")
            .map(geometry::pair)
            .unwrap_or(Some([1000.0; 2]))?;
        if width <= 0.0 || height <= 0.0 {
            return None;
        }
        let (sx, sy) = (frame.width / width, frame.height / height);
        let parent = shape::native_groups::multiply(
            &frame.matrix,
            &Matrix {
                a: sx,
                b: 0.0,
                c: 0.0,
                d: sy,
                e: -sx * x,
                f: -sy * y,
            },
        );
        let mut members = Vec::new();
        for child in &node.children {
            if child.is(NS, "shapetype")
                || child.is(OFFICE_NS, "lock")
                || child.is(WORD_NS, "wrap")
                || child.is(EXCEL_NS, "ClientData")
            {
                continue;
            }
            self.visited += 1;
            if self.visited > shape::MAX_SHAPES {
                return None;
            }
            if is_group(child) {
                let (mut child_frame, _) = group_frame(child)?;
                child_frame.matrix = shape::native_groups::multiply(&parent, &child_frame.matrix);
                child_frame.validate().ok()?;
                members.push(self.visit(child, child_frame, depth + 1)?);
                continue;
            }
            if media::image_relationship(child).is_some() {
                let (mut geometry, _) = group_frame(child)?;
                geometry.matrix = shape::native_groups::multiply(&parent, &geometry.matrix);
                geometry.validate().ok()?;
                let id = format!("{}-image-{}", self.prefix, self.visited);
                let image = media::project_picture(
                    child,
                    &geometry,
                    &id,
                    self.resources,
                    self.remaining_image_bytes,
                )?;
                self.remaining_image_bytes -= image["resource"]["source"].as_str()?.len();
                members.push(json!({"kind":"image","id":id}));
                self.leaves.push(GroupMember::Image(image));
                continue;
            }
            let shape = project(child, self.templates)?;
            let mut geometry = shape.frame;
            geometry.matrix = shape::native_groups::multiply(&parent, &geometry.matrix);
            geometry.validate().ok()?;
            let id = format!("{}-shape-{}", self.prefix, self.visited);
            members.push(json!({"kind":"shape","id":id}));
            self.leaves.push(GroupMember::Shape(Shape {
                id,
                geometry,
                source: shape.source,
                sheet_id: None,
                name: attr(child, "id").map(str::to_owned),
                description: None,
                visible: Some(shape.visible),
                selectable: Some(true),
                placement: None,
                shape_data: Some(shape.paint),
                metadata: None,
                office_shape_geometry: None,
                office_shape_transform: None,
                office_shape_unmapped: Vec::new(),
                office_smart_art_shapes: Vec::new(),
            }));
        }
        if members.is_empty() {
            return None;
        }
        self.groups.push(
            json!({"id":id,"name":attr(node,"id").unwrap_or(&id),"visible":visible,
            "selectable":true,"frame":frame,"members":members}),
        );
        Some(json!({"kind":"group","id":id}))
    }
}

pub(crate) fn project_group(
    node: &Element,
    templates: &BTreeMap<&str, &Element>,
    prefix: &str,
    frame: Affine,
    original_xml: String,
    resources: &[shape::Resource],
    max_image_bytes: usize,
) -> Option<Group> {
    let mut project = GroupProjector {
        templates,
        prefix,
        resources,
        leaves: Vec::new(),
        groups: Vec::new(),
        visited: 0,
        remaining_image_bytes: max_image_bytes,
    };
    let root = project.visit(node, frame, 0)?;
    let group = project.groups.last_mut()?;
    group["metadata"] = json!({"officeVmlGroupSource":{"version":1,"xml":original_xml}});
    Some(Group {
        leaves: project.leaves,
        groups: project.groups,
        root,
    })
}

pub(crate) fn sheet_anchor(node: &Element) -> Option<(Value, Value)> {
    // VML stores offsets in CSS pixels, unlike the fractional BIFF anchor.
    let anchor = node
        .descendants("Anchor")
        .into_iter()
        .find(|node| node.is(EXCEL_NS, "Anchor"))?;
    let mut positions = anchor.text.split(',');
    let mut marker = || {
        let mut value = || {
            positions
                .next()?
                .trim()
                .parse::<f64>()
                .ok()
                .filter(|v| v.is_finite())
        };
        let column = value()?;
        let column_offset = value()?;
        let row = value()?;
        let row_offset = value()?;
        if !(0.0..=16383.0).contains(&column)
            || column.fract() != 0.0
            || !(0.0..=1048575.0).contains(&row)
            || row.fract() != 0.0
        {
            return None;
        }
        Some(
            json!({"column":column as u32,"columnOffset":column_offset,"row":row as u32,"rowOffset":row_offset}),
        )
    };
    let (from, to) = (marker()?, marker()?);
    positions.next().is_none().then_some((from, to))
}

pub(crate) fn sheet_placement(node: &Element, frame: &Affine, left: f64, top: f64) -> Value {
    if let Some((from, to)) = sheet_anchor(node)
        && let Some(data) = node
            .children
            .iter()
            .find(|node| node.is(EXCEL_NS, "ClientData"))
    {
        let flag = |name| {
            data.children
                .iter()
                .any(|node| node.is(EXCEL_NS, name) && enabled(Some(node.text.trim())))
        };
        if flag("SizeWithCells") {
            return json!({"kind":"both","from":from,"to":to});
        }
        if flag("MoveWithCells") {
            return json!({"kind":"position","from":from,"width":frame.width,"height":frame.height});
        }
    }
    json!({"kind":"none","left":left,"top":top,"width":frame.width,"height":frame.height})
}
