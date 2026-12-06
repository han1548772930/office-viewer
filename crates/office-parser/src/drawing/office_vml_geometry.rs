//! Resolve VML geometry for the shared DrawingML-compatible shape model.
//!
//! Command, guide and arc behavior follows ONLYOFFICE core's VmlPath.cpp,
//! GraphicsPath.cpp and PPTShape/PptFormula.cpp at x2t revision
//! 17bd0351dd86be42e98382086938e18969a4e7ab. See third_party/onlyoffice-canvas/NOTICE.

use std::f64::consts::{FRAC_PI_2, TAU};

use office_io_common::conditional_format_xml::Element;
use serde_json::{Value, json};

pub(crate) const NS: &str = "urn:schemas-microsoft-com:vml";
const MAX_COORDINATE: f64 = 1e9;
const MAX_VALUES: usize = 60_000;
const MAX_PATHS: usize = 1024;
const MAX_GUIDES: usize = 1024;
const ANGLE_UNIT: f64 = 65_536.0;

type Point = [f64; 2];

pub(crate) fn attr<'a>(element: &'a Element, name: &str) -> Option<&'a str> {
    element.attribute_ns("", name)
}

pub(crate) fn child<'a>(element: &'a Element, name: &str) -> Option<&'a Element> {
    element.children.iter().find(|node| node.is(NS, name))
}

struct Guides {
    size: Point,
    adjustments: Vec<f64>,
    values: Vec<f64>,
    stroke: bool,
}

impl Guides {
    fn resolve(&self, value: &str) -> Option<f64> {
        let result = match value {
            "width" | "pixelwidth" | "emuwidth" => self.size[0],
            "height" | "pixelheight" | "emuheight" => self.size[1],
            "pixelLineWidth" => 1.0,
            "lineDrawn" => {
                if self.stroke {
                    1.0
                } else {
                    0.0
                }
            }
            _ if value.starts_with('@') => *self
                .values
                .get(value[1..].parse::<usize>().ok()?)
                .unwrap_or(&0.0),
            _ if value.starts_with('#') => *self
                .adjustments
                .get(value[1..].parse::<usize>().ok()?)
                .unwrap_or(&0.0),
            _ => value.parse::<f64>().ok()?,
        };
        bounded(result)
    }

    fn evaluate(&self, expression: &str) -> Option<f64> {
        let mut tokens = expression.split_ascii_whitespace();
        let operator = tokens.next()?;
        let mut arguments = [0.0; 3];
        for (argument, token) in arguments.iter_mut().zip(tokens.by_ref().take(3)) {
            *argument = self.resolve(token)?;
        }
        if tokens.next().is_some() {
            return None;
        }
        let [a, b, c] = arguments;
        let divisor = |value| if value == 0.0 { 1.0 } else { value };
        let angle = |value: f64| (value / ANGLE_UNIT).to_radians();
        let result = match operator {
            "val" => a,
            "sum" => a + b - c,
            "prod" => a * b / divisor(c),
            "mid" => (a + b) / 2.0,
            "abs" => a.abs(),
            "min" => a.min(b),
            "max" => a.max(b),
            "if" => {
                if a > 0.0 {
                    b
                } else {
                    c
                }
            }
            "sqrt" => a.max(0.0).sqrt(),
            "mod" => a.hypot(b).hypot(c),
            "sin" => a * angle(b).sin(),
            "cos" => a * angle(b).cos(),
            "tan" => a * angle(b).tan(),
            "atan2" => b.atan2(a).to_degrees() * ANGLE_UNIT,
            "sinatan2" => a * c.atan2(b).sin(),
            "cosatan2" => a * c.atan2(b).cos(),
            "sumangle" => a + (b - c) * ANGLE_UNIT,
            "ellipse" => c * (1.0 - (a / divisor(b)).powi(2)).max(0.0).sqrt(),
            _ => return None,
        };
        bounded(result.trunc())
    }
}

fn bounded(value: f64) -> Option<f64> {
    (value.is_finite() && value.abs() <= MAX_COORDINATE).then_some(value)
}

// A comma with no adjacent operand denotes a zero, including in compact forms
// such as `m,l,21600r21600,`. A sign or guide marker can start a new operand.
fn operands(
    value: &str,
    limit: usize,
    mut resolve: impl FnMut(&str) -> Option<f64>,
) -> Option<Vec<f64>> {
    let mut result = Vec::new();
    let mut remaining = value.trim_ascii();
    let mut after_comma = false;
    while !remaining.is_empty() {
        if result.len() >= limit {
            return None;
        }
        if let Some(after) = remaining.strip_prefix(',') {
            if after_comma || result.is_empty() {
                result.push(0.0);
            }
            after_comma = true;
            remaining = after.trim_ascii_start();
            continue;
        }
        let first = remaining.as_bytes()[0];
        let offset = usize::from(matches!(first, b'+' | b'-' | b'#' | b'@'));
        let width = remaining.as_bytes()[offset..]
            .iter()
            .take_while(|&&byte| byte.is_ascii_digit() || byte == b'.')
            .count();
        if width == 0 {
            return None;
        }
        let (token, rest) = remaining.split_at(offset + width);
        result.push(resolve(token)?);
        after_comma = false;
        remaining = rest.trim_ascii_start();
    }
    if after_comma {
        if result.len() >= limit {
            return None;
        }
        result.push(0.0);
    }
    Some(result)
}

pub(crate) fn pair(text: &str) -> Option<Point> {
    operands(text, 2, |token| bounded(token.parse().ok()?))?
        .try_into()
        .ok()
}

fn point(x: f64, y: f64) -> Point {
    [x, y]
}

struct Path {
    origin: Point,
    current: Point,
    start: Option<Point>,
    commands: Vec<Value>,
    fill: bool,
    stroke: bool,
}

impl Path {
    fn new(origin: Point, fill: bool, stroke: bool) -> Self {
        Self {
            origin,
            current: [0.0; 2],
            start: None,
            commands: Vec::new(),
            fill,
            stroke,
        }
    }

    fn relative(&self, values: &[f64], relative: bool) -> Point {
        let [left, top] = if relative { self.current } else { [0.0; 2] };
        point(values[0] + left, values[1] + top)
    }

    fn local(&self, [x, y]: Point) -> Option<Point> {
        Some(point(
            bounded(x - self.origin[0])?,
            bounded(y - self.origin[1])?,
        ))
    }

    fn move_to(&mut self, at: Point) -> Option<()> {
        self.commands
            .push(json!({"kind":"move","values":self.local(at)?}));
        self.current = at;
        self.start = Some(at);
        Some(())
    }

    fn ensure_start(&mut self) -> Option<()> {
        if self.start.is_none() {
            self.move_to(self.current)?;
        }
        Some(())
    }

    fn line_to(&mut self, at: Point) -> Option<()> {
        self.ensure_start()?;
        self.commands
            .push(json!({"kind":"line","values":self.local(at)?}));
        self.current = at;
        Some(())
    }

    fn arc(
        &mut self,
        center: Point,
        radii: Point,
        start: f64,
        sweep: f64,
        connect: bool,
    ) -> Option<()> {
        let [rx, ry] = radii;
        let position = |angle: f64| {
            let t = (rx * angle.sin()).atan2(ry * angle.cos());
            point(center[0] + rx * t.cos(), center[1] + ry * t.sin())
        };
        let at = position(start);
        if connect && self.start.is_some() {
            if (at[0] - self.current[0]).hypot(at[1] - self.current[1]) > 1e-8 {
                self.line_to(at)?;
            }
        } else {
            self.move_to(at)?;
        }
        if rx > 0.0 && ry > 0.0 && sweep != 0.0 {
            self.commands
                .push(json!({"kind":"arc","values":[bounded(rx)?, bounded(ry)?,
                start.to_degrees() * 60_000.0, sweep.to_degrees() * 60_000.0]}));
            self.current = position(start + sweep);
        }
        Some(())
    }

    fn quadrant(&mut self, at: Point, horizontal: bool) -> Option<()> {
        let [x, y] = self.current;
        let [dx, dy] = [at[0] - x, at[1] - y];
        if dx == 0.0 || dy == 0.0 {
            return self.line_to(at);
        }
        let (center, start, direction) = if horizontal {
            (
                point(x, at[1]),
                -dy.signum() * FRAC_PI_2,
                dx.signum() * dy.signum(),
            )
        } else {
            (
                point(at[0], y),
                if dx < 0.0 { 0.0 } else { std::f64::consts::PI },
                -dx.signum() * dy.signum(),
            )
        };
        self.ensure_start()?;
        self.arc(
            center,
            point(dx.abs(), dy.abs()),
            start,
            direction * FRAC_PI_2,
            true,
        )?;
        self.current = at;
        Some(())
    }

    fn apply(&mut self, opcode: &str, values: &[f64]) -> Option<()> {
        let stride = match opcode {
            "m" | "t" | "l" | "r" | "qx" | "qy" => 2,
            "qb" => 4,
            "c" | "v" | "ae" | "al" => 6,
            "at" | "ar" | "wa" | "wr" => 8,
            "x" | "nf" | "ns" => 0,
            _ => return None,
        };
        if stride == 0 {
            if !values.is_empty() {
                return None;
            }
            match opcode {
                "nf" => self.fill = false,
                "ns" => self.stroke = false,
                _ => {
                    if let Some(start) = self.start {
                        self.commands.push(json!({"kind":"close","values":[]}));
                        self.current = start;
                    }
                }
            }
            return Some(());
        }
        if values.is_empty() || values.len() % stride != 0 {
            return None;
        }
        let base = self.current;
        for (index, row) in values.chunks_exact(stride).enumerate() {
            let pair = |offset| point(row[offset], row[offset + 1]);
            match opcode {
                "m" | "t" if index == 0 => self.move_to(self.relative(row, opcode == "t"))?,
                "l" | "r" => {
                    let at = if opcode == "r" {
                        point(row[0] + base[0], row[1] + base[1])
                    } else {
                        pair(0)
                    };
                    self.line_to(at)?;
                }
                "c" | "v" | "qb" => {
                    self.ensure_start()?;
                    let mut points = Vec::with_capacity(stride);
                    for pair in row.chunks_exact(2) {
                        self.current = if opcode == "v" {
                            point(pair[0] + base[0], pair[1] + base[1])
                        } else {
                            point(pair[0], pair[1])
                        };
                        points.extend(self.local(self.current)?);
                    }
                    let kind = if opcode == "qb" { "quadratic" } else { "cubic" };
                    self.commands.push(json!({"kind":kind,"values":points}));
                }
                "qx" | "qy" => self.quadrant(pair(0), (opcode == "qx") == (index % 2 == 0))?,
                "ae" | "al" => self.arc(
                    pair(0),
                    point(row[2].abs(), row[3].abs()),
                    (-row[4] / ANGLE_UNIT).to_radians().rem_euclid(TAU),
                    (-row[5] / ANGLE_UNIT).to_radians().clamp(-TAU, TAU),
                    opcode == "ae",
                )?,
                "at" | "ar" | "wa" | "wr" => {
                    let center = point((row[0] + row[2]) / 2.0, (row[1] + row[3]) / 2.0);
                    let radii = point((row[2] - row[0]).abs() / 2.0, (row[3] - row[1]).abs() / 2.0);
                    let start = (row[5] - center[1]).atan2(row[4] - center[0]);
                    let end = (row[7] - center[1]).atan2(row[6] - center[0]);
                    let delta = (start - end).rem_euclid(TAU);
                    let sweep = if matches!(opcode, "wa" | "wr") {
                        TAU - delta
                    } else {
                        -delta
                    };
                    self.arc(center, radii, start, sweep, matches!(opcode, "at" | "wa"))?;
                }
                _ => return None,
            }
        }
        Some(())
    }

    fn into_value(self, [width, height]: Point) -> Value {
        json!({"width":width,"height":height,"fill":if self.fill {"norm"} else {"none"},
            "stroke":self.stroke,"extrusion":false,"commands":self.commands})
    }
}

pub(crate) fn project(
    element: &Element,
    template: Option<&Element>,
    origin: Point,
    size: Point,
    fill: bool,
    stroke: bool,
) -> Option<Value> {
    let inherited = |key| attr(element, key).or_else(|| template.and_then(|node| attr(node, key)));
    let mut remaining = attr(element, "path")
        .or_else(|| child(element, "path").and_then(|path| attr(path, "v")))
        .or_else(|| {
            template.and_then(|node| {
                attr(node, "path").or_else(|| child(node, "path").and_then(|path| attr(path, "v")))
            })
        })?;
    if remaining.len() > 512 * 1024 || !remaining.is_ascii() {
        return None;
    }

    let defaults = template.and_then(|node| attr(node, "adj")).unwrap_or("");
    let parse_adjustments =
        |text: &str| operands(text, MAX_GUIDES, |token| bounded(token.parse().ok()?));
    let mut adjustments = parse_adjustments(defaults)?;
    if let Some(value) = attr(element, "adj") {
        for (index, value) in value.split(',').enumerate() {
            if index >= MAX_GUIDES {
                return None;
            }
            if value.trim().is_empty() {
                continue;
            }
            if index >= adjustments.len() {
                adjustments.resize(index + 1, 0.0);
            }
            adjustments[index] = bounded(value.trim().parse().ok()?)?;
        }
    }
    let mut guides = Guides {
        size,
        adjustments,
        values: Vec::new(),
        stroke,
    };
    if let Some(formulas) =
        child(element, "formulas").or_else(|| template.and_then(|node| child(node, "formulas")))
    {
        if formulas.children.len() > MAX_GUIDES {
            return None;
        }
        for formula in formulas.children.iter().filter(|node| node.is(NS, "f")) {
            let result = guides.evaluate(attr(formula, "eqn")?)?;
            guides.values.push(result);
        }
    }
    let mut paths = Vec::new();
    let mut path = Path::new(origin, fill, stroke);
    let mut values_left = MAX_VALUES;
    let mut commands_left = MAX_VALUES;
    const OPCODES: &[&str] = &[
        "nf", "ns", "qx", "qy", "qb", "at", "ar", "wa", "wr", "ae", "al", "m", "l", "c", "t", "r",
        "v", "x", "e",
    ];
    while !remaining.trim_ascii_start().is_empty() {
        remaining = remaining.trim_ascii_start();
        let opcode = OPCODES
            .iter()
            .copied()
            .find(|opcode| remaining.starts_with(opcode))?;
        remaining = &remaining[opcode.len()..];
        let end = remaining
            .find(|c: char| c.is_ascii_alphabetic())
            .unwrap_or(remaining.len());
        let arguments = &remaining[..end];
        remaining = &remaining[end..];
        if opcode == "e" {
            if !arguments.trim_ascii().is_empty() {
                return None;
            }
            if !path.commands.is_empty() {
                if paths.len() == MAX_PATHS {
                    return None;
                }
                paths.push(path.into_value(size));
            }
            path = Path::new(origin, fill, stroke);
        } else {
            let values = operands(arguments, values_left, |token| guides.resolve(token))?;
            values_left -= values.len();
            let before = path.commands.len();
            path.apply(opcode, &values)?;
            commands_left = commands_left.checked_sub(path.commands.len() - before)?;
        }
    }
    if !path.commands.is_empty() {
        if paths.len() == MAX_PATHS {
            return None;
        }
        paths.push(path.into_value(size));
    }
    if paths.is_empty() {
        return None;
    }
    let mut text_rect = json!({"left":"l","top":"t","right":"r","bottom":"b"});
    if let Some(textbox) = child(element, "path")
        .and_then(|path| attr(path, "textboxrect"))
        .or_else(|| {
            template
                .and_then(|node| child(node, "path"))
                .and_then(|path| attr(path, "textboxrect"))
        })
        .or_else(|| inherited("textboxrect"))
        && let Some(values) = operands(textbox.split(';').next()?, 4, |token| guides.resolve(token))
        && let [left, top, right, bottom] = values.as_slice()
    {
        // Explicit text rectangles are stored as ratios and evaluated against the frame.
        let coords = [
            left - origin[0],
            top - origin[1],
            right - origin[0],
            bottom - origin[1],
        ];
        let names = ["vmlTextL", "vmlTextT", "vmlTextR", "vmlTextB"];
        let text_guides = coords
            .into_iter()
            .zip(names)
            .enumerate()
            .map(|(i, (value, name))| {
                let axis = if i % 2 == 0 { "w" } else { "h" };
                let fraction = ((value / size[i % 2]) * 1_000_000.0).round();
                json!({"name":name,"formula":format!("*/ {axis} {fraction:.0} 1000000")})
            })
            .collect::<Vec<_>>();
        text_rect = json!({"left":names[0],"top":names[1],"right":names[2],"bottom":names[3]});
        return Some(geometry(paths, text_guides, text_rect));
    }
    Some(geometry(paths, Vec::new(), text_rect))
}

fn geometry(paths: Vec<Value>, guides: Vec<Value>, text_rect: Value) -> Value {
    json!({"kind":"custom","geometry":{"adjustments":[],"guides":guides,
        "handles":[],"connections":[],"textRect":text_rect,"paths":paths}})
}

#[cfg(test)]
mod tests {
    use office_io_common::conditional_format_xml;
    use serde_json::json;

    use super::{pair, project};

    #[test]
    fn evaluates_inherited_guides_and_compact_relative_paths() {
        let template = conditional_format_xml::parse(r#"<v:shapetype xmlns:v="urn:schemas-microsoft-com:vml" adj="25,10" path="m@0,10r10,-2,20,5v10,0,10,5,20,10nfe m10,10qb20,40,30,10xe"><v:formulas><v:f eqn="sum #0 #1 5"/></v:formulas><v:path textboxrect="@0,0,90,90"/></v:shapetype>"#)
            .expect("template XML");
        let shape = conditional_format_xml::parse(
            r#"<v:shape xmlns:v="urn:schemas-microsoft-com:vml" adj=",20"/>"#,
        )
        .expect("shape XML");
        let source = project(
            &shape,
            Some(&template),
            [10.0, 5.0],
            [100.0, 100.0],
            true,
            true,
        )
        .expect("resolve compact VML path");
        let paths = &source["geometry"]["paths"];
        assert_eq!(
            paths[0]["commands"][0]["values"],
            json!([30.0, 5.0]),
            "the shape overrides the second adjustment only"
        );
        assert_eq!(
            paths[0]["commands"][2]["values"],
            json!([50.0, 10.0]),
            "one relative command uses one starting point"
        );
        assert_eq!(
            paths[0]["fill"], "none",
            "no-fill scopes to the current path"
        );
        assert_eq!(
            paths[1]["fill"], "norm",
            "the next path inherits fill again"
        );
        assert_eq!(
            paths[1]["commands"][1]["kind"], "quadratic",
            "quadratic controls stay editable"
        );
        assert_eq!(
            source["geometry"]["textRect"]["left"], "vmlTextL",
            "guides also position shape text"
        );
        assert_eq!(
            pair("-5, 20"),
            Some([-5.0, 20.0]),
            "negative coordinate origins are valid"
        );
    }

    #[test]
    fn projects_ellipse_sweep_and_quadrants() {
        let shape = conditional_format_xml::parse(r#"<v:shape xmlns:v="urn:schemas-microsoft-com:vml" path="m,50qx50,100wr0,0,100,100,50,100,50,0ns e"/>"#).expect("VML XML");
        let source =
            project(&shape, None, [0.0; 2], [100.0, 100.0], true, true).expect("ellipse path");
        let path = &source["geometry"]["paths"][0];
        assert_eq!(
            path["commands"][1]["values"],
            json!([50.0, 50.0, -5400000.0, 5400000.0]),
            "horizontal quadrant starts tangent to x"
        );
        assert_eq!(
            path["commands"][3]["values"],
            json!([50.0, 50.0, 5400000.0, 10800000.0]),
            "clockwise arc has a positive sweep"
        );
        assert_eq!(path["stroke"], false, "stroke suppression is retained");
    }
}
