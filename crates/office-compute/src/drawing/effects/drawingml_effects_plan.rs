//! Validate and compile the shared DrawingML graph without browser dependencies.

use std::collections::{BTreeMap, BTreeSet};
use std::sync::OnceLock;

use serde::{Deserialize, Serialize};
use serde_json::Value;

use crate::ComputeError;

pub(crate) const MAX_NODES: usize = 256;
const SPECIAL: [&str; 5] = ["owner", "fill", "line", "fillLine", "children"];

#[derive(Debug, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct EffectColor {
    pub color: String,
    pub opacity: f32,
}

#[derive(Debug, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct EffectNode {
    pub kind: String,
    pub attributes: BTreeMap<String, Value>,
    #[serde(default)]
    pub colors: Vec<EffectColor>,
    pub fill: Option<Value>,
    #[serde(default)]
    pub children: Vec<EffectNode>,
}

#[derive(Debug, Clone)]
pub(crate) struct Operation {
    pub kind: String,
    pub attributes: BTreeMap<String, Value>,
    pub colors: Vec<[f32; 4]>,
    pub inputs: Vec<usize>,
    pub layer: Option<usize>,
}

impl Operation {
    pub fn number(&self, key: &str) -> f64 {
        self.attributes
            .get(key)
            .and_then(Value::as_f64)
            .or_else(|| schema()["operations"][&self.kind]["fields"][key]["default"].as_f64())
            .unwrap_or(0.0)
    }

    pub fn text<'a>(&'a self, key: &str) -> &'a str {
        self.attributes
            .get(key)
            .and_then(Value::as_str)
            .or_else(|| schema()["operations"][&self.kind]["fields"][key]["default"].as_str())
            .unwrap_or("")
    }
}

pub(crate) struct Plan {
    pub nodes: Vec<Operation>,
    pub order: Vec<usize>,
    pub uses: Vec<usize>,
    pub output: usize,
    pub peak_surfaces: usize,
}

fn schema() -> &'static Value {
    static SCHEMA: OnceLock<Value> = OnceLock::new();
    SCHEMA.get_or_init(|| {
        serde_json::from_str(include_str!("../../../../../schemas/drawingml-effects-v1.json"))
            .expect("checked-in DrawingML effect schema must be valid JSON")
    })
}

fn invalid(message: &str) -> ComputeError {
    ComputeError::invalid(format!("DrawingML effects: {message}"))
}

/// Runtime colors are canonical Canvas hex or rgba values. Author CSS colors
/// are resolved once by the host before crossing this computation boundary.
pub(crate) fn color(text: &str, opacity: f32) -> Result<[f32; 4], ComputeError> {
    let mut rgba = [0.0, 0.0, 0.0, 1.0];
    if let Some(hex) = text.strip_prefix('#') {
        let expanded;
        let hex = if hex.len() == 3 || hex.len() == 4 {
            expanded = hex.chars().flat_map(|ch| [ch, ch]).collect::<String>();
            expanded.as_str()
        } else {
            hex
        };
        if ![6, 8].contains(&hex.len()) || !hex.bytes().all(|byte| byte.is_ascii_hexdigit()) {
            return Err(invalid("noncanonical color"));
        }
        for (index, component) in rgba.iter_mut().enumerate().take(hex.len() / 2) {
            *component = u8::from_str_radix(&hex[index * 2..index * 2 + 2], 16)
                .map_err(|_| invalid("invalid hexadecimal color"))? as f32
                / 255.0;
        }
    } else if text.starts_with("rgb(") || text.starts_with("rgba(") {
        let start = text.find('(').ok_or_else(|| invalid("color syntax"))? + 1;
        let body = text
            .get(start..text.len().saturating_sub(1))
            .filter(|_| text.ends_with(')'))
            .ok_or_else(|| invalid("color syntax"))?;
        let parts = body
            .split(|ch: char| ch == ',' || ch == '/' || ch.is_ascii_whitespace())
            .filter(|part| !part.is_empty())
            .collect::<Vec<_>>();
        if ![3, 4].contains(&parts.len()) {
            return Err(invalid("color component count"));
        }
        for (index, part) in parts.iter().enumerate() {
            let percentage = part.ends_with('%');
            let value = part
                .trim_end_matches('%')
                .parse::<f32>()
                .map_err(|_| invalid("color component"))?;
            rgba[index] = value
                / if percentage {
                    100.0
                } else if index < 3 {
                    255.0
                } else {
                    1.0
                };
        }
    } else if text != "transparent" {
        return Err(invalid("color was not resolved by the host"));
    } else {
        rgba[3] = 0.0;
    }
    if !opacity.is_finite()
        || !(0.0..=1.0).contains(&opacity)
        || rgba
            .iter()
            .any(|value| !value.is_finite() || !(0.0..=1.0).contains(value))
    {
        return Err(invalid("color component bounds"));
    }
    rgba[3] *= opacity;
    Ok(rgba)
}

fn validate(node: &EffectNode, depth: usize, count: &mut usize) -> Result<(), ComputeError> {
    *count += 1;
    if depth > 24 || *count > MAX_NODES {
        return Err(invalid("graph node/depth budget"));
    }
    let spec = schema()["operations"]
        .get(&node.kind)
        .ok_or_else(|| invalid("unknown operation"))?;
    let fields = spec["fields"]
        .as_object()
        .ok_or_else(|| invalid("operation schema"))?;
    if node.attributes.keys().any(|key| !fields.contains_key(key)) {
        return Err(invalid("unknown attribute"));
    }
    for (key, rule) in fields {
        let Some(value) = node.attributes.get(key) else {
            if rule["required"] == true {
                return Err(invalid("missing required attribute"));
            }
            continue;
        };
        let valid = match rule["kind"].as_str() {
            Some("number") => value.as_f64().is_some_and(|value| {
                value.is_finite()
                    && value >= rule["min"].as_f64().unwrap_or(f64::NEG_INFINITY)
                    && value <= rule["max"].as_f64().unwrap_or(f64::INFINITY)
            }),
            Some("boolean") => value.is_boolean(),
            Some("enum") => rule["values"]
                .as_array()
                .is_some_and(|values| values.contains(value)),
            Some("name") => value.as_str().is_some_and(|name| {
                !name.trim().is_empty()
                    && name.encode_utf16().count() <= 1024
                    && !name.chars().any(char::is_control)
            }),
            _ => false,
        };
        if !valid {
            return Err(invalid("attribute type or bounds"));
        }
    }
    let bounds = spec["colors"].as_array();
    let minimum = bounds.and_then(|values| values[0].as_u64()).unwrap_or(0) as usize;
    let maximum = bounds.and_then(|values| values[1].as_u64()).unwrap_or(0) as usize;
    if node.colors.len() < minimum || node.colors.len() > maximum {
        return Err(invalid("color count"));
    }
    for item in &node.colors {
        color(&item.color, item.opacity)?;
    }
    if (spec["fill"] == true) != node.fill.is_some() {
        return Err(invalid("fill carrier"));
    }
    match spec["children"].as_str() {
        Some("one") if node.children.len() != 1 || node.children[0].kind != "cont" => {
            return Err(invalid("container child"));
        }
        None if !node.children.is_empty() => return Err(invalid("unexpected children")),
        _ => {}
    }
    for child in &node.children {
        validate(child, depth + 1, count)?;
    }
    Ok(())
}

pub(crate) fn compile(
    graph: EffectNode,
    layers: &BTreeMap<String, usize>,
    fills: &BTreeMap<String, usize>,
    layer_count: usize,
) -> Result<Plan, ComputeError> {
    validate(&graph, 0, &mut 0)?;
    if graph.kind != "cont"
        || layers.get("owner") != Some(&0)
        || layers.keys().any(|key| !SPECIAL.contains(&key.as_str()))
        || layers
            .values()
            .chain(fills.values())
            .any(|index| *index >= layer_count)
    {
        return Err(invalid("graph root or source layers"));
    }
    let source = Operation {
        kind: "source".into(),
        attributes: BTreeMap::new(),
        colors: Vec::new(),
        inputs: Vec::new(),
        layer: Some(0),
    };
    let mut nodes = vec![source];
    let mut names = BTreeMap::new();
    let mut references = Vec::new();
    fn add(
        node: EffectNode,
        input: usize,
        path: String,
        nodes: &mut Vec<Operation>,
        names: &mut BTreeMap<String, usize>,
        references: &mut Vec<(usize, String)>,
        fills: &BTreeMap<String, usize>,
    ) -> Result<usize, ComputeError> {
        let id = nodes.len();
        let colors = node
            .colors
            .iter()
            .map(|item| color(&item.color, item.opacity))
            .collect::<Result<Vec<_>, _>>()?;
        let fill = node.fill.is_some();
        let layer = if fill {
            Some(
                *fills
                    .get(&path)
                    .ok_or_else(|| invalid("unprepared effect fill"))?,
            )
        } else {
            None
        };
        nodes.push(Operation {
            kind: node.kind.clone(),
            attributes: node.attributes,
            colors,
            inputs: Vec::new(),
            layer,
        });
        if node.kind == "cont" {
            if let Some(name) = nodes[id].attributes.get("name").and_then(Value::as_str) {
                if SPECIAL.contains(&name) || names.insert(name.to_owned(), id).is_some() {
                    return Err(invalid("duplicate/reserved name"));
                }
            }
            let tree = nodes[id].text("type") == "tree";
            let mut previous = input;
            let mut children = Vec::new();
            for (index, child) in node.children.into_iter().enumerate() {
                previous = add(
                    child,
                    if tree { previous } else { input },
                    format!("{path}/{index}"),
                    nodes,
                    names,
                    references,
                    fills,
                )?;
                children.push(previous);
            }
            nodes[id].inputs = if children.is_empty() {
                vec![input]
            } else if tree {
                vec![previous]
            } else {
                children
            };
        } else if node.kind == "effect" {
            let name = nodes[id].text("ref").to_owned();
            references.push((id, name));
        } else {
            let mut inputs = vec![input];
            for (index, child) in node.children.into_iter().enumerate() {
                inputs.push(add(
                    child,
                    input,
                    format!("{path}/{index}"),
                    nodes,
                    names,
                    references,
                    fills,
                )?);
            }
            nodes[id].inputs = inputs;
        }
        Ok(id)
    }
    let output = add(
        graph,
        0,
        "0".into(),
        &mut nodes,
        &mut names,
        &mut references,
        fills,
    )?;
    for (id, name) in references {
        if SPECIAL.contains(&name.as_str()) {
            let source = nodes.len();
            nodes.push(Operation {
                kind: "source".into(),
                attributes: BTreeMap::new(),
                colors: Vec::new(),
                inputs: Vec::new(),
                layer: layers.get(&name).copied(),
            });
            nodes[id].inputs = vec![source];
        } else {
            nodes[id].inputs = vec![
                *names
                    .get(&name)
                    .ok_or_else(|| invalid("missing named source"))?,
            ];
        }
    }
    fn visit(
        id: usize,
        nodes: &[Operation],
        pending: &mut BTreeSet<usize>,
        done: &mut BTreeSet<usize>,
        order: &mut Vec<usize>,
    ) -> Result<(), ComputeError> {
        if pending.contains(&id) {
            return Err(invalid("dependency cycle"));
        }
        if !done.insert(id) {
            return Ok(());
        }
        pending.insert(id);
        for input in &nodes[id].inputs {
            visit(*input, nodes, pending, done, order)?;
        }
        pending.remove(&id);
        order.push(id);
        Ok(())
    }
    let mut order = Vec::new();
    let mut done = BTreeSet::new();
    visit(output, &nodes, &mut BTreeSet::new(), &mut done, &mut order)?;
    for id in 0..nodes.len() {
        visit(id, &nodes, &mut BTreeSet::new(), &mut done, &mut Vec::new())?;
    }
    let mut uses = vec![0; nodes.len()];
    for id in &order {
        for input in &nodes[*id].inputs {
            uses[*input] += 1;
        }
    }
    uses[output] += 1;
    let mut remaining = uses.clone();
    let mut live = 0usize;
    let mut peak_surfaces = 0usize;
    for id in &order {
        if nodes[*id].kind != "source" {
            live += 1;
            peak_surfaces = peak_surfaces.max(live + 1);
        }
        for input in &nodes[*id].inputs {
            remaining[*input] -= 1;
            if remaining[*input] == 0 && nodes[*input].kind != "source" {
                live -= 1;
            }
        }
    }
    Ok(Plan {
        nodes,
        order,
        uses,
        output,
        peak_surfaces: peak_surfaces.max(2),
    })
}
