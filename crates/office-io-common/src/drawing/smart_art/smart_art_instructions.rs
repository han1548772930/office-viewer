//! Namespace preserving DiagramML programs. Ordered parameters are the author;
//! the legacy attributes map is only their last-value-by-name projection.
use crate::conditional_format_xml::{self as xml, Element};
use quick_xml::{NsReader, XmlVersion, events::Event, name::ResolveResult};
use serde::{Deserialize, Serialize};
use serde_json::Value;
use std::collections::{BTreeMap, BTreeSet};

pub const DIAGRAM_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
pub const STRICT_DIAGRAM_NS: &str = "http://purl.oclc.org/ooxml/drawingml/diagram";
pub const DRAWING_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
pub const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
pub const DIAGRAM_DRAWING_NS: &str = "http://schemas.microsoft.com/office/drawing/2008/diagram";
pub const LEGACY_DIAGRAM_DRAWING_NS: &str =
    "http://schemas.microsoft.com/office/drawing/2007/diagram";
const XML_NS: &str = "http://www.w3.org/XML/1998/namespace";
const XMLNS_NS: &str = "http://www.w3.org/2000/xmlns/";
const MAX_INSTRUCTIONS: usize = 262_144;

pub fn invalid(message: &str) -> String {
    format!("SMART_ART_NATIVE_INVALID: {message}")
}
pub fn limit(message: &str) -> String {
    format!("SMART_ART_NATIVE_LIMIT: {message}")
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Parameter {
    pub name: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub scope: Option<String>,
    pub value: String,
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Instruction {
    pub operation: String,
    pub scope: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub parameters: Option<Vec<Parameter>>,
    pub attributes: BTreeMap<String, String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub text: Option<String>,
    pub children: Vec<Instruction>,
}
pub fn scope(namespace: &str) -> String {
    match namespace {
        DIAGRAM_NS | STRICT_DIAGRAM_NS => "diagram".into(),
        DRAWING_NS | "http://purl.oclc.org/ooxml/drawingml/main" => "drawing".into(),
        REL_NS | "http://purl.oclc.org/ooxml/officeDocument/relationships" => {
            "relationships".into()
        }
        DIAGRAM_DRAWING_NS => "diagramDrawing".into(),
        other => other.into(),
    }
}
pub fn namespace(scope: &str) -> &str {
    match scope {
        "diagram" => DIAGRAM_NS,
        "drawing" => DRAWING_NS,
        "relationships" => REL_NS,
        "diagramDrawing" => DIAGRAM_DRAWING_NS,
        other => other,
    }
}
pub fn diagram(node: &Element, name: &str) -> bool {
    node.name == name && matches!(node.namespace.as_str(), DIAGRAM_NS | STRICT_DIAGRAM_NS)
}
pub fn child<'a>(node: &'a Element, name: &str) -> Option<&'a Element> {
    node.children.iter().find(|n| diagram(n, name))
}
pub fn model(value: &Value) -> Result<Instruction, String> {
    serde_json::from_value(value.clone()).map_err(|e| invalid(&e.to_string()))
}
pub fn value(instruction: &Instruction) -> Result<Value, String> {
    serde_json::to_value(instruction).map_err(|e| invalid(&e.to_string()))
}
fn local(name: &[u8]) -> Result<String, String> {
    std::str::from_utf8(name)
        .map(|s| s.rsplit(':').next().unwrap_or(s).into())
        .map_err(|e| invalid(&e.to_string()))
}
fn resolved(value: ResolveResult<'_>) -> Result<String, String> {
    match value {
        ResolveResult::Bound(ns) => Ok(ns.as_ref().to_owned()),
        ResolveResult::Unbound => Ok(String::new()),
        ResolveResult::Unknown(prefix) => {
            Err(invalid(&format!("unbound namespace prefix {prefix}")))
        }
    }
}
/// Parse with the shared bounded XML validator and retain XML attribute order
/// before the shared Element's lookup map deliberately sorts its attributes.
pub fn parse(source: &str) -> Result<Instruction, String> {
    xml::parse(source)?;
    let mut reader = NsReader::from_str(source);
    reader.config_mut().enable_all_checks(true);
    let mut stack = Vec::<Instruction>::new();
    let mut root = None;
    let mut count = 0usize;
    loop {
        let (ns, event) = reader
            .read_resolved_event()
            .map_err(|e| invalid(&e.to_string()))?;
        let empty = matches!(&event, Event::Empty(_));
        match event {
            Event::Start(tag) | Event::Empty(tag) => {
                count += 1;
                if count > MAX_INSTRUCTIONS || stack.len() >= 128 {
                    return Err(limit("instruction tree exceeds count/depth budget"));
                }
                // Namespace resolution borrows the reader. Own this small URI
                // before resolving attributes against the same namespace scope.
                let element_namespace = resolved(ns)?;
                let mut parameters = Vec::new();
                let mut attributes = BTreeMap::new();
                for attribute in tag.attributes() {
                    let attribute = attribute.map_err(|e| invalid(&e.to_string()))?;
                    if attribute.key.as_ref().as_bytes() == b"xmlns"
                        || attribute.key.as_ref().as_bytes().starts_with(b"xmlns:")
                    {
                        continue;
                    }
                    let (ns, _) = reader.resolver().resolve_attribute(attribute.key);
                    let ns = resolved(ns)?;
                    let name = local(attribute.key.as_ref().as_bytes())?;
                    let text = attribute
                        .normalized_value_with(
                            XmlVersion::Implicit1_0,
                            1,
                            quick_xml::escape::resolve_xml_entity,
                        )
                        .map_err(|e| invalid(&e.to_string()))?
                        .into_owned();
                    attributes.insert(name.clone(), text.clone());
                    parameters.push(Parameter {
                        name,
                        scope: (!ns.is_empty()).then(|| scope(&ns)),
                        value: text,
                    });
                }
                let instruction = Instruction {
                    operation: local(tag.local_name().as_ref().as_bytes())?,
                    scope: scope(&element_namespace),
                    parameters: Some(parameters),
                    attributes,
                    text: None,
                    children: Vec::new(),
                };
                if empty {
                    if let Some(parent) = stack.last_mut() {
                        parent.children.push(instruction);
                    } else if root.replace(instruction).is_some() {
                        return Err(invalid("multiple program roots"));
                    }
                } else {
                    stack.push(instruction);
                }
            }
            Event::End(_) => {
                let instruction = stack
                    .pop()
                    .ok_or_else(|| invalid("unmatched program end"))?;
                if let Some(parent) = stack.last_mut() {
                    parent.children.push(instruction);
                } else if root.replace(instruction).is_some() {
                    return Err(invalid("multiple program roots"));
                }
            }
            Event::Text(text) => {
                if let Some(parent) = stack.last_mut() {
                    parent
                        .text
                        .get_or_insert_with(String::new)
                        .push_str(&text.xml_content(XmlVersion::Implicit1_0));
                }
            }
            Event::CData(text) => {
                if let Some(parent) = stack.last_mut() {
                    parent
                        .text
                        .get_or_insert_with(String::new)
                        .push_str(&text.xml_content(XmlVersion::Implicit1_0));
                }
            }
            Event::GeneralRef(reference) => {
                let text = if let Some(character) = reference
                    .resolve_char_ref()
                    .map_err(|e| invalid(&e.to_string()))?
                {
                    character.to_string()
                } else {
                    quick_xml::escape::resolve_xml_entity(&reference.as_ref())
                        .ok_or_else(|| invalid("unsupported program entity"))?
                        .to_owned()
                };
                if let Some(parent) = stack.last_mut() {
                    parent.text.get_or_insert_with(String::new).push_str(&text);
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    root.ok_or_else(|| invalid("empty program"))
}
pub fn from_element(node: &Element) -> Instruction {
    let parameters = node
        .attrs
        .iter()
        .filter(|(name, _)| name.as_str() != "xmlns" && !name.starts_with("xmlns:"))
        .map(|(name, value)| {
            let ns = node
                .attribute_namespaces
                .get(name)
                .map(String::as_str)
                .unwrap_or("");
            Parameter {
                name: name.rsplit(':').next().unwrap_or(name).into(),
                scope: (!ns.is_empty()).then(|| scope(ns)),
                value: value.clone(),
            }
        })
        .collect::<Vec<_>>();
    let attributes = parameters
        .iter()
        .map(|p| (p.name.clone(), p.value.clone()))
        .collect();
    Instruction {
        operation: node.name.clone(),
        scope: scope(&node.namespace),
        parameters: Some(parameters),
        attributes,
        text: (!node.text.is_empty()).then(|| node.text.clone()),
        children: node.children.iter().map(from_element).collect(),
    }
}
fn name_valid(value: &str) -> bool {
    let mut chars = value.chars();
    chars.next().is_some_and(|c| c == '_' || c.is_alphabetic())
        && chars.all(|c| c.is_alphanumeric() || matches!(c, '_' | '-' | '.'))
}
fn prefix(namespace: &str, index: usize) -> String {
    match namespace {
        DIAGRAM_NS => "dgm".into(),
        DRAWING_NS => "a".into(),
        REL_NS => "r".into(),
        DIAGRAM_DRAWING_NS => "dsp".into(),
        LEGACY_DIAGRAM_DRAWING_NS => "dsp07".into(),
        XML_NS => "xml".into(),
        _ => format!("ns{index}"),
    }
}
pub fn element(instruction: &Instruction) -> Result<Element, String> {
    fn build(value: &Instruction, depth: usize, count: &mut usize) -> Result<Element, String> {
        *count += 1;
        if depth > 128 || *count > MAX_INSTRUCTIONS {
            return Err(limit("program count/depth exceeds budget"));
        }
        if !name_valid(&value.operation) {
            return Err(invalid("program operation is not an XML name"));
        }
        let ns = namespace(&value.scope);
        if ns == XMLNS_NS {
            return Err(invalid("program uses a reserved namespace"));
        }
        let mut result = if ns.is_empty() {
            Element::new("", &value.operation)
        } else {
            Element::prefixed(ns, &prefix(ns, 0), &value.operation)
        };
        let fallback;
        let parameters = if let Some(parameters) = &value.parameters {
            let projected = parameters
                .iter()
                .map(|p| (p.name.clone(), p.value.clone()))
                .collect::<BTreeMap<_, _>>();
            if projected != value.attributes {
                return Err(invalid(
                    "ordered parameters disagree with derived attributes",
                ));
            }
            parameters
        } else {
            fallback = value
                .attributes
                .iter()
                .map(|(name, value)| Parameter {
                    name: name.clone(),
                    scope: None,
                    value: value.clone(),
                })
                .collect::<Vec<_>>();
            &fallback
        };
        if parameters.len() > 10000 {
            return Err(limit("program parameter count exceeds budget"));
        }
        let mut expanded = BTreeSet::new();
        let mut aliases = BTreeMap::new();
        for parameter in parameters {
            if !name_valid(&parameter.name) || parameter.value.len() > 32768 {
                return Err(invalid("invalid program parameter name/value"));
            }
            let ns = parameter.scope.as_deref().map(namespace).unwrap_or("");
            if ns == XMLNS_NS || !expanded.insert((ns.to_owned(), parameter.name.clone())) {
                return Err(invalid("duplicate/reserved expanded program parameter"));
            }
            if ns.is_empty() {
                result.set_attr(&parameter.name, &parameter.value);
            } else {
                let next = aliases.len() + 1;
                let alias = aliases
                    .entry(ns.to_owned())
                    .or_insert_with(|| prefix(ns, next));
                result.set_attr_ns(ns, &format!("{alias}:{}", parameter.name), &parameter.value);
            }
        }
        if let Some(text) = &value.text {
            result.set_text(text);
        }
        for child in &value.children {
            result.push(build(child, depth + 1, count)?);
        }
        Ok(result)
    }
    let result = build(instruction, 1, &mut 0)?;
    result.validate_fragment()?;
    // Also validate constructed qualified names and control characters.
    xml::parse(&result.render())?;
    Ok(result)
}
pub fn write(value: &Value) -> Result<Element, String> {
    element(&model(value)?)
}

/// Apply a typed native edit while retaining the relative order and namespaces
/// of surviving parameters. Added parameters follow the original parameter list.
pub fn merge_element(original: &Instruction, current: &Element) -> Instruction {
    let mut result = from_element(current);
    let mut remaining = result.parameters.take().unwrap_or_default();
    let mut parameters = Vec::new();
    for previous in original.parameters.as_ref().into_iter().flatten() {
        let previous_ns = previous.scope.as_deref().map(namespace).unwrap_or("");
        if let Some(index) = remaining.iter().position(|parameter| {
            parameter.name == previous.name
                && parameter.scope.as_deref().map(namespace).unwrap_or("") == previous_ns
        }) {
            parameters.push(remaining.remove(index));
        }
    }
    parameters.extend(remaining);
    result.attributes = parameters
        .iter()
        .map(|p| (p.name.clone(), p.value.clone()))
        .collect();
    result.parameters = Some(parameters);
    let mut used = BTreeSet::new();
    result.children = current
        .children
        .iter()
        .map(|child| {
            let found = original
                .children
                .iter()
                .enumerate()
                .find(|(index, previous)| {
                    !used.contains(index)
                        && previous.operation == child.name
                        && namespace(&previous.scope) == namespace(&scope(&child.namespace))
                });
            if let Some((index, previous)) = found {
                used.insert(index);
                merge_element(previous, child)
            } else {
                from_element(child)
            }
        })
        .collect();
    result
}
/// XML attributes are unordered in OOXML, but instruction parameters are an
/// ordered author contract. Emit that order directly instead of Element's map.
pub fn render(instruction: &Instruction) -> Result<String, String> {
    element(instruction)?;
    fn collect(node: &Instruction, all: &mut BTreeSet<String>) {
        let ns = namespace(&node.scope);
        if !ns.is_empty() {
            all.insert(ns.into());
        }
        for parameter in node.parameters.as_ref().into_iter().flatten() {
            if let Some(scope) = &parameter.scope {
                let ns = namespace(scope);
                if !ns.is_empty() {
                    all.insert(ns.into());
                }
            }
        }
        for child in &node.children {
            collect(child, all);
        }
    }
    let mut all = BTreeSet::new();
    collect(instruction, &mut all);
    let prefixes = all
        .into_iter()
        .enumerate()
        .map(|(index, ns)| {
            let alias = prefix(&ns, index + 1);
            (ns, alias)
        })
        .collect::<BTreeMap<_, _>>();
    fn write(
        node: &Instruction,
        prefixes: &BTreeMap<String, String>,
        root: bool,
        out: &mut String,
    ) {
        let ns = namespace(&node.scope);
        let name = if ns.is_empty() {
            node.operation.clone()
        } else {
            format!("{}:{}", prefixes[ns], node.operation)
        };
        out.push('<');
        out.push_str(&name);
        if root {
            for (ns, prefix) in prefixes {
                if ns == XML_NS {
                    continue;
                }
                out.push_str(&format!(" xmlns:{prefix}=\"{}\"", xml::escape(ns)));
            }
        }
        let fallback;
        let parameters = if let Some(parameters) = &node.parameters {
            parameters
        } else {
            fallback = node
                .attributes
                .iter()
                .map(|(name, value)| Parameter {
                    name: name.clone(),
                    scope: None,
                    value: value.clone(),
                })
                .collect::<Vec<_>>();
            &fallback
        };
        for parameter in parameters {
            let ns = parameter.scope.as_deref().map(namespace).unwrap_or("");
            let name = if ns.is_empty() {
                parameter.name.clone()
            } else {
                format!("{}:{}", prefixes[ns], parameter.name)
            };
            out.push_str(&format!(" {name}=\"{}\"", xml::escape(&parameter.value)));
        }
        if node.children.is_empty() && node.text.as_ref().is_none_or(String::is_empty) {
            out.push_str("/>");
            return;
        }
        out.push('>');
        if let Some(text) = &node.text {
            out.push_str(&xml::escape(text));
        }
        for child in &node.children {
            write(child, prefixes, false, out);
        }
        out.push_str("</");
        out.push_str(&name);
        out.push('>');
    }
    let mut result = String::new();
    write(instruction, &prefixes, true, &mut result);
    if result.len() > xml::XML_FRAGMENT_BYTE_LIMIT {
        return Err(limit("rendered program exceeds 16 MiB"));
    }
    xml::parse(&result)?;
    Ok(result)
}
