//! Bounded XML canonicalization for Office package signatures.
//!
//! Behavior reference: ONLYOFFICE core/DesktopEditor/xmlsec/src/src/XmlTransform.h
//! at 17bd0351dd86be42e98382086938e18969a4e7ab. Namespace, attribute and text
//! handling follows its C14N transform contract and the W3C canonical XML rules.
//! The Office XML tree is reused; no DOM, file system or certificate state enters
//! this module. Source and adaptation notices are retained in third_party.

use std::collections::{BTreeMap, BTreeSet};
use std::ptr;

use quick_xml::events::Event;
use quick_xml::reader::Reader;

use crate::conditional_format_xml;
use crate::conditional_format_xml::{Content, Element};
use crate::opc_signature::uri;

pub const C14N: &str = "http://www.w3.org/TR/2001/REC-xml-c14n-20010315";
pub const C14N_COMMENTS: &str = "http://www.w3.org/TR/2001/REC-xml-c14n-20010315#WithComments";
pub const C14N_11: &str = "http://www.w3.org/2006/12/xml-c14n11";
pub const C14N_11_COMMENTS: &str = "http://www.w3.org/2006/12/xml-c14n11#WithComments";
pub const EXCLUSIVE_C14N: &str = "http://www.w3.org/2001/10/xml-exc-c14n#";
pub const EXCLUSIVE_C14N_COMMENTS: &str = "http://www.w3.org/2001/10/xml-exc-c14n#WithComments";
pub const XML_NAMESPACE: &str = "http://www.w3.org/XML/1998/namespace";
pub const XMLNS_NAMESPACE: &str = "http://www.w3.org/2000/xmlns/";
pub const SIGNATURE_XML_LIMIT: usize = 16 * 1024 * 1024;

pub(crate) fn without_comments(algorithm: &str) -> &str {
    match algorithm {
        C14N_COMMENTS => C14N,
        C14N_11_COMMENTS => C14N_11,
        EXCLUSIVE_C14N_COMMENTS => EXCLUSIVE_C14N,
        other => other,
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum Canonicalization {
    Inclusive { version_11: bool, comments: bool },
    Exclusive { comments: bool },
}

impl Canonicalization {
    pub fn from_algorithm(algorithm: &str) -> Result<Self, String> {
        match algorithm {
            C14N => Ok(Self::Inclusive {
                version_11: false,
                comments: false,
            }),
            C14N_COMMENTS => Ok(Self::Inclusive {
                version_11: false,
                comments: true,
            }),
            C14N_11 => Ok(Self::Inclusive {
                version_11: true,
                comments: false,
            }),
            C14N_11_COMMENTS => Ok(Self::Inclusive {
                version_11: true,
                comments: true,
            }),
            EXCLUSIVE_C14N => Ok(Self::Exclusive { comments: false }),
            EXCLUSIVE_C14N_COMMENTS => Ok(Self::Exclusive { comments: true }),
            _ => Err(format!("SIGNATURE_UNSUPPORTED_TRANSFORM: {algorithm}")),
        }
    }

    fn comments(self) -> bool {
        match self {
            Self::Inclusive { comments, .. } | Self::Exclusive { comments } => comments,
        }
    }
}

#[derive(Debug, Clone, Default)]
pub struct CanonicalContext {
    pub namespaces: BTreeMap<String, String>,
    pub xml_attributes: BTreeMap<String, String>,
    pub base_uri: Option<String>,
}

impl CanonicalContext {
    pub fn descend(&self, node: &Element) -> Result<Self, String> {
        let mut next = self.clone();
        for (name, value) in &node.attrs {
            if name == "xmlns" {
                next.namespaces.insert(String::new(), value.clone());
            } else if let Some(prefix) = name.strip_prefix("xmlns:") {
                if prefix != "xml" {
                    next.namespaces.insert(prefix.into(), value.clone());
                }
            } else if node
                .attribute_namespaces
                .get(name)
                .is_some_and(|ns| ns == XML_NAMESPACE)
            {
                if name == "xml:base" {
                    next.base_uri = Some(uri::resolve(next.base_uri.as_deref(), value)?);
                    next.xml_attributes.insert(name.clone(), value.clone());
                } else {
                    next.xml_attributes.insert(name.clone(), value.clone());
                }
            }
        }
        Ok(next)
    }
}

struct Output {
    text: String,
    maximum: usize,
}

impl Output {
    fn push(&mut self, value: &str) -> Result<(), String> {
        if self
            .text
            .len()
            .checked_add(value.len())
            .is_none_or(|size| size > self.maximum)
        {
            return Err("SIGNATURE_MEMORY_LIMIT: canonical XML exceeds its byte budget".into());
        }
        self.text
            .try_reserve(value.len())
            .map_err(|_| "SIGNATURE_MEMORY_LIMIT: canonical XML allocation failed")?;
        self.text.push_str(value);
        Ok(())
    }

    fn escaped(&mut self, value: &str, attribute: bool) -> Result<(), String> {
        for character in value.chars() {
            let replacement = match character {
                '&' => Some("&amp;"),
                '<' => Some("&lt;"),
                '>' if !attribute => Some("&gt;"),
                '"' if attribute => Some("&quot;"),
                '\t' if attribute => Some("&#x9;"),
                '\n' if attribute => Some("&#xA;"),
                '\r' => Some("&#xD;"),
                _ => None,
            };
            if let Some(value) = replacement {
                self.push(value)?;
            } else {
                self.push(character.encode_utf8(&mut [0; 4]))?;
            }
        }
        Ok(())
    }
}

/// Canonicalize an element with the actual ancestor namespace/XML context.
/// The result contains no declaration or empty-element shorthand. A relative
/// namespace, unknown transform or allocation limit is an explicit error.
pub fn canonicalize_element(
    node: &Element,
    inherited: &CanonicalContext,
    algorithm: &str,
    inclusive_prefixes: &BTreeSet<String>,
    maximum: usize,
) -> Result<Vec<u8>, String> {
    canonicalize_selection(
        node,
        inherited,
        algorithm,
        inclusive_prefixes,
        maximum,
        None,
    )
}

pub(crate) struct XPathSelection {
    pub(crate) document: bool,
    pub(crate) excluded: BTreeSet<*const Element>,
}

impl XPathSelection {
    pub(crate) fn intersect(&mut self, other: Self) {
        self.document &= other.document;
        self.excluded.extend(other.excluded);
    }
}

#[derive(Clone, Copy, Default)]
pub(crate) struct ElementExclusion<'data> {
    pub(crate) subtree: Option<&'data Element>,
    pub(crate) xpath: Option<&'data XPathSelection>,
}

impl ElementExclusion<'_> {
    pub(crate) fn prunes(self, node: &Element) -> bool {
        self.subtree.is_some_and(|excluded| ptr::eq(node, excluded))
    }

    pub(crate) fn includes(self, node: &Element) -> bool {
        self.xpath
            .is_none_or(|xpath| !xpath.excluded.contains(&ptr::from_ref(node)))
    }

    fn includes_document(self) -> bool {
        self.xpath.is_none_or(|xpath| xpath.document)
    }
}

pub(crate) fn canonicalize_selection(
    node: &Element,
    inherited: &CanonicalContext,
    algorithm: &str,
    inclusive_prefixes: &BTreeSet<String>,
    maximum: usize,
    excluded: Option<ElementExclusion<'_>>,
) -> Result<Vec<u8>, String> {
    let mode = Canonicalization::from_algorithm(algorithm)?;
    let mut output = Output {
        text: String::new(),
        maximum: maximum.min(SIGNATURE_XML_LIMIT),
    };
    write_element(
        node,
        inherited,
        &BTreeMap::new(),
        mode,
        inclusive_prefixes,
        true,
        excluded,
        &mut output,
    )?;
    Ok(output.text.into_bytes())
}

fn write_element(
    node: &Element,
    inherited: &CanonicalContext,
    rendered: &BTreeMap<String, String>,
    mode: Canonicalization,
    inclusive_prefixes: &BTreeSet<String>,
    root: bool,
    excluded: Option<ElementExclusion<'_>>,
    output: &mut Output,
) -> Result<(), String> {
    if excluded.is_some_and(|excluded| excluded.prunes(node)) {
        return Ok(());
    }
    let mut context = inherited.descend(node)?;
    if excluded.is_some_and(|excluded| !excluded.includes(node)) {
        for content in &node.content {
            if let Content::Child(index) = content {
                let child = node
                    .children
                    .get(*index)
                    .ok_or("SIGNATURE_INVALID_XML: missing mixed-content child")?;
                write_element(
                    child,
                    &context,
                    rendered,
                    mode,
                    inclusive_prefixes,
                    true,
                    excluded,
                    output,
                )?;
            }
        }
        return Ok(());
    }
    let mut scope = context.namespaces.clone();
    let element_prefix = node
        .qualified_name
        .split_once(':')
        .map_or("", |(prefix, _)| prefix);
    scope
        .entry(element_prefix.into())
        .or_insert_with(|| node.namespace.clone());
    let mut required = BTreeSet::new();
    if matches!(mode, Canonicalization::Inclusive { .. }) {
        required.extend(scope.keys().cloned());
    } else {
        required.extend(inclusive_prefixes.iter().map(|prefix| {
            if prefix == "#default" {
                String::new()
            } else {
                prefix.clone()
            }
        }));
        required.insert(element_prefix.into());
        for name in node.attrs.keys() {
            if let Some((prefix, _)) = name.split_once(':') {
                if prefix != "xmlns" && prefix != "xml" {
                    required.insert(prefix.into());
                }
            }
        }
    }
    let mut next_rendered = rendered.clone();
    output.push("<")?;
    output.push(&node.qualified_name)?;
    for prefix in required {
        if prefix == "xml" {
            continue;
        }
        let namespace = scope.get(&prefix).map(String::as_str).unwrap_or("");
        if !namespace.is_empty() && !namespace.contains(':') {
            return Err(
                "SIGNATURE_INVALID_XML: canonical XML cannot contain relative namespace URIs"
                    .into(),
            );
        }
        let prior = rendered.get(&prefix).map(String::as_str).unwrap_or("");
        if namespace == prior {
            continue;
        }
        output.push(" xmlns")?;
        if !prefix.is_empty() {
            output.push(":")?;
            output.push(&prefix)?;
        }
        output.push("=\"")?;
        output.escaped(namespace, true)?;
        output.push("\"")?;
        next_rendered.insert(prefix, namespace.into());
    }
    let mut attributes = node
        .attrs
        .iter()
        .filter(|(name, _)| *name != "xmlns" && !name.starts_with("xmlns:"))
        .map(|(name, value)| {
            (
                name.clone(),
                value.clone(),
                node.attribute_namespaces
                    .get(name)
                    .cloned()
                    .unwrap_or_default(),
            )
        })
        .collect::<Vec<_>>();
    if root && matches!(mode, Canonicalization::Inclusive { .. }) {
        for (name, value) in &inherited.xml_attributes {
            if matches!(
                mode,
                Canonicalization::Inclusive {
                    version_11: true,
                    ..
                }
            ) && !matches!(name.as_str(), "xml:lang" | "xml:space")
            {
                continue;
            }
            if !node.attrs.contains_key(name) {
                attributes.push((name.clone(), value.clone(), XML_NAMESPACE.into()));
            }
        }
        if inherited.base_uri.is_some()
            && matches!(
                mode,
                Canonicalization::Inclusive {
                    version_11: true,
                    ..
                }
            )
        {
            attributes.retain(|(name, _, _)| name != "xml:base");
            if let Some(value) = context.base_uri.as_ref().filter(|value| !value.is_empty()) {
                attributes.push(("xml:base".into(), value.clone(), XML_NAMESPACE.into()));
            }
        }
    }
    attributes.sort_by(|left, right| {
        (&left.2, left.0.rsplit(':').next()).cmp(&(&right.2, right.0.rsplit(':').next()))
    });
    for (name, value, _) in attributes {
        output.push(" ")?;
        output.push(&name)?;
        output.push("=\"")?;
        output.escaped(&value, true)?;
        output.push("\"")?;
    }
    output.push(">")?;
    if excluded.is_some_and(|excluded| excluded.xpath.is_some()) {
        // C14N 1.1 joins bases only across an uninterrupted run of omitted ancestors.
        context.base_uri = None;
    }
    for content in &node.content {
        match content {
            Content::Child(index) => {
                let child = node
                    .children
                    .get(*index)
                    .ok_or("SIGNATURE_INVALID_XML: missing mixed-content child")?;
                write_element(
                    child,
                    &context,
                    &next_rendered,
                    mode,
                    inclusive_prefixes,
                    false,
                    excluded,
                    output,
                )?;
            }
            Content::Text(text) => output.escaped(text, false)?,
            Content::Comment(comment) if mode.comments() => {
                output.push("<!--")?;
                output.push(&comment.replace('\r', "&#xD;"))?;
                output.push("-->")?;
            }
            Content::Instruction(instruction) => {
                output.push("<?")?;
                output.push(&instruction.replace('\r', "&#xD;"))?;
                output.push("?>")?;
            }
            Content::Comment(_) => {}
        }
    }
    output.push("</")?;
    output.push(&node.qualified_name)?;
    output.push(">")
}

/// Canonicalize a whole XML part, retaining comments and processing
/// instructions outside its root in their required document order.
pub fn canonicalize_xml(
    source: &str,
    algorithm: &str,
    inclusive_prefixes: &BTreeSet<String>,
    maximum: usize,
) -> Result<Vec<u8>, String> {
    if source.len() > maximum.min(SIGNATURE_XML_LIMIT) {
        return Err("SIGNATURE_MEMORY_LIMIT: XML input exceeds its byte budget".into());
    }
    let root = conditional_format_xml::parse(source)?;
    canonicalize_document(source, &root, algorithm, inclusive_prefixes, maximum, None)
}

pub(crate) fn canonicalize_document(
    source: &str,
    root: &Element,
    algorithm: &str,
    inclusive_prefixes: &BTreeSet<String>,
    maximum: usize,
    excluded: Option<ElementExclusion<'_>>,
) -> Result<Vec<u8>, String> {
    let mode = Canonicalization::from_algorithm(algorithm)?;
    let mut output = Output {
        text: String::new(),
        maximum: maximum.min(SIGNATURE_XML_LIMIT),
    };
    let mut reader = Reader::from_str(source);
    let mut depth = 0_usize;
    let mut seen_root = false;
    let document_nodes = excluded.is_none_or(ElementExclusion::includes_document);
    loop {
        let event = reader
            .read_event()
            .map_err(|error| format!("SIGNATURE_INVALID_XML: {error}"))?;
        let outside = depth == 0;
        match event {
            Event::Start(_) | Event::Empty(_) => {
                if outside {
                    write_element(
                        root,
                        &CanonicalContext::default(),
                        &BTreeMap::new(),
                        mode,
                        inclusive_prefixes,
                        true,
                        excluded,
                        &mut output,
                    )?;
                    seen_root = true;
                }
                if matches!(event, Event::Start(_)) {
                    depth += 1;
                }
            }
            Event::End(_) => depth = depth.saturating_sub(1),
            Event::Comment(value) if outside && document_nodes && mode.comments() => {
                if seen_root {
                    output.push("\n")?;
                }
                output.push("<!--")?;
                output.push(&value.as_ref().replace('\r', "&#xD;"))?;
                output.push("-->")?;
                if !seen_root {
                    output.push("\n")?;
                }
            }
            Event::PI(value) if outside && document_nodes => {
                if seen_root {
                    output.push("\n")?;
                }
                output.push("<?")?;
                output.push(&value.as_ref().replace('\r', "&#xD;"))?;
                output.push("?>")?;
                if !seen_root {
                    output.push("\n")?;
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(output.text.into_bytes())
}

#[cfg(test)]
#[path = "opc_signature_xml_tests.rs"]
mod tests;
