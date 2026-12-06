//! XMLDSIG 1.1 sections 4.4.3.2–4 and 6.6.1–4.
//! OPC-specific relationship transforms stay in the package resolver.

use std::borrow::Cow;
use std::collections::BTreeSet;

use super::{EXTERNAL_REFERENCE_URI_LIMIT, XMLDSIG_NAMESPACE, decode_base64, inclusive_prefixes};
use crate::conditional_format_xml::{self, Content, Element};
use crate::opc_signature_parts;
use crate::opc_signature_xml;
use crate::opc_signature_xml::{CanonicalContext, ElementExclusion};

#[path = "opc_signature_xpath.rs"]
mod xpath;

const BASE64: &str = "http://www.w3.org/2000/09/xmldsig#base64";
const ENVELOPED: &str = "http://www.w3.org/2000/09/xmldsig#enveloped-signature";

pub(super) enum SameDocument<'a> {
    Whole { comments: bool },
    ById { id: Cow<'a, str>, comments: bool },
}

pub(super) fn same_document(uri: &str) -> Result<Option<SameDocument<'_>>, String> {
    if uri.is_empty() {
        return Ok(Some(SameDocument::Whole { comments: false }));
    }
    let Some(fragment) = uri.strip_prefix('#') else {
        return Ok(None);
    };
    let target = match decode_fragment(fragment)? {
        Cow::Borrowed(fragment) => fragment_target(fragment)?,
        Cow::Owned(fragment) => match fragment_target(&fragment)? {
            SameDocument::Whole { comments } => SameDocument::Whole { comments },
            SameDocument::ById { id, comments } => SameDocument::ById {
                id: Cow::Owned(id.into_owned()),
                comments,
            },
        },
    };
    Ok(Some(target))
}

fn fragment_target(fragment: &str) -> Result<SameDocument<'_>, String> {
    if fragment == "xpointer(/)" {
        return Ok(SameDocument::Whole { comments: true });
    }
    let (id, comments) = if let Some(expression) = fragment
        .strip_prefix("xpointer(id(")
        .and_then(|value| value.strip_suffix("))"))
    {
        let quote = expression
            .chars()
            .next()
            .filter(|c| matches!(c, '\'' | '"'));
        let id = quote
            .and_then(|quote| expression.strip_prefix(quote)?.strip_suffix(quote))
            .filter(|id| quote.is_none_or(|quote| !id.contains(quote)))
            .ok_or("SIGNATURE_UNSUPPORTED_TRANSFORM: unsupported XPointer expression")?;
        (id, true)
    } else if let Some(id) = fragment
        .strip_prefix("element(")
        .and_then(|value| value.strip_suffix(')'))
    {
        (id, true)
    } else {
        (fragment, false)
    };
    if id.is_empty()
        || id.contains(['#', '/', '(', ')'])
        || id
            .chars()
            .any(|value| value.is_control() || value.is_whitespace())
    {
        return Err("SIGNATURE_UNSUPPORTED_TRANSFORM: unsupported XPointer expression".into());
    }
    Ok(SameDocument::ById {
        id: Cow::Borrowed(id),
        comments,
    })
}

fn decode_fragment(fragment: &str) -> Result<Cow<'_, str>, String> {
    let invalid = "SIGNATURE_UNSUPPORTED_TRANSFORM: invalid or oversized XPointer fragment";
    if fragment.len() > EXTERNAL_REFERENCE_URI_LIMIT {
        return Err(invalid.into());
    }
    if !fragment.contains('%') {
        return Ok(Cow::Borrowed(fragment));
    }
    let mut decoded = Vec::with_capacity(fragment.len());
    let mut encoded = fragment.bytes();
    while let Some(byte) = encoded.next() {
        if byte != b'%' {
            decoded.push(byte);
            continue;
        }
        let high = encoded
            .next()
            .and_then(|byte| char::from(byte).to_digit(16))
            .ok_or(invalid)?;
        let low = encoded
            .next()
            .and_then(|byte| char::from(byte).to_digit(16))
            .ok_or(invalid)?;
        decoded.push((high * 16 + low) as u8);
    }
    String::from_utf8(decoded)
        .map(Cow::Owned)
        .map_err(|_| invalid.into())
}

pub(super) fn external_fragment(
    source: &[u8],
    fragment: &str,
    transforms: &[Element],
    origin: (&Element, &Element),
    algorithm: &str,
    prefixes: &BTreeSet<String>,
    maximum: usize,
) -> Result<Vec<u8>, String> {
    if source.len() > maximum.min(opc_signature_xml::SIGNATURE_XML_LIMIT) {
        return Err("SIGNATURE_MEMORY_LIMIT: detached XML exceeds its input budget".into());
    }
    let source = std::str::from_utf8(source)
        .map_err(|_| "SIGNATURE_INVALID_XML: detached fragment source is not UTF-8")?;
    let target = same_document(fragment)?
        .ok_or("SIGNATURE_MISSING_REFERENCE: detached XML requires a fragment")?;
    let root = conditional_format_xml::parse(source)?;
    match target {
        SameDocument::Whole { comments } => node_set(
            NodeSet {
                root: &root,
                node: &root,
                context: &CanonicalContext::default(),
                source_document: Some(source),
                comments,
            },
            transforms,
            Some(origin),
            algorithm,
            prefixes,
            maximum,
        ),
        SameDocument::ById { id, comments } => {
            let (node, context) = super::detached_id_node(&root, id.as_ref(), maximum)?
                .ok_or_else(|| {
                    format!("SIGNATURE_MISSING_REFERENCE: detached XML has no element {id}")
                })?;
            node_set(
                NodeSet {
                    root: &root,
                    node,
                    context: &context,
                    source_document: None,
                    comments,
                },
                transforms,
                Some(origin),
                algorithm,
                prefixes,
                maximum,
            )
        }
    }
}

pub(super) fn reference_transforms(node: &Element) -> Result<&[Element], String> {
    let Some(container) = super::optional_child(node, XMLDSIG_NAMESPACE, "Transforms")? else {
        return Ok(&[]);
    };
    if container.children.is_empty()
        || container.children.len() > 4
        || !container.text.trim().is_empty()
        || container.children.iter().any(|transform| {
            !transform.is(XMLDSIG_NAMESPACE, "Transform") || !transform.text.trim().is_empty()
        })
    {
        return Err("SIGNATURE_UNSUPPORTED_TRANSFORM: invalid transform sequence".into());
    }
    Ok(&container.children)
}

fn algorithm(transform: &Element) -> Result<&str, String> {
    opc_signature_parts::required_attribute(transform, "Algorithm")
}

fn no_parameters(transform: &Element) -> Result<(), String> {
    if !transform.children.is_empty() {
        return Err("SIGNATURE_UNSUPPORTED_TRANSFORM: unexpected transform parameters".into());
    }
    Ok(())
}

pub(super) fn preserves_xml(transforms: &[Element]) -> bool {
    transforms.iter().all(|transform| {
        algorithm(transform).is_ok_and(|algorithm| {
            opc_signature_xml::Canonicalization::from_algorithm(algorithm).is_ok()
        })
    })
}

/// Apply byte transforms in wire order. Base64 over an octet stream decodes
/// the stream itself. XML parsing occurs for transformations that need nodes.
pub(super) fn octets<'data>(
    mut bytes: Cow<'data, [u8]>,
    transforms: &[Element],
    origin: Option<(&Element, &Element)>,
    maximum: usize,
) -> Result<Cow<'data, [u8]>, String> {
    if bytes.len() > maximum {
        return Err("SIGNATURE_MEMORY_LIMIT: referenced octets exceed their budget".into());
    }
    for (index, transform) in transforms.iter().enumerate() {
        let source = std::str::from_utf8(&bytes)
            .map_err(|_| "SIGNATURE_INVALID_XML: transform source is not UTF-8")?;
        let algorithm = algorithm(transform)?;
        if xpath::supported_algorithm(algorithm) {
            let root = conditional_format_xml::parse(source)?;
            return node_set(
                NodeSet {
                    root: &root,
                    node: &root,
                    context: &CanonicalContext::default(),
                    source_document: Some(source),
                    comments: true,
                },
                &transforms[index..],
                origin,
                opc_signature_xml::C14N,
                &BTreeSet::new(),
                maximum,
            )
            .map(Cow::Owned);
        }
        bytes = Cow::Owned(if algorithm == BASE64 {
            no_parameters(transform)?;
            decode_base64(source, maximum)?
        } else {
            opc_signature_xml::canonicalize_xml(
                source,
                algorithm,
                &inclusive_prefixes(transform)?,
                maximum,
            )?
        });
    }
    Ok(bytes)
}

pub(super) struct NodeSet<'a> {
    pub root: &'a Element,
    pub node: &'a Element,
    pub context: &'a CanonicalContext,
    pub source_document: Option<&'a str>,
    pub comments: bool,
}

fn contains(node: &Element, target: &Element) -> bool {
    std::ptr::eq(node, target) || node.children.iter().any(|child| contains(child, target))
}

fn under_exclusion(node: &Element, target: &Element, excluded: ElementExclusion<'_>) -> bool {
    if excluded.excludes(node) {
        return contains(node, target);
    }
    node.children
        .iter()
        .any(|child| under_exclusion(child, target, excluded))
}

fn enclosing_signature<'a>(
    node: &'a Element,
    target: &Element,
    ancestor: Option<&'a Element>,
) -> Option<&'a Element> {
    let ancestor = if node.is(XMLDSIG_NAMESPACE, "Signature") {
        Some(node)
    } else {
        ancestor
    };
    if std::ptr::eq(node, target) {
        return ancestor;
    }
    node.children
        .iter()
        .find_map(|child| enclosing_signature(child, target, ancestor))
}

pub(super) fn node_set(
    input: NodeSet<'_>,
    mut transforms: &[Element],
    transform_owner: Option<(&Element, &Element)>,
    default_algorithm: &str,
    default_prefixes: &BTreeSet<String>,
    maximum: usize,
) -> Result<Vec<u8>, String> {
    let mut excluded = None;
    if let Some((first, rest)) = transforms.split_first() {
        let first_algorithm = algorithm(first)?;
        if first_algorithm == ENVELOPED {
            no_parameters(first)?;
            let (root, reference) = transform_owner.ok_or(
                "SIGNATURE_UNSUPPORTED_TRANSFORM: enveloped transform requires its own XML document",
            )?;
            if !std::ptr::eq(root, input.root) {
                return Err("SIGNATURE_UNSUPPORTED_TRANSFORM: enveloped transform requires its own XML document".into());
            }
            let owner = enclosing_signature(root, reference, None)
                .ok_or("SIGNATURE_INVALID_XML: enveloped transform has no containing signature")?;
            excluded = Some(ElementExclusion::Element(owner));
            transforms = rest;
        } else if xpath::supported_algorithm(first_algorithm) {
            let (signature_document, _) = transform_owner.ok_or(
                "SIGNATURE_UNSUPPORTED_TRANSFORM: XPath requires a signature namespace context",
            )?;
            xpath::exclude_signatures(first_algorithm, first, signature_document)?;
            excluded = Some(ElementExclusion::Signatures);
            transforms = rest;
        }
    }
    let (selected_algorithm, prefixes) = match transforms.first() {
        Some(first) if algorithm(first)? != BASE64 => {
            (algorithm(first)?, Cow::Owned(inclusive_prefixes(first)?))
        }
        Some(first) => {
            no_parameters(first)?;
            let mut text = String::new();
            if !excluded.is_some_and(|excluded| under_exclusion(input.root, input.node, excluded)) {
                collect_text(input.node, excluded, maximum, &mut text)?;
            }
            let decoded = decode_base64(&text, maximum)?;
            return octets(
                Cow::Owned(decoded),
                &transforms[1..],
                transform_owner,
                maximum,
            )
            .map(Cow::into_owned);
        }
        None => (default_algorithm, Cow::Borrowed(default_prefixes)),
    };
    let algorithm = if input.comments {
        selected_algorithm
    } else {
        opc_signature_xml::without_comments(selected_algorithm)
    };
    let bytes = if let Some(source) = input.source_document {
        opc_signature_xml::canonicalize_document(
            source, input.node, algorithm, &prefixes, maximum, excluded,
        )?
    } else if excluded.is_some_and(|excluded| under_exclusion(input.root, input.node, excluded)) {
        opc_signature_xml::Canonicalization::from_algorithm(algorithm)?;
        Vec::new()
    } else {
        opc_signature_xml::canonicalize_selection(
            input.node,
            input.context,
            algorithm,
            &prefixes,
            maximum,
            excluded,
        )?
    };
    octets(
        Cow::Owned(bytes),
        transforms.get(1..).unwrap_or(&[]),
        transform_owner,
        maximum,
    )
    .map(Cow::into_owned)
}

fn collect_text(
    node: &Element,
    excluded: Option<ElementExclusion<'_>>,
    maximum: usize,
    output: &mut String,
) -> Result<(), String> {
    if excluded.is_some_and(|excluded| excluded.excludes(node)) {
        return Ok(());
    }
    for content in &node.content {
        match content {
            Content::Text(text) => {
                if output.len().saturating_add(text.len()) > maximum {
                    return Err("SIGNATURE_MEMORY_LIMIT: base64 text exceeds its budget".into());
                }
                output
                    .try_reserve(text.len())
                    .map_err(|_| "SIGNATURE_MEMORY_LIMIT: base64 text allocation failed")?;
                output.push_str(text);
            }
            Content::Child(index) => {
                let child = &node.children[*index];
                collect_text(child, excluded, maximum, output)?;
            }
            _ => {}
        }
    }
    Ok(())
}
