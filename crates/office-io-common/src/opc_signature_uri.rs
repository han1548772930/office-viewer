//! URI reference joins for XML Base and Canonical XML 1.1.

use std::borrow::Cow;
use std::collections::BTreeMap;

use crate::conditional_format_xml::Element;
use crate::opc_signature_xml::XML_NAMESPACE;

use super::EXTERNAL_REFERENCE_URI_LIMIT;

#[derive(Clone, Copy)]
struct Uri<'text> {
    scheme: Option<&'text str>,
    authority: Option<&'text str>,
    path: &'text str,
    query: Option<&'text str>,
}

impl<'text> Uri<'text> {
    fn parse(value: &'text str) -> Result<Self, String> {
        if value.len() > EXTERNAL_REFERENCE_URI_LIMIT
            || value.contains('\\')
            || value.chars().any(|c| c.is_control() || c.is_whitespace())
        {
            return Err("SIGNATURE_INVALID_XML: invalid or oversized URI reference".into());
        }
        let reference = value
            .split_once('#')
            .map_or(value, |(reference, _)| reference);
        let (value, query) = reference
            .split_once('?')
            .map_or((reference, None), |(value, query)| (value, Some(query)));
        let scheme = value
            .split_once(':')
            .filter(|(prefix, _)| !prefix.contains('/'));
        let (scheme, path) = if let Some((scheme, remainder)) = scheme {
            let mut bytes = scheme.bytes();
            if !bytes.next().is_some_and(|byte| byte.is_ascii_alphabetic())
                || !bytes
                    .all(|byte| byte.is_ascii_alphanumeric() || matches!(byte, b'+' | b'-' | b'.'))
            {
                return Err("SIGNATURE_INVALID_XML: invalid URI scheme".into());
            }
            (Some(scheme), remainder)
        } else {
            (None, value)
        };
        let (authority, path) = match path.strip_prefix("//") {
            Some(network_path) => {
                let split = network_path.find('/').unwrap_or(network_path.len());
                (Some(&network_path[..split]), &network_path[split..])
            }
            None => (None, path),
        };
        Ok(Self {
            scheme,
            authority,
            path,
            query,
        })
    }
}

/// Join a URI resource against the effective base, keeping the lexical path
/// and query data. A relative base can retain parents above its own directory.
pub(crate) fn resolve(parent: Option<&str>, value: &str) -> Result<String, String> {
    let reference = Uri::parse(value)?;
    let base = Uri::parse(parent.unwrap_or(""))?;
    let inherits_origin = reference.scheme.is_none() && reference.authority.is_none();
    let scheme = reference.scheme.or(base.scheme);
    let authority = if inherits_origin {
        base.authority
    } else {
        reference.authority
    };
    let (path, query) = if inherits_origin && reference.path.is_empty() {
        (Cow::Borrowed(base.path), reference.query.or(base.query))
    } else if !inherits_origin || reference.path.starts_with('/') {
        (Cow::Borrowed(reference.path), reference.query)
    } else {
        let directory = base
            .path
            .rsplit_once('/')
            .map_or("", |(directory, _)| directory);
        let merged = if !base.path.contains('/') && base.authority.is_none() {
            reference.path.to_owned()
        } else {
            format!("{directory}/{}", reference.path)
        };
        (Cow::Owned(merged), reference.query)
    };
    let path = normalized_path(&path);
    let mut result = String::new();
    if let Some(scheme) = scheme {
        result.push_str(scheme);
        result.push(':');
    }
    if let Some(authority) = authority {
        result.push_str("//");
        result.push_str(authority);
    }
    result.push_str(&path);
    if let Some(query) = query {
        result.push('?');
        result.push_str(query);
    }
    if result.len() > EXTERNAL_REFERENCE_URI_LIMIT {
        return Err("SIGNATURE_INVALID_XML: resolved URI exceeds its budget".into());
    }
    Ok(result)
}

fn normalized_path(path: &str) -> String {
    let absolute = path.starts_with('/');
    let keep_trailing = path.ends_with('/') || matches!(path.rsplit('/').next(), Some("." | ".."));
    let mut segments = Vec::new();
    let mut input = path.split('/').peekable();
    if absolute {
        input.next();
    }
    while let Some(segment) = input.next() {
        match segment {
            "" if input.peek().is_none() => {}
            "." => {}
            ".." => {
                if segments.last().is_some_and(|&part| part != "..") {
                    segments.pop();
                } else if !absolute {
                    segments.push(segment);
                }
            }
            _ => segments.push(segment),
        }
    }
    let mut output = segments.join("/");
    if absolute {
        output.insert(0, '/');
    }
    if keep_trailing && !output.ends_with('/') {
        output.push_str(if output.is_empty() { "./" } else { "/" });
    }
    output
}

/// Index effective bases only at reference elements. Each declaration is
/// retained once even when many children inherit it.
#[derive(Default)]
pub(super) struct XmlBaseIndex {
    values: Vec<String>,
    owners: BTreeMap<*const Element, usize>,
}

impl XmlBaseIndex {
    pub(super) fn read(root: &Element, maximum: usize) -> Result<Self, String> {
        let mut index = Self::default();
        index.visit(
            root,
            None,
            &mut maximum.min(crate::opc_signature_xml::SIGNATURE_XML_LIMIT),
        )?;
        Ok(index)
    }

    fn visit(
        &mut self,
        node: &Element,
        parent: Option<usize>,
        remaining: &mut usize,
    ) -> Result<(), String> {
        let base = if let Some(value) = node.attribute_ns(XML_NAMESPACE, "base") {
            let resolved = resolve(parent.map(|parent| self.values[parent].as_str()), value)?;
            debit(remaining, resolved.len().saturating_add(24))?;
            let index = self.values.len();
            self.values.push(resolved);
            Some(index)
        } else {
            parent
        };
        if let Some(base) = base
            && (node.attribute_ns("", "URI").is_some() || node.attribute_ns("", "uri").is_some())
        {
            debit(remaining, 32)?;
            self.owners.insert(std::ptr::from_ref(node), base);
        }
        for child in &node.children {
            self.visit(child, base, remaining)?;
        }
        Ok(())
    }

    pub(super) fn resolve<'uri>(
        &self,
        owner: &Element,
        uri: &'uri str,
    ) -> Result<Cow<'uri, str>, String> {
        if let Some(index) = self.owners.get(&std::ptr::from_ref(owner)) {
            return resolve(Some(&self.values[*index]), uri).map(Cow::Owned);
        }
        Ok(Cow::Borrowed(uri))
    }
}

fn debit(remaining: &mut usize, bytes: usize) -> Result<(), String> {
    *remaining = remaining
        .checked_sub(bytes)
        .ok_or("SIGNATURE_MEMORY_LIMIT: XML base index exceeds its budget")?;
    Ok(())
}
