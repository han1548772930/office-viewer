//! XMLDSIG signature-subtree XPath forms from W3C XMLDSIG 1.1 section 6.6.3
//! and XPath Filter 2.0 section 2. Only these predicates have subtree semantics.

use crate::conditional_format_xml::Element;
use crate::opc_signature::XMLDSIG_NAMESPACE;

const XPATH: &str = "http://www.w3.org/TR/1999/REC-xpath-19991116";
const FILTER_2: &str = "http://www.w3.org/2002/06/xmldsig-filter2";

pub(super) fn supported_algorithm(algorithm: &str) -> bool {
    matches!(algorithm, XPATH | FILTER_2)
}

pub(super) fn exclude_signatures(
    algorithm: &str,
    transform: &Element,
    signature_document: &Element,
) -> Result<(), String> {
    let unsupported = "SIGNATURE_UNSUPPORTED_TRANSFORM: unsupported signature XPath filter";
    let [parameter] = transform.children.as_slice() else {
        return Err(unsupported.into());
    };
    if parameter.text.len() > 1024 || !parameter.children.is_empty() {
        return Err(unsupported.into());
    }
    let expression = parameter.text.trim_matches(xml_whitespace);
    let name = match algorithm {
        XPATH if parameter.is(XMLDSIG_NAMESPACE, "XPath") => take(expression, "not")
            .and_then(|rest| take(rest, "("))
            .and_then(|rest| rest.strip_suffix(')'))
            .and_then(|rest| take(rest, "ancestor-or-self"))
            .and_then(|rest| take(rest, "::")),
        FILTER_2
            if parameter.is(FILTER_2, "XPath")
                && parameter.attribute_ns("", "Filter") == Some("subtract") =>
        {
            take(expression, "//").or_else(|| {
                take(expression, "descendant-or-self").and_then(|rest| take(rest, "::"))
            })
        }
        _ => None,
    };
    let (prefix, local_name) = name
        .map(|name| name.trim_matches(xml_whitespace))
        .and_then(|name| name.split_once(':'))
        .ok_or(unsupported)?;
    if prefix.is_empty()
        || local_name != "Signature"
        || namespace_at(
            signature_document,
            parameter,
            &format!("xmlns:{prefix}"),
            None,
        ) != Some(XMLDSIG_NAMESPACE)
    {
        return Err(unsupported.into());
    }
    Ok(())
}

fn xml_whitespace(character: char) -> bool {
    matches!(character, ' ' | '\r' | '\n' | '\t')
}

fn take<'text>(expression: &'text str, token: &str) -> Option<&'text str> {
    expression
        .trim_start_matches(xml_whitespace)
        .strip_prefix(token)
}

fn namespace_at<'document>(
    node: &'document Element,
    target: &Element,
    declaration: &str,
    inherited: Option<&'document str>,
) -> Option<&'document str> {
    let namespace = node
        .attrs
        .get(declaration)
        .map(String::as_str)
        .or(inherited);
    if std::ptr::eq(node, target) {
        return namespace;
    }
    node.children
        .iter()
        .find_map(|child| namespace_at(child, target, declaration, namespace))
}
