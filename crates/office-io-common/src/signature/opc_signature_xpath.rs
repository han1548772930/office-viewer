//! Element subtree selection for W3C XMLDSIG 1.1 section 6.6.3 and XPath Filter 2.0.
//! The verifier evaluates only expressions whose result has element-subtree semantics.

use std::collections::BTreeSet;
use std::ptr;

use quick_xml::name::QName;

use crate::conditional_format_xml::Element;
use crate::opc_signature;
use crate::opc_signature::XMLDSIG_NAMESPACE;
use crate::opc_signature_xml::{XML_NAMESPACE, XPathSelection};
use crate::xml_namespaces;

const XPATH: &str = "http://www.w3.org/TR/1999/REC-xpath-19991116";
const FILTER_2: &str = "http://www.w3.org/2002/06/xmldsig-filter2";
const UNSUPPORTED: &str = "SIGNATURE_UNSUPPORTED_TRANSFORM: unsupported signature XPath expression";
const LIMIT: &str = "SIGNATURE_MEMORY_LIMIT: signature XPath exceeds its work budget";
const MAX_RULES: usize = 16;
const MAX_STEPS: usize = 32;

pub(super) fn supported_algorithm(algorithm: &str) -> bool {
    matches!(algorithm, XPATH | FILTER_2)
}

#[derive(Clone, Copy)]
enum Operation {
    Intersect,
    Subtract,
    Union,
}

struct Rule {
    operation: Operation,
    document: bool,
    roots: BTreeSet<*const Element>,
}

impl Rule {
    fn insert(&mut self, node: &Element, remaining: &mut usize) -> Result<(), String> {
        if self.roots.insert(ptr::from_ref(node)) {
            spend(remaining, 32)?;
        }
        Ok(())
    }
}

pub(super) fn select(
    algorithm: &str,
    transform: &Element,
    signature_document: &Element,
    input_document: &Element,
    maximum: usize,
) -> Result<XPathSelection, String> {
    let parameters = transform.children.as_slice();
    if parameters.is_empty()
        || parameters.len() > MAX_RULES
        || algorithm == XPATH && parameters.len() != 1
    {
        return Err(UNSUPPORTED.into());
    }
    let mut remaining = maximum;
    let mut rules = Vec::with_capacity(parameters.len());
    for parameter in parameters {
        if parameter.text.len() > 1024 || !parameter.children.is_empty() {
            return Err(UNSUPPORTED.into());
        }
        let expression = trim(&parameter.text);
        let mut rule = Rule {
            operation: Operation::Subtract,
            document: false,
            roots: BTreeSet::new(),
        };
        let scope = Scope {
            signature_document,
            parameter,
        };
        if algorithm == XPATH && parameter.is(XMLDSIG_NAMESPACE, "XPath") {
            let (expression, negated) = if let Some(inside) = function(expression, "not") {
                (inside, true)
            } else {
                (expression, false)
            };
            let name = take(expression, "ancestor-or-self")
                .and_then(|rest| take(rest, "::"))
                .ok_or(UNSUPPORTED)?;
            if !negated {
                rule.operation = Operation::Intersect;
            }
            let test = NameTest::parse(name, scope)?;
            matching_descendants(
                std::slice::from_ref(input_document),
                &test,
                &mut rule,
                &mut remaining,
            )?;
        } else if algorithm == FILTER_2 && parameter.is(FILTER_2, "XPath") {
            rule.operation = match parameter.attribute_ns("", "Filter") {
                Some("intersect") => Operation::Intersect,
                Some("subtract") => Operation::Subtract,
                Some("union") => Operation::Union,
                _ => return Err(UNSUPPORTED.into()),
            };
            select_filter(expression, scope, input_document, &mut rule, &mut remaining)?;
        } else {
            return Err(UNSUPPORTED.into());
        }
        rules.push(rule);
    }
    let mut inherited = 0_u16;
    for (index, rule) in rules.iter().enumerate() {
        if rule.document {
            inherited |= 1 << index;
        }
    }
    let mut selection = XPathSelection {
        document: includes(&rules, inherited),
        excluded: BTreeSet::new(),
    };
    visit_selection(
        input_document,
        &rules,
        inherited,
        &mut selection,
        &mut remaining,
    )?;
    Ok(selection)
}

fn includes(rules: &[Rule], active: u16) -> bool {
    rules
        .iter()
        .enumerate()
        .fold(true, |include, (index, rule)| {
            let contains = active & (1 << index) != 0;
            match rule.operation {
                Operation::Intersect => include && contains,
                Operation::Subtract => include && !contains,
                Operation::Union => include || contains,
            }
        })
}

fn visit_selection(
    node: &Element,
    rules: &[Rule],
    mut active: u16,
    selection: &mut XPathSelection,
    remaining: &mut usize,
) -> Result<(), String> {
    spend(remaining, rules.len())?;
    for (index, rule) in rules.iter().enumerate() {
        if rule.roots.contains(&ptr::from_ref(node)) {
            active |= 1 << index;
        }
    }
    if !includes(rules, active) {
        spend(remaining, 32)?;
        selection.excluded.insert(ptr::from_ref(node));
    }
    for child in &node.children {
        visit_selection(child, rules, active, selection, remaining)?;
    }
    Ok(())
}

fn select_filter(
    expression: &str,
    scope: Scope<'_>,
    input_document: &Element,
    rule: &mut Rule,
    remaining: &mut usize,
) -> Result<(), String> {
    if expression == "/" {
        rule.document = true;
        return Ok(());
    }
    if let Some(argument) = function(expression, "id") {
        let ids: BTreeSet<_> = literal(argument)?.split_ascii_whitespace().collect();
        let mut seen = BTreeSet::new();
        return select_ids(input_document, &ids, &mut seen, rule, remaining);
    }
    if let Some(operand) = take(expression, "here")
        .and_then(|rest| take(rest, "("))
        .and_then(|rest| take(rest, ")"))
    {
        if !ptr::eq(input_document, scope.signature_document) {
            return Err(UNSUPPORTED.into());
        }
        let name = take(operand, "/")
            .and_then(|rest| take(rest, "ancestor"))
            .and_then(|rest| take(rest, "::"))
            .and_then(|rest| rest.strip_suffix("[1]"))
            .ok_or(UNSUPPORTED)?;
        let test = NameTest::parse(name, scope)?;
        if let Some(Some(node)) =
            nearest_ancestor(input_document, scope.parameter, &test, None, remaining)?
        {
            rule.insert(node, remaining)?;
        }
        return Ok(());
    }
    if let Some(name) = take(expression, "descendant-or-self").and_then(|rest| take(rest, "::")) {
        let test = NameTest::parse(name, scope)?;
        return matching_descendants(std::slice::from_ref(input_document), &test, rule, remaining);
    }
    let steps = path_steps(expression, scope)?;
    select_path(
        std::slice::from_ref(input_document),
        &steps,
        rule,
        remaining,
    )
}

fn select_ids<'source>(
    node: &'source Element,
    ids: &BTreeSet<&str>,
    seen: &mut BTreeSet<&'source str>,
    rule: &mut Rule,
    remaining: &mut usize,
) -> Result<(), String> {
    spend(remaining, 1)?;
    if let Some(id) = opc_signature::verified_element_id(node)? {
        spend(remaining, 32)?;
        if !seen.insert(id) {
            return Err("SIGNATURE_INVALID_XML: duplicate element Id".into());
        }
        if ids.contains(id) {
            rule.insert(node, remaining)?;
        }
    }
    for child in &node.children {
        select_ids(child, ids, seen, rule, remaining)?;
    }
    Ok(())
}

fn nearest_ancestor<'source>(
    node: &'source Element,
    target: &Element,
    test: &NameTest<'_>,
    inherited: Option<&'source Element>,
    remaining: &mut usize,
) -> Result<Option<Option<&'source Element>>, String> {
    spend(remaining, 1)?;
    if ptr::eq(node, target) {
        return Ok(Some(inherited));
    }
    let nearest = if test.matches(node) {
        Some(node)
    } else {
        inherited
    };
    for child in &node.children {
        if let Some(result) = nearest_ancestor(child, target, test, nearest, remaining)? {
            return Ok(Some(result));
        }
    }
    Ok(None)
}

fn matching_descendants(
    candidates: &[Element],
    test: &NameTest<'_>,
    rule: &mut Rule,
    remaining: &mut usize,
) -> Result<(), String> {
    for node in candidates {
        spend(remaining, 1)?;
        if test.matches(node) {
            rule.insert(node, remaining)?;
        }
        matching_descendants(&node.children, test, rule, remaining)?;
    }
    Ok(())
}

#[derive(Clone, Copy)]
struct Scope<'source> {
    signature_document: &'source Element,
    parameter: &'source Element,
}

struct NameTest<'source> {
    namespace: Option<&'source str>,
    local: Option<&'source str>,
}

impl<'source> NameTest<'source> {
    fn parse(expression: &'source str, scope: Scope<'source>) -> Result<Self, String> {
        let name = trim(expression);
        if name == "*" {
            return Ok(Self {
                namespace: None,
                local: None,
            });
        }
        if let Some((prefix, local)) = name.split_once(':') {
            if !ncname(prefix) || local != "*" && !ncname(local) {
                return Err(UNSUPPORTED.into());
            }
            let namespace = if prefix == "xml" {
                XML_NAMESPACE
            } else {
                namespace_at(
                    scope.signature_document,
                    scope.parameter,
                    &format!("xmlns:{prefix}"),
                    None,
                )
                .filter(|namespace| !namespace.is_empty())
                .ok_or(UNSUPPORTED)?
            };
            return Ok(Self {
                namespace: Some(namespace),
                local: (local != "*").then_some(local),
            });
        }
        if !ncname(name) {
            return Err(UNSUPPORTED.into());
        }
        Ok(Self {
            namespace: Some(""),
            local: Some(name),
        })
    }

    fn matches(&self, element: &Element) -> bool {
        self.namespace
            .is_none_or(|value| element.namespace == value)
            && self.local.is_none_or(|value| element.name == value)
    }
}

struct Step<'source> {
    descendants: bool,
    test: NameTest<'source>,
    position: Option<usize>,
}

fn path_steps<'source>(
    mut expression: &'source str,
    scope: Scope<'source>,
) -> Result<Vec<Step<'source>>, String> {
    let mut steps = Vec::new();
    while !expression.is_empty() {
        if steps.len() == MAX_STEPS {
            return Err(LIMIT.into());
        }
        let descendants = expression.starts_with("//");
        expression = if descendants {
            &expression[2..]
        } else {
            expression.strip_prefix('/').unwrap_or(expression)
        };
        let split = expression.find('/').unwrap_or(expression.len());
        let (step, rest) = expression.split_at(split);
        let step = trim(step);
        let step = take(step, "child")
            .and_then(|rest| take(rest, "::"))
            .unwrap_or(step);
        let (name, position) = if let Some((name, predicate)) = step.split_once('[') {
            let digits = trim(predicate.strip_suffix(']').ok_or(UNSUPPORTED)?);
            if digits.is_empty() || !digits.bytes().all(|byte| byte.is_ascii_digit()) {
                return Err(UNSUPPORTED.into());
            }
            (
                name,
                Some(digits.parse::<usize>().map_err(|_| UNSUPPORTED)?),
            )
        } else {
            (step, None)
        };
        steps.push(Step {
            descendants,
            test: NameTest::parse(name, scope)?,
            position,
        });
        expression = rest;
    }
    if steps.is_empty() {
        return Err(UNSUPPORTED.into());
    }
    Ok(steps)
}

fn select_path(
    candidates: &[Element],
    steps: &[Step<'_>],
    rule: &mut Rule,
    remaining: &mut usize,
) -> Result<(), String> {
    let Some((step, rest)) = steps.split_first() else {
        return Ok(());
    };
    let mut position = 0;
    for node in candidates {
        spend(remaining, 1)?;
        if step.test.matches(node) {
            position += 1;
            if step.position.is_none_or(|wanted| wanted == position) {
                if rest.is_empty() {
                    rule.insert(node, remaining)?;
                } else {
                    select_path(&node.children, rest, rule, remaining)?;
                }
            }
        }
        if step.descendants {
            select_path(&node.children, steps, rule, remaining)?;
        }
    }
    Ok(())
}

fn literal(value: &str) -> Result<&str, String> {
    let quote = value
        .chars()
        .next()
        .filter(|value| matches!(value, '\'' | '"'))
        .ok_or(UNSUPPORTED)?;
    value
        .strip_prefix(quote)
        .and_then(|rest| rest.strip_suffix(quote))
        .filter(|value| !value.contains(quote))
        .ok_or_else(|| UNSUPPORTED.into())
}

fn function<'source>(expression: &'source str, name: &str) -> Option<&'source str> {
    take(expression, name)
        .and_then(|rest| take(rest, "("))
        .and_then(|rest| rest.strip_suffix(')'))
        .map(trim)
}

fn ncname(value: &str) -> bool {
    !value.contains(':') && xml_namespaces::validate_qname(QName(value.as_bytes())).is_ok()
}

fn trim(value: &str) -> &str {
    value.trim_matches([' ', '\r', '\n', '\t'])
}

fn take<'source>(expression: &'source str, token: &str) -> Option<&'source str> {
    expression
        .trim_start_matches([' ', '\r', '\n', '\t'])
        .strip_prefix(token)
}

fn spend(remaining: &mut usize, amount: usize) -> Result<(), String> {
    *remaining = remaining.checked_sub(amount).ok_or(LIMIT)?;
    Ok(())
}

fn namespace_at<'source>(
    node: &'source Element,
    target: &Element,
    declaration: &str,
    inherited: Option<&'source str>,
) -> Option<&'source str> {
    let namespace = node
        .attrs
        .get(declaration)
        .map(String::as_str)
        .or(inherited);
    if ptr::eq(node, target) {
        return namespace;
    }
    node.children
        .iter()
        .find_map(|child| namespace_at(child, target, declaration, namespace))
}
