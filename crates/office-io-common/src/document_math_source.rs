//! Native OfficeMath and the editable source associated with generated equations.

use base64::Engine as _;
use base64::engine::general_purpose::STANDARD;

use crate::chart_xml;
use crate::chart_xml::Node;

pub const MATHML_NAMESPACE: &str = "http://www.w3.org/1998/Math/MathML";
pub const OMML_NAMESPACE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/math";
pub const STRICT_OMML_NAMESPACE: &str = "http://purl.oclc.org/ooxml/officeDocument/math";
pub const MAX_EQUATION_BYTES: usize = 1024 * 1024;
const WORD_NAMESPACE: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const STRICT_WORD_NAMESPACE: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";
const MC_NAMESPACE: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const SOURCE_NAMESPACE: &str = "urn:office-viewer:document-math:1";
const MAX_SOURCE_UNITS: usize = 65_536;

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum MathDisplay {
    Inline,
    Block,
}

impl MathDisplay {
    pub fn from_name(name: &str) -> Option<Self> {
        match name {
            "inline" => Some(Self::Inline),
            "block" => Some(Self::Block),
            _ => None,
        }
    }

    pub fn name(self) -> &'static str {
        match self {
            Self::Inline => "inline",
            Self::Block => "block",
        }
    }
}

#[derive(Debug)]
#[non_exhaustive]
pub struct AuthoredMathSource {
    pub latex: String,
    pub display: MathDisplay,
}

fn office_math(node: &Node) -> bool {
    matches!(
        node.namespace.as_deref(),
        Some(OMML_NAMESPACE | STRICT_OMML_NAMESPACE)
    )
}

fn source_annotation(node: &Node) -> bool {
    node.namespace.as_deref() == Some(SOURCE_NAMESPACE) && node.name == "tex"
}

fn native_fingerprint(mut equation: Node) -> String {
    equation.children.retain(|child| !source_annotation(child));
    if let Some(attributes) = equation.expanded_attrs.get_mut(MC_NAMESPACE) {
        attributes.remove("Ignorable");
        attributes.remove("PreserveElements");
    }
    chart_xml::signature(&equation)
}

/// Parses one bounded native math element. Duke paragraph fragments can inherit
/// the standard `m` and `w` bindings from their owning part.
pub fn parse_native_equation(xml: &str) -> Result<Node, String> {
    if xml.len() > MAX_EQUATION_BYTES {
        return Err("OfficeMath exceeds the equation XML budget".into());
    }
    let wrapped =
        format!("<root xmlns:m=\"{OMML_NAMESPACE}\" xmlns:w=\"{WORD_NAMESPACE}\">{xml}</root>");
    let mut root = chart_xml::parse(&wrapped)?;
    if root.children.len() != 1 || !root.text.trim().is_empty() {
        return Err("OfficeMath source must contain exactly one equation".into());
    }
    let equation = root.children.remove(0);
    if !office_math(&equation) || !matches!(equation.name.as_str(), "oMath" | "oMathPara") {
        return Err("OfficeMath source has an invalid root".into());
    }
    Ok(equation)
}

/// Returns the original TeX only when it still belongs to the current equation.
pub fn decode_source(mut equation: Node) -> Option<AuthoredMathSource> {
    let block = equation.name == "oMathPara";
    if block {
        let index = equation
            .children
            .iter()
            .position(|node| office_math(node) && node.name == "oMath")?;
        if equation
            .children
            .iter()
            .skip(index + 1)
            .any(|node| office_math(node) && node.name == "oMath")
        {
            return None;
        }
        equation = equation.children.remove(index);
    }
    let mut properties = equation
        .children
        .iter()
        .filter(|child| source_annotation(child));
    let source = properties.next()?;
    if properties.next().is_some()
        || !source.children.is_empty()
        || source.text.len() > 4 * MAX_SOURCE_UNITS
    {
        return None;
    }
    MathDisplay::from_name(source.attrs.get("mode")?)?;
    let display = if block {
        MathDisplay::Block
    } else {
        MathDisplay::Inline
    };
    let decoded = STANDARD.decode(&source.text).ok()?;
    let latex = String::from_utf8(decoded).ok()?;
    if latex.trim().is_empty() || latex.encode_utf16().count() > MAX_SOURCE_UNITS {
        return None;
    }
    let expected = source.attrs.get("nativeSignature")?.clone();
    (native_fingerprint(equation) == expected).then_some(AuthoredMathSource { latex, display })
}

/// Produces editable OOXML with an ignorable annotation for exact TeX recovery.
pub fn wrap_authored_equation(
    body: &str,
    latex: &str,
    display: MathDisplay,
) -> Result<String, String> {
    if latex.trim().is_empty() || latex.encode_utf16().count() > MAX_SOURCE_UNITS {
        return Err("Invalid or oversized TeX source".into());
    }
    let inner = format!("<m:oMath xmlns:m=\"{OMML_NAMESPACE}\">{body}</m:oMath>");
    let native_signature = native_fingerprint(parse_native_equation(&inner)?);
    let source = STANDARD.encode(latex.as_bytes());
    let mode = display.name();
    let math = format!(
        "<m:oMath xmlns:m=\"{OMML_NAMESPACE}\" xmlns:mc=\"{MC_NAMESPACE}\" \
         xmlns:ovm=\"{SOURCE_NAMESPACE}\" mc:Ignorable=\"ovm\" mc:PreserveElements=\"ovm:tex\">\
         <ovm:tex mode=\"{mode}\" nativeSignature=\"{native_signature}\">{source}</ovm:tex>\
         {body}</m:oMath>"
    );
    let xml = match display {
        MathDisplay::Inline => math,
        MathDisplay::Block => format!(
            "<m:oMathPara xmlns:m=\"{OMML_NAMESPACE}\">\
             <m:oMathParaPr><m:jc m:val=\"center\"/></m:oMathParaPr>{math}</m:oMathPara>"
        ),
    };
    if xml.len() > MAX_EQUATION_BYTES {
        return Err("The OfficeMath output exceeds the equation XML budget".into());
    }
    Ok(xml)
}

/// Closes the two standard namespaces used by Duke's canonical math fragments.
/// Other namespaces must already be declared on the original fragment.
pub fn standalone_native_equation(xml: &str) -> Result<String, String> {
    let equation = parse_native_equation(xml)?;
    let mut pending = vec![(&equation, false)];
    while let Some((node, in_run_properties)) = pending.pop() {
        let word = matches!(
            node.namespace.as_deref(),
            Some(WORD_NAMESPACE | STRICT_WORD_NAMESPACE)
        );
        let run_properties = in_run_properties || word && node.name == "rPr";
        let allowed = office_math(node)
            || word && (run_properties || matches!(node.name.as_str(), "r" | "t" | "br" | "cr"))
            || source_annotation(node);
        if !allowed
            || node.expanded_attrs.keys().any(|namespace| {
                !matches!(
                    namespace.as_str(),
                    "" | OMML_NAMESPACE
                        | STRICT_OMML_NAMESPACE
                        | WORD_NAMESPACE
                        | STRICT_WORD_NAMESPACE
                        | MC_NAMESPACE
                        | "http://www.w3.org/XML/1998/namespace"
                )
            })
        {
            return Err("OfficeMath contains a relationship or a non-math element".into());
        }
        pending.extend(node.children.iter().map(|child| (child, run_properties)));
    }
    let source = xml.trim();
    let mut reader = quick_xml::Reader::from_str(source);
    let start = reader.read_event().map_err(|error| error.to_string())?;
    let quick_xml::events::Event::Start(start) = start else {
        return Err("OfficeMath markup has no nonempty root element".into());
    };
    let has_prefix = |name: &[u8]| {
        start
            .attributes()
            .flatten()
            .any(|attr| attr.key.as_ref().as_bytes() == name)
    };
    let mut output = String::with_capacity(source.len() + 150);
    let name_end = 1 + start.name().as_ref().as_bytes().len();
    output.push_str(&source[..name_end]);
    if !has_prefix(b"xmlns:m") {
        output.push_str(&format!(" xmlns:m=\"{OMML_NAMESPACE}\""));
    }
    if !has_prefix(b"xmlns:w") {
        output.push_str(&format!(" xmlns:w=\"{WORD_NAMESPACE}\""));
    }
    output.push_str(&source[name_end..]);
    Ok(output)
}

#[cfg(test)]
mod tests {
    use super::{MathDisplay, decode_source, parse_native_equation, wrap_authored_equation};

    #[test]
    fn authored_source_keeps_whitespace_and_is_bound_to_native_content() {
        let latex = " \r\n\\frac{a}{b}\t ";
        let xml = wrap_authored_equation("<m:r><m:t>A</m:t></m:r>", latex, MathDisplay::Block)
            .expect("valid authored equation");
        let source = decode_source(parse_native_equation(&xml).expect("native XML"))
            .expect("unchanged authored source");
        assert_eq!(source.latex, latex, "the editor needs exact authored UTF-8");
        assert_eq!(
            source.display,
            MathDisplay::Block,
            "display metadata must survive"
        );
        let edited = xml.replace(">A</m:t>", ">Z</m:t>");
        assert!(
            decode_source(parse_native_equation(&edited).expect("edited native XML")).is_none(),
            "a native edit invalidates the original TeX"
        );
    }
}
