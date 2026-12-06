//! Translates MathJax presentation MathML into editable Word OfficeMath.

use std::fmt::Write as _;

use office_io_common::chart_xml;
use office_io_common::chart_xml::Node;
use office_io_common::document_math_source;
use office_io_common::document_math_source::MathDisplay;
use serde_json::Value;

use super::{get, xml_attribute, xml_text};

const MAX_OUTPUT: usize = document_math_source::MAX_EQUATION_BYTES;

/// Resolves the current MathML proof or reuses unchanged imported native XML.
pub(super) fn write_equation(
    formula: &Value,
    color: Option<&str>,
    size: Option<&str>,
) -> Result<String, String> {
    let source = get(formula, "latex")
        .as_str()
        .ok_or("The formula source is missing")?;
    let mode = get(formula, "mode")
        .as_str()
        .ok_or("The formula mode is missing")?;
    let display = MathDisplay::from_name(mode).ok_or("The formula display mode is unknown")?;
    let native = get(formula, "native");
    if get(native, "version").as_u64() == Some(1)
        && get(native, "source").as_str() == Some(source)
        && get(native, "mode").as_str() == Some(mode)
        && get(native, "replayable").as_bool() != Some(false)
    {
        let xml = get(native, "xml")
            .as_str()
            .ok_or("The retained OfficeMath is missing")?;
        return document_math_source::standalone_native_equation(xml);
    }
    let proof = get(formula, "mathml");
    if get(proof, "version").as_u64() != Some(1)
        || get(proof, "engine").as_str() != Some("mathjax")
        || get(proof, "engineVersion").as_str() != Some("4.1.3")
        || get(proof, "source").as_str() != Some(source)
        || get(proof, "mode").as_str() != Some(mode)
    {
        return Err("The formula has no MathML for its current source and display mode".into());
    }
    let xml = get(proof, "xml")
        .as_str()
        .ok_or("The formula's MathML is missing")?;
    if xml.len() > MAX_OUTPUT {
        return Err("The formula's MathML exceeds the native conversion budget".into());
    }
    let root = chart_xml::parse(xml)?;
    if root.name != "math" || !is_mathml(&root) {
        return Err("The formula's MathML has an invalid root".into());
    }
    let mut conversion = OfficeMathWriter {
        output: String::new(),
        color,
        size,
    };
    conversion.write(&root, Variant::default())?;
    document_math_source::wrap_authored_equation(&conversion.output, source, display)
}

fn is_mathml(node: &Node) -> bool {
    node.namespace.as_deref() == Some(document_math_source::MATHML_NAMESPACE)
}

#[derive(Clone, Copy, Default)]
struct Variant<'a> {
    name: Option<&'a str>,
    color: Option<&'a str>,
}

struct OfficeMathWriter<'a> {
    output: String,
    color: Option<&'a str>,
    size: Option<&'a str>,
}

impl OfficeMathWriter<'_> {
    fn write<'a>(&mut self, node: &'a Node, inherited: Variant<'a>) -> Result<(), String> {
        if !is_mathml(node) {
            return Err("A foreign element appears inside the formula's MathML".into());
        }
        let variant = Variant {
            name: node
                .attrs
                .get("mathvariant")
                .map(String::as_str)
                .or(inherited.name),
            color: node
                .attrs
                .get("mathcolor")
                .map(String::as_str)
                .or(inherited.color),
        };
        match node.name.as_str() {
            "math" | "mrow" | "mstyle" => self.children(&node.children, variant)?,
            "mpadded" => {
                if let [phantom] = node.children.as_slice() {
                    if is_mathml(phantom) && phantom.name == "mphantom" {
                        self.phantom(phantom, Some(node), variant)?;
                    } else {
                        self.write(phantom, variant)?;
                    }
                } else {
                    self.children(&node.children, variant)?;
                }
            }
            "semantics" => {
                let content = node
                    .children
                    .first()
                    .ok_or("MathML semantics has no content")?;
                self.write(content, variant)?;
            }
            "mi" | "mn" | "mo" | "mtext" => self.run(node, variant),
            "ms" => {
                let start = node.attrs.get("lquote").map_or("\"", String::as_str);
                let end = node.attrs.get("rquote").map_or("\"", String::as_str);
                self.text_run(&format!("{start}{}{end}", node.text), variant, true);
            }
            "mspace" => {
                let width = node.attrs.get("width").map(String::as_str);
                if let Some(space) = space_character(width) {
                    self.text_run(space, variant, true);
                }
            }
            "mfrac" => self.fraction(node, variant)?,
            "msqrt" | "mroot" => self.radical(node, variant)?,
            "msub" => self.arguments(node, "sSub", &["e", "sub"], variant)?,
            "msup" => self.arguments(node, "sSup", &["e", "sup"], variant)?,
            "msubsup" => self.arguments(node, "sSubSup", &["e", "sub", "sup"], variant)?,
            "munder" | "mover" | "munderover" => self.limits(node, variant)?,
            "mmultiscripts" => self.scripts(node, variant)?,
            "mfenced" => self.delimiter(node, variant)?,
            "mtable" => self.matrix(node, variant)?,
            "mphantom" => self.phantom(node, None, variant)?,
            "menclose" => self.enclosure(node, variant)?,
            unsupported => {
                return Err(format!(
                    "Unsupported OfficeMath conversion for MathML {unsupported}"
                ));
            }
        }
        if self.output.len() > MAX_OUTPUT {
            return Err("The OfficeMath output exceeds the conversion budget".into());
        }
        Ok(())
    }

    fn children<'a>(&mut self, children: &'a [Node], variant: Variant<'a>) -> Result<(), String> {
        for child in children {
            self.write(child, variant)?;
        }
        Ok(())
    }

    fn push(&mut self, xml: &str) {
        self.output.push_str(xml);
    }

    fn open(&mut self, name: &str) {
        let _ = write!(self.output, "<m:{name}>");
    }

    fn close(&mut self, name: &str) {
        let _ = write!(self.output, "</m:{name}>");
    }

    fn property(&mut self, name: &str, value: &str) {
        let _ = write!(
            self.output,
            "<m:{name} m:val=\"{}\"/>",
            xml_attribute(value)
        );
    }

    fn argument<'a>(
        &mut self,
        tag: &str,
        child: &'a Node,
        variant: Variant<'a>,
    ) -> Result<(), String> {
        self.open(tag);
        self.write(child, variant)?;
        self.close(tag);
        Ok(())
    }

    fn arguments<'a>(
        &mut self,
        node: &'a Node,
        shape: &str,
        tags: &[&str],
        variant: Variant<'a>,
    ) -> Result<(), String> {
        if node.children.len() != tags.len() {
            return Err(format!("Invalid argument count for MathML {}", node.name));
        }
        self.open(shape);
        for (child, tag) in node.children.iter().zip(tags) {
            self.argument(tag, child, variant)?;
        }
        self.close(shape);
        Ok(())
    }

    fn run(&mut self, node: &Node, variant: Variant<'_>) {
        let variant = if node.name == "mi" && node.text.chars().count() == 1 {
            variant
        } else {
            Variant {
                name: variant.name.or(Some("normal")),
                ..variant
            }
        };
        self.text_run(&node.text, variant, node.name == "mtext");
    }

    fn text_run(&mut self, text: &str, variant: Variant<'_>, normal: bool) {
        if text.is_empty() {
            return;
        }
        let (script, style) = math_style(variant.name);
        self.push("<m:r>");
        if normal || script.is_some() || style.is_some() {
            self.push("<m:rPr>");
            if normal {
                self.push("<m:nor/>");
            }
            if let Some(script) = script {
                self.property("scr", script);
            }
            if let Some(style) = style {
                self.property("sty", style);
            }
            self.push("</m:rPr>");
        }
        let explicit_color = variant.color.and_then(math_color);
        let color = explicit_color.as_deref().or(self.color);
        if color.is_some() || self.size.is_some() {
            self.push("<w:rPr>");
            for (name, value) in [("color", color), ("sz", self.size)] {
                if let Some(value) = value {
                    let _ = write!(
                        self.output,
                        "<w:{name} w:val=\"{}\"/>",
                        xml_attribute(value)
                    );
                }
            }
            self.push("</w:rPr>");
        }
        let _ = write!(
            self.output,
            "<m:t xml:space=\"preserve\">{}</m:t></m:r>",
            xml_text(text)
        );
    }

    fn fraction<'a>(&mut self, node: &'a Node, variant: Variant<'a>) -> Result<(), String> {
        let [num, den] = node.children.as_slice() else {
            return Err("MathML fraction does not have two arguments".into());
        };
        self.push("<m:f><m:fPr>");
        let no_bar = node
            .attrs
            .get("linethickness")
            .is_some_and(|value| matches!(value.as_str(), "0" | "0px"));
        let kind = if no_bar {
            "noBar"
        } else if enabled(node, "bevelled") {
            "skw"
        } else {
            "bar"
        };
        self.property("type", kind);
        self.push("</m:fPr>");
        self.argument("num", num, variant)?;
        self.argument("den", den, variant)?;
        self.close("f");
        Ok(())
    }

    fn radical<'a>(&mut self, node: &'a Node, variant: Variant<'a>) -> Result<(), String> {
        let square = node.name == "msqrt";
        self.push("<m:rad>");
        if square {
            self.push("<m:radPr><m:degHide m:val=\"1\"/></m:radPr><m:deg/><m:e>");
            self.children(&node.children, variant)?;
            self.close("e");
        } else {
            let [radicand, index] = node.children.as_slice() else {
                return Err("MathML root does not have two arguments".into());
            };
            self.argument("deg", index, variant)?;
            self.argument("e", radicand, variant)?;
        }
        self.close("rad");
        Ok(())
    }

    fn limits<'a>(&mut self, node: &'a Node, variant: Variant<'a>) -> Result<(), String> {
        let (base, under, over) = match (node.name.as_str(), node.children.as_slice()) {
            ("munder", [base, under]) => (base, Some(under), None),
            ("mover", [base, over]) => (base, None, Some(over)),
            ("munderover", [base, under, over]) => (base, Some(under), Some(over)),
            _ => return Err("MathML limit arguments are invalid".into()),
        };
        if base.name == "mo"
            && base.text.chars().count() == 1
            && "∫∬∭∮∯∰∑∏∐⋃⋂⋁⋀⨀⨁⨂".contains(base.text.as_str())
        {
            self.push("<m:nary><m:naryPr>");
            self.property("chr", &base.text);
            self.property("limLoc", "undOvr");
            if under.is_none() {
                self.property("subHide", "1");
            }
            if over.is_none() {
                self.property("supHide", "1");
            }
            self.push("</m:naryPr>");
            self.optional_argument("sub", under, variant)?;
            self.optional_argument("sup", over, variant)?;
            self.push("<m:e/></m:nary>");
            return Ok(());
        }
        if let Some(mark) =
            over.filter(|mark| under.is_none() && mark.name == "mo" && enabled(node, "accent"))
        {
            self.push("<m:acc><m:accPr>");
            self.property("chr", combining_accent(&mark.text));
            self.push("</m:accPr>");
            self.argument("e", base, variant)?;
            self.close("acc");
            return Ok(());
        }
        if let Some(over) = over {
            self.push("<m:limUpp><m:e>");
            self.lower_limit(base, under, variant)?;
            self.close("e");
            self.argument("lim", over, variant)?;
            self.close("limUpp");
        } else {
            self.lower_limit(base, under, variant)?;
        }
        Ok(())
    }

    fn lower_limit<'a>(
        &mut self,
        base: &'a Node,
        under: Option<&'a Node>,
        variant: Variant<'a>,
    ) -> Result<(), String> {
        if let Some(under) = under {
            self.open("limLow");
            self.argument("e", base, variant)?;
            self.argument("lim", under, variant)?;
            self.close("limLow");
        } else {
            self.write(base, variant)?;
        }
        Ok(())
    }

    fn optional_argument<'a>(
        &mut self,
        tag: &str,
        child: Option<&'a Node>,
        variant: Variant<'a>,
    ) -> Result<(), String> {
        if let Some(child) = child.filter(|child| child.name != "none") {
            self.argument(tag, child, variant)
        } else {
            let _ = write!(self.output, "<m:{tag}/>");
            Ok(())
        }
    }

    fn scripts<'a>(&mut self, node: &'a Node, variant: Variant<'a>) -> Result<(), String> {
        let (base, rest) = node
            .children
            .split_first()
            .ok_or("MathML multiscript has no base")?;
        let pre_at = rest
            .iter()
            .position(|node| is_mathml(node) && node.name == "mprescripts");
        let post = &rest[..pre_at.unwrap_or(rest.len())];
        let pre = pre_at.map_or(&rest[rest.len()..], |index| &rest[index + 1..]);
        if !matches!(pre.len(), 0 | 2) || !matches!(post.len(), 0 | 2) {
            return Err("OfficeMath supports one pre- and post-script pair on each base".into());
        }
        if !post.is_empty() {
            self.push("<m:sSubSup><m:e>");
        }
        if let [sub, sup] = pre {
            self.open("sPre");
            self.optional_argument("sub", Some(sub), variant)?;
            self.optional_argument("sup", Some(sup), variant)?;
            self.argument("e", base, variant)?;
            self.close("sPre");
        } else {
            self.write(base, variant)?;
        }
        if let [sub, sup] = post {
            self.close("e");
            self.optional_argument("sub", Some(sub), variant)?;
            self.optional_argument("sup", Some(sup), variant)?;
            self.close("sSubSup");
        }
        Ok(())
    }

    fn delimiter<'a>(&mut self, node: &'a Node, variant: Variant<'a>) -> Result<(), String> {
        let open = node.attrs.get("open").map_or("(", String::as_str);
        let close = node.attrs.get("close").map_or(")", String::as_str);
        let separators = node.attrs.get("separators").map_or(",", String::as_str);
        if separators.trim().chars().count() > 1 {
            return Err("OfficeMath delimiter groups require one separator".into());
        }
        self.push("<m:d><m:dPr>");
        self.property("begChr", open);
        self.property("sepChr", separators.trim());
        self.property("endChr", close);
        self.push("</m:dPr>");
        for child in &node.children {
            self.argument("e", child, variant)?;
        }
        self.close("d");
        Ok(())
    }

    fn matrix<'a>(&mut self, node: &'a Node, variant: Variant<'a>) -> Result<(), String> {
        if node.children.iter().any(|row| {
            !is_mathml(row)
                || !matches!(row.name.as_str(), "mtr" | "mlabeledtr")
                || row.name == "mlabeledtr" && row.children.is_empty()
        }) {
            return Err("OfficeMath matrix needs a valid MathML table row".into());
        }
        let has_labels = node.children.iter().any(|row| row.name == "mlabeledtr");
        let data_columns = node
            .children
            .iter()
            .map(|row| row.children.len() - usize::from(row.name == "mlabeledtr"))
            .max()
            .unwrap_or(0);
        let columns = data_columns + usize::from(has_labels);
        if columns == 0 || columns > 64 || node.children.len() > 256 {
            return Err("OfficeMath matrix dimensions exceed the native conversion budget".into());
        }
        let labels_left = node
            .attrs
            .get("side")
            .is_some_and(|side| side.starts_with("left"));
        let label_column = has_labels.then_some(if labels_left { 0 } else { data_columns });
        self.push("<m:m><m:mPr><m:mcs>");
        let alignments = node
            .attrs
            .get("columnalign")
            .map(String::as_str)
            .unwrap_or("center");
        let mut values = alignments.split_whitespace();
        let mut alignment = "center";
        for column in 0..columns {
            let column_alignment = if label_column == Some(column) {
                if labels_left { "left" } else { "right" }
            } else {
                alignment = values.next().unwrap_or(alignment);
                alignment
            };
            self.push("<m:mc><m:mcPr>");
            self.property(
                "mcJc",
                if matches!(column_alignment, "left" | "right") {
                    column_alignment
                } else {
                    "center"
                },
            );
            self.push("</m:mcPr></m:mc>");
        }
        self.push("</m:mcs></m:mPr>");
        for row in &node.children {
            let label = (row.name == "mlabeledtr").then(|| &row.children[0]);
            let mut cells = row.children.iter().skip(usize::from(label.is_some()));
            self.open("mr");
            for column in 0..columns {
                let cell = if label_column == Some(column) {
                    label
                } else {
                    cells.next()
                };
                let Some(cell) = cell else {
                    self.push("<m:e/>");
                    continue;
                };
                if !is_mathml(cell) || cell.name != "mtd" {
                    return Err("OfficeMath matrix needs an ordinary MathML table cell".into());
                }
                self.open("e");
                self.children(&cell.children, variant)?;
                self.close("e");
            }
            self.close("mr");
        }
        self.close("m");
        Ok(())
    }

    fn phantom<'a>(
        &mut self,
        node: &'a Node,
        padding: Option<&Node>,
        variant: Variant<'a>,
    ) -> Result<(), String> {
        self.push("<m:phant><m:phantPr><m:show m:val=\"0\"/>");
        if let Some(padding) = padding {
            for (dimension, property) in [
                ("width", "zeroWid"),
                ("height", "zeroAsc"),
                ("depth", "zeroDesc"),
            ] {
                if padding
                    .attrs
                    .get(dimension)
                    .is_some_and(|value| zero_mathml_length(value))
                {
                    self.property(property, "1");
                }
            }
        }
        self.push("</m:phantPr><m:e>");
        self.children(&node.children, variant)?;
        self.push("</m:e></m:phant>");
        Ok(())
    }

    fn enclosure<'a>(&mut self, node: &'a Node, variant: Variant<'a>) -> Result<(), String> {
        let value = node.attrs.get("notation").map_or("longdiv", String::as_str);
        let parts = value.split_whitespace().collect::<Vec<_>>();
        if parts.iter().any(|part| {
            !matches!(
                *part,
                "box"
                    | "top"
                    | "bottom"
                    | "left"
                    | "right"
                    | "horizontalstrike"
                    | "verticalstrike"
                    | "updiagonalstrike"
                    | "downdiagonalstrike"
            )
        }) {
            return Err(format!("Unsupported OfficeMath enclosure notation {value}"));
        }
        self.push("<m:borderBox><m:borderBoxPr>");
        if !parts.contains(&"box") {
            for (name, property) in [
                ("top", "hideTop"),
                ("bottom", "hideBot"),
                ("left", "hideLeft"),
                ("right", "hideRight"),
            ] {
                if !parts.contains(&name) {
                    self.property(property, "1");
                }
            }
        }
        for (name, property) in [
            ("horizontalstrike", "strikeH"),
            ("verticalstrike", "strikeV"),
            ("updiagonalstrike", "strikeBLTR"),
            ("downdiagonalstrike", "strikeTLBR"),
        ] {
            if parts.contains(&name) {
                self.property(property, "1");
            }
        }
        self.push("</m:borderBoxPr><m:e>");
        self.children(&node.children, variant)?;
        self.push("</m:e></m:borderBox>");
        Ok(())
    }
}

fn zero_mathml_length(value: &str) -> bool {
    let value = value.trim();
    !value.starts_with(['+', '-'])
        && value
            .trim_end_matches(|ch: char| ch.is_ascii_alphabetic() || ch == '%')
            .parse::<f64>()
            .is_ok_and(|value| value == 0.0)
}

fn enabled(node: &Node, property: &str) -> bool {
    node.attrs
        .get(property)
        .is_some_and(|value| matches!(value.as_str(), "true" | "1"))
}

fn math_style(value: Option<&str>) -> (Option<&str>, Option<&str>) {
    match value {
        Some("normal") => (None, Some("p")),
        Some("bold") => (None, Some("b")),
        Some("italic") => (None, Some("i")),
        Some("bold-italic") => (None, Some("bi")),
        Some("double-struck") => (Some("double-struck"), Some("p")),
        Some("fraktur") => (Some("fraktur"), Some("p")),
        Some("bold-fraktur") => (Some("fraktur"), Some("b")),
        Some("script") => (Some("script"), Some("p")),
        Some("bold-script") => (Some("script"), Some("b")),
        Some("sans-serif") => (Some("sans-serif"), Some("p")),
        Some("bold-sans-serif") => (Some("sans-serif"), Some("b")),
        Some("sans-serif-italic") => (Some("sans-serif"), Some("i")),
        Some("sans-serif-bold-italic") => (Some("sans-serif"), Some("bi")),
        Some("monospace") => (Some("monospace"), Some("p")),
        _ => (None, None),
    }
}

fn math_color(value: &str) -> Option<String> {
    let color = value.strip_prefix('#')?;
    match color.len() {
        6 if color.bytes().all(|char| char.is_ascii_hexdigit()) => Some(color.to_ascii_uppercase()),
        3 if color.bytes().all(|char| char.is_ascii_hexdigit()) => {
            let mut expanded = String::new();
            for char in color.chars().map(|char| char.to_ascii_uppercase()) {
                expanded.push(char);
                expanded.push(char);
            }
            Some(expanded)
        }
        _ => None,
    }
}

fn space_character(width: Option<&str>) -> Option<&'static str> {
    let width = width?.strip_suffix("em")?.parse::<f64>().ok()?;
    if width >= 2.0 {
        Some("\u{2003}\u{2003}")
    } else if width >= 0.75 {
        Some("\u{2003}")
    } else if width >= 0.4 {
        Some("\u{2002}")
    } else if width > 0.0 {
        Some("\u{2009}")
    } else {
        None
    }
}

fn combining_accent(value: &str) -> &str {
    match value {
        "^" | "ˆ" => "\u{0302}",
        "~" | "˜" => "\u{0303}",
        "¯" | "‾" => "\u{0305}",
        "→" => "\u{20d7}",
        "˙" => "\u{0307}",
        "¨" => "\u{0308}",
        other => other,
    }
}
