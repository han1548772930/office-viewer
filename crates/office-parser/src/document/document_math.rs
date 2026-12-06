//! Converts native Word equations to single text atoms before Duke reads them.

use std::collections::BTreeMap;
use std::fmt::Write as _;

use office_io_common::chart_xml::Node;
use office_io_common::conditional_format_xml::Element;
use office_io_common::document_math_source;
use office_io_common::document_math_source::MathDisplay;
use office_io_common::document_shape as word;
use serde_json::{Value, json};

pub(crate) fn is_equation(node: &Element) -> bool {
    matches!(
        node.namespace.as_str(),
        document_math_source::OMML_NAMESPACE | document_math_source::STRICT_OMML_NAMESPACE
    ) && matches!(node.name.as_str(), "oMath" | "oMathPara")
}

pub(crate) fn project(
    node: &Element,
    namespaces: &BTreeMap<String, String>,
) -> Result<(Value, Vec<String>), String> {
    let mut retained = node.clone();
    for (key, value) in namespaces {
        if !retained.attrs.contains_key(key) {
            retained.set_attr(key, value);
        }
    }
    let xml = retained.render();
    let math = document_math_source::parse_native_equation(&xml)?;
    let mut conversion = TexSource::default();
    let exact = document_math_source::decode_source(math.clone());
    let (source, display) = if let Some(authored) = exact {
        (authored.latex, authored.display)
    } else {
        conversion.write(&math);
        if conversion.output.trim().is_empty() {
            conversion.output.push_str("\\text{?}");
        }
        let display = if math.name == "oMathPara" {
            MathDisplay::Block
        } else {
            MathDisplay::Inline
        };
        (std::mem::take(&mut conversion.output), display)
    };
    if source.encode_utf16().count() > 65_536 {
        return Err("DOCX_MATH_LIMIT: equation source exceeds the edit budget".into());
    }
    let native = document_math_source::standalone_native_equation(&xml).ok();
    let mut formula = json!({"version": 1, "latex": source, "mode": display.name()});
    if let Some(xml) = native {
        formula["native"] =
            json!({"version": 1, "source": source, "mode": display.name(), "xml": xml});
    } else {
        conversion
            .unsupported
            .insert("retained markup is not safe for direct replay".into());
        formula["native"] = json!({"version": 1, "source": source, "mode": display.name(), "xml": xml, "replayable": false});
    }
    let size = descendants(&math).find_map(|item| {
        (item.name == "sz"
            && matches!(
                item.namespace.as_deref(),
                Some(
                    "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                        | "http://purl.oclc.org/ooxml/wordprocessingml/main"
                )
            ))
        .then(|| item.attrs.get("val")?.parse::<f64>().ok())
        .flatten()
        .filter(|value| value.is_finite() && *value > 0.0)
    });
    if let Some(half_points) = size {
        formula["fontSizePt"] = json!(half_points / 2.0);
    }
    Ok((formula, conversion.unsupported.into_iter().collect()))
}

pub(crate) fn placeholder(mut atom: Element, already_in_word_run: bool) -> Element {
    // A legal Word part can use a prefix different from w.
    if already_in_word_run {
        atom.set_attr("xmlns:w", word::WORD_NS);
        return atom;
    }
    let mut run = Element::prefixed(word::WORD_NS, "w", "r");
    run.set_attr("xmlns:w", word::WORD_NS);
    run.push(atom);
    run
}

fn descendants(root: &Node) -> impl Iterator<Item = &Node> {
    let mut pending = vec![root];
    std::iter::from_fn(move || {
        let next = pending.pop()?;
        pending.extend(next.children.iter().rev());
        Some(next)
    })
}

#[derive(Default)]
struct TexSource {
    output: String,
    unsupported: std::collections::BTreeSet<String>,
    in_equation_array: bool,
}

fn omml(node: &Node) -> bool {
    matches!(
        node.namespace.as_deref(),
        Some(document_math_source::OMML_NAMESPACE | document_math_source::STRICT_OMML_NAMESPACE)
    )
}

fn argument<'a>(node: &'a Node, name: &str) -> Option<&'a Node> {
    node.children
        .iter()
        .find(|child| omml(child) && child.name == name)
}

fn property<'a>(node: &'a Node, name: &str) -> Option<&'a str> {
    let properties = node
        .children
        .iter()
        .find(|child| omml(child) && child.name.ends_with("Pr"))?;
    argument(properties, name)?
        .attrs
        .get("val")
        .map(String::as_str)
}

fn flag(node: &Node, name: &str) -> bool {
    let properties = node
        .children
        .iter()
        .find(|child| omml(child) && child.name.ends_with("Pr"));
    properties
        .and_then(|properties| argument(properties, name))
        .is_some_and(|value| {
            value
                .attrs
                .get("val")
                .is_none_or(|value| matches!(value.as_str(), "1" | "true" | "on"))
        })
}

impl TexSource {
    fn write(&mut self, node: &Node) {
        if self.output.len() > 512 * 1024 {
            return;
        }
        if !omml(node) {
            let word = matches!(
                node.namespace.as_deref(),
                Some(
                    "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                        | "http://purl.oclc.org/ooxml/wordprocessingml/main"
                )
            );
            if word && node.name == "t" {
                self.literal(&node.text);
            }
            return;
        }
        if node.name.ends_with("Pr") {
            return;
        }
        match node.name.as_str() {
            "oMathPara" => {
                let mut equations = node
                    .children
                    .iter()
                    .filter(|child| omml(child) && child.name == "oMath")
                    .peekable();
                if let Some(first) = equations.next() {
                    if equations.peek().is_none() {
                        self.write(first);
                    } else {
                        self.output.push_str("\\begin{gathered}");
                        self.write(first);
                        for equation in equations {
                            self.output.push_str("\\\\");
                            self.write(equation);
                        }
                        self.output.push_str("\\end{gathered}");
                    }
                }
            }
            "oMath" | "e" | "num" | "den" | "sub" | "sup" | "deg" | "lim" | "fName" => {
                self.children(node)
            }
            "box" => {
                if self.in_equation_array && flag(node, "opEmu") && flag(node, "aln") {
                    self.output.push('&');
                }
                self.children(node);
            }
            "r" => self.run(node),
            "t" => self.literal(&node.text),
            "f" => {
                match property(node, "type") {
                    Some("noBar") => self.output.push_str("\\genfrac{}{}{0pt}{}"),
                    Some("lin" | "skw") => {
                        self.group(argument(node, "num"));
                        self.output.push('/');
                        self.group(argument(node, "den"));
                        return;
                    }
                    _ => self.output.push_str("\\frac"),
                }
                self.group(argument(node, "num"));
                self.group(argument(node, "den"));
            }
            "rad" => {
                self.output.push_str("\\sqrt");
                if let Some(degree) = argument(node, "deg")
                    .filter(|degree| !degree.children.is_empty() && !flag(node, "degHide"))
                {
                    self.output.push('[');
                    self.group(Some(degree));
                    self.output.push(']');
                }
                self.group(argument(node, "e"));
            }
            "sSub" | "sSup" | "sSubSup" | "sPre" => {
                let base = argument(node, "e");
                self.group(if node.name == "sPre" { None } else { base });
                self.script('_', argument(node, "sub"));
                self.script('^', argument(node, "sup"));
                if node.name == "sPre" {
                    self.group(base);
                }
            }
            "limLow" | "limUpp" => {
                self.output.push_str(if node.name == "limLow" {
                    "\\underset"
                } else {
                    "\\overset"
                });
                self.group(argument(node, "lim"));
                self.group(argument(node, "e"));
            }
            "acc" | "bar" | "groupChr" => self.accent(node),
            "d" => self.delimited(node),
            "m" | "eqArr" => self.matrix(node),
            "nary" => self.nary(node),
            "phant" => self.phantom(node),
            "borderBox" => self.border_box(node),
            "func" => {
                self.output.push_str("\\operatorname");
                self.group(argument(node, "fName"));
                self.group(argument(node, "e"));
            }
            unsupported => {
                self.unsupported.insert(unsupported.into());
                self.children(node);
            }
        }
    }

    fn children(&mut self, node: &Node) {
        for child in &node.children {
            self.write(child);
        }
    }

    fn group(&mut self, node: Option<&Node>) {
        self.output.push('{');
        if let Some(node) = node {
            let previous = std::mem::replace(&mut self.in_equation_array, false);
            self.write(node);
            self.in_equation_array = previous;
        }
        self.output.push('}');
    }

    fn script(&mut self, mark: char, node: Option<&Node>) {
        if let Some(node) = node.filter(|value| !value.children.is_empty()) {
            self.output.push(mark);
            self.group(Some(node));
        }
    }

    fn run(&mut self, node: &Node) {
        if self.in_equation_array && flag(node, "aln") {
            self.output.push('&');
        }
        let normal = argument(node, "rPr")
            .and_then(|node| argument(node, "nor"))
            .is_some_and(|node| {
                node.attrs
                    .get("val")
                    .is_none_or(|value| !matches!(value.as_str(), "0" | "false" | "off"))
            });
        let font = if normal {
            Some("text")
        } else {
            match (property(node, "scr"), property(node, "sty")) {
                (Some("double-struck"), _) => Some("mathbb"),
                (Some("fraktur"), _) => Some("mathfrak"),
                (Some("script"), _) => Some("mathcal"),
                (Some("sans-serif"), _) => Some("mathsf"),
                (Some("monospace"), _) => Some("mathtt"),
                (_, Some("p")) => Some("mathrm"),
                (_, Some("b" | "bi")) => Some("mathbf"),
                _ => None,
            }
        };
        if let Some(font) = font {
            let _ = write!(self.output, "\\{font}{{");
        }
        self.children(node);
        if font.is_some() {
            self.output.push('}');
        }
    }

    fn accent(&mut self, node: &Node) {
        let bottom = property(node, "pos") == Some("bot");
        let mark = property(node, "chr");
        let name = match (node.name.as_str(), bottom, mark) {
            ("bar", true, _) => "underline",
            ("bar", false, _) => "overline",
            ("groupChr", true, Some("⏟") | None) => "underbrace",
            ("groupChr", false, Some("⏞") | None) => "overbrace",
            (_, _, Some("̂" | "^" | "ˆ")) => "hat",
            (_, _, Some("̃" | "~" | "˜")) => "tilde",
            (_, _, Some("̇" | "˙")) => "dot",
            (_, _, Some("̈" | "¨")) => "ddot",
            (_, _, Some("⃗" | "→")) => "vec",
            (_, _, Some("̆")) => "breve",
            (_, _, Some("̌")) => "check",
            (_, _, Some("́")) => "acute",
            (_, _, Some("̀")) => "grave",
            (_, _, Some("̅" | "¯" | "‾")) => "overline",
            (_, _, None) => "hat",
            (_, _, Some(mark)) => {
                self.output
                    .push_str(if bottom { "\\underset{" } else { "\\overset{" });
                self.literal(mark);
                self.output.push('}');
                self.group(argument(node, "e"));
                return;
            }
        };
        let _ = write!(self.output, "\\{name}");
        self.group(argument(node, "e"));
    }

    fn delimited(&mut self, node: &Node) {
        let start = property(node, "begChr").unwrap_or("(");
        let end = property(node, "endChr").unwrap_or(")");
        let separator = property(node, "sepChr").unwrap_or("|");
        self.output.push_str("\\left");
        self.delimiter(start);
        for (index, arg) in node
            .children
            .iter()
            .filter(|child| omml(child) && child.name == "e")
            .enumerate()
        {
            if index > 0 {
                self.literal(separator);
            }
            self.write(arg);
        }
        self.output.push_str("\\right");
        self.delimiter(end);
    }

    fn delimiter(&mut self, value: &str) {
        let display = match value {
            "" => ".",
            "(" | ")" | "[" | "]" | "|" | "/" => value,
            "{" => "\\{",
            "}" => "\\}",
            "‖" => "\\Vert ",
            "⟨" | "〈" => "\\langle ",
            "⟩" | "〉" => "\\rangle ",
            "⌈" => "\\lceil ",
            "⌉" => "\\rceil ",
            "⌊" => "\\lfloor ",
            "⌋" => "\\rfloor ",
            _ => {
                self.unsupported.insert(format!("delimiter {value:?}"));
                "."
            }
        };
        self.output.push_str(display);
    }

    fn matrix(&mut self, node: &Node) {
        let equation_array = node.name == "eqArr";
        let previous = std::mem::replace(&mut self.in_equation_array, equation_array);
        let environment = if equation_array { "aligned" } else { "matrix" };
        let _ = write!(self.output, "\\begin{{{environment}}}");
        let row_name = if equation_array { "e" } else { "mr" };
        for (index, row) in node
            .children
            .iter()
            .filter(|child| omml(child) && child.name == row_name)
            .enumerate()
        {
            if index > 0 {
                self.output.push_str("\\\\");
            }
            if equation_array {
                self.children(row);
            } else {
                for (index, cell) in row
                    .children
                    .iter()
                    .filter(|child| omml(child) && child.name == "e")
                    .enumerate()
                {
                    if index > 0 {
                        self.output.push('&');
                    }
                    self.children(cell);
                }
            }
        }
        let _ = write!(self.output, "\\end{{{environment}}}");
        self.in_equation_array = previous;
    }

    fn phantom(&mut self, node: &Node) {
        let dimensions = (
            flag(node, "zeroWid"),
            flag(node, "zeroAsc"),
            flag(node, "zeroDesc"),
        );
        if flag(node, "show") {
            if dimensions != (false, false, false) {
                self.unsupported
                    .insert("visible phantom with altered dimensions".into());
            }
        } else {
            match dimensions {
                (true, false, false) => self.output.push_str("\\vphantom"),
                (false, true, true) => self.output.push_str("\\hphantom"),
                (false, false, false) => self.output.push_str("\\phantom"),
                _ => {
                    self.unsupported
                        .insert("phantom with independently altered dimensions".into());
                    self.output.push_str("\\phantom");
                }
            }
        }
        self.group(argument(node, "e"));
    }

    fn border_box(&mut self, node: &Node) {
        let sides = [
            ("hideTop", "top"),
            ("hideBot", "bottom"),
            ("hideLeft", "left"),
            ("hideRight", "right"),
        ];
        let strikes = [
            ("strikeH", "horizontalstrike"),
            ("strikeV", "verticalstrike"),
            ("strikeBLTR", "updiagonalstrike"),
            ("strikeTLBR", "downdiagonalstrike"),
        ];
        let mut notation = sides
            .into_iter()
            .filter_map(|(property, name)| (!flag(node, property)).then_some(name))
            .collect::<Vec<_>>();
        let visible_sides = notation.len();
        let strike_notation = strikes
            .into_iter()
            .filter_map(|(property, name)| flag(node, property).then_some(name))
            .collect::<Vec<_>>();
        match (visible_sides, strike_notation.as_slice()) {
            (4, []) => self.output.push_str("\\boxed"),
            (0, ["updiagonalstrike"]) => self.output.push_str("\\cancel"),
            (0, ["downdiagonalstrike"]) => self.output.push_str("\\bcancel"),
            (0, ["updiagonalstrike", "downdiagonalstrike"]) => self.output.push_str("\\xcancel"),
            (0, []) => {}
            _ => {
                notation.extend(strike_notation);
                let _ = write!(self.output, "\\enclose{{{}}}", notation.join(","));
            }
        }
        self.group(argument(node, "e"));
    }

    fn nary(&mut self, node: &Node) {
        let operator = match property(node, "chr").unwrap_or("∫") {
            "∫" => "\\int",
            "∬" => "\\iint",
            "∭" => "\\iiint",
            "∮" => "\\oint",
            "∑" => "\\sum",
            "∏" => "\\prod",
            "∐" => "\\coprod",
            "⋃" => "\\bigcup",
            "⋂" => "\\bigcap",
            "⋀" => "\\bigwedge",
            "⋁" => "\\bigvee",
            other => {
                self.output.push_str("\\mathop{");
                self.literal(other);
                self.output.push('}');
                ""
            }
        };
        self.output.push_str(operator);
        self.output
            .push_str(if property(node, "limLoc") == Some("subSup") {
                "\\nolimits "
            } else {
                "\\limits "
            });
        if !flag(node, "subHide") {
            self.script('_', argument(node, "sub"));
        }
        if !flag(node, "supHide") {
            self.script('^', argument(node, "sup"));
        }
        self.group(argument(node, "e"));
    }

    fn literal(&mut self, input: &str) {
        for character in input.chars() {
            match character {
                '\\' => self.output.push_str("\\backslash{}"),
                '^' => self.output.push_str("\\textasciicircum{}"),
                '~' => self.output.push_str("\\textasciitilde{}"),
                '\r' | '\n' | '\t' => self.output.push(' '),
                '{' | '}' | '$' | '%' | '#' | '_' | '&' => {
                    self.output.push('\\');
                    self.output.push(character);
                }
                other => self.output.push(other),
            }
        }
    }
}
