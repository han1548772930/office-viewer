//! WPS textbox paint uses Office 2010 WordML instead of DrawingML run paint.
//! Conversion follows MS-DOCX CT_FillTextEffect and
//! ASCOfficeDrawingConverter.cpp's ConvertWordArtShape.

use crate::conditional_format_xml::Element;
use crate::drawingml_color::WORD14_NS;
use crate::sheet_shape::{MAIN_NS, native};

/// Convert a Word text fill to a DrawingML run fill. ONLYOFFICE also emits
/// DrawingML colors inside the WordML wrapper, so recognize both namespaces.
pub fn drawing_fill(effect: &Element) -> Option<Element> {
    if !effect.is(WORD14_NS, "textFill") {
        return None;
    }
    match effect.children.as_slice() {
        [] => {
            let mut fill = Element::prefixed(MAIN_NS, "a", "solidFill");
            let mut color = Element::prefixed(MAIN_NS, "a", "srgbClr");
            color.set_attr("val", "000000");
            fill.push(color);
            Some(fill)
        }
        [fill] if is_fill(&fill.name) => convert(fill, false),
        _ => None,
    }
}

/// Convert a DrawingML run fill supported by Word's native text fill schema.
pub fn word_fill(fill: &Element) -> Option<Element> {
    if !native::main(fill, &fill.name) || !is_fill(&fill.name) {
        return None;
    }
    let mut effect = Element::prefixed(WORD14_NS, "w14", "textFill");
    effect.push(convert(fill, true)?);
    Some(effect)
}

/// Convert a Word text outline to the DrawingML character outline.
pub fn drawing_outline(effect: &Element) -> Option<Element> {
    if !effect.is(WORD14_NS, "textOutline") {
        return None;
    }
    let mut result = convert(effect, false)?;
    if result.attribute_ns("", "w").is_none() {
        result.set_attr("w", "0");
    }
    Some(result)
}

/// Convert a DrawingML character outline to Word's text outline.
pub fn word_outline(line: &Element) -> Option<Element> {
    native::main(line, "ln")
        .then(|| convert(line, true))
        .flatten()
}

fn is_fill(name: &str) -> bool {
    matches!(name, "noFill" | "solidFill" | "gradFill")
}

fn convert(node: &Element, to_word: bool) -> Option<Element> {
    if node.namespace != WORD14_NS && !native::main(node, &node.name) {
        return None;
    }
    let attributes: &[&str] = match node.name.as_str() {
        "noFill" | "solidFill" | "gsLst" | "round" | "bevel" => &[],
        "textOutline" | "ln" => &["w", "cap", "cmpd", "algn"],
        "gradFill" => &["rotWithShape", "flip"],
        "gs" => &["pos"],
        "srgbClr" | "schemeClr" | "alpha" | "alphaMod" | "alphaOff" | "tint" | "shade" | "hue"
        | "hueMod" | "hueOff" | "sat" | "satMod" | "satOff" | "lum" | "lumMod" | "lumOff" => {
            &["val"]
        }
        "lin" => &["ang", "scaled"],
        "prstDash" => &["val"],
        "miter" => &["lim"],
        "path" => &["path"],
        "fillToRect" | "tileRect" => &["l", "t", "r", "b"],
        _ => return None,
    };
    if to_word && node.name == "gsLst" && !(2..=10).contains(&node.children.len()) {
        return None;
    }
    let attributes = if to_word && node.name == "gradFill" {
        &[]
    } else {
        attributes
    };
    let (namespace, prefix) = if to_word {
        (WORD14_NS, "w14")
    } else {
        (MAIN_NS, "a")
    };
    let name = match (to_word, node.name.as_str()) {
        (true, "ln") => "textOutline",
        (false, "textOutline") => "ln",
        (_, name) => name,
    };
    let mut result = Element::prefixed(namespace, prefix, name);
    for name in attributes {
        let Some(value) = node
            .attribute_ns(WORD14_NS, name)
            .or_else(|| node.attribute_ns("", name))
        else {
            continue;
        };
        if to_word {
            result.set_attr_ns(namespace, &format!("{prefix}:{name}"), value);
        } else {
            result.set_attr(name, value);
        }
    }
    for child in &node.children {
        if to_word
            && (node.name == "gradFill" && native::main(child, "tileRect")
                || node.name == "ln"
                    && ["headEnd", "tailEnd"]
                        .iter()
                        .any(|name| native::main(child, name)))
        {
            continue;
        }
        result.push(convert(child, to_word)?);
    }
    Some(result)
}
