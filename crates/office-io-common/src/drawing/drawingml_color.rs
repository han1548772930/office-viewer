//! Ordered DrawingML color transforms shared by Office drawing importers.
//! The caller owns the theme/color map; resolving paint never rewrites its XML.
use crate::{chart_color, chart_xml::{self, Node}};

pub const STRICT_DRAWING_NS: &str = "http://purl.oclc.org/ooxml/drawingml/main";
pub const WORD14_NS: &str = "http://schemas.microsoft.com/office/word/2010/wordml";
const MAX_TRANSFORMS: usize = 64;
const TURN: f64 = 21_600_000.0;

fn fail(detail: &str) -> String { format!("DRAWINGML_COLOR_INVALID: {detail}") }
pub fn is_paint(node: &Node, name: &str) -> bool {
    node.name == name && matches!(node.namespace.as_deref(), Some(chart_xml::DRAWING_NS | STRICT_DRAWING_NS | WORD14_NS))
}
fn attribute<'a>(node: &'a Node, name: &str) -> Result<&'a str, String> {
    let plain = node.attribute_ns("", name);
    let word = (node.namespace.as_deref() == Some(WORD14_NS)).then(|| node.attribute_ns(WORD14_NS, name)).flatten();
    match (plain, word) {
        (Some(left), Some(right)) if left != right => Err(fail("ambiguous color attribute")),
        (Some(value), _) | (_, Some(value)) => Ok(value), _ => Err(fail("missing color attribute")),
    }
}
fn number(value: &str) -> Result<f64, String> {
    value.parse::<f64>().ok().filter(|value| value.is_finite() && value.abs() <= i32::MAX as f64)
        .ok_or_else(|| fail("invalid transform number"))
}
fn percent(node: &Node, name: &str) -> Result<f64, String> {
    let value = attribute(node, name)?;
    if let Some(value) = value.strip_suffix('%') { Ok(number(value)? / 100.0) }
    else { Ok(number(value)? / 100_000.0) }
}
fn fixed_percent(node: &Node, name: &str) -> Result<f64, String> {
    let value = percent(node, name)?;
    if !(0.0..=1.0).contains(&value) { return Err(fail("fixed percentage outside 0..100%")); }
    Ok(value)
}
fn rgb(value: &str) -> Result<[f64; 3], String> {
    if value.len() != 6 || !value.bytes().all(|value| value.is_ascii_hexdigit()) { return Err(fail("invalid sRGB value")); }
    let mut channels = [0.0; 3];
    for (index, channel) in channels.iter_mut().enumerate() {
        *channel = f64::from(u8::from_str_radix(&value[index*2..index*2+2],16).map_err(|_| fail("invalid sRGB channel"))?) / 255.0;
    }
    Ok(channels)
}
fn encode(channels: [f64; 3]) -> String {
    format!("#{:02x}{:02x}{:02x}", (channels[0].clamp(0.0,1.0)*255.0).round() as u8,
        (channels[1].clamp(0.0,1.0)*255.0).round() as u8, (channels[2].clamp(0.0,1.0)*255.0).round() as u8)
}
fn hsl(channels: [f64; 3]) -> [f64; 3] {
    let maximum = channels.iter().copied().fold(f64::NEG_INFINITY, f64::max);
    let minimum = channels.iter().copied().fold(f64::INFINITY, f64::min);
    let lightness = (maximum+minimum)/2.0; let chroma = maximum-minimum;
    if chroma == 0.0 { return [0.0,0.0,lightness]; }
    let saturation = chroma/(1.0-(2.0*lightness-1.0).abs());
    let hue = if maximum == channels[0] { ((channels[1]-channels[2])/chroma).rem_euclid(6.0) }
        else if maximum == channels[1] { (channels[2]-channels[0])/chroma+2.0 }
        else { (channels[0]-channels[1])/chroma+4.0 };
    [hue/6.0,saturation,lightness]
}
fn from_hsl(value: [f64; 3]) -> [f64; 3] {
    let hue = value[0].rem_euclid(1.0)*6.0; let saturation = value[1].clamp(0.0,1.0); let lightness = value[2].clamp(0.0,1.0);
    let chroma = (1.0-(2.0*lightness-1.0).abs())*saturation;
    let x = chroma*(1.0-(hue.rem_euclid(2.0)-1.0).abs());
    let base = if hue < 1.0 { [chroma,x,0.0] } else if hue < 2.0 { [x,chroma,0.0] }
        else if hue < 3.0 { [0.0,chroma,x] } else if hue < 4.0 { [0.0,x,chroma] }
        else if hue < 5.0 { [x,0.0,chroma] } else { [chroma,0.0,x] };
    base.map(|channel| channel+lightness-chroma/2.0)
}
fn gamma(value: f64) -> f64 {
    if value <= 0.003_130_8 { 12.92*value } else { 1.055*value.powf(1.0/2.4)-0.055 }
}
fn inverse_gamma(value: f64) -> f64 {
    if value <= 0.040_45 { value/12.92 } else { ((value+0.055)/1.055).powf(2.4) }
}
fn preset(value: &str) -> Result<[f64; 3], String> {
    if !value.bytes().all(|value| value.is_ascii_alphabetic()) { return Err(fail("invalid preset color")); }
    let expanded = if let Some(value) = value.strip_prefix("dk") { format!("dark{value}") }
        else if let Some(value) = value.strip_prefix("lt") { format!("light{value}") }
        else if let Some(value) = value.strip_prefix("med") { format!("medium{value}") } else { value.to_owned() };
    let (color, alpha) = chart_color::rgba(&expanded).map_err(|_| fail("unknown preset color"))?;
    if alpha != 1.0 { return Err(fail("nonopaque preset color")); }
    Ok(color.map(|value| f64::from(value)/255.0))
}
fn scheme_alias(key: &str) -> &str {
    match key { "tx1" | "dark1" => "dk1", "bg1" | "light1" => "lt1", "tx2" | "dark2" => "dk2", "bg2" | "light2" => "lt2", key => key }
}

/// Resolve a single color-choice element. The theme resolver may return an sRGB
/// hex or CSS color including alpha. Unknown/invalid transforms are errors, so
/// a native source can be retained rather than published with guessed paint.
pub fn resolve_color<'a>(node: &Node, theme: impl Fn(&str) -> Option<&'a str>) -> Result<(String,f64),String> {
    if !matches!(node.namespace.as_deref(),Some(chart_xml::DRAWING_NS | STRICT_DRAWING_NS | WORD14_NS)) {
        return Err(fail("color namespace"));
    }
    let mut alpha = 1.0;
    let mut channels = match node.name.as_str() {
        "srgbClr" => rgb(attribute(node,"val")?)?,
        "sysClr" => rgb(attribute(node,"lastClr")?)?,
        "schemeClr" => {
            let key = attribute(node,"val")?;
            let value = theme(key).or_else(|| theme(scheme_alias(key))).ok_or_else(|| fail("unresolved theme color"))?;
            let hex = value.strip_prefix('#').unwrap_or(value);
            if hex.len() == 6 && hex.bytes().all(|value| value.is_ascii_hexdigit()) { rgb(hex)? }
            else { let (rgb,opacity) = chart_color::rgba(value).map_err(|_| fail("invalid theme color"))?;
                alpha = opacity; rgb.map(|value| f64::from(value)/255.0) }
        },
        "prstClr" => preset(attribute(node,"val")?)?,
        "hslClr" => {
            let hue = number(attribute(node,"hue")?)?/TURN;
            if !(0.0..1.0).contains(&hue) { return Err(fail("invalid fixed hue")); }
            from_hsl([hue,fixed_percent(node,"sat")?,fixed_percent(node,"lum")?])
        },
        "scrgbClr" => [percent(node,"r")?,percent(node,"g")?,percent(node,"b")?].map(|value| gamma(value.clamp(0.0,1.0))),
        _ => return Err(fail("unsupported color choice")),
    };
    if node.children.len() > MAX_TRANSFORMS { return Err(fail("color transform budget")); }
    for transform in &node.children {
        if !matches!(transform.namespace.as_deref(),Some(chart_xml::DRAWING_NS | STRICT_DRAWING_NS | WORD14_NS)) || !transform.children.is_empty() {
            return Err(fail("color transform namespace or structure"));
        }
        match transform.name.as_str() {
            "alpha" => alpha = fixed_percent(transform,"val")?,
            "alphaMod" => alpha *= percent(transform,"val")?, "alphaOff" => alpha += percent(transform,"val")?,
            // A 10% tint retains 10% of the input and contributes 90% white.
            "tint" => { let amount = fixed_percent(transform,"val")?; channels = channels.map(|channel| 1.0-(1.0-channel)*amount); },
            "shade" => { let amount = fixed_percent(transform,"val")?; channels = channels.map(|channel| channel*amount); },
            "red" | "green" | "blue" | "redMod" | "greenMod" | "blueMod" | "redOff" | "greenOff" | "blueOff" => {
                let name = transform.name.as_str(); let index = if name.starts_with("red") { 0 } else if name.starts_with("green") { 1 } else { 2 };
                let amount = percent(transform,"val")?;
                if name.ends_with("Mod") { channels[index] *= amount; }
                else if name.ends_with("Off") { channels[index] += amount; } else { channels[index] = fixed_percent(transform,"val")?; }
            },
            "hue" | "hueMod" | "hueOff" | "sat" | "satMod" | "satOff" | "lum" | "lumMod" | "lumOff" | "comp" => {
                let name = transform.name.as_str(); let mut values = hsl(channels);
                let index = if name.starts_with("hue") || name == "comp" { 0 } else if name.starts_with("sat") { 1 } else { 2 };
                if name == "comp" { values[0] += 0.5; }
                else {
                    let amount = if index == 0 && name != "hueMod" { number(attribute(transform,"val")?)?/TURN } else { percent(transform,"val")? };
                    if name.ends_with("Mod") { values[index] *= amount; }
                    else if name.ends_with("Off") { values[index] += amount; }
                    else { values[index] = amount; }
                }
                channels = from_hsl(values);
            },
            "inv" => channels = channels.map(|channel| 1.0-channel),
            "gray" => { let intensity = 0.22*channels[0]+0.72*channels[1]+0.06*channels[2]; channels = [intensity;3]; },
            "gamma" => channels = channels.map(gamma), "invGamma" => channels = channels.map(inverse_gamma),
            _ => return Err(fail("unknown color transform")),
        }
        channels = channels.map(|value| value.clamp(0.0,1.0)); alpha = alpha.clamp(0.0,1.0);
    }
    Ok((encode(channels),alpha))
}

#[cfg(test)]
#[path = "drawingml_color_tests.rs"]
mod tests;
