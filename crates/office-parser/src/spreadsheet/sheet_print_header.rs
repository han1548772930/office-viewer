//! Derived Canvas header layout; the retained native XML/media remain authoritative.
//! Semantics: ONLYOFFICE sdkjs 9d213886, HeaderFooter.js and
//! WorksheetView.js::drawHeaderFooter/_drawHeaderFooter (portions, variants, scale).
use office_io_common::{chart_xml, sheet_print::NativePrint, sheet_watermark::media_fingerprint};
use serde::Serialize;
use std::collections::BTreeMap;

#[derive(Clone, Serialize)]
#[serde(rename_all = "camelCase")]
struct Run {
    kind: &'static str,
    text: String,
    font_family: String,
    font_size: f64,
    bold: bool,
    italic: bool,
    underline: u8,
    strike: bool,
    color: String,
}
impl Default for Run {
    fn default() -> Self {
        Self {
            kind: "text",
            text: String::new(),
            font_family: "Arial".into(),
            font_size: 11.0 * 4.0 / 3.0,
            bold: false,
            italic: false,
            underline: 0,
            strike: false,
            color: "#000000".into(),
        }
    }
}
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct Picture {
    relationship_id: String,
    fingerprint: String,
    width: f64,
    height: f64,
    crop: [f64; 4],
}

fn sections(text: &str) -> Option<[Vec<Run>; 3]> {
    let mut result: [Vec<Run>; 3] = Default::default();
    let mut section = 1;
    let mut style = Run::default();
    let mut chars = text.chars().peekable();
    let mut pending = String::new();
    fn flush(output: &mut Vec<Run>, style: &Run, pending: &mut String) {
        if !pending.is_empty() {
            output.push(Run {
                text: std::mem::take(pending),
                ..style.clone()
            });
        }
    }
    while let Some(ch) = chars.next() {
        if ch != '&' {
            pending.push(ch);
            continue;
        }
        flush(&mut result[section], &style, &mut pending);
        match chars.next()? {
            '&' => pending.push('&'),
            code @ ('L' | 'C' | 'R') => {
                section = match code {
                    'L' => 0,
                    'R' => 2,
                    _ => 1,
                };
                style = Run::default();
            }
            code @ ('P' | 'N' | 'F' | 'A' | 'D' | 'T' | 'G') => result[section].push(Run {
                kind: if code == 'G' { "picture" } else { "field" },
                text: code.to_string(),
                ..style.clone()
            }),
            'B' => style.bold = !style.bold,
            'I' => style.italic = !style.italic,
            'U' => style.underline = 1,
            'E' => style.underline = 2,
            'S' => style.strike = !style.strike,
            'K' => {
                let color: String = chars.by_ref().take(6).collect();
                if color.len() != 6 || !color.bytes().all(|ch| ch.is_ascii_hexdigit()) {
                    return None;
                }
                style.color = format!("#{color}");
            }
            '"' => {
                let mut font = String::new();
                loop {
                    match chars.next()? {
                        '"' => break,
                        ch => font.push(ch),
                    }
                }
                let (family, modifiers) = font
                    .split_once(',')
                    .map_or((font.as_str(), None), |(family, modifiers)| {
                        (family, Some(modifiers))
                    });
                if family.len() > 256 {
                    return None;
                }
                // HeaderFooterParser::convertFontName keeps the current family
                // for an empty name; a lone dash restores the default font.
                if family == "-" {
                    style.font_family = Run::default().font_family;
                } else if !family.is_empty() {
                    style.font_family = family.into();
                }
                // A name-only token does not call convertFontStyle upstream.
                if let Some(modifiers) = modifiers {
                    let modifiers = modifiers.to_ascii_lowercase();
                    if !modifiers
                        .split_whitespace()
                        .all(|word| ["regular", "bold", "italic"].contains(&word))
                    {
                        return None;
                    }
                    style.bold = modifiers.split_whitespace().any(|word| word == "bold");
                    style.italic = modifiers.split_whitespace().any(|word| word == "italic");
                }
            }
            digit if digit.is_ascii_digit() => {
                let mut size = digit.to_string();
                while chars.peek().is_some_and(char::is_ascii_digit) {
                    size.push(chars.next()?);
                }
                let size = size.parse::<f64>().ok()?;
                if !(1.0..=409.0).contains(&size) {
                    return None;
                }
                style.font_size = size * 4.0 / 3.0;
            }
            // Path, theme colors, scripts, outline/shadow remain explicit diagnostics.
            _ => return None,
        }
    }
    flush(&mut result[section], &style, &mut pending);
    (result.iter().map(Vec::len).sum::<usize>() <= 4096).then_some(result)
}
fn length(value: &str) -> Option<f64> {
    for (unit, scale) in [
        ("pt", 4.0 / 3.0),
        ("px", 1.0),
        ("in", 96.0),
        ("cm", 96.0 / 2.54),
        ("mm", 96.0 / 25.4),
    ] {
        if let Some(value) = value.strip_suffix(unit) {
            return value
                .trim()
                .parse::<f64>()
                .ok()
                .map(|value| value * scale)
                .filter(|value| value.is_finite() && *value > 0.0 && *value <= 100_000.0);
        }
    }
    None
}
fn fraction(value: Option<&str>) -> Option<f64> {
    let value = value.unwrap_or("0");
    let (number, scale) = value
        .strip_suffix('f')
        .map_or((value, 1.0), |value| (value, 65536.0));
    number
        .parse::<f64>()
        .ok()
        .map(|value| value / scale)
        .filter(|value| value.is_finite() && *value >= -10.0 && *value < 1.0)
}
fn pictures(native: &NativePrint) -> Option<BTreeMap<String, Picture>> {
    let mut result = BTreeMap::new();
    let Some(drawing) = &native.header_footer_drawing else {
        return Some(result);
    };
    let root = chart_xml::parse(&drawing.drawing_xml).ok()?;
    for shape in root.descendants("shape") {
        if shape.namespace.as_deref() != Some("urn:schemas-microsoft-com:vml") {
            return None;
        }
        let id = shape.attribute_ns("", "id")?;
        if ![
            "LH", "CH", "RH", "LF", "CF", "RF", "LHEVEN", "CHEVEN", "RHEVEN", "LFEVEN", "CFEVEN",
            "RFEVEN", "LHFIRST", "CHFIRST", "RHFIRST", "LFFIRST", "CFFIRST", "RFFIRST",
        ]
        .contains(&id)
        {
            return None;
        }
        let style: BTreeMap<_, _> = shape
            .attribute_ns("", "style")?
            .split(';')
            .filter_map(|part| part.split_once(':'))
            .map(|(key, value)| (key.trim(), value.trim()))
            .collect();
        if style.keys().any(|key| {
            ![
                "position",
                "left",
                "top",
                "margin-left",
                "margin-top",
                "width",
                "height",
                "z-index",
            ]
            .contains(key)
        }) {
            return None;
        }
        let image = shape.child("imagedata")?;
        if image.namespace.as_deref() != Some("urn:schemas-microsoft-com:vml") {
            return None;
        }
        if image.attrs.keys().any(|key| {
            ![
                "relid",
                "id",
                "title",
                "cropleft",
                "croptop",
                "cropright",
                "cropbottom",
            ]
            .contains(&key.as_str())
        }) {
            return None;
        }
        for node in &shape.children {
            match node.name.as_str() {
                "imagedata" | "lock" => (),
                "path" if node.attrs.is_empty() && node.children.is_empty() => (),
                "fill" | "stroke"
                    if matches!(node.attribute_ns("", "on"), Some("f" | "false" | "0")) =>
                {
                    ()
                }
                _ => return None,
            }
        }
        let relationship_id = image
            .attribute_ns("urn:schemas-microsoft-com:office:office", "relid")
            .or_else(|| image.attribute_ns(office_io_common::sheet_print::REL_NAMESPACE, "id"))?;
        let resource = drawing
            .images
            .iter()
            .find(|image| image.relationship_id == relationship_id)?;
        if resource.external_target.is_some()
            || ![
                "image/png",
                "image/jpeg",
                "image/gif",
                "image/bmp",
                "image/webp",
            ]
            .contains(&resource.content_type.as_str())
        {
            return None;
        }
        let crop = [
            fraction(image.attribute_ns("", "cropleft"))?,
            fraction(image.attribute_ns("", "croptop"))?,
            fraction(image.attribute_ns("", "cropright"))?,
            fraction(image.attribute_ns("", "cropbottom"))?,
        ];
        if crop[0] + crop[2] >= 1.0 || crop[1] + crop[3] >= 1.0 {
            return None;
        }
        let picture = Picture {
            relationship_id: relationship_id.into(),
            fingerprint: resource.fingerprint.clone(),
            width: length(style.get("width")?)?,
            height: length(style.get("height")?)?,
            crop,
        };
        if result.insert(id.into(), picture).is_some() {
            return None;
        }
    }
    Some(result)
}
/// Return a complete supported projection or retain the existing unresolved
/// diagnostics. No native node or media resource is removed on either path.
pub(super) fn project(native: &NativePrint) -> Option<serde_json::Value> {
    if native.header_footer_drawingml.is_some() {
        return None;
    }
    let header = native.node("headerFooter").ok()??;
    let margins = native.node("pageMargins").ok()?;
    let flag = |key: &str, default: bool| match header.attribute_ns("", key) {
        None => Some(default),
        Some("1" | "true") => Some(true),
        Some("0" | "false") => Some(false),
        _ => None,
    };
    let margin = |key: &str| {
        margins
            .as_ref()
            .and_then(|node| node.attribute_ns("", key))
            .unwrap_or("0.3")
            .parse::<f64>()
            .ok()
            .map(|value| value * 96.0)
            .filter(|value| value.is_finite() && *value >= 0.0 && *value <= 100_000.0)
    };
    let pictures = pictures(native)?;
    let mut portions = BTreeMap::new();
    let mut characters = 0;
    for (name, suffix) in [
        ("oddHeader", "H"),
        ("oddFooter", "F"),
        ("evenHeader", "HEVEN"),
        ("evenFooter", "FEVEN"),
        ("firstHeader", "HFIRST"),
        ("firstFooter", "FFIRST"),
    ] {
        let runs = sections(header.child(name).map_or("", |node| node.text.as_str()))?;
        characters += runs
            .iter()
            .flatten()
            .map(|run| run.text.chars().map(char::len_utf16).sum::<usize>())
            .sum::<usize>();
        if characters > 65_536 {
            return None;
        }
        for (index, section) in runs.iter().enumerate() {
            if section.iter().any(|run| run.kind == "picture")
                && !pictures.contains_key(&format!("{}{suffix}", ["L", "C", "R"][index]))
            {
                return None;
            }
        }
        portions.insert(name, runs);
    }
    Some(serde_json::json!({"version":1,
        "sourceHeader": native.nodes.get("headerFooter"), "sourceMargins": native.nodes.get("pageMargins"),
        "drawingFingerprint": native.header_footer_drawing.as_ref().map(|drawing| media_fingerprint(drawing.drawing_xml.as_bytes())),
        "differentFirst":flag("differentFirst", false)?, "differentOddEven":flag("differentOddEven", false)?,
        "scaleWithDoc":flag("scaleWithDoc", true)?, "alignWithMargins":flag("alignWithMargins", true)?,
        "headerMargin":margin("header")?, "footerMargin":margin("footer")?, "sections":portions, "pictures":pictures}))
}
