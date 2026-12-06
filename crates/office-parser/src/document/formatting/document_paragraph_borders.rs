//! Project resolved native paragraph borders while retaining complete native provenance.

use std::collections::{BTreeMap, HashMap, HashSet};
use std::io::Cursor;

use office_io_common::chart_xml::{self, Node};
use office_io_common::document_content_controls::{word, word_attribute};
use serde_json::{Value, json};
use zip::ZipArchive;

use crate::document_format_sidecar::{Element, part_for_type, read_xml};
use crate::document_native_xml::{complete_fragment, scope};

const EDGES: [(&str, &str); 5] = [
    ("top", "borderTop"),
    ("left", "borderLeft"),
    ("bottom", "borderBottom"),
    ("right", "borderRight"),
    ("between", "borderBetween"),
];

fn child<'a>(node: &'a Node, name: &str) -> Option<&'a Node> {
    node.children.iter().find(|node| word(node, name))
}

fn properties(node: Option<&Node>) -> Result<BTreeMap<String, Value>, String> {
    let Some(borders) = node.and_then(|node| child(node, "pBdr")) else {
        return Ok(BTreeMap::new());
    };
    let mut result = BTreeMap::new();
    for (native, field) in EDGES {
        let mut candidates = borders.children.iter().filter(|node| word(node, native));
        let Some(border) = candidates.next() else {
            continue;
        };
        if candidates.next().is_some() {
            return Err("DOCX_PARAGRAPH_BORDER_DUPLICATE".into());
        }
        let style = word_attribute(border, "val").unwrap_or("single");
        let size = word_attribute(border, "sz")
            .unwrap_or("6")
            .parse::<u32>()
            .map_err(|_| "DOCX_PARAGRAPH_BORDER_SIZE_INVALID")?;
        let padding = word_attribute(border, "space")
            .unwrap_or("0")
            .parse::<u32>()
            .map_err(|_| "DOCX_PARAGRAPH_BORDER_SPACE_INVALID")?;
        if size > 255 || padding > 31 {
            return Err("DOCX_PARAGRAPH_BORDER_SIZE_LIMIT".into());
        }
        let color = word_attribute(border, "color").unwrap_or("auto");
        if color != "auto"
            && !(color.len() == 6 && color.bytes().all(|byte| byte.is_ascii_hexdigit()))
        {
            return Err("DOCX_PARAGRAPH_BORDER_COLOR_INVALID".into());
        }
        let mut value = json!({"width":if matches!(style,"none"|"nil"){0.0}else{size as f64/6.0},
            "padding":padding as f64*4.0/3.0,"color":{"rgb":if color=="auto"{"auto".into()}else{format!("#{color}")}},
            "dashStyle":if style=="dotted"{2}else if matches!(style,"dashed"|"dashSmallGap"){3}else{1},"style":style});
        for key in ["themeColor", "themeTint", "themeShade"] {
            if let Some(attribute) = word_attribute(border, key) {
                value[key] = json!(attribute);
            }
        }
        result.insert(field.into(), value);
    }
    Ok(result)
}

#[derive(Default)]
pub(super) struct Styles {
    defaults: BTreeMap<String, Value>,
    default_style: Option<String>,
    styles: HashMap<String, Style>,
    colors: HashMap<String, String>,
}

struct Style {
    borders: BTreeMap<String, Value>,
    parent: Option<String>,
}

impl Styles {
    pub(super) fn read(archive: &mut ZipArchive<Cursor<&[u8]>>) -> Result<Self, String> {
        let part = part_for_type(archive, ".styles+xml", "word/styles.xml")?;
        let mut result = read_xml(archive, &part)?
            .map(|xml| Self::from_xml(&xml))
            .transpose()?
            .unwrap_or_default();
        let theme = part_for_type(archive, ".theme+xml", "word/theme/theme1.xml")?;
        if let Some(xml) = read_xml(archive, &theme)? {
            let root = chart_xml::parse(&xml)?;
            if let Some(scheme) = root.descendants("clrScheme").into_iter().find(|node| {
                matches!(
                    node.namespace.as_deref(),
                    Some(
                        "http://schemas.openxmlformats.org/drawingml/2006/main"
                            | "http://purl.oclc.org/ooxml/drawingml/main"
                    )
                )
            }) {
                for entry in &scheme.children {
                    let Some(color) = entry.children.first() else {
                        continue;
                    };
                    let Some(rgb) = color.attribute_ns(
                        "",
                        if color.name == "sysClr" {
                            "lastClr"
                        } else {
                            "val"
                        },
                    ) else {
                        continue;
                    };
                    if rgb.len() == 6 && rgb.bytes().all(|byte| byte.is_ascii_hexdigit()) {
                        result.colors.insert(entry.name.clone(), rgb.into());
                    }
                }
            }
        }
        Ok(result)
    }

    fn from_xml(xml: &str) -> Result<Self, String> {
        let root = chart_xml::parse(xml)?;
        if !word(&root, "styles") {
            return Err("DOCX_PARAGRAPH_BORDER_STYLES_ROOT".into());
        }
        let defaults = properties(
            child(&root, "docDefaults")
                .and_then(|node| child(node, "pPrDefault"))
                .and_then(|node| child(node, "pPr")),
        )?;
        let mut result = Self {
            defaults,
            ..Self::default()
        };
        for style in root
            .children
            .iter()
            .filter(|node| word(node, "style") && word_attribute(node, "type") == Some("paragraph"))
        {
            if result.styles.len() >= 4096 {
                return Err("DOCX_PARAGRAPH_BORDER_STYLES_LIMIT".into());
            }
            let id = word_attribute(style, "styleId").ok_or("DOCX_PARAGRAPH_BORDER_STYLE_ID")?;
            if matches!(word_attribute(style, "default"), Some("1" | "true" | "on")) {
                result.default_style = Some(id.into());
            }
            let definition = Style {
                borders: properties(child(style, "pPr"))?,
                parent: child(style, "basedOn")
                    .and_then(|node| word_attribute(node, "val"))
                    .map(str::to_owned),
            };
            if result.styles.insert(id.into(), definition).is_some() {
                return Err("DOCX_PARAGRAPH_BORDER_STYLE_DUPLICATE".into());
            }
        }
        Ok(result)
    }

    fn resolve(&self, style: Option<&str>) -> Result<BTreeMap<String, Value>, String> {
        let mut current = style.or(self.default_style.as_deref()).unwrap_or("Normal");
        let mut chain = Vec::new();
        let mut seen = HashSet::new();
        while let Some(style) = self.styles.get(current) {
            if chain.len() >= 64 || !seen.insert(current) {
                return Err("DOCX_PARAGRAPH_BORDER_STYLE_CYCLE".into());
            }
            chain.push(style);
            let Some(parent) = style.parent.as_deref() else {
                break;
            };
            current = parent;
        }
        let mut result = self.defaults.clone();
        for style in chain.into_iter().rev() {
            result.extend(style.borders.clone());
        }
        Ok(result)
    }

    fn resolve_color(&self, value: &mut Value) {
        let key = value["themeColor"].as_str().map(|key| match key {
            "dark1" => "dk1",
            "light1" => "lt1",
            "dark2" => "dk2",
            "light2" => "lt2",
            key => key,
        });
        let Some(color) = key.and_then(|key| self.colors.get(key)) else {
            return;
        };
        let shade = value["themeShade"]
            .as_str()
            .and_then(|value| u8::from_str_radix(value, 16).ok());
        let tint = value["themeTint"]
            .as_str()
            .and_then(|value| u8::from_str_radix(value, 16).ok());
        let mut rgb = String::from("#");
        for index in 0..3 {
            let Ok(channel) = u8::from_str_radix(&color[index * 2..index * 2 + 2], 16) else {
                return;
            };
            let mut channel = f64::from(channel);
            if let Some(shade) = shade {
                channel *= f64::from(shade) / 255.0;
            }
            if let Some(tint) = tint {
                channel = 255.0 - (255.0 - channel) * f64::from(tint) / 255.0;
            }
            rgb.push_str(&format!("{:02X}", channel.round().clamp(0.0, 255.0) as u8));
        }
        value["color"] = json!({"rgb":rgb});
    }
}

pub(super) fn read(
    paragraph: &Element,
    xml: &str,
    inherited: &BTreeMap<String, String>,
    styles: &Styles,
    fallback_style: Option<&str>,
) -> Result<Option<Value>, String> {
    let namespaces = scope(paragraph, inherited);
    let native = chart_xml::parse(&complete_fragment(xml, paragraph, &namespaces)?)?;
    if !word(&native, "p") {
        return Ok(None);
    }
    let properties_node = child(&native, "pPr");
    let id = properties_node
        .and_then(|node| child(node, "pStyle"))
        .and_then(|node| word_attribute(node, "val"))
        .or(fallback_style);
    let mut borders = styles.resolve(id)?;
    borders.extend(properties(properties_node)?);
    if borders.is_empty() {
        return Ok(None);
    }
    for border in borders.values_mut() {
        styles.resolve_color(border);
    }
    Ok(Some(json!({"version":1,"borders":borders})))
}

#[cfg(test)]
#[path = "document_paragraph_borders_tests.rs"]
mod tests;
