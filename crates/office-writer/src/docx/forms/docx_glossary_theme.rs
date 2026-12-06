//! Resolve Word properties whose source theme differs from the glossary theme.

use std::collections::BTreeMap;

use office_io_common::conditional_format_color;
use office_io_common::conditional_format_xml::{self as xml, Element};

use super::{is_word, set_word_attribute, word, word_attribute, word_attribute_name};
use crate::ExportError;

const DRAWING: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const STRICT_DRAWING: &str = "http://purl.oclc.org/ooxml/drawingml/main";

#[derive(Clone, Copy, Default)]
pub(super) struct FontLanguages {
    east_asia: Option<&'static str>,
    bidi: Option<&'static str>,
}

impl FontLanguages {
    pub fn load(root: &Element) -> Self {
        let lang = ["docDefaults", "rPrDefault", "rPr", "lang"]
            .into_iter()
            .try_fold(root, |node, name| {
                node.children.iter().find(|child| word(child, name))
            });
        Self::default().overlay(lang)
    }

    fn overlay(self, node: Option<&Element>) -> Self {
        let Some(node) = node else {
            return self;
        };
        Self {
            east_asia: word_attribute(node, "eastAsia")
                .or(word_attribute(node, "val"))
                .and_then(script_for_language)
                .or(self.east_asia),
            bidi: word_attribute(node, "bidi")
                .or(word_attribute(node, "val"))
                .and_then(script_for_language)
                .or(self.bidi),
        }
    }
}

pub(super) struct WordTheme {
    root: Element,
    colors: BTreeMap<(usize, u8, u8), String>,
}

impl WordTheme {
    pub fn parse(value: &str) -> Result<Self, ExportError> {
        let root = xml::parse(value).map_err(ExportError::invalid)?;
        if !drawing(&root, "theme") {
            return Err(ExportError::invalid(
                "Word document theme has the wrong root",
            ));
        }
        Ok(Self {
            root,
            colors: BTreeMap::new(),
        })
    }

    pub fn fingerprint(&self) -> String {
        self.root.fingerprint()
    }

    pub fn materialize(
        &mut self,
        node: &mut Element,
        lang: FontLanguages,
    ) -> Result<(), ExportError> {
        let local = if word(node, "rPr") {
            node.children.iter().find(|child| word(child, "lang"))
        } else {
            None
        };
        let lang = lang.overlay(local);
        if word(node, "rFonts") {
            for (name, token) in [
                ("ascii", "asciiTheme"),
                ("hAnsi", "hAnsiTheme"),
                ("eastAsia", "eastAsiaTheme"),
                ("cs", "cstheme"),
            ] {
                let Some(value) = word_attribute(node, token) else {
                    continue;
                };
                let font = self
                    .font(value, lang)
                    .or(word_attribute(node, name))
                    .ok_or_else(|| {
                        ExportError::unsupported(format!(
                            "Word glossary cannot resolve theme font {value:?}"
                        ))
                    })?;
                let font = font.to_owned();
                set_word_attribute(node, name, &font);
                remove_word_attribute(node, token);
            }
        }
        if is_word(&node.namespace) {
            let color = if word(node, "color") { "val" } else { "color" };
            self.set_color(node, color, "themeColor", "themeShade", "themeTint")?;
            self.set_color(node, "fill", "themeFill", "themeFillShade", "themeFillTint")?;
        }
        for child in &mut node.children {
            self.materialize(child, lang)?;
        }
        Ok(())
    }

    fn font(&self, token: &str, lang: FontLanguages) -> Option<&str> {
        let (family, slot) = token
            .strip_prefix("major")
            .map(|slot| ("majorFont", slot))
            .or_else(|| token.strip_prefix("minor").map(|slot| ("minorFont", slot)))?;
        let font_scheme = drawing_child(drawing_child(&self.root, "themeElements")?, "fontScheme")?;
        let family = drawing_child(font_scheme, family)?;
        let (font, script) = match slot {
            "Ascii" | "HAnsi" => ("latin", None),
            "EastAsia" => ("ea", lang.east_asia),
            "Bidi" => ("cs", lang.bidi),
            _ => return None,
        };
        drawing_child(family, font)
            .and_then(typeface)
            .or_else(|| {
                script.and_then(|script| {
                    family
                        .children
                        .iter()
                        .find(|node| {
                            drawing(node, "font") && node.attribute_ns("", "script") == Some(script)
                        })
                        .and_then(typeface)
                })
            })
            .or_else(|| drawing_child(family, "latin").and_then(typeface))
    }

    fn set_color(
        &mut self,
        node: &mut Element,
        value: &str,
        theme: &str,
        shade: &str,
        tint: &str,
    ) -> Result<(), ExportError> {
        let Some(token) = word_attribute(node, theme) else {
            return Ok(());
        };
        if token == "none" {
            return Ok(());
        }
        let transform = |name| {
            word_attribute(node, name).map_or(Some(255), |text| u8::from_str_radix(text, 16).ok())
        };
        let resolved = color_index(token)
            .zip(transform(shade))
            .zip(transform(tint))
            .and_then(|((index, shade), tint)| self.color(index, shade, tint));
        let value_text = resolved
            .or_else(|| {
                word_attribute(node, value)
                    .filter(|value| !value.is_empty())
                    .map(str::to_owned)
            })
            .ok_or_else(|| {
                ExportError::unsupported(format!(
                    "Word glossary cannot resolve theme color {token:?}"
                ))
            })?;
        set_word_attribute(node, value, &value_text);
        for property in [theme, shade, tint] {
            remove_word_attribute(node, property);
        }
        Ok(())
    }

    fn color(&mut self, index: usize, shade: u8, tint: u8) -> Option<String> {
        let key = (index, shade, tint);
        if let Some(color) = self.colors.get(&key) {
            return Some(color.clone());
        }
        let mut reference = Element::new("", "color");
        reference.set_attr("theme", index.to_string());
        reference.set_attr("tint", (f64::from(shade) / 255.0 - 1.0).to_string());
        let mut color = conditional_format_color::color_value(&reference, Some(&self.root))?;
        if tint != 255 {
            reference.remove_attr("theme");
            reference.set_attr("rgb", &color);
            reference.set_attr("tint", (1.0 - f64::from(tint) / 255.0).to_string());
            color = conditional_format_color::color_value(&reference, None)?;
        }
        let color = color.trim_start_matches('#').to_owned();
        self.colors.insert(key, color.clone());
        Some(color)
    }
}

fn drawing(node: &Element, name: &str) -> bool {
    node.name == name && matches!(node.namespace.as_str(), DRAWING | STRICT_DRAWING)
}

fn drawing_child<'a>(node: &'a Element, name: &str) -> Option<&'a Element> {
    node.children.iter().find(|node| drawing(node, name))
}

fn typeface(node: &Element) -> Option<&str> {
    node.attribute_ns("", "typeface")
        .filter(|value| !value.trim().is_empty())
}

fn remove_word_attribute(node: &mut Element, name: &str) {
    if let Some(key) = word_attribute_name(node, name) {
        node.remove_attr(&key);
    }
}

fn script_for_language(value: &str) -> Option<&'static str> {
    let value = value.to_ascii_lowercase();
    let script = match value.split('-').next()? {
        "zh" if value.contains("hant") || ["zh-tw", "zh-hk", "zh-mo"].contains(&value.as_str()) => {
            "Hant"
        }
        "zh" => "Hans",
        "ja" => "Jpan",
        "ko" => "Hang",
        "ar" | "fa" | "ur" => "Arab",
        "he" | "yi" => "Hebr",
        "th" => "Thai",
        "hi" | "mr" | "ne" => "Deva",
        "bn" => "Beng",
        "pa" => "Guru",
        "gu" => "Gujr",
        "ta" => "Taml",
        "te" => "Telu",
        "kn" => "Knda",
        "ml" => "Mlym",
        "km" => "Khmr",
        "lo" => "Laoo",
        "my" => "Mymr",
        "si" => "Sinh",
        "bo" => "Tibt",
        _ => return None,
    };
    Some(script)
}

fn color_index(token: &str) -> Option<usize> {
    match token {
        "light1" | "background1" | "lt1" | "bg1" => Some(0),
        "dark1" | "text1" | "dk1" | "tx1" => Some(1),
        "light2" | "background2" | "lt2" | "bg2" => Some(2),
        "dark2" | "text2" | "dk2" | "tx2" => Some(3),
        "accent1" => Some(4),
        "accent2" => Some(5),
        "accent3" => Some(6),
        "accent4" => Some(7),
        "accent5" => Some(8),
        "accent6" => Some(9),
        "hyperlink" | "hlink" => Some(10),
        "followedHyperlink" | "folHlink" => Some(11),
        _ => None,
    }
}
