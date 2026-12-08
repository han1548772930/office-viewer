//! Resolve effective Word properties before comparing Office serialization.
//! Unknown properties remain exact structural evidence; they are not discarded.

use std::collections::{BTreeMap, BTreeSet};

use crate::conditional_format_xml::Element;
use crate::document_watermark;
use crate::sheet_watermark;

use super::markup;

const WORD: &str = document_watermark::WORD_NS;
const DRAWING: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";

#[derive(Clone, Default, PartialEq, Eq)]
pub(crate) struct Properties(pub(crate) BTreeMap<String, String>);

#[derive(Clone, Default)]
pub(crate) struct Styles {
    definitions: BTreeMap<String, Element>,
    identities: BTreeMap<String, String>,
    default_paragraph: Option<String>,
    default_character: Option<String>,
    defaults_run: Properties,
    defaults_paragraph: Properties,
    theme: Option<Element>,
    unknown_root: Vec<String>,
}

pub(crate) fn child<'node>(node: &'node Element, name: &str) -> Option<&'node Element> {
    node.children.iter().find(|node| node.is(WORD, name))
}

fn word_attribute<'node>(node: &'node Element, name: &str) -> Option<&'node str> {
    node.attribute_ns(WORD, name)
}

fn on_off(value: Option<&str>) -> Result<&'static str, String> {
    match value {
        None | Some("1" | "true" | "on") => Ok("1"),
        Some("0" | "false" | "off") => Ok("0"),
        _ => Err("DOCX_WATERMARK_PACKAGE_PROOF_INVALID: Word on/off property".into()),
    }
}

fn toggle(name: &str) -> bool {
    matches!(
        name,
        "b" | "bCs"
            | "i"
            | "iCs"
            | "caps"
            | "smallCaps"
            | "strike"
            | "dstrike"
            | "outline"
            | "shadow"
            | "emboss"
            | "imprint"
            | "vanish"
    )
}

fn boolean(name: &str) -> bool {
    toggle(name)
        || matches!(
            name,
            "wordWrap"
                | "snapToGrid"
                | "bidi"
                | "keepNext"
                | "keepLines"
                | "pageBreakBefore"
                | "widowControl"
                | "contextualSpacing"
                | "suppressLineNumbers"
                | "suppressAutoHyphens"
                | "mirrorIndents"
                | "noProof"
                | "rtl"
                | "cs"
                | "specVanish"
                | "webHidden"
                | "math"
                | "adjustRightInd"
        )
}

fn property_default(kind: &str) -> Properties {
    let mut result = Properties::default();
    let values: &[(&str, &str)] = if kind == "rPr" {
        &[
            ("b:val", "0"),
            ("bCs:val", "0"),
            ("i:val", "0"),
            ("iCs:val", "0"),
            ("caps:val", "0"),
            ("smallCaps:val", "0"),
            ("strike:val", "0"),
            ("dstrike:val", "0"),
            ("outline:val", "0"),
            ("shadow:val", "0"),
            ("emboss:val", "0"),
            ("imprint:val", "0"),
            ("vanish:val", "0"),
            ("noProof:val", "0"),
            ("rtl:val", "0"),
            ("cs:val", "0"),
            ("specVanish:val", "0"),
            ("webHidden:val", "0"),
            ("math:val", "0"),
            ("snapToGrid:val", "1"),
            ("u:val", "none"),
            ("vertAlign:val", "baseline"),
            ("color:val", "auto"),
        ]
    } else {
        &[
            ("spacing:before", "0"),
            ("spacing:after", "0"),
            ("spacing:line", "240"),
            ("spacing:lineRule", "auto"),
            ("ind:left", "0"),
            ("ind:right", "0"),
            ("ind:firstLine", "0"),
            ("jc:val", "left"),
            ("outlineLvl:val", "9"),
            ("wordWrap:val", "1"),
            ("snapToGrid:val", "1"),
            ("bidi:val", "0"),
            ("keepNext:val", "0"),
            ("keepLines:val", "0"),
            ("pageBreakBefore:val", "0"),
            ("widowControl:val", "1"),
            ("contextualSpacing:val", "0"),
            ("suppressLineNumbers:val", "0"),
            ("suppressAutoHyphens:val", "0"),
            ("mirrorIndents:val", "0"),
        ]
    };
    for (name, value) in values {
        result.0.insert((*name).into(), (*value).into());
    }
    result
}

impl Styles {
    /// Whether an unstyled table inherits only Word's neutral built-in table.
    pub(crate) fn plain_table_defaults(&self, properties: &Element) -> Result<bool, String> {
        if child(properties, "tblStyle").is_some() {
            return Ok(false);
        }
        for (id, style) in &self.definitions {
            if word_attribute(style, "type") == Some("table")
                && matches!(word_attribute(style, "default"), Some("1" | "true" | "on"))
            {
                return self.automatic_builtin(id, &self.identity(id)?);
            }
        }
        Ok(true)
    }

    /// Interpret recorded native content using the current authoritative styles.
    /// Only IDs are aliased; no current style, default or theme is replaced.
    pub(crate) fn with_original_ids(&self, original: &Self) -> Result<Self, String> {
        let mut result = self.clone();
        for (id, identity) in &original.identities {
            if let Some(current) = self.identities.get(id) {
                if current != identity {
                    return Err("DOCX_WATERMARK_PROJECTION_CHANGED: reused style identity".into());
                }
                continue;
            }
            let Some((current, _)) = self.identities.iter().find(|(_, value)| *value == identity)
            else {
                return Err("DOCX_WATERMARK_PROJECTION_CHANGED: missing author style".into());
            };
            result
                .definitions
                .insert(id.clone(), self.definitions[current].clone());
            result.identities.insert(id.clone(), identity.clone());
        }
        Ok(result)
    }

    pub(crate) fn current_id(&self, original: &Self, id: &str) -> Result<String, String> {
        let identity = original.identity(id)?;
        self.identities
            .iter()
            .find(|(_, value)| **value == identity)
            .map(|(id, _)| id.clone())
            .ok_or_else(|| "DOCX_WATERMARK_PROJECTION_CHANGED: missing current style ID".into())
    }

    pub(crate) fn load(styles: Option<&Element>, theme: Option<&Element>) -> Result<Self, String> {
        let mut result = Self {
            defaults_run: property_default("rPr"),
            defaults_paragraph: property_default("pPr"),
            theme: theme.cloned(),
            ..Self::default()
        };
        let Some(styles) = styles else {
            return Ok(result);
        };
        if !styles.is(WORD, "styles") {
            return Err("DOCX_WATERMARK_PACKAGE_PROOF_INVALID: style vocabulary".into());
        }
        result.unknown_root =
            markup::unknown_frame(styles, &["style", "docDefaults", "latentStyles"], &[]);
        for name in ["docDefaults", "latentStyles"] {
            if styles
                .children
                .iter()
                .filter(|node| node.is(WORD, name))
                .count()
                > 1
            {
                return Err(
                    "DOCX_WATERMARK_PACKAGE_PROOF_INVALID: duplicate style container".into(),
                );
            }
        }
        if let Some(latent) = child(styles, "latentStyles") {
            result.unknown_root.extend(markup::unknown_frame(
                latent,
                &["lsdException"],
                &[
                    "defLockedState",
                    "defUIPriority",
                    "defSemiHidden",
                    "defUnhideWhenUsed",
                    "defQFormat",
                    "count",
                ],
            ));
            for exception in latent
                .children
                .iter()
                .filter(|node| node.is(WORD, "lsdException"))
            {
                result.unknown_root.extend(markup::unknown_frame(
                    exception,
                    &[],
                    &[
                        "name",
                        "locked",
                        "uiPriority",
                        "semiHidden",
                        "unhideWhenUsed",
                        "qFormat",
                    ],
                ));
            }
        }
        if let Some(defaults) = child(styles, "docDefaults") {
            result.unknown_root.extend(markup::unknown_frame(
                defaults,
                &["rPrDefault", "pPrDefault"],
                &[],
            ));
            for (container, property) in [("rPrDefault", "rPr"), ("pPrDefault", "pPr")] {
                if defaults
                    .children
                    .iter()
                    .filter(|node| node.is(WORD, container))
                    .count()
                    > 1
                {
                    return Err(
                        "DOCX_WATERMARK_PACKAGE_PROOF_INVALID: duplicate document default".into(),
                    );
                }
                if let Some(node) = child(defaults, container) {
                    result
                        .unknown_root
                        .extend(markup::unknown_frame(node, &[property], &[]));
                    if node
                        .children
                        .iter()
                        .filter(|node| node.is(WORD, property))
                        .count()
                        > 1
                    {
                        return Err(
                            "DOCX_WATERMARK_PACKAGE_PROOF_INVALID: duplicate default properties"
                                .into(),
                        );
                    }
                }
            }
            let mut run = result.defaults_run.clone();
            let mut paragraph = result.defaults_paragraph.clone();
            result.merge(
                &mut run,
                child(defaults, "rPrDefault").and_then(|node| child(node, "rPr")),
                false,
            )?;
            result.merge(
                &mut paragraph,
                child(defaults, "pPrDefault").and_then(|node| child(node, "pPr")),
                false,
            )?;
            result.defaults_run = run;
            result.defaults_paragraph = paragraph;
        }
        let mut names = BTreeSet::new();
        for style in styles.children.iter().filter(|node| node.is(WORD, "style")) {
            let mut seen = BTreeSet::new();
            for node in &style.children {
                if !seen.insert((node.namespace.as_str(), node.name.as_str())) {
                    return Err(
                        "DOCX_WATERMARK_PACKAGE_PROOF_INVALID: duplicate style property".into(),
                    );
                }
            }
            let id = word_attribute(style, "styleId")
                .ok_or("DOCX_WATERMARK_PACKAGE_PROOF_INVALID: style ID")?;
            let kind = word_attribute(style, "type")
                .ok_or("DOCX_WATERMARK_PACKAGE_PROOF_INVALID: style kind")?;
            let name = child(style, "name")
                .and_then(|node| word_attribute(node, "val"))
                .unwrap_or(id);
            let identity = format!("{kind}:{}", name.to_ascii_lowercase());
            if result.definitions.contains_key(id) || !names.insert(identity.clone()) {
                return Err(
                    "DOCX_WATERMARK_PACKAGE_PROOF_INVALID: ambiguous style identity".into(),
                );
            }
            if on_off(word_attribute(style, "default"))? == "1"
                && word_attribute(style, "default").is_some()
            {
                let destination = match kind {
                    "paragraph" => Some(&mut result.default_paragraph),
                    "character" => Some(&mut result.default_character),
                    _ => None,
                };
                if let Some(destination) = destination {
                    if destination.replace(id.into()).is_some() {
                        return Err(
                            "DOCX_WATERMARK_PACKAGE_PROOF_INVALID: duplicate default style".into(),
                        );
                    }
                }
            }
            result.identities.insert(id.into(), identity);
            result.definitions.insert(id.into(), style.clone());
        }
        Ok(result)
    }

    pub(crate) fn identity(&self, id: &str) -> Result<String, String> {
        if let Some(identity) = self.identities.get(id) {
            return Ok(identity.clone());
        }
        if id == "DefaultParagraphFont" {
            return Ok("character:default paragraph font".into());
        }
        Err(format!(
            "DOCX_WATERMARK_PACKAGE_PROOF_INVALID: unresolved style {id}"
        ))
    }

    fn chain<'style>(
        &'style self,
        id: &str,
        seen: &mut BTreeSet<String>,
    ) -> Result<Vec<&'style Element>, String> {
        if seen.len() >= 128 || !seen.insert(id.into()) {
            return Err("DOCX_WATERMARK_PACKAGE_PROOF_INVALID: cyclic style inheritance".into());
        }
        let Some(style) = self.definitions.get(id) else {
            if id == "DefaultParagraphFont" {
                return Ok(Vec::new());
            }
            return Err(format!(
                "DOCX_WATERMARK_PACKAGE_PROOF_INVALID: missing inherited style {id}"
            ));
        };
        let mut chain = if let Some(parent) =
            child(style, "basedOn").and_then(|node| word_attribute(node, "val"))
        {
            self.chain(parent, seen)?
        } else {
            Vec::new()
        };
        chain.push(style);
        Ok(chain)
    }

    fn style_properties(&self, id: Option<&str>) -> Result<(Properties, Properties), String> {
        let mut paragraph = self.defaults_paragraph.clone();
        let mut run = self.defaults_run.clone();
        if let Some(id) = id {
            for style in self.chain(id, &mut BTreeSet::new())? {
                self.merge(&mut paragraph, child(style, "pPr"), true)?;
                self.merge(&mut run, child(style, "rPr"), true)?;
            }
        }
        Ok((paragraph, run))
    }

    pub(crate) fn paragraph(
        &self,
        properties: Option<&Element>,
    ) -> Result<(Properties, Properties, String), String> {
        let id = properties
            .and_then(|node| child(node, "pStyle"))
            .and_then(|node| word_attribute(node, "val"))
            .or(self.default_paragraph.as_deref());
        let (mut paragraph, run) = self.style_properties(id)?;
        self.merge(&mut paragraph, properties, false)?;
        let identity = id
            .map(|id| self.identity(id))
            .transpose()?
            .unwrap_or_else(|| "paragraph:normal".into());
        Ok((paragraph, run, identity))
    }

    pub(crate) fn run(
        &self,
        properties: Option<&Element>,
        base: &Properties,
        drawing_only: bool,
    ) -> Result<(Properties, String), String> {
        let id = properties
            .and_then(|node| child(node, "rStyle"))
            .and_then(|node| word_attribute(node, "val"))
            .or(self.default_character.as_deref());
        let mut run = base.clone();
        if let Some(id) = id {
            for style in self.chain(id, &mut BTreeSet::new())? {
                self.merge(&mut run, child(style, "rPr"), true)?;
            }
        }
        self.merge(&mut run, properties, false)?;
        if drawing_only {
            // Word adds proofing suppression to drawing-only runs. Author text
            // and all drawing geometry/resource identities are checked separately.
            run.0.insert("noProof:val".into(), "0".into());
        }
        let identity = id
            .map(|id| self.identity(id))
            .transpose()?
            .unwrap_or_else(|| "character:default paragraph font".into());
        Ok((run, identity))
    }

    pub(crate) fn default_run(&self) -> Properties {
        self.defaults_run.clone()
    }

    fn font(&self, token: &str, language: Option<&str>) -> Option<String> {
        let (family, slot) = token
            .strip_prefix("major")
            .map(|slot| ("majorFont", slot))
            .or_else(|| token.strip_prefix("minor").map(|slot| ("minorFont", slot)))?;
        let theme = self.theme.as_ref()?;
        let elements = theme
            .children
            .iter()
            .find(|node| node.is(DRAWING, "themeElements"))?;
        let scheme = elements
            .children
            .iter()
            .find(|node| node.is(DRAWING, "fontScheme"))?;
        let family = scheme
            .children
            .iter()
            .find(|node| node.is(DRAWING, family))?;
        let name = match slot {
            "Ascii" | "HAnsi" => "latin",
            "EastAsia" => "ea",
            "Bidi" => "cs",
            _ => return None,
        };
        let value = family
            .children
            .iter()
            .find(|node| node.is(DRAWING, name))
            .and_then(|node| node.attribute_ns("", "typeface"));
        if let Some(value) = value.filter(|value| !value.is_empty()) {
            return Some(value.into());
        }
        let script = language.and_then(|language| {
            let language = language.to_ascii_lowercase();
            if language.starts_with("zh-cn") || language.starts_with("zh-sg") {
                Some("Hans")
            } else if language.starts_with("zh") {
                Some("Hant")
            } else if language.starts_with("ja") {
                Some("Jpan")
            } else if language.starts_with("ko") {
                Some("Hang")
            } else if language.starts_with("ar") {
                Some("Arab")
            } else if language.starts_with("he") {
                Some("Hebr")
            } else {
                None
            }
        });
        script
            .and_then(|script| {
                family.children.iter().find(|node| {
                    node.is(DRAWING, "font") && node.attribute_ns("", "script") == Some(script)
                })
            })
            .and_then(|node| node.attribute_ns("", "typeface"))
            .or_else(|| {
                family
                    .children
                    .iter()
                    .find(|node| node.is(DRAWING, "latin"))
                    .and_then(|node| node.attribute_ns("", "typeface"))
            })
            .filter(|value| !value.is_empty())
            .map(str::to_owned)
    }

    fn merge(
        &self,
        destination: &mut Properties,
        properties: Option<&Element>,
        style: bool,
    ) -> Result<(), String> {
        let Some(properties) = properties else {
            return Ok(());
        };
        for evidence in markup::unknown_frame(
            properties,
            &properties
                .children
                .iter()
                .filter(|node| node.namespace == WORD)
                .map(|node| node.name.as_str())
                .collect::<Vec<_>>(),
            &[],
        ) {
            destination.0.insert(
                format!("{}:unknownFrame:{evidence}", properties.name),
                evidence,
            );
        }
        let mut seen = BTreeSet::new();
        let language = child(properties, "lang")
            .and_then(|node| word_attribute(node, "eastAsia").or(word_attribute(node, "val")))
            .or_else(|| {
                destination
                    .0
                    .get("lang:eastAsia")
                    .or(destination.0.get("lang:val"))
                    .map(String::as_str)
            });
        let language = language.map(str::to_owned);
        for node in &properties.children {
            let identity = format!("{}:{}", node.namespace, node.name);
            if !seen.insert(identity) {
                return Err(
                    "DOCX_WATERMARK_PACKAGE_PROOF_INVALID: duplicate effective property".into(),
                );
            }
            if node.is(WORD, "numPr")
                && markup::plain_container(node, &[])
                && node.children.len() == 1
                && node.children[0].is(WORD, "numId")
                && word_attribute(&node.children[0], "val") == Some("0")
                && markup::plain_leaf(&node.children[0], &["val"])
            {
                // numId=0 explicitly cancels inherited numbering. Missing
                // numPr is equivalent only when no numbering was inherited.
                destination.0.remove(&format!("{WORD}:numPr:structure"));
                continue;
            }
            if node.is(WORD, "pStyle") || node.is(WORD, "rStyle") {
                for evidence in markup::unknown_frame(node, &[], &["val"]) {
                    destination.0.insert(
                        format!("{}:unknownReference:{evidence}", node.name),
                        evidence,
                    );
                }
                continue;
            }
            if node.namespace == WORD && boolean(&node.name) {
                if !node.children.is_empty()
                    || !node.text.trim().is_empty()
                    || node.content.iter().any(|item| {
                        matches!(
                            item,
                            crate::conditional_format_xml::Content::Comment(_)
                                | crate::conditional_format_xml::Content::Instruction(_)
                        )
                    })
                {
                    destination.0.insert(
                        format!("{}:unknownContent", node.name),
                        markup::opaque_fingerprint(node),
                    );
                }
                let value = on_off(word_attribute(node, "val"))?;
                let key = format!("{}:val", node.name);
                let value = if style && toggle(&node.name) {
                    if value == "0" {
                        None
                    } else if destination.0.get(&key).map(String::as_str) == Some("1") {
                        Some("0")
                    } else {
                        Some("1")
                    }
                } else {
                    Some(value)
                };
                if let Some(value) = value {
                    destination.0.insert(key, value.into());
                }
                for (name, value) in &node.attrs {
                    let namespace = node
                        .attribute_namespaces
                        .get(name)
                        .map(String::as_str)
                        .unwrap_or("");
                    if namespace != "http://www.w3.org/2000/xmlns/"
                        && !(namespace == WORD && name.rsplit(':').next() == Some("val"))
                    {
                        let local = name.rsplit(':').next().unwrap_or(name);
                        destination.0.insert(
                            format!("{}:unknown:{namespace}:{local}", node.name),
                            value.clone(),
                        );
                    }
                }
                continue;
            }
            let compound = node.namespace == WORD
                && matches!(node.name.as_str(), "rFonts" | "spacing" | "ind" | "lang");
            let scalar = node.namespace == WORD
                && node.children.is_empty()
                && matches!(
                    node.name.as_str(),
                    "sz" | "szCs"
                        | "color"
                        | "u"
                        | "vertAlign"
                        | "highlight"
                        | "jc"
                        | "outlineLvl"
                        | "textDirection"
                );
            if compound || scalar {
                for (qualified, value) in &node.attrs {
                    let namespace = node
                        .attribute_namespaces
                        .get(qualified)
                        .map(String::as_str)
                        .unwrap_or("");
                    if namespace == "http://www.w3.org/2000/xmlns/" {
                        continue;
                    }
                    let name = qualified.rsplit(':').next().unwrap_or(qualified);
                    let mut name = name.to_owned();
                    let mut value = value.clone();
                    if namespace == WORD && node.is(WORD, "rFonts") {
                        let slot = match name.as_str() {
                            "asciiTheme" => Some("ascii"),
                            "hAnsiTheme" => Some("hAnsi"),
                            "eastAsiaTheme" => Some("eastAsia"),
                            "cstheme" => Some("cs"),
                            _ => None,
                        };
                        if let Some(slot) = slot {
                            value = self.font(&value, language.as_deref()).ok_or(
                                "DOCX_WATERMARK_PACKAGE_PROOF_INVALID: unresolved theme font",
                            )?;
                            name = slot.into();
                        } else if node.attribute_ns(WORD, &format!("{name}Theme")).is_some()
                            || name == "cs" && node.attribute_ns(WORD, "cstheme").is_some()
                        {
                            continue;
                        }
                    }
                    if namespace == WORD && node.is(WORD, "ind") && name == "hanging" {
                        value = value
                            .parse::<i64>()
                            .ok()
                            .and_then(i64::checked_neg)
                            .map(|value| value.to_string())
                            .ok_or("DOCX_WATERMARK_PACKAGE_PROOF_INVALID: hanging indent")?;
                        name = "firstLine".into();
                    }
                    let key = if namespace == WORD {
                        format!("{}:{name}", node.name)
                    } else {
                        format!("{}:{namespace}:{name}", node.name)
                    };
                    destination.0.insert(key, value);
                }
                if !node.children.is_empty()
                    || !node.text.trim().is_empty()
                    || node.content.iter().any(|item| {
                        matches!(
                            item,
                            crate::conditional_format_xml::Content::Comment(_)
                                | crate::conditional_format_xml::Content::Instruction(_)
                        )
                    })
                {
                    destination.0.insert(
                        format!("{}:unknownContent", node.name),
                        markup::opaque_fingerprint(node),
                    );
                }
            } else {
                destination.0.insert(
                    format!("{}:{}:structure", node.namespace, node.name),
                    markup::opaque_fingerprint(node),
                );
            }
        }
        Ok(())
    }

    fn style_identity(&self, id: &str) -> Result<String, String> {
        let style = self
            .definitions
            .get(id)
            .ok_or("DOCX_WATERMARK_PACKAGE_PROOF_INVALID: missing style definition")?;
        let (paragraph, run) = self.style_properties(Some(id))?;
        let mut value = format!(
            "{}:{}:{}",
            self.identity(id)?,
            paragraph.encode(),
            run.encode()
        );
        let parent = child(style, "basedOn").and_then(|node| word_attribute(node, "val"));
        let parent = parent
            .map(|parent| self.identity(parent))
            .transpose()?
            .unwrap_or_else(|| {
                if word_attribute(style, "type") == Some("character") {
                    "character:default paragraph font".into()
                } else {
                    String::new()
                }
            });
        value.push_str(&format!("basedOn:{parent}"));
        for node in &style.children {
            if node.namespace == WORD
                && matches!(
                    node.name.as_str(),
                    "name"
                        | "pPr"
                        | "rPr"
                        | "basedOn"
                        | "uiPriority"
                        | "semiHidden"
                        | "unhideWhenUsed"
                        | "qFormat"
                        | "aliases"
                )
            {
                if !matches!(node.name.as_str(), "pPr" | "rPr") {
                    for evidence in markup::unknown_frame(node, &[], &["val"]) {
                        value.push_str(&evidence);
                    }
                }
                continue;
            }
            if node.namespace == WORD && matches!(node.name.as_str(), "next" | "link") {
                let id = word_attribute(node, "val")
                    .ok_or("DOCX_WATERMARK_PACKAGE_PROOF_INVALID: linked style identity")?;
                value.push_str(&format!("{}:{}", node.name, self.identity(id)?));
                for evidence in markup::unknown_frame(node, &[], &["val"]) {
                    value.push_str(&evidence);
                }
            } else {
                value.push_str(&markup::opaque_fingerprint(node));
            }
        }
        for (name, content) in &style.attrs {
            let namespace = style
                .attribute_namespaces
                .get(name)
                .map(String::as_str)
                .unwrap_or("");
            let local = name.rsplit(':').next().unwrap_or(name);
            if namespace == "http://www.w3.org/2000/xmlns/"
                || namespace == WORD
                    && matches!(local, "styleId" | "type" | "default" | "customStyle")
            {
                continue;
            }
            value.push_str(&format!("{namespace}:{local}:{content}"));
        }
        Ok(sheet_watermark::media_fingerprint(value.as_bytes()))
    }

    fn automatic_builtin(&self, id: &str, identity: &str) -> Result<bool, String> {
        let table = identity == "table:normal table";
        if !matches!(
            identity,
            "character:default paragraph font" | "numbering:no list"
        ) && !table
        {
            return Ok(false);
        }
        let style = &self.definitions[id];
        if word_attribute(style, "default") != Some("1")
            || word_attribute(style, "customStyle").is_some_and(|value| value != "0")
            || !markup::unknown_frame(
                style,
                &style
                    .children
                    .iter()
                    .filter(|node| node.namespace == WORD)
                    .map(|node| node.name.as_str())
                    .collect::<Vec<_>>(),
                &["styleId", "type", "default", "customStyle"],
            )
            .is_empty()
        {
            return Ok(false);
        }
        let normal_table = crate::conditional_format_xml::parse(&format!(
            "<w:tblPr xmlns:w=\"{WORD}\"><w:tblInd w:w=\"0\" w:type=\"dxa\"/><w:tblCellMar>\
             <w:top w:w=\"0\" w:type=\"dxa\"/><w:left w:w=\"108\" w:type=\"dxa\"/>\
             <w:bottom w:w=\"0\" w:type=\"dxa\"/><w:right w:w=\"108\" w:type=\"dxa\"/>\
             </w:tblCellMar></w:tblPr>"
        ))?;
        for node in &style.children {
            if node.is(WORD, "tblPr") && table {
                if markup::opaque_fingerprint(node) != markup::opaque_fingerprint(&normal_table) {
                    return Ok(false);
                }
            } else if node.namespace != WORD
                || !matches!(
                    node.name.as_str(),
                    "name" | "uiPriority" | "semiHidden" | "unhideWhenUsed" | "qFormat"
                )
                || !markup::plain_leaf(node, &["val"])
            {
                return Ok(false);
            }
        }
        Ok(!table || child(style, "tblPr").is_some())
    }

    pub(crate) fn equivalent(&self, current: &Self) -> Result<bool, String> {
        if self.defaults_run != current.defaults_run
            || self.defaults_paragraph != current.defaults_paragraph
            || self.unknown_root != current.unknown_root
        {
            return Ok(false);
        }
        let (_, original_character) = self.style_properties(self.default_character.as_deref())?;
        let (_, current_character) =
            current.style_properties(current.default_character.as_deref())?;
        if original_character != current_character {
            return Ok(false);
        }
        let original_default = self
            .default_paragraph
            .as_deref()
            .map(|id| self.identity(id))
            .transpose()?
            .unwrap_or_else(|| "paragraph:normal".into());
        let current_default = current
            .default_paragraph
            .as_deref()
            .map(|id| current.identity(id))
            .transpose()?
            .unwrap_or_else(|| "paragraph:normal".into());
        if original_default != current_default {
            return Ok(false);
        }
        for (id, identity) in &self.identities {
            let candidate = current
                .identities
                .iter()
                .find(|(_, value)| *value == identity);
            let Some((candidate, _)) = candidate else {
                return Ok(false);
            };
            if self.style_identity(id)? != current.style_identity(candidate)? {
                return Ok(false);
            }
        }
        for (id, identity) in &current.identities {
            if !self
                .identities
                .values()
                .any(|original| original == identity)
                && !current.automatic_builtin(id, identity)?
            {
                return Ok(false);
            }
        }
        Ok(true)
    }
}

impl Properties {
    pub(crate) fn encode(&self) -> String {
        let mut value = String::new();
        for (name, content) in &self.0 {
            value.push_str(&format!("{}:{name}{}:{content}", name.len(), content.len()));
        }
        value
    }
}
