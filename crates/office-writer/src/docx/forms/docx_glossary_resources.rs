//! Rebase only the new building-block content into the glossary's own catalogs.

use std::collections::{BTreeMap, BTreeSet};

use office_io_common::conditional_format_xml::{self as xml, Element};
use office_io_common::document_content_controls::{STRICT_WORD_NAMESPACE, WORD_NAMESPACE};
use office_io_common::document_custom_xml as opc;
use office_io_common::document_drawing_package as native;

use super::super::{NUMBERING_CONTENT_TYPE, STYLES_CONTENT_TYPE};
use crate::{ExportError, opc::Package};

#[path = "docx_glossary_theme.rs"]
mod theme;

pub(super) const MAIN_STYLES: &str = "word/styles.xml";
pub(super) const MAIN_NUMBERING: &str = "word/numbering.xml";
pub(super) const LOCAL_STYLES: &str = "word/glossary/authored-styles.xml";
pub(super) const LOCAL_NUMBERING: &str = "word/glossary/authored-numbering.xml";

pub(super) struct Part {
    pub path: String,
    pub content_type: String,
    pub bytes: Vec<u8>,
}

#[derive(Default)]
pub(super) struct Resources {
    pub styles: Option<Part>,
    pub numbering: Option<Part>,
    pub original_theme: Option<String>,
}

impl Resources {
    pub fn isolated(&self) -> bool {
        self.styles.is_some() || self.numbering.is_some() || self.original_theme.is_some()
    }

    pub fn styles_path(&self) -> &str {
        self.styles.as_ref().map_or(
            if self.isolated() {
                LOCAL_STYLES
            } else {
                MAIN_STYLES
            },
            |part| part.path.as_str(),
        )
    }

    pub fn numbering_path(&self) -> &str {
        self.numbering.as_ref().map_or(
            if self.isolated() {
                LOCAL_NUMBERING
            } else {
                MAIN_NUMBERING
            },
            |part| part.path.as_str(),
        )
    }

    pub fn write(
        &self,
        package: &mut Package,
        authored: &mut [Element],
        styles: &str,
        numbering: &str,
        document_theme: Option<&str>,
    ) -> Result<(), ExportError> {
        if !self.isolated() {
            return Ok(());
        }
        let mut generated_styles = parse_root(styles, "styles")?;
        let mut generated_numbering = parse_root(numbering, "numbering")?;
        let original_styles = read_part(self.styles.as_ref(), "styles")?;
        let original_numbering = read_part(self.numbering.as_ref(), "numbering")?;
        let style_ids = style_ids(original_styles.as_ref(), &generated_styles)?;
        let numbering_ids = NumberingIds::new(original_numbering.as_ref(), &generated_numbering)?;
        if let Some((original, document)) = self.original_theme.as_deref().zip(document_theme) {
            let mut theme = theme::WordTheme::parse(document)?;
            if original != theme.fingerprint() {
                let language = theme::FontLanguages::load(&generated_styles);
                theme.materialize(&mut generated_styles, language)?;
                theme.materialize(&mut generated_numbering, language)?;
                for entry in authored.iter_mut() {
                    theme.materialize(entry, language)?;
                }
            }
        }

        for entry in authored {
            remap_references(entry, &style_ids, &numbering_ids)?;
            if original_styles.is_some() {
                let normal = style_ids.get("Normal").map_or("Normal", String::as_str);
                set_paragraph_defaults(entry, normal);
            }
        }
        for style in generated_styles
            .children
            .iter_mut()
            .filter(|node| word(node, "style"))
        {
            let id = word_attribute(style, "styleId").and_then(|id| style_ids.get(id));
            if let Some(id) = id {
                set_word_attribute(style, "styleId", id);
            }
        }
        for (name, attr, ids) in numbering_ids.groups() {
            for node in generated_numbering
                .children
                .iter_mut()
                .filter(|node| word(node, name))
            {
                let id = numeric_attribute(node, attr)?;
                let mapped = ids.get(&id).map_or(id, |value| *value).to_string();
                set_word_attribute(node, attr, &mapped);
            }
        }
        remap_references(&mut generated_styles, &style_ids, &numbering_ids)?;
        remap_references(&mut generated_numbering, &style_ids, &numbering_ids)?;

        let styles = merge_styles(original_styles, generated_styles);
        let numbering_path = self.numbering_path();
        if let Some(original) = &original_numbering {
            isolate_numbering_picture_ids(original, &mut generated_numbering);
        }
        // Picture bullets use the numbering part's relationship namespace.
        // The target image remains in its existing physical package part.
        alias_numbering_relationships(package, numbering_path, &mut generated_numbering)?;
        let numbering = merge_numbering(original_numbering, generated_numbering);
        write_part(
            package,
            self.styles_path(),
            self.styles.as_ref(),
            STYLES_CONTENT_TYPE,
            styles,
        )?;
        write_part(
            package,
            numbering_path,
            self.numbering.as_ref(),
            NUMBERING_CONTENT_TYPE,
            numbering,
        )
    }
}

pub(super) fn theme_fingerprint(bytes: &[u8]) -> Result<String, ExportError> {
    let (text, _, _) =
        opc::decode_xml_text(bytes, native::MAX_PART_BYTES).map_err(ExportError::invalid)?;
    Ok(theme::WordTheme::parse(&text)?.fingerprint())
}

fn parse_root(text: &str, name: &str) -> Result<Element, ExportError> {
    let root = xml::parse(text).map_err(ExportError::invalid)?;
    if !word(&root, name) {
        return Err(ExportError::invalid(format!(
            "Invalid Word glossary {name} part"
        )));
    }
    Ok(root)
}

fn read_part(part: Option<&Part>, name: &str) -> Result<Option<Element>, ExportError> {
    part.map(|part| {
        let (xml, _, _) = opc::decode_xml_text(&part.bytes, native::MAX_PART_BYTES)
            .map_err(ExportError::invalid)?;
        parse_root(&xml, name)
    })
    .transpose()
}

fn write_part(
    package: &mut Package,
    path: &str,
    source: Option<&Part>,
    mime: &str,
    root: Element,
) -> Result<(), ExportError> {
    root.validate_fragment().map_err(ExportError::invalid)?;
    package.add_xml(
        path,
        source.map_or(mime, |part| part.content_type.as_str()),
        root.render(),
    )
}

fn is_word(namespace: &str) -> bool {
    matches!(namespace, WORD_NAMESPACE | STRICT_WORD_NAMESPACE)
}

fn word(node: &Element, name: &str) -> bool {
    is_word(&node.namespace) && node.name == name
}

fn word_attribute<'a>(node: &'a Element, name: &str) -> Option<&'a str> {
    node.attribute_ns(WORD_NAMESPACE, name)
        .or_else(|| node.attribute_ns(STRICT_WORD_NAMESPACE, name))
}

fn word_attribute_name(node: &Element, local: &str) -> Option<String> {
    node.attribute_namespaces
        .iter()
        .find(|(name, ns)| is_word(ns) && name.rsplit(':').next() == Some(local))
        .map(|(name, _)| name.clone())
}

fn set_word_attribute(node: &mut Element, local: &str, value: &str) {
    let name = word_attribute_name(node, local).unwrap_or_else(|| format!("w:{local}"));
    let namespace = node.namespace.clone();
    node.set_attr_ns(&namespace, &name, value);
}

fn style_ids(
    original: Option<&Element>,
    generated: &Element,
) -> Result<BTreeMap<String, String>, ExportError> {
    let Some(original) = original else {
        return Ok(BTreeMap::new());
    };
    let ids = |root: &Element| {
        root.children
            .iter()
            .filter(|node| word(node, "style"))
            .filter_map(|node| word_attribute(node, "styleId").map(str::to_owned))
            .collect::<Vec<_>>()
    };
    let original_ids = ids(original)
        .into_iter()
        .map(|id| id.to_ascii_lowercase())
        .collect::<BTreeSet<_>>();
    let generated_ids = ids(generated);
    let mut used = original_ids.clone();
    used.extend(generated_ids.iter().map(|id| id.to_ascii_lowercase()));
    if original_ids.len().saturating_add(generated_ids.len()) > 4096 {
        return Err(ExportError::invalid(
            "Combined Word glossary styles exceed the style budget",
        ));
    }
    let mut mapping = BTreeMap::new();
    let mut index = 1;
    for id in generated_ids {
        if !original_ids.contains(&id.to_ascii_lowercase()) {
            continue;
        }
        loop {
            let candidate = format!("OfficeGlossaryStyle{index}");
            index += 1;
            if used.insert(candidate.to_ascii_lowercase()) {
                mapping.insert(id, candidate);
                break;
            }
        }
    }
    Ok(mapping)
}

fn convert_word_namespace(node: &mut Element, namespace: &str) {
    if is_word(&node.namespace) {
        node.namespace = namespace.to_owned();
    }
    for value in node.attribute_namespaces.values_mut() {
        if is_word(value) {
            *value = namespace.to_owned();
        }
    }
    for (name, value) in &mut node.attrs {
        if (name == "xmlns" || name.starts_with("xmlns:")) && is_word(value) {
            *value = namespace.to_owned();
        }
    }
    for child in &mut node.children {
        convert_word_namespace(child, namespace);
    }
}

fn merge_styles(original: Option<Element>, generated: Element) -> Element {
    let Some(mut original) = original else {
        return generated;
    };
    let defaults = generated
        .children
        .iter()
        .find(|node| word(node, "docDefaults"));
    for source in generated.children.iter().filter(|node| word(node, "style")) {
        let mut style = generated.detached_child(source);
        if let Some(name) = word_attribute_name(&style, "default") {
            if word_attribute(&style, "type") == Some("paragraph") {
                merge_paragraph_style_defaults(&mut style, defaults);
            }
            style.remove_attr(&name);
        }
        convert_word_namespace(&mut style, &original.namespace);
        original.push(style);
    }
    original
}

fn merge_paragraph_style_defaults(style: &mut Element, defaults: Option<&Element>) {
    let Some(defaults) = defaults else {
        return;
    };
    for (name, container) in [("pPr", "pPrDefault"), ("rPr", "rPrDefault")] {
        let Some(properties) = defaults
            .children
            .iter()
            .find(|node| word(node, container))
            .and_then(|container| container.children.iter().find(|node| word(node, name)))
        else {
            continue;
        };
        let mut merged = properties.clone();
        if let Some(current) = style.children.iter().find(|node| word(node, name)) {
            for property in &current.children {
                merged.replace_children(
                    |child| child.namespace == property.namespace && child.name == property.name,
                    vec![property.clone()],
                );
            }
            style.replace_children(|node| word(node, name), vec![merged]);
        } else {
            style.insert_before(|node| name == "pPr" && word(node, "rPr"), merged);
        }
    }
}

fn set_paragraph_defaults(node: &mut Element, normal: &str) {
    if word(node, "p") {
        let namespace = node.namespace.clone();
        if !node.children.iter().any(|child| word(child, "pPr")) {
            node.insert_before(|_| true, Element::prefixed(&namespace, "w", "pPr"));
        }
        if let Some(properties) = node.children.iter_mut().find(|child| word(child, "pPr")) {
            if !properties
                .children
                .iter()
                .any(|child| word(child, "pStyle"))
            {
                let mut style = Element::prefixed(&namespace, "w", "pStyle");
                style.set_attr_ns(&namespace, "w:val", normal);
                properties.insert_before(|_| true, style);
            }
        }
    }
    for child in &mut node.children {
        set_paragraph_defaults(child, normal);
    }
}

#[derive(Default)]
struct NumberingIds {
    pictures: BTreeMap<i64, i64>,
    abstracts: BTreeMap<i64, i64>,
    instances: BTreeMap<i64, i64>,
}

impl NumberingIds {
    fn new(original: Option<&Element>, generated: &Element) -> Result<Self, ExportError> {
        let Some(original) = original else {
            return Ok(Self::default());
        };
        Ok(Self {
            pictures: allocate_numbers(original, generated, "numPicBullet", "numPicBulletId", 0)?,
            abstracts: allocate_numbers(original, generated, "abstractNum", "abstractNumId", 0)?,
            instances: allocate_numbers(original, generated, "num", "numId", 1)?,
        })
    }

    fn groups(&self) -> [(&'static str, &'static str, &BTreeMap<i64, i64>); 3] {
        [
            ("numPicBullet", "numPicBulletId", &self.pictures),
            ("abstractNum", "abstractNumId", &self.abstracts),
            ("num", "numId", &self.instances),
        ]
    }
}

fn numeric_attribute(node: &Element, attribute: &str) -> Result<i64, ExportError> {
    word_attribute(node, attribute)
        .and_then(|value| value.parse().ok())
        .ok_or_else(|| {
            ExportError::invalid(format!("Invalid Word glossary numbering ID {attribute}"))
        })
}

fn allocate_numbers(
    original: &Element,
    generated: &Element,
    name: &str,
    attribute: &str,
    first: i64,
) -> Result<BTreeMap<i64, i64>, ExportError> {
    let ids = |root: &Element| -> Result<BTreeSet<i64>, ExportError> {
        root.children
            .iter()
            .filter(|node| word(node, name))
            .map(|node| numeric_attribute(node, attribute))
            .collect()
    };
    let native = ids(original)?;
    let generated = ids(generated)?;
    let mut used = native.union(&generated).copied().collect::<BTreeSet<_>>();
    let mut next = first;
    let mut mapping = BTreeMap::new();
    for id in generated.intersection(&native) {
        while !used.insert(next) {
            next += 1;
        }
        mapping.insert(*id, next);
    }
    Ok(mapping)
}

fn remap_references(
    node: &mut Element,
    styles: &BTreeMap<String, String>,
    numbering: &NumberingIds,
) -> Result<(), ExportError> {
    if is_word(&node.namespace) {
        let numbers = match node.name.as_str() {
            "lvlPicBulletId" => Some(&numbering.pictures),
            "abstractNumId" => Some(&numbering.abstracts),
            "numId" | "numIdMacAtCleanup" => Some(&numbering.instances),
            _ => None,
        };
        if let Some(numbers) = numbers.filter(|numbers| !numbers.is_empty()) {
            let id = numeric_attribute(node, "val")?;
            if let Some(id) = numbers.get(&id) {
                set_word_attribute(node, "val", &id.to_string());
            }
        } else if matches!(
            node.name.as_str(),
            "tblStyle"
                | "pStyle"
                | "rStyle"
                | "basedOn"
                | "next"
                | "link"
                | "styleLink"
                | "numStyleLink"
        ) && let Some(id) = word_attribute(node, "val").and_then(|id| styles.get(id))
        {
            set_word_attribute(node, "val", id);
        }
    }
    for child in &mut node.children {
        remap_references(child, styles, numbering)?;
    }
    Ok(())
}

fn merge_numbering(original: Option<Element>, generated: Element) -> Element {
    let Some(mut original) = original else {
        return generated;
    };
    for (name, later) in [
        (
            "numPicBullet",
            &["abstractNum", "num", "numIdMacAtCleanup"][..],
        ),
        ("abstractNum", &["num", "numIdMacAtCleanup"][..]),
        ("num", &["numIdMacAtCleanup"][..]),
    ] {
        for node in generated.children.iter().filter(|node| word(node, name)) {
            let mut node = generated.detached_child(node);
            convert_word_namespace(&mut node, &original.namespace);
            original.insert_before(|other| later.iter().any(|name| word(other, name)), node);
        }
    }
    original
}

const VML: &str = "urn:schemas-microsoft-com:vml";
const VML_OFFICE: &str = "urn:schemas-microsoft-com:office:office";

fn is_vml_shape(node: &Element) -> bool {
    node.namespace == VML && matches!(node.name.as_str(), "shape" | "shapetype" | "group")
}

fn isolate_numbering_picture_ids(original: &Element, authored: &mut Element) {
    fn collect(node: &Element, output: &mut BTreeSet<String>) {
        if is_vml_shape(node) {
            for id in [
                node.attribute_ns("", "id"),
                node.attribute_ns(VML_OFFICE, "spid"),
            ]
            .into_iter()
            .flatten()
            {
                output.insert(id.to_owned());
            }
        }
        for child in &node.children {
            collect(child, output);
        }
    }

    fn rebind(node: &mut Element, map: &BTreeMap<String, String>) {
        if is_vml_shape(node) {
            for (key, value) in &mut node.attrs {
                let namespace = node
                    .attribute_namespaces
                    .get(key)
                    .map_or("", String::as_str);
                match (namespace, key.rsplit(':').next()) {
                    ("", Some("id")) | (VML_OFFICE, Some("spid")) => {
                        if let Some(id) = map.get(value) {
                            *value = id.clone();
                        }
                    }
                    ("", Some("type")) => {
                        if let Some(id) = value.strip_prefix('#').and_then(|id| map.get(id)) {
                            *value = format!("#{id}");
                        }
                    }
                    _ => {}
                }
            }
        }
        for child in &mut node.children {
            rebind(child, map);
        }
    }

    let mut retained = BTreeSet::new();
    collect(original, &mut retained);
    let mut new_ids = BTreeSet::new();
    collect(authored, &mut new_ids);
    let mut occupied = retained.union(&new_ids).cloned().collect::<BTreeSet<_>>();
    let mut mapping = BTreeMap::new();
    let mut next = 1001;
    for id in retained.intersection(&new_ids) {
        let prefix = if id.starts_with("_x0000_t") { 't' } else { 's' };
        loop {
            let candidate = format!("_x0000_{prefix}{next}");
            next += 1;
            if occupied.insert(candidate.clone()) {
                mapping.insert(id.clone(), candidate);
                break;
            }
        }
    }
    if !mapping.is_empty() {
        rebind(authored, &mapping);
    }
}

fn alias_numbering_relationships(
    package: &mut Package,
    path: &str,
    numbering: &mut Element,
) -> Result<(), ExportError> {
    fn visit(
        node: &mut Element,
        package: &mut Package,
        path: &str,
        aliases: &mut BTreeMap<String, String>,
        next: &mut usize,
    ) -> Result<(), ExportError> {
        for (name, value) in &mut node.attrs {
            let namespace = node.attribute_namespaces.get(name).map(String::as_str);
            if !matches!(namespace, Some(native::REL_NS | native::STRICT_REL_NS))
                && !(namespace == Some(VML_OFFICE) && name.rsplit(':').next() == Some("relid"))
            {
                continue;
            }
            if let Some(alias) = aliases.get(value) {
                *value = alias.clone();
                continue;
            }
            let alias = loop {
                let alias = format!("rIdGlossaryNumbering{next}");
                *next += 1;
                if !package.contains_relationship(Some(path), &alias) {
                    break alias;
                }
            };
            package.alias_generated_relationship(MAIN_NUMBERING, value, path, &alias)?;
            aliases.insert(value.clone(), alias.clone());
            *value = alias;
        }
        for child in &mut node.children {
            visit(child, package, path, aliases, next)?;
        }
        Ok(())
    }
    visit(numbering, package, path, &mut BTreeMap::new(), &mut 1)
}
