//! Native endnotes inherit the destination section's columns. Existing
//! full-width page proofs can still require a derived continuous note section.
//! The complete body inverse retains author sections and rejects native edits.
use std::collections::BTreeSet;

use office_io_common::conditional_format_xml::Element;
use office_io_common::document_watermark::WORD_NS;
use office_io_common::document_watermark_page_flow::{self as flow, Replacement};
use serde_json::Value;

use super::super::section_geometry;
use super::{self as watermark, page_flow};
use crate::ExportError;

const OFFICE_WORD: &str = "http://schemas.microsoft.com/office/word";

struct Target {
    index: usize,
    column_count: usize,
    width: u32,
    height: u32,
    left: u32,
    right: u32,
}

#[derive(Default)]
pub(super) struct Plan {
    targets: Vec<Target>,
    author_count: usize,
    align_native_section_starts: bool,
    processed: bool,
}

impl Plan {
    pub fn register(
        &mut self,
        model: &Value,
        geometry: &section_geometry::Plan,
    ) -> Result<(), ExportError> {
        if self.author_count != 0 || geometry.sections.len() > 40_000 {
            return Err(watermark::invalid("endnote section plan duplicate/budget"));
        }
        self.author_count = geometry.sections.len();
        self.align_native_section_starts = self.author_count > 1
            && geometry
                .endnote_destination_sections(model)
                .into_iter()
                .any(|index| geometry.sections[index].count > 1);
        for &index in geometry.legacy_full_width_endnotes() {
            let section = &geometry.sections[index];
            self.targets.push(Target {
                index,
                column_count: section.count,
                width: section.page.width,
                height: section.page.height,
                left: section.page.left,
                right: section.page.right,
            });
        }
        Ok(())
    }

    pub fn has_pending(&self) -> bool {
        (self.align_native_section_starts || !self.targets.is_empty()) && !self.processed
    }

    pub fn needs_native_settings(&self) -> bool {
        !self.targets.is_empty()
    }

    pub fn final_page_geometry(&self) -> Option<[f64; 3]> {
        let target = self
            .targets
            .last()
            .filter(|target| target.index + 1 == self.author_count)?;
        Some([
            f64::from(target.width) / 15.0,
            f64::from(target.height) / 15.0,
            f64::from(target.width - target.left - target.right) / 15.0,
        ])
    }

    /// Native Word's legacy layout adds an empty note page on small paper when
    /// a multicolumn body ends in a continuous, full-width note section. Keep
    /// the authored settings subtree as an exact inverse of this selective
    /// compatibility projection; unrelated documents use their existing mode.
    pub fn project_settings(
        &self,
        root: &mut Element,
        original: &Element,
        replacements: &mut Vec<Replacement>,
    ) -> Result<(), ExportError> {
        if !self.needs_native_settings() {
            return Ok(());
        }
        if !root.is(WORD_NS, "settings") || !original.is(WORD_NS, "settings") {
            return Err(watermark::invalid("endnote settings have the wrong root"));
        }
        let indices = root
            .children
            .iter()
            .enumerate()
            .filter_map(|(index, child)| child.is(WORD_NS, "compat").then_some(index))
            .collect::<Vec<_>>();
        if indices.len() > 1 {
            return Err(watermark::invalid("duplicate endnote compatibility owner"));
        }
        let index = indices.first().copied().unwrap_or_else(|| {
            root.children
                .iter()
                .position(|child| {
                    child.namespace == WORD_NS
                        && [
                            "docVars",
                            "rsids",
                            "mathPr",
                            "attachedSchema",
                            "themeFontLang",
                            "clrSchemeMapping",
                            "doNotIncludeSubdocsInStats",
                            "doNotAutoCompressPictures",
                            "forceUpgrade",
                            "captions",
                            "readModeInkLockDown",
                            "smartTagType",
                            "schemaLibrary",
                            "shapeDefaults",
                            "doNotEmbedSmartTags",
                            "decimalSymbol",
                            "listSeparator",
                        ]
                        .contains(&child.name.as_str())
                })
                .unwrap_or(root.children.len())
        });
        let mut compat = indices
            .first()
            .map(|index| root.children[*index].clone())
            .unwrap_or_else(|| element("compat"));
        let modes = compat
            .children
            .iter()
            .enumerate()
            .filter_map(|(index, node)| {
                (node.is(WORD_NS, "compatSetting")
                    && node.attribute_ns(WORD_NS, "name") == Some("compatibilityMode")
                    && node.attribute_ns(WORD_NS, "uri") == Some(OFFICE_WORD))
                .then_some(index)
            })
            .collect::<Vec<_>>();
        if modes.len() > 1 {
            return Err(watermark::invalid("duplicate endnote compatibility mode"));
        }
        if let Some(mode_index) = modes.first() {
            let mode = &mut compat.children[*mode_index];
            let version = mode
                .attribute_ns(WORD_NS, "val")
                .and_then(|value| value.parse::<u32>().ok())
                .ok_or_else(|| watermark::invalid("endnote compatibility mode is not numeric"))?;
            if version >= 15 {
                return Ok(());
            }
            // Preserve an author's prefix and any unrelated attributes instead
            // of adding a second attribute with the same expanded name.
            let name = mode
                .attrs
                .keys()
                .find(|name| {
                    name.rsplit(':').next() == Some("val")
                        && mode.attribute_namespaces.get(*name).map(String::as_str) == Some(WORD_NS)
                })
                .cloned()
                .ok_or_else(|| watermark::invalid("endnote compatibility attribute vanished"))?;
            mode.set_attr_ns(WORD_NS, &name, "15");
        } else {
            let mut mode = value("compatSetting", "15");
            mode.set_attr_ns(WORD_NS, "w:name", "compatibilityMode");
            mode.set_attr_ns(WORD_NS, "w:uri", OFFICE_WORD);
            compat.push(mode);
        }
        let original_xml = if indices.is_empty() {
            None
        } else {
            Some(flow::fragment(original, &[index as u32]).map_err(ExportError::invalid)?)
        };
        flow::splice(root, index, usize::from(!indices.is_empty()), vec![compat])
            .map_err(ExportError::invalid)?;
        replacements.push(Replacement {
            path: vec![index as u32],
            projected_count: 1,
            original_xml,
        });
        Ok(())
    }

    pub fn project(
        &mut self,
        root: &mut Element,
        automatic_blanks: &BTreeSet<u32>,
        leading_pages: usize,
    ) -> Result<bool, ExportError> {
        if !self.has_pending() {
            return Ok(false);
        }
        let mut sections = Vec::new();
        page_flow::collect_sections(root, &mut Vec::new(), None, &mut sections);
        if sections.len() != self.author_count + automatic_blanks.len()
            || automatic_blanks
                .iter()
                .any(|index| *index == 0 || *index as usize >= self.author_count)
        {
            return Err(watermark::invalid("endnote native section ownership/count"));
        }
        for target in &self.targets {
            let index = target.index
                + automatic_blanks
                    .iter()
                    .filter(|blank| **blank as usize <= target.index)
                    .count();
            validate(&sections[index].node, target)?;
        }
        if leading_pages != 0
            && (self.final_page_geometry().is_none() || !automatic_blanks.is_empty())
        {
            return Err(watermark::invalid(
                "leading endnote pages have no exclusive final section",
            ));
        }
        // The model writer retains the following author break on the closing
        // section. CT_SectPr.type describes that section's start. Blank-page
        // projection already performs this translation when it is present.
        if automatic_blanks.is_empty() {
            for (index, section) in sections.iter().enumerate() {
                let start = index.checked_sub(1).and_then(|previous| {
                    sections[previous]
                        .node
                        .children
                        .iter()
                        .find(|node| node.is(WORD_NS, "type"))
                        .cloned()
                });
                let owner = flow::owner_mut(root, &section.path).map_err(ExportError::invalid)?;
                owner
                    .replace_children(|node| node.is(WORD_NS, "type"), start.into_iter().collect());
                page_flow::order_properties(owner);
            }
        }
        // Later body insertions cannot invalidate an earlier section address.
        for target in self.targets.iter().rev() {
            let index = target.index
                + automatic_blanks
                    .iter()
                    .filter(|blank| **blank as usize <= target.index)
                    .count();
            let section = &sections[index];
            let current = flow::owner_mut(root, &section.path)
                .map_err(ExportError::invalid)?
                .clone();
            let mut body = current.clone();
            replace(&mut body, "suppressEndnotes", None);
            replace(&mut body, "noEndnote", Some(value("noEndnote", "1")));
            page_flow::order_properties(&mut body);
            let notes = note_section(current, target.index + 1 == self.author_count)?;
            let (closing_index, closing_parent) = section
                .paragraph_path
                .as_ref()
                .unwrap_or(&section.path)
                .split_last()
                .ok_or_else(|| watermark::invalid("endnote closing section address"))?;
            let preceding = tail_paragraph(
                flow::owner_mut(root, closing_parent).map_err(ExportError::invalid)?,
                *closing_index as usize,
                closing_parent,
                0,
            )?;
            if let Some(paragraph) = &section.paragraph_path {
                let closing = flow::owner_mut(root, paragraph).map_err(ExportError::invalid)?;
                if marker_only(closing) {
                    if let Some(preceding) = preceding {
                        attach_section(root, &preceding, body)?;
                        *flow::owner_mut(root, &section.path).map_err(ExportError::invalid)? =
                            notes;
                        minimal_spacing(
                            flow::owner_mut(root, paragraph).map_err(ExportError::invalid)?,
                        )?;
                        continue;
                    }
                }
                *flow::owner_mut(root, &section.path).map_err(ExportError::invalid)? = body;
                let mut carrier = element("p");
                minimal_spacing(&mut carrier)?;
                append_section(&mut carrier, notes)?;
                flow::splice(
                    flow::owner_mut(root, closing_parent).map_err(ExportError::invalid)?,
                    *closing_index as usize + 1,
                    0,
                    vec![carrier],
                )
                .map_err(ExportError::invalid)?;
            } else {
                if let Some(preceding) = preceding {
                    attach_section(root, &preceding, body)?;
                } else {
                    // Word requires a paragraph after a terminal native table.
                    // This one-twip carrier belongs entirely to the inverse;
                    // an earlier author paragraph cannot move that table into
                    // the derived single-column section.
                    let mut carrier = element("p");
                    minimal_spacing(&mut carrier)?;
                    append_section(&mut carrier, body)?;
                    flow::splice(
                        flow::owner_mut(root, closing_parent).map_err(ExportError::invalid)?,
                        *closing_index as usize,
                        0,
                        vec![carrier],
                    )
                    .map_err(ExportError::invalid)?;
                }
                let parent = flow::owner_mut(root, closing_parent).map_err(ExportError::invalid)?;
                let final_index = parent
                    .children
                    .iter()
                    .rposition(|node| node.is(WORD_NS, "sectPr"))
                    .ok_or_else(|| watermark::invalid("endnote final section vanished"))?;
                if leading_pages == 0 {
                    parent.children[final_index] = notes;
                } else {
                    // Word honors a section's next-page start and body paragraph
                    // breaks; keep the note itself native and at document end.
                    let mut notes = notes;
                    replace(&mut notes, "type", Some(value("type", "nextPage")));
                    page_flow::order_properties(&mut notes);
                    let mut carriers = (0..leading_pages)
                        .map(|index| note_page_carrier(index != 0))
                        .collect::<Result<Vec<_>, _>>()?;
                    carriers.push(notes);
                    flow::splice(parent, final_index, 1, carriers).map_err(ExportError::invalid)?;
                }
            }
        }
        self.processed = true;
        Ok(true)
    }
}

fn element(name: &str) -> Element {
    Element::prefixed(WORD_NS, "w", name)
}

fn value(name: &str, val: &str) -> Element {
    let mut node = element(name);
    node.set_attr_ns(WORD_NS, "w:val", val);
    node
}

fn replace(owner: &mut Element, name: &str, node: Option<Element>) {
    owner.replace_children(|child| child.is(WORD_NS, name), node.into_iter().collect());
}

fn validate(section: &Element, target: &Target) -> Result<(), ExportError> {
    for (property, measurements) in [
        ("pgSz", vec![("w", target.width), ("h", target.height)]),
        (
            "pgMar",
            vec![("left", target.left), ("right", target.right)],
        ),
    ] {
        let node = section
            .children
            .iter()
            .find(|node| node.is(WORD_NS, property))
            .ok_or_else(|| watermark::invalid("endnote section page measurement vanished"))?;
        for (name, expected) in measurements {
            if node
                .attribute_ns(WORD_NS, name)
                .and_then(|value| value.parse::<u32>().ok())
                != Some(expected)
            {
                return Err(watermark::invalid(
                    "endnote current native page differs from model",
                ));
            }
        }
    }
    let count = section
        .children
        .iter()
        .find(|node| node.is(WORD_NS, "cols"))
        .and_then(|node| node.attribute_ns(WORD_NS, "num"))
        .and_then(|value| value.parse::<usize>().ok())
        .unwrap_or(1);
    if count != target.column_count {
        return Err(watermark::invalid(
            "endnote current native columns differ from model",
        ));
    }
    Ok(())
}

fn note_section(mut section: Element, final_section: bool) -> Result<Element, ExportError> {
    let mut columns = element("cols");
    for (name, val) in [
        ("num", "1"),
        ("equalWidth", "1"),
        ("space", "0"),
        ("sep", "0"),
    ] {
        columns.set_attr_ns(WORD_NS, &format!("w:{name}"), val);
    }
    replace(&mut section, "cols", Some(columns));
    replace(&mut section, "type", Some(value("type", "continuous")));
    replace(&mut section, "suppressEndnotes", None);
    replace(&mut section, "noEndnote", Some(value("noEndnote", "0")));
    replace(&mut section, "titlePg", None);
    if let Some(numbering) = section
        .children
        .iter_mut()
        .find(|node| node.is(WORD_NS, "pgNumType"))
    {
        let names = numbering
            .attrs
            .keys()
            .filter(|name| {
                name.rsplit(':').next() == Some("start")
                    && numbering
                        .attribute_namespaces
                        .get(*name)
                        .map(String::as_str)
                        == Some(WORD_NS)
            })
            .cloned()
            .collect::<Vec<_>>();
        for name in names {
            numbering.remove_attr(&name);
        }
    }
    let mut properties = section
        .children
        .iter()
        .find(|node| node.is(WORD_NS, "endnotePr"))
        .cloned()
        .unwrap_or_else(|| element("endnotePr"));
    replace(&mut properties, "pos", None);
    flow::splice(
        &mut properties,
        0,
        0,
        vec![value(
            "pos",
            if final_section { "docEnd" } else { "sectEnd" },
        )],
    )
    .map_err(ExportError::invalid)?;
    replace(&mut section, "endnotePr", Some(properties));
    page_flow::order_properties(&mut section);
    Ok(section)
}

fn marker_only(paragraph: &Element) -> bool {
    ![
        "t",
        "delText",
        "instrText",
        "br",
        "tab",
        "ptab",
        "drawing",
        "pict",
        "object",
    ]
    .iter()
    .any(|name| {
        paragraph
            .descendants(name)
            .iter()
            .any(|node| node.namespace == WORD_NS)
    })
}

fn tail_paragraph(
    owner: &Element,
    before: usize,
    parent: &[u32],
    depth: usize,
) -> Result<Option<Vec<u32>>, ExportError> {
    if depth > 64 || before > owner.children.len() {
        return Err(watermark::invalid(
            "endnote terminal paragraph traversal budget/address",
        ));
    }
    for (index, child) in owner.children[..before].iter().enumerate().rev() {
        let mut path = parent.to_vec();
        path.push(index as u32);
        if child.is(WORD_NS, "p") {
            return Ok(child.descendants("sectPr").is_empty().then_some(path));
        }
        if child.is(WORD_NS, "sdt")
            || child.is(WORD_NS, "sdtContent")
            || child.is(WORD_NS, "customXml")
        {
            return tail_paragraph(child, child.children.len(), &path, depth + 1);
        }
        if child.is(WORD_NS, "tbl") || child.is(WORD_NS, "altChunk") {
            return Ok(None);
        }
    }
    Ok(None)
}

fn properties(paragraph: &mut Element) -> Result<&mut Element, ExportError> {
    if !paragraph
        .children
        .iter()
        .any(|node| node.is(WORD_NS, "pPr"))
    {
        flow::splice(paragraph, 0, 0, vec![element("pPr")]).map_err(ExportError::invalid)?;
    }
    paragraph
        .children
        .iter_mut()
        .find(|node| node.is(WORD_NS, "pPr"))
        .ok_or_else(|| watermark::invalid("endnote paragraph properties vanished"))
}

fn append_section(paragraph: &mut Element, section: Element) -> Result<(), ExportError> {
    let properties = properties(paragraph)?;
    if properties
        .children
        .iter()
        .any(|node| node.is(WORD_NS, "sectPr"))
    {
        return Err(watermark::invalid(
            "endnote author paragraph already owns a section",
        ));
    }
    properties.push(section);
    page_flow::order_properties(properties);
    Ok(())
}

fn attach_section(root: &mut Element, path: &[u32], section: Element) -> Result<(), ExportError> {
    let paragraph = flow::owner_mut(root, path).map_err(ExportError::invalid)?;
    if !paragraph.is(WORD_NS, "p") {
        return Err(watermark::invalid(
            "endnote full-width boundary has no native paragraph",
        ));
    }
    append_section(paragraph, section)
}

fn note_page_carrier(break_before: bool) -> Result<Element, ExportError> {
    let mut paragraph = element("p");
    minimal_spacing(&mut paragraph)?;
    let properties = properties(&mut paragraph)?;
    properties.push(value(
        "pageBreakBefore",
        if break_before { "1" } else { "0" },
    ));
    for name in ["keepLines", "widowControl", "snapToGrid"] {
        properties.push(value(name, "0"));
    }
    let mut numbering = element("numPr");
    numbering.push(value("numId", "0"));
    properties.push(numbering);
    properties.push(value("outlineLvl", "9"));
    page_flow::order_properties(properties);
    Ok(paragraph)
}

fn minimal_spacing(paragraph: &mut Element) -> Result<(), ExportError> {
    let properties = properties(paragraph)?;
    let mut spacing = element("spacing");
    for (name, val) in [
        ("before", "0"),
        ("after", "0"),
        ("line", "1"),
        ("lineRule", "exact"),
    ] {
        spacing.set_attr_ns(WORD_NS, &format!("w:{name}"), val);
    }
    replace(properties, "spacing", Some(spacing));
    replace(properties, "keepNext", Some(value("keepNext", "0")));
    page_flow::order_properties(properties);
    Ok(())
}

#[cfg(test)]
#[path = "docx_watermark_endnote_sections_tests.rs"]
mod tests;
