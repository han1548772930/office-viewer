//! Real native paragraph boundaries for physical continuation-page anchors.
//! Original native fragments remain separate from their disposable projection.
use super::{CONTENT_NAMESPACES, note_break_projection};
use crate::ExportError;
use crate::opc::Package;
use office_io_common::conditional_format_xml::{self as native, Content, Element};
use office_io_common::document_custom_xml as opc;
use office_io_common::document_watermark::{Scope, Source, WORD_NS};
use office_io_common::document_watermark_page_flow::{
    self as flow, DerivedLink, PageFlow, Replacement,
};
use std::collections::{BTreeMap, BTreeSet};
#[path = "docx_watermark_empty_page_flow.rs"]
mod empty_flow;
pub(super) use empty_flow::{
    BreakSource, attach as attach_break_events, normalization as break_normalization,
    placement as break_placement,
};
#[path = "docx_watermark_native_flow.rs"]
mod native_flow;
#[path = "docx_watermark_repeated_field_references.rs"]
mod repeated_field_references;
#[cfg(test)]
#[path = "docx_watermark_repeated_identity_tests.rs"]
mod repeated_identity_tests;
#[path = "docx_watermark_repeated_legacy_ids.rs"]
mod repeated_legacy_ids;
#[path = "docx_watermark_table_flow.rs"]
mod table_flow;
pub(super) use table_flow::Continuation as TableContinuation;

fn invalid(detail: &str) -> ExportError {
    ExportError::invalid(format!("DOCX_WATERMARK_PAGE_FLOW_INVALID: {detail}"))
}
fn word(node: &Element, name: &str) -> bool {
    node.is(WORD_NS, name)
}
pub(super) fn element(name: &str) -> Element {
    Element::prefixed(WORD_NS, "w", name)
}
pub(super) fn value(name: &str, value: &str) -> Element {
    let mut node = element(name);
    node.set_attr_ns(WORD_NS, "w:val", value);
    node
}
pub(super) fn replace_property(properties: &mut Element, name: &str, replacement: Element) {
    properties.replace_children(|node| word(node, name), vec![replacement]);
    order_properties(properties);
}
/// CT_PPr / CT_SectPr sequence order (ISO/IEC 29500-1, Open XML SDK schema).
/// Unknown extension children and every mixed-content slot stay in place;
/// only known property children are exchanged between their existing slots.
pub(super) fn order_properties(properties: &mut Element) {
    if properties.namespace != WORD_NS {
        return;
    }
    let order: &[&str] = match properties.name.as_str() {
        "pPr" => &[
            "pStyle",
            "keepNext",
            "keepLines",
            "pageBreakBefore",
            "framePr",
            "widowControl",
            "numPr",
            "suppressLineNumbers",
            "pBdr",
            "shd",
            "tabs",
            "suppressAutoHyphens",
            "kinsoku",
            "wordWrap",
            "overflowPunct",
            "topLinePunct",
            "autoSpaceDE",
            "autoSpaceDN",
            "bidi",
            "adjustRightInd",
            "snapToGrid",
            "spacing",
            "ind",
            "contextualSpacing",
            "mirrorIndents",
            "suppressOverlap",
            "jc",
            "textDirection",
            "textAlignment",
            "textboxTightWrap",
            "outlineLvl",
            "divId",
            "cnfStyle",
            "rPr",
            "sectPr",
            "pPrChange",
        ],
        "sectPr" => &[
            "headerReference",
            "footerReference",
            "footnotePr",
            "endnotePr",
            "type",
            "pgSz",
            "pgMar",
            "paperSrc",
            "pgBorders",
            "lnNumType",
            "pgNumType",
            "cols",
            "formProt",
            "vAlign",
            "noEndnote",
            "titlePg",
            "textDirection",
            "bidi",
            "rtlGutter",
            "docGrid",
            "printerSettings",
            "sectPrChange",
        ],
        "tcPr" => &[
            "cnfStyle",
            "tcW",
            "gridSpan",
            "hMerge",
            "vMerge",
            "tcBorders",
            "shd",
            "noWrap",
            "tcMar",
            "textDirection",
            "tcFitText",
            "vAlign",
            "hideMark",
            "headers",
            "cellIns",
            "cellDel",
            "cellMerge",
            "tcPrChange",
        ],
        "trPr" => &[
            "cnfStyle",
            "divId",
            "gridBefore",
            "gridAfter",
            "wBefore",
            "wAfter",
            "cantSplit",
            "trHeight",
            "tblHeader",
            "tblCellSpacing",
            "jc",
            "hidden",
            "ins",
            "del",
            "trPrChange",
        ],
        "numPr" => &["ilvl", "numId", "numberingChange", "ins"],
        _ => return,
    };
    let rank = |child: &Element| {
        (child.namespace == WORD_NS)
            .then(|| order.iter().position(|name| *name == child.name))
            .flatten()
    };
    let slots = properties
        .content
        .iter()
        .filter_map(|content| {
            let Content::Child(index) = content else {
                return None;
            };
            rank(properties.children.get(*index)?).map(|rank| (*index, rank))
        })
        .collect::<Vec<_>>();
    let mut ordered = slots
        .iter()
        .map(|(index, rank)| (*rank, properties.children[*index].clone()))
        .collect::<Vec<_>>();
    ordered.sort_by_key(|(rank, _)| *rank);
    for ((index, _), (_, child)) in slots.into_iter().zip(ordered) {
        properties.children[index] = child;
    }
}
fn has_marker(node: &Element, markers: &BTreeSet<String>) -> bool {
    word(node, "drawing")
        && node
            .children
            .iter()
            .filter(|node| node.name == "anchor")
            .any(|anchor| {
                anchor.children.iter().any(|property| {
                    property.name == "docPr"
                        && property
                            .attribute_ns("", "id")
                            .is_some_and(|id| markers.contains(id))
                })
            })
        || node.children.iter().any(|child| has_marker(child, markers))
}
fn marker_run(node: &Element, markers: &BTreeSet<String>) -> bool {
    word(node, "r")
        && node.children.len() == 1
        && word(&node.children[0], "drawing")
        && has_marker(node, markers)
}
fn has_source_bookmark(node: &Element, bookmarks: &BTreeMap<String, String>) -> bool {
    (word(node, "bookmarkStart") || word(node, "bookmarkEnd"))
        && node
            .attribute_ns(WORD_NS, "id")
            .is_some_and(|id| bookmarks.contains_key(id))
        || node
            .children
            .iter()
            .any(|child| has_source_bookmark(child, bookmarks))
}
fn strip_source_bookmarks(
    node: &mut Element,
    bookmarks: &BTreeMap<String, String>,
) -> Result<(), ExportError> {
    fn count(
        node: &Element,
        expected: &BTreeMap<String, String>,
        starts: &mut BTreeSet<String>,
        ends: &mut BTreeSet<String>,
        depth: usize,
    ) -> Result<(), ExportError> {
        if depth > 64 {
            return Err(invalid("conditional source bookmark nesting"));
        }
        if let Some(id) = node
            .attribute_ns(WORD_NS, "id")
            .filter(|id| expected.contains_key(*id))
        {
            if word(node, "bookmarkStart") {
                if node.attribute_ns(WORD_NS, "name") != expected.get(id).map(String::as_str)
                    || !starts.insert(id.into())
                {
                    return Err(invalid("conditional source bookmark identity/name"));
                }
            } else if word(node, "bookmarkEnd") && !ends.insert(id.into()) {
                return Err(invalid("conditional source bookmark closing identity"));
            }
        }
        for child in &node.children {
            count(child, expected, starts, ends, depth + 1)?;
        }
        Ok(())
    }
    let mut starts = BTreeSet::new();
    let mut ends = BTreeSet::new();
    count(node, bookmarks, &mut starts, &mut ends, 0)?;
    if starts != bookmarks.keys().cloned().collect() || ends != starts {
        return Err(invalid(
            "conditional source bookmarks require complete native pairs",
        ));
    }
    fn remove(node: &mut Element, bookmarks: &BTreeMap<String, String>) {
        node.replace_children(
            |child| {
                (word(child, "bookmarkStart") || word(child, "bookmarkEnd"))
                    && child
                        .attribute_ns(WORD_NS, "id")
                        .is_some_and(|id| bookmarks.contains_key(id))
            },
            Vec::new(),
        );
        for child in &mut node.children {
            remove(child, bookmarks);
        }
    }
    remove(node, bookmarks);
    Ok(())
}

#[derive(Default)]
pub(super) struct Plan {
    markers: BTreeMap<String, BTreeSet<String>>,
    styles: BTreeMap<String, String>,
    next_style: u32,
    blanks: BTreeMap<u32, Blank>,
    blank_links: Vec<DerivedLink>,
    tables: table_flow::Planner,
    next_control: u32,
    next_repeated_drawing: u32,
    legacy_drawing_ids: BTreeSet<String>,
    line_origins: BTreeMap<String, BTreeMap<String, Option<f64>>>,
    bound_stores: BTreeSet<String>,
    source_bookmarks: BTreeMap<String, BTreeMap<String, String>>,
    empty_parts: BTreeSet<String>,
    note_decorations: super::note_decoration_projection::Plan,
    note_breaks: super::note_break_projection::Plan,
    endnote_sections: super::endnote_sections::Plan,
}
struct Blank {
    page_index: u32,
    page_number: u32,
    following_page_number: u32,
    width: f64,
    height: f64,
    drawings: Vec<Element>,
    drawing_ids: Vec<String>,
}
impl Plan {
    pub fn endnote_sections(
        &mut self,
        model: &serde_json::Value,
        geometry: &super::super::section_geometry::Plan,
    ) -> Result<(), ExportError> {
        self.endnote_sections.register(model, geometry)
    }
    pub fn note_break_projections(
        &mut self,
        sources: Vec<super::note_break_projection::Projection>,
        model: &serde_json::Value,
        context: &super::super::WriteContext<'_>,
    ) -> Result<Vec<(String, super::PhysicalEvent)>, ExportError> {
        self.note_breaks.register(sources, model, context)
    }
    pub fn note_decoration_projections(
        &mut self,
        sources: Vec<super::note_decoration_projection::Projection>,
        model: &serde_json::Value,
        context: &super::super::WriteContext<'_>,
        anchors: &[super::PageAnchor],
    ) -> Result<(), ExportError> {
        self.note_decorations
            .register(sources, model, context, anchors)
    }
    pub fn empty_part(&mut self, owner: &str) {
        self.empty_parts.insert(owner.into());
    }
    pub fn source_bookmark(&mut self, owner: &str, id: u32, name: &str) -> Result<(), ExportError> {
        if ![
            "word/document.xml",
            "word/footnotes.xml",
            "word/endnotes.xml",
        ]
        .contains(&owner)
            || id == 0
            || !office_io_common::document_bookmarks::valid_native_name(name)
        {
            return Err(invalid("conditional source bookmark owner/identity"));
        }
        if self
            .source_bookmarks
            .entry(owner.into())
            .or_default()
            .insert(id.to_string(), name.into())
            .is_some()
        {
            return Err(invalid("duplicate conditional source bookmark"));
        }
        Ok(())
    }
    pub fn original_layout_xml(&self, part: &str, xml: &str) -> Result<String, ExportError> {
        let mut root = native::parse(xml).map_err(ExportError::invalid)?;
        if let Some(bookmarks) = self.source_bookmarks.get(part) {
            strip_source_bookmarks(&mut root, bookmarks)?;
        }
        empty_flow::strip_private(&mut root);
        table_flow::strip_private(&mut root);
        super::note_break_projection::strip_private(&mut root);
        Ok(root.render())
    }
    pub fn source_line(
        &mut self,
        owner: &str,
        drawing: u32,
        top: Option<f64>,
    ) -> Result<(), ExportError> {
        if top.is_some_and(|top| !top.is_finite() || !(0.0..=1e6).contains(&top)) {
            return Err(invalid("physical source line geometry"));
        }
        if self
            .line_origins
            .entry(owner.into())
            .or_default()
            .insert(drawing.to_string(), top)
            .is_some()
        {
            return Err(invalid("physical source line drawing identity"));
        }
        Ok(())
    }
    pub fn continuation(&mut self, owner: &str, drawing_id: u32) {
        self.markers
            .entry(owner.into())
            .or_default()
            .insert(drawing_id.to_string());
    }
    pub fn has_pending(&self) -> bool {
        !self.markers.is_empty()
            || !self.blanks.is_empty()
            || self.tables.has_pending()
            || !self.source_bookmarks.is_empty()
            || !self.empty_parts.is_empty()
            || self.note_decorations.has_pending()
            || self.note_breaks.has_pending()
            || self.endnote_sections.has_pending()
    }
    pub fn table_continuation(
        &mut self,
        owner: &str,
        page: u32,
        cursor: TableContinuation,
        drawing: u32,
    ) -> Result<Vec<table_flow::Placement>, ExportError> {
        self.tables.register(owner, page, cursor, drawing)
    }
    pub fn table_page_carrier(
        &mut self,
        owner: &str,
        page: u32,
        cursor: TableContinuation,
        drawing: Option<u32>,
        xml: &str,
    ) -> Result<Vec<table_flow::Placement>, ExportError> {
        self.tables
            .register_carrier(owner, page, cursor, drawing, xml)
    }
    pub fn blank_page(
        &mut self,
        package: &mut Package,
        section: u32,
        page_index: u32,
        page_number: u32,
        following_page_number: u32,
        width: f64,
        height: f64,
        drawing_id: u32,
        drawing: String,
    ) -> Result<(), ExportError> {
        if self.blank_links.is_empty() {
            for (kind, root) in [("header", "hdr"), ("footer", "ftr")] {
                let mut index = 1u32;
                let (part, id) = loop {
                    let part = format!("word/officeWatermarkBlank{kind}{index}.xml");
                    let id = format!("rIdOfficeWatermarkBlank{kind}{index}");
                    if !package.contains_part(&part)
                        && !package.contains_relationship(Some("word/document.xml"), &id)
                    {
                        break (part, id);
                    }
                    index = index
                        .checked_add(1)
                        .ok_or_else(|| invalid("blank story identity overflow"))?;
                };
                let xml = format!(
                    "<w:{root} xmlns:w=\"{WORD_NS}\"><w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"1\" w:lineRule=\"exact\"/></w:pPr></w:p></w:{root}>"
                );
                let target = part
                    .strip_prefix("word/")
                    .ok_or_else(|| invalid("blank story base"))?;
                let relationship_type = format!(
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}"
                );
                let mut relation = Element::new(opc::RELATIONSHIP_NAMESPACE, "Relationship");
                relation.set_attr("Id", &id);
                relation.set_attr("Type", &relationship_type);
                relation.set_attr("Target", target);
                package.add_xml(
                    &part,
                    &format!(
                        "application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml"
                    ),
                    xml.clone(),
                )?;
                package.add_relationship(
                    Some("word/document.xml"),
                    &id,
                    &relationship_type,
                    target,
                    false,
                )?;
                self.blank_links.push(DerivedLink {
                    relationship_id: id,
                    part_name: part,
                    kind: kind.into(),
                    relationship_signature: flow::signature(&relation),
                    part_signature: flow::signature(
                        &native::parse(&xml).map_err(ExportError::invalid)?,
                    ),
                });
            }
        }
        let previous = self.blanks.entry(section).or_insert_with(|| Blank {
            page_index,
            page_number,
            following_page_number,
            width,
            height,
            drawings: Vec::new(),
            drawing_ids: Vec::new(),
        });
        if previous.page_index != page_index
            || previous.page_number != page_number
            || previous.following_page_number != following_page_number
            || previous.width != width
            || previous.height != height
        {
            return Err(invalid(
                "one automatic blank section has conflicting page inputs",
            ));
        }
        previous
            .drawings
            .push(native::parse(&drawing).map_err(ExportError::invalid)?);
        previous.drawing_ids.push(drawing_id.to_string());
        Ok(())
    }
    fn continuation_style(&mut self, base: &str) -> Result<String, ExportError> {
        if let Some((id, _)) = self
            .styles
            .iter()
            .find(|(_, previous)| previous.as_str() == base)
        {
            return Ok(id.clone());
        }
        self.next_style = self
            .next_style
            .checked_add(1)
            .ok_or_else(|| invalid("continuation style identity overflow"))?;
        let id = format!(
            "OfficeStudioWatermarkContinuation{}",
            1_610_612_736u32
                .checked_add(self.next_style)
                .ok_or_else(|| invalid("continuation style identity overflow"))?
        );
        self.styles.insert(id.clone(), base.into());
        Ok(id)
    }
    /// Update the real native drawing proof before capturing original layout
    /// sources or inverse fragments. A restored original therefore still owns
    /// the same proven drawing that the parser subsequently removes.
    pub fn prepare_native_carriers(
        &mut self,
        package: &mut Package,
        source: &mut Source,
    ) -> Result<usize, ExportError> {
        self.tables.prepare(package)?;
        let mut count = 0usize;
        if self.has_pending()
            || source.author.rules.iter().any(|rule| {
                matches!(
                    rule.scope,
                    office_io_common::document_watermark::Scope::Pages { .. }
                ) || rule.placement.is_some()
            })
        {
            // Binding refresh can reflow the document even if this selected
            // page starts at offset zero, or has no native continuation patch.
            let mut parts = BTreeSet::from([
                "word/document.xml".to_owned(),
                "word/footnotes.xml".to_owned(),
                "word/endnotes.xml".to_owned(),
            ]);
            parts.extend(
                source
                    .projections
                    .iter()
                    .map(|proof| proof.part_name.clone()),
            );
            for part in parts {
                if let Some(bytes) = package.xml_bytes(&part)? {
                    let xml = opc::decode_xml(bytes).map_err(ExportError::invalid)?.0;
                    native_flow::binding_stores(
                        &native::parse(&xml).map_err(ExportError::invalid)?,
                        &mut self.bound_stores,
                        0,
                    )?;
                }
            }
        }
        for (part, origins) in &self.line_origins {
            let markers = self.markers.get(part).cloned().unwrap_or_default();
            let mut pending = self.tables.drawings_for(part);
            pending.extend(markers.iter().cloned());
            let authored = origins.keys().cloned().collect();
            package.rewrite_xml(part, |xml| {
                let mut root = native::parse(xml).map_err(ExportError::invalid)?;
                let mut signatures = BTreeMap::new();
                native_flow::binding_stores(&root, &mut self.bound_stores, 0)?;
                native_flow::prepare(
                    part,
                    &mut root,
                    &self.tables,
                    origins,
                    &markers,
                    part != "word/document.xml",
                    false,
                    &mut signatures,
                    0,
                )?;
                native_flow::compact_unbroken_controls(&mut root, &pending, &authored)?;
                for (id, signature) in signatures {
                    let mut proofs = source
                        .projections
                        .iter_mut()
                        .filter(|proof| proof.part_name == *part && proof.drawing_id == id)
                        .collect::<Vec<_>>();
                    let [proof] = proofs.as_mut_slice() else {
                        return Err(invalid(
                            "native line carrier must have one authored projection proof",
                        ));
                    };
                    proof.native_signature = signature;
                    count += 1;
                }
                Ok(root.render())
            })?;
        }
        Ok(count)
    }
    pub fn project(
        &mut self,
        package: &mut Package,
        source: &mut Source,
        next_control: &mut u32,
    ) -> Result<(), ExportError> {
        self.next_control = *next_control;
        self.tables.prepare(package)?;
        let table_keys = self.tables.key_map().clone();
        let mut markers = std::mem::take(&mut self.markers);
        if !self.blanks.is_empty() || self.endnote_sections.has_pending() {
            markers.entry("word/document.xml".into()).or_default();
        }
        if self.endnote_sections.needs_native_settings() {
            markers.entry("word/settings.xml".into()).or_default();
        }
        for part in self.tables.parts() {
            markers.entry(part.clone()).or_default();
        }
        for part in self.source_bookmarks.keys() {
            markers.entry(part.clone()).or_default();
        }
        for part in &self.empty_parts {
            markers.entry(part.clone()).or_default();
        }
        if self.note_decorations.has_pending() {
            markers.entry("word/footnotes.xml".into()).or_default();
        }
        for part in self.note_breaks.parts() {
            markers.entry(part.clone()).or_default();
        }
        let mut leading_endnote_pages = None;
        let exclusive_endnote_geometry = self.endnote_sections.final_page_geometry().filter(|_| {
            // Do not move physical sources owned by blank/header, footnote or
            // page-scoped watermark projections across story boundaries.
            self.blanks.is_empty()
                && !package.contains_part("word/footnotes.xml")
                && !source.author.rules.iter().any(|rule| {
                    matches!(rule.scope, Scope::Pages { .. }) || rule.placement.is_some()
                })
        });
        if !markers.is_empty() {
            for (path, _, bytes) in package
                .xml_parts()
                .filter(|(path, _, _)| path.starts_with("word/"))
            {
                let xml = office_io_common::document_custom_xml::decode_xml(bytes)
                    .map_err(ExportError::invalid)?
                    .0;
                let root = native::parse(&xml).map_err(|error| {
                    invalid(&format!("native drawing identity source {path}: {error}"))
                })?;
                self.reserve_drawing_ids(&root)?;
                if path == note_break_projection::ENDNOTES_PART {
                    leading_endnote_pages = exclusive_endnote_geometry.and_then(|page| {
                        self.note_breaks
                            .leading_pages(&root, page)
                            .map(|leading| (page, leading))
                    });
                }
            }
        }
        for (part, markers) in markers {
            package.rewrite_xml(&part, |xml| {
                let mut root = native::parse(xml).map_err(ExportError::invalid)?;
                let mut original = root.clone();
                if let Some(bookmarks) = self.source_bookmarks.get(&part) {
                    strip_source_bookmarks(&mut original, bookmarks)?;
                }
                empty_flow::strip_private(&mut original);
                table_flow::strip_private(&mut original);
                super::note_break_projection::strip_private(&mut original);
                let original_signature = flow::signature(&original);
                self.reserve_native_ids(&root)?;
                let mut replacements = Vec::new();
                let mut consumed = BTreeSet::new();
                self.visit(
                    &part,
                    &table_keys,
                    &mut root,
                    &original,
                    &mut Vec::new(),
                    &mut Vec::new(),
                    false,
                    part != "word/document.xml",
                    &markers,
                    &mut consumed,
                    &mut replacements,
                )?;
                native_flow::compact_controls(&mut root, &markers)?;
                let note_decorations = std::mem::take(&mut self.note_decorations);
                note_decorations.project(&part, &mut root, &original, &mut replacements, self)?;
                self.note_decorations = note_decorations;
                self.note_breaks.project(
                    &part,
                    &mut root,
                    &original,
                    &mut replacements,
                    leading_endnote_pages,
                )?;
                if part == "word/settings.xml" {
                    self.endnote_sections.project_settings(
                        &mut root,
                        &original,
                        &mut replacements,
                    )?;
                }
                if consumed != markers {
                    return Err(invalid(
                        "some continuation page markers have no native paragraph",
                    ));
                }
                table_flow::strip_private(&mut root);
                let mut derived_links = Vec::new();
                let mut derived_drawing_ids = Vec::new();
                if part == "word/document.xml"
                    && (!self.blanks.is_empty() || self.endnote_sections.has_pending())
                {
                    let body_index = original
                        .children
                        .iter()
                        .position(|node| word(node, "body"))
                        .ok_or_else(|| invalid("blank page has no native body"))?;
                    if !self.blanks.is_empty() {
                        self.project_blanks(&mut root)?;
                    }
                    self.endnote_sections.project(
                        &mut root,
                        &self.blanks.keys().copied().collect(),
                        leading_endnote_pages.map_or(0, |(_, leading)| leading.count),
                    )?;
                    // One body inverse owns the section and carrier edits. If
                    // leading endnote breaks moved here, the reader checks it
                    // and the whole-note inverse before publishing either part.
                    replacements = vec![Replacement {
                        path: vec![body_index as u32],
                        projected_count: 1,
                        original_xml: Some(
                            flow::fragment(&original, &[body_index as u32])
                                .map_err(ExportError::invalid)?,
                        ),
                    }];
                    derived_links.clone_from(&self.blank_links);
                    derived_drawing_ids.extend(
                        self.blanks
                            .values()
                            .flat_map(|blank| blank.drawing_ids.iter().cloned()),
                    );
                }
                if !replacements.is_empty() {
                    let projected_drawings = source
                        .projections
                        .iter()
                        .filter(|proof| proof.part_name == part)
                        .map(|proof| proof.drawing_id.clone())
                        .collect::<BTreeSet<_>>();
                    let mut original_drawings = BTreeSet::new();
                    native_flow::contained_drawings(
                        &original,
                        &projected_drawings,
                        &mut original_drawings,
                        0,
                    )?;
                    // A staged table/empty-page carrier is absent from the author
                    // subtree. Its proof must leave with the complete inverse.
                    derived_drawing_ids
                        .extend(projected_drawings.difference(&original_drawings).cloned());
                    derived_drawing_ids.sort();
                    derived_drawing_ids.dedup();
                    source.page_flows.push(PageFlow {
                        part_name: part.clone(),
                        original_signature,
                        projected_signature: flow::signature(&root),
                        replacements,
                        derived_links,
                        derived_drawing_ids,
                    });
                }
                Ok(root.render())
            })?;
        }
        if self.tables.has_pending() {
            return Err(invalid(
                "some table continuations have no complete native source table",
            ));
        }
        *next_control = self.next_control;
        if self.note_breaks.has_pending() {
            return Err(invalid(
                "some note breaks have no complete native source owner",
            ));
        }
        if self.endnote_sections.has_pending() {
            return Err(invalid(
                "some endnote sections have no complete native body owner",
            ));
        }
        Ok(())
    }
    fn project_blanks(&self, root: &mut Element) -> Result<(), ExportError> {
        let mut sections = Vec::new();
        collect_sections(root, &mut Vec::new(), None, &mut sections);
        if self
            .blanks
            .keys()
            .any(|index| *index == 0 || *index as usize >= sections.len())
        {
            return Err(invalid("blank page native section boundary"));
        }
        let mut effective = BTreeMap::<(String, String), Element>::new();
        for (index, section) in sections.iter().enumerate() {
            for reference in section
                .node
                .children
                .iter()
                .filter(|node| word(node, "headerReference") || word(node, "footerReference"))
            {
                let variant = reference
                    .attribute_ns(WORD_NS, "type")
                    .ok_or_else(|| invalid("blank following story variant"))?;
                effective.insert((reference.name.clone(), variant.into()), reference.clone());
            }
            let native = flow::owner_mut(root, &section.path).map_err(ExportError::invalid)?;
            // The existing model writer stores the following break on the
            // closing section. CT_SectPr.type describes this section's start.
            let start = index
                .checked_sub(1)
                .and_then(|previous| {
                    sections[previous]
                        .node
                        .children
                        .iter()
                        .find(|node| word(node, "type"))
                })
                .and_then(|node| node.attribute_ns(WORD_NS, "val"));
            native.replace_children(
                |node| word(node, "type"),
                start
                    .map(|start| value("type", start))
                    .into_iter()
                    .collect(),
            );
            if let Some(blank) = self.blanks.get(&(index as u32)) {
                let size = section
                    .node
                    .children
                    .iter()
                    .find(|node| word(node, "pgSz"))
                    .ok_or_else(|| invalid("blank page geometry"))?;
                for (name, expected) in [("w", blank.width), ("h", blank.height)] {
                    let actual = size
                        .attribute_ns(WORD_NS, name)
                        .and_then(|value| value.parse::<f64>().ok())
                        .ok_or_else(|| invalid("blank native page measurement"))?;
                    if (actual - (expected * 15.0).round()).abs() > 1.0 {
                        return Err(invalid(
                            "blank current section geometry differs from prepared physical page",
                        ));
                    }
                }
                replace_property(native, "type", value("type", "nextPage"));
                let mut numbering = native
                    .children
                    .iter()
                    .find(|node| word(node, "pgNumType"))
                    .cloned()
                    .unwrap_or_else(|| element("pgNumType"));
                numbering.set_attr_ns(WORD_NS, "w:start", blank.following_page_number.to_string());
                replace_property(native, "pgNumType", numbering);
                // Explicit old effective stories prevent the real section from
                // inheriting the disposable empty blank-page stories.
                native.replace_children(
                    |node| word(node, "headerReference") || word(node, "footerReference"),
                    effective.values().cloned().collect(),
                );
            }
            order_properties(native);
        }
        for (index, blank) in self.blanks.iter().rev() {
            let preceding = sections[*index as usize - 1]
                .paragraph_path
                .as_ref()
                .ok_or_else(|| invalid("automatic blank has no closing native paragraph"))?;
            let mut properties = element("pPr");
            let mut spacing = element("spacing");
            for (name, value) in [
                ("before", "0"),
                ("after", "0"),
                ("line", "1"),
                ("lineRule", "exact"),
            ] {
                spacing.set_attr_ns(WORD_NS, &format!("w:{name}"), value);
            }
            properties.push(spacing);
            properties.push(value("outlineLvl", "9"));
            let mut numbering = element("numPr");
            numbering.push(value("numId", "0"));
            properties.push(numbering);
            let mut section = sections[*index as usize].node.clone();
            section.replace_children(
                |node| word(node, "headerReference") || word(node, "footerReference"),
                self.blank_links
                    .iter()
                    .flat_map(|link| {
                        ["default", "first", "even"].map(|variant| {
                            let mut reference = element(&format!("{}Reference", link.kind));
                            reference.set_attr_ns(WORD_NS, "w:type", variant);
                            reference.set_attr_ns(
                                office_io_common::document_watermark::REL_NS,
                                "r:id",
                                &link.relationship_id,
                            );
                            reference
                        })
                    })
                    .collect(),
            );
            replace_property(&mut section, "type", value("type", "nextPage"));
            section.replace_children(|node| word(node, "titlePg"), Vec::new());
            let mut page_number = section
                .children
                .iter()
                .find(|node| word(node, "pgNumType"))
                .cloned()
                .unwrap_or_else(|| element("pgNumType"));
            page_number.set_attr_ns(WORD_NS, "w:start", blank.page_number.to_string());
            replace_property(&mut section, "pgNumType", page_number);
            order_properties(&mut section);
            properties.push(section);
            order_properties(&mut properties);
            let mut paragraph = element("p");
            paragraph.push(properties);
            for drawing in &blank.drawings {
                paragraph.push(drawing.clone());
            }
            let (at, path) = preceding
                .split_last()
                .ok_or_else(|| invalid("blank closing paragraph address"))?;
            flow::splice(
                flow::owner_mut(root, path).map_err(ExportError::invalid)?,
                *at as usize + 1,
                0,
                vec![paragraph],
            )
            .map_err(ExportError::invalid)?;
        }
        Ok(())
    }
    fn visit(
        &mut self,
        part: &str,
        table_keys: &BTreeMap<String, String>,
        root: &mut Element,
        original: &Element,
        path: &mut Vec<u32>,
        source_path: &mut Vec<u32>,
        inside_table: bool,
        keep_owner: bool,
        markers: &BTreeSet<String>,
        consumed: &mut BTreeSet<String>,
        replacements: &mut Vec<Replacement>,
    ) -> Result<(), ExportError> {
        let mut index = 0usize;
        let mut source_index = 0usize;
        while index < root.children.len() {
            let child = &root.children[index];
            let conditional = self
                .source_bookmarks
                .get(part)
                .is_some_and(|bookmarks| has_source_bookmark(child, bookmarks));
            let has = has_marker(child, markers)
                || table_flow::has_private(child)
                || empty_flow::has_private(child)
                || conditional;
            let table_boundaries = word(child, "tbl")
                .then(|| self.tables.take(part, child))
                .flatten();
            if let Some(boundaries) = table_boundaries {
                if inside_table {
                    return Err(invalid(
                        "a physical page table carrier must belong to the complete outer native table",
                    ));
                }
                let mut original_path = source_path.clone();
                original_path.push(source_index as u32);
                let xml = flow::fragment(original, &original_path).map_err(ExportError::invalid)?;
                let mut fragments = table_flow::project(
                    self,
                    child,
                    boundaries,
                    table_keys,
                    keep_owner
                        || native_flow::contains_single_owner(child)
                        || has_marker(child, markers),
                    markers,
                    consumed,
                )?;
                let mut empty_count = 0;
                for fragment in &mut fragments {
                    empty_flow::project_nested(fragment, &mut empty_count)?;
                }
                let count = fragments.len();
                let mut projected_path = path.clone();
                projected_path.push(index as u32);
                flow::splice(root, index, 1, fragments).map_err(ExportError::invalid)?;
                replacements.push(Replacement {
                    path: projected_path,
                    projected_count: count as u32,
                    original_xml: Some(xml),
                });
                index += count;
            } else if empty_flow::is_source(child) {
                let mut original_path = source_path.clone();
                original_path.push(source_index as u32);
                let xml = flow::fragment(original, &original_path).map_err(ExportError::invalid)?;
                let paragraphs = empty_flow::project_source(child)?;
                let count = paragraphs.len();
                let mut projected_path = path.clone();
                projected_path.push(index as u32);
                flow::splice(root, index, 1, paragraphs).map_err(ExportError::invalid)?;
                replacements.push(Replacement {
                    path: projected_path,
                    projected_count: count as u32,
                    original_xml: Some(xml),
                });
                index += count;
            } else if word(child, "p") && (has_marker(child, markers) || conditional) {
                let mut original_path = source_path.clone();
                original_path.push(source_index as u32);
                let xml = flow::fragment(original, &original_path).map_err(ExportError::invalid)?;
                let paragraphs = if !has_marker(child, markers) {
                    vec![child.clone()]
                } else if inside_table || keep_owner || native_flow::contains_single_owner(child) {
                    vec![native_flow::paragraph(child, markers, consumed)?]
                } else {
                    self.paragraph(child, markers, consumed)?
                };
                let count = paragraphs.len();
                let mut projected_path = path.clone();
                projected_path.push(index as u32);
                flow::splice(root, index, 1, paragraphs).map_err(ExportError::invalid)?;
                replacements.push(Replacement {
                    path: projected_path,
                    projected_count: count as u32,
                    original_xml: Some(xml),
                });
                index += count;
            } else {
                let child = &mut root.children[index];
                if has {
                    let next_table = inside_table || word(child, "tbl");
                    let next_owner = keep_owner || native_flow::single_owner(child);
                    path.push(index as u32);
                    source_path.push(source_index as u32);
                    self.visit(
                        part,
                        table_keys,
                        child,
                        original,
                        path,
                        source_path,
                        next_table,
                        next_owner,
                        markers,
                        consumed,
                        replacements,
                    )?;
                    source_path.pop();
                    path.pop();
                }
                index += 1;
            }
            source_index += 1;
        }
        Ok(())
    }
    fn paragraph(
        &mut self,
        paragraph: &Element,
        markers: &BTreeSet<String>,
        consumed: &mut BTreeSet<String>,
    ) -> Result<Vec<Element>, ExportError> {
        let body = paragraph.content.iter().filter(|content| !matches!(content, Content::Child(index) if paragraph.children.get(*index).is_some_and(|node| word(node, "pPr"))))
            .map(|content| detach_content(paragraph, content)).collect::<Result<Vec<_>, _>>()?;
        let segments = inline_segments(self, body, markers, consumed)?;
        if segments.len() < 2 {
            return Err(invalid(
                "continuation marker does not follow an original native text interval",
            ));
        }
        self.paragraph_parts(paragraph, segments, true)
    }
    fn paragraph_parts(
        &mut self,
        paragraph: &Element,
        segments: Vec<Vec<InlineContent>>,
        physical_breaks: bool,
    ) -> Result<Vec<Element>, ExportError> {
        if segments.len() < 2 {
            return Err(invalid(
                "native paragraph continuation requires at least two complete fragments",
            ));
        }
        let properties = paragraph
            .children
            .iter()
            .find(|node| word(node, "pPr"))
            .cloned()
            .unwrap_or_else(|| element("pPr"));
        let base = properties
            .children
            .iter()
            .find(|node| word(node, "pStyle"))
            .and_then(|node| node.attribute_ns(WORD_NS, "val"))
            .unwrap_or("Normal");
        let continuation = self.continuation_style(base)?;
        let last = segments.len() - 1;
        segments
            .into_iter()
            .enumerate()
            .map(|(index, contents)| {
                let mut next = paragraph.clone();
                next.children.clear();
                next.content.clear();
                if index > 0 {
                    for attribute in ["paraId", "textId"] {
                        let names = next
                            .attrs
                            .keys()
                            .filter(|name| name.rsplit(':').next() == Some(attribute))
                            .cloned()
                            .collect::<Vec<_>>();
                        for name in names {
                            next.remove_attr(&name);
                        }
                    }
                }
                let mut properties = properties.clone();
                replace_property(&mut properties, "keepLines", value("keepLines", "0"));
                replace_property(&mut properties, "widowControl", value("widowControl", "0"));
                if index < last {
                    replace_property(&mut properties, "keepNext", value("keepNext", "0"));
                    properties.replace_children(|node| word(node, "sectPr"), Vec::new());
                }
                let mut spacing = properties
                    .children
                    .iter()
                    .find(|node| word(node, "spacing"))
                    .cloned()
                    .unwrap_or_else(|| element("spacing"));
                if index > 0 {
                    spacing.set_attr_ns(WORD_NS, "w:before", "0");
                    spacing.set_attr_ns(WORD_NS, "w:beforeAutospacing", "0");
                }
                if index < last {
                    spacing.set_attr_ns(WORD_NS, "w:after", "0");
                    spacing.set_attr_ns(WORD_NS, "w:afterAutospacing", "0");
                }
                replace_property(&mut properties, "spacing", spacing);
                if index > 0 {
                    replace_property(&mut properties, "pStyle", value("pStyle", &continuation));
                    replace_property(
                        &mut properties,
                        "pageBreakBefore",
                        value("pageBreakBefore", if physical_breaks { "1" } else { "0" }),
                    );
                    replace_property(&mut properties, "outlineLvl", value("outlineLvl", "9"));
                    let mut numbering = element("numPr");
                    numbering.push(value("numId", "0"));
                    replace_property(&mut properties, "numPr", numbering);
                    let mut indent = properties
                        .children
                        .iter()
                        .find(|node| word(node, "ind"))
                        .cloned()
                        .unwrap_or_else(|| element("ind"));
                    for name in ["firstLineChars", "hangingChars"] {
                        let names = indent
                            .attrs
                            .keys()
                            .filter(|key| key.rsplit(':').next() == Some(name))
                            .cloned()
                            .collect::<Vec<_>>();
                        for name in names {
                            indent.remove_attr(&name);
                        }
                    }
                    indent.set_attr_ns(WORD_NS, "w:firstLine", "0");
                    indent.set_attr_ns(WORD_NS, "w:hanging", "0");
                    replace_property(&mut properties, "ind", indent);
                }
                order_properties(&mut properties);
                next.push(properties);
                for content in contents {
                    push_content(&mut next, content);
                }
                Ok(next)
            })
            .collect()
    }
    fn reserve_native_ids(&mut self, root: &Element) -> Result<(), ExportError> {
        self.next_control = self.next_control.max(1);
        if word(root, "sdtPr") {
            if let Some(id) = root
                .children
                .iter()
                .find(|node| word(node, "id"))
                .and_then(|node| node.attribute_ns(WORD_NS, "val"))
                .and_then(|value| value.parse::<u32>().ok())
            {
                if id >= self.next_control {
                    self.next_control = id
                        .checked_add(1)
                        .ok_or_else(|| invalid("native SDT identity capacity"))?;
                }
            }
        }
        if word(root, "bookmarkStart") || word(root, "bookmarkEnd") {
            if let Some(id) = root
                .attribute_ns(WORD_NS, "id")
                .and_then(|value| value.parse::<u32>().ok())
                .filter(|id| *id >= self.next_control)
            {
                self.next_control = id
                    .checked_add(1)
                    .ok_or_else(|| invalid("native bookmark identity capacity"))?;
            }
        }
        for child in &root.children {
            self.reserve_native_ids(child)?;
        }
        Ok(())
    }
    fn reserve_drawing_ids(&mut self, root: &Element) -> Result<(), ExportError> {
        self.next_repeated_drawing = self.next_repeated_drawing.max(1);
        if root.namespace == "urn:schemas-microsoft-com:vml" {
            if let Some(id) = root.attribute_ns("", "id") {
                self.legacy_drawing_ids.insert(id.into());
            }
            if let Some(id) = root.attribute_ns("urn:schemas-microsoft-com:office:office", "spid") {
                self.legacy_drawing_ids.insert(id.into());
            }
        }
        if root.is(
            "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
            "docPr",
        ) {
            if let Some(id) = root
                .attribute_ns("", "id")
                .and_then(|id| id.parse::<u32>().ok())
            {
                if id >= self.next_repeated_drawing {
                    self.next_repeated_drawing = id
                        .checked_add(1)
                        .ok_or_else(|| invalid("native drawing identity capacity"))?;
                }
            }
        }
        for child in &root.children {
            self.reserve_drawing_ids(child)?;
        }
        Ok(())
    }
    pub(super) fn remap_repeated_identities(
        &mut self,
        root: &mut Element,
    ) -> Result<(), ExportError> {
        fn collect(node: &Element, starts: &mut BTreeSet<String>, ends: &mut BTreeSet<String>) {
            if let Some(id) = node.attribute_ns(WORD_NS, "id") {
                if word(node, "bookmarkStart") {
                    starts.insert(id.into());
                }
                if word(node, "bookmarkEnd") {
                    ends.insert(id.into());
                }
            }
            for child in &node.children {
                collect(child, starts, ends);
            }
        }
        let mut starts = BTreeSet::new();
        let mut ends = BTreeSet::new();
        collect(root, &mut starts, &mut ends);
        let complete = starts.intersection(&ends).cloned().collect::<BTreeSet<_>>();
        let mut bookmark_ids = BTreeMap::new();
        for id in &complete {
            let next = self.next_control;
            self.next_control = next
                .checked_add(1)
                .ok_or_else(|| invalid("repeated header native identity capacity"))?;
            bookmark_ids.insert(id.clone(), next.to_string());
        }
        fn names(
            node: &Element,
            ids: &BTreeMap<String, String>,
            result: &mut BTreeMap<String, String>,
        ) {
            if word(node, "bookmarkStart") {
                if let Some((name, id)) = node
                    .attribute_ns(WORD_NS, "name")
                    .zip(node.attribute_ns(WORD_NS, "id").and_then(|id| ids.get(id)))
                {
                    result.insert(name.into(), format!("_OfficeWatermarkHeader{id}"));
                }
            }
            for child in &node.children {
                names(child, ids, result);
            }
        }
        let mut renamed = BTreeMap::new();
        names(root, &bookmark_ids, &mut renamed);
        fn visit(
            plan: &mut Plan,
            node: &mut Element,
            complete: &BTreeSet<String>,
            bookmarks: &BTreeMap<String, String>,
        ) -> Result<(), ExportError> {
            node.replace_children(
                |child| {
                    word(child, "commentRangeStart")
                        || word(child, "commentRangeEnd")
                        || word(child, "commentReference")
                        || ((word(child, "bookmarkStart") || word(child, "bookmarkEnd"))
                            && child
                                .attribute_ns(WORD_NS, "id")
                                .is_none_or(|id| !complete.contains(id)))
                },
                Vec::new(),
            );
            let names = node
                .attrs
                .keys()
                .filter(|name| {
                    let namespace = node
                        .attribute_namespaces
                        .get(*name)
                        .map(String::as_str)
                        .unwrap_or("");
                    namespace == office_io_common::document_table_source::TABLE_SOURCE_NAMESPACE
                        && name.rsplit(':').next() == Some("key")
                        || namespace == "http://schemas.microsoft.com/office/word/2010/wordml"
                            && matches!(name.rsplit(':').next(), Some("paraId" | "textId"))
                        || namespace
                            == "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"
                            && matches!(name.rsplit(':').next(), Some("anchorId" | "editId"))
                })
                .cloned()
                .collect::<Vec<_>>();
            for name in names {
                node.remove_attr(&name);
            }
            if word(node, "sdtPr") {
                let next = plan.next_control;
                plan.next_control = next
                    .checked_add(1)
                    .ok_or_else(|| invalid("repeated header control identity capacity"))?;
                node.replace_children(
                    |child| word(child, "id"),
                    vec![value("id", &next.to_string())],
                );
            }
            if node.is(
                "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
                "docPr",
            ) {
                let next = plan.next_repeated_drawing;
                plan.next_repeated_drawing = next
                    .checked_add(1)
                    .ok_or_else(|| invalid("repeated story drawing identity capacity"))?;
                node.set_attr("id", next.to_string());
            }
            if word(node, "bookmarkStart") || word(node, "bookmarkEnd") {
                if let Some(id) = node
                    .attribute_ns(WORD_NS, "id")
                    .and_then(|id| bookmarks.get(id))
                    .cloned()
                {
                    node.set_attr_ns(WORD_NS, "w:id", &id);
                    if word(node, "bookmarkStart") {
                        node.set_attr_ns(WORD_NS, "w:name", format!("_OfficeWatermarkHeader{id}"));
                    }
                }
            }
            for child in &mut node.children {
                visit(plan, child, complete, bookmarks)?;
            }
            Ok(())
        }
        visit(self, root, &complete, &bookmark_ids)?;
        repeated_legacy_ids::remap(self, root)?;
        let names = super::super::bookmark_writer::Names::from_targets(renamed);
        repeated_field_references::rewrite(root, &names)
    }
    fn duplicate_wrapper(&mut self, node: &mut Element) -> Result<(), ExportError> {
        if !word(node, "sdt") {
            return Ok(());
        }
        let Some(properties) = node.children.iter_mut().find(|node| word(node, "sdtPr")) else {
            return Err(invalid("fragmented SDT has no properties"));
        };
        if properties
            .children
            .iter()
            .any(|node| word(node, "dataBinding"))
        {
            return Err(invalid(
                "a bound SDT needs one native binding across all physical fragments",
            ));
        }
        if properties.children.iter().any(|node| {
            word(node, "date")
                || word(node, "dropDownList")
                || word(node, "comboBox")
                || word(node, "picture")
                || node.name == "checkbox"
                || node.name == "repeatingSection"
                || node.name == "repeatingSectionItem"
        }) {
            return Err(invalid(
                "an atomic/repeating SDT needs a complete native control fragment",
            ));
        }
        let id = self.next_control;
        self.next_control = id
            .checked_add(1)
            .ok_or_else(|| invalid("native fragment control identity capacity"))?;
        properties.replace_children(|node| word(node, "id"), vec![value("id", &id.to_string())]);
        Ok(())
    }
    fn inline_wrapper_parts(
        &mut self,
        node: &Element,
    ) -> Result<(Vec<Element>, Vec<InlineContent>), ExportError> {
        if node.namespace != WORD_NS {
            return Err(invalid("unsupported inline continuation wrapper namespace"));
        }
        let (metadata, owner) = if word(node, "sdt") {
            let contents = node
                .children
                .iter()
                .filter(|node| word(node, "sdtContent"))
                .collect::<Vec<_>>();
            let [owner] = contents.as_slice() else {
                return Err(invalid(
                    "inline SDT needs one complete native content owner",
                ));
            };
            (
                node.children
                    .iter()
                    .filter(|node| word(node, "sdtPr") || word(node, "sdtEndPr"))
                    .cloned()
                    .collect(),
                *owner,
            )
        } else if [
            "hyperlink",
            "smartTag",
            "customXml",
            "ins",
            "del",
            "moveFrom",
            "moveTo",
            "dir",
            "bdo",
            "fldSimple",
        ]
        .contains(&node.name.as_str())
        {
            (
                node.children
                    .iter()
                    .filter(|node| word(node, "smartTagPr") || word(node, "customXmlPr"))
                    .cloned()
                    .collect(),
                node,
            )
        } else {
            return Err(invalid("unsupported inline continuation wrapper kind"));
        };
        let body = owner.content.iter().filter(|content| !matches!(content, Content::Child(index) if owner.children.get(*index).is_some_and(|node| word(node, "smartTagPr") || word(node, "customXmlPr"))))
            .map(|content| detach_content(owner, content)).collect::<Result<Vec<_>, _>>()?;
        Ok((metadata, body))
    }
    fn rewrap_inline(
        &mut self,
        node: &Element,
        metadata: Vec<Element>,
        segments: Vec<Vec<InlineContent>>,
    ) -> Result<Vec<Vec<InlineContent>>, ExportError> {
        if word(node, "fldSimple") {
            let instruction = node
                .attribute_ns(WORD_NS, "instr")
                .ok_or_else(|| invalid("simple field has no instruction"))?;
            let mut opening = element("fldChar");
            opening.set_attr_ns(WORD_NS, "w:fldCharType", "begin");
            for name in ["fldLock", "dirty"] {
                if let Some(value) = node.attribute_ns(WORD_NS, name) {
                    opening.set_attr_ns(WORD_NS, &format!("w:{name}"), value);
                }
            }
            let run = |content: Element| {
                let mut run = element("r");
                run.push(content);
                InlineContent::Element(run)
            };
            let mut text = element("instrText");
            text.set_attr_ns(
                "http://www.w3.org/XML/1998/namespace",
                "xml:space",
                "preserve",
            );
            text.content.push(Content::Text(instruction.into()));
            let mut separate = element("fldChar");
            separate.set_attr_ns(WORD_NS, "w:fldCharType", "separate");
            let mut end = element("fldChar");
            end.set_attr_ns(WORD_NS, "w:fldCharType", "end");
            let mut segments = segments;
            let first = segments
                .first_mut()
                .ok_or_else(|| invalid("simple field continuation state"))?;
            first.splice(0..0, [run(opening), run(text), run(separate)]);
            segments
                .last_mut()
                .ok_or_else(|| invalid("simple field continuation state"))?
                .push(run(end));
            return Ok(segments);
        }
        segments
            .into_iter()
            .enumerate()
            .map(|(index, contents)| {
                let mut wrapper = node.clone();
                wrapper.children.clear();
                wrapper.content.clear();
                wrapper.text.clear();
                for property in &metadata {
                    wrapper.push(property.clone());
                }
                if word(node, "sdt") {
                    let mut body = node
                        .children
                        .iter()
                        .find(|node| word(node, "sdtContent"))
                        .cloned()
                        .ok_or_else(|| invalid("SDT continuation content"))?;
                    body.children.clear();
                    body.content.clear();
                    body.text.clear();
                    for content in contents {
                        push_content(&mut body, content);
                    }
                    wrapper.push(body);
                    if index > 0 {
                        self.duplicate_wrapper(&mut wrapper)?;
                    }
                } else {
                    for content in contents {
                        push_content(&mut wrapper, content);
                    }
                }
                Ok(vec![InlineContent::Element(wrapper)])
            })
            .collect()
    }
    pub fn finish(&self, package: &mut Package, source: &mut Source) -> Result<(), ExportError> {
        if !self.styles.is_empty() {
            package.rewrite_xml("word/styles.xml", |xml| {
                let mut root = native::parse(xml).map_err(ExportError::invalid)?;
                if !word(&root, "styles") {
                    return Err(invalid("continuation style owner"));
                }
                let original_signature = flow::signature(&root);
                let mut replacements = Vec::new();
                for (id, base) in &self.styles {
                    if root.children.iter().any(|node| {
                        word(node, "style")
                            && node.attribute_ns(WORD_NS, "styleId") == Some(id.as_str())
                    }) {
                        return Err(invalid(
                            "reserved continuation style collides with current native source",
                        ));
                    }
                    let mut style = element("style");
                    style.set_attr_ns(WORD_NS, "w:type", "paragraph");
                    style.set_attr_ns(WORD_NS, "w:customStyle", "1");
                    style.set_attr_ns(WORD_NS, "w:styleId", id);
                    style.push(value("name", id));
                    style.push(value("basedOn", base));
                    let mut properties = element("pPr");
                    properties.push(value("outlineLvl", "9"));
                    let mut numbering = element("numPr");
                    numbering.push(value("numId", "0"));
                    properties.push(numbering);
                    let mut indent = element("ind");
                    indent.set_attr_ns(WORD_NS, "w:firstLine", "0");
                    indent.set_attr_ns(WORD_NS, "w:hanging", "0");
                    properties.push(indent);
                    order_properties(&mut properties);
                    style.push(properties);
                    replacements.push(Replacement {
                        path: vec![root.children.len() as u32],
                        projected_count: 1,
                        original_xml: None,
                    });
                    root.push(style);
                }
                source.page_flows.push(PageFlow {
                    part_name: "word/styles.xml".into(),
                    original_signature,
                    projected_signature: flow::signature(&root),
                    replacements,
                    derived_links: Vec::new(),
                    derived_drawing_ids: Vec::new(),
                });
                Ok(root.render())
            })?;
        }
        if !source.page_flows.is_empty()
            || source.author.rules.iter().any(|rule| {
                matches!(
                    rule.scope,
                    office_io_common::document_watermark::Scope::Pages { .. }
                ) || rule.placement.is_some()
            })
        {
            for path in [
                "word/styles.xml",
                "word/settings.xml",
                "word/numbering.xml",
                "word/theme/theme1.xml",
                "word/fontTable.xml",
                office_io_common::document_table_source::TABLE_SOURCE_PART,
                office_io_common::document_content_controls::CONTROL_SOURCE_PART,
            ] {
                if package.contains_part(path)
                    && !source.page_flows.iter().any(|flow| flow.part_name == path)
                {
                    package.rewrite_xml(path, |xml| {
                        source.page_flow_dependencies.insert(
                            path.into(),
                            flow::signature(&native::parse(xml).map_err(ExportError::invalid)?),
                        );
                        Ok(xml.into())
                    })?;
                }
            }
            source
                .page_flow_dependencies
                .extend(self.binding_dependencies(package)?);
        }
        Ok(())
    }
    fn binding_dependencies(
        &self,
        package: &Package,
    ) -> Result<BTreeMap<String, String>, ExportError> {
        if self.bound_stores.is_empty() {
            return Ok(BTreeMap::new());
        }
        let mut properties = BTreeMap::new();
        let mut stores = BTreeSet::new();
        for (part, kind, bytes) in package.xml_parts() {
            if !kind.eq_ignore_ascii_case(opc::CUSTOM_XML_PROPERTIES_CONTENT_TYPE) {
                continue;
            }
            let xml = opc::decode_xml(bytes).map_err(ExportError::invalid)?.0;
            let store = opc::properties_store_id(&xml)
                .map_err(ExportError::invalid)?
                .to_lowercase();
            if !self.bound_stores.contains(&store) {
                continue;
            }
            if !stores.insert(store.clone()) {
                return Err(invalid(
                    "a native bound store has duplicate property owners",
                ));
            }
            properties.insert(
                opc::part_name_key(part).map_err(ExportError::invalid)?,
                (part.to_owned(), store),
            );
        }
        if stores != self.bound_stores {
            return Err(invalid(
                "native bound carrier has no complete XML store properties",
            ));
        }
        let mut dependencies = BTreeMap::new();
        let mut data_stores = BTreeSet::new();
        let mut data_parts = BTreeSet::new();
        for (part, _, bytes) in package.xml_parts() {
            let Some(relations) = package.relationships_xml(part)? else {
                continue;
            };
            let links = opc::relationships(&relations).map_err(ExportError::invalid)?;
            let matching = links
                .iter()
                .filter(|relation| {
                    opc::relationship_is(&relation.kind, "customXmlProps") && !relation.external
                })
                .map(|relation| {
                    opc::resolve_target(part, &relation.target)
                        .and_then(|target| opc::part_name_key(&target))
                })
                .collect::<Result<Vec<_>, _>>()
                .map_err(ExportError::invalid)?
                .into_iter()
                .filter_map(|key| properties.get(&key))
                .collect::<Vec<_>>();
            if matching.is_empty() {
                continue;
            }
            let [(property, store)] = matching.as_slice() else {
                return Err(invalid("a bound XML data part has ambiguous properties"));
            };
            if !data_stores.insert(store.clone()) {
                return Err(invalid("a bound XML store has multiple data owners"));
            }
            data_parts.insert(opc::part_name_key(part).map_err(ExportError::invalid)?);
            dependencies.insert(
                part.to_owned(),
                flow::signature(
                    &native::parse(&opc::decode_xml(bytes).map_err(ExportError::invalid)?.0)
                        .map_err(ExportError::invalid)?,
                ),
            );
            dependencies.insert(
                opc::relationship_part(part),
                flow::signature(&native::parse(&relations).map_err(ExportError::invalid)?),
            );
            let bytes = package
                .xml_bytes(property)?
                .ok_or_else(|| invalid("bound XML properties disappeared"))?;
            dependencies.insert(
                property.clone(),
                flow::signature(
                    &native::parse(&opc::decode_xml(bytes).map_err(ExportError::invalid)?.0)
                        .map_err(ExportError::invalid)?,
                ),
            );
        }
        if data_stores != self.bound_stores {
            return Err(invalid(
                "native bound carrier has no complete XML data store",
            ));
        }
        let relations = package
            .relationships_xml("word/document.xml")?
            .ok_or_else(|| invalid("native bound carrier has no document relationship graph"))?;
        let links = opc::relationships(&relations).map_err(ExportError::invalid)?;
        let reachable = links
            .iter()
            .filter(|relation| {
                opc::relationship_is(&relation.kind, "customXml") && !relation.external
            })
            .map(|relation| {
                opc::resolve_target("word/document.xml", &relation.target)
                    .and_then(|part| opc::part_name_key(&part))
            })
            .collect::<Result<BTreeSet<_>, _>>()
            .map_err(ExportError::invalid)?;
        if !data_parts.is_subset(&reachable) {
            return Err(invalid(
                "native bound XML data is not reachable from its document",
            ));
        }
        dependencies.insert(
            "word/_rels/document.xml.rels".into(),
            flow::signature(&native::parse(&relations).map_err(ExportError::invalid)?),
        );
        dependencies.insert(
            "[Content_Types].xml".into(),
            flow::signature(
                &native::parse(&package.content_types()).map_err(ExportError::invalid)?,
            ),
        );
        if dependencies.len() > flow::MAX_FLOW_DEPENDENCIES {
            return Err(invalid("bound XML dependency budget"));
        }
        Ok(dependencies)
    }
}
pub(super) struct SectionNode {
    pub(super) node: Element,
    pub(super) path: Vec<u32>,
    pub(super) paragraph_path: Option<Vec<u32>>,
}
pub(super) fn collect_sections(
    root: &Element,
    path: &mut Vec<u32>,
    paragraph: Option<&[u32]>,
    output: &mut Vec<SectionNode>,
) {
    if root.namespace != WORD_NS || word(root, "sectPrChange") {
        return;
    }
    if word(root, "sectPr") {
        output.push(SectionNode {
            node: root.clone(),
            path: path.clone(),
            paragraph_path: paragraph.map(<[u32]>::to_vec),
        });
        return;
    }
    let paragraph_path = word(root, "p").then(|| path.clone());
    let paragraph = paragraph_path.as_deref().or(paragraph);
    for (index, child) in root.children.iter().enumerate() {
        path.push(index as u32);
        collect_sections(child, path, paragraph, output);
        path.pop();
    }
}

#[derive(Clone)]
enum InlineContent {
    Element(Element),
    Text(String),
    Comment(String),
    Instruction(String),
}
fn detach_content(owner: &Element, content: &Content) -> Result<InlineContent, ExportError> {
    Ok(match content {
        Content::Child(index) => InlineContent::Element(
            owner
                .children
                .get(*index)
                .ok_or_else(|| invalid("inline content address"))?
                .clone(),
        ),
        Content::Text(text) => InlineContent::Text(text.clone()),
        Content::Comment(text) => InlineContent::Comment(text.clone()),
        Content::Instruction(text) => InlineContent::Instruction(text.clone()),
    })
}
fn push_content(owner: &mut Element, content: InlineContent) {
    match content {
        InlineContent::Element(child) => owner.push(child),
        InlineContent::Text(text) => owner.content.push(Content::Text(text)),
        InlineContent::Comment(text) => owner.content.push(Content::Comment(text)),
        InlineContent::Instruction(text) => owner.content.push(Content::Instruction(text)),
    }
}
fn inline_segments(
    plan: &mut Plan,
    contents: Vec<InlineContent>,
    markers: &BTreeSet<String>,
    consumed: &mut BTreeSet<String>,
) -> Result<Vec<Vec<InlineContent>>, ExportError> {
    let mut result = vec![Vec::new()];
    for content in contents {
        match content {
            InlineContent::Element(node) if marker_run(&node, markers) => {
                let drawing = &node.children[0];
                for anchor in &drawing.children {
                    for property in &anchor.children {
                        if property.name == "docPr" {
                            if let Some(id) = property
                                .attribute_ns("", "id")
                                .filter(|id| markers.contains(*id))
                            {
                                consumed.insert(id.into());
                            }
                        }
                    }
                }
                result.push(vec![InlineContent::Element(node)]);
            }
            InlineContent::Element(node) if has_marker(&node, markers) => {
                let (metadata, body) = plan.inline_wrapper_parts(&node)?;
                let nested = inline_segments(plan, body, markers, consumed)?;
                let nested = plan.rewrap_inline(&node, metadata, nested)?;
                for (index, contents) in nested.into_iter().enumerate() {
                    if index == 0 {
                        result.last_mut().unwrap().extend(contents);
                    } else {
                        result.push(contents);
                    }
                }
            }
            content => result.last_mut().unwrap().push(content),
        }
    }
    Ok(result)
}
