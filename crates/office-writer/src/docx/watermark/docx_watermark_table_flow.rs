//! Native table fragments follow the existing layout's source cursors. Every
//! original cell, nested table, field event and wrapper is retained for inverse.
use super::{
    InlineContent, Plan, detach_content, element, flow, invalid, marker_run, order_properties,
    push_content, replace_property, value, word,
};
use crate::ExportError;
use crate::opc::Package;
use office_io_common::conditional_format_xml::{Content, Element};
use office_io_common::document_table_source as tables;
use serde::Deserialize;
use std::collections::{BTreeMap, BTreeSet};

#[cfg(test)]
#[path = "docx_watermark_table_extent_tests.rs"]
mod extent_tests;
#[path = "docx_watermark_repeated_controls.rs"]
mod repeated_controls;

pub(super) const PRIVATE: &str = "urn:office-studio:watermark-page-flow-internal:1";
#[derive(Clone, Debug, PartialEq, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub(crate) struct ParagraphCut {
    pub block_id: String,
    pub offset: usize,
}
#[derive(Clone, Debug, PartialEq, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub(crate) struct Continuation {
    pub table_id: String,
    pub row: u32,
    pub row_id: String,
    #[serde(default)]
    pub consumed_height: Option<f64>,
    /// Measured source-row height for layout tables whose minimum differs
    /// from their complete physical extent. Absent on ordinary table cursors.
    #[serde(default)]
    pub source_height: Option<f64>,
    #[serde(default)]
    pub repeat_header: bool,
    pub complete: Vec<String>,
    pub paragraphs: Vec<ParagraphCut>,
    pub tables: Vec<Continuation>,
}
impl Continuation {
    pub fn validate(&self, depth: usize, count: &mut usize) -> Result<(), ExportError> {
        *count = count
            .checked_add(self.complete.len() + self.paragraphs.len() + self.tables.len() + 1)
            .filter(|count| *count <= 100_000)
            .ok_or_else(|| invalid("table source cursor address budget"))?;
        if depth > 32
            || self.table_id.is_empty()
            || self.table_id.len() > 4096
            || self.row >= 10_000
            || self.row_id.is_empty()
            || self.row_id.len() > 4096
            || self
                .consumed_height
                .is_some_and(|value| !value.is_finite() || !(0.0..=1e9).contains(&value))
            || self.source_height.is_some_and(|height| {
                !height.is_finite()
                    || !(0.0..=1e9).contains(&height)
                    || height + 1e-6 < self.consumed_height.unwrap_or(0.0)
            })
        {
            return Err(invalid("table source cursor"));
        }
        let mut ids = BTreeSet::new();
        for id in &self.complete {
            if id.is_empty() || id.len() > 4096 || !ids.insert(id) {
                return Err(invalid("completed table source identity"));
            }
        }
        for cut in &self.paragraphs {
            if cut.block_id.is_empty()
                || cut.block_id.len() > 4096
                || cut.offset as u64 > 9_007_199_254_740_991
                || !ids.insert(&cut.block_id)
            {
                return Err(invalid("partial table source identity"));
            }
        }
        for child in &self.tables {
            if !ids.insert(&child.table_id) {
                return Err(invalid("nested table cursor identity"));
            }
            child.validate(depth + 1, count)?;
        }
        Ok(())
    }
    pub fn text_points<'a>(
        &'a self,
        sources: &mut BTreeSet<&'a str>,
        cuts: &mut Vec<&'a ParagraphCut>,
    ) {
        sources.extend(self.complete.iter().map(String::as_str));
        for cut in &self.paragraphs {
            sources.insert(&cut.block_id);
            cuts.push(cut);
        }
        for child in &self.tables {
            child.text_points(sources, cuts);
        }
    }
}
pub(crate) struct Placement {
    pub block_id: String,
    pub offset: usize,
    pub xml: String,
}
#[derive(Clone)]
pub(super) struct Boundary {
    pub cursor: Continuation,
    token: String,
    drawings: BTreeSet<String>,
    carriers: usize,
}
#[derive(Default)]
pub(super) struct Planner {
    owners: BTreeMap<String, BTreeMap<String, BTreeMap<u32, Boundary>>>,
    keys: BTreeMap<String, String>,
    sources: BTreeSet<(String, String)>,
    next_token: u32,
    prepared: bool,
}
fn private_marker(name: &str, block: &str, token: Option<&str>) -> String {
    let mut marker = Element::prefixed(PRIVATE, "officeFlow", name);
    marker.set_attr("xmlns:officeFlow", PRIVATE);
    marker.set_attr("blockId", block);
    if let Some(token) = token {
        marker.set_attr("boundary", token);
    }
    marker.render()
}
impl Planner {
    pub fn has_pending(&self) -> bool {
        self.owners.values().any(|tables| !tables.is_empty())
    }
    pub fn parts(&self) -> impl Iterator<Item = &String> {
        self.owners.keys()
    }
    pub fn register(
        &mut self,
        owner: &str,
        page: u32,
        cursor: Continuation,
        drawing: u32,
    ) -> Result<Vec<Placement>, ExportError> {
        self.register_source(owner, page, cursor, Some(drawing))
            .map(|(placements, _)| placements)
    }
    /// A textless continuation has no author paragraph at its page boundary.
    /// Stage the drawing/bookmark separately and move it only after splitting
    /// the complete native table at the validated layout cursor.
    pub fn register_carrier(
        &mut self,
        owner: &str,
        page: u32,
        cursor: Continuation,
        drawing: Option<u32>,
        xml: &str,
    ) -> Result<Vec<Placement>, ExportError> {
        let id = cursor.table_id.clone();
        let (mut placements, token) = self.register_source(owner, page, cursor, drawing)?;
        let boundary = self
            .owners
            .get_mut(owner)
            .and_then(|tables| tables.get_mut(&id))
            .and_then(|pages| pages.get_mut(&page))
            .ok_or_else(|| invalid("staged table boundary vanished"))?;
        boundary.carriers = boundary
            .carriers
            .checked_add(1)
            .filter(|count| *count <= 4096)
            .ok_or_else(|| invalid("staged table carrier budget"))?;
        placements.push(Placement { block_id: id, offset: 0,
            xml: format!("<officeFlow:carrier xmlns:officeFlow=\"{PRIVATE}\" xmlns:w=\"{}\" boundary=\"{token}\">{xml}</officeFlow:carrier>", super::WORD_NS) });
        Ok(placements)
    }
    fn register_source(
        &mut self,
        owner: &str,
        page: u32,
        cursor: Continuation,
        drawing: Option<u32>,
    ) -> Result<(Vec<Placement>, String), ExportError> {
        cursor.validate(0, &mut 0)?;
        let boundaries = self
            .owners
            .entry(owner.into())
            .or_default()
            .entry(cursor.table_id.clone())
            .or_default();
        if let Some(previous) = boundaries.get_mut(&page) {
            if previous.cursor != cursor {
                return Err(invalid(
                    "one physical table page has conflicting source cursors",
                ));
            }
            if let Some(drawing) = drawing {
                if !previous.drawings.insert(drawing.to_string()) {
                    return Err(invalid("table page drawing identity"));
                }
            }
            return Ok((Vec::new(), previous.token.clone()));
        }
        self.next_token = self
            .next_token
            .checked_add(1)
            .ok_or_else(|| invalid("table boundary token overflow"))?;
        let token = format!("native-table-boundary-{}", self.next_token);
        let mut result = Vec::new();
        let mut sources = BTreeSet::new();
        let mut cuts = Vec::new();
        cursor.text_points(&mut sources, &mut cuts);
        for block in sources {
            if self.sources.insert((owner.into(), block.into())) {
                result.push(Placement {
                    block_id: block.into(),
                    offset: 0,
                    xml: private_marker("source", block, None),
                });
            }
        }
        for cut in cuts {
            result.push(Placement {
                block_id: cut.block_id.clone(),
                offset: cut.offset,
                xml: private_marker("cut", &cut.block_id, Some(&token)),
            });
        }
        boundaries.insert(
            page,
            Boundary {
                cursor,
                token: token.clone(),
                drawings: drawing
                    .map(|id| BTreeSet::from([id.to_string()]))
                    .unwrap_or_default(),
                carriers: 0,
            },
        );
        Ok((result, token))
    }
    pub fn prepare(&mut self, package: &mut Package) -> Result<(), ExportError> {
        if self.prepared || !self.has_pending() {
            return Ok(());
        }
        if !package.contains_part(tables::TABLE_SOURCE_PART) {
            return Err(invalid(
                "native table projection has no table source registry",
            ));
        }
        package.rewrite_xml(tables::TABLE_SOURCE_PART, |xml| {
            let root = office_io_common::conditional_format_xml::parse(xml)
                .map_err(ExportError::invalid)?;
            for entry in &root.children {
                if !entry.is(tables::TABLE_SOURCE_NAMESPACE, "table") {
                    continue;
                }
                let key = entry
                    .attribute_ns("", "key")
                    .ok_or_else(|| invalid("native table key"))?;
                let id = entry
                    .attribute_ns("", "tableId")
                    .ok_or_else(|| invalid("native table model identity"))?;
                if self.keys.insert(key.into(), id.into()).is_some() {
                    return Err(invalid("duplicate native table key"));
                }
            }
            Ok(xml.into())
        })?;
        self.prepared = true;
        Ok(())
    }
    pub fn take(&mut self, owner: &str, node: &Element) -> Option<Vec<Boundary>> {
        let key = node.attribute_ns(tables::TABLE_SOURCE_NAMESPACE, "key")?;
        let id = self.keys.get(key)?;
        Some(
            self.owners
                .get_mut(owner)?
                .remove(id)?
                .into_values()
                .collect(),
        )
    }
    pub fn key_map(&self) -> &BTreeMap<String, String> {
        &self.keys
    }
    pub fn has_for(&self, owner: &str, node: &Element) -> bool {
        node.attribute_ns(tables::TABLE_SOURCE_NAMESPACE, "key")
            .and_then(|key| self.keys.get(key))
            .is_some_and(|id| {
                self.owners
                    .get(owner)
                    .is_some_and(|tables| tables.contains_key(id))
            })
    }
    pub fn drawings_for(&self, owner: &str) -> BTreeSet<String> {
        self.owners
            .get(owner)
            .into_iter()
            .flat_map(|tables| tables.values())
            .flat_map(|boundaries| boundaries.values())
            .flat_map(|boundary| boundary.drawings.iter().cloned())
            .collect()
    }
}

pub(super) fn has_private(node: &Element) -> bool {
    node.namespace == PRIVATE || node.children.iter().any(has_private)
}
pub(super) fn strip_private(node: &mut Element) {
    node.replace_children(|child| child.namespace == PRIVATE, Vec::new());
    let names = node
        .attrs
        .keys()
        .filter(|name| {
            node.attribute_namespaces
                .get(*name)
                .is_some_and(|value| value == PRIVATE)
                || name.starts_with("xmlns:")
                    && node.attrs.get(*name).is_some_and(|value| value == PRIVATE)
        })
        .cloned()
        .collect::<Vec<_>>();
    for name in names {
        node.remove_attr(&name);
    }
    for child in &mut node.children {
        strip_private(child);
    }
}
fn row_paths(root: &Element, tag: &str) -> Vec<Vec<u32>> {
    fn visit(node: &Element, tag: &str, path: &mut Vec<u32>, result: &mut Vec<Vec<u32>>) {
        for (index, child) in node.children.iter().enumerate() {
            path.push(index as u32);
            if word(child, tag) {
                result.push(path.clone());
            } else if ["sdt", "sdtContent", "customXml", "ins", "moveTo"]
                .iter()
                .any(|name| word(child, name))
            {
                visit(child, tag, path, result);
            }
            path.pop();
        }
    }
    let mut result = Vec::new();
    visit(root, tag, &mut Vec::new(), &mut result);
    result
}
fn owner<'a>(root: &'a Element, path: &[u32]) -> Result<&'a Element, ExportError> {
    let mut result = root;
    for index in path {
        result = result
            .children
            .get(*index as usize)
            .ok_or_else(|| invalid("native table fragment address"))?;
    }
    Ok(result)
}
fn tag_rows(root: &mut Element) -> Result<(), ExportError> {
    for (index, path) in row_paths(root, "tr").iter().enumerate() {
        let row = flow::owner_mut(root, path).map_err(ExportError::invalid)?;
        if row.attribute_ns(PRIVATE, "row").is_none() {
            row.set_attr("xmlns:officeFlow", PRIVATE);
            row.set_attr_ns(PRIVATE, "officeFlow:row", index.to_string());
        }
    }
    Ok(())
}
fn row_index(row: &Element) -> Result<u32, ExportError> {
    row.attribute_ns(PRIVATE, "row")
        .and_then(|value| value.parse::<u32>().ok())
        .ok_or_else(|| invalid("native table original row address"))
}
fn metadata(node: &Element) -> bool {
    [
        "tblPr",
        "tblGrid",
        "trPr",
        "tcPr",
        "sdtPr",
        "sdtEndPr",
        "customXmlPr",
    ]
    .iter()
    .any(|name| word(node, name))
}
fn empty_like(node: &Element) -> Element {
    let mut result = node.clone();
    result.children.clear();
    result.content.clear();
    result.text.clear();
    result
}
fn content_count(node: &Element, tag: &str) -> bool {
    !row_paths(node, tag).is_empty()
}
/// Only a structural, empty continuation can leave a native SDT shell. Text,
/// fields, bookmarks, objects, revisions and unknown payload stay with their
/// original owner; splitting those still uses the existing duplication guard.
fn blank_fragment(node: &Element) -> bool {
    if metadata(node) || node.namespace == PRIVATE {
        return true;
    }
    if word(node, "rPr")
        || word(node, "pPr") && !node.children.iter().any(|child| word(child, "sectPr"))
    {
        return true;
    }
    if ["t", "delText", "instrText"]
        .iter()
        .any(|name| word(node, name))
    {
        return node.text.is_empty()
            && node
                .content
                .iter()
                .all(|content| matches!(content, Content::Text(text) if text.is_empty()));
    }
    if ![
        "tbl",
        "tr",
        "tc",
        "p",
        "r",
        "rPr",
        "pPr",
        "sdt",
        "sdtContent",
        "customXml",
    ]
    .iter()
    .any(|name| word(node, name))
    {
        return false;
    }
    node.content.iter().all(|content| match content {
        Content::Child(index) => node.children.get(*index).is_some_and(blank_fragment),
        Content::Text(text) => text.trim().is_empty(),
        _ => false,
    })
}
fn unwrap_empty_control(node: Element) -> Result<Vec<Element>, ExportError> {
    let body = node
        .children
        .into_iter()
        .find(|child| word(child, "sdtContent"))
        .ok_or_else(|| invalid("empty native control continuation has no content owner"))?;
    Ok(body.children)
}
fn retain_control_fragments(
    plan: &mut Plan,
    left: Element,
    mut right: Element,
) -> Result<(Vec<Element>, Vec<Element>), ExportError> {
    if super::native_flow::single_owner(&right) {
        if blank_fragment(&right) {
            return Ok((vec![left], unwrap_empty_control(right)?));
        }
        if blank_fragment(&left) {
            return Ok((unwrap_empty_control(left)?, vec![right]));
        }
    }
    plan.duplicate_wrapper(&mut right)?;
    Ok((vec![left], vec![right]))
}
fn replace_wrapper(
    root: &mut Element,
    path: &[u32],
    fragments: Vec<Element>,
) -> Result<(), ExportError> {
    let (index, parent) = path
        .split_last()
        .ok_or_else(|| invalid("native cell wrapper address"))?;
    let parent = flow::owner_mut(root, parent).map_err(ExportError::invalid)?;
    flow::splice(parent, *index as usize, 1, fragments).map_err(ExportError::invalid)
}
fn required_cell_paragraph(cell: &mut Element) {
    fn ends_in_paragraph(node: &Element) -> bool {
        if word(node, "p") {
            return true;
        }
        if word(node, "sdt") {
            return node
                .children
                .iter()
                .find(|child| word(child, "sdtContent"))
                .is_some_and(ends_in_paragraph);
        }
        if ["tc", "sdtContent", "customXml", "ins", "moveTo"]
            .iter()
            .any(|name| word(node, name))
        {
            return node
                .children
                .iter()
                .rev()
                .find(|child| !metadata(child))
                .is_some_and(ends_in_paragraph);
        }
        false
    }
    if !ends_in_paragraph(cell) {
        cell.push(element("p"));
    }
}
fn source_id(node: &Element) -> Option<&str> {
    if let Some(id) = node.attribute_ns(PRIVATE, "blockId") {
        return Some(id);
    }
    if node.is(PRIVATE, "source") {
        return node.attribute_ns("", "blockId");
    }
    node.children.iter().find_map(source_id)
}
fn has_cut(node: &Element, token: &str) -> bool {
    node.is(PRIVATE, "cut") && node.attribute_ns("", "boundary") == Some(token)
        || node.children.iter().any(|node| has_cut(node, token))
}
fn split_inline(
    plan: &mut Plan,
    contents: Vec<InlineContent>,
    token: &str,
) -> Result<Vec<Vec<InlineContent>>, ExportError> {
    let mut result = vec![Vec::new()];
    for content in contents {
        match content {
            InlineContent::Element(node) if node.is(PRIVATE, "source") => {}
            InlineContent::Element(node)
                if node.is(PRIVATE, "cut") && node.attribute_ns("", "boundary") == Some(token) =>
            {
                result.push(Vec::new());
            }
            InlineContent::Element(node) if has_cut(&node, token) => {
                let (metadata, body) = plan.inline_wrapper_parts(&node)?;
                let nested = split_inline(plan, body, token)?;
                let nested = plan.rewrap_inline(&node, metadata, nested)?;
                for (index, items) in nested.into_iter().enumerate() {
                    if index == 0 {
                        result
                            .last_mut()
                            .ok_or_else(|| invalid("inline fragment state"))?
                            .extend(items);
                    } else {
                        result.push(items);
                    }
                }
            }
            item => result
                .last_mut()
                .ok_or_else(|| invalid("inline fragment state"))?
                .push(item),
        }
    }
    Ok(result)
}
fn split_paragraph(
    plan: &mut Plan,
    node: &Element,
    cursor: &Continuation,
    token: &str,
) -> Result<(Option<Element>, Option<Element>), ExportError> {
    if source_id(node).is_some_and(|id| cursor.complete.iter().any(|complete| complete == id)) {
        return Ok((Some(node.clone()), None));
    }
    if !has_cut(node, token) {
        return Ok((None, Some(node.clone())));
    }
    let body = node.content.iter().filter(|content| !matches!(content, Content::Child(index) if node.children.get(*index).is_some_and(|node| word(node, "pPr"))))
        .map(|content| detach_content(node, content)).collect::<Result<Vec<_>, _>>()?;
    let segments = split_inline(plan, body, token)?;
    if segments.len() != 2 {
        return Err(invalid(
            "one table source boundary needs one cut per native paragraph",
        ));
    }
    let mut prototype = node.clone();
    if let Some(id) = source_id(node) {
        prototype.set_attr("xmlns:officeFlow", PRIVATE);
        prototype.set_attr_ns(PRIVATE, "officeFlow:blockId", id);
    }
    let mut paragraphs = plan
        .paragraph_parts(&prototype, segments, false)?
        .into_iter();
    Ok((paragraphs.next(), paragraphs.next()))
}
fn split_body(
    plan: &mut Plan,
    node: &Element,
    cursor: &Continuation,
    token: &str,
    keys: &BTreeMap<String, String>,
) -> Result<(Element, Element), ExportError> {
    let mut before = empty_like(node);
    let mut after = empty_like(node);
    for content in &node.content {
        match content {
            Content::Child(index) => {
                let child = node
                    .children
                    .get(*index)
                    .ok_or_else(|| invalid("native cell mixed content"))?;
                if metadata(child) {
                    before.push(child.clone());
                    after.push(child.clone());
                    continue;
                }
                let (left, right) = if word(child, "p") {
                    split_paragraph(plan, child, cursor, token)?
                } else if word(child, "tbl") {
                    let id = child.attribute_ns(PRIVATE, "tableId").or_else(|| {
                        child
                            .attribute_ns(tables::TABLE_SOURCE_NAMESPACE, "key")
                            .and_then(|key| keys.get(key).map(String::as_str))
                    });
                    if id.is_some_and(|id| cursor.complete.iter().any(|complete| complete == id)) {
                        (Some(child.clone()), None)
                    } else if let Some(nested) = cursor
                        .tables
                        .iter()
                        .find(|nested| Some(nested.table_id.as_str()) == id)
                    {
                        let (left, right) = split_table(plan, child, nested, token, keys)?;
                        (left, Some(right))
                    } else {
                        (None, Some(child.clone()))
                    }
                } else if ["sdt", "sdtContent", "customXml", "ins", "moveTo"]
                    .iter()
                    .any(|name| word(child, name))
                {
                    let (mut left, mut right) = split_body(plan, child, cursor, token, keys)?;
                    let has_left = left.children.iter().any(|node| !metadata(node));
                    let has_right = right.children.iter().any(|node| !metadata(node));
                    if has_left && has_right {
                        plan.duplicate_wrapper(&mut right)?;
                    }
                    if !has_left {
                        left.children.clear();
                        left.content.clear();
                    }
                    (has_left.then_some(left), has_right.then_some(right))
                } else {
                    (None, Some(child.clone()))
                };
                if let Some(left) = left {
                    before.push(left);
                }
                if let Some(right) = right {
                    after.push(right);
                }
            }
            item => before.content.push(item.clone()),
        }
    }
    Ok((before, after))
}
fn cell_properties(node: &Element) -> Option<&Element> {
    node.children.iter().find(|node| word(node, "tcPr"))
}
fn span(cell: &Element) -> Result<u32, ExportError> {
    cell_properties(cell)
        .and_then(|properties| {
            properties
                .children
                .iter()
                .find(|node| word(node, "gridSpan"))
        })
        .and_then(|node| node.attribute_ns(super::WORD_NS, "val"))
        .map(|value| {
            value
                .parse::<u32>()
                .map_err(|_| invalid("native cell span"))
        })
        .transpose()?
        .or(Some(1))
        .filter(|span| *span > 0 && *span <= 512)
        .ok_or_else(|| invalid("native cell span budget"))
}
fn merge(cell: &Element) -> Option<&str> {
    cell_properties(cell)
        .and_then(|properties| properties.children.iter().find(|node| word(node, "vMerge")))
        .map(|node| {
            node.attribute_ns(super::WORD_NS, "val")
                .unwrap_or("continue")
        })
}
fn restart_merge(cell: &mut Element) {
    let mut properties = cell_properties(cell)
        .cloned()
        .unwrap_or_else(|| element("tcPr"));
    replace_property(&mut properties, "vMerge", value("vMerge", "restart"));
    cell.replace_children(|node| word(node, "tcPr"), Vec::new());
    cell.insert_before(|_| true, properties);
}
fn replace_cell_body(cell: &mut Element, content: &Element) -> Result<(), ExportError> {
    let properties = cell_properties(cell).cloned();
    let mut result = empty_like(cell);
    if let Some(properties) = properties {
        result.push(properties);
    }
    for item in &content.content {
        if matches!(item, Content::Child(index) if content.children.get(*index).is_some_and(|node| word(node, "tcPr")))
        {
            continue;
        }
        push_content(&mut result, detach_content(content, item)?);
    }
    required_cell_paragraph(&mut result);
    *cell = result;
    Ok(())
}
fn set_row_height(row: &mut Element, height: f64) {
    let mut properties = row
        .children
        .iter()
        .find(|node| word(node, "trPr"))
        .cloned()
        .unwrap_or_else(|| element("trPr"));
    let rule = properties
        .children
        .iter()
        .find(|node| word(node, "trHeight"))
        .and_then(|node| node.attribute_ns(super::WORD_NS, "hRule"))
        .filter(|rule| *rule == "exact")
        .unwrap_or("atLeast");
    let mut size = element("trHeight");
    size.set_attr_ns(
        super::WORD_NS,
        "w:val",
        (height * 15.0).round().max(1.0).to_string(),
    );
    size.set_attr_ns(super::WORD_NS, "w:hRule", rule);
    replace_property(&mut properties, "trHeight", size);
    replace_property(&mut properties, "cantSplit", value("cantSplit", "1"));
    order_properties(&mut properties);
    row.replace_children(|node| word(node, "trPr"), Vec::new());
    row.insert_before(|_| true, properties);
}

/// Word counts half of each edge border beyond an exact row, and the complete
/// edge thickness beyond an atLeast row. Keep that minimum-height semantics.
/// The measured empty continuation already includes that physical extent;
/// its preceding native paragraph also consumes one twip. Compensate only a
/// blank continuation row, leaving every authored glyph/object row untouched.
fn trim_empty_continuation_extent(table: &mut Element) -> Result<(), ExportError> {
    fn blank(node: &Element) -> bool {
        if node.namespace == PRIVATE
            || ["trPr", "tcPr", "pPr", "rPr", "bookmarkStart", "bookmarkEnd"]
                .iter()
                .any(|name| word(node, name))
        {
            return true;
        }
        if word(node, "t") {
            return node.text.is_empty() && node.children.is_empty();
        }
        if ![
            "tr",
            "tc",
            "p",
            "r",
            "sdt",
            "sdtContent",
            "sdtPr",
            "customXml",
        ]
        .iter()
        .any(|name| word(node, name))
            || !node.text.trim().is_empty()
        {
            return false;
        }
        node.children.iter().all(blank)
    }
    fn border(properties: Option<&Element>, edge: &str) -> Option<f64> {
        let edge = properties?.children.iter().find(|node| word(node, edge))?;
        if matches!(
            edge.attribute_ns(super::WORD_NS, "val"),
            Some("nil" | "none")
        ) {
            return Some(0.0);
        }
        edge.attribute_ns(super::WORD_NS, "sz")
            .and_then(|size| size.parse::<f64>().ok())
            .filter(|size| size.is_finite() && (0.0..=4096.0).contains(size))
            .map(|size| size * 2.5)
    }
    let table_borders = table
        .children
        .iter()
        .find(|node| word(node, "tblPr"))
        .and_then(|properties| {
            properties
                .children
                .iter()
                .find(|node| word(node, "tblBorders"))
        });
    let paths = row_paths(table, "tr");
    let Some(path) = paths.last() else {
        return Ok(());
    };
    let row = owner(table, path)?;
    if row.attribute_ns(PRIVATE, "repeat") == Some("1") || !blank(row) {
        return Ok(());
    }
    let Some(size) = row
        .children
        .iter()
        .find(|node| word(node, "trPr"))
        .and_then(|properties| {
            properties
                .children
                .iter()
                .find(|node| word(node, "trHeight"))
        })
    else {
        return Ok(());
    };
    let Some(height) = size
        .attribute_ns(super::WORD_NS, "val")
        .and_then(|height| height.parse::<u32>().ok())
    else {
        return Ok(());
    };
    let border_divisor = if size.attribute_ns(super::WORD_NS, "hRule") == Some("exact") {
        2.0
    } else {
        1.0
    };
    let fallback_top = border(table_borders, "top").unwrap_or(0.0);
    let fallback_bottom = border(table_borders, "bottom").unwrap_or(0.0);
    let mut top: f64 = 0.0;
    let mut bottom: f64 = 0.0;
    for cell in row_paths(row, "tc") {
        let properties = owner(row, &cell)?
            .children
            .iter()
            .find(|node| word(node, "tcPr"))
            .and_then(|properties| {
                properties
                    .children
                    .iter()
                    .find(|node| word(node, "tcBorders"))
            });
        top = top.max(border(properties, "top").unwrap_or(fallback_top));
        bottom = bottom.max(border(properties, "bottom").unwrap_or(fallback_bottom));
    }
    let budget = ((top + bottom) / border_divisor).ceil() as u32 + 1;
    if height <= budget {
        return Ok(());
    }
    let row = flow::owner_mut(table, path).map_err(ExportError::invalid)?;
    let properties = row
        .children
        .iter_mut()
        .find(|node| word(node, "trPr"))
        .expect("checked row properties");
    let size = properties
        .children
        .iter_mut()
        .find(|node| word(node, "trHeight"))
        .expect("checked row height");
    size.set_attr_ns(super::WORD_NS, "w:val", (height - budget).to_string());
    Ok(())
}
fn split_current_row(
    plan: &mut Plan,
    row: &Element,
    cursor: &Continuation,
    token: &str,
    keys: &BTreeMap<String, String>,
    carry: &BTreeMap<(u32, u32), Element>,
) -> Result<(Element, Element), ExportError> {
    let mut before = row.clone();
    let mut after = row.clone();
    let mut column = 0u32;
    let mut cell_wrappers = BTreeSet::new();
    for path in row_paths(row, "tc") {
        for length in 1..path.len() {
            if word(owner(row, &path[..length])?, "sdt") {
                cell_wrappers.insert(path[..length].to_vec());
            }
        }
        let cell = owner(row, &path)?;
        let width = span(cell)?;
        let (mut left, mut right) = split_body(plan, cell, cursor, token, keys)?;
        if let Some(carried) = carry.get(&(column, width)) {
            let mut combined = empty_like(&right);
            if let Some(properties) = cell_properties(&right) {
                combined.push(properties.clone());
            }
            for content in [carried, &right] {
                for item in &content.content {
                    if matches!(item, Content::Child(index) if content.children.get(*index).is_some_and(|node| word(node, "tcPr")))
                    {
                        continue;
                    }
                    push_content(&mut combined, detach_content(content, item)?);
                }
            }
            right = combined;
        }
        if merge(cell).is_some() {
            restart_merge(&mut right);
        }
        required_cell_paragraph(&mut left);
        required_cell_paragraph(&mut right);
        *flow::owner_mut(&mut before, &path).map_err(ExportError::invalid)? = left;
        *flow::owner_mut(&mut after, &path).map_err(ExportError::invalid)? = right;
        column = column
            .checked_add(width)
            .ok_or_else(|| invalid("native table column overflow"))?;
    }
    if cursor.consumed_height.is_some_and(|height| height > 1e-6) {
        // These SDTs surround tc, outside split_body. Preserve an atomic or
        // bound SDT once when its other fragment is purely structural blank.
        // Other split controls retain their unique-ID duplication contract.
        let mut paths = cell_wrappers.into_iter().collect::<Vec<_>>();
        paths.sort_by(|left, right| right.len().cmp(&left.len()).then_with(|| right.cmp(left)));
        for path in paths {
            let (left, right) = retain_control_fragments(
                plan,
                owner(&before, &path)?.clone(),
                owner(&after, &path)?.clone(),
            )?;
            replace_wrapper(&mut before, &path, left)?;
            replace_wrapper(&mut after, &path, right)?;
        }
    }
    if let Some(height) = cursor.consumed_height.filter(|height| *height > 0.0) {
        set_row_height(&mut before, height);
    }
    let native_height = row
        .children
        .iter()
        .find(|node| word(node, "trPr"))
        .and_then(|properties| {
            properties
                .children
                .iter()
                .find(|node| word(node, "trHeight"))
        })
        .and_then(|size| size.attribute_ns(super::WORD_NS, "val"))
        .and_then(|height| height.parse::<f64>().ok())
        .map(|height| height / 15.0);
    let remaining_height = cursor.source_height.or(native_height).unwrap_or(1.0 / 15.0)
        - cursor.consumed_height.unwrap_or(0.0);
    set_row_height(&mut after, remaining_height.max(1.0 / 15.0));
    Ok((before, after))
}
fn split_rows(
    plan: &mut Plan,
    node: &Element,
    cursor: &Continuation,
    token: &str,
    keys: &BTreeMap<String, String>,
    carry: &BTreeMap<(u32, u32), Element>,
) -> Result<(Element, Element), ExportError> {
    let mut before = empty_like(node);
    let mut after = empty_like(node);
    for content in &node.content {
        match content {
            Content::Child(index) => {
                let child = node
                    .children
                    .get(*index)
                    .ok_or_else(|| invalid("native row mixed content"))?;
                if metadata(child) {
                    before.push(child.clone());
                    after.push(child.clone());
                    continue;
                }
                // The current boundary's carriers were consumed before splitting.
                // Later boundaries must stay in the remaining table for the next cut.
                if child.is(PRIVATE, "carrier") {
                    after.push(child.clone());
                    continue;
                }
                if word(child, "tr") {
                    if child.attribute_ns(PRIVATE, "repeat") == Some("1") {
                        before.push(child.clone());
                        continue;
                    }
                    let row = row_index(child)?;
                    if row < cursor.row {
                        before.push(child.clone());
                    } else if row > cursor.row {
                        after.push(child.clone());
                    } else {
                        let (left, right) =
                            split_current_row(plan, child, cursor, token, keys, carry)?;
                        if cursor.consumed_height.is_some_and(|height| height > 1e-6) {
                            before.push(left);
                        }
                        after.push(right);
                    }
                } else if ["sdt", "sdtContent", "customXml", "ins", "moveTo"]
                    .iter()
                    .any(|name| word(child, name))
                {
                    let (left, right) = split_rows(plan, child, cursor, token, keys, carry)?;
                    let has_left = content_count(&left, "tr");
                    let has_right = content_count(&right, "tr");
                    if has_left && has_right {
                        let (left, right) = retain_control_fragments(plan, left, right)?;
                        for fragment in left {
                            before.push(fragment);
                        }
                        for fragment in right {
                            after.push(fragment);
                        }
                    } else {
                        if has_left {
                            before.push(left);
                        }
                        if has_right {
                            after.push(right);
                        }
                    }
                } else {
                    before.push(child.clone());
                }
            }
            item => before.content.push(item.clone()),
        }
    }
    Ok((before, after))
}
fn split_table(
    plan: &mut Plan,
    table: &Element,
    cursor: &Continuation,
    token: &str,
    keys: &BTreeMap<String, String>,
) -> Result<(Option<Element>, Element), ExportError> {
    let mut source = table.clone();
    tag_rows(&mut source)?;
    let rows = row_paths(&source, "tr");
    if !rows.iter().any(|path| {
        owner(&source, path).is_ok_and(|row| {
            row.attribute_ns(PRIVATE, "repeat") != Some("1")
                && row_index(row).is_ok_and(|index| index == cursor.row)
        })
    }) {
        return Err(invalid("native table continuation row has disappeared"));
    }
    let mut active = BTreeMap::<(u32, u32), Vec<u32>>::new();
    let mut carried = Vec::new();
    for path in &rows {
        let row = owner(&source, path)?;
        if row.attribute_ns(PRIVATE, "repeat") == Some("1") {
            continue;
        }
        let index = row_index(row)?;
        if index > cursor.row {
            break;
        }
        let mut column = 0u32;
        for cell_path in row_paths(row, "tc") {
            let cell = owner(row, &cell_path)?;
            let width = span(cell)?;
            let mut full = path.clone();
            full.extend(cell_path);
            let key = (column, width);
            match merge(cell) {
                Some("restart") => {
                    active.insert(key, full.clone());
                }
                Some("continue") if active.contains_key(&key) => {}
                Some("continue") => {
                    return Err(invalid(
                        "native table continuation lost a vertical-merge anchor",
                    ));
                }
                Some(_) => return Err(invalid("native table vertical merge value")),
                None => {
                    active.remove(&key);
                }
            }
            if index == cursor.row {
                if let Some(origin) = active.get(&key).filter(|origin| **origin != full) {
                    carried.push((key, origin.clone()));
                }
            }
            column += width;
        }
    }
    let mut carry = BTreeMap::new();
    for (key, path) in carried {
        let original = owner(&source, &path)?.clone();
        let (left, right) = split_body(plan, &original, cursor, token, keys)?;
        replace_cell_body(
            flow::owner_mut(&mut source, &path).map_err(ExportError::invalid)?,
            &left,
        )?;
        carry.insert(key, right);
    }
    let (before, mut after) = split_rows(plan, &source, cursor, token, keys, &carry)?;
    if !content_count(&after, "tr") {
        return Err(invalid("native table continuation has no remaining row"));
    }
    // A projected table never claims the original authored topology while a
    // stale flow remains native. Fresh reopen restores the original source key.
    for table in [&mut after] {
        let names = table
            .attrs
            .keys()
            .filter(|name| {
                table
                    .attribute_namespaces
                    .get(*name)
                    .is_some_and(|namespace| namespace == tables::TABLE_SOURCE_NAMESPACE)
                    && name.rsplit(':').next() == Some("key")
            })
            .cloned()
            .collect::<Vec<_>>();
        for name in names {
            table.remove_attr(&name);
        }
    }
    after.set_attr("xmlns:officeFlow", PRIVATE);
    after.set_attr_ns(PRIVATE, "officeFlow:tableId", &cursor.table_id);
    Ok((content_count(&before, "tr").then_some(before), after))
}
fn repeated_header(table: &Element) -> Result<Option<Element>, ExportError> {
    let mut selected = BTreeSet::new();
    let rows = row_paths(table, "tr");
    for path in &rows {
        let row = owner(table, &path)?;
        let header = row
            .children
            .iter()
            .find(|node| word(node, "trPr"))
            .and_then(|properties| {
                properties
                    .children
                    .iter()
                    .find(|node| word(node, "tblHeader"))
            })
            .is_some_and(|node| {
                !matches!(
                    node.attribute_ns(super::WORD_NS, "val"),
                    Some("0" | "false" | "off")
                )
            });
        if !header {
            break;
        }
        selected.insert(row_index(row)?);
    }
    if selected.is_empty() {
        return Ok(None);
    }
    // The existing Canvas layout extends a declared header through every
    // crossing rowSpan. Mirror that exact source range in native fragments;
    // cloning only the flagged row would repeat an anchor's body suffix.
    let mut active = BTreeMap::<(u32, u32), (u32, u32)>::new();
    let mut spans = Vec::new();
    for path in &rows {
        let row = owner(table, path)?;
        let index = row_index(row)?;
        let mut column = 0u32;
        for cell_path in row_paths(row, "tc") {
            let cell = owner(row, &cell_path)?;
            let width = span(cell)?;
            let key = (column, width);
            match merge(cell) {
                Some("restart") => {
                    if let Some(previous) = active.insert(key, (index, index + 1)) {
                        spans.push(previous);
                    }
                }
                Some("continue") => {
                    let previous = active.get_mut(&key).ok_or_else(|| {
                        invalid("native repeated header lost a vertical-merge anchor")
                    })?;
                    previous.1 = index + 1;
                }
                Some(_) => return Err(invalid("native repeated header vertical merge value")),
                None => {
                    if let Some(previous) = active.remove(&key) {
                        spans.push(previous);
                    }
                }
            }
            column = column
                .checked_add(width)
                .ok_or_else(|| invalid("native repeated header column capacity"))?;
        }
    }
    spans.extend(active.into_values());
    let mut end = selected
        .last()
        .copied()
        .ok_or_else(|| invalid("native repeated header range"))?
        + 1;
    loop {
        let next = spans
            .iter()
            .filter(|(start, _)| *start < end)
            .map(|(_, stop)| *stop)
            .max()
            .unwrap_or(end)
            .max(end);
        if next == end {
            break;
        }
        end = next;
    }
    for path in &rows {
        let index = row_index(owner(table, path)?)?;
        if index < end {
            selected.insert(index);
        }
    }
    fn filter(node: &Element, selected: &BTreeSet<u32>) -> Result<Element, ExportError> {
        let mut result = empty_like(node);
        for content in &node.content {
            match content {
                Content::Child(index) => {
                    let child = node
                        .children
                        .get(*index)
                        .ok_or_else(|| invalid("native repeated header mixed content"))?;
                    if metadata(child) {
                        result.push(child.clone());
                    } else if word(child, "tr") {
                        if selected.contains(&row_index(child)?) {
                            result.push(child.clone());
                        }
                    } else if ["sdt", "sdtContent", "customXml", "ins", "moveTo"]
                        .iter()
                        .any(|name| word(child, name))
                    {
                        let filtered = filter(child, selected)?;
                        if content_count(&filtered, "tr") {
                            result.push(filtered);
                        }
                    }
                }
                item => result.content.push(item.clone()),
            }
        }
        Ok(result)
    }
    Ok(Some(filter(table, &selected)?))
}
fn append_repeated_header(
    plan: &mut Plan,
    table: &mut Element,
    header: &Element,
) -> Result<(), ExportError> {
    let mut header = header.clone();
    strip_private(&mut header);
    plan.remap_repeated_identities(&mut header)?;
    for path in row_paths(&header, "tr") {
        let row = flow::owner_mut(&mut header, &path).map_err(ExportError::invalid)?;
        let mut properties = row
            .children
            .iter()
            .find(|node| word(node, "trPr"))
            .cloned()
            .unwrap_or_else(|| element("trPr"));
        replace_property(&mut properties, "tblHeader", value("tblHeader", "1"));
        order_properties(&mut properties);
        row.replace_children(|node| word(node, "trPr"), Vec::new());
        row.insert_before(|_| true, properties);
        row.set_attr("xmlns:officeFlow", PRIVATE);
        row.set_attr_ns(PRIVATE, "officeFlow:repeat", "1");
    }
    let rows = header
        .children
        .into_iter()
        .filter(|node| !word(node, "tblPr") && !word(node, "tblGrid"))
        .collect::<Vec<_>>();
    let start = table
        .children
        .iter()
        .position(|node| !word(node, "tblPr") && !word(node, "tblGrid"))
        .unwrap_or(table.children.len());
    flow::splice(table, start, 0, rows).map_err(ExportError::invalid)
}
fn take_drawings(
    node: &mut Element,
    expected: &BTreeSet<String>,
    found: &mut BTreeSet<String>,
    result: &mut Vec<Element>,
) -> Result<(), ExportError> {
    let mut index = 0;
    while index < node.children.len() {
        if marker_run(&node.children[index], expected) {
            let run = node.children[index].clone();
            let drawing = &run.children[0];
            for anchor in &drawing.children {
                for property in &anchor.children {
                    if property.name == "docPr" {
                        let id = property
                            .attribute_ns("", "id")
                            .ok_or_else(|| invalid("native table watermark identity"))?;
                        if !expected.contains(id) || !found.insert(id.into()) {
                            return Err(invalid("duplicate native table page drawing"));
                        }
                    }
                }
            }
            result.push(run);
            flow::splice(node, index, 1, Vec::new()).map_err(ExportError::invalid)?;
        } else {
            take_drawings(&mut node.children[index], expected, found, result)?;
            index += 1;
        }
    }
    Ok(())
}
fn take_carriers(
    node: &mut Element,
    token: &str,
    count: &mut usize,
    output: &mut Vec<Element>,
) -> Result<(), ExportError> {
    let mut index = 0;
    while index < node.children.len() {
        let child = &node.children[index];
        if child.is(PRIVATE, "carrier") && child.attribute_ns("", "boundary") == Some(token) {
            *count = count
                .checked_add(1)
                .ok_or_else(|| invalid("staged table carrier count"))?;
            output.extend(child.children.iter().cloned());
            flow::splice(node, index, 1, Vec::new()).map_err(ExportError::invalid)?;
        } else {
            take_carriers(&mut node.children[index], token, count, output)?;
            index += 1;
        }
    }
    Ok(())
}
fn validate_native_cuts(
    table: &Element,
    boundaries: &[Boundary],
) -> Result<BTreeSet<String>, ExportError> {
    let mut expected = BTreeSet::new();
    let mut tokens = BTreeSet::new();
    for boundary in boundaries {
        tokens.insert(boundary.token.clone());
        let mut sources = BTreeSet::new();
        let mut cuts = Vec::new();
        boundary.cursor.text_points(&mut sources, &mut cuts);
        for cut in cuts {
            expected.insert((boundary.token.clone(), cut.block_id.clone()));
        }
    }
    fn collect(
        node: &Element,
        tokens: &BTreeSet<String>,
        found: &mut BTreeSet<(String, String)>,
    ) -> Result<(), ExportError> {
        if node.is(PRIVATE, "cut")
            && node
                .attribute_ns("", "boundary")
                .is_some_and(|token| tokens.contains(token))
        {
            let token = node
                .attribute_ns("", "boundary")
                .ok_or_else(|| invalid("native retained table cut token"))?;
            let block = node
                .attribute_ns("", "blockId")
                .ok_or_else(|| invalid("native retained table cut source"))?;
            if !found.insert((token.into(), block.into())) {
                return Err(invalid("duplicate native retained table cut"));
            }
        }
        for child in &node.children {
            collect(child, tokens, found)?;
        }
        Ok(())
    }
    let mut found = BTreeSet::new();
    collect(table, &tokens, &mut found)?;
    if found != expected {
        return Err(invalid(
            "a retained native table is missing a complete source cursor cut",
        ));
    }
    Ok(tokens)
}
pub(super) fn project(
    plan: &mut Plan,
    table: &Element,
    boundaries: Vec<Boundary>,
    keys: &BTreeMap<String, String>,
    keep_owner: bool,
    paragraph_markers: &BTreeSet<String>,
    consumed: &mut BTreeSet<String>,
) -> Result<Vec<Element>, ExportError> {
    let mut remaining = table.clone();
    let mut result = Vec::new();
    tag_rows(&mut remaining)?;
    let mut header = repeated_header(&remaining)?;
    // Empty physical continuations can split rows while each original SDT
    // remains in its one nonempty fragment. Other native source-line carriers
    // retain the existing owner-preserving path and its duplication guards.
    let standalone =
        !boundaries.is_empty() && boundaries.iter().all(|boundary| boundary.carriers > 0);
    if standalone
        && boundaries
            .iter()
            .any(|boundary| boundary.cursor.repeat_header)
    {
        if let Some(header) = &mut header {
            if super::native_flow::contains_single_owner(header) {
                repeated_controls::prepare(plan, &mut remaining, header)?;
            }
        }
    }
    if keep_owner && !standalone {
        let tokens = validate_native_cuts(&remaining, &boundaries)?;
        let rows = row_paths(&remaining, "tr");
        let mut previous = None;
        let mut drawings = BTreeSet::new();
        let mut independent = BTreeSet::new();
        super::native_flow::contained_drawings(&remaining, paragraph_markers, &mut independent, 0)?;
        for boundary in &boundaries {
            let position = (
                boundary.cursor.row,
                boundary.cursor.consumed_height.unwrap_or(0.0),
            );
            if previous.is_some_and(|(row, height)| {
                position.0 < row || position.0 == row && position.1 < height
            }) || !rows.iter().any(|path| {
                owner(&remaining, path)
                    .is_ok_and(|row| row_index(row).is_ok_and(|row| row == position.0))
            }) {
                return Err(invalid("retained native table source cursor order/row"));
            }
            previous = Some(position);
            drawings.extend(boundary.drawings.iter().cloned());
        }
        if boundaries
            .iter()
            .any(|boundary| boundary.cursor.repeat_header)
        {
            let header = header
                .as_ref()
                .ok_or_else(|| invalid("retained native table has no repeated header range"))?;
            let header_rows = row_paths(header, "tr").len();
            // Word repeats the same native owners rather than cloned bound
            // or repeating controls. Extend the original header flags through
            // the exact merged range already used by the Canvas layout.
            for path in rows.iter().take(header_rows) {
                let row = flow::owner_mut(&mut remaining, path).map_err(ExportError::invalid)?;
                let mut properties = row
                    .children
                    .iter()
                    .find(|node| word(node, "trPr"))
                    .cloned()
                    .unwrap_or_else(|| element("trPr"));
                replace_property(&mut properties, "tblHeader", value("tblHeader", "1"));
                row.replace_children(|node| word(node, "trPr"), Vec::new());
                row.insert_before(|_| true, properties);
            }
        }
        drawings.extend(independent.iter().cloned());
        let projected = super::native_flow::table(&remaining, &drawings, &tokens)?;
        for id in independent {
            if !consumed.insert(id) {
                return Err(invalid("a native table source line was consumed twice"));
            }
        }
        return Ok(vec![projected]);
    }
    let mut previous_row = 0;
    let mut previous_height = 0.0;
    for boundary in boundaries {
        if boundary.cursor.row < previous_row
            || boundary.cursor.row == previous_row
                && boundary.cursor.consumed_height.unwrap_or(0.0) < previous_height
        {
            return Err(invalid("table physical source cursors are not monotonic"));
        }
        let mut found = BTreeSet::new();
        let mut drawings = Vec::new();
        let mut carriers = 0;
        take_carriers(
            &mut remaining,
            &boundary.token,
            &mut carriers,
            &mut drawings,
        )?;
        if carriers != boundary.carriers {
            return Err(invalid(&format!(
                "physical table boundary is missing its complete staged carrier: \
                     expected {}, found {carriers}",
                boundary.carriers
            )));
        }
        for carrier in &drawings {
            super::native_flow::contained_drawings(carrier, &boundary.drawings, &mut found, 0)?;
        }
        let inline = boundary.drawings.difference(&found).cloned().collect();
        take_drawings(&mut remaining, &inline, &mut found, &mut drawings)?;
        if found != boundary.drawings {
            return Err(invalid("table page carrier is missing a native drawing"));
        }
        let mut cursor = boundary.cursor.clone();
        if cursor.row == previous_row {
            cursor.source_height = cursor
                .source_height
                .map(|height| (height - previous_height).max(0.0));
            cursor.consumed_height = cursor
                .consumed_height
                .map(|height| (height - previous_height).max(0.0));
        }
        let (before, mut after) = split_table(plan, &remaining, &cursor, &boundary.token, keys)?;
        if boundary.cursor.repeat_header {
            if let Some(header) = &header {
                append_repeated_header(plan, &mut after, header)?;
            } else {
                return Err(invalid(
                    "layout repeated header has no complete native source range",
                ));
            }
        }
        if let Some(mut before) = before {
            if !result.is_empty() {
                trim_empty_continuation_extent(&mut before)?;
            }
            let names = before
                .attrs
                .keys()
                .filter(|name| {
                    before
                        .attribute_namespaces
                        .get(*name)
                        .is_some_and(|namespace| namespace == tables::TABLE_SOURCE_NAMESPACE)
                        && name.rsplit(':').next() == Some("key")
                })
                .cloned()
                .collect::<Vec<_>>();
            for name in names {
                before.remove_attr(&name);
            }
            result.push(before);
        } else {
            return Err(invalid(
                "table page carrier has no preceding source fragment",
            ));
        }
        let mut carrier = element("p");
        let mut properties = element("pPr");
        properties.push(value("pageBreakBefore", "1"));
        properties.push(value("outlineLvl", "9"));
        let mut spacing = element("spacing");
        for (name, value) in [
            ("before", "0"),
            ("after", "0"),
            ("line", "1"),
            ("lineRule", "exact"),
        ] {
            spacing.set_attr_ns(super::WORD_NS, &format!("w:{name}"), value);
        }
        properties.push(spacing);
        order_properties(&mut properties);
        carrier.push(properties);
        for drawing in drawings {
            carrier.push(drawing);
        }
        result.push(carrier);
        remaining = after;
        previous_row = boundary.cursor.row;
        previous_height = boundary.cursor.consumed_height.unwrap_or(0.0);
    }
    if !result.is_empty() {
        trim_empty_continuation_extent(&mut remaining)?;
    }
    result.push(remaining);
    for node in &mut result {
        strip_private(node);
    }
    Ok(result)
}
