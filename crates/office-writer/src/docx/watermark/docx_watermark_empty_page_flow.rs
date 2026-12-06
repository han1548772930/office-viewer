//! Disposable paragraph carriers at real authored break boundaries. Their
//! complete original paragraph belongs to the existing guarded part inverse.
use super::{CONTENT_NAMESPACES, ExportError, WORD_NS, element, invalid, order_properties};
use office_io_common::conditional_format_xml::{self as native, Element};
use office_io_common::document_watermark_page_flow as flow;
use serde::Deserialize;

const PRIVATE: &str = "urn:office-studio:watermark-empty-page-flow-internal:1";

#[derive(Clone, Debug, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub(crate) struct BreakSource {
    pub kind: String,
    pub side: String,
    pub transition: String,
}
impl BreakSource {
    pub fn validate(&self, kind: &str) -> Result<(), ExportError> {
        if self.kind != kind
            || !["pageBreak", "columnBreak", "sectionBreak"].contains(&kind)
            || !["before", "after"].contains(&self.side.as_str())
            || !["none", "column", "page"].contains(&self.transition.as_str())
            || kind == "pageBreak" && self.transition == "column"
        {
            return Err(invalid("empty-page break source kind/side"));
        }
        Ok(())
    }
}

pub(crate) fn placement(source: &BreakSource, xml: &str) -> Result<String, ExportError> {
    source.validate(&source.kind)?;
    let mut root = native::parse(&format!(
        "<officeEmpty:at xmlns:officeEmpty=\"{}\" {}>{}</officeEmpty:at>",
        PRIVATE, CONTENT_NAMESPACES, xml
    ))
    .map_err(ExportError::invalid)?;
    root.set_attr("side", &source.side);
    root.set_attr("kind", &source.kind);
    root.set_attr("transition", &source.transition);
    Ok(root.render())
}
pub(crate) fn normalization() -> String {
    format!("<officeEmpty:normalize xmlns:officeEmpty=\"{PRIVATE}\"/>")
}

/// The writer supplies the actual current break paragraph, including section
/// properties. Ordinary table-source markers remain in that same paragraph.
pub(crate) fn attach(original: &str, events: &str) -> Result<String, ExportError> {
    let root = native::parse(&format!(
        "<officeEmpty:root xmlns:officeEmpty=\"{}\" {}>{}{}</officeEmpty:root>",
        PRIVATE, CONTENT_NAMESPACES, original, events
    ))
    .map_err(ExportError::invalid)?;
    let mut children = root.children.into_iter();
    let mut paragraph = children
        .next()
        .filter(|node| node.is(WORD_NS, "p"))
        .ok_or_else(|| invalid("empty-page source has no native break paragraph"))?;
    for child in children {
        paragraph.push(child);
    }
    Ok(paragraph.render())
}

pub(super) fn has_private(node: &Element) -> bool {
    node.is(PRIVATE, "at") || node.is(PRIVATE, "normalize") || node.children.iter().any(has_private)
}
pub(super) fn is_source(node: &Element) -> bool {
    node.is(WORD_NS, "p")
        && node
            .children
            .iter()
            .any(|child| child.is(PRIVATE, "at") || child.is(PRIVATE, "normalize"))
}
pub(super) fn strip_private(node: &mut Element) {
    node.replace_children(
        |child| child.is(PRIVATE, "at") || child.is(PRIVATE, "normalize"),
        Vec::new(),
    );
    for child in &mut node.children {
        strip_private(child);
    }
}

fn carrier(contents: Vec<Element>) -> Element {
    let mut paragraph = element("p");
    let mut properties = element("pPr");
    for name in ["keepNext", "keepLines", "widowControl", "snapToGrid"] {
        let mut property = element(name);
        property.set_attr_ns(WORD_NS, "w:val", "0");
        properties.push(property);
    }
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
    order_properties(&mut properties);
    paragraph.push(properties);
    for content in contents {
        paragraph.push(content);
    }
    paragraph
}

pub(super) fn project_source(source: &Element) -> Result<Vec<Element>, ExportError> {
    if !is_source(source) {
        return Err(invalid("empty-page source paragraph marker"));
    }
    let mut before = Vec::new();
    let mut after = Vec::new();
    let mut retain_after = false;
    let mut normalize = source
        .children
        .iter()
        .any(|node| node.is(PRIVATE, "normalize"));
    for marker in source.children.iter().filter(|node| node.is(PRIVATE, "at")) {
        let side = marker
            .attribute_ns("", "side")
            .ok_or_else(|| invalid("empty-page source side"))?;
        let kind = marker
            .attribute_ns("", "kind")
            .ok_or_else(|| invalid("empty-page source kind"))?;
        let transition = marker
            .attribute_ns("", "transition")
            .ok_or_else(|| invalid("empty-page source transition"))?;
        BreakSource {
            kind: kind.into(),
            side: side.into(),
            transition: transition.into(),
        }
        .validate(kind)?;
        normalize |= kind == "pageBreak" && transition == "none";
        let target = if side == "before" {
            &mut before
        } else {
            retain_after = true;
            &mut after
        };
        target.extend(marker.children.iter().cloned());
    }
    let mut paragraph = source.clone();
    strip_private(&mut paragraph);
    if normalize {
        fn remove(node: &mut Element) -> usize {
            let count = node
                .children
                .iter()
                .filter(|child| {
                    child.is(WORD_NS, "br") && child.attribute_ns(WORD_NS, "type") == Some("page")
                })
                .count();
            node.replace_children(
                |child| {
                    child.is(WORD_NS, "br") && child.attribute_ns(WORD_NS, "type") == Some("page")
                },
                Vec::new(),
            );
            count + node.children.iter_mut().map(remove).sum::<usize>()
        }
        if remove(&mut paragraph) != 1 {
            return Err(invalid(
                "reused page boundary has no unique native page break",
            ));
        }
    }
    let mut output = Vec::new();
    if !before.is_empty() {
        output.push(carrier(before));
    }
    output.push(paragraph);
    if retain_after {
        output.push(carrier(after));
    }
    Ok(output)
}

/// A complete table replacement already owns its nested inverse. Resolve
/// break carriers inside those fragments before recording the sibling range.
pub(super) fn project_nested(node: &mut Element, count: &mut usize) -> Result<(), ExportError> {
    let mut index = 0;
    while index < node.children.len() {
        if is_source(&node.children[index]) {
            *count = count
                .checked_add(1)
                .filter(|count| *count <= 4096)
                .ok_or_else(|| invalid("empty-page carrier budget"))?;
            let replacements = project_source(&node.children[index])?;
            let length = replacements.len();
            flow::splice(node, index, 1, replacements).map_err(ExportError::invalid)?;
            index += length;
        } else {
            project_nested(&mut node.children[index], count)?;
            index += 1;
        }
    }
    Ok(())
}
