//! One namespace-aware chart ordinal shared by import, source capture and
//! drawing ownership. Only the selected MCE branch participates in the model.
use std::collections::BTreeMap;
use office_io_common::{conditional_format_xml::Element, chart_native_merge as chart, sheet_shape};

const MC_NS: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const STRICT_REL_NS: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";
type Scope = BTreeMap<String, String>;

pub(crate) struct ChartReference<'a> {
    pub(crate) anchor: &'a Element,
    pub(crate) frame: &'a Element,
    pub(crate) graphic: &'a Element,
    pub(crate) relationship_id: &'a str,
}
struct Scoped<'a> { node: &'a Element, scope: Scope }
fn invalid(message: &str) -> String { format!("CHART_NATIVE_SOURCE_INVALID: {message}") }
fn scope(node: &Element, inherited: &Scope) -> Scope {
    let mut result = inherited.clone();
    for (name, value) in &node.attrs {
        if name == "xmlns" { result.insert(String::new(), value.clone()); }
        else if let Some(prefix) = name.strip_prefix("xmlns:") { result.insert(prefix.into(), value.clone()); }
    }
    result
}
fn understood(namespace: &str) -> bool {
    matches!(namespace,
        sheet_shape::DRAWING_NS | "http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing" |
        sheet_shape::MAIN_NS | "http://purl.oclc.org/ooxml/drawingml/main" |
        chart::CHART_NS | chart::STRICT_CHART_NS | sheet_shape::REL_NS | STRICT_REL_NS)
}
fn choice_supported(choice: &Element, inherited: &Scope) -> Result<bool, String> {
    let required = choice.attribute_ns("", "Requires").filter(|value| !value.trim().is_empty())
        .ok_or_else(|| invalid("MCE Choice has no required namespace prefixes"))?;
    let current = scope(choice, inherited);
    let mut supported = true;
    for prefix in required.split_whitespace() {
        if prefix.contains(':') { return Err(invalid("MCE Requires must contain namespace prefixes")); }
        let namespace = current.get(prefix).ok_or_else(|| invalid("MCE Requires has an unbound prefix"))?;
        supported &= understood(namespace);
    }
    Ok(supported)
}
fn append_active<'a>(node: &'a Element, inherited: &Scope, depth: usize,
    result: &mut Vec<Scoped<'a>>) -> Result<(), String> {
    if depth > 128 { return Err(invalid("MCE branch nesting exceeds the XML depth budget")); }
    let current = scope(node, inherited);
    if !node.is(MC_NS, "AlternateContent") {
        result.push(Scoped { node, scope: current }); return Ok(());
    }
    let mut chosen = None;
    let mut fallback = None;
    let mut choices = 0usize;
    for child in &node.children {
        if child.is(MC_NS, "Choice") {
            if fallback.is_some() { return Err(invalid("MCE Choice follows Fallback")); }
            choices += 1;
            let supported = choice_supported(child, &current)?;
            if chosen.is_none() && supported { chosen = Some(child); }
        } else if child.is(MC_NS, "Fallback") {
            if fallback.replace(child).is_some() { return Err(invalid("MCE has competing Fallback branches")); }
        } else if child.namespace == MC_NS {
            return Err(invalid("MCE AlternateContent has an invalid child"));
        }
    }
    if choices == 0 { return Err(invalid("MCE AlternateContent has no Choice")); }
    if let Some(branch) = chosen.or(fallback) {
        let branch_scope = scope(branch, &current);
        for child in &branch.children { append_active(child, &branch_scope, depth + 1, result)?; }
    }
    Ok(())
}
fn active_children<'a>(node: &'a Element, inherited: &Scope) -> Result<Vec<Scoped<'a>>, String> {
    let current = scope(node, inherited);
    let mut result = Vec::new();
    for child in &node.children { append_active(child, &current, 0, &mut result)?; }
    Ok(result)
}
fn relationship_id(reference: &Element) -> Result<&str, String> {
    let ids = reference.attrs.iter().filter(|(name, _)| name.rsplit(':').next() == Some("id")
        && reference.attribute_namespaces.get(*name).is_some_and(|namespace|
            namespace == sheet_shape::REL_NS || namespace == STRICT_REL_NS))
        .map(|(_, value)| value.as_str()).collect::<Vec<_>>();
    if ids.len() != 1 || ids[0].trim().is_empty() {
        return Err(invalid("chart reference requires one typed relationship ID"));
    }
    Ok(ids[0])
}
fn frame_reference<'a>(anchor: &'a Element, frame: &'a Element, inherited: &Scope)
    -> Result<Option<ChartReference<'a>>, String> {
    let mut result = None;
    for graphic in active_children(frame, inherited)?.into_iter()
        .filter(|child| sheet_shape::native::main(child.node, "graphic")) {
        let data = active_children(graphic.node, &graphic.scope)?.into_iter()
            .filter(|child| sheet_shape::native::main(child.node, "graphicData")).collect::<Vec<_>>();
        let charts = data.iter().filter(|child| chart::is_chart_graphic(child.node)).collect::<Vec<_>>();
        if charts.is_empty() { continue; }
        if data.len() != 1 || charts.len() != 1 || result.is_some() {
            return Err(invalid("chart drawing frame has competing graphics"));
        }
        let data = charts[0];
        let references = active_children(data.node, &data.scope)?.into_iter()
            .filter(|child| child.node.name == "chart"
                && matches!(child.node.namespace.as_str(), chart::CHART_NS | chart::STRICT_CHART_NS))
            .collect::<Vec<_>>();
        if references.len() != 1 { return Err(invalid("chart graphic requires one real chart reference")); }
        result = Some(ChartReference { anchor, frame, graphic: data.node,
            relationship_id: relationship_id(references[0].node)? });
    }
    Ok(result)
}
fn walk_frames<'a>(anchor: &'a Element, container: &'a Element, inherited: &Scope,
    result: &mut Vec<ChartReference<'a>>) -> Result<(), String> {
    for child in active_children(container, inherited)? {
        if sheet_shape::native::drawing(child.node, "graphicFrame") {
            if let Some(reference) = frame_reference(anchor, child.node, &child.scope)? {
                result.push(reference);
                if result.len() > 4096 { return Err(invalid("worksheet chart count exceeds 4096")); }
            }
        } else if sheet_shape::native::drawing(child.node, "grpSp") {
            walk_frames(anchor, child.node, &child.scope, result)?;
        }
    }
    Ok(())
}
pub(crate) fn chart_references(drawing: &Element) -> Result<Vec<ChartReference<'_>>, String> {
    if !sheet_shape::native::drawing(drawing, "wsDr") { return Err(invalid("drawing owner has no real wsDr root")); }
    let mut result = Vec::new();
    for anchor in active_children(drawing, &Scope::new())? {
        if ["absoluteAnchor", "oneCellAnchor", "twoCellAnchor"].iter()
            .any(|name| sheet_shape::native::drawing(anchor.node, name)) {
            walk_frames(anchor.node, anchor.node, &anchor.scope, &mut result)?;
        }
    }
    Ok(result)
}

/// A disposable geometry view. Source fingerprints, dependency capture and
/// writeback always use the original drawing, including inactive branches.
pub(crate) fn active_drawing_view(drawing: &Element) -> Result<Element, String> {
    fn project(node: &Element, inherited: &Scope) -> Result<Element, String> {
        let mut result = node.clone();
        let children = active_children(node, inherited)?.into_iter()
            .map(|child| project(child.node, &child.scope)).collect::<Result<Vec<_>, _>>()?;
        result.replace_children(|_| true, children);
        Ok(result)
    }
    if !sheet_shape::native::drawing(drawing, "wsDr") { return Err(invalid("drawing owner has no real wsDr root")); }
    project(drawing, &Scope::new())
}

#[cfg(test)]
#[path = "sheet_chart_references_tests.rs"]
mod tests;
