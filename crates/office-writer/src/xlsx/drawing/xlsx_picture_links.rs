use super::{shapes, Element, ExportError};
use serde_json::Value;
use std::collections::{BTreeMap, BTreeSet};

pub(super) struct PictureLink<'a> {
    target: &'a str,
    tooltip: Option<&'a str>,
}

// Keep workbook locations in the body until the drawing reader resolves them.
fn external_target(target: &str) -> bool {
    if target.chars().any(|ch| ch.is_control() || ch.is_whitespace() || ch == '\\') { return false; }
    let Some((scheme, tail)) = target.split_once(':') else { return false };
    if scheme.eq_ignore_ascii_case("mailto") {
        let address = tail.split('?').next().unwrap_or_default();
        let lower = tail.to_ascii_lowercase();
        return address.split_once('@').is_some_and(|(user, host)| !user.is_empty() && !host.is_empty() && !host.contains('@'))
            && !tail.contains('/') && !lower.contains("%0d") && !lower.contains("%0a");
    }
    if !scheme.eq_ignore_ascii_case("http") && !scheme.eq_ignore_ascii_case("https") { return false; }
    tail.strip_prefix("//").and_then(|rest| rest.split(['/', '?', '#']).next())
        .is_some_and(|host| !host.is_empty() && !host.starts_with(':') && !host.contains('@'))
}

pub(super) fn picture_links(cell: &Value) -> BTreeMap<&str, PictureLink<'_>> {
    let public = &cell["metadata"]["publicBody"];
    let body = &public["body"];
    let mut ranges: Vec<_> = body["customRanges"].as_array().into_iter().flatten().filter_map(|item| {
        let start = item["startIndex"].as_u64()?;
        let end = item["endIndex"].as_u64()?;
        (item["rangeType"].as_u64() == Some(0) && start <= end && item["properties"]["url"].is_string())
            .then_some((start, end, &item["properties"]))
    }).collect();
    ranges.sort_by_key(|entry| entry.0);
    let mut ranges = ranges.into_iter().peekable();
    let mut active = Vec::new();
    let mut blocks = BTreeMap::new();
    let mut ids = BTreeSet::new();
    if let Some(id) = cell["image"]["id"].as_str() { ids.insert(id); }
    if let Some(drawings) = public["drawings"].as_object() {
        ids.extend(drawings.keys().map(String::as_str));
    }
    for block in body["customBlocks"].as_array().into_iter().flatten() {
        if let (Some(at), Some(id)) = (block["startIndex"].as_u64(), block["blockId"].as_str()) {
            if ids.contains(id) { blocks.insert(at, id); }
        }
    }
    let mut links = BTreeMap::new();
    for (at, unit) in body["dataStream"].as_str().unwrap_or_default().encode_utf16().enumerate() {
        if unit != 8 { continue; }
        let at = at as u64;
        let Some(&id) = blocks.get(&at) else { continue };
        while ranges.peek().is_some_and(|range| range.0 <= at) { active.push(ranges.next().unwrap()); }
        while active.last().is_some_and(|range| range.1 < at) { active.pop(); }
        if let Some((_, _, props)) = active.last() {
            ids.remove(id);
            let target = props["url"].as_str().unwrap_or_default();
            if external_target(target) {
                links.insert(id, PictureLink { target, tooltip: props["tooltip"].as_str().or_else(|| props["_xlsxHyperlinkTooltip"].as_str()) });
            }
        }
    }
    if let Some(target) = cell["hyperlink"].as_str().filter(|url| external_target(url)) {
        for id in ids { links.insert(id, PictureLink { target, tooltip: cell["metadata"]["hyperlinkTooltip"].as_str() }); }
    }
    links
}

pub(super) fn attach(anchor: &mut Element, resources: &mut Vec<shapes::Resource>, link: &PictureLink<'_>) -> Result<(), ExportError> {
    let mut props = anchor;
    for name in ["pic", "nvPicPr", "cNvPr"] {
        props = props.children.iter_mut().find(|node| shapes::native::drawing(node, name))
            .ok_or_else(|| ExportError::invalid("missing cell picture click owner"))?;
    }
    let id = "rIdCellPictureClick";
    let mut click = Element::prefixed(shapes::MAIN_NS, "a", "hlinkClick");
    click.set_attr_ns(shapes::REL_NS, "r:id", id);
    if let Some(tip) = link.tooltip.filter(|tip| !tip.is_empty() && !tip.chars().any(char::is_control)) {
        click.set_attr("tooltip", tip);
    }
    props.insert_before(|node| matches!(node.name.as_str(), "extLst" | "hlinkHover"), click);
    resources.push(shapes::Resource { id: id.into(), kind: "hyperlink".into(), target: Some(link.target.into()), mime_type: None, data_base64: None });
    Ok(())
}
