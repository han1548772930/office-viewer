//! Native XLSX control ownership and metadata.
//!
//! Relationship types, extension wrappers, and record attributes follow ONLYOFFICE
//! x2t 17bd0351dd86be42e98382086938e18969a4e7ab, OOXML/XlsxFormat/{Slicer,Timelines}
//! and OOXML/PPTXFormat/Logic/GraphicFrame.cpp. Related XML parts are retained as
//! authored for later reconciliation by the writer.

use std::collections::{BTreeMap, BTreeSet};
use std::io::{BufReader, Cursor};

use office_io_common::conditional_format_xml::{self as xml, Element, XmlName, XmlSelectionLimits};
use office_io_common::sheet_shape::{Affine, native_groups};
use serde::Serialize;
use zip::ZipArchive;

use crate::xlsx_parts::{self, Relationship};

const X15: &str = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const STRICT_REL: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";
const XDR: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const STRICT_XDR: &str = "http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing";
const DRAWING: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const STRICT_DRAWING: &str = "http://purl.oclc.org/ooxml/drawingml/main";
const DRAWING_SLICER: &str = "http://schemas.microsoft.com/office/drawing/2010/slicer";
const DRAWING_TIMELINE: &str = "http://schemas.microsoft.com/office/drawing/2012/timeslicer";
const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const MAX_SOURCE_BYTES: usize = 32 * 1024 * 1024;
const MAX_CONTROL_PARTS: usize = 4096;

type Archive<'a> = ZipArchive<Cursor<&'a [u8]>>;

#[derive(Clone, Copy, Debug, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
enum Kind {
    Slicer,
    Timeline,
}

impl Kind {
    fn from_reference(node: &Element, workbook: bool) -> Option<Self> {
        match (node.namespace.as_str(), node.name.as_str(), workbook) {
            (xml::X14_NAMESPACE | X15, "slicerCaches", true)
            | (xml::X14_NAMESPACE | X15, "slicerList", false) => Some(Self::Slicer),
            (X15, "timelineCacheRefs", true) | (X15, "timelineRefs", false) => Some(Self::Timeline),
            _ => None,
        }
    }

    fn from_drawing(node: &Element) -> Option<Self> {
        match (node.namespace.as_str(), node.name.as_str()) {
            (DRAWING_SLICER, "slicer") => Some(Self::Slicer),
            (DRAWING_TIMELINE, "timeslicer") => Some(Self::Timeline),
            _ => None,
        }
    }

    fn record_name(self) -> &'static str {
        match self {
            Self::Slicer => "slicer",
            Self::Timeline => "timeline",
        }
    }

    fn collection_name(self) -> &'static str {
        match self {
            Self::Slicer => "slicers",
            Self::Timeline => "timelines",
        }
    }

    fn cache_name(self) -> &'static str {
        match self {
            Self::Slicer => "slicerCacheDefinition",
            Self::Timeline => "timelineCacheDefinition",
        }
    }

    fn accepts(self, node: &Element, name: &str) -> bool {
        match self {
            Self::Slicer => node.is(xml::X14_NAMESPACE, name) || node.is(X15, name),
            Self::Timeline => node.is(X15, name),
        }
    }

    fn relationship(self, workbook: bool) -> &'static str {
        match (self, workbook) {
            (Self::Slicer, true) => {
                "http://schemas.microsoft.com/office/2007/relationships/slicerCache"
            }
            (Self::Slicer, false) => {
                "http://schemas.microsoft.com/office/2007/relationships/slicer"
            }
            (Self::Timeline, true) => {
                "http://schemas.microsoft.com/office/2011/relationships/timelineCache"
            }
            (Self::Timeline, false) => {
                "http://schemas.microsoft.com/office/2011/relationships/timeline"
            }
        }
    }
}

/// A complete read of the related native parts, with names and identities left
/// in their original OPC scope for binding after workbook normalization.
#[derive(Debug, Default, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase")]
pub struct NativeSlicerSource {
    // The control DTO uses plain JavaScript objects, whose keys must be strings.
    // Keep the same decimal keys emitted by the native JSON envelope.
    sheets: BTreeMap<String, String>,
    views: Vec<NativeView>,
    caches: Vec<NativeCache>,
    drawings: Vec<NativeDrawing>,
    parts: Vec<RelatedPart>,
    extensions: Vec<SourceFragment>,
    styles: Vec<SourceFragment>,
    #[serde(skip_serializing_if = "Option::is_none")]
    default_slicer_style: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    default_timeline_style: Option<String>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
struct NativeView {
    kind: Kind,
    office_sheet_id: u32,
    sheet_name: String,
    part_path: String,
    name: String,
    cache_name: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    uid: Option<String>,
    attributes: BTreeMap<String, String>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
struct NativeCache {
    kind: Kind,
    part_path: String,
    name: String,
    source_name: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pivot_cache_path: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    field_index: Option<usize>,
    #[serde(skip_serializing_if = "Option::is_none")]
    table: Option<NativeTable>,
    reports: Vec<NativeReport>,
    #[serde(skip_serializing_if = "BTreeMap::is_empty")]
    settings: BTreeMap<String, String>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    member_states: Vec<NativeMemberState>,
    #[serde(skip_serializing_if = "Option::is_none")]
    timeline_state: Option<NativeTimelineState>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
struct NativeReport {
    office_sheet_id: u32,
    name: String,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
struct NativeTable {
    office_table_id: u32,
    column: u32,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
struct NativeMemberState {
    index: u32,
    selected: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    no_data: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    value: Option<NativeMemberValue>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
struct NativeMemberValue {
    kind: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    value: Option<String>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
struct NativeTimelineState {
    #[serde(skip_serializing_if = "Option::is_none")]
    filter_type: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    selection: Option<NativeDateBounds>,
    #[serde(skip_serializing_if = "Option::is_none")]
    bounds: Option<NativeDateBounds>,
    #[serde(skip_serializing_if = "Option::is_none")]
    use_whole_day: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    field: Option<u32>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
struct NativeDateBounds {
    start: String,
    end: String,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
struct RelatedPart {
    path: String,
    owner: String,
    relationship_id: String,
    relationship_type: String,
    xml: String,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
struct SourceFragment {
    owner: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    extension_uri: Option<String>,
    xml: String,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
struct NativeDrawing {
    kind: Kind,
    office_sheet_id: u32,
    name: String,
    owner: String,
    order: usize,
    anchor_type: &'static str,
    #[serde(skip_serializing_if = "Option::is_none")]
    title: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    description: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    visible: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    selectable: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    keep_ratio: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    drawing_geometry: Option<Affine>,
    #[serde(skip_serializing_if = "Option::is_none")]
    from: Option<NativeMarker>,
    #[serde(skip_serializing_if = "Option::is_none")]
    to: Option<NativeMarker>,
    frame: NativeFrame,
    xml: String,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
struct NativeMarker {
    column: u32,
    row: u32,
    column_emu: i64,
    row_emu: i64,
}

#[derive(Debug, Default, Serialize)]
#[serde(rename_all = "camelCase")]
struct NativeFrame {
    #[serde(skip_serializing_if = "Option::is_none")]
    x: Option<i64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    y: Option<i64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    width: Option<i64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    height: Option<i64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    rotation: Option<i32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    flip_h: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    flip_v: Option<bool>,
}

fn attribute<'a>(node: &'a Element, key: &str) -> Option<&'a str> {
    node.attribute_ns("", key)
}

fn string(node: &Element, key: &str) -> Option<String> {
    attribute(node, key).map(str::to_owned)
}

fn number<T: std::str::FromStr>(node: &Element, key: &str) -> Option<T> {
    attribute(node, key)?.parse().ok()
}

fn boolean(node: &Element, key: &str) -> Option<bool> {
    match attribute(node, key) {
        Some("1" | "true") => Some(true),
        Some("0" | "false") => Some(false),
        _ => None,
    }
}

fn attributes(node: &Element) -> BTreeMap<String, String> {
    node.attrs
        .iter()
        .filter(|(name, _)| !name.contains(':') && name.as_str() != "xmlns")
        .map(|(name, value)| (name.clone(), value.clone()))
        .collect()
}

fn required_attribute(node: &Element, key: &str) -> Result<String, String> {
    string(node, key)
        .filter(|value| !value.is_empty())
        .ok_or_else(|| format!("XLSX_SLICER_INVALID: {} lacks {key}", node.name))
}

fn relationship_id(node: &Element) -> Option<&str> {
    node.attribute_ns(REL, "id")
        .or_else(|| node.attribute_ns(STRICT_REL, "id"))
}

fn child<'a>(node: &'a Element, namespace: &str, name: &str) -> Option<&'a Element> {
    node.children.iter().find(|node| node.is(namespace, name))
}

fn descendant<'a>(node: &'a Element, predicate: &impl Fn(&Element) -> bool) -> Option<&'a Element> {
    if predicate(node) {
        return Some(node);
    }
    node.children
        .iter()
        .find_map(|node| descendant(node, predicate))
}

struct Budget {
    remaining: usize,
}

impl Budget {
    fn include(&mut self, bytes: usize) -> Result<(), String> {
        self.remaining = self
            .remaining
            .checked_sub(bytes)
            .ok_or("XLSX_SLICER_LIMIT: related source exceeds 32 MiB")?;
        Ok(())
    }
}

fn extract(
    archive: &mut Archive<'_>,
    path: &str,
    select: impl FnMut(&[XmlName], &Element) -> Result<bool, String>,
) -> Result<Vec<Element>, String> {
    let file = archive
        .by_name(path)
        .map_err(|error| format!("{path}: {error}"))?;
    let selection = xml::extract(BufReader::new(file), XmlSelectionLimits::default(), select)
        .map_err(|error| format!("{path}: {error}"))?;
    Ok(selection.fragments)
}

fn main_extension(path: &[XmlName]) -> bool {
    path.len() >= 3 && path[1].is_main("extLst") && path[2].is_main("ext")
}

/// Retain the scoped extension element, including its URI and unrelated
/// descendants of the same slicer/timeline extension.
fn extensions(
    archive: &mut Archive<'_>,
    path: &str,
    workbook: bool,
) -> Result<Vec<Element>, String> {
    let scope = if workbook { "workbook" } else { "worksheet" };
    extract(archive, path, |nodes, node| {
        if nodes.is_empty() || !nodes[0].is_main(scope) {
            return Ok(false);
        }
        if workbook && nodes.len() == 2 && nodes[1].is_main("pivotCaches") {
            return Ok(true);
        }
        if nodes.len() != 3 || !main_extension(nodes) {
            return Ok(false);
        }
        let uri = attribute(node, "uri").unwrap_or("");
        Ok(matches!(
            uri.to_ascii_uppercase().as_str(),
            "{BBE1A952-AA13-448E-AADC-164F8A28A991}"
                | "{46BE6895-7355-4A93-B00E-2C351335B9C9}"
                | "{A8765BA9-456A-4DAB-B4F3-ACF838C121DE}"
                | "{3A4CF648-6AED-40F4-86FF-DC5316D8AED3}"
                | "{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}"
                | "{7E03D99C-DC04-49D9-9315-930204A7B6E9}"
        ))
    })
}

fn relation<'a>(
    relations: &'a BTreeMap<String, Relationship>,
    id: &str,
    kind: Kind,
    workbook: bool,
) -> Result<&'a Relationship, String> {
    relations
        .get(id)
        .filter(|link| link.type_uri == kind.relationship(workbook) && !link.external)
        .ok_or_else(|| {
            format!(
                "XLSX_SLICER_INVALID: missing internal {} reference {id}",
                kind.record_name()
            )
        })
}

fn related(
    archive: &mut Archive<'_>,
    budget: &mut Budget,
    owner: &str,
    link: &Relationship,
) -> Result<(RelatedPart, Element), String> {
    let path = xlsx_parts::resolve_target(owner, &link.target)
        .ok_or("XLSX_SLICER_INVALID: relationship target escapes the package")?;
    let source = xlsx_parts::required_xml_part_bounded(
        archive,
        &path,
        budget.remaining.min(xml::XML_FRAGMENT_BYTE_LIMIT) as u64,
    )?;
    budget.include(source.len())?;
    let root = xml::parse(&source).map_err(|error| format!("{path}: {error}"))?;
    Ok((
        RelatedPart {
            path,
            owner: owner.to_owned(),
            relationship_id: link.id.clone(),
            relationship_type: link.type_uri.clone(),
            xml: source,
        },
        root,
    ))
}

fn records(
    fragments: &[Element],
    workbook: bool,
) -> impl Iterator<Item = (&Element, Kind, &Element)> {
    fragments.iter().flat_map(move |fragment| {
        fragment.children.iter().filter_map(move |list| {
            Kind::from_reference(list, workbook).map(|kind| (fragment, kind, list))
        })
    })
}

fn collect_related(
    archive: &mut Archive<'_>,
    budget: &mut Budget,
    source: &mut NativeSlicerSource,
    owner: &str,
    relations: &BTreeMap<String, Relationship>,
    fragments: &[Element],
    sheet: Option<(u32, &str)>,
    pivot_cache_paths: &BTreeMap<u32, String>,
) -> Result<(), String> {
    let workbook = sheet.is_none();
    let mut loaded_targets = BTreeSet::new();
    let mut retained = BTreeSet::new();
    for (fragment, kind, list) in records(fragments, workbook) {
        for reference in &list.children {
            let reference_name = match (kind, workbook) {
                (Kind::Slicer, true) => "slicerCache",
                (Kind::Slicer, false) => "slicer",
                (Kind::Timeline, true) => "timelineCacheRef",
                (Kind::Timeline, false) => "timelineRef",
            };
            if !kind.accepts(reference, reference_name) {
                continue;
            }
            let id = relationship_id(reference).ok_or("XLSX_SLICER_INVALID: missing r:id")?;
            let link = relation(relations, id, kind, workbook)?;
            if !loaded_targets.insert(id) {
                continue;
            }
            if source.parts.len() >= MAX_CONTROL_PARTS {
                return Err("XLSX_SLICER_LIMIT: too many control parts".into());
            }
            let (part, node) = related(archive, budget, owner, link)?;
            if let Some((office_sheet_id, sheet_name)) = sheet {
                if !kind.accepts(&node, kind.collection_name()) {
                    return Err(format!(
                        "XLSX_SLICER_INVALID: unexpected control root in {}",
                        part.path
                    ));
                }
                for view in node
                    .children
                    .iter()
                    .filter(|view| kind.accepts(view, kind.record_name()))
                {
                    source.views.push(NativeView {
                        kind,
                        office_sheet_id,
                        sheet_name: sheet_name.to_owned(),
                        part_path: part.path.clone(),
                        name: required_attribute(view, "name")?,
                        cache_name: required_attribute(view, "cache")?,
                        uid: view
                            .attribute_ns(
                                "http://schemas.microsoft.com/office/spreadsheetml/2016/revision10",
                                "uid",
                            )
                            .map(str::to_owned),
                        attributes: attributes(view),
                    });
                }
            } else {
                source
                    .caches
                    .push(cache(archive, kind, &part.path, &node, pivot_cache_paths)?);
            }
            source.parts.push(part);
        }
        let xml = fragment.render();
        if retained.insert(xml.clone()) {
            budget.include(xml.len())?;
            source.extensions.push(SourceFragment {
                owner: owner.to_owned(),
                extension_uri: string(fragment, "uri"),
                xml,
            });
        }
    }
    Ok(())
}

fn cache(
    archive: &mut Archive<'_>,
    kind: Kind,
    path: &str,
    node: &Element,
    pivots: &BTreeMap<u32, String>,
) -> Result<NativeCache, String> {
    if !kind.accepts(node, kind.cache_name()) {
        return Err(format!(
            "XLSX_SLICER_INVALID: unexpected cache root in {path}"
        ));
    }
    let data = child(node, xml::X14_NAMESPACE, "data");
    let tabular = data.and_then(|data| child(data, xml::X14_NAMESPACE, "tabular"));
    let olap = data.and_then(|data| child(data, xml::X14_NAMESPACE, "olap"));
    let table_node = descendant(node, &|node| node.is(X15, "tableSlicerCache"));
    let table = table_node.and_then(|node| {
        Some(NativeTable {
            office_table_id: number(node, "tableId")?,
            column: number(node, "column")?,
        })
    });
    let state = child(node, X15, "state");
    let pivot_cache_id = tabular
        .or(olap)
        .or(state)
        .and_then(|node| number(node, "pivotCacheId"));
    let pivot_cache_path = pivot_cache_id.and_then(|id| pivots.get(&id).cloned());
    let source_name = required_attribute(node, "sourceName")?;
    let (field_index, shared_items) = match &pivot_cache_path {
        Some(path) => pivot_field(archive, path, &source_name)?,
        None => (None, Vec::new()),
    };
    let filter =
        child(node, X15, "pivotFilter").or_else(|| child(node, X15, "timelinePivotFilter"));
    let timeline_state = state.map(|state| NativeTimelineState {
        filter_type: string(state, "filterType"),
        selection: child(state, X15, "selection").and_then(date_bounds),
        bounds: child(state, X15, "bounds").and_then(date_bounds),
        use_whole_day: filter.and_then(|node| boolean(node, "useWholeDay")),
        field: filter.and_then(|node| number(node, "fld")),
    });
    let reports = node
        .children
        .iter()
        .find(|node| kind.accepts(node, "pivotTables"))
        .into_iter()
        .flat_map(|list| &list.children)
        .filter(|node| kind.accepts(node, "pivotTable"))
        .map(|report| {
            let office_sheet_id =
                number(report, "tabId").ok_or("XLSX_SLICER_INVALID: pivot table lacks tabId")?;
            Ok(NativeReport {
                office_sheet_id,
                name: required_attribute(report, "name")?,
            })
        })
        .collect::<Result<Vec<_>, String>>()?;
    let member_states = tabular
        .and_then(|node| child(node, xml::X14_NAMESPACE, "items"))
        .into_iter()
        .flat_map(|node| &node.children)
        .filter(|node| node.is(xml::X14_NAMESPACE, "i"))
        .filter_map(|node| {
            let index = number::<u32>(node, "x")?;
            Some(NativeMemberState {
                index,
                selected: boolean(node, "s").unwrap_or(false),
                no_data: boolean(node, "nd"),
                value: shared_items.get(index as usize).and_then(|node| {
                    let kind = match node.name.as_str() {
                        "m" => "blank",
                        "s" => "string",
                        "n" => "number",
                        "b" => "boolean",
                        "d" => "date",
                        "e" => "error",
                        _ => return None,
                    };
                    Some(NativeMemberValue {
                        kind: kind.into(),
                        value: string(node, "v"),
                    })
                }),
            })
        })
        .collect();
    Ok(NativeCache {
        kind,
        part_path: path.to_owned(),
        name: required_attribute(node, "name")?,
        source_name,
        pivot_cache_path,
        field_index,
        reports,
        table,
        member_states,
        timeline_state,
        settings: table_node
            .or(tabular)
            .or(olap)
            .map(attributes)
            .unwrap_or_default(),
    })
}

fn pivot_field(
    archive: &mut Archive<'_>,
    path: &str,
    name: &str,
) -> Result<(Option<usize>, Vec<Element>), String> {
    let mut field_index = None;
    let mut index = 0;
    let fragments = extract(archive, path, |nodes, node| {
        if nodes.len() != 3
            || !nodes[0].is_main("pivotCacheDefinition")
            || !nodes[1].is_main("cacheFields")
            || !node.is_main("cacheField")
        {
            return Ok(false);
        }
        let current = index;
        index += 1;
        if attribute(node, "name") != Some(name) {
            return Ok(false);
        }
        if field_index.replace(current).is_some() {
            return Err("XLSX_SLICER_INVALID: ambiguous pivot cache field name".into());
        }
        Ok(true)
    })?;
    let items = fragments
        .into_iter()
        .flat_map(|field| field.children)
        .find(|node| node.is_main("sharedItems"))
        .map(|node| node.children)
        .unwrap_or_default();
    Ok((field_index, items))
}

fn date_bounds(node: &Element) -> Option<NativeDateBounds> {
    Some(NativeDateBounds {
        start: string(node, "startDate")?,
        end: string(node, "endDate")?,
    })
}

fn axis_marker(node: &Element) -> Option<NativeMarker> {
    let text = |name| {
        node.children
            .iter()
            .find(|node| xdr(node, name))
            .map(|node| node.text.trim())
    };
    let column = text("col")?
        .parse::<u32>()
        .ok()
        .filter(|column| *column < 16_384)?;
    let row = text("row")?
        .parse::<u32>()
        .ok()
        .filter(|row| *row < 1_048_576)?;
    Some(NativeMarker {
        column,
        row,
        column_emu: text("colOff")?.parse().ok()?,
        row_emu: text("rowOff")?.parse().ok()?,
    })
}

fn xdr(node: &Element, name: &str) -> bool {
    node.is(XDR, name) || node.is(STRICT_XDR, name)
}

fn drawing(node: &Element, name: &str) -> bool {
    node.is(DRAWING, name) || node.is(STRICT_DRAWING, name)
}

fn control_frame(node: &Element) -> Option<(Kind, &Element)> {
    if !xdr(node, "graphicFrame") {
        return None;
    }
    node.children.iter().find(|child| drawing(child, "graphic"))?
        .children.iter().find(|child| drawing(child, "graphicData"))?
        .children.iter().find_map(|part| Some((Kind::from_drawing(part)?, part)))
}

fn control_metadata(frame: &Element) -> (Option<&Element>, Option<&Element>) {
    let Some(nv) = frame.children.iter().find(|node| xdr(node, "nvGraphicFramePr")) else {
        return (None, None);
    };
    let properties = nv.children.iter().find(|child| xdr(child, "cNvPr"));
    let locks = nv.children.iter().find(|child| xdr(child, "cNvGraphicFramePr"))
        .and_then(|node| node.children.iter().find(|child| drawing(child, "graphicFrameLocks")));
    (properties, locks)
}

fn is_anchor(node: &Element) -> bool {
    ["twoCellAnchor", "oneCellAnchor", "absoluteAnchor"].iter().any(|name| xdr(node, name))
}

// Resolve Requires in the lexical scope of each Choice. Prefixes can be
// rebound on a nested AlternateContent or on the choice itself.
#[derive(Default)]
struct DrawingBindings(Vec<(String, String)>);

impl DrawingBindings {
    fn enter(&mut self, node: &Element) -> usize {
        let mark = self.0.len();
        for (key, value) in &node.attrs {
            if let Some(prefix) = key.strip_prefix("xmlns:") {
                self.0.push((prefix.to_owned(), value.clone()));
            }
        }
        mark
    }

    fn supports(&self, branch: &Element) -> bool {
        let Some(requires) = branch.attribute_ns("", "Requires") else { return false };
        !requires.trim().is_empty() && requires.split_ascii_whitespace().all(|prefix| {
            let local = branch.attrs.get(&format!("xmlns:{prefix}"));
            let bound = local.or_else(|| self.0.iter().rev().find(|(key, _)| key == prefix).map(|(_, value)| value));
            matches!(bound.map(String::as_str), Some(DRAWING_SLICER | DRAWING_TIMELINE | DRAWING | STRICT_DRAWING
                | XDR | STRICT_XDR | xml::X14_NAMESPACE | X15))
        })
    }
}

fn control_branch<'a>(node: &'a Element, bindings: &DrawingBindings) -> Option<&'a Element> {
    node.children.iter().find(|child| child.is(MC, "Choice") && bindings.supports(child))
        .or_else(|| node.children.iter().find(|child| child.is(MC, "Fallback")))
}

// A fallback is a replacement for the entire selected branch. Never use a
// sibling's geometry, a group coordinate system or a nested extension transform.
fn single_drawing(mut node: &Element) -> Option<&Element> {
    loop {
        let mut drawings = node.children.iter().filter(|part| {
            is_anchor(part) || part.is(MC, "AlternateContent")
                || ["sp", "cxnSp", "pic", "graphicFrame", "grpSp", "contentPart"].iter().any(|name| xdr(part, name))
        });
        let child = drawings.next()?;
        if drawings.next().is_some() { return None; }
        if !is_anchor(child) { return Some(child); }
        node = child;
    }
}

fn fallback_transform(branch: &Element) -> Option<&Element> {
    let drawing_node = single_drawing(branch)?;
    let transform = if xdr(drawing_node, "graphicFrame") {
        drawing_node.children.iter().find(|child| xdr(child, "xfrm") || drawing(child, "xfrm"))?
    } else if xdr(drawing_node, "pic") || xdr(drawing_node, "sp") {
        drawing_node.children.iter().find(|child| xdr(child, "spPr"))?
            .children.iter().find(|child| drawing(child, "xfrm"))?
    } else {
        return None;
    };
    has_frame_extent(transform).then_some(transform)
}

fn has_frame_extent(node: &Element) -> bool {
    node.children.iter().any(|child| drawing(child, "ext")
        && number::<i64>(child, "cx").is_some_and(|value| value > 0)
        && number::<i64>(child, "cy").is_some_and(|value| value > 0))
}

struct ControlFrame<'a> {
    anchor: &'a Element,
    frame: &'a Element,
    kind: Kind,
    control: &'a Element,
    fallback: Option<&'a Element>,
    group_hidden: bool,
    group_no_select: bool,
}

fn collect_controls<'a>(
    node: &'a Element,
    anchor: Option<&'a Element>,
    fallback: Option<&'a Element>,
    frames: &mut Vec<ControlFrame<'a>>,
) -> Result<(), String> {
    collect_scoped(node, anchor, fallback, frames, &mut DrawingBindings::default())
}

fn collect_scoped<'a>(
    node: &'a Element,
    anchor: Option<&'a Element>,
    fallback: Option<&'a Element>,
    frames: &mut Vec<ControlFrame<'a>>,
    bindings: &mut DrawingBindings,
) -> Result<(), String> {
    let mark = bindings.enter(node);
    if let Some((kind, control)) = control_frame(node) {
        let anchor = anchor.ok_or("XLSX_SLICER_INVALID: native control lacks a drawing anchor")?;
        if frames.len() >= MAX_CONTROL_PARTS {
            return Err("XLSX_SLICER_LIMIT: too many controls in one drawing anchor".into());
        }
        frames.push(ControlFrame { anchor, frame: node, kind, control, fallback,
            group_hidden: false, group_no_select: false });
    } else if node.is(MC, "AlternateContent") {
        if let Some(branch) = control_branch(node, bindings) {
            let sibling = single_drawing(branch).filter(|part| control_frame(part).is_some())
                .and_then(|_| node.children.iter().find(|child| child.is(MC, "Fallback") && !std::ptr::eq(*child, branch)));
            let start = frames.len();
            collect_scoped(branch, anchor, sibling, frames, bindings)?;
            // A single alternate picture cannot supply the position of every child of a group.
            if frames.len() > start + 1 {
                for frame in &mut frames[start..] {
                    if frame.fallback.zip(sibling).is_some_and(|(a, b)| std::ptr::eq(a, b)) {
                        frame.fallback = None;
                    }
                }
            }
        }
    } else if is_anchor(node) || xdr(node, "wsDr") || xdr(node, "grpSp")
        || node.is(MC, "Choice") || node.is(MC, "Fallback")
    {
        let anchor = if is_anchor(node) { Some(node) } else { anchor };
        let start = frames.len();
        for child in &node.children {
            collect_scoped(child, anchor, fallback, frames, bindings)?;
        }
        // Flattened controls lose their parent. Preserve constraints from every
        // enclosing group, without leaking them to the next drawing sibling.
        if xdr(node, "grpSp") && frames.len() > start
            && let Some(nv) = node.children.iter().find(|child| xdr(child, "nvGrpSpPr"))
        {
            let hidden = nv.children.iter().find(|child| xdr(child, "cNvPr"))
                .and_then(|props| boolean(props, "hidden")) == Some(true);
            let no_select = nv.children.iter().find(|child| xdr(child, "cNvGrpSpPr"))
                .and_then(|props| props.children.iter().find(|child| drawing(child, "grpSpLocks")))
                .and_then(|locks| boolean(locks, "noSelect")) == Some(true);
            for frame in &mut frames[start..] {
                frame.group_hidden |= hidden;
                frame.group_no_select |= no_select;
            }
        }
    }
    bindings.0.truncate(mark);
    Ok(())
}

impl NativeSlicerSource {
    // Remove owned frames and their own compatibility branches only. Keep an
    // anchor with other pictures, charts or shapes for the regular group reader.
    pub(crate) fn remove_controls(&self, path: &str, drawing: &mut Element) {
        let names: BTreeSet<_> = self.drawings.iter().filter(|item| item.owner == path)
            .map(|item| (item.kind.record_name(), item.name.as_str())).collect();
        if !names.is_empty() {
            prune_controls(drawing, &names);
        }
    }
}

#[derive(PartialEq, Eq)]
enum Pruned {
    Unchanged,
    Retained,
    Removed,
}

fn prune_controls(node: &mut Element, names: &BTreeSet<(&str, &str)>) {
    prune_scoped(node, names, &mut DrawingBindings::default());
}

fn prune_scoped(node: &mut Element, names: &BTreeSet<(&str, &str)>, bindings: &mut DrawingBindings) -> Pruned {
    if let Some((kind, control)) = control_frame(node) {
        return if attribute(control, "name").is_some_and(|name| names.contains(&(kind.record_name(), name))) {
            Pruned::Removed
        } else {
            Pruned::Unchanged
        };
    }
    if !(is_anchor(node) || xdr(node, "wsDr") || xdr(node, "grpSp") || node.is(MC, "Choice") || node.is(MC, "Fallback")) {
        return Pruned::Unchanged;
    }
    let mark = bindings.enter(node);
    let mut removed = false;
    let mut children: Vec<_> = std::mem::take(&mut node.children).into_iter().map(Some).collect();
    for part in std::mem::take(&mut node.content) {
        let xml::Content::Child(index) = part else {
            node.content.push(part);
            continue;
        };
        let Some(mut child) = children[index].take() else { continue };
        if child.is(MC, "AlternateContent") {
            let outer = bindings.enter(&child);
            // Only unwrap a branch if a selected descendant actually changed.
            // An inactive nested Choice can reuse the name of a live slicer.
            let selected = control_branch(&child, bindings).and_then(|branch| {
                child.children.iter().position(|element| std::ptr::eq(element, branch))
            });
            if let Some(index) = selected {
                let change = prune_scoped(&mut child.children[index], names, bindings);
                bindings.0.truncate(outer);
                if change != Pruned::Unchanged {
                    removed = true;
                    if change == Pruned::Retained {
                        let branch = child.detached_child(&child.children[index]);
                        for sibling in &branch.children {
                            node.push(branch.detached_child(sibling));
                        }
                    }
                    continue;
                }
            } else {
                bindings.0.truncate(outer);
            }
        } else {
            let change = prune_scoped(&mut child, names, bindings);
            removed |= change != Pruned::Unchanged;
            if change == Pruned::Removed { continue; }
        }
        node.push(child);
    }
    bindings.0.truncate(mark);
    if !removed {
        Pruned::Unchanged
    } else if node.children.iter().any(|child| is_anchor(child) || child.is(MC, "AlternateContent")
        || ["sp", "cxnSp", "pic", "graphicFrame", "grpSp", "contentPart"].iter().any(|name| xdr(child, name))) {
        Pruned::Retained
    } else {
        Pruned::Removed
    }
}

// The group and frame already own their world offset. Applying the outer
// two-cell anchor as a translation here would move the control twice.
fn grouped_control(node: &Element, target: &Element, replacement: Option<&Element>, grouped: bool) -> Result<Option<Affine>, String> {
    if std::ptr::eq(node, target) {
        if !grouped { return Ok(None); }
        // Decode only the selected local transform. Do not mutate the original MC source.
        if let Some(transform) = replacement {
            let mut local = Element::new(&transform.namespace, "graphicFrame");
            local.push(transform.clone());
            return native_groups::ink_frame(&local).map(Some);
        }
        return native_groups::ink_frame(node).map(Some);
    }
    for child in &node.children {
        if let Some(mut geometry) = grouped_control(child, target, replacement, grouped || xdr(node, "grpSp"))? {
            if xdr(node, "grpSp") {
                let (matrix, _) = native_groups::transform(node)?;
                geometry.matrix = native_groups::multiply(&matrix, &geometry.matrix);
                geometry.validate()?;
            }
            return Ok(Some(geometry));
        }
    }
    Ok(None)
}

fn drawing_anchors(
    archive: &mut Archive<'_>,
    budget: &mut Budget,
    path: &str,
    office_sheet_id: u32,
    result: &mut Vec<NativeDrawing>,
) -> Result<(), String> {
    let fragments = extract(archive, path, |nodes, node| {
        Ok(nodes.len() == 2
            && (["twoCellAnchor", "oneCellAnchor", "absoluteAnchor"]
                .iter()
                .any(|name| xdr(node, name))
                || node.is(MC, "AlternateContent")))
    })?;
    for (order, outer) in fragments.into_iter().enumerate() {
        let mut frames = Vec::new();
        collect_controls(&outer, None, None, &mut frames)?;
        if frames.is_empty() {
            continue;
        }
        let xml = outer.render();
        budget.include(xml.len().saturating_mul(frames.len()))?;
        for ControlFrame { anchor, frame, kind, control, fallback, group_hidden, group_no_select } in frames {
            let marker = |name| {
                anchor
                    .children
                    .iter()
                    .find(|node| xdr(node, name))
                    .and_then(axis_marker)
            };
            let authored = frame
                .children
                .iter()
                .find(|node| xdr(node, "xfrm") || drawing(node, "xfrm"));
            let transform = authored.filter(|node| has_frame_extent(node))
                .or_else(|| fallback.and_then(fallback_transform))
                .or(authored);
            let off = anchor
                .children
                .iter()
                .find(|node| xdr(node, "pos"))
                .or_else(|| {
                    transform.and_then(|node| node.children.iter().find(|node| drawing(node, "off")))
                });
            let ext = anchor
                .children
                .iter()
                .find(|node| xdr(node, "ext"))
                .or_else(|| {
                    transform.and_then(|node| node.children.iter().find(|node| drawing(node, "ext")))
                });
            let anchor_type = match (anchor.name.as_str(), attribute(anchor, "editAs")) {
                ("absoluteAnchor", _) | (_, Some("absolute")) => "none",
                ("oneCellAnchor", _) | (_, Some("oneCell")) => "position",
                _ => "both",
            };
            let (properties, locks) = control_metadata(frame);
            // A fallback with its own anchor belongs to sheet coordinates.
            let local = fallback.filter(|branch| !branch.children.iter().any(is_anchor))
                .filter(|_| !authored.is_some_and(has_frame_extent)).and_then(fallback_transform);
            let drawing_geometry = grouped_control(anchor, frame, local, false)?;
            result.push(NativeDrawing {
                drawing_geometry,
                keep_ratio: locks.and_then(|node| boolean(node, "noChangeAspect")),
                kind,
                office_sheet_id,
                name: required_attribute(control, "name")?,
                owner: path.to_owned(),
                order,
                anchor_type,
                title: properties.and_then(|node| string(node, "title")),
                description: properties.and_then(|node| string(node, "descr")),
                visible: if group_hidden { Some(false) } else {
                    properties.and_then(|node| boolean(node, "hidden")).map(|hidden| !hidden)
                },
                selectable: if group_no_select { Some(false) } else {
                    locks.and_then(|locks| boolean(locks, "noSelect")).map(|locked| !locked)
                },
                from: marker("from"),
                to: marker("to"),
                frame: NativeFrame {
                    x: off.and_then(|node| number(node, "x")),
                    y: off.and_then(|node| number(node, "y")),
                    width: ext.and_then(|node| number(node, "cx")),
                    height: ext.and_then(|node| number(node, "cy")),
                    rotation: transform.and_then(|node| number(node, "rot")),
                    flip_h: transform.and_then(|node| boolean(node, "flipH")),
                    flip_v: transform.and_then(|node| boolean(node, "flipV")),
                },
                xml: xml.clone(),
            });
        }
    }
    Ok(())
}

fn styles(
    archive: &mut Archive<'_>,
    budget: &mut Budget,
    owner: &str,
    source: &mut NativeSlicerSource,
) -> Result<(), String> {
    let fragments = extract(archive, owner, |nodes, node| {
        if nodes.len() == 2 && nodes[0].is_main("styleSheet") && node.is_main("dxfs") {
            return Ok(true);
        }
        Ok(nodes.len() == 4
            && main_extension(nodes)
            && (node.is(xml::X14_NAMESPACE, "slicerStyles")
                || node.is(X15, "timelineStyles")
                || node.is(xml::X14_NAMESPACE, "dxfs")))
    })?;
    for node in fragments {
        if node.is(xml::X14_NAMESPACE, "slicerStyles") {
            source.default_slicer_style = string(&node, "defaultSlicerStyle");
        } else if node.is(X15, "timelineStyles") {
            source.default_timeline_style = string(&node, "defaultTimelineStyle");
        }
        let xml = node.render();
        budget.include(xml.len())?;
        source.styles.push(SourceFragment {
            owner: owner.to_owned(),
            extension_uri: None,
            xml,
        });
    }
    Ok(())
}

pub(crate) fn read(bytes: &[u8]) -> Result<Option<NativeSlicerSource>, String> {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).map_err(|error| error.to_string())?;
    // Most workbooks have no related control parts. Gate on native content
    // types before traversing sheet metadata, including relocated XML paths.
    let types = xlsx_parts::required_xml_part(&mut archive, "[Content_Types].xml")?;
    if ![
        "application/vnd.ms-excel.slicer",
        "application/vnd.ms-excel.timeline",
    ]
    .iter()
    .any(|mime| types.contains(mime))
    {
        return Ok(None);
    }
    let parts = xlsx_parts::workbook_parts(&mut archive)?;
    let mut source = NativeSlicerSource::default();
    source.sheets = parts
        .sheets
        .iter()
        .chain(&parts.chart_sheets)
        .map(|sheet| (sheet.office_sheet_id.to_string(), sheet.name.clone()))
        .collect();
    let mut budget = Budget {
        remaining: MAX_SOURCE_BYTES,
    };
    let book = extensions(&mut archive, &parts.workbook_path, true)?;
    let mut pivot_cache_paths: BTreeMap<u32, String> = book
        .iter()
        .filter(|node| node.is_main("pivotCaches"))
        .flat_map(|node| &node.children)
        .filter(|node| node.is_main("pivotCache"))
        .filter_map(|node| {
            let relationship = parts.relationships.get(relationship_id(node)?)?;
            let cache_id = number(node, "cacheId")?;
            if relationship.external || relationship.kind != "pivotCacheDefinition" {
                return None;
            }
            Some((
                cache_id,
                xlsx_parts::resolve_target(&parts.workbook_path, &relationship.target)?,
            ))
        })
        .collect();
    // x14 controls address the extension ID, which is independent of the
    // base workbook pivotCaches cacheId in actual Excel files.
    let pivot_paths: BTreeSet<String> = pivot_cache_paths.values().cloned().collect();
    for path in pivot_paths {
        let extension = extract(&mut archive, &path, |nodes, node| {
            Ok(nodes.len() == 4
                && nodes[0].is_main("pivotCacheDefinition")
                && main_extension(nodes)
                && node.is(xml::X14_NAMESPACE, "pivotCacheDefinition"))
        })?;
        for node in extension {
            if let Some(id) = number(&node, "pivotCacheId") {
                pivot_cache_paths.insert(id, path.clone());
            }
        }
    }
    collect_related(
        &mut archive,
        &mut budget,
        &mut source,
        &parts.workbook_path,
        &parts.relationships,
        &book,
        None,
        &pivot_cache_paths,
    )?;
    for sheet in parts.sheets {
        let links: BTreeMap<String, Relationship> =
            crate::sheet_shapes::relations(&mut archive, &sheet.path)?
                .into_iter()
                .map(|link| (link.id.clone(), link))
                .collect();
        if !links.values().any(|link| {
            [Kind::Slicer, Kind::Timeline]
                .iter()
                .any(|kind| link.type_uri == kind.relationship(false))
        }) {
            continue;
        }
        let fragments = extensions(&mut archive, &sheet.path, false)?;
        let before = source.views.len();
        collect_related(
            &mut archive,
            &mut budget,
            &mut source,
            &sheet.path,
            &links,
            &fragments,
            Some((sheet.office_sheet_id, &sheet.name)),
            &pivot_cache_paths,
        )?;
        if source.views.len() > before
            && let Some(drawing_path) =
                crate::sheet_chart_source::drawing_path(&mut archive, &sheet.path)?
        {
            drawing_anchors(
                &mut archive,
                &mut budget,
                &drawing_path,
                sheet.office_sheet_id,
                &mut source.drawings,
            )?;
        }
    }
    if source.parts.is_empty() {
        return Ok(None);
    }
    if let Some(path) = parts
        .relationships
        .values()
        .find(|link| link.kind == "styles" && !link.external)
        .and_then(|link| xlsx_parts::resolve_target(&parts.workbook_path, &link.target))
    {
        styles(&mut archive, &mut budget, &path, &mut source)?;
    }
    Ok(Some(source))
}

#[cfg(test)]
#[path = "native_slicer_source_tests.rs"]
mod tests;
