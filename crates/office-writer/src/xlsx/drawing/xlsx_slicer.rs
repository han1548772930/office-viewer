//! Native slicer/timeline OPC bindings for the canonical workbook.
//! Schema reference: ONLYOFFICE core 17bd0351, OOXML/XlsxFormat/{Slicer,Timelines};
//! independent Rust adaptation, sharing this writer's caches, tables and drawings.
use super::{WorkbookInput, pivot, revisions};
use crate::{ExportError, opc::Package};
use office_io_common::conditional_format_xml::{self as xml, Element};
use serde_json::Value;
use std::collections::{BTreeMap, BTreeSet};

#[path = "xlsx_slicer_cache.rs"]
mod cache;
#[path = "xlsx_slicer_drawing.rs"]
mod drawing;

const MAIN: &str = xml::MAIN_NAMESPACE;
const X14: &str = xml::X14_NAMESPACE;
const X15: &str = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const XR10: &str = "http://schemas.microsoft.com/office/spreadsheetml/2016/revision10";
const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const CACHE_EXT: &str = "{725AE2AE-9491-48be-B2B4-4EB974FC3084}";

// Only IDs originating in a native revision GUID have an xr10 identity.
// The synthetic [sheet,kind,name] fallback and application IDs stay local.
fn native_view_uid(view: &Value) -> Option<&str> {
    let uid = view["id"].as_str()?.strip_prefix("office-slicer:")?;
    native_uid(uid)
}

fn native_uid(uid: &str) -> Option<&str> {
    let body = uid.strip_prefix('{')?.strip_suffix('}')?;
    (body.len() == 36 && body.bytes().enumerate().all(|(i, byte)| {
        if matches!(i, 8 | 13 | 18 | 23) { byte == b'-' } else { byte.is_ascii_hexdigit() }
    })).then_some(uid)
}

// Application cache IDs are relationship paths. A rename or reordering must
// not transfer the revision identity from a different cache with the same name.
fn native_cache_uids(workbook: &WorkbookInput) -> BTreeMap<(&str, &str), Option<&str>> {
    let mut identities = BTreeMap::new();
    let caches = workbook.metadata.as_ref().and_then(|metadata| metadata["nativeSlicers"]["caches"].as_array());
    for entry in caches.into_iter().flatten() {
        let (Some(kind), Some(path)) = (entry["kind"].as_str(), entry["partPath"].as_str()) else { continue; };
        let uid = entry["uid"].as_str().and_then(native_uid);
        identities.entry((kind, path)).and_modify(|previous| *previous = None).or_insert(uid);
    }
    identities
}

fn invalid(message: impl Into<String>) -> ExportError {
    ExportError::invalid(format!("XLSX_SLICER_INVALID: {}", message.into()))
}
fn text<'a>(value: &'a Value, key: &str) -> Result<&'a str, ExportError> {
    value
        .get(key)
        .and_then(Value::as_str)
        .filter(|s| !s.is_empty())
        .ok_or_else(|| invalid(format!("missing {key}")))
}
fn node(namespace: &str, name: &str, attributes: &[(&str, &str)]) -> Element {
    let mut result = Element::new(namespace, name);
    for (key, value) in attributes {
        result.set_attr(key, *value);
    }
    result
}
fn part(package: &Package, path: &str) -> Result<Element, ExportError> {
    let bytes = package
        .xml_bytes(path)?
        .ok_or_else(|| invalid(format!("missing {path}")))?;
    xml::parse(std::str::from_utf8(bytes).map_err(|e| invalid(e.to_string()))?).map_err(invalid)
}
fn update(
    package: &mut Package,
    path: &str,
    edit: impl FnOnce(&mut Element) -> Result<(), ExportError>,
) -> Result<(), ExportError> {
    package.rewrite_xml(path, |source| {
        let mut root = xml::parse(source).map_err(invalid)?;
        edit(&mut root)?;
        Ok(root.render())
    })
}
fn extension(root: &mut Element, uri: &str, child: Element) {
    if !root
        .children
        .iter()
        .any(|child| child.name == "extLst" && child.namespace == root.namespace)
    {
        root.push(Element::new(&root.namespace, "extLst"));
    }
    let list = root
        .children
        .iter_mut()
        .find(|child| child.name == "extLst" && child.namespace == root.namespace)
        .expect("extension list was created");
    let mut ext = node(MAIN, "ext", &[("uri", uri)]);
    ext.push(child);
    list.replace_children(
        |item| item.attrs.get("uri").is_some_and(|value| value == uri),
        vec![ext],
    );
}
fn reference(namespace: &str, container: &str, name: &str, ids: &[String]) -> Element {
    let mut root = Element::new(namespace, container);
    for id in ids {
        let mut child = Element::new(namespace, name);
        child.set_attr("xmlns:r", REL);
        child.set_attr_ns(REL, "r:id", id);
        root.push(child);
    }
    root
}

/// Stage the actual control frames before composing groups. Native IDs are
/// allocated from the same drawing as pictures, charts and authored shapes.
pub(super) type ControlFrames = BTreeMap<u32, (String, String)>;

pub(super) fn append_controls(
    workbook: &WorkbookInput,
    sheet: usize,
    drawing: String,
    first_id: u32,
) -> Result<(String, ControlFrames, u32), ExportError> {
    let mut root = xml::parse(&drawing).map_err(invalid)?;
    let mut next = first_id;
    for node in root.descendants("cNvPr") {
        if let Some(id) = node.attribute_ns("", "id").and_then(|s| s.parse::<u32>().ok()) {
            next = next.max(id.checked_add(1).ok_or_else(|| invalid("drawing ID overflow"))?);
        }
    }
    let mut frames = ControlFrames::new();
    for view in workbook.slicers.iter().filter(|view| view["hostSheetId"] == workbook.sheets[sheet].id) {
        let id = text(view, "id")?;
        let kind = text(view, "type")?;
        if !matches!(kind, "slicer" | "timeline") { return Err(invalid("invalid control type")); }
        let name = view["name"].as_str().unwrap_or(id);
        let anchor = drawing::anchor(workbook, view, sheet, next, name)?;
        frames.insert(next, (format!("{kind}:{id}"), name.to_owned()));
        // An affine shear is represented by one extra native group.
        let count = if anchor.descendants("grpSp").is_empty() { 1 } else { 2 };
        next = next.checked_add(count).ok_or_else(|| invalid("drawing ID overflow"))?;
        root.push(anchor);
    }
    Ok((root.render(), frames, next))
}

pub(super) fn write(
    workbook: &WorkbookInput,
    sheet_ids: &[u32],
    package: &mut Package,
) -> Result<(), ExportError> {
    if workbook.slicers.is_empty() {
        return Ok(());
    }
    let cache_indices = pivot::cache_indices(workbook.pivot_tables.as_deref().unwrap_or(&[]))?;
    let mut cache_names = BTreeMap::new();
    let mut native_names = BTreeSet::new();
    let native_ids = native_cache_uids(workbook);
    let mut cache_uids = BTreeSet::new();
    let mut refs = [Vec::new(), Vec::new(), Vec::new()];
    for (index, value) in workbook.slicer_caches.iter().enumerate() {
        let id = text(value, "id")?;
        if !workbook
            .slicers
            .iter()
            .any(|view| view.get("cacheId").and_then(Value::as_str) == Some(id))
        {
            continue;
        }
        let kind = text(value, "type")?;
        let timeline = kind == "timeline";
        if !timeline && kind != "slicer" {
            return Err(invalid("invalid control type"));
        }
        let name = value
            .get("name")
            .and_then(Value::as_str)
            .filter(|name| !name.is_empty())
            .map(str::to_owned)
            .unwrap_or_else(|| format!("OfficeSlicerCache{}", index + 1));
        if !native_names.insert(name.to_lowercase())
            || cache_names.insert(id, name.clone()).is_some()
        {
            return Err(invalid("duplicate slicer cache identity"));
        }
        let table = value["source"]["kind"] == "table";
        let namespace = if timeline { X15 } else { X14 };
        let tag = if timeline {
            "timelineCacheDefinition"
        } else {
            "slicerCacheDefinition"
        };
        let mut root = node(namespace, tag, &[("name", &name)]);
        if let Some(path) = id.strip_prefix("office-slicer-cache:")
            && let Some(Some(uid)) = native_ids.get(&(kind, path))
        {
            if !cache_uids.insert(uid.to_ascii_lowercase()) {
                return Err(invalid("duplicate native cache revision UID"));
            }
            root.set_attr_ns(XR10, "xr10:uid", *uid);
            root.set_attr_ns(MC, "mc:Ignorable", "xr10");
        }
        cache::write(
            workbook,
            value,
            &cache_indices,
            sheet_ids,
            package,
            &mut root,
        )?;
        let folder = if timeline {
            "timelineCaches/timelineCache"
        } else {
            "slicerCaches/slicerCache"
        };
        let target = format!("{folder}{}.xml", index + 1);
        package.add_xml(
            &format!("xl/{target}"),
            if timeline {
                "application/vnd.ms-excel.timelineCache+xml"
            } else {
                "application/vnd.ms-excel.slicerCache+xml"
            },
            root.render(),
        )?;
        let relation_id = format!("rIdSlicerCache{}", index + 1);
        let relation = if timeline {
            "http://schemas.microsoft.com/office/2011/relationships/timelineCache"
        } else {
            "http://schemas.microsoft.com/office/2007/relationships/slicerCache"
        };
        package.add_relationship(
            Some("xl/workbook.xml"),
            &relation_id,
            relation,
            &target,
            false,
        )?;
        refs[if timeline {
            2
        } else if table {
            1
        } else {
            0
        }]
        .push(relation_id);
    }
    update(package, "xl/workbook.xml", |root| {
        for (index, (uri, ns, list, item)) in [
            (
                "{BBE1A952-AA13-448e-AADC-164F8A28A991}",
                X14,
                "slicerCaches",
                "slicerCache",
            ),
            (
                "{46BE6895-7355-4a93-B00E-2C351335B9C9}",
                X15,
                "slicerCaches",
                "slicerCache",
            ),
            (
                "{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}",
                X15,
                "timelineCacheRefs",
                "timelineCacheRef",
            ),
        ]
        .into_iter()
        .enumerate()
        {
            if refs[index].is_empty() {
                continue;
            }
            let mut references = reference(ns, list, item, &refs[index]);
            if index == 1 {
                for child in &mut references.children {
                    child.namespace = X14.into();
                }
            }
            extension(root, uri, references);
        }
        Ok(())
    })?;
    let mut names = BTreeSet::new();
    let mut uids = BTreeSet::new();
    for (sheet_index, sheet) in workbook.sheets.iter().enumerate() {
        let controls: Vec<_> = workbook
            .slicers
            .iter()
            .filter(|view| view["hostSheetId"] == sheet.id)
            .collect();
        if controls.is_empty() {
            continue;
        }
        let path = format!("xl/worksheets/sheet{}.xml", sheet_index + 1);
        for timeline in [false, true] {
            let ns = if timeline { X15 } else { X14 };
            let kind = if timeline { "timeline" } else { "slicer" };
            let list = format!("{kind}s");
            let mut views = Element::new(ns, &list);
            for view in controls.iter().filter(|v| v["type"] == kind)
            {
                let cache_id = text(view, "cacheId")?;
                let cache_name = cache_names
                    .get(cache_id)
                    .ok_or_else(|| invalid("view cache is missing"))?;
                let name = view
                    .get("name")
                    .and_then(Value::as_str)
                    .unwrap_or_else(|| view["id"].as_str().unwrap_or(""));
                if name.is_empty() || !names.insert(name.to_lowercase()) {
                    return Err(invalid("duplicate control name"));
                }
                let mut entry = node(ns, kind, &[("name", name), ("cache", cache_name)]);
                if let Some(uid) = native_view_uid(view) {
                    if !uids.insert(uid.to_ascii_lowercase()) {
                        return Err(invalid("duplicate native control revision UID"));
                    }
                    entry.set_attr_ns(XR10, "xr10:uid", uid);
                    entry.set_attr_ns(MC, "mc:Ignorable", "xr10");
                }
                drawing::view_attributes(view, timeline, workbook.date1904, &mut entry)?;
                views.push(entry);
            }
            if views.children.is_empty() {
                continue;
            }
            let target = format!("{list}/{kind}{}.xml", sheet_index + 1);
            package.add_xml(
                &format!("xl/{target}"),
                &format!("application/vnd.ms-excel.{kind}+xml"),
                views.render(),
            )?;
            let relation_id = format!("rIdNative{kind}s");
            let relation = format!(
                "http://schemas.microsoft.com/office/{}/relationships/{kind}",
                if timeline { "2011" } else { "2007" }
            );
            package.add_relationship(
                Some(&path),
                &relation_id,
                &relation,
                &format!("../{target}"),
                false,
            )?;
            update(package, &path, |root| {
                let (uri, container, item) = if timeline {
                    (
                        "{7E03D99C-DC04-49d9-9315-930204A7B6E9}",
                        "timelineRefs",
                        "timelineRef",
                    )
                } else {
                    (
                        "{A8765BA9-456A-4dab-B4F3-ACF838C121DE}",
                        "slicerList",
                        "slicer",
                    )
                };
                extension(root, uri, reference(ns, container, item, &[relation_id]));
                Ok(())
            })?;
        }
    }
    if workbook.slicers.iter().any(|view| {
        !workbook
            .sheets
            .iter()
            .any(|sheet| view["hostSheetId"] == sheet.id)
    }) {
        return Err(invalid("control host worksheet is missing"));
    }
    Ok(())
}

#[cfg(test)]
#[path = "xlsx_slicer_tests.rs"]
mod tests;
