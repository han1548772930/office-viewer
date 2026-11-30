use serde::Deserialize;
use serde::Serialize;
use serde_json::Value;

use crate::chart_xml;

pub const EXTENSION: &str = "urn:office-viewer:pivot-report:1";
const SHEET_NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

#[derive(Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
struct AuthorSource {
    version: u8,
    native_signature: String,
    source_sheet: String,
    source_range: [u32; 4],
    configuration: Value,
}

pub fn write(native: &str, source_sheet: &str, source_range: [u32; 4], configuration: Value) -> Result<String, String> {
    let root = chart_xml::parse_with_reserved_nodes(native, 3)?;
    ensure_report(&root)?;
    serde_json::to_string(&AuthorSource {
        version: 1,
        native_signature: chart_xml::signature(&root),
        source_sheet: source_sheet.to_owned(),
        source_range,
        configuration,
    }).map_err(|error| error.to_string())
}

/// An exact retained configuration is valid only for the matching native report and cache source.
pub fn read(native: &str, source_sheet: &str, source_range: [u32; 4]) -> Result<Option<Value>, String> {
    let mut report = chart_xml::parse(native)?;
    ensure_report(&report)?;
    let mut source = None;
    let mut found = 0;
    for node in &mut report.children {
        if !native_node(node, "extLst") {
            continue;
        }
        node.children.retain_mut(|extension| {
            if !native_node(extension, "ext") || extension.attrs.get("uri").map(String::as_str) != Some(EXTENSION) {
                return true;
            }
            found += 1;
            if let Some(child) = extension.children.first_mut().filter(|child| {
                child.name == "pivotReport" && child.namespace.as_deref() == Some(EXTENSION)
            }) {
                source = Some(std::mem::take(&mut child.text));
            }
            false
        });
    }
    if found > 1 {
        return Err("duplicate pivot report author configuration".to_owned());
    }
    let Some(source) = source else { return Ok(None); };
    report.children.retain(|node| !native_node(node, "extLst") || !node.children.is_empty());
    let source: AuthorSource = serde_json::from_str(&source).map_err(|error| error.to_string())?;
    if source.version != 1 || source.source_sheet != source_sheet || source.source_range != source_range
        || source.native_signature != chart_xml::signature(&report) {
        return Err("pivot report author configuration diverged from its native report".to_owned());
    }
    Ok(Some(source.configuration))
}

fn native_node(node: &chart_xml::Node, name: &str) -> bool {
    node.name == name && node.namespace.as_deref() == Some(SHEET_NS)
}

fn ensure_report(root: &chart_xml::Node) -> Result<(), String> {
    if !native_node(root, "pivotTableDefinition") {
        return Err("pivot report author source requires a native PivotTable".to_owned());
    }
    Ok(())
}
