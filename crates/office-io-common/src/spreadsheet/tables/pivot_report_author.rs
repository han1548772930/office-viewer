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

pub fn write(
    native: &str,
    source_sheet: &str,
    source_range: [u32; 4],
    configuration: Value,
) -> Result<String, String> {
    let mut root = chart_xml::parse_with_reserved_nodes(native, 3)?;
    ensure_report(&root)?;
    omit_derived_layout(&mut root);
    serde_json::to_string(&AuthorSource {
        version: 1,
        native_signature: chart_xml::signature(&root),
        source_sheet: source_sheet.to_owned(),
        source_range,
        configuration,
    })
    .map_err(|error| error.to_string())
}

/// An exact retained configuration is valid only for the matching native report and cache source.
pub fn read(
    native: &str,
    source_sheet: &str,
    source_range: [u32; 4],
) -> Result<Option<Value>, String> {
    let mut report = chart_xml::parse(native)?;
    ensure_report(&report)?;
    let mut source = None;
    let mut found = 0;
    for node in &mut report.children {
        if !native_node(node, "extLst") {
            continue;
        }
        node.children.retain_mut(|extension| {
            if !native_node(extension, "ext")
                || extension.attrs.get("uri").map(String::as_str) != Some(EXTENSION)
            {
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
    let Some(source) = source else {
        return Ok(None);
    };
    report
        .children
        .retain(|node| !native_node(node, "extLst") || !node.children.is_empty());
    omit_derived_layout(&mut report);
    let source: AuthorSource = serde_json::from_str(&source).map_err(|error| error.to_string())?;
    if source.version != 1
        || source.source_sheet != source_sheet
        || source.source_range != source_range
        || source.native_signature != chart_xml::signature(&report)
    {
        return Err("pivot report author configuration diverged from its native report".to_owned());
    }
    Ok(Some(source.configuration))
}

fn omit_derived_layout(report: &mut chart_xml::Node) {
    report
        .children
        .retain(|node| !native_node(node, "rowItems") && !native_node(node, "colItems"));
    for node in &mut report.children {
        if native_node(node, "location") {
            if let Some(reference) = node
                .expanded_attrs
                .get_mut("")
                .and_then(|attrs| attrs.get_mut("ref"))
            {
                if let Some(end) = reference.find(':') {
                    reference.truncate(end);
                }
            }
        }
        if native_node(node, "pivotFields") {
            for field in &mut node.children {
                if !native_node(field, "pivotField") {
                    continue;
                }
                field.children.retain(|items| {
                    !native_node(items, "items")
                        || items.children.iter().any(|item| {
                            !native_node(item, "item")
                                || item.attrs.keys().any(|attribute| attribute != "x")
                                || !item.children.is_empty()
                        })
                });
            }
        }
    }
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

#[cfg(test)]
mod tests {
    use serde_json::json;

    use super::{EXTENSION, SHEET_NS, read, write};

    #[test]
    fn author_configuration_survives_derived_cache_changes_and_refuses_native_layout_edits() {
        let native = format!(
            concat!(
                r#"<pivotTableDefinition xmlns="{}" compact="1"><location ref="A1:C5"/>"#,
                r#"<pivotFields><pivotField><items count="1"><item x="0"/></items></pivotField></pivotFields>"#,
                "</pivotTableDefinition>"
            ),
            SHEET_NS
        );
        let range = [0, 0, 4, 2];
        let configured = json!({"fields":[{"id":"region","selectedItems":["North"]}]});
        let payload = write(&native, "Data", range, configured.clone())
            .expect("valid native report configuration");
        let extension = format!(
            r#"<extLst><ext uri="{EXTENSION}"><ov:pivotReport xmlns:ov="{EXTENSION}">{payload}</ov:pivotReport></ext></extLst>"#
        );
        let authored = native.replace(
            "</pivotTableDefinition>",
            &format!("{extension}</pivotTableDefinition>"),
        );
        let refreshed = authored
            .replace("A1:C5", "A1:C6")
            .replace(r#"<item x="0"/>"#, r#"<item x="0"/><item x="1"/>"#)
            .replace("<extLst>", "<rowItems count=\"2\"/><extLst>");
        assert_eq!(
            read(&refreshed, "Data", range).expect("cache and output tail may change"),
            Some(configured)
        );
        assert!(
            read(
                &authored.replace("compact=\"1\"", "compact=\"0\""),
                "Data",
                range
            )
            .is_err(),
            "external layout changes can retire the old configuration"
        );
        assert!(
            read(&authored, "Another sheet", range).is_err(),
            "source identity participates in the proof"
        );
    }
}
