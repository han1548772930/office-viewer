//! Capture each actual XLSX chart and its full typed OPC dependency closure.
//! The same drawing references drive native parsing and source restoration.
use std::io::{BufReader, Cursor, Read};
use zip::ZipArchive;
use serde_json::json;
use office_io_common::{conditional_format_xml::{self as xml, Element, XmlSelectionLimits},
    document_custom_xml as opc, chart_native_merge::{CHART_NS, STRICT_CHART_NS}, sheet_shape};
use crate::{model::WorkbookPayload, xlsx_parts, sheet_shapes};

#[path = "sheet_chart_references.rs"]
mod references;
pub(crate) use references::{chart_references, active_drawing_view};
const STRICT_REL_NS: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";
const CHART_MIME: &str = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
const THEME_OVERRIDE_MIME: &str = "application/vnd.openxmlformats-officedocument.themeOverride+xml";
type ContentTypes = (std::collections::BTreeMap<String, String>, std::collections::BTreeMap<String, String>);
fn invalid(message: &str) -> String { format!("CHART_NATIVE_SOURCE_INVALID: {message}") }
fn content_type<'a>(path: &str, types: &'a ContentTypes) -> Option<&'a str> {
    types.1.get(&path.to_ascii_lowercase())
        .or_else(|| types.0.get(&path.rsplit('.').next().unwrap_or("").to_ascii_lowercase())).map(String::as_str)
}
fn relation_id(node: &Element) -> Result<&str, String> {
    let ids = node.attrs.iter().filter(|(key, _)| key.rsplit(':').next() == Some("id")
        && node.attribute_namespaces.get(*key).is_some_and(|namespace|
            namespace == sheet_shape::REL_NS || namespace == STRICT_REL_NS))
        .map(|(_, value)| value.as_str()).collect::<Vec<_>>();
    if ids.len() != 1 || ids[0].trim().is_empty() { return Err(invalid("drawing needs one typed relationship ID")); }
    Ok(ids[0])
}
pub(crate) fn drawing_path(archive: &mut ZipArchive<Cursor<&[u8]>>, sheet_path: &str) -> Result<Option<String>, String> {
    let file = archive.by_name(sheet_path).map_err(|error| error.to_string())?;
    if file.size() > 512 * 1024 * 1024 { return Err(invalid("worksheet drawing scan exceeds 512 MiB")); }
    let selected = xml::extract(BufReader::new(file), XmlSelectionLimits::default(), |path, node| Ok(path.len() == 2
        && path[0].name == "worksheet" && matches!(path[0].namespace.as_str(), xml::MAIN_NAMESPACE | xml::STRICT_MAIN_NAMESPACE)
        && node.name == "drawing" && matches!(node.namespace.as_str(), xml::MAIN_NAMESPACE | xml::STRICT_MAIN_NAMESPACE)))?;
    if selected.fragments.len() > 1 { return Err(invalid("worksheet has multiple drawing owners")); }
    let Some(drawing) = selected.fragments.first() else { return Ok(None); };
    let relationships = sheet_shapes::relations(archive, sheet_path)?;
    let id = relation_id(drawing)?;
    let relation = relationships.iter().find(|relationship| relationship.id == id)
        .ok_or_else(|| invalid("worksheet drawing relationship is missing"))?;
    if relation.external || relation.kind != "drawing" { return Err(invalid("worksheet drawing relationship has an invalid type/target")); }
    xlsx_parts::resolve_target(sheet_path, &relation.target).map(Some).ok_or_else(|| invalid("drawing target escapes package"))
}
pub(crate) fn chart_part_path(owner: &str, relations: &[xlsx_parts::Relationship], id: &str,
    types: &ContentTypes) -> Result<String, String> {
    let relation = relations.iter().find(|relation| relation.id == id)
        .ok_or_else(|| invalid("chart relationship is missing"))?;
    if relation.external || relation.kind != "chart" { return Err(invalid("chart reference requires an internal typed chart relationship")); }
    let path = xlsx_parts::resolve_target(owner, &relation.target).ok_or_else(|| invalid("chart target escapes package"))?;
    if content_type(&path, types) != Some(CHART_MIME) { return Err(invalid("actual chart target has an invalid MIME type")); }
    Ok(path)
}
pub(crate) fn theme_override_xml(archive: &mut ZipArchive<Cursor<&[u8]>>, chart_path: &str,
    types: &ContentTypes) -> Result<Option<String>, String> {
    let relations = sheet_shapes::relations(archive, chart_path)?;
    let overrides = relations.iter().filter(|relation| relation.kind == "themeOverride").collect::<Vec<_>>();
    if overrides.len() > 1 || overrides.first().is_some_and(|relation| relation.external) {
        return Err("CHART_NATIVE_THEME_INVALID: invalid or competing chart theme overrides".into());
    }
    let Some(relation) = overrides.first() else { return Ok(None); };
    let path = xlsx_parts::resolve_target(chart_path, &relation.target)
        .ok_or_else(|| "CHART_NATIVE_THEME_INVALID: invalid override target".to_owned())?;
    if content_type(&path, types) != Some(THEME_OVERRIDE_MIME) {
        return Err("CHART_NATIVE_THEME_INVALID: invalid theme override MIME type".into());
    }
    let file = archive.by_name(&path).map_err(|error| format!("CHART_NATIVE_THEME_INVALID: {error}"))?;
    let limit = office_io_common::chart_xml::MAX_XML_BYTES;
    if file.size() > limit as u64 { return Err("CHART_NATIVE_THEME_INVALID: override exceeds XML byte budget".into()); }
    let mut bytes = Vec::new();
    file.take(limit as u64 + 1).read_to_end(&mut bytes).map_err(|error| error.to_string())?;
    Ok(Some(opc::decode_xml_text(&bytes, limit)?.0))
}
pub(crate) fn restore(bytes: &[u8], workbook: &mut WorkbookPayload) -> Result<Vec<String>, String> {
    restore_inner(bytes, workbook, None)
}

/// Reuse the parser's opened workbook: chart projection must not parse a second
/// authoritative copy of the workbook or run its own formula evaluator.
pub(crate) fn restore_with_workbook(bytes: &[u8], workbook: &mut WorkbookPayload,
    source: &rxls::Workbook) -> Result<Vec<String>, String> {
    restore_inner(bytes, workbook, Some(source))
}

fn restore_inner(bytes: &[u8], workbook: &mut WorkbookPayload,
    source: Option<&rxls::Workbook>) -> Result<Vec<String>, String> {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).map_err(|error| error.to_string())?;
    let parts = xlsx_parts::workbook_parts(&mut archive)?;
    let types = sheet_shapes::content_types(&mut archive)?;
    let theme = crate::xlsx_color_resources::read_color_resources(&mut archive)?.theme_xml;
    let mut total = 0usize;
    let mut warnings = Vec::new();
    for part in &parts.sheets {
        let Some(index) = workbook.sheets.iter().position(|sheet| sheet.name == part.name) else { continue; };
        let Some(owner) = drawing_path(&mut archive, &part.path)? else { continue; };
        let root = xml::parse(&xlsx_parts::required_xml_part(&mut archive, &owner)?)?;
        let relationships = sheet_shapes::relations(&mut archive, &owner)?;
        for (chart_index, reference) in chart_references(&root)?.into_iter().enumerate() {
            let Some(payload) = workbook.sheets[index].charts.iter_mut().find(|chart| chart.index == chart_index) else { continue; };
            let path = chart_part_path(&owner, &relationships, reference.relationship_id, &types)?;
            let package = sheet_shapes::dependencies(&mut archive, &owner, reference.graphic, &types)?;
            let key = opc::part_name_key(&path)?;
            let native = package.parts.iter().find(|part| part.content_type == CHART_MIME
                && opc::part_name_key(&part.part_name).is_ok_and(|name| name == key))
                .ok_or_else(|| invalid("actual chart part is missing"))?;
            let native_xml = opc::decode_xml_text(&office_io_common::document_drawing_package::decode(&native.data_base64)?, 16 * 1024 * 1024)?.0;
            let chart_root = xml::parse(&native_xml)?;
            if chart_root.name != "chartSpace" || !matches!(chart_root.namespace.as_str(), CHART_NS | STRICT_CHART_NS) {
                return Err(invalid("actual chart part has no real chartSpace root"));
            }
            let (override_xml, override_diagnostic) = match theme_override_xml(&mut archive, &path, &types) {
                Ok(source) => (source, None),
                Err(reason) => { warnings.push(format!("Chart {path}: {reason}")); (None, Some(reason)) }
            };
            let mut value = json!({ "version": 1, "graphicDataXml": reference.graphic.render(), "package": package,
                "chartPartName": path, "nativeChartXml": native_xml, "themeXml": theme,
                "themeOverrideXml": override_xml, "themeOverrideDiagnostic": override_diagnostic,
                "date1904": workbook.date1904 });
            if payload.authored.is_none() {
                if let Some(source) = source {
                    match crate::native_chart::data::project_workbook(&native_xml, source, payload) {
                        Ok(projected) => {
                            payload.unsupported_reasons.retain(|reason| reason != "CHART_LITERAL_OR_UNBOUND_SERIES");
                            payload.unsupported_reasons.extend(projected.get("diagnostics").and_then(serde_json::Value::as_array)
                                .into_iter().flatten().filter_map(serde_json::Value::as_str).map(str::to_owned));
                            payload.unsupported_reasons.sort(); payload.unsupported_reasons.dedup();
                            value["projectedData"] = projected;
                        }
                        Err(reason) => {
                            warnings.push(format!("Chart {path}: {reason}"));
                            payload.unsupported_reasons.push(reason);
                        }
                    }
                }
            }
            total = total.saturating_add(serde_json::to_vec(&value).map_err(|error| error.to_string())?.len());
            if total > 64 * 1024 * 1024 { return Err("CHART_NATIVE_SOURCE_LIMIT: workbook chart sources exceed 64 MiB".into()); }
            payload.office_chart_source = Some(value);
            if !payload.unsupported_reasons.is_empty() {
                warnings.push(format!("CHART_NATIVE_SOURCE_RETAINED: {} / {}; complete native XML and dependencies remain available for selective updates", part.name, chart_index));
            }
        }
    }
    Ok(warnings)
}

