//! Restore related XML source parts without replaying them over Office edits.

use std::collections::BTreeSet;
use std::io::{BufReader, Cursor, Read};

use office_io_common::conditional_format_xml;
use office_io_common::sheet_xml_data::{self, Import, Range};
use quick_xml::NsReader;
use quick_xml::events::Event;
use quick_xml::name::ResolveResult;
use serde::Deserialize;
use serde_json::json;
use zip::ZipArchive;

use crate::model::SheetPayload;
use crate::xlsx_parts;

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct Entry {
    sheet_id: u32,
    relationship_id: String,
    range: Range,
}

pub(crate) fn restore(bytes: &[u8], sheets: &mut [SheetPayload]) -> Result<(), String> {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).map_err(|e| e.to_string())?;
    let parts = xlsx_parts::workbook_parts(&mut archive)?;
    let mut seen = BTreeSet::new();
    let mut total = 0usize;
    for path in parts.custom_xml {
        if !is_registry(&mut archive, &path) {
            continue;
        }
        let registry = xlsx_parts::required_xml_part(&mut archive, &path)?;
        let root = conditional_format_xml::parse(&registry)?;
        if !root.is(sheet_xml_data::NAMESPACE, "imports") {
            continue;
        }
        if root.attrs.get("version").map(String::as_str) != Some("1")
            || !root.children.is_empty()
            || root.text.len() > sheet_xml_data::REGISTRY_LIMIT
        {
            return Err("XML_DATA_REGISTRY: invalid registry version or structure".into());
        }
        let entries: Vec<Entry> = serde_json::from_str(&root.text).map_err(|e| e.to_string())?;
        let rels = xlsx_parts::required_xml_part(
            &mut archive,
            &xlsx_parts::relationship_part_path(&path),
        )?;
        let rels = xlsx_parts::relationships(&rels)?;
        for entry in entries {
            if !seen.insert((path.clone(), entry.relationship_id.clone())) {
                return Err("XML_DATA_REGISTRY: duplicate XML source relationship".into());
            }
            entry.range.validate()?;
            // Deleted worksheets leave orphan custom parts in some Office apps.
            let Some(part) = parts
                .sheets
                .iter()
                .find(|part| part.office_sheet_id == entry.sheet_id)
            else {
                continue;
            };
            let Some(sheet) = sheets.iter_mut().find(|sheet| sheet.name == part.name) else {
                continue;
            };
            let rel = rels
                .iter()
                .find(|rel| {
                    rel.id == entry.relationship_id && rel.kind == "customXml" && !rel.external
                })
                .ok_or("XML_DATA_REGISTRY: missing internal XML source relationship")?;
            let source_path = xlsx_parts::resolve_target(&path, &rel.target)
                .ok_or("XML_DATA_REGISTRY: invalid source path")?;
            let file = archive.by_name(&source_path).map_err(|e| e.to_string())?;
            if file.size() > sheet_xml_data::SOURCE_PART_LIMIT as u64 {
                return Err("XML source part exceeds budget".into());
            }
            let mut source_bytes = Vec::new();
            file.take(sheet_xml_data::SOURCE_PART_LIMIT as u64 + 1)
                .read_to_end(&mut source_bytes)
                .map_err(|e| e.to_string())?;
            let source = sheet_xml_data::decode_source(&source_bytes)?;
            total = total.saturating_add(source.len());
            if total > 64 * 1024 * 1024 {
                return Err("XML_DATA_SOURCE: retained sources exceed 64 MiB".into());
            }
            let import: Import =
                serde_json::from_value(json!({"version":1,"range":entry.range,"source":source}))
                    .map_err(|e| e.to_string())?;
            import.validate()?;
            let value = serde_json::to_value(import).map_err(|e| e.to_string())?;
            sheet.source_axis_dimensions["xmlDataImport"] = value.clone();
            let imports = sheet
                .source_axis_dimensions
                .as_object_mut()
                .ok_or("Missing sheet metadata")?
                .entry("xmlDataImports")
                .or_insert_with(|| json!([]))
                .as_array_mut()
                .ok_or("Invalid XML import list")?;
            if imports.len() >= 4096 {
                return Err("Too many retained XML sources".into());
            }
            imports.push(value);
        }
    }
    Ok(())
}

// Inspect only a bounded root prefix. Unrelated custom XML can be large, use
// another encoding, or belong to another feature; it is not ours to reject.
fn is_registry(archive: &mut ZipArchive<Cursor<&[u8]>>, path: &str) -> bool {
    let Ok(entry) = archive.by_name(path) else {
        return false;
    };
    let mut reader = NsReader::from_reader(BufReader::new(entry.take(64 * 1024)));
    let mut buffer = Vec::new();
    loop {
        match reader.read_resolved_event_into(&mut buffer) {
            Ok((namespace, Event::Start(node) | Event::Empty(node))) => {
                return node.local_name().as_ref() == b"imports"
                    && matches!(namespace, ResolveResult::Bound(value) if value.as_ref() == sheet_xml_data::NAMESPACE.as_bytes());
            }
            Ok((_, Event::Eof | Event::DocType(_))) | Err(_) => return false,
            _ => buffer.clear(),
        }
    }
}
