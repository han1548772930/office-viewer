//! Resolve legacy shared-workbook revision parts through the workbook relationships.

use std::collections::BTreeSet;
use std::io::Cursor;

use office_io_common::workbook_revisions::{
    HEADERS, LOG, MAX_LOGS, MAX_PART_BYTES, MAX_TOTAL_BYTES, RevisionLog, SheetBinding, USERS,
    WorkbookRevisions,
};
use zip::ZipArchive;

use crate::xlsx_parts::{self, Relationship};

pub(crate) fn read(bytes: &[u8]) -> Result<Option<WorkbookRevisions>, String> {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).map_err(|error| error.to_string())?;
    let parts = xlsx_parts::workbook_parts(&mut archive)?;
    let headers_path = target(&parts.workbook_path, parts.relationships.values(), HEADERS)?;
    let users_path = target(&parts.workbook_path, parts.relationships.values(), USERS)?;
    if headers_path.is_none() && users_path.is_none() {
        return Ok(None);
    }

    let mut remaining = MAX_TOTAL_BYTES;
    let mut paths = BTreeSet::new();
    let mut fetch = |archive: &mut ZipArchive<Cursor<&[u8]>>, path: &str| {
        if !paths.insert(path.to_ascii_lowercase()) {
            return Err("Multiple XLSX revision relationships target the same part".to_owned());
        }
        let xml = xlsx_parts::required_xml_part_bounded(
            archive,
            path,
            remaining.min(MAX_PART_BYTES) as u64,
        )?;
        remaining -= xml.len();
        Ok(xml)
    };
    let mut logs = Vec::new();
    let headers = if let Some(path) = headers_path {
        let headers = fetch(&mut archive, &path)?;
        let rels_path = xlsx_parts::relationship_part_path(&path);
        if archive.index_for_name(&rels_path).is_some() {
            let rels = xlsx_parts::required_xml_part(&mut archive, &rels_path)?;
            for rel in xlsx_parts::relationships(&rels)? {
                if rel.kind != LOG || rel.external || logs.len() >= MAX_LOGS {
                    return Err("Invalid XLSX revision log relationships".into());
                }
                let log_path = xlsx_parts::resolve_target(&path, &rel.target)
                    .ok_or("Invalid XLSX revision log target")?;
                logs.push(RevisionLog::new(rel.id, fetch(&mut archive, &log_path)?));
            }
        }
        Some(headers)
    } else {
        None
    };
    let users = users_path
        .map(|path| fetch(&mut archive, &path))
        .transpose()?;
    let sheets = parts
        .sheets
        .into_iter()
        .chain(parts.chart_sheets)
        .map(|part| SheetBinding::new(part.name, part.office_sheet_id))
        .collect();
    let mut source = WorkbookRevisions::new(sheets, headers, logs, users);
    source.highest_reserved_sheet_id()?;
    source.populate_review_entries()?;
    Ok(Some(source))
}

fn target<'a>(
    source: &str,
    relationships: impl Iterator<Item = &'a Relationship>,
    kind: &str,
) -> Result<Option<String>, String> {
    let mut matches = relationships.filter(|rel| rel.kind == kind);
    let Some(rel) = matches.next() else {
        return Ok(None);
    };
    if rel.external || matches.next().is_some() {
        return Err(format!("Invalid XLSX {kind} relationship"));
    }
    xlsx_parts::resolve_target(source, &rel.target)
        .map(Some)
        .ok_or_else(|| format!("Invalid XLSX {kind} target"))
}

#[cfg(test)]
mod tests {
    use serde_json::json;

    #[test]
    fn preserves_past_session_ids_when_live_sheets_are_reordered_renamed_and_replaced() {
        let headers = concat!(
            r#"<headers xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main""#,
            r#" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#,
            r#" guid="{1F412CD0-D3AF-4E6F-B25B-32A25F89C24C}" revisionId="1">"#,
            r#"<header guid="{1F412CD0-D3AF-4E6F-B25B-32A25F89C24C}" "#,
            r#"dateTime="2025-02-01T11:30:00Z" maxSheetId="104" userName="Reviewer" r:id="session">"#,
            r#"<sheetIdMap count="3"><sheetId val="37"/><sheetId val="4"/><sheetId val="103"/>"#,
            r#"</sheetIdMap></header></headers>"#,
        );
        let log = concat!(
            r#"<revisions xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">"#,
            r#"<rcc sId="37" rId="1"><oc r="A1"><v>12</v></oc><nc r="A1"><v>13</v></nc></rcc>"#,
            r#"</revisions>"#,
        );
        let users = concat!(
            r#"<users xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1">"#,
            r#"<usrinfo guid="{1F412CD0-D3AF-4E6F-B25B-32A25F89C24C}" name="Reviewer" id="7""#,
            r#" dateTime="2025-02-01T11:30:00Z"/></users>"#,
        );
        let input = json!({
            "kind": "workbook",
            "sheets": [
                {"id": "second", "name": "Renamed", "cells": {}},
                {"id": "new", "name": "New", "cells": {}},
                {"id": "first", "name": "First", "cells": {"A1": {"value": 13}}},
            ],
            "metadata": {"nativeWorkbookRevisions": {
                "version": 1,
                "sheets": [
                    {"sheetKey": "first", "nativeId": 37},
                    {"sheetKey": "second", "nativeId": 4},
                    {"sheetKey": "removed", "nativeId": 103},
                ],
                "headers": headers,
                "logs": [{"relationshipId": "session", "xml": log}],
                "users": users,
            }},
        });
        let (bytes, _) =
            office_writer::export_xlsx_bytes(&input.to_string()).expect("write history");
        let parsed =
            crate::parser::parse_office_bytes(&bytes, "history.xlsx").expect("reopen history");
        let parsed = serde_json::to_value(parsed).expect("serialize history payload");
        let source = &parsed["payload"]["data"]["nativeWorkbookRevisions"];
        assert_eq!(
            source["sheets"],
            json!([
                {"sheetKey": "Renamed", "nativeId": 4},
                {"sheetKey": "New", "nativeId": 104},
                {"sheetKey": "First", "nativeId": 37},
            ]),
            "historic sheet IDs cannot migrate to another tab"
        );
        assert_eq!(
            source["headers"], headers,
            "preserve the native session and prior sheet map"
        );
        assert_eq!(
            source["logs"],
            json!([{"relationshipId": "session", "xml": log}]),
            "the review author and old and new cell values reopen from OPC"
        );
        assert_eq!(source["users"], users, "preserve the shared user registry");
    }
}
