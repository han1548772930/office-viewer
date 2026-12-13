//! Resolve legacy shared-workbook revision parts through the workbook relationships.

use std::collections::BTreeSet;
use std::io::Cursor;

use office_io_common::workbook_revisions::{
    HEADERS, LOG, MAX_LOGS, MAX_PART_BYTES, MAX_TOTAL_BYTES, RevisionLog, SheetBinding, USERS,
    WorkbookRevisions,
};
use zip::ZipArchive;

use crate::xlsx_parts::{self, Relationship};

#[path = "workbook_revision_cell_styles.rs"]
mod cell_styles;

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
    let (styles, shared) = source.cell_resource_usage()?;
    if styles {
        source.styles_xml = target(&parts.workbook_path, parts.relationships.values(), "styles")?
            .map(|path| fetch(&mut archive, &path))
            .transpose()?;
        source.theme_xml = target(&parts.workbook_path, parts.relationships.values(), "theme")?
            .map(|path| fetch(&mut archive, &path))
            .transpose()?;
    }
    if shared {
        source.shared_strings_xml = target(
            &parts.workbook_path,
            parts.relationships.values(),
            "sharedStrings",
        )?
        .map(|path| fetch(&mut archive, &path))
        .transpose()?;
    }
    source.populate_review_entries()?;
    cell_styles::restore(&mut source);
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
            r#" guid="{1F412CD0-D3AF-4E6F-B25B-32A25F89C24C}" revisionId="2">"#,
            r#"<header guid="{1F412CD0-D3AF-4E6F-B25B-32A25F89C24C}" "#,
            r#"dateTime="2025-02-01T11:30:00Z" maxSheetId="104" userName="Reviewer" r:id="session">"#,
            r#"<sheetIdMap count="3"><sheetId val="37"/><sheetId val="4"/><sheetId val="103"/>"#,
            r#"</sheetIdMap></header></headers>"#,
        );
        let log = concat!(
            r#"<revisions xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">"#,
            r#"<rcc sId="37" rId="1"><oc r="A1"><v>12</v></oc><nc r="A1"><v>13</v></nc></rcc>"#,
            r#"<rcc sId="4" rId="2"><nc r="B3" t="b"><v>1</v></nc></rcc>"#,
            r#"</revisions>"#,
        );
        let users = concat!(
            r#"<users xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1">"#,
            r#"<usrinfo guid="{1F412CD0-D3AF-4E6F-B25B-32A25F89C24C}" name="Reviewer" id="7""#,
            r#" dateTime="2025-02-01T11:30:00Z"/></users>"#,
        );
        let mut input = json!({
            "kind": "workbook",
            "sheets": [
                {"id": "second", "name": "Renamed", "cells": {"B3": {"value": true}}},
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
        assert_eq!(source["entries"][0]["after"]["value"].as_f64(), Some(13.0));
        assert_eq!(source["entries"][0]["canReject"], true);

        input["sheets"][2]["cells"]["A1"]["value"] = json!(12);
        input["metadata"]["nativeWorkbookRevisions"]["decisions"] = json!([
            {"logId":"session","revisionId":2,"action":"accept","actor":"Reviewer",
                "dateTime":"2025-02-01T13:30:00Z","guid":"{1F412CD0-D3AF-4E6F-B25B-32A25F89C24D}"},
            {"logId":"session","revisionId":1,"action":"reject","actor":"Reviewer",
                "dateTime":"2025-02-01T13:31:00Z","guid":"{1F412CD0-D3AF-4E6F-B25B-32A25F89C24E}"},
        ]);
        let (bytes, _) =
            office_writer::export_xlsx_bytes(&input.to_string()).expect("save decisions");
        let parsed =
            crate::parser::parse_office_bytes(&bytes, "reviewed.xlsx").expect("reopen decisions");
        let parsed = serde_json::to_value(parsed).expect("serialize reviewed workbook");
        let revisions = &parsed["payload"]["data"]["nativeWorkbookRevisions"];
        assert_eq!(revisions["entries"][0]["reviewed"], "reject");
        assert_eq!(revisions["entries"][1]["reviewed"], "accept");
        assert_eq!(revisions["entries"][2]["nativeSheetId"], 37);
        assert_eq!(
            revisions["entries"][2]["before"]["value"].as_f64(),
            Some(13.0)
        );
        assert_eq!(
            revisions["entries"][2]["after"]["value"].as_f64(),
            Some(12.0)
        );
    }

    #[test]
    fn historical_strings_and_formats_follow_native_catalog_references_after_repeated_saves() {
        let namespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        let relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        let guid = "{53BAE25A-BE8E-4133-BB84-AA6142CEDF18}";
        let headers = format!(
            r#"<headers xmlns="{namespace}" xmlns:r="{relations}" guid="{guid}" revisionId="1"><header guid="{guid}" dateTime="2025-01-01T00:00:00Z" maxSheetId="38" userName="Reviewer" r:id="history"><sheetIdMap count="1"><sheetId val="37"/></sheetIdMap></header></headers>"#
        );
        let log = format!(
            r#"<revisions xmlns="{namespace}"><rcc sId="37" rId="1"><oc r="A1" s="0"><v>123</v></oc><nc r="A1" s="0" t="s"><v>0</v></nc></rcc></revisions>"#
        );
        let styles = format!(
            r#"<styleSheet xmlns="{namespace}"><numFmts count="1"><numFmt numFmtId="164" formatCode="0.0000000"/></numFmts><fonts count="1"><font><name val="History Font"/><sz val="12"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs></styleSheet>"#
        );
        let strings = format!(
            r#"<sst xmlns="{namespace}" count="1" uniqueCount="1"><si><t>Original value</t></si></sst>"#
        );
        let mut input = json!({
            "kind":"workbook", "sheets":[{"id":"data","name":"Data","cells":{"A1":{"value":"Original value"},
                "B2":{"value":1.2,"style":{"numberFormat":"0.00000"}}}}],
            "metadata":{"nativeWorkbookRevisions":{"version":1,"sheets":[{"sheetKey":"data","nativeId":37}],
                "headers":headers,"logs":[{"relationshipId":"history","xml":log}],"stylesXml":styles,"sharedStringsXml":strings}},
        });
        let mut expected_catalog_count = None;
        for _ in 0..2 {
            let (bytes, _) =
                office_writer::export_xlsx_bytes(&input.to_string()).expect("save history");
            let model =
                crate::parser::parse_office_bytes(&bytes, "history.xlsx").expect("reopen history");
            let model = serde_json::to_value(model).expect("serialize history");
            let source = &model["payload"]["data"]["nativeWorkbookRevisions"];
            assert_eq!(source["entries"][0]["after"]["value"], "Original value");
            let parse = office_io_common::conditional_format_xml::parse;
            let style_xml = parse(source["stylesXml"].as_str().expect("retain source styles"))
                .expect("read stylesheet");
            let log_xml = parse(
                source["logs"][0]["xml"]
                    .as_str()
                    .expect("retain native log"),
            )
            .expect("read revision log");
            let cells = style_xml
                .child("cellXfs")
                .expect("retain cell format definitions");
            let history_index = log_xml.children[0]
                .child("oc")
                .expect("old cell")
                .attribute_ns("", "s")
                .expect("old cell style")
                .parse::<usize>()
                .expect("style index");
            let format_id = cells.children[history_index]
                .attribute_ns("", "numFmtId")
                .expect("history number format");
            let format = style_xml
                .child("numFmts")
                .expect("retain custom formats")
                .children
                .iter()
                .find(|node| node.attribute_ns("", "numFmtId") == Some(format_id))
                .expect("lookup canonical index");
            assert_eq!(format.attribute_ns("", "formatCode"), Some("0.0000000"));
            if let Some(count) = expected_catalog_count {
                assert_eq!(
                    cells.children.len(),
                    count,
                    "repeat saves do not grow the style catalog"
                );
            }
            expected_catalog_count = Some(cells.children.len());
            input["metadata"]["nativeWorkbookRevisions"] = source.clone();
            input["metadata"]["nativeWorkbookRevisions"]["sheets"][0]["sheetKey"] = json!("data");
        }
    }

    #[test]
    fn sheet_rename_rejection_stores_a_reversed_native_rename() {
        let ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        let rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        let guid = "{1F412CD0-D3AF-4E6F-B25B-32A25F89C24C}";
        let headers = format!(
            r#"<headers xmlns="{ns}" xmlns:r="{rel}" guid="{guid}" revisionId="7"><header guid="{guid}" dateTime="2025-02-01T11:30:00Z" maxSheetId="38" userName="Author" r:id="session"><sheetIdMap><sheetId val="37"/></sheetIdMap></header></headers>"#,
        );
        let log = format!(
            r#"<revisions xmlns="{ns}"><rsnm rId="7" sheetId="37" oldName="Before" newName="Renamed"/></revisions>"#,
        );
        let input = json!({
            "kind":"workbook","sheets":[{"id":"data","name":"Before","cells":{}}],
            "metadata":{"nativeWorkbookRevisions":{"version":1,"sheets":[{"sheetKey":"data","nativeId":37}],
                "headers":headers,"logs":[{"relationshipId":"session","xml":log}],
                "decisions":[{"logId":"session","revisionId":7,"action":"reject","actor":"Reviewer",
                    "guid":"{1F412CD0-D3AF-4E6F-B25B-32A25F89C24D}","dateTime":"2025-02-01T13:30:00Z"}]}},
        });
        let (bytes, _) =
            office_writer::export_xlsx_bytes(&input.to_string()).expect("write rename");
        let parsed =
            crate::parser::parse_office_bytes(&bytes, "renamed.xlsx").expect("reopen rename");
        let parsed = serde_json::to_value(parsed).expect("serialize revision catalog");
        let source = &parsed["payload"]["data"]["nativeWorkbookRevisions"];
        assert_eq!(source["entries"][0]["reviewed"], "reject");
        assert_eq!(source["entries"][1]["nativeSheetId"], 37);
        assert_eq!(
            source["entries"][1]["sheetRename"],
            json!({"previousName":"Renamed","currentName":"Before"})
        );
    }

    #[test]
    fn structural_revision_restores_deleted_content_and_migrates_earlier_addresses() {
        let ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        let rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        let guid = "{1F412CD0-D3AF-4E6F-B25B-32A25F89C24C}";
        let headers = format!(
            r#"<headers xmlns="{ns}" xmlns:r="{rel}" guid="{guid}" revisionId="3"><header guid="{guid}" dateTime="2025-02-01T11:30:00Z" maxSheetId="38" userName="Author" r:id="session"><sheetIdMap><sheetId val="37"/></sheetIdMap></header></headers>"#
        );
        let log = format!(
            r#"<revisions xmlns="{ns}"><rcc rId="1" sId="37"><oc r="C4"><v>3</v></oc><nc r="C4"><v>9</v></nc></rcc><rrc rId="2" sId="37" ref="A2:XFD2" action="deleteRow"><rcc sId="37"><oc r="A2" t="inlineStr"><is><t>old row</t></is></oc></rcc><rcc sId="37"><oc r="B2" s="1"><f>SUM(B1,B4)</f><v>12.5</v></oc></rcc></rrc><rcc rId="3" sId="37"><oc r="D1" s="1"><v>1.25</v></oc><nc r="D1" s="0"><v>1.25</v></nc></rcc></revisions>"#
        );
        let styles = format!(
            r#"<styleSheet xmlns="{ns}"><numFmts count="1"><numFmt numFmtId="164" formatCode="0.000"/></numFmts><fonts count="1"><font><name val="History Font"/><sz val="12"/><b/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/></cellXfs></styleSheet>"#
        );
        let mut input = json!({
            "kind":"workbook","sheets":[{"id":"data","name":"Data","cells":{"C3":{"value":9}}}],
            "metadata":{"nativeWorkbookRevisions":{"version":1,"sheets":[{"sheetKey":"data","nativeId":37}],
                "headers":headers,"logs":[{"relationshipId":"session","xml":log}],"stylesXml":styles}}
        });
        let import = |input: &serde_json::Value| {
            let (bytes, _) =
                office_writer::export_xlsx_bytes(&input.to_string()).expect("write history");
            serde_json::to_value(
                crate::parse_office_bytes(&bytes, "history.xlsx").expect("reopen history"),
            )
            .expect("serialize revision catalog")["payload"]["data"]
                .clone()
        };
        let parsed = import(&input);
        let source = &parsed["nativeWorkbookRevisions"];
        assert_eq!(
            source["entries"][0]["currentAddress"], "C3",
            "older literal cell coordinates follow subsequent deletion"
        );
        assert_eq!(
            source["entries"][1]["rowColumn"]["removedCells"][0]["cell"]["value"], "old row",
            "the native deletion contains typed recovery data"
        );
        assert_eq!(
            source["entries"][1]["canReject"], true,
            "formatted deletion with a local formula has a complete inverse"
        );
        let cell = &source["entries"][1]["rowColumn"]["removedCells"][1];
        assert_eq!(cell["cell"]["formula"], "=SUM(B1,B4)");
        let style_id = cell["styleId"].as_u64().expect("retained native XF");
        assert_eq!(
            source["restoredStyles"][style_id.to_string()]["numberFormat"],
            "0.000"
        );
        assert_eq!(
            source["restoredStyles"][style_id.to_string()]["font"]["name"],
            "History Font"
        );
        assert_eq!(source["entries"][2]["canReject"], true);
        assert_eq!(source["entries"][2]["cellStyles"]["before"], style_id);

        input["sheets"][0]["cells"] = json!({"A2":{"value":"old row"},"B2":{"value":12.5,"formula":"=SUM(B1,B4)","style":{"numberFormat":"0.000"}},"C4":{"value":9}});
        input["metadata"]["nativeWorkbookRevisions"]["decisions"] = json!([{ "logId":"session","revisionId":2,"action":"reject","actor":"Reviewer",
            "guid":"{1F412CD0-D3AF-4E6F-B25B-32A25F89C24D}","dateTime":"2025-02-01T13:30:00Z" }]);
        let reopened = import(&input);
        let source = &reopened["nativeWorkbookRevisions"];
        assert_eq!(
            source["entries"][1]["reviewed"], "reject",
            "the native conflict points to the original deletion"
        );
        assert_eq!(
            source["entries"][3]["rowColumn"]["action"], "insertRow",
            "the inverse is another native row revision"
        );
        assert_eq!(
            source["entries"][0]["currentAddress"], "C4",
            "the compensating insertion restores the older address"
        );
        assert!(
            source["logs"][1]["xml"]
                .as_str()
                .is_some_and(|source| source.contains("<nc r=\"A2\"")),
            "the native compensating record writes the restored cell"
        );
    }

    #[test]
    fn restoring_a_cross_sheet_move_writes_the_native_inverse_with_both_identities() {
        let ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        let rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        let guid = "{1F412CD0-D3AF-4E6F-B25B-32A25F89C24C}";
        let headers = format!(
            r#"<headers xmlns="{ns}" xmlns:r="{rel}" guid="{guid}" revisionId="4"><header guid="{guid}" dateTime="2025-02-01T11:30:00Z" maxSheetId="75" userName="Author" r:id="session"><sheetIdMap><sheetId val="37"/><sheetId val="74"/></sheetIdMap></header></headers>"#
        );
        let log = format!(
            r#"<revisions xmlns="{ns}"><rm rId="4" sheetId="74" sourceSheetId="37" source="A1:B1" destination="C3:D3"/></revisions>"#
        );
        let input = json!({"kind":"workbook","sheets":[{"id":"from","name":"Original","cells":{"A1":{"value":12},"B1":{"value":15}}},{"id":"to","name":"Destination","cells":{}}],
            "metadata":{"nativeWorkbookRevisions":{"version":1,"sheets":[{"sheetKey":"from","nativeId":37},{"sheetKey":"to","nativeId":74}],
                "headers":headers,"logs":[{"relationshipId":"session","xml":log}],
                "decisions":[{"logId":"session","revisionId":4,"action":"reject","actor":"Reviewer",
                    "guid":"{1F412CD0-D3AF-4E6F-B25B-32A25F89C24D}","dateTime":"2025-02-01T13:30:00Z"}]}}});
        let (bytes, _) =
            office_writer::export_xlsx_bytes(&input.to_string()).expect("write restored file");
        let parsed = serde_json::to_value(
            crate::parse_office_bytes(&bytes, "move.xlsx").expect("read workbook"),
        )
        .expect("serialize history");
        let entries = &parsed["payload"]["data"]["nativeWorkbookRevisions"]["entries"];
        assert_eq!(
            entries[0]["reviewed"], "reject",
            "the native conflict records the original decision"
        );
        assert_eq!(
            entries[1]["nativeSheetId"], 37,
            "the inverse returns to the original sheet"
        );
        assert_eq!(
            entries[1]["cellMove"]["sourceNativeSheetId"], 74,
            "the inverse starts on the newer sheet"
        );
        assert_eq!(entries[1]["cellMove"]["sourceAddress"], "C3:D3");
        assert_eq!(entries[1]["address"], "A1:B1");
    }

    #[test]
    fn restoring_a_move_projects_each_sheet_through_later_axis_changes() {
        let ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        let rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        let guid = "{1F412CD0-D3AF-4E6F-B25B-32A25F89C24C}";
        let headers = format!(
            r#"<headers xmlns="{ns}" xmlns:r="{rel}" guid="{guid}" revisionId="6"><header guid="{guid}" dateTime="2025-02-01T11:30:00Z" maxSheetId="75" userName="Author" r:id="session"><sheetIdMap><sheetId val="37"/><sheetId val="74"/></sheetIdMap></header></headers>"#
        );
        let log = format!(
            r#"<revisions xmlns="{ns}"><rm rId="4" sheetId="74" sourceSheetId="37" source="A1:B1" destination="C3:D3"/><rrc rId="5" sId="37" ref="A1:XFD1" action="insertRow"/><rrc rId="6" sId="74" ref="A1:A1048576" action="insertCol"/></revisions>"#
        );
        let input = json!({"kind":"workbook","sheets":[{"id":"from","name":"Original","cells":{"A2":{"value":12},"B2":{"value":15}}},{"id":"to","name":"Destination","cells":{}}],
            "metadata":{"nativeWorkbookRevisions":{"version":1,"sheets":[{"sheetKey":"from","nativeId":37},{"sheetKey":"to","nativeId":74}],
                "headers":headers,"logs":[{"relationshipId":"session","xml":log}],
                "decisions":[{"logId":"session","revisionId":4,"action":"reject","actor":"Reviewer",
                    "guid":"{1F412CD0-D3AF-4E6F-B25B-32A25F89C24D}","dateTime":"2025-02-01T13:30:00Z"}]}}});
        let (bytes, _) =
            office_writer::export_xlsx_bytes(&input.to_string()).expect("write restored file");
        let parsed = serde_json::to_value(
            crate::parse_office_bytes(&bytes, "move.xlsx").expect("read workbook"),
        )
        .expect("serialize history");
        let entries = &parsed["payload"]["data"]["nativeWorkbookRevisions"]["entries"];
        assert_eq!(
            entries[0]["reviewed"], "reject",
            "the native conflict records the original decision"
        );
        assert_eq!(
            entries[3]["nativeSheetId"], 37,
            "the inverse returns to the original sheet"
        );
        assert_eq!(
            entries[3]["cellMove"]["sourceNativeSheetId"], 74,
            "the inverse starts on the newer sheet"
        );
        assert_eq!(entries[3]["cellMove"]["sourceAddress"], "D3:E3");
        assert_eq!(entries[3]["address"], "A2:B2");
    }
}
