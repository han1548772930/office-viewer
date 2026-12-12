//! Check the report-owned chart source on the proposed and rebased models.
//! Unmodified imported charts may carry unresolved references. Preserve those
//! references until a real report/source edit supplies a new projection.
use std::collections::BTreeMap;

use serde_json::Value;

use crate::error::{ApiError, Result};

fn by_id<'a>(model: &'a Value, key: &str) -> Result<BTreeMap<&'a str, &'a Value>> {
    let mut result = BTreeMap::new();
    let Some(items) = model.get(key) else { return Ok(result) };
    for item in items.as_array().ok_or_else(|| ApiError::invalid("Invalid workbook collection."))? {
        let id = item["id"].as_str().filter(|id| !id.trim().is_empty())
            .ok_or_else(|| ApiError::invalid("Missing chart or report identity."))?;
        if result.insert(id, item).is_some() {
            return Err(ApiError::invalid("Duplicate chart or report identity."));
        }
    }
    Ok(result)
}

fn valid_area(range: &Value) -> bool {
    let axis = |first: &str, last: &str, limit: u64| {
        matches!((range[first].as_u64(), range[last].as_u64()),
            (Some(start), Some(end)) if start <= end && end < limit)
    };
    axis("startRow", "endRow", 1_048_576) && axis("startCol", "endCol", 16_384)
}

fn inside_sheet(sheet: &Value, row: &Value, col: &Value) -> bool {
    let inside = |index: &Value, name: &str, limit: u64| {
        let Some(index) = index.as_u64() else { return false };
        index < limit && sheet.get(name).is_none_or(|size| size.as_u64().is_some_and(|n| index < n))
    };
    inside(row, "rowCount", 1_048_576) && inside(col, "columnCount", 16_384)
}

fn projected_range(chart: &Value, report: &Value, owned: bool) -> bool {
    let source = &chart["source"];
    let sheet = source.get("sheetId").unwrap_or(&chart["sheetId"]);
    let anchor = &report["anchor"];
    let range = &source["range"];
    if !valid_area(range) { return false; }
    if owned {
        return sheet == &report["source"]["subUnitId"] && range == &report["source"]["range"];
    }
    if sheet != &anchor["subUnitId"] || range["startRow"] != anchor["row"]
        || range["startCol"] != anchor["col"] { return false; }
    if !report["outputRange"].is_null() { return range == &report["outputRange"]; }
    range["endRow"] == anchor["row"] && range["endCol"] == anchor["col"]
}

fn same_projection(left: &Value, right: &Value) -> bool {
    left["anchor"] == right["anchor"] && left["outputRange"] == right["outputRange"]
        && left["source"] == right["source"]
}

pub(crate) fn transition(before: &Value, after: &Value) -> Result<()> {
    if after["kind"] != "workbook" { return Ok(()); }
    let previous = by_id(before, "charts")?;
    let charts = by_id(after, "charts")?;
    if charts.is_empty() { return Ok(()); }
    let reports = by_id(after, "pivotTables")?;
    let old_reports = by_id(before, "pivotTables")?;
    let sheets = by_id(after, "sheets")?;
    let old_sheets = by_id(before, "sheets")?;
    let mut ids = reports.keys().copied().collect::<std::collections::BTreeSet<_>>();
    let mut unchanged = BTreeMap::new();
    let invalid = || ApiError::invalid("Chart source does not match its pivot report.");
    for (id, chart) in charts {
        let old = previous.get(id).copied();
        let owned = !chart["ownedPivot"].is_null();
        let linked = !chart["pivotTableId"].is_null();
        if let Some(old) = old {
            let was_owned = !old["ownedPivot"].is_null();
            if old["pivotTableId"] != chart["pivotTableId"] || old["ownedPivot"]["id"] != chart["ownedPivot"]["id"]
                || was_owned != owned {
                return Err(ApiError::invalid("A chart cannot replace its pivot report owner."));
            }
        }
        if !owned && !linked { continue; }
        if owned && linked { return Err(invalid()); }
        let (report, prior, stable) = if owned {
            let report = &chart["ownedPivot"];
            let report_id = report["id"].as_str().filter(|id| !id.trim().is_empty()).ok_or_else(invalid)?;
            if !ids.insert(report_id) { return Err(invalid()); }
            let prior = old.map(|item| &item["ownedPivot"]);
            (Some(report), prior, prior.is_some_and(|old| same_projection(old, report)))
        } else {
            let key = chart["pivotTableId"].as_str().filter(|id| !id.trim().is_empty()).ok_or_else(invalid)?;
            let report = reports.get(key).copied();
            let prior = old_reports.get(key).copied();
            let stable = *unchanged.entry(key).or_insert_with(|| match (prior, report) {
                (Some(left), Some(right)) => same_projection(left, right),
                (None, None) => true,
                _ => false,
            });
            (report, prior, stable)
        };
        let host = chart["sheetId"].as_str().ok_or_else(invalid)?;
        let source = &chart["source"];
        if let Some(old) = old {
            if old["source"]["orientation"] != source["orientation"] { return Err(invalid()); }
            // A removed host must remove its chart. Removing just the data sheet
            // keeps a disconnected source for undo, including independent reports.
            let host_removed = old_sheets.contains_key(host) && !sheets.contains_key(host);
            let anchor_removed = report.and_then(|r| r["anchor"]["subUnitId"].as_str())
                .is_some_and(|id| old_sheets.contains_key(id) && !sheets.contains_key(id));
            if !host_removed && !anchor_removed && stable && old["sheetId"] == chart["sheetId"]
                && &old["source"] == source { continue; }
        }
        let report = report.ok_or_else(invalid)?;
        let data = report["source"]["subUnitId"].as_str().ok_or_else(invalid)?;
        let retained_source = old.is_some() && prior.is_some_and(|old| old["source"] == report["source"]);
        let anchor = &report["anchor"];
        let output_sheet = anchor["subUnitId"].as_str().and_then(|id| sheets.get(id)).ok_or_else(invalid)?;
        let input_range = &report["source"]["range"];
        let projection = &source["range"];
        if !matches!(source["orientation"].as_str(), Some("columns" | "rows"))
            || !sheets.contains_key(host)
            || !inside_sheet(output_sheet, &anchor["row"], &anchor["col"])
            || (!owned && !inside_sheet(output_sheet, &projection["endRow"], &projection["endCol"]))
            || sheets.get(data).is_some_and(|sheet| {
                !inside_sheet(sheet, &input_range["endRow"], &input_range["endCol"])
            })
            || (!sheets.contains_key(data) && !retained_source)
            || !valid_area(&report["source"]["range"])
            || report["anchor"]["unitId"] != after["id"] || report["source"]["unitId"] != after["id"]
            || owned && report["anchor"]["subUnitId"] != chart["sheetId"]
            || !projected_range(chart, report, owned) {
            return Err(invalid());
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::transition;
    use serde_json::json;

    #[test]
    fn owned_report_source_moves_atomically_with_its_chart() {
        let area = json!({"startRow":0,"endRow":2,"startCol":0,"endCol":1});
        let original = json!({"kind":"workbook","id":"book","sheets":[{"id":"data"},{"id":"host"}],
            "charts":[{"id":"chart","sheetId":"host","source":{"sheetId":"data","range":area,"orientation":"columns"},
                "ownedPivot":{"id":"report","source":{"unitId":"book","subUnitId":"data","range":area},
                    "anchor":{"unitId":"book","subUnitId":"host","row":0,"col":0}}}]});
        transition(&serde_json::Value::Null, &original).unwrap();
        let mut detached = original.clone();
        detached["sheets"].as_array_mut().unwrap().remove(0);
        detached["charts"][0]["ownedPivot"]["revision"] = json!(2);
        transition(&original, &detached).unwrap();
        assert!(transition(&serde_json::Value::Null, &detached).is_err());
        let mut changed = original.clone();
        changed["charts"][0]["ownedPivot"]["source"]["range"]["endCol"] = json!(16384);
        changed["charts"][0]["source"]["range"]["endCol"] = json!(16384);
        assert!(transition(&original, &changed).is_err());
        let mut changed = original.clone();
        changed["charts"][0]["source"]["range"]["endRow"] = json!(4);
        assert!(transition(&original, &changed).is_err());
        changed["charts"][0]["ownedPivot"]["source"]["range"]["endRow"] = json!(4);
        transition(&original, &changed).unwrap();
        changed["charts"][0]["source"]["orientation"] = json!("rows");
        assert!(transition(&original, &changed).is_err());
        changed["charts"][0]["ownedPivot"] = serde_json::Value::Null;
        assert!(transition(&original, &changed).is_err());
    }

    #[test]
    fn first_upload_checks_data_and_output_dimensions_independently() {
        let area = json!({"startRow":0,"endRow":2,"startCol":0,"endCol":1});
        let book = json!({"kind":"workbook","id":"book","sheets":[
            {"id":"input","rowCount":3,"columnCount":2},
            {"id":"report","rowCount":3,"columnCount":2},{"id":"dashboard"}],
            "pivotTables":[{"id":"p","source":{"unitId":"book","subUnitId":"input","range":area},
                "anchor":{"unitId":"book","subUnitId":"report","row":0,"col":0},"outputRange":area}],
            "charts":[{"id":"chart","sheetId":"dashboard","pivotTableId":"p",
                "source":{"sheetId":"report","range":area,"orientation":"columns"}}]});
        let empty = serde_json::Value::Null;
        transition(&empty, &book).unwrap();
        for index in [0_usize, 1] {
            let mut changed = book.clone();
            changed["sheets"][index]["rowCount"] = json!(2);
            assert!(transition(&empty, &changed).is_err());
        }
        let mut moved = book.clone();
        moved["pivotTables"][0]["anchor"]["col"] = json!(1);
        assert!(transition(&empty, &moved).is_err());
        assert!(transition(&book, &moved).is_err());
        moved["pivotTables"][0]["outputRange"] = json!(null);
        moved["charts"][0]["source"]["range"] = json!({"startRow":0,"endRow":0,"startCol":1,"endCol":1});
        transition(&empty, &moved).unwrap();
    }

    #[test]
    fn linked_chart_follows_the_projected_output_and_rejects_partial_rebase() {
        let area = json!({"startRow":0,"endRow":2,"startCol":0,"endCol":1});
        let original = json!({"kind":"workbook","id":"book","sheets":[{"id":"host"}],
            "pivotTables":[{"id":"report","source":{"unitId":"book","subUnitId":"host","range":area},
                "anchor":{"unitId":"book","subUnitId":"host","row":0,"col":0},"outputRange":area}],
            "charts":[{"id":"chart","sheetId":"host","pivotTableId":"report",
                "source":{"sheetId":"host","range":area,"orientation":"columns"}}]});
        let mut changed = original.clone();
        changed["pivotTables"][0]["outputRange"]["endRow"] = json!(6);
        assert!(transition(&original, &changed).is_err());
        changed["charts"][0]["source"]["range"]["endRow"] = json!(6);
        transition(&original, &changed).unwrap();
        changed["charts"][0]["pivotTableId"] = json!("other");
        assert!(transition(&original, &changed).is_err());
    }
}
