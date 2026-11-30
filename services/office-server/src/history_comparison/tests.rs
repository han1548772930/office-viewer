use serde_json::json;

use super::compare;

#[test]
fn aligns_shifted_cells_and_preserves_the_two_addresses_of_an_edited_cell() {
    let before = json!({"kind": "workbook", "sheets": [{"id": "a/b", "cells": {
        "0:0": {"id": "old-a", "row": 0, "col": 0, "value": "unchanged", "display": "unchanged"},
        "1:0": {"id": "old-b", "row": 1, "col": 0, "value": "before"},
        "2:0": {"formula": "=1+1", "value": 2, "display": "2"}
    }}]});
    let after = json!({"kind": "workbook", "activeSheetId": "a/b", "sheets": [{
        "id": "a/b", "zoom": 125, "metadata": {"officeAxisIdentity": {"row": [
            {"origin": "inserted", "first": 0, "length": 1},
            {"origin": "original", "first": 0, "length": 1_048_575}
        ]}}, "cells": {
            "0:0": {"value": "at inserted row"},
            "1:0": {"id": "new-a", "row": 1, "col": 0, "value": "unchanged", "display": "UNCHANGED"},
            "2:0": {"id": "new-b", "row": 2, "col": 0, "value": "after"},
            "3:0": {"formula": "=1+1", "value": 3, "display": "3"}
        }
    }]});
    let result = compare(&before, &after, 64 * 1024, |_| Ok(()))
        .expect("confirmed snapshots with valid row origins are comparable");
    let prefix = "/sheets/@a~1b/cells/";
    let mut changes = result.changes.iter().filter(|item| {
        item["path"]
            .as_str()
            .is_some_and(|path| path.starts_with(prefix))
    });
    assert_eq!(
        changes.next(),
        Some(&json!({
            "kind": "content", "path": "/sheets/@a~1b/cells/2:0/value",
            "beforePath": "/sheets/@a~1b/cells/1:0/value", "before": "before", "after": "after"
        }))
    );
    assert_eq!(
        changes.next().and_then(|change| change["kind"].as_str()),
        Some("added")
    );
    assert!(
        changes.next().is_none() && !result.axis_identity_fallback,
        "a shifted value and formula cache must not become separate content changes",
    );
}

#[test]
fn invalid_axis_runs_keep_coordinate_changes_and_report_fallback() {
    let before =
        json!({"kind": "workbook", "sheets": [{"id": "s", "cells": {"0:0": {"value": 1}}}]});
    let after = json!({"kind": "workbook", "sheets": [{"id": "s", "cells": {"0:0": {"value": 2}},
        "metadata": {"officeAxisIdentity": {"row": [{"origin": "original", "first": 0, "length": 1}]}}
    }]});
    let result = compare(&before, &after, 64 * 1024, |_| Ok(()))
        .expect("invalid origin data falls back to the coordinates present in the snapshot");
    assert!(
        result.axis_identity_fallback,
        "the client must be able to report degraded alignment"
    );
    assert!(
        result
            .changes
            .iter()
            .any(|change| change["path"] == "/sheets/@s/cells/0:0/value"),
        "fallback must preserve genuine cell edits"
    );
}

#[test]
fn doc_comparison_omits_editor_zoom_and_keeps_authored_style_and_text() {
    let before =
        json!({"kind":"document","blocks":[{"id":"p", "runs":[{"id":"t", "text":"before"}]}]});
    let after = json!({"kind":"document", "modified":true, "metadata":{"documentZoomRatio":1.25},
        "blocks":[{"id":"p", "runs":[{"id":"t", "text":"after", "style":{"bold":true}}]}]
    });
    let result = compare(&before, &after, 64 * 1024, |_| Ok(()))
        .expect("both document revisions should remain readable without their view flags");
    let kinds: Vec<_> = result
        .changes
        .iter()
        .filter_map(|change| change["kind"].as_str())
        .collect();
    assert_eq!(kinds, ["content", "format"]);
}

#[test]
fn cancellation_and_result_budgets_abort_before_partial_publication() {
    let before = json!({"kind": "document", "name": "before"});
    let after = json!({"kind": "document", "name": "文".repeat(40_000)});
    let cancelled = compare(&before, &after, 256 * 1024, |_| {
        Err(crate::error::ApiError::new(
            409,
            "JOB_CANCELLED",
            "fixture cancellation",
        ))
    });
    assert!(
        matches!(cancelled, Err(error) if error.code == "JOB_CANCELLED"),
        "serializing one large change needs a cancellation checkpoint"
    );
    assert!(
        matches!(compare(&before, &after, 16 * 1024, |_| Ok(())), Err(error) if error.code == "JOB_RESULT_LIMIT"),
        "oversized output must fail even when only one property changed"
    );
}
