//! Compare the authored content of two confirmed Office snapshots.

use std::collections::BTreeMap;
use std::io::Write;

use serde::Serialize;
use serde_json::{Map, Value};

use crate::error::{ApiError, Result};
use crate::sheet_axis_identity::{HistoryCellIdentity, HistorySheetAxes};

const MAX_CHANGES: usize = 100_000;
const MAX_NODES: u64 = 2_000_000;
const MAX_DEPTH: usize = 128;
const CHECK_BYTES: usize = 65_536;

pub(crate) struct HistoryComparison {
    pub(crate) changes: Vec<Value>,
    pub(crate) visited: u64,
    pub(crate) axis_identity_fallback: bool,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct Change<'value> {
    kind: &'static str,
    path: &'value str,
    #[serde(skip_serializing_if = "Option::is_none")]
    before_path: Option<&'value str>,
    #[serde(skip_serializing_if = "Option::is_none")]
    before: Option<&'value Value>,
    #[serde(skip_serializing_if = "Option::is_none")]
    after: Option<&'value Value>,
}

struct CountWriter<'checkpoint> {
    limit: usize,
    written: usize,
    next_check: usize,
    checkpoint: &'checkpoint mut dyn FnMut() -> Result<()>,
    failure: Option<ApiError>,
}

impl Write for CountWriter<'_> {
    fn write(&mut self, bytes: &[u8]) -> std::io::Result<usize> {
        let next = self.written.saturating_add(bytes.len());
        if next > self.limit {
            self.failure = Some(ApiError::new(
                413,
                "JOB_RESULT_LIMIT",
                "The difference result exceeds its byte budget.",
            ));
        } else if next >= self.next_check {
            self.next_check = next.saturating_add(CHECK_BYTES);
            self.failure = (self.checkpoint)().err();
        }
        if self.failure.is_some() {
            return Err(std::io::Error::other("Difference execution stopped."));
        }
        self.written = next;
        Ok(bytes.len())
    }

    fn flush(&mut self) -> std::io::Result<()> {
        Ok(())
    }
}

struct Comparison<'checkpoint> {
    checkpoint: &'checkpoint mut dyn FnMut(u64) -> Result<()>,
    workbook: bool,
    visited: u64,
    remaining: usize,
    changes: Vec<Value>,
    axis_identity_fallback: bool,
}

struct IndexedCell<'sheet> {
    address: &'sheet str,
    value: &'sheet Value,
}

fn child_path(path: &str, segment: &str) -> String {
    format!("{path}/{}", segment.replace('~', "~0").replace('/', "~1"))
}

fn author_path(path: &str, id: &str) -> String {
    format!("{path}/@{}", id.replace('~', "~0").replace('/', "~1"))
}

fn is_sheet_path(path: &str) -> bool {
    path.strip_prefix("/sheets/@")
        .is_some_and(|rest| !rest.contains('/'))
}

fn is_cell_path(path: &str) -> bool {
    let Some(sheet) = path.strip_prefix("/sheets/@") else {
        return false;
    };
    let Some((_, rest)) = sheet.split_once('/') else {
        return false;
    };
    rest.strip_prefix("cells/")
        .is_some_and(|address| !address.contains('/'))
}

fn format_path(path: &str) -> bool {
    path.split('/').any(|segment| {
        matches!(
            segment,
            "style"
                | "styles"
                | "authoredStyle"
                | "authoredStyleReference"
                | "clearedStyleProperties"
                | "themeStyle"
                | "defaultStyle"
                | "workbookDefaultStyle"
                | "rowStyles"
                | "columnStyles"
                | "rowStyleSpans"
                | "columnStyleSpans"
                | "rangeThemeRules"
                | "rangeThemes"
                | "textStyle"
                | "paragraphStyle"
                | "font"
                | "fontFamily"
                | "fontSize"
                | "bold"
                | "italic"
                | "underline"
                | "strike"
                | "subscript"
                | "superscript"
                | "highlight"
                | "color"
                | "fill"
                | "horizontal"
                | "vertical"
                | "alignment"
                | "lineSpacing"
                | "spacingBefore"
                | "spacingAfter"
                | "indent"
                | "firstLineIndent"
                | "hangingIndent"
                | "numberFormat"
                | "border"
                | "borders"
                | "wrap"
                | "wrapStrategy"
                | "rotation"
                | "rotationVertical"
                | "shrinkToFit"
                | "padding"
                | "margins"
        )
    })
}

fn formula(record: &Map<String, Value>) -> bool {
    record
        .get("formula")
        .and_then(Value::as_str)
        .is_some_and(|formula| !formula.is_empty())
}

impl Comparison<'_> {
    fn tick(&mut self, depth: usize) -> Result<()> {
        self.visited += 1;
        if self.visited > MAX_NODES || depth > MAX_DEPTH {
            return Err(ApiError::new(
                413,
                "JOB_DIFF_LIMIT",
                "The semantic difference exceeds its traversal budget.",
            ));
        }
        if self.visited.is_multiple_of(512) {
            (self.checkpoint)(self.visited)?;
        }
        Ok(())
    }

    fn push(
        &mut self,
        kind: &'static str,
        path: &str,
        before_path: Option<&str>,
        before: Option<&Value>,
        after: Option<&Value>,
    ) -> Result<()> {
        if self.changes.len() == MAX_CHANGES {
            return Err(ApiError::new(
                413,
                "JOB_DIFF_LIMIT",
                "The semantic difference exceeds its result count budget.",
            ));
        }
        self.tick(0)?;
        let change = Change {
            kind,
            path,
            before_path: before_path
                .filter(|&old| old != path && before.is_some() && after.is_some()),
            before,
            after,
        };
        let mut checkpoint = || (self.checkpoint)(self.visited);
        let mut writer = CountWriter {
            limit: self.remaining.saturating_sub(1),
            written: 0,
            next_check: CHECK_BYTES,
            checkpoint: &mut checkpoint,
            failure: None,
        };
        if let Err(error) = serde_json::to_writer(&mut writer, &change) {
            return Err(writer
                .failure
                .unwrap_or_else(|| ApiError::internal(error.to_string())));
        }
        self.remaining -= writer.written + 1;
        self.changes.push(serde_json::to_value(change)?);
        Ok(())
    }

    fn property(
        &mut self,
        path: &str,
        before_path: Option<&str>,
        before: Option<&Value>,
        after: Option<&Value>,
        depth: usize,
    ) -> Result<()> {
        match (before, after) {
            (Some(old), Some(new)) => self.diff(old, new, path, before_path, depth),
            (Some(old), None) => {
                let kind = if format_path(path) {
                    "format"
                } else {
                    "removed"
                };
                self.push(kind, before_path.unwrap_or(path), None, Some(old), None)
            }
            (None, Some(new)) => {
                let kind = if format_path(path) { "format" } else { "added" };
                self.push(kind, path, None, None, Some(new))
            }
            (None, None) => Ok(()),
        }
    }

    fn index_cells<'sheet>(
        &mut self,
        sheet: &'sheet Value,
    ) -> Result<Option<BTreeMap<HistoryCellIdentity<'sheet>, IndexedCell<'sheet>>>> {
        let (Some(axes), Some(cells)) = (
            HistorySheetAxes::read(sheet),
            sheet.get("cells").and_then(Value::as_object),
        ) else {
            return Ok(None);
        };
        let mut indexed = BTreeMap::new();
        for (address, value) in cells {
            self.tick(0)?;
            let Some(identity) = axes.identity(address) else {
                return Ok(None);
            };
            if indexed
                .insert(identity, IndexedCell { address, value })
                .is_some()
            {
                return Ok(None);
            }
        }
        Ok(Some(indexed))
    }

    fn align_cells(
        &mut self,
        left: &Value,
        right: &Value,
        path: &str,
        depth: usize,
    ) -> Result<bool> {
        let (Some(before), Some(after)) = (self.index_cells(left)?, self.index_cells(right)?)
        else {
            self.axis_identity_fallback = true;
            return Ok(false);
        };
        let path = format!("{path}/cells");
        for (identity, old) in &before {
            let old_path = child_path(&path, old.address);
            if let Some(new) = after.get(identity) {
                let new_path = child_path(&path, new.address);
                self.diff(old.value, new.value, &new_path, Some(&old_path), depth)?;
            } else {
                self.push("removed", &old_path, None, Some(old.value), None)?;
            }
        }
        for (identity, new) in &after {
            if !before.contains_key(identity) {
                let new_path = child_path(&path, new.address);
                self.push("added", &new_path, None, None, Some(new.value))?;
            }
        }
        Ok(true)
    }

    fn object(
        &mut self,
        left: &Value,
        right: &Value,
        before: &Map<String, Value>,
        after: &Map<String, Value>,
        path: &str,
        before_path: Option<&str>,
        depth: usize,
    ) -> Result<()> {
        let sheet = self.workbook && is_sheet_path(path);
        let cell = self.workbook && is_cell_path(path);
        let formula_cache = cell && formula(before) && formula(after);
        let different_axes = sheet
            && left.pointer("/metadata/officeAxisIdentity")
                != right.pointer("/metadata/officeAxisIdentity");
        let aligned_cells = different_axes && self.align_cells(left, right, path, depth + 2)?;
        let keys = before
            .keys()
            .chain(after.keys().filter(|key| !before.contains_key(*key)));
        for key in keys {
            let ignored = (path.is_empty()
                && (key == "modified" || self.workbook && key == "activeSheetId"))
                || (!self.workbook && path == "/metadata" && key == "documentZoomRatio")
                || (sheet && matches!(key.as_str(), "zoom" | "rowAutoHeights"))
                || (aligned_cells && key == "cells")
                || (cell
                    && matches!(
                        key.as_str(),
                        "id" | "row" | "col" | "display" | "styleMaterialized"
                    ))
                || (formula_cache
                    && matches!(key.as_str(), "value" | "cachedDataType" | "dataType"));
            if ignored {
                continue;
            }
            let next = child_path(path, key);
            let old = before_path.map(|path| child_path(path, key));
            if !self.workbook && path.is_empty() && key == "metadata" {
                let empty = Value::Object(Map::new());
                let before = before.get(key).unwrap_or(&empty);
                let after = after.get(key).unwrap_or(&empty);
                self.diff(before, after, &next, old.as_deref(), depth + 1)?;
                continue;
            }
            self.property(
                &next,
                old.as_deref(),
                before.get(key),
                after.get(key),
                depth + 1,
            )?;
        }
        Ok(())
    }

    fn authors(
        &mut self,
        before: &[Value],
        after: &[Value],
        path: &str,
        before_path: Option<&str>,
        depth: usize,
    ) -> Result<()> {
        let old = author_index(before)?;
        let new = author_index(after)?;
        let before_order: Vec<_> = before.iter().filter_map(|item| item.get("id")).collect();
        let after_order: Vec<_> = after.iter().filter_map(|item| item.get("id")).collect();
        if before_order != after_order {
            let before_order = serde_json::to_value(before_order)?;
            let after_order = serde_json::to_value(after_order)?;
            self.push(
                "order",
                path,
                before_path,
                Some(&before_order),
                Some(&after_order),
            )?;
        }
        let ids = old
            .keys()
            .chain(new.keys().filter(|id| !old.contains_key(*id)));
        for id in ids {
            let next = author_path(path, id);
            let prior = before_path.map(|path| author_path(path, id));
            self.property(
                &next,
                prior.as_deref(),
                old.get(id).copied(),
                new.get(id).copied(),
                depth + 1,
            )?;
        }
        Ok(())
    }

    fn diff(
        &mut self,
        left: &Value,
        right: &Value,
        path: &str,
        before_path: Option<&str>,
        depth: usize,
    ) -> Result<()> {
        self.tick(depth)?;
        if left == right {
            return Ok(());
        }
        match (left, right) {
            (Value::Object(before), Value::Object(after)) => {
                self.object(left, right, before, after, path, before_path, depth)
            }
            (Value::Array(before), Value::Array(after))
                if before
                    .iter()
                    .chain(after)
                    .all(|item| author_id(item).is_some()) =>
            {
                self.authors(before, after, path, before_path, depth)
            }
            _ => {
                let kind = if format_path(path) {
                    "format"
                } else {
                    "content"
                };
                self.push(kind, path, before_path, Some(left), Some(right))
            }
        }
    }
}

#[cfg(test)]
mod tests;

fn author_id(value: &Value) -> Option<&str> {
    value.get("id")?.as_str().filter(|id| !id.is_empty())
}

fn author_index(values: &[Value]) -> Result<BTreeMap<&str, &Value>> {
    let mut index = BTreeMap::new();
    for value in values {
        let id =
            author_id(value).ok_or_else(|| ApiError::invalid("An author identity is missing."))?;
        if index.insert(id, value).is_some() {
            return Err(ApiError::invalid(
                "An author array contains duplicate identities.",
            ));
        }
    }
    Ok(index)
}

/// The comparison aligns authored cells on stable axes and reports both coordinates.
pub(crate) fn compare(
    before: &Value,
    after: &Value,
    max_bytes: usize,
    mut checkpoint: impl FnMut(u64) -> Result<()>,
) -> Result<HistoryComparison> {
    let mut comparison = Comparison {
        checkpoint: &mut checkpoint,
        workbook: after.get("kind").and_then(Value::as_str) == Some("workbook"),
        visited: 1,
        remaining: max_bytes.saturating_sub(4096),
        changes: Vec::new(),
        axis_identity_fallback: false,
    };
    comparison.diff(before, after, "", None, 0)?;
    Ok(HistoryComparison {
        changes: comparison.changes,
        visited: comparison.visited,
        axis_identity_fallback: comparison.axis_identity_fallback,
    })
}
