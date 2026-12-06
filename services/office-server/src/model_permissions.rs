//! Authored Office permissions are an additional constraint, never a substitute
//! for the server ACL. Whole-snapshot reads fail closed for a hidden subrange.
use crate::{
    error::{ApiError, Result},
    permissions::{Action, Targets},
};
use serde_json::Value;
use std::collections::BTreeMap;

fn member(value: &Value, user: &str) -> bool {
    value.as_array().is_some_and(|values| {
        values
            .iter()
            .any(|value| value.as_str().is_some_and(|id| id == user || id == "*"))
    })
}
fn sheet_allowed(rule: &Value, user: &str) -> bool {
    rule.get("ownerUserId").and_then(Value::as_str) == Some(user)
        || (rule.get("editState").and_then(Value::as_str) == Some("designedUserCanEdit")
            && member(&rule["allowedUserIds"], user))
}
pub fn authorize(model: &Value, user: &str, action: &Action, targets: &Targets) -> Result<()> {
    if matches!(action, Action::Manage | Action::Restore) {
        return Ok(());
    }
    if model.get("kind").and_then(Value::as_str) == Some("workbook") {
        for sheet in model
            .get("sheets")
            .and_then(Value::as_array)
            .into_iter()
            .flatten()
        {
            let Some(sheet_id) = sheet.get("id").and_then(Value::as_str) else {
                continue;
            };
            let broad = targets.whole || targets.broad_sheets.contains(sheet_id);
            let addressed = broad || targets.sheets.contains(sheet_id);
            if !addressed {
                continue;
            }
            if let Some(rule) = sheet
                .get("worksheetProtection")
                .filter(|value| value.is_object())
            {
                if !sheet_allowed(rule, user)
                    && (matches!(action, Action::Edit)
                        || rule.get("viewState").and_then(Value::as_str)
                            == Some("noOneElseCanView"))
                {
                    return Err(ApiError::forbidden().detail(
                        serde_json::json!({"source":"worksheetProtection","sheetId":sheet_id}),
                    ));
                }
            }
            for rule in sheet
                .get("rangeProtectionRules")
                .and_then(Value::as_array)
                .into_iter()
                .flatten()
            {
                let intersects = broad
                    || rule
                        .get("ranges")
                        .and_then(Value::as_array)
                        .into_iter()
                        .flatten()
                        .any(|range| {
                            targets.comment_areas.iter().any(|area| {
                                area.sheet == sheet_id
                                    && u64::from(area.top)
                                        <= range["endRow"].as_u64().unwrap_or(u64::MAX)
                                    && range["startRow"].as_u64().unwrap_or(0)
                                        <= u64::from(area.bottom)
                                    && u64::from(area.left)
                                        <= range["endCol"].as_u64().unwrap_or(u64::MAX)
                                    && range["startCol"].as_u64().unwrap_or(0)
                                        <= u64::from(area.right)
                            }) || targets.cells.iter().any(|(sheet, row, column)| {
                                sheet == sheet_id
                                    && u64::from(*row) >= range["startRow"].as_u64().unwrap_or(0)
                                    && u64::from(*row)
                                        <= range["endRow"].as_u64().unwrap_or(u64::MAX)
                                    && u64::from(*column) >= range["startCol"].as_u64().unwrap_or(0)
                                    && u64::from(*column)
                                        <= range["endCol"].as_u64().unwrap_or(u64::MAX)
                            })
                        });
                if intersects
                    && !sheet_allowed(rule, user)
                    && (matches!(action, Action::Edit)
                        || rule.get("viewState").and_then(Value::as_str)
                            == Some("noOneElseCanView"))
                {
                    return Err(ApiError::forbidden().detail(serde_json::json!({"source":"rangeProtectionRules","sheetId":sheet_id,"ruleId":rule.get("id")})));
                }
            }
        }
    } else if model.get("kind").and_then(Value::as_str) == Some("document") {
        if matches!(action, Action::Comment) {
            crate::document_protection::authorize_comment(model)?;
        }
        let name = match action {
            Action::View => "view",
            Action::Edit => "edit",
            Action::Copy => "copy",
            Action::Comment => "comment",
            Action::Export => "export",
            Action::Print => "print",
            _ => return Ok(()),
        };
        for rule in model
            .get("permissionRules")
            .and_then(Value::as_array)
            .into_iter()
            .flatten()
        {
            if rule.get("action").and_then(Value::as_str) != Some(name)
                || rule.get("effect").and_then(Value::as_str) != Some("deny")
            {
                continue;
            }
            let users = &rule["userIds"];
            if users.as_array().is_some_and(|users| !users.is_empty()) && !member(users, user) {
                continue;
            }
            let scope = rule.get("scope").and_then(Value::as_str);
            let target = rule.get("targetId").and_then(Value::as_str);
            if scope == Some("document")
                || targets.whole
                || target.is_some_and(|target| targets.entities.contains(target))
            {
                return Err(ApiError::forbidden().detail(
                    serde_json::json!({"source":"permissionRules","ruleId":rule.get("id")}),
                ));
            }
        }
    }
    Ok(())
}
/// Compare policy ownership across complete subtrees, so setting a parent does
/// not bypass Manage by erasing a nested range/story rule.
pub fn security_state(model: &Value) -> Result<BTreeMap<String, Value>> {
    let mut result = BTreeMap::new();
    let mut pending = vec![(model, String::new(), 0usize)];
    let mut visited = 0usize;
    while let Some((value, path, depth)) = pending.pop() {
        visited += 1;
        if depth > 128 || visited > 2_000_000 {
            return Err(ApiError::new(
                413,
                "RESOURCE_LIMIT",
                "Policy traversal exceeded its structural budget.",
            ));
        }
        match value {
            Value::Object(fields) => {
                for (key, value) in fields {
                    let nested = format!("{path}/{}", key.replace('~', "~0").replace('/', "~1"));
                    if matches!(
                        key.as_str(),
                        "permissionRules" | "worksheetProtection" | "rangeProtectionRules"
                    ) {
                        result.insert(nested, value.clone());
                    } else {
                        pending.push((value, nested, depth + 1));
                    }
                }
            }
            Value::Array(values) => {
                for (index, value) in values.iter().enumerate() {
                    let segment = value
                        .get("id")
                        .and_then(Value::as_str)
                        .map(|id| format!("@{id}"))
                        .unwrap_or_else(|| index.to_string());
                    pending.push((value, format!("{path}/{segment}"), depth + 1));
                }
            }
            _ => {}
        }
    }
    Ok(result)
}
/// A permission administrator may restore authored policies without gaining
/// access to hidden content. Compare every author field before and after rebase;
/// a replacement of a parent subtree must preserve its non-policy descendants.
pub(crate) fn content_unchanged_except_permissions(before: &Value, after: &Value) -> Result<bool> {
    let policy_field = |key: &str| {
        matches!(
            key,
            "permissionRules" | "worksheetProtection" | "rangeProtectionRules"
        )
    };
    let mut pending = vec![(before, after, 0usize)];
    let mut visited = 0usize;
    while let Some((before, after, depth)) = pending.pop() {
        visited += 1;
        if depth > 128 || visited > 2_000_000 {
            return Err(ApiError::new(
                413,
                "RESOURCE_LIMIT",
                "Policy comparison exceeded its structural budget.",
            ));
        }
        match (before, after) {
            (Value::Object(before), Value::Object(after)) => {
                if before.keys().filter(|key| !policy_field(key)).count()
                    != after.keys().filter(|key| !policy_field(key)).count()
                {
                    return Ok(false);
                }
                for (key, value) in before {
                    if policy_field(key) {
                        continue;
                    }
                    let Some(candidate) = after.get(key) else {
                        return Ok(false);
                    };
                    pending.push((value, candidate, depth + 1));
                }
            }
            (Value::Array(before), Value::Array(after)) => {
                if before.len() != after.len() {
                    return Ok(false);
                }
                for (value, candidate) in before.iter().zip(after) {
                    pending.push((value, candidate, depth + 1));
                }
            }
            _ if before != after => return Ok(false),
            _ => {}
        }
    }
    Ok(true)
}
fn authors<'a>(
    model: &'a Value,
    wanted: &std::collections::BTreeSet<String>,
) -> Result<BTreeMap<String, &'a Value>> {
    let mut result = BTreeMap::new();
    let mut pending = vec![(model, 0usize)];
    let mut visited = 0usize;
    while let Some((value, depth)) = pending.pop() {
        visited += 1;
        if depth > 128 || visited > 2_000_000 {
            return Err(ApiError::new(
                413,
                "RESOURCE_LIMIT",
                "Locked author traversal exceeded its structural budget.",
            ));
        }
        match value {
            Value::Object(fields) => {
                if let Some(id) = fields
                    .get("id")
                    .and_then(Value::as_str)
                    .filter(|id| wanted.contains(*id))
                {
                    result.insert(id.into(), value);
                }
                for (key, value) in fields {
                    if key != "metadata" {
                        pending.push((value, depth + 1));
                    }
                }
            }
            Value::Array(items) => {
                for value in items {
                    pending.push((value, depth + 1));
                }
            }
            _ => {}
        }
    }
    Ok(result)
}
pub fn locked_content_changed(before: &Value, after: &Value) -> Result<bool> {
    if before.get("kind").and_then(Value::as_str) != Some("document") {
        return Ok(false);
    }
    let mut locked = Vec::new();
    for control in before
        .get("contentControls")
        .and_then(Value::as_array)
        .into_iter()
        .flatten()
    {
        let lock = control
            .get("lock")
            .and_then(Value::as_str)
            .unwrap_or("unlocked");
        if matches!(lock, "sdtContentLocked" | "sdtLocked" | "controlLocked") {
            let current = after
                .get("contentControls")
                .and_then(Value::as_array)
                .and_then(|items| {
                    items
                        .iter()
                        .find(|item| item.get("id") == control.get("id"))
                });
            if current.is_none() {
                return Ok(true);
            }
        }
        if matches!(lock, "contentLocked" | "sdtContentLocked") {
            if let Some(block) = control.get("blockId").and_then(Value::as_str) {
                locked.push(block.to_owned());
            }
            for block in control
                .get("blockRange")
                .and_then(|range| range.get("blockIds"))
                .and_then(Value::as_array)
                .into_iter()
                .flatten()
            {
                if let Some(id) = block.as_str() {
                    locked.push(id.to_owned());
                }
            }
            if let Some(table) = control
                .get("tableRowRange")
                .and_then(|range| range.get("tableId"))
                .and_then(Value::as_str)
            {
                locked.push(table.to_owned());
            }
        }
    }
    if locked.is_empty() {
        return Ok(false);
    }
    let wanted = locked.iter().cloned().collect();
    let (old, new) = (authors(before, &wanted)?, authors(after, &wanted)?);
    Ok(locked.iter().any(|id| old.get(id) != new.get(id)))
}
