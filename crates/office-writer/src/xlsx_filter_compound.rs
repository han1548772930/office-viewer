//! Native customFilters contain at most two predicates. Keep larger local
//! expressions in the typed extension and report the native reapply boundary.
use super::{AutoFilterInput, ConditionProjection, Criterion, SheetInput,
    condition_projection, custom, warning, values::visible_members};
use crate::{ExportError, ExportWarning};

pub(super) fn write_xml(sheet: &SheetInput, column: u32, filter: &AutoFilterInput, join: &str,
    conditions: &[Criterion], warnings: &mut Vec<ExportWarning>) -> Result<String, ExportError> {
    if !matches!(join, "and" | "or") || !(1..=2).contains(&conditions.len()) {
        return Err(ExportError::invalid("invalid AutoFilter compound condition"));
    }
    if conditions.len() == 1 { return Ok(condition_projection(sheet, column, filter, &conditions[0], warnings)?.xml()); }
    let mut predicates = String::new();
    let mut native = true;
    for condition in conditions {
        let projection = condition_projection(sheet, column, filter, condition, warnings)?;
        if matches!(condition, Criterion::Condition { operator, .. } if operator == "isBlank") {
            predicates.push_str(&custom("equal", " "));
        } else if let ConditionProjection::Custom { conditions, count: 1, .. } = projection {
            predicates.push_str(&conditions);
        } else { native = false; }
    }
    if native { return Ok(format!("<customFilters and=\"{}\">{predicates}</customFilters>", u8::from(join == "and"))); }
    warning(warnings, "AUTOFILTER_COMPOUND_SNAPSHOT", sheet, column,
        "this compound contains more than two native predicates or a dynamic error-type rule; the complete expression is retained in the project extension and current visible members are written for Office, whose later reapply may differ");
    visible_members(sheet, column, filter)
}
