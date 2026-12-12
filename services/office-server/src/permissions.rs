//! Scoped permissions are enforced against both source and candidate authors.
use crate::{
    error::{ApiError, Result},
    mutations,
    protocol::{Mutation, Path, Segment},
};
use rusqlite::{Connection, params};
use serde::{Deserialize, Serialize};
use serde_json::Value;
use std::collections::BTreeSet;
#[derive(Debug, Clone, Serialize, Deserialize, PartialEq, Eq)]
#[serde(rename_all = "camelCase")]
pub enum Action {
    View,
    Edit,
    Copy,
    Comment,
    Chat,
    Export,
    Print,
    Manage,
    Restore,
}
#[derive(Debug, Clone, Serialize, Deserialize, PartialEq, Eq)]
#[serde(
    rename_all = "camelCase",
    rename_all_fields = "camelCase",
    tag = "kind",
    deny_unknown_fields
)]
pub enum Scope {
    Unit,
    Path {
        path: Path,
    },
    Sheet {
        sheet_id: String,
    },
    Entity {
        id: String,
    },
    Range {
        sheet_id: String,
        start_row: u32,
        end_row: u32,
        start_column: u32,
        end_column: u32,
    },
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Grant {
    pub grant_id: String,
    pub user_id: String,
    pub scope: Scope,
    pub actions: Vec<Action>,
    pub deny: bool,
}
#[derive(Debug, Clone)]
pub struct Targets {
    pub paths: Vec<Path>,
    pub sheets: BTreeSet<String>,
    pub entities: BTreeSet<String>,
    pub cells: Vec<(String, u32, u32)>,
    pub comment_areas: Vec<SheetArea>,
    pub broad_sheets: BTreeSet<String>,
    pub whole: bool,
}
impl Targets {
    pub fn whole() -> Self {
        Self {
            paths: Vec::new(),
            sheets: BTreeSet::new(),
            entities: BTreeSet::new(),
            cells: Vec::new(),
            comment_areas: Vec::new(),
            broad_sheets: BTreeSet::new(),
            whole: true,
        }
    }
}
/// A merged cell uses the whole area for permissions without materializing its grid.
#[derive(Debug, Clone, PartialEq, Eq, PartialOrd, Ord)]
pub struct SheetArea {
    pub sheet: String,
    pub top: u32,
    pub left: u32,
    pub bottom: u32,
    pub right: u32,
}
impl SheetArea {
    fn from_merge(sheet: &str, range: &Value, row: u32, col: u32) -> Option<Self> {
        let coordinate = |key: &str| u32::try_from(range[key].as_u64()?).ok();
        let area = Self {
            sheet: sheet.into(),
            top: coordinate("startRow")?,
            left: coordinate("startCol")?,
            bottom: coordinate("endRow")?,
            right: coordinate("endCol")?,
        };
        (area.top <= row
            && row <= area.bottom
            && area.left <= col
            && col <= area.right
            && area.bottom < 1_048_576
            && area.right < 16_384)
            .then_some(area)
    }
}
pub fn grants(connection: &Connection, unit: &str) -> Result<Vec<Grant>> {
    let mut statement = connection.prepare(
        "SELECT grant_id,user_id,scope,actions,deny FROM grants WHERE unit_id=? ORDER BY grant_id",
    )?;
    let values = statement
        .query_map(params![unit], |row| {
            Ok((
                row.get::<_, String>(0)?,
                row.get::<_, String>(1)?,
                row.get::<_, String>(2)?,
                row.get::<_, String>(3)?,
                row.get::<_, bool>(4)?,
            ))
        })?
        .collect::<std::result::Result<Vec<_>, _>>()?;
    values
        .into_iter()
        .map(|(grant_id, user_id, scope, actions, deny)| {
            Ok(Grant {
                grant_id,
                user_id,
                scope: serde_json::from_str(&scope)?,
                actions: serde_json::from_str(&actions)?,
                deny,
            })
        })
        .collect()
}
fn intersects(scope: &Scope, targets: &Targets) -> bool {
    if targets.whole {
        return true;
    }
    match scope {
        Scope::Unit => true,
        Scope::Path { path } => targets.paths.iter().any(|candidate| {
            mutations::prefix(path, candidate) || mutations::prefix(candidate, path)
        }),
        Scope::Sheet { sheet_id } => targets.sheets.contains(sheet_id),
        Scope::Entity { id } => targets.entities.contains(id),
        Scope::Range {
            sheet_id,
            start_row,
            end_row,
            start_column,
            end_column,
        } => {
            targets.broad_sheets.contains(sheet_id)
                || targets.cells.iter().any(|(sheet, row, column)| {
                    sheet == sheet_id
                        && row >= start_row
                        && row <= end_row
                        && column >= start_column
                        && column <= end_column
                })
                || targets.comment_areas.iter().any(|area| {
                    &area.sheet == sheet_id
                        && area.top <= *end_row
                        && *start_row <= area.bottom
                        && area.left <= *end_column
                        && *start_column <= area.right
                })
        }
    }
}
fn covers(scope: &Scope, targets: &Targets) -> bool {
    if *scope == Scope::Unit {
        return true;
    }
    if targets.whole {
        return false;
    }
    match scope{
        Scope::Unit=>true,
        Scope::Path{path}=>!targets.paths.is_empty()&&targets.paths.iter().all(|target|mutations::prefix(path,target)),
        Scope::Sheet{sheet_id}=>!targets.sheets.is_empty()&&targets.sheets.iter().all(|sheet|sheet==sheet_id)&&targets.paths.iter().all(|path|path.windows(2).any(|pair|matches!((&pair[0],&pair[1]),(Segment::Key(key),Segment::Id(id))if key=="sheets"&&id==sheet_id))),
        Scope::Entity{id}=>!targets.paths.is_empty()&&targets.paths.iter().all(|path|path.iter().enumerate().any(|(index,_)|path_entity(path,index)==Some(id.as_str()))),
        Scope::Range{sheet_id,start_row,end_row,start_column,end_column}=>targets.broad_sheets.is_empty()&&!targets.cells.is_empty()&&targets.cells.iter().all(|(sheet,row,column)|sheet==sheet_id&&row>=start_row&&row<=end_row&&column>=start_column&&column<=end_column)
            && targets.comment_areas.iter().all(|area| &area.sheet == sheet_id
                && *start_row <= area.top && area.bottom <= *end_row
                && *start_column <= area.left && area.right <= *end_column),
    }
}
fn path_entity(path: &[Segment], index: usize) -> Option<&str> {
    match path.get(index)? {
        Segment::Id(id) => Some(id),
        Segment::Key(id)
            if index == 1
                && matches!(path.first(), Some(Segment::Key(root))
            if matches!(root.as_str(), "sectionHeaderFooters" | "footnotes" | "endnotes")) =>
        {
            Some(id)
        }
        _ => None,
    }
}
pub fn authorize(
    connection: &Connection,
    unit: &str,
    user: &str,
    action: Action,
    targets: &Targets,
) -> Result<()> {
    crate::store::external_access::authorize(connection, unit, user, &action)?;
    let (owner, model): (String, String) = connection
        .query_row(
            "SELECT owner_id,model FROM units WHERE unit_id=?",
            params![unit],
            |row| Ok((row.get(0)?, row.get(1)?)),
        )
        .map_err(|error| {
            if matches!(error, rusqlite::Error::QueryReturnedNoRows) {
                ApiError::not_found()
            } else {
                error.into()
            }
        })?;
    crate::model_permissions::authorize(&serde_json::from_str(&model)?, user, &action, targets)?;
    if owner == user {
        return Ok(());
    }
    let rows = grants(connection, unit)?;
    let rows = rows
        .iter()
        .filter(|grant| {
            (grant.user_id == user || grant.user_id == "*") && grant.actions.contains(&action)
        })
        .collect::<Vec<_>>();
    if rows
        .iter()
        .any(|grant| grant.deny && intersects(&grant.scope, targets))
        || !rows
            .iter()
            .any(|grant| !grant.deny && covers(&grant.scope, targets))
    {
        return Err(ApiError::forbidden());
    }
    Ok(())
}
fn collect(value: &Value, result: &mut Targets, sheet: Option<&str>) -> Result<()> {
    let mut pending = vec![(value, 0usize)];
    let mut count = 0usize;
    while let Some((value, depth)) = pending.pop() {
        count += 1;
        if count > 2_000_000 || depth > 128 {
            return Err(ApiError::new(
                413,
                "RESOURCE_LIMIT",
                "Permission traversal exceeds its node or depth budget.",
            ));
        }
        match value {
            Value::Array(items) => {
                for item in items {
                    pending.push((item, depth + 1));
                }
            }
            Value::Object(fields) => {
                for key in [
                    "id",
                    "shapeId",
                    "imageId",
                    "chartId",
                    "controlId",
                    "sectionId",
                    "noteId",
                ] {
                    if let Some(id) = fields.get(key).and_then(Value::as_str) {
                        result.entities.insert(id.into());
                    }
                }
                if let (Some(sheet), Some(row), Some(column)) = (
                    sheet,
                    fields.get("row").and_then(Value::as_u64),
                    fields.get("col").and_then(Value::as_u64),
                ) {
                    if let (Ok(row), Ok(column)) = (u32::try_from(row), u32::try_from(column)) {
                        result.cells.push((sheet.into(), row, column));
                    }
                }
                for value in fields.values() {
                    pending.push((value, depth + 1));
                }
            }
            _ => {}
        }
    }
    Ok(())
}
pub fn targets(before: &Value, after: &Value, changes: &[Mutation]) -> Result<Targets> {
    let paths = changes
        .iter()
        .flat_map(mutations::permission_paths)
        .collect::<Vec<_>>();
    targets_for_paths(before, after, &paths)
}
pub fn authorize_mutations(
    connection: &Connection,
    unit: &str,
    user: &str,
    action: Action,
    before: &Value,
    after: &Value,
    changes: &[Mutation],
) -> Result<()> {
    let pdf = action == Action::Edit && before["kind"] == "pdf";
    if pdf && before["source"] != after["source"] {
        // Replacing the native stream can change any page, field or object.
        authorize(connection, unit, user, action.clone(), &Targets::whole())?;
    }
    let sheet_comments = action == Action::Edit && before["kind"] == "workbook";
    if sheet_comments
        && before["nativeProtection"]["flags"]["revisions"] == true
        && before["metadata"]["nativeWorkbookRevisions"]
            != after["metadata"]["nativeWorkbookRevisions"]
    {
        return Err(ApiError::forbidden());
    }
    let comment_grants = if sheet_comments
        && changes
            .iter()
            .any(crate::sheet_thread_contract::writes_comment_content)
    {
        grants(connection, unit)?
            .into_iter()
            .filter(|grant| {
                (grant.user_id == user || grant.user_id == "*")
                    && grant.actions.contains(&Action::Comment)
            })
            .collect::<Vec<_>>()
    } else {
        Vec::new()
    };
    let check_stack = |path: &[Segment], target: &Targets| -> Result<()> {
        use crate::pdf_model::ProjectionOwner;
        let owner = crate::pdf_model::stack_projection_owner(before, after, path);
        if owner != Some(ProjectionOwner::Content) {
            authorize(connection, unit, user, Action::Comment, target)?;
        }
        if owner != Some(ProjectionOwner::Annotation) {
            authorize(connection, unit, user, Action::Edit, target)?;
        }
        Ok(())
    };
    let mut pdf_page_replacement = false;
    for change in changes {
        let direct = sheet_comments && crate::sheet_thread_contract::direct_comment(change);
        let writes_comment =
            sheet_comments && crate::sheet_thread_contract::writes_comment_content(change);
        for path in mutations::permission_paths(change) {
            let target = targets_for_paths(before, after, &[path])?;
            let path = &target.paths[0];
            if pdf && crate::pdf_model::element_stack_path(path) {
                check_stack(path, &target)?;
                continue;
            }
            if pdf && crate::pdf_model::annotation_path(path) {
                authorize(connection, unit, user, Action::Comment, &target)?;
                continue;
            }
            pdf_page_replacement |= pdf && crate::pdf_model::changes_page_owner(path);
            let denied = writes_comment
                && comment_grants
                    .iter()
                    .any(|grant| grant.deny && intersects(&grant.scope, &target));
            let explicit = direct
                && comment_grants
                    .iter()
                    .any(|grant| !grant.deny && covers(&grant.scope, &target));
            if denied || explicit {
                // Check the Comment rule even inside a mixed edit transaction.
                authorize(connection, unit, user, Action::Comment, &target)?;
            }
            if !direct || !explicit {
                // ONLYOFFICE defaults to Edit when Comment is not configured for this target.
                authorize(connection, unit, user, action.clone(), &target)?;
            } else {
                // Independent Comment never bypasses authored cell/range rights.
                crate::model_permissions::authorize(before, user, &Action::Edit, &target)?;
                crate::model_permissions::authorize(after, user, &Action::Edit, &target)?;
                crate::sheet_thread_contract::assert_comment_author(before, after, change, user)?;
            }
            if direct
                && [before, after].into_iter().any(|model| {
                    model["sheets"]
                        .as_array()
                        .into_iter()
                        .flatten()
                        .any(|sheet| {
                            sheet["id"]
                                .as_str()
                                .is_some_and(|id| target.sheets.contains(id))
                                && sheet["nativeProtection"]["flags"]["sheet"] == true
                                && sheet["nativeProtection"]["flags"]["objects"] == true
                        })
                })
            {
                return Err(ApiError::forbidden());
            }
        }
    }
    if pdf_page_replacement {
        for path in crate::pdf_model::replaced_annotations(before, after) {
            let target = targets_for_paths(before, after, std::slice::from_ref(&path))?;
            if crate::pdf_model::element_stack_path(&path) {
                check_stack(&path, &target)?;
            } else {
                authorize(connection, unit, user, Action::Comment, &target)?;
            }
        }
    }
    Ok(())
}
fn targets_for_paths(before: &Value, after: &Value, paths: &[Path]) -> Result<Targets> {
    let mut result = Targets {
        paths: Vec::new(),
        sheets: BTreeSet::new(),
        entities: BTreeSet::new(),
        cells: Vec::new(),
        comment_areas: Vec::new(),
        broad_sheets: BTreeSet::new(),
        whole: false,
    };
    for path in paths {
        result.paths.push(path.clone());
        let mut sheet = None;
        let mut cell = None;
        let mut anchored_thread = false;
        for (index, segment) in path.iter().enumerate() {
            if let Some(id) = path_entity(path, index) {
                result.entities.insert(id.to_owned());
            }
            if let Segment::Id(id) = segment {
                if index > 0 && matches!(&path[index-1],Segment::Key(key)if key=="sheets") {
                    sheet = Some(id.clone());
                    result.sheets.insert(id.clone());
                }
            }
            for model in [before, after] {
                if let Ok(owner) = mutations::read(model, &path[..=index]) {
                    if let Some(id) = owner.get("id").and_then(Value::as_str) {
                        result.entities.insert(id.into());
                        if index > 0 && matches!(&path[index-1],Segment::Key(key)if key=="sheets") {
                            sheet = Some(id.into());
                            result.sheets.insert(id.into());
                        }
                    }
                    for field in ["sheetId", "hostSheetId"] {
                        if let Some(owner_sheet) = owner.get(field).and_then(Value::as_str) {
                            result.sheets.insert(owner_sheet.into());
                            result.broad_sheets.insert(owner_sheet.into());
                        }
                    }
                }
            }
            if index > 0
                && matches!(&path[index-1], Segment::Key(key) if key == "cellThreads")
                && matches!(segment, Segment::Id(_) | Segment::Index(_))
                && let Some(sheet) = &sheet
            {
                for model in [before, after] {
                    if let Ok(owner) = mutations::read(model, &path[..=index])
                        && let Some((row, column)) = owner
                            .get("row")
                            .and_then(Value::as_u64)
                            .zip(owner.get("col").and_then(Value::as_u64))
                        && row < 1_048_576
                        && column < 16_384
                    {
                        let (row, column) = (row as u32, column as u32);
                        result.cells.push((sheet.clone(), row, column));
                        if let Ok(owner_sheet) = mutations::read(model, &path[..index - 1]) {
                            let ranges =
                                owner_sheet["mergedRanges"].as_array().into_iter().flatten();
                            result.comment_areas.extend(ranges.filter_map(|range| {
                                SheetArea::from_merge(sheet, range, row, column)
                            }));
                        }
                        anchored_thread = true;
                    }
                }
            }
            if index > 0 && matches!(&path[index-1],Segment::Key(key)if key=="cells") {
                if let (Segment::Key(key), Some(sheet)) = (segment, &sheet) {
                    if let Some((row, column)) = key.split_once(':').and_then(|(row, column)| {
                        Some((row.parse::<u32>().ok()?, column.parse::<u32>().ok()?))
                    }) {
                        cell = Some((sheet.clone(), row, column));
                    }
                }
            }
        }
        if let Some(cell) = cell {
            result.cells.push(cell);
        } else if !anchored_thread && let Some(sheet) = &sheet {
            result.broad_sheets.insert(sheet.clone());
        }
        for model in [before, after] {
            if let Ok(value) = mutations::read(model, &path) {
                collect(value, &mut result, sheet.as_deref())?;
            }
        }
        if path.len() == 1 {
            result.whole = true;
        }
    }
    result.cells.sort();
    result.cells.dedup();
    result.comment_areas.sort();
    result.comment_areas.dedup();
    Ok(result)
}
