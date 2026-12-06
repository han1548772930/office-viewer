//! Preserve independent review records during structural and text replay.

use std::collections::HashSet;

use serde_json::Value;

use crate::error::{ApiError, Result};
use crate::protocol::{Mutation, Path, Segment};

use super::key;
use super::path;

fn revision_root(path: &[Segment]) -> bool {
    key(path.first()) == Some("metadata") && key(path.get(1)) == Some("documentRevisions")
}

fn collection(path: &[Segment]) -> bool {
    revision_root(path)
        && matches!(
            key(path.get(2)),
            Some(
                "changes"
                    | "paragraphs"
                    | "paragraphFormats"
                    | "tableRows"
                    | "tableDeletions"
                    | "tableFormats"
                    | "notes"
                    | "noteDeletions"
                    | "noteMoves"
                    | "bodyMarkers"
                    | "unresolved"
            )
        )
}

fn targets(mutation: &Mutation) -> Vec<Path> {
    match mutation {
        Mutation::Move {
            path,
            from_path,
            id,
            ..
        } => {
            let mut source = from_path.as_ref().unwrap_or(path).clone();
            let mut target = path.clone();
            source.push(Segment::Id(id.clone()));
            target.push(Segment::Id(id.clone()));
            vec![source, target]
        }
        Mutation::Insert { path, value, .. } => {
            let mut target = path.clone();
            if let Some(id) = value["id"].as_str() {
                target.push(Segment::Id(id.into()));
            }
            vec![target]
        }
        _ => vec![path(mutation).clone()],
    }
}

fn content_targets(mutations: &[Mutation]) -> Vec<Path> {
    mutations
        .iter()
        .flat_map(targets)
        .filter_map(|mut path| {
            if !matches!(
                key(path.first()),
                Some("blocks" | "sectionHeaderFooters" | "footnotes" | "endnotes")
            ) {
                return None;
            }
            if let Some(index) = path.iter().position(|part| key(Some(part)) == Some("runs")) {
                path.truncate(index);
            }
            Some(path)
        })
        .collect()
}

fn removed_rows(mutations: &[Mutation]) -> HashSet<(&str, &str)> {
    mutations
        .iter()
        .filter_map(|mutation| {
            let Mutation::Remove { path, .. } = mutation else {
                return None;
            };
            let suffix = path.get(path.len().checked_sub(5)?..)?;
            let [
                Segment::Id(table),
                Segment::Key(metadata),
                Segment::Key(grid),
                Segment::Key(rows),
                Segment::Id(row),
            ] = suffix
            else {
                return None;
            };
            (metadata == "metadata" && grid == "table" && rows == "rows")
                .then_some((table.as_str(), row.as_str()))
        })
        .collect()
}

fn loses_archive_boundary(mutations: &[Mutation], removed: &HashSet<(&str, &str)>) -> bool {
    if removed.is_empty() {
        return false;
    }
    let references_removed = |value: &Value| {
        value["kind"] == "deletion"
            && value["tableId"]
                .as_str()
                .zip(value["beforeRowId"].as_str())
                .is_some_and(|pair| removed.contains(&pair))
    };
    mutations.iter().any(|mutation| {
        let (Mutation::Set { path, value } | Mutation::Insert { path, value, .. }) = mutation
        else {
            return false;
        };
        collection(path)
            && key(path.get(2)) == Some("tableRows")
            && value.as_array().map_or_else(
                || references_removed(value),
                |values| values.iter().any(&references_removed),
            )
    })
}

fn overlaps(left: &[Path], right: &[Path]) -> bool {
    left.iter().any(|left| {
        right
            .iter()
            .any(|right| left.starts_with(right) || right.starts_with(left))
    })
}

pub(super) fn assert_replay(incoming: &[Mutation], remote: &[Mutation]) -> Result<()> {
    if incoming == remote
        || !incoming
            .iter()
            .chain(remote)
            .any(|mutation| revision_root(path(mutation)))
    {
        return Ok(());
    }
    // Run-local rebasing does not have the paragraph-global UTF-16 spans
    // required to move an independently authored review record.
    if overlaps(&content_targets(incoming), &content_targets(remote)) {
        return Err(ApiError::conflict(
            "Concurrent edits overlap the same tracked paragraph or table row.",
        ));
    }
    if loses_archive_boundary(incoming, &removed_rows(remote))
        || loses_archive_boundary(remote, &removed_rows(incoming))
    {
        return Err(ApiError::conflict(
            "Concurrent row removal changes the boundary of an archived table row.",
        ));
    }
    let changes = |mutations: &[Mutation]| {
        mutations
            .iter()
            .flat_map(targets)
            .filter(|path| collection(path) && matches!(path.get(3), Some(Segment::Id(_))))
            .collect::<Vec<_>>()
    };
    if overlaps(&changes(incoming), &changes(remote)) {
        return Err(ApiError::conflict(
            "The same document revision has concurrent review changes.",
        ));
    }
    Ok(())
}

fn owners(value: &Value) -> Option<(&[Value], HashSet<&str>)> {
    let rows = value.as_array()?;
    let mut ids = HashSet::with_capacity(rows.len());
    for value in rows {
        let id = value["id"].as_str().filter(|id| !id.is_empty())?;
        if !ids.insert(id) {
            return None;
        }
    }
    Some((rows, ids))
}

pub(super) fn merge_created_collection(
    incoming: &Mutation,
    remote: &Mutation,
    local_later: bool,
) -> Result<Option<Vec<Mutation>>> {
    let (
        Mutation::Set { path, value },
        Mutation::Set {
            path: remote_path,
            value: remote_value,
        },
    ) = (incoming, remote)
    else {
        return Ok(None);
    };
    if path.len() != 3 || !collection(path) || path != remote_path {
        return Ok(None);
    }
    let (Some((local, local_ids)), Some((confirmed, confirmed_ids))) =
        (owners(value), owners(remote_value))
    else {
        return Ok(None);
    };
    if value == remote_value {
        return Ok(Some(Vec::new()));
    }
    if !local_ids.is_disjoint(&confirmed_ids) {
        return Err(ApiError::conflict(
            "Concurrent creation of document revisions contains a duplicate identity.",
        ));
    }
    let before_id = if local_later {
        None
    } else {
        confirmed
            .first()
            .and_then(|value| value["id"].as_str())
            .map(str::to_owned)
    };
    let out = local
        .iter()
        .map(|value| Mutation::Insert {
            path: path.clone(),
            before_id: before_id.clone(),
            value: value.clone(),
        })
        .collect();
    Ok(Some(out))
}
