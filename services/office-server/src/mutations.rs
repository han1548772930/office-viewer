//! Versioned, deterministic mutations over stable author identities. Array
//! objects are addressed by ID; UTF-16 positions never split a scalar value.
use crate::{
    error::{ApiError, Result},
    protocol::{Mutation, Path, Segment},
};
use serde_json::{Value, json};

#[path = "document_revision_replay.rs"]
mod document_revision_replay;

pub fn prefix(left: &Path, right: &Path) -> bool {
    left.len() <= right.len() && left.iter().zip(right).all(|(left, right)| left == right)
}
pub fn path(mutation: &Mutation) -> &Path {
    match mutation {
        Mutation::Set { path, .. }
        | Mutation::Remove { path, .. }
        | Mutation::Insert { path, .. }
        | Mutation::Move { path, .. }
        | Mutation::Text { path, .. } => path,
    }
}

fn key(segment: Option<&Segment>) -> Option<&str> {
    match segment {
        Some(Segment::Key(key)) => Some(key),
        _ => None,
    }
}

fn drawing_owner_length(path: &Path) -> usize {
    let start =
        if key(path.first()) == Some("sheets") && matches!(path.get(1), Some(Segment::Id(_))) {
            2
        } else {
            0
        };
    match key(path.get(start)) {
        Some("shapes" | "images" | "charts" | "slicers" | "timelines")
            if matches!(path.get(start + 1), Some(Segment::Id(_))) =>
        {
            start + 2
        }
        Some("drawingState")
            if key(path.get(start + 1)) == Some("groups")
                && matches!(path.get(start + 2), Some(Segment::Id(_))) =>
        {
            start + 3
        }
        _ => 0,
    }
}

fn opaque_sync_string(path: &Path) -> bool {
    if path.iter().any(|part| {
        matches!(
            key(Some(part)),
            Some("officeNativeEmbeddedSource" | "officeOleAttachment" | "officeOleAttachments")
        )
    }) {
        return true;
    }
    let owner = drawing_owner_length(path);
    owner > 0
        && match key(path.get(owner)) {
            None | Some("name" | "description" | "text") => false,
            Some("shapeData") if key(path.last()) == Some("text") => false,
            Some(_) => true,
        }
}

fn attachment_owner_length(path: &Path) -> Option<usize> {
    path.iter().enumerate().skip(1).find_map(|(index, part)| {
        let field = path.get(index + 1);
        if key(path.get(index - 1)) != Some("metadata") {
            return None;
        }
        match key(Some(part)) {
            Some("officeNativeEmbeddedSource")
                if field.is_none()
                    || matches!(
                        key(field),
                        Some("packageFileIds" | "legacyPackageFileIds" | "package")
                    ) =>
            {
                Some(index)
            }
            Some("officeOleAttachment")
                if field.is_none() || key(field) == Some("attachmentId") =>
            {
                Some(index)
            }
            _ => None,
        }
    })
}

fn overlapping_drawing_edits(left: &Path, right: &Path) -> bool {
    let owner = drawing_owner_length(left);
    let placement = |part| {
        matches!(
            key(part),
            Some(
                "geometry"
                    | "placement"
                    | "frame"
                    | "officeShapeTransform"
                    | "anchor"
                    | "endAnchor"
                    | "transform"
            )
        )
    };
    if owner > 0
        && placement(left.get(owner))
        && placement(right.get(owner))
        && owner == drawing_owner_length(right)
        && left[..owner] == right[..owner]
    {
        return true;
    }
    attachment_owner_length(left).is_some_and(|length| {
        attachment_owner_length(right) == Some(length) && left[..length] == right[..length]
    })
}

pub fn permission_paths(mutation: &Mutation) -> Vec<Path> {
    match mutation {
        Mutation::Move { path, id, .. } => {
            let mut target = path.clone();
            target.push(Segment::Id(id.clone()));
            vec![
                crate::structural_mutations::source(mutation).unwrap_or_default(),
                target,
            ]
        }
        Mutation::Insert { path, value, .. }
            if value.get("id").and_then(Value::as_str).is_some() =>
        {
            let mut target = path.clone();
            target.push(Segment::Id(
                value
                    .get("id")
                    .and_then(Value::as_str)
                    .unwrap_or_default()
                    .into(),
            ));
            vec![target]
        }
        _ => vec![path(mutation).clone()],
    }
}
pub fn prepare(value: &Value, mutation: &mut Mutation) -> Result<()> {
    let (owner, id, next) = match mutation {
        Mutation::Remove { path, next_id } => match path.split_last() {
            Some((Segment::Id(id), owner)) => (owner, id, next_id),
            _ => return Ok(()),
        },
        Mutation::Move {
            path,
            from_path,
            id,
            next_id,
            ..
        } => (from_path.as_ref().unwrap_or(path).as_slice(), &*id, next_id),
        _ => return Ok(()),
    };
    let items = read(value, owner)?
        .as_array()
        .ok_or_else(|| ApiError::invalid("An author movement needs a source collection."))?;
    let index = identity_index(items, id)?;
    *next = items
        .get(index + 1)
        .and_then(|value| value.get("id"))
        .and_then(Value::as_str)
        .map(str::to_owned);
    Ok(())
}
fn identity_index(items: &[Value], id: &str) -> Result<usize> {
    let mut matches = items
        .iter()
        .enumerate()
        .filter(|(_, item)| item.get("id").and_then(Value::as_str) == Some(id));
    let index = matches
        .next()
        .map(|(index, _)| index)
        .ok_or_else(ApiError::not_found)?;
    if matches.next().is_some() {
        return Err(ApiError::invalid(
            "The requested author identity is ambiguous.",
        ));
    }
    Ok(index)
}
pub fn read<'a>(value: &'a Value, path: &[Segment]) -> Result<&'a Value> {
    let mut current = value;
    for segment in path {
        current = match segment {
            Segment::Key(key) => current.get(key).ok_or_else(ApiError::not_found)?,
            Segment::Index(index) => current.get(index).ok_or_else(ApiError::not_found)?,
            Segment::Id(id) => {
                let items = current.as_array().ok_or_else(ApiError::not_found)?;
                &items[identity_index(items, id)?]
            }
        };
    }
    Ok(current)
}
fn read_mut<'a>(value: &'a mut Value, path: &[Segment]) -> Result<&'a mut Value> {
    let Some((head, tail)) = path.split_first() else {
        return Ok(value);
    };
    let next = match head {
        Segment::Key(key) => value.get_mut(key).ok_or_else(ApiError::not_found)?,
        Segment::Index(index) => value.get_mut(index).ok_or_else(ApiError::not_found)?,
        Segment::Id(id) => {
            let items = value.as_array_mut().ok_or_else(ApiError::not_found)?;
            let index = identity_index(items, id)?;
            &mut items[index]
        }
    };
    read_mut(next, tail)
}
fn utf16_byte(value: &str, offset: usize) -> Result<usize> {
    let mut units = 0;
    for (index, ch) in value.char_indices() {
        if units == offset {
            return Ok(index);
        }
        units += ch.len_utf16();
        if units > offset {
            return Err(ApiError::invalid(
                "A text offset splits a UTF-16 surrogate pair.",
            ));
        }
    }
    if units == offset {
        Ok(value.len())
    } else {
        Err(ApiError::invalid(
            "Text offset is outside its current author.",
        ))
    }
}
pub fn apply(value: &mut Value, mutation: &Mutation) -> Result<()> {
    let target = path(mutation);
    if target.is_empty() || target.len() > 128 {
        return Err(ApiError::invalid("A mutation needs a bounded author path."));
    }
    for segment in target {
        if let Segment::Key(key) | Segment::Id(key) = segment {
            if key.is_empty()
                || key.len() > 4096
                || matches!(key.as_str(), "__proto__" | "constructor" | "prototype")
            {
                return Err(ApiError::invalid(
                    "A mutation path contains an invalid property or identity.",
                ));
            }
        }
    }
    if target
        .iter()
        .any(|segment| matches!(segment, Segment::Index(_)))
    {
        return Err(ApiError::new(
            409,
            "POSITIONAL_MUTATION_UNSUPPORTED",
            "Mutable author arrays must use stable ID segments; positional edits need a confirmed field replacement.",
        ));
    }
    if matches!(target.first(),Some(Segment::Key(key))if key=="id"||key=="kind") {
        return Err(ApiError::invalid(
            "Unit identity cannot be changed by a content mutation.",
        ));
    }
    match mutation {
        Mutation::Set { path, value: next } => {
            let (parent, last) = path.split_at(path.len() - 1);
            let owner = read_mut(value, parent)?;
            match &last[0] {
                Segment::Key(key) => {
                    owner
                        .as_object_mut()
                        .ok_or_else(|| ApiError::invalid("Set property has no object owner."))?
                        .insert(key.clone(), next.clone());
                }
                Segment::Index(index) => {
                    let slot = owner
                        .as_array_mut()
                        .and_then(|items| items.get_mut(*index))
                        .ok_or_else(ApiError::not_found)?;
                    *slot = next.clone();
                }
                Segment::Id(id) => {
                    if next.get("id").and_then(Value::as_str) != Some(id) {
                        return Err(ApiError::invalid(
                            "An object replacement cannot change its identity.",
                        ));
                    }
                    *read_mut(owner, last)? = next.clone();
                }
            }
        }
        Mutation::Remove { path, .. } => {
            let (parent, last) = path.split_at(path.len() - 1);
            let owner = read_mut(value, parent)?;
            match &last[0] {
                Segment::Key(key) => {
                    owner
                        .as_object_mut()
                        .ok_or_else(|| ApiError::invalid("Remove property has no object owner."))?
                        .remove(key);
                }
                Segment::Index(index) => {
                    let items = owner
                        .as_array_mut()
                        .ok_or_else(|| ApiError::invalid("Remove index has no array owner."))?;
                    if *index >= items.len() {
                        return Err(ApiError::not_found());
                    }
                    items.remove(*index);
                }
                Segment::Id(id) => {
                    let items = owner
                        .as_array_mut()
                        .ok_or_else(|| ApiError::invalid("Remove identity has no array owner."))?;
                    let index = identity_index(items, id)?;
                    items.remove(index);
                }
            }
        }
        Mutation::Insert {
            path,
            before_id,
            value: next,
        } => {
            let items = read_mut(value, path)?
                .as_array_mut()
                .ok_or_else(|| ApiError::invalid("Insert needs an author array."))?;
            let id = next
                .get("id")
                .and_then(Value::as_str)
                .filter(|id| !id.is_empty())
                .ok_or_else(|| ApiError::invalid("Inserted objects need a stable identity."))?;
            if items
                .iter()
                .any(|item| item.get("id").and_then(Value::as_str) == Some(id))
            {
                return Err(ApiError::conflict("The inserted identity already exists."));
            }
            let index = match before_id {
                Some(before) => items
                    .iter()
                    .position(|item| item.get("id").and_then(Value::as_str) == Some(before))
                    .ok_or_else(|| {
                        ApiError::conflict("The insertion neighbour no longer exists.")
                    })?,
                None => items.len(),
            };
            items.insert(index, next.clone());
        }
        Mutation::Move {
            path,
            from_path,
            id,
            before_id,
            ..
        } => {
            let origin = from_path.as_ref().unwrap_or(path);
            let mut author = origin.clone();
            author.push(Segment::Id(id.clone()));
            if origin.is_empty()
                || origin.len() > 127
                || origin.iter().any(|part| matches!(part, Segment::Index(_)))
                || prefix(&author, path)
                || before_id.as_ref() == Some(id)
            {
                return Err(ApiError::invalid(
                    "Move source, destination or neighbour is invalid.",
                ));
            }
            for part in origin {
                if let Segment::Key(key) | Segment::Id(key) = part {
                    if key.is_empty()
                        || key.len() > 4096
                        || matches!(key.as_str(), "__proto__" | "constructor" | "prototype")
                    {
                        return Err(ApiError::invalid(
                            "Move source contains an invalid property or identity.",
                        ));
                    }
                }
            }
            let index = identity_index(
                read(value, origin)?
                    .as_array()
                    .ok_or_else(|| ApiError::invalid("Move source is not a collection."))?,
                id,
            )?;
            let destination = read(value, path)?
                .as_array()
                .ok_or_else(|| ApiError::invalid("Move destination is not a collection."))?;
            if origin != path
                && destination
                    .iter()
                    .any(|item| item.get("id").and_then(Value::as_str) == Some(id))
            {
                return Err(ApiError::conflict(
                    "Move destination already contains the author.",
                ));
            }
            if let Some(before) = before_id {
                identity_index(destination, before)?;
            }
            let moved = read_mut(value, origin)?
                .as_array_mut()
                .ok_or_else(|| ApiError::invalid("Move source is not a collection."))?
                .remove(index);
            let destination = read_mut(value, path)?
                .as_array_mut()
                .ok_or_else(|| ApiError::invalid("Move destination is not a collection."))?;
            let index = match before_id {
                Some(before) => identity_index(destination, before)?,
                None => destination.len(),
            };
            destination.insert(index, moved);
        }
        Mutation::Text {
            path,
            offset,
            delete,
            insert,
        } => {
            let owner = read_mut(value, path)?;
            let old = owner
                .as_str()
                .ok_or_else(|| ApiError::invalid("A text mutation needs a text author."))?;
            let end = offset
                .checked_add(*delete)
                .ok_or_else(|| ApiError::invalid("Text interval overflow."))?;
            let (start, finish) = (utf16_byte(old, *offset)?, utf16_byte(old, end)?);
            let mut next = String::with_capacity(old.len() - finish + start + insert.len());
            next.push_str(&old[..start]);
            next.push_str(insert);
            next.push_str(&old[finish..]);
            *owner = Value::String(next);
        }
    }
    Ok(())
}
/** Stable moves preserve author fields. Destructive ancestor replacements and
 * intersecting move constraints retain an explicit recoverable conflict. */
pub fn rebase(
    mut incoming: Vec<Mutation>,
    remote: &[crate::protocol::Changeset],
    identity: (&str, &str),
) -> Result<Vec<Mutation>> {
    for changeset in remote {
        document_revision_replay::assert_replay(&incoming, &changeset.mutations)?;
        let local_later = identity
            > (
                changeset.client_id.as_str(),
                changeset.transaction_id.as_str(),
            );
        if let Some(reorder_path) = incoming.first().map(path).cloned() {
            let pure_reorders = !changeset.mutations.is_empty() && incoming.iter().chain(&changeset.mutations).all(|item|
                matches!(item, Mutation::Move { path, from_path, .. } if path == &reorder_path && from_path.as_ref().unwrap_or(path) == &reorder_path));
            if pure_reorders {
                if !local_later {
                    let mut replay = changeset
                        .mutations
                        .iter()
                        .rev()
                        .filter_map(|item| match item {
                            Mutation::Move {
                                path, id, next_id, ..
                            } => Some(Mutation::Move {
                                path: path.clone(),
                                from_path: None,
                                id: id.clone(),
                                before_id: next_id.clone(),
                                next_id: None,
                            }),
                            _ => None,
                        })
                        .collect::<Vec<_>>();
                    replay.extend(incoming);
                    replay.extend(changeset.mutations.clone());
                    incoming = replay;
                }
                continue;
            }
        }
        let moves = changeset
            .mutations
            .iter()
            .filter(|mutation| matches!(mutation, Mutation::Move { .. }))
            .collect::<Vec<_>>();
        for movement in &moves {
            incoming = crate::structural_mutations::transform_move_sequence(
                incoming,
                movement,
                local_later,
            )?;
        }
        let located = changeset
            .mutations
            .iter()
            .map(|mutation| {
                if matches!(mutation, Mutation::Move { .. }) {
                    mutation.clone()
                } else {
                    crate::structural_mutations::located(mutation, &moves)
                }
            })
            .collect::<Vec<_>>();
        for removal in located
            .iter()
            .filter(|mutation| matches!(mutation, Mutation::Remove { .. }))
        {
            let mut next = Vec::new();
            for mutation in incoming {
                next.extend(
                    crate::structural_mutations::transform(mutation.clone(), removal, local_later)?
                        .unwrap_or_else(|| vec![mutation]),
                );
            }
            incoming = next;
        }
        let own_moves = incoming
            .iter()
            .filter(|mutation| matches!(mutation, Mutation::Move { .. }))
            .cloned()
            .collect::<Vec<_>>();
        let mut groups = Vec::<(Path, Path)>::new();
        for mutation in &incoming {
            if let Mutation::Text { path, .. } = mutation {
                let original = crate::structural_mutations::original(path, &own_moves);
                if !groups.iter().any(|(source, _)| source == &original) {
                    groups.push((original, path.clone()));
                }
            }
        }
        for (text_path, output_path) in groups {
            let remote_text = located
                .iter()
                .filter(|mutation| matches!(mutation,Mutation::Text{path,..}if path==&text_path))
                .collect::<Vec<_>>();
            if remote_text.is_empty() {
                continue;
            }
            if incoming.iter().chain(&located).any(|mutation| {
                !matches!(mutation, Mutation::Text { .. } | Mutation::Move { .. })
                    && (prefix(path(mutation), &text_path) || prefix(&text_path, path(mutation)))
            }) {
                return Err(ApiError::conflict(
                    "A transaction mixes a text author with overlapping structural edits.",
                ));
            }
            let local=incoming.iter().filter(|mutation|matches!(mutation,Mutation::Text{path,..}if crate::structural_mutations::original(path,&own_moves)==text_path)).collect::<Vec<_>>();
            let replacement = if opaque_sync_string(&text_path) {
                if local.len() != remote_text.len() || local.iter().zip(&remote_text).any(|(a, b)| {
                    !matches!((a, b), (Mutation::Text { offset: ao, delete: ad, insert: ai, .. },
                        Mutation::Text { offset: bo, delete: bd, insert: bi, .. }) if (ao, ad, ai) == (bo, bd, bi))
                }) {
                    return Err(ApiError::conflict("Overlapping drawing or attachment changes require a merge."));
                }
                Vec::new()
            } else {
                crate::text_delta::rebase(
                    &local,
                    &remote_text,
                    &output_path,
                    identity
                        < (
                            changeset.client_id.as_str(),
                            changeset.transaction_id.as_str(),
                        ),
                )?
            };
            let first=incoming.iter().position(|mutation|matches!(mutation,Mutation::Text{path,..}if crate::structural_mutations::original(path,&own_moves)==text_path)).unwrap();
            let mut next = Vec::with_capacity(incoming.len() + replacement.len());
            for (index, mutation) in incoming.into_iter().enumerate() {
                if index == first {
                    next.extend(replacement.clone());
                }
                if !matches!(&mutation,Mutation::Text{path,..}if crate::structural_mutations::original(path,&own_moves)==text_path)
                {
                    next.push(mutation);
                }
            }
            incoming = next;
        }
        for other in &located {
            if matches!(other, Mutation::Move { .. }) {
                continue;
            }
            let mut next = Vec::new();
            for mut mutation in incoming {
                if let Some(changes) = document_revision_replay::merge_created_collection(
                    &mutation,
                    other,
                    local_later,
                )? {
                    next.extend(changes);
                    continue;
                }
                if let Some(structure) =
                    crate::structural_mutations::transform(mutation.clone(), other, local_later)?
                {
                    next.extend(structure);
                    continue;
                }
                if let (
                    Mutation::Insert {
                        path,
                        before_id,
                        value,
                    },
                    Mutation::Insert {
                        path: remote_path,
                        before_id: remote_before,
                        value: remote_value,
                    },
                ) = (&mut mutation, other)
                {
                    let inserted = value.get("id").and_then(Value::as_str);
                    let remote_id = remote_value.get("id").and_then(Value::as_str);
                    if path == remote_path && inserted != remote_id {
                        if before_id == remote_before
                            && identity
                                < (
                                    changeset.client_id.as_str(),
                                    changeset.transaction_id.as_str(),
                                )
                        {
                            *before_id = remote_id.map(str::to_owned);
                        }
                        next.push(mutation);
                        continue;
                    }
                }
                let (a, b) = (path(&mutation), path(other));
                if overlapping_drawing_edits(a, b) || a == b && opaque_sync_string(a) {
                    if mutation == *other {
                        continue;
                    }
                    return Err(ApiError::conflict(
                        "Overlapping drawing or attachment changes require a merge.",
                    ));
                }
                if !prefix(a, b) && !prefix(b, a) {
                    next.push(mutation);
                    continue;
                }
                if matches!(
                    (&mutation, other),
                    (Mutation::Text { .. }, Mutation::Text { .. })
                ) && crate::structural_mutations::original(a, &own_moves) == *b
                {
                    next.push(mutation);
                    continue;
                }
                let independent_insert = match other {
                    Mutation::Insert { path, value, .. } => {
                        let id = value.get("id").and_then(Value::as_str);
                        matches!(a.get(path.len()),Some(Segment::Id(target))if Some(target.as_str())!=id)
                            || matches!(&mutation,Mutation::Insert{path:incoming,value:inserted,..}if incoming==path&&inserted.get("id").and_then(Value::as_str)!=id)
                    }
                    _ => false,
                };
                if independent_insert {
                    next.push(mutation);
                    continue;
                }
                if mutation == *other {
                    continue;
                }
                if a == b
                    && matches!(
                        (&mutation, other),
                        (Mutation::Set { .. }, Mutation::Set { .. })
                    )
                {
                    if local_later {
                        next.push(mutation);
                    }
                    continue;
                }
                if matches!(&mutation, Mutation::Remove { .. }) && prefix(a, b) {
                    next.push(mutation);
                    continue;
                }
                return Err(ApiError::conflict("Concurrent structural or property edits require rebasing against the confirmed snapshot.").detail(json!({"serverRevision":changeset.server_revision,"path":a,"remotePath":b})));
            }
            incoming = next;
        }
    }
    Ok(incoming)
}
pub fn validate(model: &Value, unit_id: &str, max_bytes: usize) -> Result<()> {
    if !model.is_object()
        || !matches!(
            model.get("kind").and_then(Value::as_str),
            Some("workbook" | "document" | "pdf")
        )
        || model.get("id").and_then(Value::as_str) != Some(unit_id)
    {
        return Err(ApiError::invalid(
            "The snapshot must be a canonical Office unit with its own identity.",
        ));
    }
    validate_json(model)?;
    match model.get("kind").and_then(Value::as_str) {
        Some("workbook") => {
            let sheets = model
                .get("sheets")
                .and_then(Value::as_array)
                .ok_or_else(|| {
                    ApiError::invalid("A workbook snapshot needs a real sheets array.")
                })?;
            if sheets.is_empty() || sheets.len() > 10000 {
                return Err(ApiError::invalid("A workbook needs 1–10000 sheets."));
            }
            let mut ids = std::collections::BTreeSet::new();
            let mut messages = crate::sheet_thread_contract::WorkbookThreads::from_workbook(model)?;
            for sheet in sheets {
                crate::sheet_thread_contract::validate_sheet(sheet, &mut messages)?;
                let id = sheet
                    .get("id")
                    .and_then(Value::as_str)
                    .ok_or_else(|| ApiError::invalid("Every sheet needs a stable identity."))?;
                super::store::id(id)?;
                if !ids.insert(id) {
                    return Err(ApiError::invalid("Worksheet identities are duplicated."));
                }
                let cells = sheet
                    .get("cells")
                    .and_then(Value::as_object)
                    .ok_or_else(|| ApiError::invalid("A sheet needs a sparse cell dictionary."))?;
                for (key, cell) in cells {
                    let Some((row, column)) = key
                        .split_once(':')
                        .and_then(|(r, c)| Some((r.parse::<u32>().ok()?, c.parse::<u32>().ok()?)))
                    else {
                        return Err(ApiError::invalid(
                            "A sparse cell key must use row:column coordinates.",
                        ));
                    };
                    if row >= 1048576
                        || column >= 16384
                        || cell.get("row").and_then(Value::as_u64) != Some(u64::from(row))
                        || cell.get("col").and_then(Value::as_u64) != Some(u64::from(column))
                    {
                        return Err(ApiError::invalid(
                            "A sparse cell coordinate differs from its author.",
                        ));
                    }
                }
            }
            if let Some(active) = model.get("activeSheetId") {
                if !active.as_str().is_some_and(|id| ids.contains(id)) {
                    return Err(ApiError::invalid(
                        "The active sheet identity does not exist.",
                    ));
                }
            }
        }
        Some("document") => {
            if !model.get("blocks").is_some_and(Value::is_array)
                || !model.get("page").is_some_and(Value::is_object)
            {
                return Err(ApiError::invalid(
                    "A document needs structured blocks and page setup.",
                ));
            }
        }
        Some("pdf") => crate::pdf_model::validate(model, unit_id)?,
        _ => {}
    }
    if serde_json::to_vec(model)?.len() > max_bytes {
        return Err(ApiError::new(
            413,
            "RESOURCE_LIMIT",
            "Snapshot exceeds its byte budget.",
        ));
    }
    Ok(())
}
pub fn validate_json(model: &Value) -> Result<()> {
    let mut pending = vec![(model, 0usize)];
    let mut count = 0usize;
    while let Some((value, depth)) = pending.pop() {
        count += 1;
        if count > 2_000_000 || depth > 128 {
            return Err(ApiError::new(
                413,
                "RESOURCE_LIMIT",
                "JSON structure exceeds its depth or node budget.",
            ));
        }
        match value {
            Value::Array(items) => {
                for item in items {
                    pending.push((item, depth + 1));
                }
            }
            Value::Object(fields) => {
                for (key, value) in fields {
                    if key.len() > 4096
                        || matches!(key.as_str(), "__proto__" | "constructor" | "prototype")
                    {
                        return Err(ApiError::invalid(
                            "JSON property name exceeds its byte budget or is not portable.",
                        ));
                    }
                    pending.push((value, depth + 1));
                }
            }
            Value::Number(number) => {
                if number.as_f64().is_none_or(|value| !value.is_finite()) {
                    return Err(ApiError::invalid(
                        "JSON numeric values must be finite IEEE-754 data.",
                    ));
                }
            }
            _ => {}
        }
    }
    Ok(())
}
