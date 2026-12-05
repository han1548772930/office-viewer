//! Stable collection order and cross-container author locations. Successor
//! hints are captured from the source snapshot by `prepare`, before rebasing.
use crate::{
    error::{ApiError, Result},
    mutations,
    protocol::{Mutation, Path, Segment},
};

pub fn source(mutation: &Mutation) -> Option<Path> {
    let Mutation::Move {
        path,
        from_path,
        id,
        ..
    } = mutation
    else {
        return None;
    };
    let mut result = from_path.as_ref().unwrap_or(path).clone();
    result.push(Segment::Id(id.clone()));
    Some(result)
}
pub fn target(mutation: &Mutation) -> Option<Path> {
    let Mutation::Move { path, id, .. } = mutation else {
        return None;
    };
    let mut result = path.clone();
    result.push(Segment::Id(id.clone()));
    Some(result)
}
pub fn relocate(path: &Path, movement: &Mutation) -> Path {
    let Some(source) = source(movement) else {
        return path.clone();
    };
    if mutations::prefix(&source, path) {
        let mut result = target(movement).unwrap_or_default();
        result.extend_from_slice(&path[source.len()..]);
        result
    } else {
        path.clone()
    }
}
fn mutate_path(mutation: &mut Mutation) -> &mut Path {
    match mutation {
        Mutation::Set { path, .. }
        | Mutation::Remove { path, .. }
        | Mutation::Insert { path, .. }
        | Mutation::Move { path, .. }
        | Mutation::Text { path, .. } => path,
    }
}
pub fn located(mutation: &Mutation, moves: &[&Mutation]) -> Mutation {
    let mut result = mutation.clone();
    for movement in moves {
        let next = relocate(mutations::path(&result), movement);
        *mutate_path(&mut result) = next;
    }
    result
}
pub fn original(path: &Path, moves: &[Mutation]) -> Path {
    let mut result = path.clone();
    for movement in moves.iter().rev() {
        let Some(target) = target(movement) else {
            continue;
        };
        if mutations::prefix(&target, &result) {
            let mut old = source(movement).unwrap_or_default();
            old.extend_from_slice(&result[target.len()..]);
            result = old;
        }
    }
    result
}
pub fn transform_move_sequence(
    incoming: Vec<Mutation>,
    remote: &Mutation,
    local_later: bool,
) -> Result<Vec<Mutation>> {
    let mut current = Some(remote.clone());
    let mut result = Vec::new();
    for mutation in incoming {
        let Some(movement) = current.as_ref() else {
            result.push(mutation);
            continue;
        };
        let same_placement = source(&mutation) == source(movement)
            && matches!((&mutation, movement),
            (Mutation::Move { path, before_id, .. }, Mutation::Move { path: into, before_id: before, .. }) if path == into && before_id == before);
        let changes = transform(mutation.clone(), movement, local_later)?
            .unwrap_or_else(|| vec![mutation.clone()]);
        let reverse = if same_placement {
            Vec::new()
        } else {
            transform(movement.clone(), &mutation, !local_later)?
                .unwrap_or_else(|| vec![movement.clone()])
        };
        result.extend(changes);
        current = reverse
            .into_iter()
            .find(|item| matches!(item, Mutation::Move { .. }));
    }
    Ok(result)
}

pub fn transform(
    mut incoming: Mutation,
    remote: &Mutation,
    local_later: bool,
) -> Result<Option<Vec<Mutation>>> {
    if let (
        Mutation::Move {
            path, before_id, ..
        },
        Mutation::Insert {
            path: into,
            before_id: before,
            value,
        },
    ) = (&mut incoming, remote)
    {
        if path == into {
            if before_id == before && !local_later {
                *before_id = value
                    .get("id")
                    .and_then(serde_json::Value::as_str)
                    .map(str::to_owned);
            }
            return Ok(Some(vec![incoming]));
        }
    }
    if let Mutation::Move {
        path,
        from_path,
        id,
        before_id,
        next_id,
    } = remote
    {
        let source = source(remote).ok_or_else(|| ApiError::internal("Move source is missing."))?;
        let target = target(remote).ok_or_else(|| ApiError::internal("Move target is missing."))?;
        let origin = from_path.as_ref().unwrap_or(path);
        if matches!(&incoming, Mutation::Move { .. })
            && self::source(&incoming).as_ref() == Some(&source)
        {
            if !local_later {
                return Ok(Some(Vec::new()));
            }
            if let Mutation::Move { from_path, .. } = &mut incoming {
                *from_path = Some(path.clone());
            }
            return Ok(Some(vec![incoming]));
        }
        if matches!(&incoming, Mutation::Set { .. })
            && mutations::prefix(mutations::path(&incoming), &source)
        {
            return Err(ApiError::conflict(
                "A concurrent replacement contains a relocated author.",
            ));
        }
        if matches!(&incoming, Mutation::Remove { .. })
            && mutations::prefix(mutations::path(&incoming), &source)
            && !mutations::prefix(mutations::path(&incoming), &target)
        {
            return Ok(Some(vec![
                Mutation::Remove {
                    path: target,
                    next_id: None,
                },
                incoming,
            ]));
        }
        let old_origin = match &incoming {
            Mutation::Move {
                path, from_path, ..
            } => Some(from_path.as_ref().unwrap_or(path).clone()),
            _ => None,
        };
        let destination = relocate(mutations::path(&incoming), remote);
        *mutate_path(&mut incoming) = destination;
        if let (Mutation::Move { from_path, .. }, Some(old)) = (&mut incoming, old_origin) {
            *from_path = Some(relocate(&old, remote));
        }
        let incoming_id = match &incoming {
            Mutation::Insert { value, .. } => value
                .get("id")
                .and_then(serde_json::Value::as_str)
                .map(str::to_owned),
            Mutation::Move { id, .. } => Some(id.clone()),
            _ => None,
        };
        match &mut incoming {
            Mutation::Insert {
                path: into,
                before_id: before,
                ..
            }
            | Mutation::Move {
                path: into,
                before_id: before,
                ..
            } => {
                if into == origin && before.as_ref() == Some(id) {
                    *before = next_id.clone();
                    if incoming_id.as_ref() == before.as_ref() && before.is_some() {
                        return Ok(Some(Vec::new()));
                    }
                }
                if into == path
                    && before == before_id
                    && !local_later
                    && incoming_id.as_ref() != Some(id)
                {
                    *before = Some(id.clone());
                }
            }
            _ => {}
        }
        return Ok(Some(vec![incoming]));
    }
    if let Mutation::Move { path, id, .. } = &incoming {
        if !matches!(remote, Mutation::Remove { .. }) {
            let source = source(&incoming).unwrap_or_default();
            if let Mutation::Set {
                path: replaced,
                value,
            } = remote
            {
                if (mutations::prefix(replaced, &source) || mutations::prefix(replaced, path))
                    && !(replaced == &source
                        && value.get("id").and_then(serde_json::Value::as_str) == Some(id.as_str()))
                {
                    return Err(ApiError::conflict(
                        "A replacement changes the move source or destination collection.",
                    ));
                }
            }
            return Ok(Some(vec![incoming]));
        }
    }
    let Mutation::Remove { path, next_id } = remote else {
        return Ok(None);
    };
    if mutations::prefix(path, mutations::path(&incoming))
        || source(&incoming)
            .as_ref()
            .is_some_and(|source| mutations::prefix(path, source))
    {
        let incoming_path = mutations::path(&incoming);
        if !matches!(&incoming, Mutation::Remove { .. })
            && matches!(incoming_path.as_slice(), [Segment::Key(root), Segment::Id(_), Segment::Key(collection), Segment::Id(_), ..]
                if root == "sheets" && collection == "cellThreads")
        {
            return Err(ApiError::conflict(
                "The worksheet discussion was deleted before the edit could be saved.",
            ));
        }
        return Ok(Some(Vec::new()));
    }
    if matches!(&incoming, Mutation::Remove { .. })
        && mutations::prefix(mutations::path(&incoming), path)
    {
        return Ok(Some(vec![incoming]));
    }
    let Some((Segment::Id(removed), parent)) = path.split_last() else {
        return Ok(None);
    };
    let incoming_id = match &incoming {
        Mutation::Move { id, .. } => Some(id.clone()),
        _ => None,
    };
    match &mut incoming {
        Mutation::Insert {
            path, before_id, ..
        }
        | Mutation::Move {
            path, before_id, ..
        } if path.as_slice() == parent => {
            if before_id.as_ref() == Some(removed) {
                *before_id = next_id.clone();
            }
            if incoming_id.as_ref() == before_id.as_ref() && before_id.is_some() {
                return Err(ApiError::conflict(
                    "The deleted neighbour creates a self-referencing move.",
                ));
            }
            Ok(Some(vec![incoming]))
        }
        Mutation::Remove {
            path,
            next_id: successor,
        } if path.len() > 1
            && &path[..path.len() - 1] == parent
            && successor.as_ref() == Some(removed) =>
        {
            *successor = next_id.clone();
            Ok(Some(vec![incoming]))
        }
        _ => Ok(None),
    }
}
