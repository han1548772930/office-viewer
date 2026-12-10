//! Rewrite only local destination *uses*. A GoToR action or arbitrary extension
//! can share an indirect array, name, integer, or mode with a local GoTo.
use std::collections::{BTreeSet, VecDeque};

use lopdf::{Document, Object, ObjectId};

use super::{
    Destinations, MAX_INLINE_DESTINATION_DEPTH, PdfError, numeric_destination, replace_destination,
};

fn candidate(key: &[u8]) -> bool {
    matches!(key, b"Dest" | b"D" | b"OpenAction")
}

struct Sources<'a> {
    destinations: Destinations<'a>,
    pages: &'a [ObjectId],
    retained: Option<&'a BTreeSet<ObjectId>>,
}

impl Sources<'_> {
    fn replacement(
        &self,
        declared: &Object,
        budget: &mut usize,
    ) -> Result<Option<Object>, PdfError> {
        let document = self.destinations.document;
        let Ok((_, value)) = document.dereference(declared) else {
            return Ok(None);
        };
        let named = matches!(value, Object::Name(_) | Object::String(_, _));
        let array = if named {
            // On ordinary save the registered name tree has already been repaired.
            if self.retained.is_some() {
                return Ok(None);
            }
            let Some(array) = self.destinations.named(value) else {
                return Ok(None);
            };
            array
        } else {
            value
        };
        if !matches!(array, Object::Array(_)) {
            return Ok(None);
        }
        let Some(index) = self.destinations.destination_index(array) else {
            return Ok(None);
        };
        let page = self.pages[index];
        if !named
            && !numeric_destination(document, array)
            && !self.retained.is_some_and(|ids| !ids.contains(&page))
        {
            return Ok(None);
        }
        replace_destination(array, page, self.retained, budget).map(Some)
    }
}

// Index only changed entries, in dictionary postorder. Stream bytes stay in place;
// no object graph clones and no mutating through references used by other actions.
type Patches = VecDeque<(usize, Object)>;

fn inspect(
    object: &Object,
    sources: &Sources<'_>,
    depth: usize,
    ordinal: &mut usize,
    edits: &mut Patches,
    budget: &mut usize,
) -> Result<(), PdfError> {
    if depth >= MAX_INLINE_DESTINATION_DEPTH {
        return Err(PdfError::Limit);
    }
    let dictionary = match object {
        Object::Dictionary(d) => d,
        Object::Stream(s) => &s.dict,
        Object::Array(a) => {
            for v in a {
                inspect(v, sources, depth + 1, ordinal, edits, budget)?;
            }
            return Ok(());
        }
        _ => return Ok(()),
    };
    for (key, value) in dictionary.iter() {
        inspect(value, sources, depth + 1, ordinal, edits, budget)?;
        if !candidate(key) {
            continue;
        }
        *ordinal += 1;
        if key.as_slice() == b"D"
            && !dictionary
                .get_deref(b"S", sources.destinations.document)
                .and_then(Object::as_name)
                .is_ok_and(|name| name == b"GoTo")
        {
            continue;
        }
        if let Some(value) = sources.replacement(value, budget)? {
            *budget = budget
                .checked_sub(std::mem::size_of::<(usize, Object)>())
                .ok_or(PdfError::Limit)?;
            edits.push_back((*ordinal, value));
        }
    }
    Ok(())
}

fn apply(object: &mut Object, ordinal: &mut usize, edits: &mut Patches) {
    if edits.is_empty() {
        return;
    }
    let dictionary = match object {
        Object::Dictionary(d) => d,
        Object::Stream(s) => &mut s.dict,
        Object::Array(a) => {
            for v in a {
                apply(v, ordinal, edits);
            }
            return;
        }
        _ => return,
    };
    for (key, value) in dictionary.iter_mut() {
        apply(value, ordinal, edits);
        if candidate(key) {
            *ordinal += 1;
            if edits.front().is_some_and(|(at, _)| *at == *ordinal)
                && let Some((_, replacement)) = edits.pop_front()
            {
                *value = replacement;
            }
        }
    }
}

pub(super) fn rewrite(
    document: &mut Document,
    pages: &[ObjectId],
    retained: Option<&BTreeSet<ObjectId>>,
    budget: &mut usize,
) -> Result<(), PdfError> {
    let sources = Sources {
        destinations: Destinations::new(document, document.catalog()?, pages)?,
        pages,
        retained,
    };
    let mut changed = Vec::new();
    for (&id, value) in &document.objects {
        let mut edits = Patches::new();
        inspect(value, &sources, 0, &mut 0, &mut edits, budget)?;
        if !edits.is_empty() {
            changed.push((id, edits));
        }
    }
    for (id, mut edits) in changed {
        let object = document
            .objects
            .get_mut(&id)
            .ok_or(PdfError::Invalid("Missing PDF destination owner"))?;
        apply(object, &mut 0, &mut edits);
        if !edits.is_empty() {
            return Err(PdfError::Invalid("PDF destination owner changed"));
        }
    }
    Ok(())
}
