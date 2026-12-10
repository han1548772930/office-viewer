//! PDF 1.7 page dictionary (/Tabs /S) and logical structure: the order of OBJR
//! children in the logical structure, not ParentTree key order or paint order.
use std::collections::{BTreeMap, BTreeSet};

use lopdf::{Document, Object, ObjectId};

const MAX_STRUCTURE_NODES: usize = 131_072;
const MAX_DEPTH: usize = 96;

pub(super) fn widget_order(
    document: &Document,
    wanted: &BTreeMap<ObjectId, (ObjectId, usize)>,
) -> Option<Vec<usize>> {
    let root = document
        .catalog()
        .ok()?
        .get_deref(b"StructTreeRoot", document)
        .ok()?
        .as_dict()
        .ok()?;
    let mut stack = vec![(root.get(b"K").ok()?, None, 0)];
    let mut seen = BTreeSet::new();
    let mut added = BTreeSet::new();
    let mut order = Vec::new();
    let mut inspected = 0;
    while let Some((item, inherited_page, depth)) = stack.pop() {
        inspected += 1;
        if inspected > MAX_STRUCTURE_NODES || depth >= MAX_DEPTH {
            return None;
        }
        let Ok((id, item)) = document.dereference(item) else {
            continue;
        };
        if id.is_some_and(|id| !seen.insert(id)) {
            continue;
        }
        match item {
            Object::Array(items) => {
                if items.len() > MAX_STRUCTURE_NODES.saturating_sub(inspected + stack.len()) {
                    return None;
                }
                stack.extend(
                    items
                        .iter()
                        .rev()
                        .map(|item| (item, inherited_page, depth + 1)),
                );
            }
            Object::Dictionary(d) => {
                let page = match d.get(b"Pg") {
                    Ok(value) => match document.dereference(value) {
                        Ok((Some(id), Object::Dictionary(_))) => Some(id),
                        _ => continue,
                    },
                    Err(_) => inherited_page,
                };
                if d.get_deref(b"Type", document)
                    .and_then(Object::as_name)
                    .is_ok_and(|kind| kind == b"OBJR")
                {
                    let Ok((Some(id), _)) = d.get(b"Obj").and_then(|o| document.dereference(o))
                    else {
                        continue;
                    };
                    if let Some(&(owner, slot)) = wanted.get(&id)
                        && page.is_none_or(|p| p == owner)
                        && added.insert(slot)
                    {
                        order.push(slot);
                    }
                } else if d.has(b"S")
                    && let Ok(kids) = d.get(b"K")
                {
                    stack.push((kids, page, depth + 1));
                }
            }
            _ => {} // MCIDs are not interactive widget references.
        }
    }
    Some(order)
}

#[cfg(test)]
mod tests {
    use super::*;
    use lopdf::dictionary;

    #[test]
    fn follows_ordered_children_not_parent_links_and_ignores_foreign_page_references() {
        let mut d = Document::new();
        let page = d.add_object(dictionary! { "Type" => "Page" });
        let other = d.add_object(dictionary! { "Type" => "Page" });
        let first = d.add_object(dictionary! { "Subtype" => "Widget" });
        let last = d.add_object(dictionary! { "Subtype" => "Widget" });
        let element = d.new_object_id();
        let objr = |widget| {
            Object::Dictionary(dictionary! { "Type" => "OBJR", "Obj" => Object::Reference(widget) })
        };
        let sequence = d.add_object(vec![
            Object::Dictionary(dictionary! { "Type" => "OBJR", "Obj" => first, "Pg" => other }),
            objr(last),
            Object::Integer(9),
            Object::Reference(element),
            objr(last),
            objr(first),
        ]);
        d.objects.insert(
            element,
            dictionary! { "S" => "Form", "Pg" => page, "K" => sequence }.into(),
        );
        let root = d.add_object(
            dictionary! { "Type" => "Catalog", "StructTreeRoot" => dictionary! { "K" => element } },
        );
        d.trailer.set("Root", root);
        let wanted = BTreeMap::from([(first, (page, 0)), (last, (page, 1))]);
        assert_eq!(widget_order(&d, &wanted), Some(vec![1, 0]));
    }
}
