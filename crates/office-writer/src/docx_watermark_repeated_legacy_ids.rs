//! VML copies retain their type and OLE references without sharing shape IDs.
use super::{Plan, invalid};
use crate::ExportError;
use office_io_common::conditional_format_xml::Element;
use std::collections::BTreeMap;

const VML: &str = "urn:schemas-microsoft-com:vml";
const OFFICE: &str = "urn:schemas-microsoft-com:office:office";

fn allocate(plan: &mut Plan, kind: &str) -> Result<String, ExportError> {
    loop {
        let next = plan.next_control.max(1);
        plan.next_control = next
            .checked_add(1)
            .ok_or_else(|| invalid("repeated legacy drawing identity capacity"))?;
        let id = format!("_x0000_{kind}{next}");
        if plan.legacy_drawing_ids.insert(id.clone()) {
            return Ok(id);
        }
    }
}
fn collect(
    plan: &mut Plan,
    node: &Element,
    names: &mut BTreeMap<String, String>,
) -> Result<(), ExportError> {
    if node.namespace == VML && matches!(node.name.as_str(), "shape" | "group" | "shapetype") {
        for (id, kind) in [
            (
                node.attribute_ns("", "id"),
                if node.name == "shapetype" { "t" } else { "s" },
            ),
            (node.attribute_ns(OFFICE, "spid"), "s"),
        ] {
            if let Some(id) = id.filter(|id| !names.contains_key(*id)) {
                names.insert(id.into(), allocate(plan, kind)?);
            }
        }
    }
    for child in &node.children {
        collect(plan, child, names)?;
    }
    Ok(())
}
fn rewrite(node: &mut Element, names: &BTreeMap<String, String>) {
    let attributes = node.attrs.keys().cloned().collect::<Vec<_>>();
    for attribute in attributes {
        let namespace = node
            .attribute_namespaces
            .get(&attribute)
            .map(String::as_str)
            .unwrap_or("");
        let local = attribute.rsplit(':').next().unwrap_or(&attribute);
        let current = &node.attrs[&attribute];
        let reference = if node.namespace == VML && namespace.is_empty() && local == "type" {
            current
                .strip_prefix('#')
                .and_then(|id| names.get(id))
                .map(|id| format!("#{id}"))
        } else if node.namespace == VML && namespace.is_empty() && local == "id"
            || namespace == OFFICE && local == "spid"
            || matches!(namespace, "" | OFFICE) && matches!(local, "ShapeID" | "shapeid")
        {
            names.get(current).cloned()
        } else {
            None
        };
        if let Some(reference) = reference {
            node.attrs.insert(attribute, reference);
        }
    }
    for child in &mut node.children {
        rewrite(child, names);
    }
}
pub(super) fn remap(plan: &mut Plan, root: &mut Element) -> Result<(), ExportError> {
    let mut names = BTreeMap::new();
    collect(plan, root, &mut names)?;
    rewrite(root, &names);
    Ok(())
}
