//! Materialize native drawing dependencies under an isolated OPC namespace.
//! XML payload bytes and relationship IDs inside child parts remain intact;
//! only OPC targets and the actual story's r: attributes are rebound.
//! Resource ownership follows ONLYOFFICE x2t 17bd0351, whose
//! core/OOXML/DocxFormat/Media/Media.cpp writes the current resource bytes directly.
use super::*;
use office_io_common::{document_custom_xml as opc, document_drawing_package as native};

pub(super) fn bind(
    context: &mut WriteContext<'_>,
    drawing: &mut Element,
    source: &native::Package,
    native_id: u32,
) -> Result<(), ExportError> {
    let decoded = source.decoded_parts().map_err(ExportError::invalid)?;
    let prefix = format!("word/drawings/native{native_id}/");
    let names = source
        .parts
        .iter()
        .enumerate()
        .map(|(index, part)| {
            let basename = part.part_name.rsplit('/').next().unwrap_or("resource.bin");
            (
                part.part_name.as_str(),
                format!("{prefix}part{index}_{basename}"),
            )
        })
        .collect::<BTreeMap<_, _>>();
    let target = |owner: &str, relation: &native::Relationship| -> Result<String, ExportError> {
        if relation.external {
            return Ok(relation.target.clone());
        }
        let original =
            opc::resolve_target(owner, &relation.target).map_err(ExportError::invalid)?;
        names
            .get(original.as_str())
            .map(|name| format!("/{name}"))
            .ok_or_else(|| invalid("native dependency graph has a missing target"))
    };
    for entry in decoded {
        let (part, bytes) = entry.map_err(ExportError::invalid)?;
        let name = &names[part.part_name.as_str()];
        context
            .package
            .add_binary(name, &part.content_type, bytes)?;
        for relation in &part.relationships {
            let destination = target(&part.part_name, relation)?;
            context.package.add_relationship(
                Some(name),
                &relation.id,
                &relation.kind,
                &destination,
                relation.external,
            )?;
        }
    }
    let mut mapping = BTreeMap::new();
    for relation in &source.relationships {
        let destination = target(&source.owner_part, relation)?;
        let id = context.relationship(&relation.kind, &destination, relation.external)?;
        mapping.insert(relation.id.clone(), id);
    }
    replace_relationships(drawing, &mapping);
    Ok(())
}

/// IDs in a retained whole group or nested text-box drawing are real object
/// identities. Reserve fresh IDs together with the ordinary shape planner and
/// update native connector references in the same pass.
pub(super) fn identities(
    context: &mut WriteContext<'_>,
    drawing: &mut Element,
    native_id: u32,
    source_part: Option<&str>,
) -> Result<(), ExportError> {
    let mut mapping = context
        .shapes
        .ids
        .values()
        .copied()
        .chain(context.shapes.chart_ids.values().copied())
        .chain(groups::native_ids(context))
        .map(|id| (id.to_string(), id))
        .collect::<BTreeMap<_, _>>();
    for (id, author) in &context.shapes.authors {
        if source_part.is_none() {
            continue;
        }
        if let Some(source) = author
            .get("metadata")
            .and_then(|metadata| metadata.get("officeDocumentShapeSource"))
        {
            if source_part
                .is_some_and(|part| source.get("partName").and_then(Value::as_str) != Some(part))
            {
                continue;
            }
            if let Some(old) = source
                .get("nativeId")
                .and_then(Value::as_u64)
                .filter(|old| *old <= u64::from(u32::MAX))
            {
                mapping.insert(old.to_string(), context.shapes.ids[id]);
            }
        }
    }
    let root = drawing
        .descendants("docPr")
        .into_iter()
        .find(|node| node.is(contract::WP_NS, "docPr"))
        .and_then(|node| node.attribute_ns("", "id").map(str::to_owned))
        .ok_or_else(|| invalid("native object has no outer drawing identity"))?;
    mapping.insert(root, native_id);
    fn reserve(
        node: &Element,
        mapping: &mut BTreeMap<String, u32>,
        next: &mut u32,
    ) -> Result<(), ExportError> {
        if node.is(contract::WP_NS, "docPr") || node.name == "cNvPr" {
            let old = node
                .attribute_ns("", "id")
                .ok_or_else(|| invalid("native graphical identity is missing"))?;
            if !mapping.contains_key(old) {
                let id = *next;
                *next = next
                    .checked_add(1)
                    .ok_or_else(|| invalid("native object identity overflow"))?;
                mapping.insert(old.into(), id);
            }
        }
        for child in &node.children {
            reserve(child, mapping, next)?;
        }
        Ok(())
    }
    reserve(drawing, &mut mapping, &mut context.shapes.next_id)?;
    fn rewrite(node: &mut Element, mapping: &BTreeMap<String, u32>) -> Result<(), ExportError> {
        if node.is(contract::WP_NS, "docPr")
            || node.name == "cNvPr"
            || shapes::native::main(node, "stCxn")
            || shapes::native::main(node, "endCxn")
        {
            let old = node
                .attribute_ns("", "id")
                .ok_or_else(|| invalid("native graphical identity is missing"))?;
            let id = mapping
                .get(old)
                .ok_or_else(|| invalid("native connector has no current graphical target"))?;
            node.set_attr("id", id.to_string());
        }
        for child in &mut node.children {
            rewrite(child, mapping)?;
        }
        Ok(())
    }
    rewrite(drawing, &mapping)
}
