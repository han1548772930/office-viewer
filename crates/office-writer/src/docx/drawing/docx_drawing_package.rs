//! Materialize native drawing dependencies under an isolated OPC namespace.
//! XML payload bytes and relationship IDs inside child parts remain intact;
//! only OPC targets and the actual story's r: attributes are rebound.
//! Resource ownership follows ONLYOFFICE x2t 17bd0351, whose
//! core/OOXML/DocxFormat/Media/Media.cpp writes the current resource bytes directly.
use super::*;
use office_io_common::{document_custom_xml as opc, document_drawing_package as native};

// Earlier exports prefixed each filename inside a per-drawing namespace.
// Remove just that layer. A source filename may itself start with `partN_`.
fn dependency_name(path: &str, index: usize) -> String {
    let (directory, file) = path.rsplit_once('/').unwrap_or(("", path));
    let numeric = |id: &str| !id.is_empty() && id.bytes().all(|byte| byte.is_ascii_digit());
    let legacy = directory
        .strip_prefix("word/drawings/native")
        .is_some_and(numeric);
    let basename = file
        .strip_prefix("part")
        .and_then(|rest| rest.split_once('_'))
        .filter(|(id, name)| legacy && numeric(id) && !matches!(*name, "" | "." | ".."))
        .map_or(file, |(_, name)| name);
    // Chart formulas can qualify a sheet with the embedded workbook name.
    // Use the directory for uniqueness, leaving the actual workbook name intact.
    if basename.rsplit_once('.').is_some_and(|(_, ext)| {
        ext.eq_ignore_ascii_case("xlsx") || ext.eq_ignore_ascii_case("xlsm")
    }) {
        format!("part{index}/{basename}")
    } else {
        format!("part{index}_{basename}")
    }
}

/// Resolve by the same canonical part key that validates the OPC closure.
/// Preserve the author's original file name in the isolated destination.
fn dependency_paths(
    parts: &[native::Part],
    prefix: &str,
) -> Result<BTreeMap<String, String>, ExportError> {
    let mut names = BTreeMap::new();
    for (index, part) in parts.iter().enumerate() {
        let key = opc::part_name_key(&part.part_name).map_err(ExportError::invalid)?;
        let suffix = dependency_name(&part.part_name, index);
        if names.insert(key, format!("{prefix}{suffix}")).is_some() {
            return Err(invalid("native dependency has duplicate part identities"));
        }
    }
    Ok(names)
}

pub(super) fn bind(
    context: &mut WriteContext<'_>,
    drawing: &mut Element,
    source: &native::Package,
    native_id: u32,
) -> Result<(), ExportError> {
    let decoded = source.decoded_parts().map_err(ExportError::invalid)?;
    let prefix = format!("word/drawings/native{native_id}/");
    let names = dependency_paths(&source.parts, &prefix)?;
    let target = |owner: &str, relation: &native::Relationship| -> Result<String, ExportError> {
        if relation.external {
            return Ok(relation.target.clone());
        }
        let original =
            opc::resolve_target(owner, &relation.target).map_err(ExportError::invalid)?;
        let key = opc::part_name_key(&original).map_err(ExportError::invalid)?;
        names
            .get(&key)
            .map(|name| format!("/{name}"))
            .ok_or_else(|| invalid("native dependency graph has a missing target"))
    };
    for entry in decoded {
        let (part, bytes) = entry.map_err(ExportError::invalid)?;
        let key = opc::part_name_key(&part.part_name).map_err(ExportError::invalid)?;
        let name = names
            .get(&key)
            .ok_or_else(|| invalid("native part lost its destination"))?;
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

#[cfg(test)]
mod dependency_tests {
    #[test]
    fn part_identity_is_case_insensitive_but_destination_name_is_preserved() {
        let mut parts = vec![super::native::Part {
            part_name: "word/Embeddings/Report.Docx".into(),
            content_type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                .into(),
            data_base64: String::new(),
            relationships: Vec::new(),
        }];
        let names = super::dependency_paths(&parts, "word/native/").expect("valid OPC name");
        assert_eq!(
            names["word/embeddings/report.docx"], "word/native/part0_Report.Docx",
            "the destination name preserves the source case"
        );
        let mut alias = parts[0].clone();
        alias.part_name = "word/embeddings/report.docx".into();
        parts.push(alias);
        assert!(
            super::dependency_paths(&parts, "word/native/").is_err(),
            "case aliases cannot silently overwrite the same retained object"
        );
    }

    #[test]
    fn repeated_binding_keeps_qualified_workbook_names_and_isolates_twins() {
        for (source, expected) in [
            (
                "word/embeddings/part3_Metrics.xlsx",
                "part2/part3_Metrics.xlsx",
            ),
            (
                "word/drawings/native4/part8_Metrics.xlsx",
                "part2/Metrics.xlsx",
            ),
            (
                "word/drawings/native4/part8/part5_Data.XLSM",
                "part2/part5_Data.XLSM",
            ),
            ("word/drawings/native4/part9_chart.xml", "part2_chart.xml"),
            (
                "word/drawings/nativeX/part1_data.xlsx",
                "part2/part1_data.xlsx",
            ),
        ] {
            let first = super::dependency_name(source, 2);
            assert_eq!(first, expected);
            let again = format!("word/drawings/native19/{first}");
            assert_eq!(super::dependency_name(&again, 2), first);
            assert_ne!(super::dependency_name(&again, 3), first);
        }
    }
}
