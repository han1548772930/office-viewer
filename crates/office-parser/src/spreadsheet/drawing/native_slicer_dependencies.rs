//! Preserve the actual anchor and its OPC graph before pruning compatibility
//! drawings. A surviving frame alone never creates a cache, view or binding.
use super::{
    Archive, Budget, DrawingBindings, Element, MC, NativeSlicerSource, SourceFragment,
    append_anchors, collect_scoped, is_anchor, records, string,
};
use crate::xlsx_parts::{self, WorksheetPart};
use office_io_common::document_drawing_package as package;
use office_io_common::{document_custom_xml as opc, unbound_slicer_sources::DrawingGraph};
use std::collections::{BTreeMap, BTreeSet};
use std::io::Read;

// The shape pass already scans the worksheet even when every control part,
// relationship and MIME override disappeared. Never bind by ordinal or name.
pub(crate) fn retain_extensions(
    source: &mut Option<NativeSlicerSource>,
    owner: &str,
    sheet: Option<&WorksheetPart>,
    fragments: &[Element],
    remaining: &mut usize,
) -> Result<(), String> {
    if source
        .as_ref()
        .is_some_and(|s| s.extensions.iter().any(|f| f.owner == owner))
    {
        return Ok(());
    }
    let mut budget = Budget {
        remaining: *remaining,
    };
    for fragment in fragments.iter().filter(|node| node.is_main("ext")) {
        if records(std::slice::from_ref(fragment), sheet.is_none())
            .next()
            .is_none()
        {
            continue;
        }
        let xml = fragment.render();
        budget.include(xml.len())?;
        let source = source.get_or_insert_with(NativeSlicerSource::default);
        if let Some(sheet) = sheet {
            source
                .sheets
                .entry(sheet.office_sheet_id.to_string())
                .or_insert_with(|| sheet.name.clone());
        }
        source.detached_extensions.insert(source.extensions.len());
        source.extensions.push(SourceFragment {
            owner: owner.to_owned(),
            extension_uri: string(fragment, "uri"),
            xml,
        });
    }
    *remaining = budget.remaining;
    Ok(())
}

fn edges(archive: &mut Archive<'_>, owner: &str) -> Result<Vec<package::Relationship>, String> {
    let path = opc::relationship_part(owner);
    match archive.by_name(&path) {
        Ok(_) => (),
        Err(zip::result::ZipError::FileNotFound) => return Ok(Vec::new()),
        Err(error) => return Err(error.to_string()),
    }
    Ok(
        opc::relationships(&xlsx_parts::required_xml_part(archive, &path)?)?
            .into_iter()
            .map(package::Relationship::from)
            .collect(),
    )
}

// Keep only live edges in the regular Package so its complete-closure
// invariant stays intact. Store the exact dangling edges with their owner.
fn available(
    archive: &mut Archive<'_>,
    owner: &str,
    edges: Vec<package::Relationship>,
    missing: &mut BTreeMap<String, Vec<package::Relationship>>,
) -> Result<Vec<package::Relationship>, String> {
    let mut live = Vec::new();
    for edge in edges {
        if !edge.external {
            let target = opc::resolve_target(owner, &edge.target)?;
            match archive.by_name(&opc::zip_part_name(&target)?) {
                Ok(_) => (),
                Err(zip::result::ZipError::FileNotFound) => {
                    missing.entry(owner.to_owned()).or_default().push(edge);
                    continue;
                }
                Err(error) => return Err(error.to_string()),
            }
        }
        live.push(edge);
    }
    Ok(live)
}

fn capture(
    archive: &mut Archive<'_>,
    owner: &str,
    mut ids: BTreeSet<String>,
    types: &(BTreeMap<String, String>, BTreeMap<String, String>),
) -> Result<DrawingGraph, String> {
    let mut missing = BTreeMap::new();
    let mut missing_content_types = BTreeSet::new();
    let roots = edges(archive, owner)?
        .into_iter()
        .filter(|edge| ids.remove(&edge.id))
        .collect();
    let roots = available(archive, owner, roots, &mut missing)?;
    let graph = package::capture_relationships(owner, roots, |path| {
        let kind = types
            .1
            .get(&path.to_ascii_lowercase())
            .or_else(|| {
                types
                    .0
                    .get(&path.rsplit('.').next().unwrap_or("").to_ascii_lowercase())
            })
            .cloned()
            .unwrap_or_else(|| {
                missing_content_types.insert(path.to_owned());
                "application/octet-stream".to_owned()
            });
        let name = opc::zip_part_name(path)?;
        let file = archive.by_name(&name).map_err(|error| error.to_string())?;
        if file.size() > package::MAX_PART_BYTES as u64 {
            return Err("Drawing dependency exceeds limit".into());
        }
        let mut bytes = Vec::new();
        file.take(package::MAX_PART_BYTES as u64 + 1)
            .read_to_end(&mut bytes)
            .map_err(|error| error.to_string())?;
        let children = edges(archive, &name)?;
        Ok((
            kind,
            bytes,
            available(archive, path, children, &mut missing)?,
        ))
    })?;
    Ok(DrawingGraph {
        graph,
        missing_ids: ids,
        missing_targets: missing,
        missing_content_types,
    })
}

impl NativeSlicerSource {
    /// A saved group fingerprint covers all branches, including compatibility
    /// pictures. Rebuild groups from their live members after a missing edge.
    pub(crate) fn incomplete_control_graph(&self, path: &str) -> bool {
        self.drawing_dependencies.get(path).is_some_and(|graph| {
            !graph.missing_ids.is_empty()
                || !graph.missing_targets.is_empty()
                || !graph.missing_content_types.is_empty()
        })
    }
}

fn charge_drawing_graph(budget: &mut Budget, source: &DrawingGraph) -> Result<(), String> {
    let graph = &source.graph;
    budget.include(graph.owner_part.len())?;
    for id in &source.missing_ids {
        budget.include(id.len())?;
    }
    for path in &source.missing_content_types {
        budget.include(path.len())?;
    }
    for owner in source.missing_targets.keys() {
        budget.include(owner.len())?;
    }
    for part in &graph.parts {
        budget.include(part.part_name.len())?;
        budget.include(part.content_type.len())?;
        budget.include(part.data_base64.len())?;
    }
    let nested = graph.parts.iter().flat_map(|part| &part.relationships);
    let missing = source.missing_targets.values().flatten();
    let edges = graph.relationships.iter().chain(nested).chain(missing);
    for edge in edges {
        budget.include(edge.id.len())?;
        budget.include(edge.kind.len())?;
        budget.include(edge.target.len())?;
    }
    Ok(())
}

pub(crate) fn retain_control_sources(
    archive: &mut Archive<'_>,
    source: &mut Option<NativeSlicerSource>,
    sheet: &WorksheetPart,
    path: &str,
    drawing: &Element,
    types: &(BTreeMap<String, String>, BTreeMap<String, String>),
    remaining: &mut usize,
) -> Result<(), String> {
    let mut frames = Vec::new();
    let mut bindings = DrawingBindings::default();
    bindings.enter(drawing);
    let anchors = || {
        drawing
            .children
            .iter()
            .filter(|node| is_anchor(node) || node.is(MC, "AlternateContent"))
    };
    let mut dependencies = BTreeSet::new();
    let mut found = false;
    for anchor in anchors() {
        frames.clear();
        collect_scoped(anchor, None, None, &mut frames, &mut bindings)?;
        if frames.is_empty() {
            continue;
        }
        found = true;
        dependencies.extend(package::references(anchor));
    }
    if !found {
        return Ok(());
    }
    let source = source.get_or_insert_with(NativeSlicerSource::default);
    let mut budget = Budget {
        remaining: *remaining,
    };
    let id = sheet.office_sheet_id;
    source
        .sheets
        .entry(id.to_string())
        .or_insert_with(|| sheet.name.clone());
    if !source
        .drawings
        .iter()
        .any(|item| item.owner == path && item.office_sheet_id == id)
    {
        // The initial control pass skips worksheets with no slicer/timeline
        // relationship, including files which also lost the MIME override.
        append_anchors(
            anchors().map(|anchor| drawing.detached_child(anchor)),
            &mut budget,
            path,
            id,
            &mut source.drawings,
        )?;
    }
    if !dependencies.is_empty() && !source.drawing_dependencies.contains_key(path) {
        let graph = capture(archive, path, dependencies, types)?;
        charge_drawing_graph(&mut budget, &graph)?;
        source.drawing_dependencies.insert(path.to_owned(), graph);
    }
    *remaining = budget.remaining;
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use office_io_common::unbound_slicer_sources as retained;
    use serde_json::json;
    use std::io::{Cursor, Write};

    #[test]
    fn absent_root_relationship_and_missing_nested_image_preserve_live_siblings() {
        let owner = "xl/drawings/d.xml";
        let relationships = |body: &str| {
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{body}</Relationships>"#
            )
        };
        let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
        for (name, data) in [
            (
                "xl/drawings/_rels/d.xml.rels",
                relationships(
                    r#"<Relationship Id="root" Type="urn:test:chart" Target="chart.xml"/>"#,
                ),
            ),
            ("xl/drawings/chart.xml", "<chart/>".to_owned()),
            (
                "xl/drawings/_rels/chart.xml.rels",
                relationships(
                    r#"<Relationship Id="missing" Type="urn:test:image" Target="../media/absent.png"/>
                <Relationship Id="kept" Type="urn:test:image" Target="../media/present.png"/>"#,
                ),
            ),
            ("xl/media/present.png", "abc".to_owned()),
        ] {
            writer
                .start_file(name, zip::write::SimpleFileOptions::default())
                .unwrap();
            writer.write_all(data.as_bytes()).unwrap();
        }
        let bytes = writer.finish().unwrap().into_inner();
        let mut archive = Archive::new(Cursor::new(bytes.as_slice())).unwrap();
        let defaults = BTreeMap::from([
            ("xml".into(), "application/xml".into()),
            ("png".into(), "image/png".into()),
        ]);
        let graph = capture(
            &mut archive,
            owner,
            BTreeSet::from(["root".into(), "absent".into()]),
            &(defaults, BTreeMap::new()),
        )
        .unwrap();
        assert_eq!(graph.graph.parts.len(), 2);
        assert!(graph.missing_ids.contains("absent"));
        let mut budget = Budget { remaining: 4096 };
        charge_drawing_graph(&mut budget, &graph).expect("test graph fits");
        let used = 4096 - budget.remaining;
        let mut reduced = Budget {
            remaining: used - 1,
        };
        assert!(
            charge_drawing_graph(&mut reduced, &graph).is_err(),
            "a missing edge must not escape the shared source budget"
        );
        let mut sibling = Budget { remaining: used };
        charge_drawing_graph(&mut sibling, &graph).expect("an exact budget is valid");
        assert_eq!(
            sibling.remaining, 0,
            "all retained source strings are charged"
        );
        let anchor = format!(
            r#"<anchor xmlns:r="{}" r:id="root" r:embed="absent"/>"#,
            package::REL_NS
        );
        let input = json!({"nativeSlicers":{"sheets":{"1":"Data"},"drawingDependencies":{(owner):graph},
            "drawings":[{"owner":owner,"order":0,"officeSheetId":1,"xml":anchor}]},"nativeSlicerUnbound":{"drawings":[0]}});
        let stored = retained::encode(&input).unwrap().unwrap();
        let records = retained::decode(std::str::from_utf8(&stored).unwrap()).unwrap();
        let mut value = serde_json::to_value(&records).unwrap();
        let source = &mut value[0]["drawingDependencies"][owner];
        assert_eq!(
            source["missingTargets"]["xl/drawings/chart.xml"][0]["target"],
            "../media/absent.png"
        );
        assert_eq!(source["graph"]["parts"][1]["dataBase64"], "YWJj");
        assert_eq!(
            retained::encode(&json!({"unboundSlicerSources":records}))
                .unwrap()
                .unwrap(),
            stored
        );
        source["missingTargets"]["xl/drawings/chart.xml"][0]["target"] =
            json!("../media/present.png");
        assert!(retained::decode(&value.to_string()).is_err());
    }

    #[test]
    fn undeclared_media_keeps_bytes_and_its_absent_content_type_without_reactivating() {
        let owner = "xl/drawings/book.xml";
        let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
        for (name, data) in [
            (
                "xl/drawings/_rels/book.xml.rels",
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r" Type="urn:test:image" Target="../media/figure.bin"/></Relationships>"#,
            ),
            ("xl/media/figure.bin", "abc"),
        ] {
            writer
                .start_file(name, zip::write::SimpleFileOptions::default())
                .expect("start test part");
            writer.write_all(data.as_bytes()).expect("write test part");
        }
        let bytes = writer.finish().expect("finish test archive").into_inner();
        let mut archive = Archive::new(Cursor::new(bytes.as_slice())).expect("read test archive");
        let graph = capture(
            &mut archive,
            owner,
            BTreeSet::from(["r".into()]),
            &Default::default(),
        )
        .expect("retain untyped image");
        let mut native = NativeSlicerSource::default();
        native.drawing_dependencies.insert(owner.into(), graph);
        assert!(
            native.incomplete_control_graph(owner),
            "author group proof must not run on an incomplete graph"
        );
        let anchor = format!(r#"<anchor xmlns:r="{}" r:embed="r"/>"#, package::REL_NS);
        let input = json!({"nativeSlicers":{"sheets":{"1":"Data"},"drawingDependencies":native.drawing_dependencies,
            "drawings":[{"owner":owner,"order":0,"officeSheetId":1,"xml":anchor}]},"nativeSlicerUnbound":{"drawings":[0]}});
        let retained = retained::encode(&input)
            .expect("save inert source")
            .expect("source present");
        let mut value: serde_json::Value = serde_json::from_slice(&retained).expect("read source");
        let source = &mut value[0]["drawingDependencies"][owner];
        assert_eq!(
            source["missingContentTypes"][0], "xl/media/figure.bin",
            "missing MIME must survive"
        );
        assert_eq!(
            source["graph"]["parts"][0]["dataBase64"], "YWJj",
            "unknown bytes must survive"
        );
        source["graph"]["parts"][0]["contentType"] = json!("image/png");
        assert!(
            retained::decode(&value.to_string()).is_err(),
            "a fabricated type cannot replace the missing one"
        );
    }

    #[test]
    fn only_extension_without_anchor_or_mime_still_has_an_inert_owner() {
        let mut native = None;
        let mut remaining = super::super::MAX_SOURCE_BYTES;
        let sheet = WorksheetPart {
            workbook_index: 0,
            office_sheet_id: 4,
            name: "Report".into(),
            path: "xl/worksheets/solo.xml".into(),
            visible: "visible".into(),
        };
        let node = super::super::xml::parse(&format!(r#"<ext xmlns="{}" xmlns:x="{}" uri="{{A8765BA9-456A-4DAB-B4F3-ACF838C121DE}}"><x:slicerList><x:slicer/></x:slicerList></ext>"#,
            super::super::xml::MAIN_NAMESPACE, super::super::xml::X14_NAMESPACE)).unwrap();
        for _ in 0..2 {
            retain_extensions(
                &mut native,
                &sheet.path,
                Some(&sheet),
                std::slice::from_ref(&node),
                &mut remaining,
            )
            .unwrap();
        }
        let source = native.unwrap();
        assert_eq!(source.extensions.len(), 1);
        assert_eq!(source.sheets["4"], "Report");
        assert!(source.views.is_empty());
        assert!(source.detached_extensions.contains(&0));
    }
}
