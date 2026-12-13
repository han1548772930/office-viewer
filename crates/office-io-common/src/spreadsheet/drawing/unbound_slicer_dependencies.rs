//! Isolated drawing resources are selected by owner and relationship ID. The
//! same target can belong to a surviving picture and a control fallback.
use super::{Fragment, Source, Value};
use serde::{Deserialize, Serialize};
use crate::{conditional_format_xml as xml, document_custom_xml as opc, document_drawing_package as native};
use std::collections::{BTreeMap, BTreeSet};

/// The complete, loadable graph stays separate from inert relationship
/// fragments. Never synthesize empty resources or consult external targets.
#[derive(Debug, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DrawingGraph {
    pub graph: native::Package,
    #[serde(default, skip_serializing_if = "BTreeSet::is_empty")]
    pub missing_ids: BTreeSet<String>,
    #[serde(default, skip_serializing_if = "BTreeMap::is_empty")]
    pub missing_targets: BTreeMap<String, Vec<native::Relationship>>,
    /// Original bytes had neither an override nor a default OPC content type.
    #[serde(default, skip_serializing_if = "BTreeSet::is_empty")]
    pub missing_content_types: BTreeSet<String>,
}

impl DrawingGraph {
    fn parse(value: &Value) -> Result<Self, String> {
        if value.get("graph").is_some() {
            return Self::deserialize(value).map_err(|error| error.to_string());
        }
        let graph = native::Package::deserialize(value).map_err(|error| error.to_string())?;
        Ok(Self { graph, missing_ids: Default::default(), missing_targets: Default::default(),
            missing_content_types: Default::default() })
    }

    fn into_value(self) -> Result<Value, String> {
        if self.missing_ids.is_empty() && self.missing_targets.is_empty() && self.missing_content_types.is_empty() {
            serde_json::to_value(self.graph)
        } else { serde_json::to_value(self) }.map_err(|error| error.to_string())
    }

    fn lengths(&self) -> (usize, usize, usize, usize, usize, usize) {
        (self.graph.parts.len(), self.graph.relationships.len(), self.missing_ids.len(),
            self.missing_targets.len(), self.missing_targets.values().map(Vec::len).sum(),
            self.missing_content_types.len())
    }

    fn validate_missing(&self) -> Result<(), String> {
        let owner = &self.graph.owner_part;
        let mut names = BTreeSet::new();
        for part in &self.graph.parts {
            if self.missing_content_types.contains(&part.part_name) && part.content_type != "application/octet-stream" {
                return Err("Untyped drawing resource must remain inert".into());
            }
            names.insert(opc::part_name_key(&part.part_name)?);
        }
        let mut count = self.missing_ids.len();
        let owners = std::iter::once((owner, &self.graph.relationships))
            .chain(self.graph.parts.iter().map(|part| (&part.part_name, &part.relationships)));
        for (path, edges) in owners {
            let mut used: BTreeSet<_> = edges.iter().map(|edge| &edge.id).collect();
            if path == owner {
                for id in &self.missing_ids {
                    if id.is_empty() || id.len() > 4096 || !used.insert(id) { return Err("Invalid dangling drawing ID".into()); }
                }
            }
            let Some(orphans) = self.missing_targets.get(path) else { continue; };
            if orphans.is_empty() { return Err("Empty drawing dependency record".into()); }
            count += orphans.len();
            for edge in orphans {
                if edge.external || edge.id.is_empty() || edge.id.len() > 4096 || !used.insert(&edge.id)
                    || edge.kind.is_empty() || edge.kind.len() > 4096
                    || names.contains(&opc::part_name_key(&opc::resolve_target(path, &edge.target)?)?)
                { return Err("Invalid missing drawing target".into()); }
            }
        }
        if count > native::MAX_PARTS { return Err("Excessive missing drawing dependencies".into()); }
        Ok(())
    }
}

fn roots(fragments: &BTreeMap<String, Vec<Fragment>>, owner: &str) -> Result<BTreeSet<String>, String> {
    let mut ids = BTreeSet::new();
    let mut visited = BTreeSet::new();
    for anchor in fragments.get("drawings").into_iter().flatten().filter(|item| item.owner == owner) {
        if visited.insert(anchor.xml.as_str()) {
            ids.extend(native::references(&xml::parse(&anchor.xml)?));
        }
    }
    Ok(ids)
}

fn selected(mut source: DrawingGraph, owner: &str, ids: &BTreeSet<String>) -> Result<DrawingGraph, String> {
    let graph = &mut source.graph;
    if graph.owner_part != owner { return Err("Slicer dependency owner mismatch".into()); }
    graph.relationships.retain(|edge| ids.contains(&edge.id));
    source.missing_ids.retain(|id| ids.contains(id));
    if let Some(edges) = source.missing_targets.get_mut(owner) {
        edges.retain(|edge| ids.contains(&edge.id));
        if edges.is_empty() { source.missing_targets.remove(owner); }
    }
    let referenced = graph.relationships.iter().map(|edge| &edge.id)
        .chain(source.missing_targets.get(owner).into_iter().flatten().map(|edge| &edge.id))
        .chain(&source.missing_ids).collect::<BTreeSet<_>>();
    if referenced.len() != ids.len() { return Err("Missing slicer drawing dependency".into()); }
    let mut available = BTreeMap::new();
    for part in std::mem::take(&mut graph.parts) {
        if available.insert(opc::part_name_key(&part.part_name)?, part).is_some() {
            return Err("Duplicate slicer drawing dependency".into());
        }
    }
    let mut needed = BTreeSet::new();
    let mut pending = Vec::new();
    let mut enqueue = |owner: &str, edges: &[native::Relationship], pending: &mut Vec<String>| -> Result<(), String> {
        for edge in edges.iter().filter(|edge| !edge.external) {
            let key = opc::part_name_key(&opc::resolve_target(owner, &edge.target)?)?;
            if needed.insert(key.clone()) { pending.push(key); }
        }
        Ok(())
    };
    enqueue(owner, &graph.relationships, &mut pending)?;
    while let Some(key) = pending.pop() {
        let part = available.remove(&key).ok_or("Missing slicer drawing dependency part")?;
        enqueue(&part.part_name, &part.relationships, &mut pending)?;
        graph.parts.push(part);
    }
    graph.parts.sort_by(|left, right| left.part_name.cmp(&right.part_name));
    let owners: BTreeSet<_> = graph.parts.iter().map(|part| part.part_name.as_str()).collect();
    source.missing_targets.retain(|path, _| path == owner || owners.contains(path.as_str()));
    source.missing_content_types.retain(|path| owners.contains(path.as_str()));
    source.validate_missing()?;
    Ok(source)
}

pub(super) fn select(native: &Value, fragments: &BTreeMap<String, Vec<Fragment>>) -> Result<BTreeMap<String, Value>, String> {
    let mut result = BTreeMap::new();
    let Some(graphs) = native.get("drawingDependencies") else { return Ok(result); };
    let graphs = graphs.as_object().ok_or("Invalid slicer dependency map")?;
    let owners: BTreeSet<_> = fragments.get("drawings").into_iter().flatten().map(|item| item.owner.as_str()).collect();
    for owner in owners {
        let ids = roots(fragments, owner)?;
        if ids.is_empty() { continue; }
        let value = graphs.get(owner).ok_or("Missing slicer dependency owner")?;
        let graph = DrawingGraph::parse(value)?;
        let graph = selected(graph, owner, &ids)?;
        result.insert(owner.to_owned(), graph.into_value()?);
    }
    Ok(result)
}

pub(super) fn validate(source: &Source) -> Result<(), String> {
    for (owner, value) in &source.drawing_dependencies {
        let ids = roots(&source.fragments, owner)?;
        if ids.is_empty() { return Err("Unreferenced slicer dependency owner".into()); }
        let graph = DrawingGraph::parse(value)?;
        let sizes = graph.lengths();
        let graph = selected(graph, owner, &ids)?;
        if sizes != graph.lengths() {
            return Err("Unreferenced slicer dependency".into());
        }
        graph.graph.validate()?;
    }
    Ok(())
}
