//! Inert source records for native controls with no unambiguous binding.
//! Fragments are never injected into active Office XML or used to resolve URLs.
use serde::{Deserialize, Serialize};
#[path = "unbound_slicer_dependencies.rs"]
mod dependencies;
pub use dependencies::DrawingGraph;
use serde_json::Value;
use std::collections::{BTreeMap, BTreeSet};

pub const PATH: &str = "xl/officeStudio/unboundSlicers.json";
pub const REL: &str = "urn:office-studio:relationships:unbound-slicers:1";
pub const MIME: &str = "application/vnd.office-studio.unbound-slicers+json";
pub const MAX_BYTES: usize = 64 * 1024 * 1024;
const MAX_FRAGMENTS: usize = 65536;
const GROUPS: [&str; 4] = ["parts", "drawings", "extensions", "styles"];

#[derive(Debug, Serialize, Deserialize, PartialEq, Eq)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Fragment {
    owner: String,
    xml: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    path: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    relationship_id: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    relationship_type: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    extension_uri: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    office_sheet_id: Option<u32>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    order: Option<usize>,
}

#[derive(Debug, Serialize, Deserialize, PartialEq, Eq)]
#[serde(deny_unknown_fields)]
pub struct Source {
    sheets: BTreeMap<String, String>,
    fragments: BTreeMap<String, Vec<Fragment>>,
    #[serde(default, rename = "drawingDependencies", skip_serializing_if = "BTreeMap::is_empty")]
    drawing_dependencies: BTreeMap<String, Value>,
}

fn validate(sources: &[Source]) -> Result<(), String> {
    let mut remaining = MAX_FRAGMENTS;
    for source in sources {
        if source.fragments.is_empty() || source.sheets.len() > MAX_FRAGMENTS {
            return Err("Invalid unbound slicer source".into());
        }
        dependencies::validate(source)?;
        for (group, fragments) in &source.fragments {
            if !GROUPS.contains(&group.as_str())
                || fragments.is_empty()
                || fragments.len() > remaining
            {
                return Err("Invalid unbound slicer fragment count or group".into());
            }
            remaining -= fragments.len();
            for item in fragments {
                if item.owner.is_empty()
                    || item.xml.is_empty()
                    || (group == "parts"
                        && (item.path.is_none()
                            || item.relationship_type.is_none()
                            || item.relationship_id.is_none()))
                    || (group == "drawings"
                        && (item.office_sheet_id.is_none() || item.order.is_none()))
                {
                    return Err("Incomplete unbound slicer fragment".into());
                }
            }
        }
    }
    Ok(())
}

pub fn decode(text: &str) -> Result<Vec<Source>, String> {
    if text.len() > MAX_BYTES {
        return Err("Unbound slicer source exceeds limit".into());
    }
    let sources = serde_json::from_str::<Vec<Source>>(text).map_err(|e| e.to_string())?;
    validate(&sources)?;
    Ok(sources)
}

/// Only the native part relationships and XML are retained. Derived member
/// caches, editable models and display state are never restored from this part.
pub fn encode(metadata: &Value) -> Result<Option<Vec<u8>>, String> {
    let mut sources = match metadata.get("unboundSlicerSources") {
        Some(entries) => {
            serde_json::from_value::<Vec<Source>>(entries.clone()).map_err(|e| e.to_string())?
        }
        None => Vec::new(),
    };
    let native = &metadata["nativeSlicers"];
    let mut indexes = metadata.get("nativeSlicerUnbound").cloned();
    // Extensions whose relationship disappeared have no part owner in the
    // binding index. Merge their original ordinals without inventing a part.
    if let Some(detached) = native.get("detachedExtensions") {
        let detached = detached.as_array().ok_or("Invalid detached slicer extensions")?;
        if !detached.is_empty() {
            let selection = indexes.get_or_insert_with(|| Value::Object(Default::default()))
                .as_object_mut().ok_or("Invalid slicer indexes")?;
            let array = selection.entry("extensions").or_insert_with(|| Value::Array(Vec::new()))
                .as_array_mut().ok_or("Invalid slicer extension indexes")?;
            let mut seen = array.iter().filter_map(Value::as_u64).collect::<BTreeSet<_>>();
            for item in detached {
                if seen.insert(item.as_u64().ok_or("Invalid detached extension index")?) {
                    array.push(item.clone());
                }
            }
            array.sort_by_key(Value::as_u64);
        }
    }
    if let Some(indexes) = indexes {
        let sheets = serde_json::from_value(native["sheets"].clone()).map_err(|e| e.to_string())?;
        let mut fragments = BTreeMap::new();
        for (group, selected) in indexes.as_object().ok_or("Invalid slicer indexes")? {
            if !GROUPS.contains(&group.as_str()) {
                return Err("Unknown slicer fragment group".into());
            }
            let mut seen = BTreeSet::new();
            let mut items = Vec::new();
            for index in selected
                .as_array()
                .ok_or("Invalid slicer fragment indexes")?
            {
                let index = index
                    .as_u64()
                    .and_then(|n| usize::try_from(n).ok())
                    .ok_or("Invalid slicer fragment index")?;
                if !seen.insert(index) || seen.len() > MAX_FRAGMENTS {
                    return Err("Duplicate or excessive slicer fragment indexes".into());
                }
                let item = native[group].get(index).ok_or("Missing slicer fragment")?;
                let string = |key: &str| item[key].as_str().map(str::to_owned);
                items.push(Fragment {
                    owner: string("owner").ok_or("Missing slicer owner")?,
                    xml: string("xml").ok_or("Missing slicer XML")?,
                    path: string("path"),
                    relationship_id: string("relationshipId"),
                    relationship_type: string("relationshipType"),
                    extension_uri: string("extensionUri"),
                    office_sheet_id: item["officeSheetId"]
                        .as_u64()
                        .and_then(|id| u32::try_from(id).ok()),
                    order: item["order"].as_u64().and_then(|n| usize::try_from(n).ok()),
                });
            }
            if !items.is_empty() {
                fragments.insert(group.clone(), items);
            }
        }
        let drawing_dependencies = dependencies::select(native, &fragments)?;
        sources.push(Source { sheets, fragments, drawing_dependencies });
    }
    if sources.is_empty() {
        return Ok(None);
    }
    validate(&sources)?;
    let bytes = serde_json::to_vec(&sources).map_err(|e| e.to_string())?;
    if bytes.len() > MAX_BYTES {
        return Err("Unbound slicer source exceeds limit".into());
    }
    Ok(Some(bytes))
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    #[test]
    fn invalid_selection_cannot_silently_drop_or_duplicate_a_fragment() {
        let source = json!({"sheets":{}, "styles":[{"owner":"xl/styles.xml","xml":"<ext/>"}]});
        for invalid in [
            json!([0, 0]),
            json!([1]),
            json!([0.5]),
            json!([-1]),
            json!(null),
        ] {
            assert!(
                encode(&json!({"nativeSlicers":source,"nativeSlicerUnbound":{"styles":invalid}}))
                    .is_err()
            );
        }
        assert!(decode(r#"[{"sheets":{},"fragments":{"other":[]}}]"#).is_err());
        assert!(encode(&json!({"nativeSlicers":source})).unwrap().is_none());
    }
    #[test]
    fn detached_extension_survives_without_a_control_part_or_an_index() {
        let wrapper = json!({"owner":"xl/worksheets/missing.xml","xml":"<ext/>"});
        let source = json!({"sheets":{"1":"Report"}, "extensions":[wrapper], "detachedExtensions":[0]});
        for indexes in [None, Some(json!({"extensions":[0]}))] {
            let mut metadata = json!({"nativeSlicers":source});
            if let Some(indexes) = indexes { metadata["nativeSlicerUnbound"] = indexes; }
            let bytes = encode(&metadata).unwrap().unwrap();
            let result = decode(std::str::from_utf8(&bytes).unwrap()).unwrap();
            assert_eq!(result[0].fragments["extensions"].len(), 1);
            assert!(!result[0].fragments.contains_key("parts"));
        }
    }

    #[test]
    fn isolated_anchors_keep_only_reachable_relationships_and_shared_targets_twice() {
        let owner = "xl/drawings/custom.xml";
        let edge = |id: &str, target: &str| json!({"id":id,"kind":"urn:test:image","target":target,"external":false});
        let anchor = |order, id: &str| json!({"owner":owner,"officeSheetId":7,"order":order,
            "xml":format!(r#"<pic xmlns:r="{}" r:embed="{id}"/>"#,crate::document_drawing_package::REL_NS)});
        let graph = json!({"version":1,"ownerPart":owner,"relationships":[edge("keep", "a.xml"),
                edge("also", "../media/shared.png"), edge("skip", "../media/other.png")],
            "parts":[{"partName":"xl/drawings/a.xml","contentType":"application/xml","dataBase64":"PGEvPg==",
                "relationships":[edge("nested","../media/shared.png")]},
                {"partName":"xl/media/shared.png","contentType":"image/png","dataBase64":"AQID"},
                {"partName":"xl/media/other.png","contentType":"image/png","dataBase64":"BAUG"}]});
        let metadata = json!({"nativeSlicers":{"sheets":{"7":"Control"},"drawings":[anchor(0,"keep"),anchor(1,"also"),anchor(2,"skip")],
            "drawingDependencies":{(owner):graph}},"nativeSlicerUnbound":{"drawings":[0,1]}});
        let bytes = encode(&metadata).unwrap().unwrap();
        let decoded = decode(std::str::from_utf8(&bytes).unwrap()).unwrap();
        let saved = &decoded[0].drawing_dependencies[owner];
        assert_eq!(saved["parts"].as_array().unwrap().len(), 2);
        assert_eq!(saved["parts"][1]["dataBase64"], "AQID");
        assert_eq!(saved["relationships"].as_array().unwrap().len(), 2);
        assert_eq!(encode(&json!({"unboundSlicerSources":decoded})).unwrap().unwrap(), bytes);
        for replacement in [graph, json!({"version":1,"ownerPart":owner,"relationships":[],"parts":[]})] {
            let mut invalid = serde_json::to_value(&decoded).unwrap();
            invalid[0]["drawingDependencies"][owner] = replacement;
            assert!(decode(&invalid.to_string()).is_err());
        }
        let mut invalid = metadata.clone();
        invalid["nativeSlicers"]["drawingDependencies"][owner]["relationships"][0]["target"] = json!("../../../escaped.xml");
        assert!(encode(&invalid).is_err());
    }
}
