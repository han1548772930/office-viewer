//! Inert source records for native controls with no unambiguous binding.
//! Fragments are never injected into active Office XML or used to resolve URLs.
use serde::{Deserialize, Serialize};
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
}

fn validate(sources: &[Source]) -> Result<(), String> {
    let mut remaining = MAX_FRAGMENTS;
    for source in sources {
        if source.fragments.is_empty() || source.sheets.len() > MAX_FRAGMENTS {
            return Err("Invalid unbound slicer source".into());
        }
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
    if let Some(indexes) = metadata.get("nativeSlicerUnbound") {
        let native = &metadata["nativeSlicers"];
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
        sources.push(Source { sheets, fragments });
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
}
