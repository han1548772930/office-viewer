//! Open internal snapshots through the same native section reader and shared
//! migration policy as DOCX export. This never roundtrips document text via OOXML.
use office_io_common::document_section_migration::{DocumentSectionColumn,DocumentSectionColumnsSource,migrate_document_section_geometry};
use serde::Serialize;
use serde_json::Value;

#[derive(Serialize)]
#[serde(rename_all="camelCase")]
pub struct DocumentSnapshotNormalization{pub snapshot:Value,pub migrated_sections:usize}

pub fn normalize_document_snapshot_bytes(bytes:&[u8])->Result<DocumentSnapshotNormalization,String>{
    let mut snapshot:Value=serde_json::from_slice(bytes).map_err(|error|format!("DOCUMENT_SNAPSHOT_INVALID: {error}"))?;
    if snapshot.get("kind").and_then(Value::as_str)!=Some("document")||!snapshot.get("blocks").is_some_and(Value::is_array)
        ||!snapshot.get("page").is_some_and(Value::is_object){return Err("DOCUMENT_SNAPSHOT_INVALID: expected an internal document snapshot".into());}
    let migrated_sections=migrate_document_section_geometry(&mut snapshot,|xml,only_columns|{
        let fragment=if only_columns{format!("<w:sectPr xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">{xml}</w:sectPr>")}else{xml.to_owned()};
        // Legacy Duke sources inherit the canonical w vocabulary. Foreign
        // unbound prefixes remain errors; complete current capsules carry them.
        let inherited=std::collections::BTreeMap::from([("w".into(),"http://schemas.openxmlformats.org/wordprocessingml/2006/main".into())]);
        let geometry=crate::parser::section_geometry::read(Some(&fragment),&inherited)?.ok_or("DOCUMENT_SNAPSHOT_SOURCE_MISSING")?;
        if !geometry.unsupported_features.is_empty(){return Err(format!("DOCUMENT_SNAPSHOT_SOURCE_UNMAPPED: {}",geometry.unsupported_features.join(",")));}
        let source=geometry.column_source.and_then(|value|value.get("xml").and_then(Value::as_str).map(str::to_owned)).ok_or("DOCUMENT_SNAPSHOT_COLUMNS_MISSING")?;
        Ok(DocumentSectionColumnsSource{count:geometry.column_count.unwrap_or(1),gap:geometry.column_gap.unwrap_or(48.0),
            columns:geometry.column_properties.map(|columns|columns.into_iter().map(|column|DocumentSectionColumn{width:column.width,padding_end:column.padding_end}).collect()),xml:source})
    })?;
    if migrated_sections>0{
        if let Some(metadata)=snapshot.get_mut("metadata").and_then(Value::as_object_mut){
            metadata.insert("geometryStatus".into(),Value::String("native-section-geometry".into()));
            metadata.insert("geometryNote".into(),Value::String("旧快照节栏已由当前原生来源归一化；布局和 Office 互操作尚未验收。".into()));
        }
    }
    Ok(DocumentSnapshotNormalization{snapshot,migrated_sections})
}

#[cfg(test)]
#[path="document_snapshot_tests.rs"]
mod tests;
