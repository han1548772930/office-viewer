//! Docs placement/provenance is independent of the shared shape paint engine.
use serde::{Deserialize,Serialize};
use serde_json::Value;
use crate::{conditional_format_xml as xml,sheet_shape};
#[path = "document_shape_text_paint.rs"]
pub mod text_paint;
pub const SOURCE_NS:&str="urn:office-studio:document-shapes:1";
pub const SOURCE_PART:&str="customXml/officeDocumentShapes.xml";
pub const WORD_NS:&str="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
pub const WP_NS:&str="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
pub const WP14_NS:&str="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing";
pub const WPS_NS:&str="http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
pub const WPG_NS:&str="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup";
#[derive(Debug,Serialize,Deserialize)]
#[serde(rename_all="camelCase",deny_unknown_fields)]
pub struct Projection {pub part_name:String,pub native_id:u32,pub fingerprint:String,pub resources:Vec<sheet_shape::Resource>,pub author:Value,#[serde(default,skip_serializing_if="Option::is_none")]pub theme_fingerprint:Option<String>,#[serde(default,skip_serializing_if="Option::is_none")]pub package_fingerprint:Option<String>}
#[derive(Debug,Serialize,Deserialize)]
#[serde(rename_all="camelCase",deny_unknown_fields)]
pub struct GroupProjection {pub part_name:String,pub native_id:u32,pub fingerprint:String,pub resources:Vec<sheet_shape::Resource>,pub authors:Vec<Value>,pub state:Value,pub child_ids:std::collections::BTreeMap<String,u32>,#[serde(default,skip_serializing_if="Vec::is_empty")]pub images:Vec<Value>,#[serde(default,skip_serializing_if="std::collections::BTreeMap::is_empty")]pub image_ids:std::collections::BTreeMap<String,u32>,#[serde(default,skip_serializing_if="Vec::is_empty")]pub charts:Vec<Value>,#[serde(default,skip_serializing_if="std::collections::BTreeMap::is_empty")]pub chart_ids:std::collections::BTreeMap<String,u32>,#[serde(default,skip_serializing_if="Option::is_none")]pub theme_fingerprint:Option<String>,#[serde(default,skip_serializing_if="Option::is_none")]pub package_fingerprint:Option<String>}
#[derive(Debug,Default,Serialize,Deserialize)]
#[serde(rename_all="camelCase",deny_unknown_fields)]
pub struct Source {pub version:u32,pub projections:Vec<Projection>,#[serde(default,skip_serializing_if="Vec::is_empty")]pub groups:Vec<GroupProjection>,#[serde(default,skip_serializing_if="Option::is_none")]pub drawing_state:Option<Value>}
pub fn semantic(author:&Value)->Value{
    let mut value=author.clone();if let Some(value)=value.as_object_mut(){for key in ["id","metadata","officeShapeGeometry","officeShapeTransform","officeShapeUnmapped","officeSmartArtShapes"]{value.remove(key);}}
    if let Some(placement)=value.get_mut("placement").and_then(Value::as_object_mut){placement.remove("anchor");placement.remove("host");}value
}
impl Source{
    pub fn to_xml(&self)->Result<String,String>{let json=serde_json::to_string(self).map_err(|e|e.to_string())?;if json.len()>sheet_shape::MAX_BYTES{return Err("DOCUMENT_SHAPE_LIMIT: author source exceeds 32 MiB".into());}Ok(format!("<os:documentShapes xmlns:os=\"{SOURCE_NS}\">{}</os:documentShapes>",xml::escape(&json)))}
    pub fn from_xml(value:&str)->Result<Self,String>{
        let root=xml::parse(value)?;
        if !root.is(SOURCE_NS,"documentShapes")||!root.children.is_empty()||root.text.len()>sheet_shape::MAX_BYTES{return Err("DOCUMENT_SHAPE_SOURCE_INVALID: invalid author source".into());}
        let source:Self=serde_json::from_str(&root.text).map_err(|error|error.to_string())?;
        let count=source.groups.iter().fold(source.projections.len(),|count,group|count.saturating_add(1).saturating_add(group.authors.len()).saturating_add(group.images.len()).saturating_add(group.charts.len()));
        if source.version!=1||count>sheet_shape::MAX_SHAPES{return Err("DOCUMENT_SHAPE_SOURCE_INVALID: invalid version/count".into());}
        let mut ids=std::collections::BTreeSet::new();
        for(part,id)in source.projections.iter().map(|projection|(&projection.part_name,projection.native_id)).chain(source.groups.iter().map(|group|(&group.part_name,group.native_id))){if id==0||!ids.insert((part,id)){return Err("DOCUMENT_SHAPE_SOURCE_INVALID: duplicate native projection identity".into());}}
        Ok(source)
    }
}
