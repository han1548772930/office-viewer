//! Canonical worksheet shapes and their actual DrawingML projection.
//! The original author is restored only when the current native object and all
//! its relationships still prove the projection. JSON alone is never a drawing.
use serde::{Deserialize, Serialize};
use serde_json::{Value, json};
use std::collections::BTreeMap;
use crate::conditional_format_xml::{self as xml, Element};
use crate::office_embed::{EmbeddedAnchor, NAMESPACE as EMBED_NAMESPACE, SHEET_DRAWING_KEY};

#[path = "sheet_shape_geometry.rs"] pub mod geometry;
#[path = "sheet_shape_path_strokes.rs"] pub mod path_strokes;
#[path = "sheet_shape_paint.rs"] pub mod paint;
#[path = "sheet_shape_text_warp.rs"] mod text_warp;
#[path = "sheet_shape_read.rs"] pub mod native;
#[path = "sheet_shape_group_read.rs"] pub mod native_groups;
#[path = "sheet_shape_smart_art.rs"]mod smart_art;

pub const DRAWING_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
pub const MAIN_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
pub const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
pub const SOURCE_NS: &str = "urn:office-studio:sheet-shapes:1";
pub const SOURCE_PART: &str = "customXml/officeSheetShapes.xml";
pub const MAX_BYTES: usize = 32 * 1024 * 1024;
pub const MAX_SHAPES: usize = 10000;

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Shape {
    pub id: String, pub geometry: Affine, pub source: Value,
    /// Only the worksheet host sets this field. Docs adapters use the same
    /// geometry/paint engine without inventing or persisting a worksheet ID.
    #[serde(default,skip_serializing_if="Option::is_none")] pub sheet_id: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")] pub name: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")] pub description: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")] pub visible: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")] pub selectable: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")] pub placement: Option<Value>,
    #[serde(default, skip_serializing_if = "Option::is_none")] pub shape_data: Option<Value>,
    #[serde(default, skip_serializing_if = "Option::is_none")] pub metadata: Option<Value>,
    // Detached export-only numeric geometry. Never a second persisted author.
    #[serde(default, skip_serializing)] pub office_shape_geometry: Option<Value>,
    #[serde(default, skip_serializing)] pub office_shape_transform: Option<Affine>,
    #[serde(default, skip_serializing)] pub office_shape_unmapped: Vec<String>,
    #[serde(default, skip_serializing)] pub office_smart_art_shapes: Vec<Shape>,
}
#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct Affine { pub width: f64, pub height: f64, pub matrix: Matrix }
#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct Matrix { pub a: f64, pub b: f64, pub c: f64, pub d: f64, pub e: f64, pub f: f64 }
impl Affine {
    pub fn validate(&self) -> Result<(),String> {
        let m = &self.matrix;
        if ![self.width,self.height,m.a,m.b,m.c,m.d,m.e,m.f].iter().all(|v| v.is_finite() && v.abs() <= 1e9)
            || self.width <= 0.0 || self.height <= 0.0 || (m.a*m.d-m.b*m.c).abs() < 1e-12 { return Err(invalid("invalid affine geometry")); }
        Ok(())
    }
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Resource {
    pub id: String, pub kind: String,
    #[serde(default, skip_serializing_if = "Option::is_none")] pub target: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")] pub mime_type: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")] pub data_base64: Option<String>,
}
impl Resource {
    pub fn fingerprint(&self) -> Result<String,String> {
        Ok(crate::sheet_watermark::media_fingerprint(&serde_json::to_vec(self).map_err(|e| invalid(&e.to_string()))?))
    }
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Projection {
    pub office_sheet_id: u32, pub native_id: u32, pub fingerprint: String, pub author: Shape,
    #[serde(default,skip_serializing_if="Option::is_none")] pub theme_fingerprint: Option<String>,
}
#[derive(Debug, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Source {
    pub version: u32, pub projections: Vec<Projection>,
    #[serde(default,skip_serializing_if="Vec::is_empty")] pub groups: Vec<GroupProjection>,
    #[serde(default,skip_serializing_if="Vec::is_empty")] pub retained_anchors: Vec<RetainedAnchorProjection>,
}
#[derive(Debug,Serialize,Deserialize)]
#[serde(rename_all="camelCase",deny_unknown_fields)]
pub struct GroupProjection {pub office_sheet_id:u32,pub fingerprint:String,pub resource_fingerprints:Vec<(String,String)>,pub native_group_ids:Vec<u32>,pub state:Value}
#[derive(Debug,Serialize,Deserialize)]
#[serde(rename_all="camelCase",deny_unknown_fields)]
pub struct RetainedAnchorProjection {pub office_sheet_id:u32,pub native_id:u32,pub fingerprint:String,pub source:native::NativeAnchor}
impl Source {
    pub fn to_xml(&self) -> Result<String,String> {
        let value = serde_json::to_string(self).map_err(|e| invalid(&e.to_string()))?;
        if value.len() > MAX_BYTES { return Err(limit("shape author source exceeds 32 MiB")); }
        Ok(format!("<os:sheetShapes xmlns:os=\"{SOURCE_NS}\">{}</os:sheetShapes>",xml::escape(&value)))
    }
    pub fn from_xml(source: &str) -> Result<Self,String> {
        if source.len() > MAX_BYTES * 6 { return Err(limit("shape author XML exceeds budget")); }
        let root = xml::parse(source)?;
        if !root.is(SOURCE_NS,"sheetShapes") || !root.children.is_empty() || root.text.len() > MAX_BYTES { return Err(invalid("invalid shape source root")); }
        let result: Self = serde_json::from_str(&root.text).map_err(|e| invalid(&e.to_string()))?;
        if result.version != 1 || result.projections.len() > MAX_SHAPES || result.groups.len()>MAX_SHAPES || result.retained_anchors.len()>MAX_SHAPES { return Err(invalid("invalid shape source version/count")); }
        let mut ids = std::collections::BTreeSet::new();
        for row in &result.projections { row.author.validate()?; if !ids.insert((row.office_sheet_id,row.native_id)) { return Err(invalid("duplicate native shape author")); } }
        let mut groups=std::collections::BTreeSet::new();for group in &result.groups{if !groups.insert(group.office_sheet_id)||group.state.get("version").and_then(Value::as_u64)!=Some(1)||group.native_group_ids.len()>MAX_SHAPES{return Err(invalid("invalid or duplicate group author proof"));}}
        let mut retained=std::collections::BTreeSet::new();for entry in &result.retained_anchors{if !retained.insert((entry.office_sheet_id,entry.native_id))||entry.source.version!=1{return Err(invalid("invalid retained native group proof"));}for shape in &entry.source.retained_authors{shape.validate()?;}}
        Ok(result)
    }
}
pub fn invalid(message: &str) -> String { format!("SHEET_SHAPE_NATIVE_INVALID: {message}") }
pub fn limit(message: &str) -> String { format!("SHEET_SHAPE_NATIVE_LIMIT: {message}") }
pub fn string<'a>(value: &'a Value, key: &str, default: &'a str) -> &'a str { value.get(key).and_then(Value::as_str).unwrap_or(default) }
pub fn number(value: &Value,key: &str,default: f64) -> Result<f64,String> {
    match value.get(key) { None | Some(Value::Null) => Ok(default), Some(value) => value.as_f64().filter(|v| v.is_finite() && v.abs() <= 1e9).ok_or_else(|| invalid(&format!("invalid {key}"))) }
}
pub fn flag(value: &Value,key: &str,default: bool) -> bool { value.get(key).and_then(Value::as_bool).unwrap_or(default) }
pub fn emu(value: f64) -> Result<i64,String> {
    let value = value * 9525.0;
    if !value.is_finite() || value.abs() > 27_273_042_316_900.0 { return Err(limit("DrawingML coordinate exceeds Office bounds")); }
    Ok(value.round() as i64)
}
pub fn angle(value: f64) -> i64 { (value.rem_euclid(360.0) * 60000.0).round() as i64 }
pub fn semantic(shape: &Shape) -> Result<Value,String> {
    let mut value = serde_json::to_value(shape).map_err(|e| invalid(&e.to_string()))?;
    let map = value.as_object_mut().unwrap(); for key in ["metadata","id","sheetId"] { map.remove(key); } Ok(value)
}
impl Shape {
    pub fn native_slots(&self)->Result<usize,String>{
        let mut count=1usize + path_strokes::count(self)?;for child in &self.office_smart_art_shapes{count=count.checked_add(child.native_slots()?).ok_or_else(||limit("SmartArt native object counter overflow"))?;if count>MAX_SHAPES{return Err(limit("SmartArt cache exceeds 10000 native objects"));}}Ok(count)
    }
    pub fn validate(&self) -> Result<(),String> {
        if self.id.trim().is_empty() || self.id.len()>4096 || self.sheet_id.as_ref().is_some_and(|id|id.trim().is_empty()) { return Err(invalid("shape identity is empty")); }
        self.geometry.validate()?;
        if let Some(frame) = &self.office_shape_transform { frame.validate()?; }
        if !matches!(string(&self.source,"kind",""),"preset"|"custom"|"path") { return Err(invalid("invalid geometry source")); }
        if let Some(data) = &self.shape_data { if data.get("version").and_then(Value::as_u64) != Some(1) { return Err(invalid("invalid shape appearance version")); } }
        if serde_json::to_vec(self).map_err(|e| invalid(&e.to_string()))?.len() > MAX_BYTES { return Err(limit("shape author exceeds 32 MiB")); }
        Ok(())
    }
}
pub fn fingerprint(anchor: &Element, resources: &[Resource]) -> Result<String,String> {
    let mut values = resources.iter().map(|r| Ok((r.id.as_str(),r.fingerprint()?))).collect::<Result<Vec<_>,String>>()?;
    values.sort();
    Ok(crate::sheet_watermark::media_fingerprint(&serde_json::to_vec(&(anchor.fingerprint(),values)).map_err(|e| invalid(&e.to_string()))?))
}
#[derive(Debug)]
pub struct NativeShape { pub anchor: String, pub resources: Vec<Resource>, pub unmapped: Vec<String> }
pub fn write(shape: &Shape, native_id: u32, ids: &BTreeMap<String,u32>) -> Result<NativeShape,String> {
    shape.validate()?;
    if let Some(native) = native::replay(shape,native_id,ids)? { return Ok(native); }
    if shape.shape_data.as_ref().and_then(|data|data.get("smartArt")).is_some(){return smart_art::write(shape,native_id,ids);}
    let data = shape.shape_data.as_ref().unwrap_or(&Value::Null);
    let mut resources = Vec::new(); let mut unmapped = shape.office_shape_unmapped.clone();
    let frame = shape.office_shape_transform.as_ref().unwrap_or(&shape.geometry);
    let transform = geometry::transform(frame)?;
    let geometry = geometry::write(shape)?;
    let fill = paint::fill(data.get("fill").unwrap_or(&json!({"kind":"solid","color":"#4472c4"})), &mut resources)?;
    let line = paint::stroke(data.get("stroke"),data.get("connector"),&mut resources)?;
    let effects = paint::effects(data.get("effects"),&mut unmapped,&mut resources)?;
    let text = paint::text(data.get("text"),&mut resources,&mut unmapped)?;
    let connector = data.get("connector");
    let (tag,nv,connections) = if let Some(connector) = connector {
        let mut connections = String::new();
        for (key,tag) in [("start","stCxn"),("end","endCxn")] {
            if let Some(id) = connector.get(key).and_then(|v|v.get("shapeId")).and_then(Value::as_str) {
                let target = ids.get(id).ok_or_else(|| invalid("connector target is missing from its worksheet"))?;
                let index = connector[key].get("connectionIndex").and_then(Value::as_u64).unwrap_or(0);
                connections.push_str(&format!("<a:{tag} id=\"{target}\" idx=\"{index}\"/>"));
            }
        } ("cxnSp","nvCxnSpPr",connections)
    } else { ("sp","nvSpPr",String::new()) };
    let visual = if connector.is_some() { "cNvCxnSpPr" } else { "cNvSpPr" };
    let locks = if connector.is_some() { "cxnSpLocks" } else { "spLocks" };
    let name = xml::escape(shape.name.as_deref().unwrap_or(&shape.id));
    let description = xml::escape(shape.description.as_deref().unwrap_or(""));
    let embed = shape.metadata.as_ref()
        .map(|metadata| EmbeddedAnchor::from_metadata(metadata, SHEET_DRAWING_KEY))
        .transpose()?.flatten().map(|anchor| -> Result<String, String> {
            let element = anchor.element(None)?;
            Ok(format!("<a:extLst><a:ext uri=\"{EMBED_NAMESPACE}\">{element}</a:ext></a:extLst>"))
        }).transpose()?.unwrap_or_default();
    let hidden = if shape.visible == Some(false) { " hidden=\"1\"" } else { "" };
    let lock = if shape.selectable == Some(false) { format!("<a:{locks} noSelect=\"1\"/>") } else { String::new() };
    let textbox = if flag(data,"isTextBox",false) && connector.is_none() { " txBox=\"1\"" } else { "" };
    if data.get("smartArt").is_some() { unmapped.push("SHEET_SMARTART_NATIVE_DATA_MODEL_PENDING".into()); }
    if string(data,"sketch","none") != "none" { unmapped.push("SHEET_SHAPE_NATIVE_SKETCH_PENDING".into()); }
    let body = format!("<xdr:{tag}><xdr:{nv}><xdr:cNvPr id=\"{native_id}\" name=\"{name}\" descr=\"{description}\"{hidden}>{embed}</xdr:cNvPr><xdr:{visual}{textbox}>{lock}{connections}</xdr:{visual}></xdr:{nv}><xdr:spPr>{transform}{geometry}{fill}{line}{effects}</xdr:spPr>{text}</xdr:{tag}>");
    Ok(NativeShape { anchor: geometry::anchor(shape,&body,frame)?, resources, unmapped })
}
#[cfg(test)]
#[path = "sheet_shape_tests.rs"]
mod tests;
