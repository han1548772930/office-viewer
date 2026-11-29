//! Real worksheet picture projection. The canonical image stays the only
//! editable author; source restoration requires the actual current picture.
use serde::{Deserialize,Serialize};
use serde_json::{Value,json};
use std::collections::BTreeSet;
use crate::{sheet_shape as shape,conditional_format_xml::{self as xml,Element}};
#[path="sheet_image_native_merge.rs"]mod native_merge;
pub const SOURCE_NS:&str="urn:office-studio:sheet-images:1";
pub const SOURCE_PART:&str="customXml/officeSheetImages.xml";
#[derive(Debug,Serialize,Deserialize)]
#[serde(rename_all="camelCase",deny_unknown_fields)]
pub struct Projection{pub office_sheet_id:u32,pub native_id:u32,pub fingerprint:String,pub author:Value,#[serde(default,skip_serializing_if="Option::is_none")]pub parent_native_id:Option<u32>}
#[derive(Debug,Serialize,Deserialize)]
#[serde(rename_all="camelCase",deny_unknown_fields)]
pub struct BackgroundProjection{pub office_sheet_id:u32,pub fingerprint:String,pub author:Value}
#[derive(Debug,Default,Serialize,Deserialize)]
#[serde(rename_all="camelCase",deny_unknown_fields)]
pub struct Source{pub version:u32,pub projections:Vec<Projection>,#[serde(default,skip_serializing_if="Vec::is_empty")]pub backgrounds:Vec<BackgroundProjection>}
impl Source{
 pub fn to_xml(&self)->Result<String,String>{let value=serde_json::to_string(self).map_err(|error|error.to_string())?;if value.len()>shape::MAX_BYTES{return Err(invalid("image sources exceed 32 MiB"));}Ok(format!("<os:sheetImages xmlns:os=\"{SOURCE_NS}\">{}</os:sheetImages>",xml::escape(&value)))}
 pub fn from_xml(value:&str)->Result<Self,String>{
  let root=xml::parse(value)?;
  if !root.is(SOURCE_NS,"sheetImages")||!root.children.is_empty()||root.text.len()>shape::MAX_BYTES{return Err(invalid("invalid image source XML"));}
  let source:Self=serde_json::from_str(&root.text).map_err(|error|invalid(&error.to_string()))?;
  if source.version!=1||source.projections.len().saturating_add(source.backgrounds.len())>shape::MAX_SHAPES{return Err(invalid("invalid image source version/count"));}
  let mut ids=BTreeSet::new();
  for row in &source.projections{
   validate(&row.author)?;
   if row.office_sheet_id==0||row.native_id==0||row.parent_native_id==Some(0)||row.fingerprint.is_empty()||!ids.insert((row.office_sheet_id,row.native_id)){return Err(invalid("duplicate or invalid native image identity"));}
  }
  let mut backgrounds=BTreeSet::new();
  for row in &source.backgrounds{
   validate_background(&row.author)?;
   if row.office_sheet_id==0||row.fingerprint.is_empty()||!backgrounds.insert(row.office_sheet_id){return Err(invalid("duplicate or invalid native background identity"));}
  }
  Ok(source)
 }
}
pub fn invalid(value:&str)->String{format!("SHEET_IMAGE_NATIVE_INVALID: {value}")}
pub fn mime_extension(mime:&str)->Result<&'static str,String>{match mime{"image/png"=>Ok("png"),"image/jpeg"=>Ok("jpg"),"image/gif"=>Ok("gif"),"image/bmp"=>Ok("bmp"),"image/webp"=>Ok("webp"),"image/tiff"=>Ok("tiff"),"image/svg+xml"=>Ok("svg"),"image/emf"|"image/x-emf"=>Ok("emf"),"image/wmf"|"image/x-wmf"=>Ok("wmf"),_=>Err(invalid("unsupported image MIME type"))}}
pub fn resource(value:&Value)->Result<shape::Resource,String>{
 let mime=value.get("mimeType").and_then(Value::as_str).ok_or_else(||invalid("image resource has no MIME type"))?;mime_extension(mime)?;
 let source=value.get("source").and_then(Value::as_str).ok_or_else(||invalid("image resource has no bytes or URL"))?;
 if let Some(data)=source.strip_prefix("data:"){let(header,base64)=data.split_once(",").ok_or_else(||invalid("invalid image data URL"))?;if header!=format!("{mime};base64"){return Err(invalid("image MIME/data URL mismatch"));}let bytes=crate::document_custom_xml::decode_resource(base64)?;if bytes.len()>8*1024*1024{return Err(invalid("image exceeds 8 MiB"));}if value.get("byteLength").and_then(Value::as_u64).is_some_and(|length|length!=bytes.len()as u64){return Err(invalid("image byte length differs from its real media"));}Ok(shape::Resource{id:"rIdImage".into(),kind:"image".into(),target:None,mime_type:Some(mime.into()),data_base64:Some(base64.into())})}
 else if source.starts_with("https://")||source.starts_with("http://"){Ok(shape::Resource{id:"rIdImage".into(),kind:"image".into(),target:Some(source.into()),mime_type:None,data_base64:None})}
 else{Err(invalid("image URL is not a persistent HTTP or data resource"))}
}
pub fn validate_background(value:&Value)->Result<(),String>{
 if let Some(value)=value.get("resource"){resource(value)?;}else if value.get("source").and_then(Value::as_str).is_none_or(|source|!source.starts_with("https://")&&!source.starts_with("http://")){return Err(invalid("background has no actual media or HTTP source"));}
 for key in ["scaleX","scaleY"]{if shape::number(value,key,1.0)?<=0.0{return Err(invalid("background scale must be positive"));}}
 Ok(())
}
pub fn validate(value:&Value)->Result<(),String>{
 if value.get("id").and_then(Value::as_str).is_none_or(|id|id.trim().is_empty()||id.len()>4096){return Err(invalid("image has no stable identity"));}
 for key in ["width","height"]{if shape::number(&value["size"],key,0.0)?<=0.0{return Err(invalid("image has nonpositive authored extent"));}}
 let opacity=shape::number(value,"opacity",1.0)?;if !(0.0..=1.0).contains(&opacity){return Err(invalid("image opacity is out of range"));}
 resource(&value["resource"])?;Ok(())
}
pub fn geometry(value:&Value)->Result<shape::Affine,String>{
 let raw=value.get("officeImageGeometry").or_else(||value.get("drawingGeometry"));if let Some(raw)=raw{let frame:shape::Affine=serde_json::from_value(raw.clone()).map_err(|error|invalid(&error.to_string()))?;frame.validate()?;return Ok(frame);}
 let(width,height)=(shape::number(&value["size"],"width",0.0)?,shape::number(&value["size"],"height",0.0)?);
 let(x,y)=(shape::number(&value["absolutePosition"],"left",0.0)?,shape::number(&value["absolutePosition"],"top",0.0)?);let(sin,cos)=shape::number(value,"rotation",0.0)?.to_radians().sin_cos();let sx=if shape::flag(value,"flipX",false){-1.0}else{1.0};let sy=if shape::flag(value,"flipY",false){-1.0}else{1.0};let(a,b,c,d)=(cos*sx,sin*sx,-sin*sy,cos*sy);let frame=shape::Affine{width,height,matrix:shape::Matrix{a,b,c,d,e:x+width/2.0-a*width/2.0-c*height/2.0,f:y+height/2.0-b*width/2.0-d*height/2.0}};frame.validate()?;Ok(frame)
}
pub fn semantic(value:&Value)->Value{let mut value=value.clone();if let Some(object)=value.as_object_mut(){for key in ["id","metadata","officeImageGeometry"]{object.remove(key);}}value}
pub fn write(value:&Value,native_id:u32)->Result<shape::NativeShape,String>{
 validate(value)?;let frame=geometry(value)?;let mut resource=resource(&value["resource"])?;
 let blip=if resource.data_base64.is_some(){"embed"}else{"link"};resource.id="rIdImage".into();let opacity=(shape::number(value,"opacity",1.0)?*100000.0).round() as i64;
 let mut crop=String::new();if let Some(value_crop)=value.get("crop"){
   let width=shape::number(&value["size"],"width",0.0)?;let height=shape::number(&value["size"],"height",0.0)?;let left=shape::number(value_crop,"left",0.0)?;let right=shape::number(value_crop,"right",0.0)?;let top=shape::number(value_crop,"top",0.0)?;let bottom=shape::number(value_crop,"bottom",0.0)?;let(w,h)=(width+left+right,height+top+bottom);if w<=0.0||h<=0.0{return Err(invalid("image crop has no source interval"));}crop=format!("<a:srcRect l=\"{}\" r=\"{}\" t=\"{}\" b=\"{}\"/>",(left/w*100000.0).round()as i64,(right/w*100000.0).round()as i64,(top/h*100000.0).round()as i64,(bottom/h*100000.0).round()as i64);
 }
 let transform=shape::geometry::transform(&frame)?;
 let hidden=if value.get("visible").and_then(Value::as_bool)==Some(false){" hidden=\"1\""}else{""};let locked=if value.get("selectable").and_then(Value::as_bool)==Some(false){" noSelect=\"1\""}else{""};
 let body=format!("<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"{native_id}\" name=\"{}\" descr=\"{}\" title=\"{}\"{hidden}/><xdr:cNvPicPr><a:picLocks noChangeAspect=\"{}\"{locked}/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:{blip}=\"rIdImage\"><a:alphaModFix amt=\"{opacity}\"/></a:blip>{crop}<a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr>{transform}<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>",xml::escape(shape::string(value,"name",shape::string(&value["resource"],"name",shape::string(value,"id","Image")))),xml::escape(shape::string(value,"description",shape::string(value,"altText",""))),xml::escape(shape::string(value,"title","")),u8::from(shape::flag(value,"keepRatio",true)));
 let marker=|value:&Value,tag:&str|->Result<String,String>{let row=value.get("row").and_then(Value::as_u64).filter(|row|*row<=1048575).ok_or_else(||invalid("invalid native image row"))?;let column=value.get("column").and_then(Value::as_u64).filter(|column|*column<=16383).ok_or_else(||invalid("invalid native image column"))?;Ok(format!("<xdr:{tag}><xdr:col>{column}</xdr:col><xdr:colOff>{}</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>{}</xdr:rowOff></xdr:{tag}>",shape::emu(shape::number(value,"offsetX",0.0)?)?,shape::emu(shape::number(value,"offsetY",0.0)?)?))};
 let(w,h)=(shape::emu(frame.width*frame.matrix.a.hypot(frame.matrix.b))?,shape::emu(frame.height*frame.matrix.c.hypot(frame.matrix.d))?);
 let(tag,start)=match shape::string(value,"anchorType","0"){"0"=>("oneCellAnchor",format!("{}<xdr:ext cx=\"{w}\" cy=\"{h}\"/>",marker(&value["anchor"],"from")?)),"1"=>("twoCellAnchor",format!("{}{}",marker(&value["anchor"],"from")?,marker(&value["endAnchor"],"to")?)),"2"=>("absoluteAnchor",format!("<xdr:pos x=\"{}\" y=\"{}\"/><xdr:ext cx=\"{w}\" cy=\"{h}\"/>",shape::emu(shape::number(&value["absolutePosition"],"left",frame.matrix.e)?)?,shape::emu(shape::number(&value["absolutePosition"],"top",frame.matrix.f)?)?)),_=>return Err(invalid("unknown native image anchor type"))};
 native_merge::merge(value,native_id,shape::NativeShape{anchor:format!("<xdr:{tag} xmlns:xdr=\"{}\" xmlns:a=\"{}\" xmlns:r=\"{}\">{start}{body}<xdr:clientData/></xdr:{tag}>",shape::DRAWING_NS,shape::MAIN_NS,shape::REL_NS),resources:vec![resource],unmapped:Vec::new()})
}
pub fn read(anchor:&Element,resources:Vec<shape::Resource>,id:&str)->Result<Value,String>{
 let picture=anchor.children.iter().find(|node|shape::native::drawing(node,"pic")).ok_or_else(||invalid("native picture is missing"))?;let properties=shape::native::child(picture,"spPr").ok_or_else(||invalid("native picture has no geometry"))?;
 let transform=shape::native::child(properties,"xfrm").ok_or_else(||invalid("native picture has no transform"))?;let off=shape::native::child(transform,"off").ok_or_else(||invalid("native picture has no offset"))?;let ext=shape::native::child(transform,"ext").ok_or_else(||invalid("native picture has no extent"))?;
 let number=|node:&Element,key:&str,default:f64|->Result<f64,String>{node.attribute_ns("",key).map(|value|value.parse::<f64>().ok().filter(|value|value.is_finite()&&value.abs()<=1e16).ok_or_else(||invalid("invalid native image coordinate"))).transpose().map(|value|value.unwrap_or(default))};
 let(width,height)=(number(ext,"cx",0.0)?/9525.0,number(ext,"cy",0.0)?/9525.0);if width<=0.0||height<=0.0{return Err(invalid("native image has no positive extent"));}let rotation=number(transform,"rot",0.0)?/60000.0;let(sin,cos)=rotation.to_radians().sin_cos();let flip_x=transform.attribute_ns("","flipH").is_some_and(|value|value=="1"||value=="true");let flip_y=transform.attribute_ns("","flipV").is_some_and(|value|value=="1"||value=="true");let sx=if flip_x{-1.0}else{1.0};let sy=if flip_y{-1.0}else{1.0};let(a,b,c,d)=(cos*sx,sin*sx,-sin*sy,cos*sy);let(x,y)=(number(off,"x",0.0)?/9525.0,number(off,"y",0.0)?/9525.0);
 let frame=shape::Affine{width,height,matrix:shape::Matrix{a,b,c,d,e:x+width/2.0-a*width/2.0-c*height/2.0,f:y+height/2.0-b*width/2.0-d*height/2.0}};
 let fill=shape::native::child(picture,"blipFill").ok_or_else(||invalid("native image has no media fill"))?;let blip=shape::native::child(fill,"blip").ok_or_else(||invalid("native image has no media relationship"))?;let relationship=blip.attribute_ns(shape::REL_NS,"embed").or_else(||blip.attribute_ns(shape::REL_NS,"link")).ok_or_else(||invalid("native image has no media relationship ID"))?;let resource=resources.iter().find(|resource|resource.id==relationship&&resource.kind=="image").ok_or_else(||invalid("native image resource is missing"))?;
 let native_id=anchor.descendants("cNvPr").first().and_then(|node|node.attribute_ns("","id")).and_then(|value|value.parse::<u32>().ok()).ok_or_else(||invalid("native image has no identity"))?;
 let source=resource.target.clone().or_else(||Some(format!("data:{};base64,{}",resource.mime_type.as_deref()?,resource.data_base64.as_deref()?))).ok_or_else(||invalid("native image has no actual bytes"))?;let named=picture.descendants("cNvPr").into_iter().next().ok_or_else(||invalid("native image has no properties"))?;
 let marker=|node:&Element|->Result<Value,String>{let get=|key:&str|shape::native::child(node,key).ok_or_else(||invalid("native image marker is incomplete"));let row=get("row")?.text.parse::<u32>().ok().filter(|value|*value<=1048575).ok_or_else(||invalid("native image row is invalid"))?;let column=get("col")?.text.parse::<u32>().ok().filter(|value|*value<=16383).ok_or_else(||invalid("native image column is invalid"))?;let offset=|key:&str|get(key)?.text.parse::<f64>().ok().filter(|value|value.is_finite()&&*value>=0.0).map(|value|value/9525.0).ok_or_else(||invalid("invalid native image offset"));Ok(json!({"row":row,"column":column,"offsetX":offset("colOff")?,"offsetY":offset("rowOff")?}))};
 let mut value=json!({"id":id,"resource":{"id":format!("native-image-{native_id}"),"name":named.attribute_ns("","name").unwrap_or("Office image"),"mimeType":resource.mime_type.as_deref().unwrap_or("image/png"),"source":source,"width":width,"height":height,"byteLength":resource.data_base64.as_ref().map(|value|crate::document_custom_xml::resource_byte_length(value)).transpose()?.unwrap_or(0)},"altText":named.attribute_ns("","descr").unwrap_or(""),"title":named.attribute_ns("","title").unwrap_or(""),"anchor":{"row":0,"column":0,"offsetX":0,"offsetY":0},"anchorType":"2","absolutePosition":{"left":x,"top":y},"size":{"width":width,"height":height},"keepRatio":picture.descendants("picLocks").iter().all(|node|node.attribute_ns("","noChangeAspect")!=Some("0")),"opacity":1.0,"rotation":rotation,"flipX":flip_x,"flipY":flip_y,"drawingGeometry":frame});
 if shape::native::drawing(anchor,"oneCellAnchor")||shape::native::drawing(anchor,"twoCellAnchor"){value["anchor"]=marker(shape::native::child(anchor,"from").ok_or_else(||invalid("native image has no from marker"))?)?;value["anchorType"]=json!(if shape::native::drawing(anchor,"twoCellAnchor"){value["endAnchor"]=marker(shape::native::child(anchor,"to").ok_or_else(||invalid("native image has no to marker"))?)?;"1"}else{"0"});value.as_object_mut().unwrap().remove("absolutePosition");}
 if let Some(alpha)=shape::native::child(blip,"alphaModFix"){value["opacity"]=json!((number(alpha,"amt",100000.0)?/100000.0).clamp(0.0,1.0));}
 if let Some(crop)=shape::native::child(fill,"srcRect"){let(l,r,t,b)=(number(crop,"l",0.0)?/100000.0,number(crop,"r",0.0)?/100000.0,number(crop,"t",0.0)?/100000.0,number(crop,"b",0.0)?/100000.0);if 1.0-l-r<=0.0||1.0-t-b<=0.0{return Err(invalid("native crop has no remaining image"));}value["crop"]=json!({"left":width*l/(1.0-l-r),"right":width*r/(1.0-l-r),"top":height*t/(1.0-t-b),"bottom":height*b/(1.0-t-b)});}
 let mut unresolved=Vec::<String>::new();if properties.children.iter().any(|node|!shape::native::main(node,"xfrm")&&!shape::native::main(node,"prstGeom"))||shape::native::child(fill,"tile").is_some()||blip.children.iter().any(|node|!shape::native::main(node,"alphaModFix")){unresolved.push("SHEET_IMAGE_NATIVE_PROPERTIES_SOURCE".into());}
 value["name"]=json!(named.attribute_ns("","name").unwrap_or("Office image"));value["description"]=json!(named.attribute_ns("","descr").unwrap_or(""));value["visible"]=json!(!named.attribute_ns("","hidden").is_some_and(|value|value=="1"||value=="true"));value["selectable"]=json!(!picture.descendants("picLocks").iter().any(|node|node.attribute_ns("","noSelect").is_some_and(|value|value=="1"||value=="true")));
 let baseline=semantic(&value);value["metadata"]=json!({"officeImageSource":{"version":1,"anchorXml":anchor.render(),"resources":resources,"baseline":baseline,"unresolved":unresolved}});validate(&value)?;Ok(value)
}
