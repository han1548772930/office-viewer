//! Keep untouched native picture properties when editing a canonical image.
use super::*;
fn same(current:&Value,baseline:&Value,key:&str)->bool{current.get(key)==baseline.get(key)}
fn main(node:&Element,name:&str)->bool{shape::native::main(node,name)}
fn drawing(node:&Element,name:&str)->bool{shape::native::drawing(node,name)}
fn rename(node:&mut Element,mapping:&std::collections::BTreeMap<String,String>){
 for(key,value)in &mut node.attrs{if node.attribute_namespaces.get(key).is_some_and(|namespace|namespace==shape::REL_NS){if let Some(next)=mapping.get(value){*value=next.clone();}}}
 for child in &mut node.children{rename(child,mapping);}
}
pub(super) fn merge(value:&Value,id:u32,mut generated:shape::NativeShape)->Result<shape::NativeShape,String>{
 let Some(source)=value.get("metadata").and_then(|metadata|metadata.get("officeImageSource"))else{return Ok(generated);};
 if source.get("version").and_then(Value::as_u64)!=Some(1){return Err(invalid("invalid native picture source version"));}
 let baseline=source.get("baseline").filter(|value|value.is_object()).ok_or_else(||invalid("native picture has no semantic baseline"))?;let current=semantic(value);
 let mut anchor=xml::parse(source.get("anchorXml").and_then(Value::as_str).ok_or_else(||invalid("native picture source has no actual anchor"))?)?;
 let mut retained:Vec<shape::Resource>=serde_json::from_value(source.get("resources").cloned().ok_or_else(||invalid("native picture has no retained resources"))?).map_err(|error|invalid(&error.to_string()))?;
 let original=anchor.children.iter().find(|node|drawing(node,"pic")).ok_or_else(||invalid("native picture source has no actual picture"))?;let mut picture=anchor.detached_child(original);
 let geometry_changed=source.get("flattenedGroup").and_then(Value::as_bool)==Some(true)||["size","anchor","endAnchor","absolutePosition","anchorType","rotation","flipX","flipY","drawingGeometry"].iter().any(|key|!same(&current,baseline,key));
 let mut projected=xml::parse(&generated.anchor)?;let mut mapping=std::collections::BTreeMap::new();
 for(index,resource)in generated.resources.iter_mut().enumerate(){let next=format!("rIdPictureEdit{id}Resource{}",index+1);mapping.insert(resource.id.clone(),next.clone());resource.id=next;}
 rename(&mut projected,&mapping);
 let next=projected.children.iter().find(|node|drawing(node,"pic")).ok_or_else(||invalid("native picture projection has no body"))?;
 fn properties(node:&Element)->Option<&Element>{node.children.iter().find(|node|drawing(node,"spPr"))}
 if geometry_changed{
  let next=properties(next).ok_or_else(||invalid("picture projection has no geometry"))?;let old=picture.children.iter_mut().find(|node|drawing(node,"spPr")).ok_or_else(||invalid("native picture has no properties"))?;
  old.replace_children(|node|main(node,"xfrm"),next.children.iter().filter(|node|main(node,"xfrm")).cloned().collect());
 }
 let resource_changed=!same(&current,baseline,"resource");
 if resource_changed{picture.replace_children(|node|drawing(node,"blipFill"),next.children.iter().filter(|node|drawing(node,"blipFill")).cloned().collect());}
 else if let Some(fill)=picture.children.iter_mut().find(|node|drawing(node,"blipFill")){
  let next_fill=next.children.iter().find(|node|drawing(node,"blipFill")).ok_or_else(||invalid("picture projection has no media"))?;
  if !same(&current,baseline,"crop"){fill.replace_children(|node|main(node,"srcRect"),next_fill.children.iter().filter(|node|main(node,"srcRect")).cloned().collect());}
  if !same(&current,baseline,"opacity"){if let Some(blip)=fill.children.iter_mut().find(|node|main(node,"blip")){let alpha=next_fill.children.iter().find(|node|main(node,"blip")).into_iter().flat_map(|node|node.children.iter()).filter(|node|main(node,"alphaModFix")).cloned().collect();blip.replace_children(|node|main(node,"alphaModFix"),alpha);}}
 }
 fn identity(node:&mut Element,id:u32,value:&Value,baseline:&Value){
  if drawing(node,"cNvPr"){
   node.set_attr("id",id.to_string());
   for(key,field)in[("descr","altText"),("title","title")]{if !same(value,baseline,field){node.set_attr(key,value.get(field).and_then(Value::as_str).unwrap_or(""));}}
   if value.get("resource").and_then(|resource|resource.get("name"))!=baseline.get("resource").and_then(|resource|resource.get("name")){node.set_attr("name",shape::string(&value["resource"],"name","Image"));}
   if !same(value,baseline,"name"){node.set_attr("name",shape::string(value,"name",shape::string(&value["resource"],"name","Image")));}
   if !same(value,baseline,"description"){node.set_attr("descr",shape::string(value,"description",shape::string(value,"altText","")));}
   if !same(value,baseline,"visible"){node.attrs.remove("hidden");node.attribute_namespaces.remove("hidden");if value.get("visible").and_then(Value::as_bool)==Some(false){node.set_attr("hidden","1");}}
  }
  if main(node,"picLocks")&&!same(value,baseline,"keepRatio"){node.set_attr("noChangeAspect",u8::from(shape::flag(value,"keepRatio",true)).to_string());}
  if main(node,"picLocks")&&!same(value,baseline,"selectable"){node.attrs.remove("noSelect");node.attribute_namespaces.remove("noSelect");if value.get("selectable").and_then(Value::as_bool)==Some(false){node.set_attr("noSelect","1");}}
  for child in &mut node.children{identity(child,id,value,baseline);}
 }identity(&mut picture,id,&current,baseline);
 picture.order_children(&["nvPicPr","blipFill","spPr","style","extLst"]);
 if geometry_changed{projected.replace_children(|node|drawing(node,"pic"),vec![picture]);anchor=projected;}else{anchor.replace_children(|node|drawing(node,"pic"),vec![picture]);}
 let mut used=BTreeSet::new();fn references(node:&Element,used:&mut BTreeSet<String>){for(key,value)in &node.attrs{if node.attribute_namespaces.get(key).is_some_and(|namespace|namespace==shape::REL_NS){used.insert(value.clone());}}for child in &node.children{references(child,used);}}references(&anchor,&mut used);
 retained.extend(generated.resources);retained.retain(|resource|used.contains(&resource.id));
 let unresolved=source.get("unresolved").and_then(Value::as_array).into_iter().flatten().filter_map(Value::as_str).map(str::to_owned).collect();
 Ok(shape::NativeShape{anchor:anchor.render(),resources:retained,unmapped:unresolved})
}
