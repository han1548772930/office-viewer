//! Real grouped native shapes. Members already own world affine geometry, so
//! the native group uses an identity child space; no child transform is lost.
use super::super::ChartInput;
use crate::ExportError;
use office_io_common::{sheet_shape as contract,conditional_format_xml::{self as xml,Element}};
use std::collections::{BTreeMap,BTreeSet};
use serde_json::{Value,json};
fn key(value:&Value)->Result<String,ExportError>{let kind=value.get("kind").and_then(Value::as_str).ok_or_else(||ExportError::invalid("invalid drawing group member"))?;let id=value.get("id").and_then(Value::as_str).ok_or_else(||ExportError::invalid("missing drawing member ID"))?;Ok(format!("{kind}:{id}"))}
fn frame(value:&Value)->Result<(f64,f64,f64,f64),ExportError>{
    let frame:contract::Affine=serde_json::from_value(value.clone()).map_err(|e|ExportError::invalid(e.to_string()))?;frame.validate().map_err(ExportError::invalid)?;
    let m=&frame.matrix;let points=[(0.0,0.0),(frame.width,0.0),(0.0,frame.height),(frame.width,frame.height)].map(|(x,y)|(m.a*x+m.c*y+m.e,m.b*x+m.d*y+m.f));
    let left=points.iter().map(|p|p.0).fold(f64::INFINITY,f64::min);let top=points.iter().map(|p|p.1).fold(f64::INFINITY,f64::min);let right=points.iter().map(|p|p.0).fold(f64::NEG_INFINITY,f64::max);let bottom=points.iter().map(|p|p.1).fold(f64::NEG_INFINITY,f64::max);Ok((left,top,right-left,bottom-top))
}
pub(super) fn compose(state:&Value,controls:&super::super::slicer::ControlFrames,out:String,first_id:u32,resources:Vec<(String,String)>,source:&mut contract::Source,image_source:&office_io_common::sheet_image::Source,charts:&[(&ChartInput,usize)],sheet_index:usize)->Result<String,ExportError>{
    let groups=state.get("groups").and_then(Value::as_array).ok_or_else(||ExportError::invalid("invalid native group author state"))?;
    let mut root=xml::parse(&out).map_err(ExportError::invalid)?;
    let mut native_ids=source.projections.iter().filter(|p|p.office_sheet_id==(sheet_index+1)as u32).map(|p|(p.native_id,format!("shape:{}",p.author.id))).collect::<BTreeMap<_,_>>();
    for image in image_source.projections.iter().filter(|image|image.office_sheet_id==(sheet_index+1)as u32){native_ids.insert(image.native_id,format!("image:{}",image.author["id"].as_str().ok_or_else(||ExportError::invalid("image source has no identity"))?));}
    for(index,(chart,_))in charts.iter().enumerate(){native_ids.insert((index+1)as u32,format!("chart:{}",chart.id));}
    let mut objects=BTreeMap::<String,Element>::new();let mut original_order=Vec::new();let mut preserved=Vec::new();
    for anchor in std::mem::take(&mut root.children) {
        let control = anchor.descendants("cNvPr").into_iter()
            .filter_map(|node| node.attribute_ns("", "id")?.parse::<u32>().ok())
            .find_map(|id| controls.get(&id).map(|(key, _)| key));
        let id = control.or_else(|| contract::native::anchor_ids(&anchor).ok()
            .and_then(|ids| ids.first().copied()).and_then(|id| native_ids.get(&id)));
        if let Some(id) = id {
            original_order.push(id.clone());
            if objects.insert(id.clone(), anchor).is_some() {
                return Err(ExportError::invalid("duplicate native drawing owner"));
            }
        } else {
            preserved.push(anchor);
        }
    }
    root.content.clear();
    let definitions=groups.iter().map(|g|g.get("id").and_then(Value::as_str).map(|id|(id.to_owned(),g)).ok_or_else(||ExportError::invalid("missing drawing group ID"))).collect::<Result<BTreeMap<_,_>,_>>()?;
    let mut supported=BTreeSet::new();
    fn supported_group(id:&str,groups:&BTreeMap<String,&Value>,objects:&BTreeMap<String,Element>,visiting:&mut BTreeSet<String>)->Result<bool,ExportError>{
        if !visiting.insert(id.into()){return Err(ExportError::invalid("cyclic drawing group"));}
        let group=groups.get(id).ok_or_else(||ExportError::invalid("missing drawing group"))?;let members=group.get("members").and_then(Value::as_array).ok_or_else(||ExportError::invalid("invalid drawing group members"))?;
        let mut result=!members.is_empty();for member in members{let name=key(member)?;let valid=if let Some(id)=name.strip_prefix("group:"){supported_group(id,groups,objects,visiting)?}else{objects.contains_key(&name)};result&=valid;}visiting.remove(id);Ok(result)
    }
    for id in definitions.keys(){if supported_group(id,&definitions,&objects,&mut BTreeSet::new())?{supported.insert(id.clone());}}
    let ids=supported.iter().enumerate().map(|(index,id)|Ok((id.clone(),first_id.checked_add(index as u32).ok_or_else(||ExportError::invalid("native group ID overflow"))?))).collect::<Result<BTreeMap<_,_>,ExportError>>()?;
    fn build(id:&str,groups:&BTreeMap<String,&Value>,ids:&BTreeMap<String,u32>,objects:&mut BTreeMap<String,Element>,used:&mut BTreeSet<String>)->Result<Element,ExportError>{
        if !used.insert(id.into()){return Err(ExportError::invalid("a native group belongs to multiple parents"));}
        let group=groups[id];let(left,top,width,height)=frame(&group["frame"])?;
        let(x,y,w,h)=(contract::emu(left).map_err(ExportError::invalid)?,contract::emu(top).map_err(ExportError::invalid)?,contract::emu(width).map_err(ExportError::invalid)?.max(1),contract::emu(height).map_err(ExportError::invalid)?.max(1));
        let native_id=ids[id];let name=xml::escape(id);
        let mut children=String::new();for member in group["members"].as_array().unwrap(){let member_key=key(member)?;let anchor=if let Some(child)=member_key.strip_prefix("group:"){build(child,groups,ids,objects,used)?}else{objects.remove(&member_key).ok_or_else(||ExportError::invalid("native shape belongs to multiple group containers"))?};
            let body=anchor.children.iter().find(|n|["sp","cxnSp","grpSp","pic","graphicFrame"].iter().any(|name|contract::native::drawing(n,name))||contract::native::grouped_ink_part(n).is_some()
                || (member_key.starts_with("slicer:") || member_key.starts_with("timeline:"))
                    && n.is("http://schemas.openxmlformats.org/markup-compatibility/2006", "AlternateContent")).ok_or_else(||ExportError::invalid("unsupported native group member"))?;
            let mut body=anchor.detached_child(body);
            if contract::native::drawing(&body,"graphicFrame")&&!body.descendants("chart").is_empty(){let position=anchor.children.iter().find(|node|contract::native::drawing(node,"pos")).ok_or_else(||ExportError::invalid("group chart has no real absolute anchor"))?;let transform=body.children.iter_mut().find(|node|contract::native::drawing(node,"xfrm")).ok_or_else(||ExportError::invalid("group chart has no transform"))?;let offset=transform.children.iter_mut().find(|node|contract::native::main(node,"off")).ok_or_else(||ExportError::invalid("group chart has no local offset"))?;for key in ["x","y"]{let parent=position.attribute_ns("",key).and_then(|value|value.parse::<i64>().ok()).ok_or_else(||ExportError::invalid("invalid chart anchor position"))?;let local=offset.attribute_ns("",key).and_then(|value|value.parse::<i64>().ok()).unwrap_or(0);offset.set_attr(key,parent.checked_add(local).ok_or_else(||ExportError::invalid("chart group position overflow"))?.to_string());}}
            children.push_str(&body.render());
        }
        let xml=format!("<xdr:absoluteAnchor xmlns:xdr=\"{}\" xmlns:a=\"{}\"><xdr:pos x=\"{x}\" y=\"{y}\"/><xdr:ext cx=\"{w}\" cy=\"{h}\"/><xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id=\"{native_id}\" name=\"{name}\"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x=\"{x}\" y=\"{y}\"/><a:ext cx=\"{w}\" cy=\"{h}\"/><a:chOff x=\"{x}\" y=\"{y}\"/><a:chExt cx=\"{w}\" cy=\"{h}\"/></a:xfrm></xdr:grpSpPr>{children}</xdr:grpSp><xdr:clientData/></xdr:absoluteAnchor>",contract::DRAWING_NS,contract::MAIN_NS);
        let mut anchor=office_io_common::conditional_format_xml::parse(&xml).map_err(ExportError::invalid)?;
        if let Some(source)=group.get("metadata").and_then(|metadata|metadata.get("officeSheetGroupSource")){
            if source.get("version").and_then(Value::as_u64)!=Some(1){return Err(ExportError::invalid("invalid native group properties source"));}
            let body=anchor.children.iter_mut().find(|node|contract::native::drawing(node,"grpSp")).unwrap();
            if let Some(nonvisual)=source.get("nonvisualXml").and_then(Value::as_str){let nonvisual=xml::parse(nonvisual).map_err(ExportError::invalid)?;if !contract::native::drawing(&nonvisual,"nvGrpSpPr"){return Err(ExportError::invalid("native group nonvisual properties have an invalid root"));}body.replace_children(|node|contract::native::drawing(node,"nvGrpSpPr"),vec![nonvisual]);}
            if let Some(properties)=source.get("propertiesXml").and_then(Value::as_str){
                let mut properties=xml::parse(properties).map_err(ExportError::invalid)?;if !contract::native::drawing(&properties,"grpSpPr"){return Err(ExportError::invalid("native group properties have an invalid root"));}
                let projected=body.children.iter().find(|node|contract::native::drawing(node,"grpSpPr")).unwrap();
                properties.replace_children(|node|contract::native::main(node,"xfrm"),projected.children.iter().filter(|node|contract::native::main(node,"xfrm")).cloned().collect());
                properties.order_children(&["xfrm","noFill","solidFill","gradFill","blipFill","pattFill","grpFill","effectLst","effectDag","scene3d","extLst"]);
                body.replace_children(|node|contract::native::drawing(node,"grpSpPr"),vec![properties]);
            }
            for extension in source.get("extensionsXml").and_then(Value::as_array).into_iter().flatten(){let value=xml::parse(extension.as_str().ok_or_else(||ExportError::invalid("native group extension must be XML"))?).map_err(ExportError::invalid)?;if !contract::native::drawing(&value,"extLst")&&!contract::native::main(&value,"extLst"){return Err(ExportError::invalid("native group extension has an invalid root"));}body.push(value);}
        }
        let body=anchor.children.iter_mut().find(|node|contract::native::drawing(node,"grpSp")).unwrap();
        if let Some(nonvisual)=body.children.iter_mut().find(|node|contract::native::drawing(node,"nvGrpSpPr")){
            if let Some(named)=nonvisual.children.iter_mut().find(|node|contract::native::drawing(node,"cNvPr")){named.set_attr("id",native_id.to_string());named.set_attr("name",group.get("name").and_then(Value::as_str).unwrap_or(id));named.set_attr("descr",group.get("description").and_then(Value::as_str).unwrap_or(""));named.attrs.remove("hidden");named.attribute_namespaces.remove("hidden");if group.get("visible").and_then(Value::as_bool)==Some(false){named.set_attr("hidden","1");}}
            if let Some(properties)=nonvisual.children.iter_mut().find(|node|contract::native::drawing(node,"cNvGrpSpPr")){
                let locked=group.get("selectable").and_then(Value::as_bool)==Some(false);
                if let Some(locks)=properties.children.iter_mut().find(|node|contract::native::main(node,"grpSpLocks")){locks.attrs.remove("noSelect");locks.attribute_namespaces.remove("noSelect");if locked{locks.set_attr("noSelect","1");}}
                else if locked{let mut locks=Element::prefixed(contract::MAIN_NS,"a","grpSpLocks");locks.set_attr("noSelect","1");properties.push(locks);}
            }
        }
        Ok(anchor)
    }
    let mut used=BTreeSet::new();let mut next=Vec::new();
    for entry in state.get("rootOrder").and_then(Value::as_array).ok_or_else(||ExportError::invalid("invalid native drawing root order"))?{
        let name=key(entry)?;if let Some(id)=name.strip_prefix("group:"){if supported.contains(id){next.push(build(id,&definitions,&ids,&mut objects,&mut used)?);}}
        else if let Some(anchor)=objects.remove(&name){next.push(anchor);}
    }
    for id in original_order{if let Some(anchor)=objects.remove(&id){next.push(anchor);}}next.extend(preserved);
    for anchor in next{root.push(anchor);}
    if used.is_empty() && controls.is_empty(){return Ok(root.render());}
    let state_groups=groups.iter().filter(|group|group.get("id").and_then(Value::as_str).is_some_and(|id|used.contains(id))).cloned().collect::<Vec<_>>();
    let mut filtered=json!({"version":1,"revision":state.get("revision").and_then(Value::as_u64).unwrap_or(0),"groups":state_groups,"rootOrder":state["rootOrder"].as_array().unwrap().iter().filter(|entry|match entry.get("kind").and_then(Value::as_str){Some("shape"|"image"|"chart"|"slicer"|"timeline")=>true,Some("group")=>entry.get("id").and_then(Value::as_str).is_some_and(|id|used.contains(id)),_=>false}).cloned().collect::<Vec<_>>()});
    if !controls.is_empty() {
        filtered["controlBindings"] = json!(controls.values().map(|(id, name)| (id, name)).collect::<BTreeMap<_, _>>());
    }
    source.groups.push(contract::GroupProjection{office_sheet_id:(sheet_index+1)as u32,fingerprint:root.fingerprint(),resource_fingerprints:resources,native_group_ids:ids.values().copied().collect(),state:filtered});
    Ok(root.render())
}
