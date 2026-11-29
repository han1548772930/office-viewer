//! Real grouped native shapes. Members already own world affine geometry, so
//! the native group uses an identity child space; no child transform is lost.
use super::super::SheetInput;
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
pub(super) fn compose(sheet:&SheetInput,out:String,first_id:u32,resources:Vec<(String,String)>,source:&mut contract::Source,sheet_index:usize)->Result<String,ExportError>{
    let Some(state)=&sheet.drawing_state else{return Ok(out);};
    let groups=state.get("groups").and_then(Value::as_array).ok_or_else(||ExportError::invalid("invalid native group author state"))?;
    if groups.is_empty(){return Ok(out);}
    let root_source=format!("<xdr:wsDr xmlns:xdr=\"{}\" xmlns:a=\"{}\">{out}</xdr:wsDr>",contract::DRAWING_NS,contract::MAIN_NS);
    let mut root=xml::parse(&root_source).map_err(ExportError::invalid)?;
    let native_ids=source.projections.iter().filter(|p|p.office_sheet_id==(sheet_index+1)as u32).map(|p|(p.native_id,p.author.id.clone())).collect::<BTreeMap<_,_>>();
    let mut objects=BTreeMap::<String,Element>::new();let mut preserved=Vec::new();
    for anchor in std::mem::take(&mut root.children){let id=contract::native::native_id(&anchor).ok().and_then(|id|native_ids.get(&id));if let Some(id)=id{objects.insert(format!("shape:{id}"),anchor);}else{preserved.push(anchor);}}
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
            let body=anchor.children.iter().find(|n|contract::native::drawing(n,"sp")||contract::native::drawing(n,"cxnSp")||contract::native::drawing(n,"grpSp")).ok_or_else(||ExportError::invalid("unsupported native group member"))?;children.push_str(&anchor.detached_child(body).render());
        }
        let xml=format!("<xdr:absoluteAnchor xmlns:xdr=\"{}\" xmlns:a=\"{}\"><xdr:pos x=\"{x}\" y=\"{y}\"/><xdr:ext cx=\"{w}\" cy=\"{h}\"/><xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id=\"{native_id}\" name=\"{name}\"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x=\"{x}\" y=\"{y}\"/><a:ext cx=\"{w}\" cy=\"{h}\"/><a:chOff x=\"{x}\" y=\"{y}\"/><a:chExt cx=\"{w}\" cy=\"{h}\"/></a:xfrm></xdr:grpSpPr>{children}</xdr:grpSp><xdr:clientData/></xdr:absoluteAnchor>",contract::DRAWING_NS,contract::MAIN_NS);
        office_io_common::conditional_format_xml::parse(&xml).map_err(ExportError::invalid)
    }
    let mut used=BTreeSet::new();let mut next=Vec::new();
    for entry in state.get("rootOrder").and_then(Value::as_array).ok_or_else(||ExportError::invalid("invalid native drawing root order"))?{
        let name=key(entry)?;if let Some(id)=name.strip_prefix("group:"){if supported.contains(id){next.push(build(id,&definitions,&ids,&mut objects,&mut used)?);}}
        else if let Some(anchor)=objects.remove(&name){next.push(anchor);}
    }
    next.extend(objects.into_values());next.extend(preserved);
    if used.is_empty(){return Ok(out);}
    for anchor in next{root.push(anchor);}
    let state_groups=groups.iter().filter(|group|group.get("id").and_then(Value::as_str).is_some_and(|id|used.contains(id))).cloned().collect::<Vec<_>>();
    let filtered=json!({"version":1,"revision":state.get("revision").and_then(Value::as_u64).unwrap_or(0),"groups":state_groups,"rootOrder":state["rootOrder"].as_array().unwrap().iter().filter(|entry|match entry.get("kind").and_then(Value::as_str){Some("shape")=>true,Some("group")=>entry.get("id").and_then(Value::as_str).is_some_and(|id|used.contains(id)),_=>false}).cloned().collect::<Vec<_>>()});
    source.groups.push(contract::GroupProjection{office_sheet_id:(sheet_index+1)as u32,fingerprint:root.fingerprint(),resource_fingerprints:resources,native_group_ids:ids.values().copied().collect(),state:filtered});
    Ok(root.children.iter().map(|n|root.detached_child(n).render()).collect())
}
