//! A Word group is one actual drawing with real child shapes. Empty native
//! bookmarks retain each source atom's paragraph position without visible text.
use super::*;
use serde_json::json;

#[derive(Default)]
pub(super) struct Plan {by_member:BTreeMap<String,String>,groups:BTreeMap<String,Group>,emitted:BTreeSet<String>,pub skipped:usize}
#[derive(Clone)]
struct Group {id:String,native_id:u32,native_ids:BTreeMap<String,u32>,leaves:Vec<String>,definitions:BTreeMap<String,Value>,state:Value}
fn member(value:&Value)->Result<(&str,&str),ExportError>{Ok((value.get("kind").and_then(Value::as_str).ok_or_else(||invalid("missing group member kind"))?,value.get("id").and_then(Value::as_str).ok_or_else(||invalid("missing group member identity"))?))}
impl Plan {
    pub fn new(model:&Value,authors:&BTreeMap<String,Value>,next:&mut u32)->Result<Self,ExportError>{
        let mut plan=Self::default();let Some(state)=model.get("drawingState")else{return Ok(plan);};
        let values=state.get("groups").and_then(Value::as_array).filter(|groups|groups.len()<=shapes::MAX_SHAPES).ok_or_else(||invalid("invalid Word drawing group collection"))?;
        let mut definitions=BTreeMap::new();let mut native_ids=BTreeMap::new();for value in values{let id=value.get("id").and_then(Value::as_str).ok_or_else(||invalid("missing Word drawing group ID"))?;if definitions.insert(id.into(),value.clone()).is_some(){return Err(invalid("duplicate Word drawing group ID"));}native_ids.insert(id.to_owned(),*next);*next=next.checked_add(1).ok_or_else(||invalid("native group ID overflow"))?;}
        fn collect(id:&str,definitions:&BTreeMap<String,Value>,visiting:&mut BTreeSet<String>,used:&mut BTreeSet<String>,leaves:&mut Vec<String>)->Result<bool,ExportError>{
            if visiting.len()>=128||!visiting.insert(id.into())||!used.insert(format!("group:{id}")){return Err(invalid("cyclic, excessive or multiply owned Word drawing group"));}
            let group=definitions.get(id).ok_or_else(||invalid("missing Word drawing group"))?;let mut supported=true;
            for value in group.get("members").and_then(Value::as_array).filter(|values|!values.is_empty()).ok_or_else(||invalid("Word group has no members"))?{
                let(kind,id)=member(value)?;if kind=="group"{supported&=collect(id,definitions,visiting,used,leaves)?;}else if kind=="shape"{if !used.insert(format!("shape:{id}")){return Err(invalid("native shape belongs to multiple Word groups"));}leaves.push(id.into());}else{supported=false;}
            }visiting.remove(id);Ok(supported)
        }
        let mut used=BTreeSet::new();for value in state.get("rootOrder").and_then(Value::as_array).ok_or_else(||invalid("invalid Word drawing root order"))?{
            let(kind,id)=member(value)?;if kind!="group"{continue;}
            let prior_members=used.clone();let mut leaves=Vec::new();let mut supported=collect(id,&definitions,&mut BTreeSet::new(),&mut used,&mut leaves)?;
            let first=leaves.first().and_then(|id|authors.get(id));
            if let Some(first)=first{
                let placement=&first["placement"];
                for id in &leaves{let author=authors.get(id).ok_or_else(||invalid("Word group member has no actual shape author"))?;let other=&author["placement"];
                    supported&=other.get("host")==placement.get("host")&&other["anchor"]["paragraphId"]==placement["anchor"]["paragraphId"];
                    for key in ["wrappingStyle","positionH","positionV","distances","wrapSide","layer","allowOverlap","layoutInCell","lockAnchor"]{supported&=other.get(key)==placement.get(key);}
                }
            }else{supported=false;}
            if !supported{plan.skipped+=1;continue;}
            let included=definitions.iter().filter(|(id,_)|used.contains(&format!("group:{id}"))&&!prior_members.contains(&format!("group:{id}"))).map(|(id,value)|(id.clone(),value.clone())).collect::<BTreeMap<_,_>>();
            let group_state=json!({"version":1,"revision":state.get("revision").and_then(Value::as_u64).unwrap_or(0),"groups":included.values().cloned().collect::<Vec<_>>(),"rootOrder":[{"kind":"group","id":id}]});
            let group=Group{id:id.into(),native_id:native_ids[id],native_ids:included.keys().map(|id|(id.clone(),native_ids[id])).collect(),leaves:leaves.clone(),definitions:included,state:group_state};
            for leaf in leaves{plan.by_member.insert(leaf,id.into());}plan.groups.insert(id.into(),group);
        }Ok(plan)
    }
}
fn bounds(value:&Value)->Result<(f64,f64,f64,f64),ExportError>{let frame:shapes::Affine=serde_json::from_value(value.clone()).map_err(|error|invalid(&error.to_string()))?;frame.validate().map_err(ExportError::invalid)?;let m=&frame.matrix;let points=[(0.0,0.0),(frame.width,0.0),(0.0,frame.height),(frame.width,frame.height)].map(|(x,y)|(m.a*x+m.c*y+m.e,m.b*x+m.d*y+m.f));let left=points.iter().map(|p|p.0).fold(f64::INFINITY,f64::min);let top=points.iter().map(|p|p.1).fold(f64::INFINITY,f64::min);let right=points.iter().map(|p|p.0).fold(f64::NEG_INFINITY,f64::max);let bottom=points.iter().map(|p|p.1).fold(f64::NEG_INFINITY,f64::max);Ok((left,top,(right-left).max(0.000001),(bottom-top).max(0.000001)))}
fn bind(context:&mut WriteContext<'_>,anchor:&mut Element,resources:&mut[shapes::Resource],native_id:u32)->Result<(),ExportError>{
    let mut mapping=BTreeMap::new();for(index,resource)in resources.iter_mut().enumerate(){
        let relation=if let Some(bytes)=&resource.data_base64{
            let mime=resource.mime_type.as_deref().ok_or_else(||invalid("group image has no MIME type"))?;let ext=match mime{"image/png"=>"png","image/jpeg"=>"jpg","image/gif"=>"gif","image/bmp"=>"bmp","image/webp"=>"webp","image/svg+xml"=>"svg","image/x-emf"|"image/emf"=>"emf","image/x-wmf"|"image/wmf"=>"wmf",_=>return Err(invalid("group media needs a native file type adapter"))};let file=format!("shape{native_id}Group{index}.{ext}");context.package.add_binary(&format!("word/media/{file}"),mime,office_io_common::document_custom_xml::decode_resource(bytes).map_err(ExportError::invalid)?)?;context.relationship(&format!("{}/image",shapes::REL_NS),&format!("media/{file}"),false)?
        }else{context.relationship(&format!("{}/{}",shapes::REL_NS,resource.kind),resource.target.as_deref().ok_or_else(||invalid("group resource has no target"))?,true)?};mapping.insert(resource.id.clone(),relation.clone());resource.id=relation;
    }replace_relationships(anchor,&mapping);Ok(())
}
fn replay(context:&mut WriteContext<'_>,group:&Group,authors:&[Value])->Result<Option<String>,ExportError>{
    let Some(source)=group.definitions[&group.id].get("metadata").and_then(|metadata|metadata.get("officeDocumentGroupSource"))else{return Ok(None);};
    if source.get("version").and_then(Value::as_u64)!=Some(1){return Err(invalid("invalid native Word group source version"));}
    let graphics=authors.iter().map(|author|author["id"].as_str().map(|id|(id.to_owned(),contract::semantic(author))).ok_or_else(||invalid("group member has no stable identity"))).collect::<Result<BTreeMap<_,_>,_>>()?;
    let groups=group.definitions.iter().map(|(id,value)|{let mut value=value.clone();let value_map=value.as_object_mut().unwrap();value_map.remove("metadata");value_map.remove("host");(id.clone(),value)}).collect::<BTreeMap<_,_>>();
    let baseline=json!({"authors":graphics,"groups":groups});if source.get("baseline")!=Some(&baseline){return Ok(None);}
    let mut drawing=xml::parse(source.get("drawingXml").and_then(Value::as_str).ok_or_else(||invalid("missing native Word group XML"))?).map_err(ExportError::invalid)?;
    let mut resources:Vec<shapes::Resource>=serde_json::from_value(source.get("resources").cloned().ok_or_else(||invalid("missing native Word group resources"))?).map_err(|error|invalid(&error.to_string()))?;
    let child_ids:BTreeMap<String,String>=serde_json::from_value(source.get("childIds").cloned().ok_or_else(||invalid("missing native Word group child identities"))?).map_err(|error|invalid(&error.to_string()))?;
    let group_ids:BTreeMap<String,String>=serde_json::from_value(source.get("groupIds").cloned().ok_or_else(||invalid("missing native Word group identities"))?).map_err(|error|invalid(&error.to_string()))?;
    fn remap(node:&mut Element,group:&Group,children:&BTreeMap<String,String>,groups:&BTreeMap<String,String>,ids:&BTreeMap<String,u32>)->Result<(),ExportError>{
        if node.is(contract::WP_NS,"docPr"){node.set_attr("id",group.native_id.to_string());}
        else if node.name=="cNvPr"&&[contract::WPS_NS,contract::WPG_NS].contains(&node.namespace.as_str()){
            let previous=node.attribute_ns("","id").ok_or_else(||invalid("native Word group item has no ID"))?;
            let id=if node.namespace==contract::WPG_NS{groups.get(previous).and_then(|id|group.native_ids.get(id))}else{children.get(previous).and_then(|id|ids.get(id))}.ok_or_else(||invalid("native Word group item no longer has an actual owner"))?;node.set_attr("id",id.to_string());
        }else if shapes::native::main(node,"stCxn")||shapes::native::main(node,"endCxn"){
            let id=node.attribute_ns("","id").and_then(|id|children.get(id)).and_then(|id|ids.get(id)).ok_or_else(||invalid("native Word group connector target is missing"))?;node.set_attr("id",id.to_string());
        }for child in &mut node.children{remap(child,group,children,groups,ids)?;}Ok(())
    }remap(&mut drawing,group,&child_ids,&group_ids,&context.shapes.ids)?;bind(context,&mut drawing,&mut resources,group.native_id)?;
    let fingerprint=shapes::fingerprint(&drawing,&resources).map_err(ExportError::invalid)?;let child_ids=group.leaves.iter().map(|id|(id.clone(),context.shapes.ids[id])).collect();
    context.shapes.source.groups.push(contract::GroupProjection{part_name:context.relationship_owner.clone(),native_id:group.native_id,fingerprint,resources,authors:authors.to_vec(),state:group.state.clone(),child_ids,theme_fingerprint:None});
    Ok(Some(format!("<w:r>{}</w:r>",drawing.render())))
}
pub(super) fn run(context:&mut WriteContext<'_>,id:&str)->Result<Option<String>,ExportError>{
    let Some(group_id)=context.shapes.groups.by_member.get(id).cloned()else{return Ok(None);};let group=context.shapes.groups.groups[&group_id].clone();
    let bookmark_id=context.shapes.ids[id];let bookmark=format!("<w:bookmarkStart w:id=\"{bookmark_id}\" w:name=\"_OfficeShapeRef{bookmark_id}\"/><w:bookmarkEnd w:id=\"{bookmark_id}\"/>");
    if !context.shapes.groups.emitted.insert(group_id){return Ok(Some(bookmark));}
    let replay_authors=group.leaves.iter().map(|id|{let mut author=context.shapes.authors[id].clone();for key in ["officeShapeGeometry","officeShapeTransform","officeShapeUnmapped","officeSmartArtShapes"]{author.as_object_mut().unwrap().remove(key);}author}).collect::<Vec<_>>();
    if let Some(native)=replay(context,&group,&replay_authors)?{return Ok(Some(format!("{native}{bookmark}")));}
    let mut objects=BTreeMap::new();let mut resources=Vec::new();let mut authors=Vec::new();let mut child_ids=BTreeMap::new();
    for child in &group.leaves{
        let author=context.shapes.authors[child].clone();let shape:shapes::Shape=serde_json::from_value(author.clone()).map_err(|error|invalid(&error.to_string()))?;let native_id=context.shapes.ids[child];
        let mut native=shapes::write(&shape,native_id,&context.shapes.ids).map_err(ExportError::invalid)?;let mut anchor=xml::parse(&native.anchor).map_err(ExportError::invalid)?;bind(context,&mut anchor,&mut native.resources,native_id)?;
        let body=anchor.children.iter().find(|node|shapes::native::drawing(node,"sp")||shapes::native::drawing(node,"cxnSp")||shapes::native::drawing(node,"grpSp")).ok_or_else(||invalid("group shape has no native content"))?;
        objects.insert(child.clone(),anchor.detached_child(body).render());resources.extend(native.resources);
        let mut author=author;for key in ["officeShapeGeometry","officeShapeTransform","officeShapeUnmapped","officeSmartArtShapes"]{author.as_object_mut().unwrap().remove(key);}authors.push(author);child_ids.insert(child.clone(),native_id);
        for code in native.unmapped{context.warnings.push(ExportWarning::new("DOCUMENT_SHAPE_NATIVE_PROJECTION",format!("{child}: {code}")));}
    }
    fn build(id:&str,root:bool,group:&Group,objects:&mut BTreeMap<String,String>)->Result<String,ExportError>{
        let value=&group.definitions[id];let(left,top,width,height)=bounds(&value["frame"])?;let(x,y,w,h)=(shapes::emu(left).map_err(ExportError::invalid)?,shapes::emu(top).map_err(ExportError::invalid)?,shapes::emu(width).map_err(ExportError::invalid)?.max(1),shapes::emu(height).map_err(ExportError::invalid)?.max(1));let native_id=group.native_ids[id];
        let mut children=String::new();for value in value["members"].as_array().unwrap(){let(kind,id)=member(value)?;if kind=="group"{children.push_str(&build(id,false,group,objects)?);}else{children.push_str(&objects.remove(id).ok_or_else(||invalid("missing or multiply owned native group object"))?);}}
        Ok(format!("<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id=\"{native_id}\" name=\"{}\"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x=\"{}\" y=\"{}\"/><a:ext cx=\"{w}\" cy=\"{h}\"/><a:chOff x=\"{x}\" y=\"{y}\"/><a:chExt cx=\"{w}\" cy=\"{h}\"/></a:xfrm></xdr:grpSpPr>{children}</xdr:grpSp>",xml::escape(id),if root{0}else{x},if root{0}else{y}))
    }
    let body=build(&group.id,true,&group,&mut objects)?;let(_,_,width,height)=bounds(&group.definitions[&group.id]["frame"])?;
    let anchor=xml::parse(&format!("<xdr:absoluteAnchor xmlns:xdr=\"{}\" xmlns:a=\"{}\" xmlns:r=\"{}\"><xdr:ext cx=\"{}\" cy=\"{}\"/>{body}</xdr:absoluteAnchor>",shapes::DRAWING_NS,shapes::MAIN_NS,shapes::REL_NS,shapes::emu(width).map_err(ExportError::invalid)?.max(1),shapes::emu(height).map_err(ExportError::invalid)?.max(1))).map_err(ExportError::invalid)?;
    let mut parent:shapes::Shape=serde_json::from_value(context.shapes.authors[id].clone()).map_err(|error|invalid(&error.to_string()))?;parent.name=Some(group.id.clone());
    let drawing=word_drawing(&parent,group.native_id,&anchor)?;let fingerprint=shapes::fingerprint(&xml::parse(&drawing).map_err(ExportError::invalid)?,&resources).map_err(ExportError::invalid)?;
    context.shapes.source.groups.push(contract::GroupProjection{part_name:context.relationship_owner.clone(),native_id:group.native_id,fingerprint,resources,authors,state:group.state,child_ids,theme_fingerprint:None});
    Ok(Some(format!("<w:r>{drawing}</w:r>{bookmark}")))
}
