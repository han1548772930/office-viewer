//! Real WordprocessingShape/WordprocessingGroup objects at stable shape atoms.
use std::collections::{BTreeMap,BTreeSet};
use serde_json::Value;
use office_io_common::{document_shape as contract,sheet_shape as shapes,conditional_format_xml::{self as xml,Element}};
use super::{WriteContext,get};
use crate::{ExportError,ExportWarning};
#[path="docx_shape_groups.rs"] mod groups;
fn invalid(message:&str)->ExportError{ExportError::invalid(format!("DOCUMENT_SHAPE_NATIVE_INVALID: {message}"))}
pub(super) struct Plan {authors:BTreeMap<String,Value>,ids:BTreeMap<String,u32>,used:BTreeSet<String>,source:contract::Source,groups:groups::Plan}
impl Plan {
    pub fn new(model:&Value)->Result<Self,ExportError>{
        if model.get("metadata").and_then(|m|m.get("nativeDocumentDrawings")).and_then(Value::as_array).is_some_and(|v|!v.is_empty()){
            return Err(invalid("retained current Word group requires its full group-host adapter before export; source is preserved"));
        }
        let mut plan=Self{authors:BTreeMap::new(),ids:BTreeMap::new(),used:BTreeSet::new(),source:contract::Source{version:1,drawing_state:model.get("drawingState").cloned(),..Default::default()},groups:groups::Plan::default()};
        let Some(values)=model.get("shapes")else{return Ok(plan);};let values=values.as_array().filter(|v|v.len()<=shapes::MAX_SHAPES).ok_or_else(||invalid("invalid shape collection"))?;
        let mut next=536_870_912u32;let mut bytes=0usize;
        fn allocate(shape:&shapes::Shape,next:&mut u32,ids:&mut BTreeMap<String,u32>)->Result<(),ExportError>{
            shape.validate().map_err(ExportError::invalid)?;if shape.sheet_id.is_some(){return Err(invalid("Docs shape cannot own a worksheet"));}
            if ids.insert(shape.id.clone(),*next).is_some(){return Err(invalid("duplicate native shape/cache ID"));}*next=next.checked_add(1).ok_or_else(||invalid("native ID overflow"))?;for child in &shape.office_smart_art_shapes{allocate(child,next,ids)?;}Ok(())
        }
        for value in values{let shape:shapes::Shape=serde_json::from_value(value.clone()).map_err(|e|invalid(&e.to_string()))?;allocate(&shape,&mut next,&mut plan.ids)?;bytes=bytes.saturating_add(serde_json::to_vec(value).map_err(|e|invalid(&e.to_string()))?.len());if bytes>shapes::MAX_BYTES{return Err(invalid("shape source exceeds 32 MiB"));}plan.authors.insert(shape.id.clone(),value.clone());}
        plan.groups=groups::Plan::new(model,&plan.authors,&mut next)?;Ok(plan)
    }
}
fn replace_relationships(node:&mut Element,mapping:&BTreeMap<String,String>){
    let names=node.attribute_namespaces.iter().filter(|(_,ns)|ns.as_str()==shapes::REL_NS).map(|(name,_)|name.clone()).collect::<Vec<_>>();
    for name in names{if let Some(value)=node.attrs.get_mut(&name){if let Some(id)=mapping.get(value){*value=id.clone();}}}for child in &mut node.children{replace_relationships(child,mapping);}
}
fn word_text(body:&Element)->String{
    let mut out=String::from("<wps:txbx><w:txbxContent>");
    for paragraph in body.children.iter().filter(|n|shapes::native::main(n,"p")){
        out.push_str("<w:p>");if let Some(props)=shapes::native::child(paragraph,"pPr"){let align=match props.attribute_ns("","algn"){Some("ctr")=>"center",Some("r")=>"right",Some("just")=>"both",Some("dist")=>"distribute",_=>"left"};out.push_str(&format!("<w:pPr><w:jc w:val=\"{align}\"/></w:pPr>"));}
        for run in paragraph.children.iter().filter(|n|shapes::native::main(n,"r")){
            out.push_str("<w:r><w:rPr>");if let Some(props)=shapes::native::child(run,"rPr"){
                for key in ["b","i"]{if let Some(value)=props.attribute_ns("",key){out.push_str(&format!("<w:{key} w:val=\"{}\"/>",if value=="1"||value=="true"{"1"}else{"0"}));}}
                for(key,tag,on,off)in[("u","u","single","none"),("strike","strike","1","0")]{if let Some(value)=props.attribute_ns("",key){out.push_str(&format!("<w:{tag} w:val=\"{}\"/>",if value=="none"||value=="noStrike"{off}else{on}));}}
                if let Some(size)=props.attribute_ns("","sz").and_then(|s|s.parse::<f64>().ok()){out.push_str(&format!("<w:sz w:val=\"{}\"/>",(size/50.0).round() as i64));}
                if let Some(font)=shapes::native::child(props,"latin").and_then(|n|n.attribute_ns("","typeface")){out.push_str(&format!("<w:rFonts w:ascii=\"{}\" w:hAnsi=\"{}\" w:eastAsia=\"{}\"/>",xml::escape(font),xml::escape(font),xml::escape(font)));}
                if let Some(fill)=shapes::native::child(props,"solidFill"){if let Some(rgb)=shapes::native::child(fill,"srgbClr").and_then(|n|n.attribute_ns("","val")){out.push_str(&format!("<w:color w:val=\"{}\"/>",xml::escape(rgb)));}}
            }out.push_str("</w:rPr>");if let Some(text)=shapes::native::child(run,"t"){out.push_str(&format!("<w:t xml:space=\"preserve\">{}</w:t>",xml::escape(&text.text)));}out.push_str("</w:r>");
        }out.push_str("</w:p>");
    }out.push_str("</w:txbxContent></wps:txbx>");out
}
fn to_word(node:&Element)->Result<String,ExportError>{
    to_word_object(node,false)
}
fn to_word_object(node:&Element,nested:bool)->Result<String,ExportError>{
    if shapes::native::drawing(node,"grpSp"){
        let tag=if nested{"grpSp"}else{"wgp"};let mut out=format!("<wpg:{tag}>");
        if let Some(nv)=shapes::native::child(node,"nvGrpSpPr"){if nested{if let Some(props)=shapes::native::child(nv,"cNvPr"){let mut props=props.clone();props.namespace=contract::WPG_NS.into();props.qualified_name="wpg:cNvPr".into();out.push_str(&props.render());}}out.push_str("<wpg:cNvGrpSpPr/>");}
        if let Some(props)=shapes::native::child(node,"grpSpPr"){let mut properties=props.clone();properties.namespace=contract::WPG_NS.into();properties.qualified_name="wpg:grpSpPr".into();out.push_str(&properties.render());}
        for child in &node.children{if shapes::native::drawing(child,"sp")||shapes::native::drawing(child,"cxnSp")||shapes::native::drawing(child,"grpSp"){out.push_str(&to_word_object(child,true)?);}}
        out.push_str(&format!("</wpg:{tag}>"));return Ok(out);
    }
    let connector=shapes::native::drawing(node,"cxnSp");let mut out=String::from("<wps:wsp>");
    if let Some(nv)=shapes::native::child(node,if connector{"nvCxnSpPr"}else{"nvSpPr"}){
        if nested{if let Some(props)=shapes::native::child(nv,"cNvPr"){let mut props=props.clone();props.namespace=contract::WPS_NS.into();props.qualified_name="wps:cNvPr".into();out.push_str(&props.render());}}
        let props=shapes::native::child(nv,if connector{"cNvCxnSpPr"}else{"cNvSpPr"});if let Some(props)=props{let mut props=props.clone();props.namespace=contract::WPS_NS.into();props.name=if connector{"cNvCnPr"}else{"cNvSpPr"}.into();props.qualified_name=format!("wps:{}",props.name);out.push_str(&props.render());}
    }
    if let Some(props)=shapes::native::child(node,"spPr"){let mut props=props.clone();props.namespace=contract::WPS_NS.into();props.qualified_name="wps:spPr".into();out.push_str(&props.render());}
    if let Some(style)=shapes::native::child(node,"style"){let mut style=style.clone();style.namespace=contract::WPS_NS.into();style.qualified_name="wps:style".into();out.push_str(&style.render());}
    let body=shapes::native::child(node,"txBody");if let Some(body)=body{out.push_str(&word_text(body));}
    if let Some(props)=body.and_then(|body|shapes::native::child(body,"bodyPr")){let mut props=props.clone();props.namespace=contract::WPS_NS.into();props.qualified_name="wps:bodyPr".into();out.push_str(&props.render());}else{out.push_str("<wps:bodyPr/>");}
    out.push_str("</wps:wsp>");Ok(out)
}
fn position(value:&Value,vertical:bool,offset:f64)->Result<String,ExportError>{
    if ["align","posOffset","percent"].iter().filter(|key|value.get(*key).is_some()).count()>1{return Err(invalid("shape position has multiple competing values"));}
    let basis=value.get("relativeFrom").and_then(Value::as_u64).unwrap_or(if vertical{1}else{0}) as usize;
    let bases=if vertical{["page","paragraph","line","margin","topMargin","bottomMargin","insideMargin","outsideMargin"]}else{["page","column","character","margin","insideMargin","outsideMargin","leftMargin","rightMargin"]};
    let relative=bases.get(basis).ok_or_else(||invalid("invalid document shape position basis"))?;let tag=if vertical{"positionV"}else{"positionH"};
    let content=if let Some(align)=value.get("align").and_then(Value::as_u64){let choices=if vertical{vec!["bottom","center","inside","outside","top"]}else{vec!["center","inside","left","outside","right","center","center"]};let align=choices.get(align as usize).ok_or_else(||invalid("invalid document shape alignment"))?;format!("<wp:align>{align}</wp:align>")}
        else if value.get("percent").is_some(){let percent=shapes::number(value,"percent",0.0).map_err(ExportError::invalid)?;if percent.abs()>1000.0{return Err(invalid("shape percentage exceeds positioning budget"));}let tag=if vertical{"pctPosVOffset"}else{"pctPosHOffset"};format!("<wp14:{tag} xmlns:wp14=\"{}\">{}</wp14:{tag}>",contract::WP14_NS,(percent*1000.0).round() as i64)}
        else{format!("<wp:posOffset>{}</wp:posOffset>",shapes::emu(shapes::number(value,"posOffset",0.0).map_err(ExportError::invalid)?+offset).map_err(ExportError::invalid)?)};
    Ok(format!("<wp:{tag} relativeFrom=\"{relative}\">{content}</wp:{tag}>"))
}
fn replay(context:&mut WriteContext<'_>,author:&Value,id:&str,native_id:u32)->Result<Option<String>,ExportError>{
    let Some(source)=author.get("metadata").and_then(|m|m.get("officeDocumentShapeSource"))else{return Ok(None);};
    if source.get("version").and_then(Value::as_u64)!=Some(1){return Err(invalid("invalid native Docs source version"));}
    if source.get("baseline")!=Some(&contract::semantic(author)){
        if source.get("unresolved").and_then(Value::as_array).is_some_and(|items|!items.is_empty()){return Err(invalid("edited native shape contains semantics that need the corresponding adapter"));}return Ok(None);
    }
    let mut drawing=xml::parse(source.get("drawingXml").and_then(Value::as_str).ok_or_else(||invalid("missing current native shape XML"))?).map_err(ExportError::invalid)?;
    let mut resources:Vec<shapes::Resource>=serde_json::from_value(source.get("resources").cloned().ok_or_else(||invalid("missing current shape resources"))?).map_err(|e|invalid(&e.to_string()))?;
    let mut mapping=BTreeMap::new();for(index,resource)in resources.iter_mut().enumerate(){let relation=if let Some(base64)=&resource.data_base64{
        let mime=resource.mime_type.as_deref().ok_or_else(||invalid("missing current image MIME"))?;let extension=match mime{"image/png"=>"png","image/jpeg"=>"jpg","image/gif"=>"gif","image/bmp"=>"bmp","image/webp"=>"webp","image/x-emf"|"image/emf"=>"emf","image/x-wmf"|"image/wmf"=>"wmf","image/svg+xml"=>"svg",_=>return Err(invalid("native resource needs a file type adapter"))};
        let file=format!("shape{native_id}Source{index}.{extension}");context.package.add_binary(&format!("word/media/{file}"),mime,office_io_common::document_custom_xml::decode_resource(base64).map_err(ExportError::invalid)?)?;context.relationship(&format!("{}/image",shapes::REL_NS),&format!("media/{file}"),false)?
    }else{context.relationship(&format!("{}/{}",shapes::REL_NS,resource.kind),resource.target.as_deref().ok_or_else(||invalid("missing native external target"))?,true)?};mapping.insert(resource.id.clone(),relation.clone());resource.id=relation;}
    replace_relationships(&mut drawing,&mapping);
    fn identities(node:&mut Element,id:u32){if node.is(contract::WP_NS,"docPr"){node.set_attr("id",id.to_string());}for child in &mut node.children{identities(child,id);}}identities(&mut drawing,native_id);
    let fingerprint=shapes::fingerprint(&drawing,&resources).map_err(ExportError::invalid)?;
    context.shapes.source.projections.push(contract::Projection{part_name:context.relationship_owner.clone(),native_id,fingerprint,resources,author:author.clone(),theme_fingerprint:None});
    context.warnings.push(ExportWarning::new("DOCUMENT_SHAPE_NATIVE_SOURCE_REPLAY",format!("{id}: current untouched Word shape and its resources retained")));
    Ok(Some(format!("<w:r>{}</w:r>",drawing.render())))
}
pub(super) fn run(context:&mut WriteContext<'_>,run:&Value)->Result<Option<String>,ExportError>{
    let atom=get(get(run,"metadata"),"shapeAtom");if atom.is_null(){return Ok(None);}
    let id=atom.get("shapeId").and_then(Value::as_str).ok_or_else(||invalid("shape atom has no identity"))?;
    if atom.get("version").and_then(Value::as_u64)!=Some(1)||get(run,"text").as_str()!=Some("\u{fffc}")||atom.get("runId")!=run.get("id"){return Err(invalid("invalid actual shape placeholder"));}
    let author=context.shapes.authors.get(id).cloned().ok_or_else(||invalid("shape atom has no author owner"))?;
    if !context.shapes.used.insert(id.into()){return Err(invalid("shape belongs to multiple real placeholders"));}
    if let Some(output)=groups::run(context,id)?{return Ok(Some(output));}
    let native_id=context.shapes.ids[id];let shape:shapes::Shape=serde_json::from_value(author.clone()).map_err(|e|invalid(&e.to_string()))?;
    if let Some(output)=replay(context,&author,id,native_id)?{return Ok(Some(output));}
    let mut native=shapes::write(&shape,native_id,&context.shapes.ids).map_err(ExportError::invalid)?;
    if shape.placement.as_ref().and_then(|placement|placement.get("positionH")).and_then(|position|position.get("align")).and_then(Value::as_u64).is_some_and(|align|align>=5){native.unmapped.push("DOCUMENT_SHAPE_NATIVE_HORIZONTAL_BOTH_DISTRIBUTE_CENTER".into());}
    let mut anchor=xml::parse(&native.anchor).map_err(ExportError::invalid)?;let mut mapping=BTreeMap::new();
    for(index,resource)in native.resources.iter_mut().enumerate(){
        let relationship=if let Some(base64)=&resource.data_base64{
            let mime=resource.mime_type.as_deref().ok_or_else(||invalid("shape resource is missing a MIME type"))?;
            let extension=match mime{"image/png"=>"png","image/jpeg"=>"jpg","image/gif"=>"gif","image/bmp"=>"bmp","image/webp"=>"webp",_=>return Err(invalid("shape image MIME requires a native adapter"))};
            let path=format!("word/media/shape{native_id}Image{index}.{extension}");let bytes=office_io_common::document_custom_xml::decode_resource(base64).map_err(ExportError::invalid)?;
            context.package.add_binary(&path,mime,bytes)?;context.relationship(&format!("{}/image",shapes::REL_NS),&format!("media/shape{native_id}Image{index}.{extension}"),false)?
        }else{let target=resource.target.as_deref().ok_or_else(||invalid("shape external resource has no target"))?;context.relationship(&format!("{}/{}",shapes::REL_NS,resource.kind),target,true)?};
        mapping.insert(resource.id.clone(),relationship.clone());resource.id=relationship;
    }replace_relationships(&mut anchor,&mapping);
    let drawing=word_drawing(&shape,native_id,&anchor)?;
    let node=xml::parse(&drawing).map_err(ExportError::invalid)?;let fingerprint=shapes::fingerprint(&node,&native.resources).map_err(ExportError::invalid)?;
    let mut author=author;for key in ["officeShapeGeometry","officeShapeTransform","officeShapeUnmapped","officeSmartArtShapes"]{author.as_object_mut().unwrap().remove(key);}
    context.shapes.source.projections.push(contract::Projection{part_name:context.relationship_owner.clone(),native_id,fingerprint,resources:native.resources,author,theme_fingerprint:None});
    for code in native.unmapped{context.warnings.push(ExportWarning::new("DOCUMENT_SHAPE_NATIVE_PROJECTION",format!("{id}: {code}")));}
    Ok(Some(format!("<w:r>{drawing}</w:r>")))
}
fn word_drawing(shape:&shapes::Shape,native_id:u32,anchor:&Element)->Result<String,ExportError>{
    let id=shape.id.as_str();
    let object=anchor.children.iter().find(|n|shapes::native::drawing(n,"sp")||shapes::native::drawing(n,"cxnSp")||shapes::native::drawing(n,"grpSp")).ok_or_else(||invalid("missing native shape body"))?;
    let object=to_word(object)?;let uri=if object.starts_with("<wpg:"){contract::WPG_NS}else{contract::WPS_NS};
    let extent=shapes::native::child(&anchor,"ext").ok_or_else(||invalid("missing native shape extent"))?;let width=extent.attribute_ns("","cx").unwrap_or("1");let height=extent.attribute_ns("","cy").unwrap_or("1");
    let placement=shape.placement.as_ref().ok_or_else(||invalid("Docs shape has no paragraph placement"))?;let wrapping=shapes::string(placement,"wrappingStyle","inline");
    let dimensions=format!("<wp:extent cx=\"{width}\" cy=\"{height}\"/><wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/>");
    let identity=format!("<wp:docPr id=\"{native_id}\" name=\"{}\" descr=\"{}\"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect=\"0\"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri=\"{uri}\">{object}</a:graphicData></a:graphic>",xml::escape(shape.name.as_deref().unwrap_or(id)),xml::escape(shape.description.as_deref().unwrap_or("")));
    let content=if wrapping=="inline"{format!("<wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\">{dimensions}{identity}</wp:inline>")}
        else{let side=shapes::string(&placement,"wrapSide","both");let wrap=match wrapping{"wrapSquare"=>format!("<wp:wrapSquare wrapText=\"{}\"/>",if side=="both"{"bothSides"}else{side}),"wrapTopAndBottom"=>"<wp:wrapTopAndBottom/>".into(),"behindText"|"inFrontOfText"=>"<wp:wrapNone/>".into(),_=>return Err(invalid("unknown document shape wrapping"))};let layer=placement.get("layer").and_then(Value::as_i64).unwrap_or(0).clamp(0,1_000_000);let mut distance=String::new();for(key,target)in[("top","distT"),("bottom","distB"),("left","distL"),("right","distR")]{distance.push_str(&format!(" {target}=\"{}\"",shapes::emu(shapes::number(&placement["distances"],key,0.0).map_err(ExportError::invalid)?).map_err(ExportError::invalid)?));}
            format!("<wp:anchor simplePos=\"0\" relativeHeight=\"{layer}\" behindDoc=\"{}\" locked=\"{}\" layoutInCell=\"{}\" allowOverlap=\"{}\"{distance}><wp:simplePos x=\"0\" y=\"0\"/>{}{}{dimensions}{wrap}{identity}</wp:anchor>",u8::from(wrapping=="behindText"),u8::from(shapes::flag(&placement,"lockAnchor",false)),u8::from(shapes::flag(&placement,"layoutInCell",true)),u8::from(shapes::flag(&placement,"allowOverlap",true)),position(&placement["positionH"],false,0.0)?,position(&placement["positionV"],true,0.0)?)};
    let drawing=format!("<w:drawing xmlns:w=\"{}\" xmlns:wp=\"{}\" xmlns:a=\"{}\" xmlns:r=\"{}\" xmlns:wps=\"{}\" xmlns:wpg=\"{}\">{content}</w:drawing>",contract::WORD_NS,contract::WP_NS,shapes::MAIN_NS,shapes::REL_NS,contract::WPS_NS,contract::WPG_NS);
    Ok(drawing)
}
pub(super) fn finish(context:&mut WriteContext<'_>)->Result<(),ExportError>{
    if context.shapes.authors.len()!=context.shapes.used.len(){return Err(invalid("orphan shape authors have no emitted real placeholders"));}
    if context.shapes.groups.skipped>0{context.warnings.push(ExportWarning::new("DOCUMENT_SHAPE_NATIVE_GROUP_HOST_PENDING",format!("{} drawing groups keep real member drawings and author grouping; mixed or incompatible paragraph/placement hosts still require the complete native group adapter",context.shapes.groups.skipped)));}
    if context.shapes.source.projections.is_empty()&&context.shapes.source.groups.is_empty(){return Ok(());}
    let theme=context.source_styles.theme_xml().map(xml::parse).transpose().map_err(ExportError::invalid)?.map(|node|node.fingerprint());
    for projection in &mut context.shapes.source.projections{projection.theme_fingerprint=theme.clone();}
    for group in &mut context.shapes.source.groups{group.theme_fingerprint=theme.clone();}
    context.package.add_xml(contract::SOURCE_PART,"application/xml",context.shapes.source.to_xml().map_err(ExportError::invalid)?)?;
    context.package.add_relationship(Some("word/document.xml"),"rIdDocumentShapes",office_io_common::document_custom_xml::CUSTOM_XML_RELATIONSHIP,&format!("../{}",contract::SOURCE_PART),false)
}
