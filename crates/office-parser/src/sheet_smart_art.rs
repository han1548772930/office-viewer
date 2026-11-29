//! Native XLSX graphicFrame SmartArt adapters. Current native parts are read
//! before optional exact-author proof; removed frames never restore an author.
use std::{collections::{BTreeMap,BTreeSet},io::{BufReader,Cursor,Read,Seek}};
use zip::ZipArchive;
use serde_json::{Value,json};
use office_io_common::{sheet_shape as shape,smart_art_instructions as program,
    conditional_format_xml::{self as xml,Element,XmlSelectionLimits}};
use crate::{model::WorkbookPayload,xlsx_parts,sheet_shapes};

pub(crate) struct ReadSmartArt {pub(crate) shape:shape::Shape,pub(crate) resources:Vec<shape::Resource>,pub(crate) fingerprint:String,pub(crate) native_id:u32,pub(crate) fresh:bool,pub(crate) warnings:Vec<String>}
pub(crate) fn graphic_data(frame:&Element)->Option<&Element>{if !shape::native::drawing(frame,"graphicFrame"){return None;}frame.children.iter().find(|n|shape::native::main(n,"graphic"))?.children.iter().find(|n|shape::native::main(n,"graphicData")&&n.attribute_ns("","uri").is_some_and(|uri|matches!(uri,program::DIAGRAM_NS|program::STRICT_DIAGRAM_NS)))}
pub(crate) fn is_anchor(anchor:&Element)->bool{anchor.children.iter().any(|frame|graphic_data(frame).is_some())}
pub(crate) fn resources_for_anchor<R:Read+Seek>(archive:&mut ZipArchive<R>,owner:&str,anchor:&Element)->Result<Vec<shape::Resource>,String>{
    fn collect<'a>(node:&'a Element,out:&mut Vec<&'a Element>){if let Some(data)=graphic_data(node){out.push(data);return;}for child in &node.children{collect(child,out);}}
    let mut owners=Vec::new();collect(anchor,&mut owners);let mut result=Vec::new();for data in owners{let Some((parts,ids))=crate::smart_art_package::parts(archive,owner,data)?else{return Err(program::invalid("SmartArt dependency lost its DiagramML owner"));};result.extend(parts.proof_resources(&ids)?);}Ok(result)
}
/// Embedded objects keep local frames here; native_groups applies the actual
/// ancestor group affine once when it builds the shared editable drawing graph.
pub(crate) fn read_embedded<R:Read+Seek>(archive:&mut ZipArchive<R>,owner:&str,anchor:&Element,sheet_id:&str,office_sheet_id:u32,source:Option<&shape::Source>,theme_xml:Option<String>)->Result<BTreeMap<u32,shape::Shape>,String>{
    fn frames<'a>(node:&'a Element,out:&mut Vec<&'a Element>){for child in &node.children{if graphic_data(child).is_some(){out.push(child);}else if shape::native::drawing(child,"grpSp"){frames(child,out);}}}
    let mut found=Vec::new();frames(anchor,&mut found);if found.len()>shape::MAX_SHAPES{return Err(program::limit("nested SmartArt count exceeds 10000"));}let mut result=BTreeMap::new();let mut total=0usize;
    for frame in found{let mut holder=Element::prefixed(shape::DRAWING_NS,"xdr","absoluteAnchor");holder.push(frame.clone());let parsed=read_anchor(archive,owner,&holder,sheet_id,office_sheet_id,source,theme_xml.clone())?.ok_or_else(||program::invalid("embedded SmartArt is missing its DiagramML parts"))?;total=total.saturating_add(serde_json::to_vec(&parsed.shape).map_err(|e|program::invalid(&e.to_string()))?.len());if total>shape::MAX_BYTES||result.insert(parsed.native_id,parsed.shape).is_some(){return Err(program::limit("embedded SmartArt source exceeds count/byte budget or repeats an identity"));}}
    Ok(result)
}
fn projection_frame(anchor:&Element,frame:&Element,sheet_id:&str,identity:&str)->Result<shape::Shape,String>{
    let nv=frame.children.iter().find(|n|shape::native::drawing(n,"nvGraphicFramePr")).ok_or_else(||program::invalid("SmartArt graphicFrame lacks nonvisual properties"))?;let named=nv.children.iter().find(|n|shape::native::drawing(n,"cNvPr")).ok_or_else(||program::invalid("SmartArt graphicFrame lacks identity"))?;
    let transform=frame.children.iter().find(|n|shape::native::drawing(n,"xfrm")).ok_or_else(||program::invalid("SmartArt graphicFrame lacks transform"))?;
    let mut transform=frame.detached_child(transform);transform.namespace=shape::MAIN_NS.into();transform.name="xfrm".into();transform.qualified_name="a:xfrm".into();
    let mut object=Element::prefixed(shape::DRAWING_NS,"xdr","sp");let mut visual=Element::prefixed(shape::DRAWING_NS,"xdr","nvSpPr");visual.push(named.clone());let mut properties=Element::prefixed(shape::DRAWING_NS,"xdr","cNvSpPr");
    if let Some(locks)=nv.descendants("graphicFrameLocks").first(){let mut locks=locks.clone();locks.name="spLocks".into();locks.qualified_name="a:spLocks".into();properties.push(locks);}visual.push(properties);object.push(visual);
    let mut props=Element::prefixed(shape::DRAWING_NS,"xdr","spPr");props.push(transform);let mut geometry=Element::prefixed(shape::MAIN_NS,"a","prstGeom");geometry.set_attr("prst","rect");geometry.push(Element::prefixed(shape::MAIN_NS,"a","avLst"));props.push(geometry);object.push(props);
    let mut holder=anchor.clone();holder.replace_children(|node|shape::native::drawing(node,"graphicFrame"),vec![object]);let id=named.attribute_ns("","id").ok_or_else(||program::invalid("SmartArt frame ID is absent"))?;let mut result=shape::native::read(&holder,sheet_id,Vec::new(),&BTreeMap::from([(id.into(),identity.into())]))?;result.metadata=None;Ok(result)
}
pub(crate) fn read_anchor<R:Read+Seek>(archive:&mut ZipArchive<R>,owner:&str,anchor:&Element,sheet_id:&str,office_sheet_id:u32,source:Option<&shape::Source>,theme_xml:Option<String>)->Result<Option<ReadSmartArt>,String>{
    let Some(frame)=anchor.children.iter().find(|frame|graphic_data(frame).is_some())else{return Ok(None);};let data=graphic_data(frame).unwrap();let named=frame.children.iter().find(|n|shape::native::drawing(n,"nvGraphicFramePr")).and_then(|nv|nv.children.iter().find(|n|shape::native::drawing(n,"cNvPr"))).ok_or_else(||program::invalid("SmartArt frame has no native identity"))?;
    let native_id=named.attribute_ns("","id").and_then(|id|id.parse::<u32>().ok()).filter(|id|*id>0).ok_or_else(||program::invalid("SmartArt native identity is invalid"))?;
    let prior=source.and_then(|source|source.projections.iter().find(|p|p.office_sheet_id==office_sheet_id&&p.native_id==native_id));let identity=prior.map(|prior|prior.author.id.clone()).unwrap_or_else(||format!("office-smart-art-{office_sheet_id}-{native_id}"));let mut current=projection_frame(anchor,frame,sheet_id,&identity)?;
    let parsed=crate::smart_art_package::read(archive,owner,data,(current.geometry.width,current.geometry.height),theme_xml.clone())?.ok_or_else(||program::invalid("SmartArt host and native diagram type disagree"))?;
    let fingerprint=shape::fingerprint(anchor,&parsed.resources)?;let theme_fingerprint=theme_xml.as_deref().map(xml::parse).transpose()?.map(|node|node.fingerprint());
    let fresh=prior.is_some_and(|prior|prior.fingerprint==fingerprint&&prior.theme_fingerprint.as_ref().is_none_or(|expected|Some(expected)==theme_fingerprint.as_ref()));
    current.shape_data=Some(json!({"version":1,"smartArt":parsed.smart_art}));current.metadata=Some(json!({"officeSmartArtSource":parsed.source,"officeSmartArtHost":{"version":1,"anchorXml":anchor.render(),"nativeId":native_id}}));
    let mut warnings=parsed.unmapped;if fresh{let mut restored=prior.unwrap().author.clone();restored.sheet_id=Some(sheet_id.into());current=restored;}else if let Some(prior)=prior{current.metadata.as_mut().unwrap()["retainedShapeAuthors"]=json!([prior.author]);warnings.push("SMART_ART_NATIVE_EDITS: current DiagramML data/layout/style/colors/cache/resources take precedence over retained author".into());}
    current.validate()?;Ok(Some(ReadSmartArt{shape:current,resources:parsed.resources,fingerprint,native_id,fresh,warnings}))
}
/// Optional whole-workbook hook matching the existing worksheet shape adapter.
/// Hosts already scanning drawings may instead call read_anchor in that pass.
pub(crate) fn restore(bytes:&[u8],workbook:&mut WorkbookPayload)->Result<Vec<String>,String>{
    let mut archive=ZipArchive::new(Cursor::new(bytes)).map_err(|e|program::invalid(&e.to_string()))?;let parts=xlsx_parts::workbook_parts(&mut archive)?;let (source,_)=sheet_shapes::sources(&mut archive,&parts)?;
    let workbook_relations=sheet_shapes::relations(&mut archive,&parts.workbook_path)?;let theme=workbook_relations.iter().find(|relation|relation.kind=="theme"&&!relation.external).map(|relation|xlsx_parts::resolve_target(&parts.workbook_path,&relation.target).ok_or_else(||program::invalid("SmartArt theme escapes the package"))).transpose()?.map(|path|xlsx_parts::required_xml_part(&mut archive,&path)).transpose()?;
    let mut warnings=Vec::new();let mut seen=BTreeSet::new();let mut total=0usize;let mut count=0usize;
    for part in &parts.sheets{let Some(sheet_index)=workbook.sheets.iter().position(|sheet|sheet.name==part.name)else{continue;};let file=archive.by_name(&part.path).map_err(|e|program::invalid(&e.to_string()))?;if file.size()>512*1024*1024{return Err(program::limit("worksheet SmartArt scan exceeds 512 MiB"));}
        let selected=xml::extract(BufReader::new(file),XmlSelectionLimits::default(),|path,node|Ok(path.len()==2&&path[0].is_main("worksheet")&&node.is_main("drawing")))?;if selected.fragments.len()>1{return Err(program::invalid("worksheet has multiple drawing owners"));}let Some(drawing)=selected.fragments.first()else{continue;};let relations=sheet_shapes::relations(&mut archive,&part.path)?;let id=drawing.attribute_ns(shape::REL_NS,"id").or_else(||drawing.attribute_ns("http://purl.oclc.org/ooxml/officeDocument/relationships","id")).ok_or_else(||program::invalid("worksheet drawing relation is absent"))?;let relation=relations.iter().find(|relation|relation.id==id&&!relation.external&&relation.kind=="drawing").ok_or_else(||program::invalid("worksheet drawing relationship is not internal/typed"))?;let path=xlsx_parts::resolve_target(&part.path,&relation.target).ok_or_else(||program::invalid("SmartArt drawing escapes package"))?;let root=xml::parse(&xlsx_parts::required_xml_part(&mut archive,&path)?)?;
        if !shape::native::drawing(&root,"wsDr"){return Err(program::invalid("SmartArt worksheet drawing has the wrong root"));}
        for anchor in &root.children{let Some(parsed)=read_anchor(&mut archive,&path,anchor,&format!("office-sheet-{}",part.office_sheet_id),part.office_sheet_id,source.as_ref(),theme.clone())?else{continue;};if !seen.insert((part.office_sheet_id,parsed.native_id)){return Err(program::invalid("duplicate SmartArt native object identity"));}
            let value=serde_json::to_value(&parsed.shape).map_err(|e|program::invalid(&e.to_string()))?;total=total.saturating_add(serde_json::to_vec(&value).map_err(|e|program::invalid(&e.to_string()))?.len());count+=1;if total>shape::MAX_BYTES||count>shape::MAX_SHAPES{return Err(program::limit("workbook SmartArt authors exceed 32 MiB/10000 objects"));}
            // If the shared group proof restored this same current object, keep
            // one author. A native frame remains the prerequisite in both paths.
            let matches=workbook.sheets[sheet_index].shapes.iter().position(|shape|shape.get("id").and_then(Value::as_str)==Some(&parsed.shape.id));if let Some(index)=matches{workbook.sheets[sheet_index].shapes[index]=value;}else{workbook.sheets[sheet_index].shapes.push(value);}warnings.extend(parsed.warnings);
        }
    }Ok(warnings)
}

