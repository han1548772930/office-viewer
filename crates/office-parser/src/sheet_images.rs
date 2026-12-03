//! Typed worksheet pictures/backgrounds use their real drawing and media parts.
use std::io::{BufReader,Cursor,Read};
use zip::ZipArchive;
use serde_json::{Value,json};
use office_io_common::{sheet_image as images,sheet_shape as shapes,conditional_format_xml::{self as xml,Element,XmlSelectionLimits}};
use crate::{model::WorkbookPayload,xlsx_parts,sheet_shapes};
#[path="sheet_cell_images.rs"]mod cell_images;
pub(crate) fn source(archive:&mut ZipArchive<Cursor<&[u8]>>,paths:&[String])->Result<Option<images::Source>,String>{
 let mut source=None;for path in paths{let mut file=archive.by_name(path).map_err(|error|images::invalid(&error.to_string()))?;let mut prefix=[0u8;4096];let length=file.read(&mut prefix).map_err(|error|images::invalid(&error.to_string()))?;if path!=images::SOURCE_PART&&!String::from_utf8_lossy(&prefix[..length]).contains(images::SOURCE_NS){continue;}if file.size()>shapes::MAX_BYTES as u64{return Err(images::invalid("image source exceeds 32 MiB"));}let mut bytes=prefix[..length].to_vec();file.take(shapes::MAX_BYTES as u64+1).read_to_end(&mut bytes).map_err(|error|images::invalid(&error.to_string()))?;let text=office_io_common::document_custom_xml::decode_xml_text(&bytes,shapes::MAX_BYTES)?.0;if source.replace(images::Source::from_xml(&text)?).is_some(){return Err(images::invalid("duplicate native image sources"));}}Ok(source)
}
pub(crate) fn restore(bytes:&[u8],workbook:&mut WorkbookPayload)->Result<Vec<String>,String>{
 let mut archive=ZipArchive::new(Cursor::new(bytes)).map_err(|error|images::invalid(&error.to_string()))?;let parts=xlsx_parts::workbook_parts(&mut archive)?;let source=source(&mut archive,&parts.custom_xml)?;let types=sheet_shapes::content_types(&mut archive)?;let mut warnings=Vec::new();let mut total=0usize;let mut count=0usize;let mut fresh_pictures=std::collections::BTreeSet::new();let mut sheet_indices=std::collections::BTreeMap::new();
 for part in parts.sheets.into_iter().chain(parts.chart_sheets){
  let Some(index)=workbook.sheets.iter().position(|sheet|sheet.name==part.name)else{continue;};sheet_indices.insert(part.office_sheet_id,index);let file=archive.by_name(&part.path).map_err(|error|images::invalid(&error.to_string()))?;if file.size()>512*1024*1024{return Err(images::invalid("worksheet picture scan exceeds 512 MiB"));}
  let selected=xml::extract(BufReader::new(file),XmlSelectionLimits::default(),|path,node|Ok(path.len()==2&&(path[0].is_main("worksheet")||path[0].is_main("chartsheet"))&&(node.is_main("drawing")||node.is_main("picture"))))?;
  let relationships=sheet_shapes::relations(&mut archive,&part.path)?;
  for node in selected.fragments{
   let relationship_id=node.attribute_ns(shapes::REL_NS,"id").or_else(||node.attribute_ns(office_io_common::document_drawing_package::STRICT_REL_NS,"id")).ok_or_else(||images::invalid("native picture/drawing has no relationship"))?;let relation=relationships.iter().find(|relation|relation.id==relationship_id).ok_or_else(||images::invalid("native picture relationship is missing"))?;
   if node.is_main("picture"){
    if relation.kind!="image"{return Err(images::invalid("worksheet background relationship is not an image"));}
    let mut holder=Element::prefixed(shapes::DRAWING_NS,"xdr","pic");let mut blip=Element::prefixed(shapes::MAIN_NS,"a","blip");blip.set_attr_ns(shapes::REL_NS,"r:embed",relationship_id);holder.push(blip);let resources=sheet_shapes::resources(&mut archive,&part.path,&holder,&relationships,&types)?;
    if let Some(prior)=source.as_ref().and_then(|source|source.backgrounds.iter().find(|projection|projection.office_sheet_id==part.office_sheet_id&&shapes::fingerprint(&node,&resources).is_ok_and(|fingerprint|fingerprint==projection.fingerprint))){workbook.sheets[index].background_image=Some(prior.author.clone());continue;}
    if relation.external{workbook.sheets[index].background_image=Some(json!({"source":relation.target,"imageSourceType":"URL","scaleX":1,"scaleY":1}));continue;}
    let resource=resources.first().ok_or_else(||images::invalid("background media is missing"))?;let mime=resource.mime_type.as_deref().ok_or_else(||images::invalid("background media has no MIME"))?;let base64=resource.data_base64.as_deref().ok_or_else(||images::invalid("background media has no bytes"))?;
    workbook.sheets[index].background_image=Some(json!({"resource":{"id":format!("office-background-{}",part.office_sheet_id),"name":"Office background","mimeType":mime,"source":format!("data:{mime};base64,{base64}"),"width":1,"height":1,"byteLength":office_io_common::document_custom_xml::resource_byte_length(base64)?},"scaleX":1,"scaleY":1}));continue;
   }
   if relation.external||relation.kind!="drawing"{return Err(images::invalid("worksheet drawing relationship is not a local drawing"));}
   let path=xlsx_parts::resolve_target(&part.path,&relation.target).ok_or_else(||images::invalid("drawing escapes package"))?;let root=xml::parse(&xlsx_parts::required_xml_part(&mut archive,&path)?)?;let drawing_relations=sheet_shapes::relations(&mut archive,&path)?;
   for anchor in &root.children{
    let picture=anchor.children.iter().find(|node|shapes::native::drawing(node,"pic"));
    let id=if let Some(picture)=picture{picture.descendants("cNvPr").first().and_then(|node|node.attribute_ns("","id")).and_then(|value|value.parse::<u32>().ok()).filter(|id|*id>0).ok_or_else(||images::invalid("native picture has no identity"))?}else if anchor.children.iter().any(|node|shapes::native::drawing(node,"grpSp")){let Some(id)=shapes::native::anchor_ids(anchor)?.first().copied()else{continue;};if source.as_ref().is_none_or(|source|!source.projections.iter().any(|projection|projection.office_sheet_id==part.office_sheet_id&&projection.native_id==id&&projection.parent_native_id.is_none())){continue;}id}else{continue;};
    let resources=sheet_shapes::resources(&mut archive,&path,anchor,&drawing_relations,&types)?;let prior=source.as_ref().and_then(|source|source.projections.iter().find(|projection|projection.office_sheet_id==part.office_sheet_id&&projection.native_id==id&&projection.parent_native_id.is_none()));
    let fresh=prior.is_some_and(|prior|shapes::fingerprint(anchor,&resources).is_ok_and(|fingerprint|fingerprint==prior.fingerprint));if fresh{fresh_pictures.insert((part.office_sheet_id,id));}if picture.is_none()&&!fresh{continue;}let mut author=if fresh{prior.unwrap().author.clone()}else{images::read(anchor,resources,&format!("office-image-{}-{id}",part.office_sheet_id))?};
    if !fresh{if let Some(prior)=prior{author["metadata"]["retainedImageAuthors"]=json!([prior.author]);warnings.push(format!("SHEET_IMAGE_NATIVE_EDITS: {} / {id}; current picture/media takes precedence",part.name));}}
    let native=author.get_mut("metadata").and_then(Value::as_object_mut);if let Some(metadata)=native{metadata.insert("officeNativeImageId".into(),json!(id));}else{author["metadata"]=json!({"officeNativeImageId":id});}
    total=total.saturating_add(serde_json::to_vec(&author).map_err(|error|images::invalid(&error.to_string()))?.len());count+=1;if count>shapes::MAX_SHAPES||total>shapes::MAX_BYTES{return Err(images::invalid("native image authors exceed budget"));}workbook.sheets[index].images.push(author);
   }
  }
 }warnings.extend(cell_images::restore(workbook,source.as_ref(),&fresh_pictures,&sheet_indices)?);Ok(warnings)
}
