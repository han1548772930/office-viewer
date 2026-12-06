//! Install real unreferenced story parts before the single Duke extraction.
//! A current section paragraph identity, relationship and native part jointly
//! prove ownership. Old section indices or sidecar text are never replayed.
use std::{cell::RefCell, collections::{BTreeSet, HashMap}, io::Cursor};
use duke_pages::{DocModel, HeaderSection, FooterSection, OoxmlPackage,
    parse::{ParseContext, ParsedStyleSheet, parse_content_types, parse_document_xml, resolve_part_path}};
use office_io_common::{chart_xml::{self,Node}, conditional_format_xml,
    document_content_controls::word,
    document_custom_xml as opc, document_story_owners::{self as contract,StoryOwner}};
use zip::ZipArchive;
use crate::document_format_sidecar::{canonical_resource,read_xml};

const WORD_NAMESPACE:&str="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const WORD_2010_NAMESPACE:&str="http://schemas.microsoft.com/office/word/2010/wordml";

pub(crate) struct Resolved {pub section_index:usize,pub source:StoryOwner}
#[derive(Default)]
pub(crate) struct Restoration {pub owners:Vec<Resolved>,pub warnings:Vec<String>,pub retained:Vec<StoryOwner>}

fn native_boundaries(node:&Node,result:&mut Vec<Option<String>>){
    if word(node,"p"){
        if node.children.iter().find(|node|word(node,"pPr")).is_some_and(|properties|properties.children.iter().any(|node|word(node,"sectPr"))){
            result.push(node.attribute_ns(WORD_2010_NAMESPACE,"paraId").map(|id|id.to_uppercase()));
        }
        return;
    }
    if ["tbl","del","moveFrom","drawing","pict","txbxContent"].iter().any(|name|word(node,name)){return;}
    for child in &node.children{native_boundaries(child,result);}
}

pub(crate) fn restore(source:&mut DocModel,package:&OoxmlPackage,archive:&mut ZipArchive<Cursor<&[u8]>>,styles:&ParsedStyleSheet)->Result<Restoration,String>{
    let Some(xml)=read_xml(archive,contract::SOURCE_PART)?else{return Ok(Restoration::default());};
    let owners=contract::read(&xml)?;
    let body_part=source.metadata.source_part_names.as_ref().and_then(|parts|parts.get("document")).cloned().unwrap_or_else(||"word/document.xml".into());
    let body_xml=read_xml(archive,&body_part)?.ok_or("DOCX_STORY_OWNER_INVALID: actual document part is missing")?;
    let document=chart_xml::parse(&body_xml)?;
    let body=document.children.iter().find(|node|word(node,"body")).ok_or("DOCX_STORY_OWNER_INVALID: actual document has no body")?;
    let mut boundaries=Vec::new();native_boundaries(body,&mut boundaries);
    let mut paragraph_indices=HashMap::<String,Option<usize>>::new();
    for(index,id)in boundaries.iter().enumerate(){if let Some(id)=id{
        let entry=paragraph_indices.entry(id.clone()).or_insert(Some(index+1));if *entry!=Some(index+1){*entry=None;}
    }}
    let relationships=read_xml(archive,&opc::relationship_part(&body_part))?.map(|xml|opc::relationships(&xml)).transpose()?.unwrap_or_default();
    let mut references=BTreeSet::new();
    for name in ["headerReference","footerReference"]{for node in body.descendants(name).into_iter().filter(|node|word(node,name)){
        if let Some(id)=node.attribute_ns("http://schemas.openxmlformats.org/officeDocument/2006/relationships","id")
            .or_else(||node.attribute_ns("http://purl.oclc.org/ooxml/officeDocument/relationships","id")){references.insert(id.to_owned());}
    }}
    let content_types=parse_content_types(package);
    let mut result=Restoration::default();
    for owner in owners{
        let section=owner.boundary_paragraph_id.as_ref().map(|id|paragraph_indices.get(&id.to_uppercase()).copied().flatten()).unwrap_or(Some(0));
        let kind=if owner.story.ends_with("Footer")||owner.story=="footer"{"footer"}else{"header"};
        let relation=relationships.iter().find(|relation|relation.id==owner.relationship_id
            && !relation.external&&opc::relationship_is(&relation.kind,kind));
        let target=relation.map(|relation|opc::resolve_target(&body_part,&relation.target)).transpose()?;
        let current_section=section.and_then(|index|source.metadata.sections.as_ref().and_then(|sections|sections.get(index)));
        let reference_type=if owner.story.starts_with("firstPage"){"first"}else if owner.story.starts_with("evenPage"){"even"}else{"default"};
        let now_defined=current_section.is_some_and(|section|{
            if kind=="header"{section.header_sections.iter().any(|reference|reference.reference_type.as_deref().unwrap_or("default")==reference_type)}
            else{section.footer_sections.iter().any(|reference|reference.reference_type.as_deref().unwrap_or("default")==reference_type)}
        });
        if section.is_none()||current_section.is_none()||target.as_deref()!=Some(owner.part_name.as_str())
            ||references.contains(&owner.relationship_id)||now_defined{
            result.warnings.push(format!("Dormant {:?} story association has no unique current section/relationship; its old host was not restored",owner.story));
            result.retained.push(owner);continue;
        }
        let Some(part)=package.parts.get(&owner.part_name)else{
            result.warnings.push(format!("Dormant native story {} is missing; no old body was restored",owner.part_name));result.retained.push(owner);continue;
        };
        let canonical=canonical_resource(&part.content,if kind=="header"{"w:hdr"}else{"w:ftr"})?;
        let mut body=conditional_format_xml::parse(&canonical)?;
        body.name="body".into();body.namespace=WORD_NAMESPACE.into();body.qualified_name="w:body".into();body.set_attr("xmlns:w",WORD_NAMESPACE);
        let canonical=canonical_resource(&body.render(),"w:body")?;
        let relationships=package.parts.get(&opc::relationship_part(&owner.part_name)).map(|part|opc::relationships(&part.content)).transpose()?
            .into_iter().flatten().map(|relation|{
                let target=if relation.external{relation.target}else{resolve_part_path(&owner.part_name,&relation.target)};(relation.id,target)
            }).collect::<HashMap<_,_>>();
        let context=ParseContext{relationships,content_types:content_types.clone(),parts:&package.parts,binary_assets:&package.binary_assets,style_sheet:styles,warnings:RefCell::new(Vec::new())};
        let nodes=parse_document_xml(&canonical,&context);
        result.warnings.extend(context.warnings.into_inner());
        if kind=="header"{
            if !source.metadata.header_sections.iter().any(|header|header.part_name==owner.part_name){source.metadata.header_sections.push(HeaderSection{part_name:owner.part_name.clone(),reference_type:Some(reference_type.into()),nodes});}
        }else if !source.metadata.footer_sections.iter().any(|footer|footer.part_name==owner.part_name){source.metadata.footer_sections.push(FooterSection{part_name:owner.part_name.clone(),reference_type:Some(reference_type.into()),nodes});}
        result.owners.push(Resolved{section_index:section.ok_or("DOCX_STORY_OWNER_INVALID: resolved section disappeared")?,source:owner});
    }
    if !result.owners.is_empty(){
        let document_id=source.metadata.document_id.clone().unwrap_or_else(||"unsaved".into());
        duke_pages::structured::assign_source_ids(source,&document_id);
    }
    Ok(result)
}

#[cfg(test)]
mod tests{
    use super::*;
    #[test]
    fn current_paragraph_identity_tracks_section_insertion_and_ignores_nested_tables(){
        let xml=format!("<w:body xmlns:w=\"{WORD_NAMESPACE}\" xmlns:w14=\"{WORD_2010_NAMESPACE}\"><w:p><w:pPr><w:sectPr/></w:pPr></w:p><w:p w14:paraId=\"0AB12CD3\"><w:pPr><w:sectPr/></w:pPr></w:p><w:tbl><w:tr><w:tc><w:p w14:paraId=\"0BAD0001\"><w:pPr><w:sectPr/></w:pPr></w:p></w:tc></w:tr></w:tbl></w:body>");
        let root=chart_xml::parse(&xml).unwrap();let mut boundaries=Vec::new();native_boundaries(&root,&mut boundaries);
        assert_eq!(boundaries,vec![None,Some("0AB12CD3".into())]);
    }
}
