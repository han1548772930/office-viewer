//! Actual SmartArt OPC parts shared by the XLSX drawing and DOCX story hosts.
//! Callers use the returned proof directly; these resources are already written.
use std::collections::BTreeSet;
use crate::{ExportError,opc::Package};
use office_io_common::{smart_art_native as native,sheet_shape::{Shape,Resource},document_custom_xml as opc};

pub(crate) struct WrittenDiagram {pub(crate) graphic_data:String,pub(crate) resources:Vec<Resource>,pub(crate) unmapped:Vec<String>,pub(crate) ids:native::RelationshipIds}
fn extension(mime:&str)->Result<&'static str,ExportError>{Ok(match mime{"image/png"=>"png","image/jpeg"=>"jpg","image/gif"=>"gif","image/bmp"=>"bmp","image/webp"=>"webp","image/svg+xml"=>"svg","image/tiff"=>"tiff","image/x-emf"|"image/emf"=>"emf","image/x-wmf"|"image/wmf"=>"wmf",_=>return Err(ExportError::invalid("SMART_ART_NATIVE_INVALID: unsupported related image MIME"))})}
fn write_resources(package:&mut Package,owner:&str,base:&str,prefix:&str,resources:&[Resource])->Result<(),ExportError>{
    for(index,resource)in resources.iter().enumerate(){match resource.kind.as_str(){
        "image"=>if let Some(data)=&resource.data_base64{
            if resource.target.is_some(){return Err(ExportError::invalid("SMART_ART_NATIVE_INVALID: image has internal and external targets"));}
            let mime=resource.mime_type.as_deref().ok_or_else(||ExportError::invalid("SMART_ART_NATIVE_INVALID: related image lacks MIME"))?;let extension=extension(mime)?;
            let bytes=opc::decode_resource(data).map_err(ExportError::invalid)?;if bytes.is_empty()||bytes.len()>8*1024*1024{return Err(ExportError::invalid("SMART_ART_NATIVE_LIMIT: related image is empty or exceeds 8 MiB"));}
            let filename=format!("{prefix}Resource{}.{extension}",index+1);package.add_binary(&format!("{base}/media/{filename}"),mime,bytes)?;package.add_relationship(Some(owner),&resource.id,&format!("{}/image",office_io_common::sheet_shape::REL_NS),&format!("../media/{filename}"),false)?;
        }else{let target=resource.target.as_deref().filter(|target|target.starts_with("https://")||target.starts_with("http://")).ok_or_else(||ExportError::invalid("SMART_ART_NATIVE_INVALID: linked image requires HTTP target"))?;package.add_relationship(Some(owner),&resource.id,&format!("{}/image",office_io_common::sheet_shape::REL_NS),target,true)?;},
        "hyperlink"=>{let target=resource.target.as_deref().filter(|value|!value.is_empty()).ok_or_else(||ExportError::invalid("SMART_ART_NATIVE_INVALID: related hyperlink lacks target"))?;if resource.data_base64.is_some(){return Err(ExportError::invalid("SMART_ART_NATIVE_INVALID: hyperlink cannot contain part bytes"));}package.add_relationship(Some(owner),&resource.id,&format!("{}/hyperlink",office_io_common::sheet_shape::REL_NS),target,true)?;},
        _=>return Err(ExportError::invalid("SMART_ART_NATIVE_INVALID: related part requires a typed SmartArt resource adapter")),
    }}Ok(())
}
pub(crate) fn write(package:&mut Package,owner:&str,shape:&Shape,native_id:u32)->Result<Option<WrittenDiagram>,ExportError>{
    let Some(mut diagram)=native::write(shape).map_err(ExportError::invalid)?else{return Ok(None);};
    let owner=opc::canonical_part_name(owner).map_err(ExportError::invalid)?;let base=owner.split('/').next().filter(|value|matches!(*value,"xl"|"word")).ok_or_else(||ExportError::invalid("SMART_ART_NATIVE_INVALID: diagram requires its real XLSX/DOCX owner"))?;
    let owner_key=office_io_common::sheet_watermark::media_fingerprint(owner.as_bytes());let mut serial=0usize;
    let prefix=loop{let candidate=format!("{}Object{native_id}_{serial}",owner_key);if ["data","layout","quickStyle","colors","drawing"].iter().all(|name|!package.contains_part(&format!("{base}/diagrams/{name}{candidate}.xml"))){break candidate;}serial=serial.checked_add(1).ok_or_else(||ExportError::invalid("SMART_ART_NATIVE_LIMIT: part allocation overflow"))?;};
    let mut cache_id=native::cache_relationship_id(&office_io_common::conditional_format_xml::parse(&diagram.parts.data.xml).map_err(ExportError::invalid)?).map_err(ExportError::invalid)?.unwrap_or_else(||native::CACHE_REL_ID.to_owned());let existing=diagram.parts.data.resources.iter().map(|resource|resource.id.as_str()).collect::<BTreeSet<_>>();let mut suffix=0usize;while existing.contains(cache_id.as_str()){suffix+=1;cache_id=format!("{}_{suffix}",native::CACHE_REL_ID);}
    native::rebind_cache(&mut diagram.parts,&cache_id).map_err(ExportError::invalid)?;
    let ids=native::RelationshipIds::allocated(native_id);
    for(name,kind,mime,part)in diagram.parts.entries(){let path=format!("{base}/diagrams/{name}{prefix}.xml");package.add_xml(&path,mime,part.xml.clone())?;write_resources(package,&path,base,&format!("diagram{name}{prefix}"),&part.resources)?;
        let owner_cache_id=format!("rIdSmartArt{native_id}Drawing");let id=match name{"data"=>&ids.data,"layout"=>&ids.layout,"quickStyle"=>&ids.quick_style,"colors"=>&ids.colors,_=>&owner_cache_id};let relation=if name=="drawing"{native::DRAWING_REL.to_owned()}else{format!("{}/{kind}",office_io_common::sheet_shape::REL_NS)};
        // Absolute OPC targets retain the current owner's actual base even for
        // header/footer/note stories and relocated drawing owners.
        package.add_relationship(Some(&owner),id,&relation,&format!("/{path}"),false)?;
        if name=="drawing"{let data_path=format!("{base}/diagrams/data{prefix}.xml");package.add_relationship(Some(&data_path),&cache_id,native::DRAWING_REL,&format!("drawing{prefix}.xml"),false)?;}
    }
    let resources=diagram.parts.proof_resources(&ids).map_err(ExportError::invalid)?;
    Ok(Some(WrittenDiagram{graphic_data:ids.graphic_data().render(),resources,unmapped:diagram.unmapped,ids}))
}

