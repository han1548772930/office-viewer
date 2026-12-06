//! XLSX SmartArt host wrapper. All DiagramML resources are already materialized
//! by smart_art_package; the ordinary picture relationship writer must not run.
use std::collections::BTreeMap;
use crate::{ExportError,opc::Package};
use office_io_common::{sheet_shape::{self as shape,Shape,NativeShape},smart_art_native as native,conditional_format_xml as xml};
pub(crate) struct WrittenSmartArt {pub(crate) native:NativeShape,pub(crate) fingerprint:String}
pub(crate) fn write_shape(package:&mut Package,path:&str,shape:&Shape,native_id:u32,_ids:&BTreeMap<String,u32>)->Result<Option<WrittenSmartArt>,ExportError>{
    let Some(written)=crate::smart_art_package::write(package,path,shape,native_id)?else{return Ok(None);};
    let anchor=native::sheet_anchor(shape,native_id,&written.ids).map_err(ExportError::invalid)?;
    let fingerprint=shape::fingerprint(&xml::parse(&anchor).map_err(ExportError::invalid)?,&written.resources).map_err(ExportError::invalid)?;
    Ok(Some(WrittenSmartArt{native:NativeShape{anchor,resources:written.resources,unmapped:written.unmapped},fingerprint}))
}

