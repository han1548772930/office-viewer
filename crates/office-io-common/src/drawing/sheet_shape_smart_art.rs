//! Actual SmartArt presentation cache. This is an editable native group of the
//! resolved presentation shapes, not a DiagramML data/layout graph substitute.
use super::*;
fn remap(node:&mut Element,mapping:&BTreeMap<String,String>){
    let fields=node.attribute_namespaces.iter().filter(|(_,ns)|ns.as_str()==REL_NS||ns.as_str()=="http://purl.oclc.org/ooxml/officeDocument/relationships").map(|(name,_)|name.clone()).collect::<Vec<_>>();
    for field in fields{if let Some(value)=node.attrs.get_mut(&field){if let Some(replacement)=mapping.get(value){*value=replacement.clone();}}}for child in &mut node.children{remap(child,mapping);}
}
pub(super) fn write(shape:&Shape,native_id:u32,ids:&BTreeMap<String,u32>)->Result<NativeShape,String>{
    if shape.office_smart_art_shapes.is_empty(){return Err(invalid("SmartArt requires its current resolved presentation cache before native export"));}
    let frame=shape.office_shape_transform.as_ref().unwrap_or(&shape.geometry);let m=&frame.matrix;
    let points=[(0.0,0.0),(frame.width,0.0),(0.0,frame.height),(frame.width,frame.height)].map(|(x,y)|(m.a*x+m.c*y+m.e,m.b*x+m.d*y+m.f));
    let left=points.iter().map(|p|p.0).fold(f64::INFINITY,f64::min);let top=points.iter().map(|p|p.1).fold(f64::INFINITY,f64::min);let right=points.iter().map(|p|p.0).fold(f64::NEG_INFINITY,f64::max);let bottom=points.iter().map(|p|p.1).fold(f64::NEG_INFINITY,f64::max);
    let(x,y,w,h)=(emu(left)?,emu(top)?,emu(right-left)?.max(1),emu(bottom-top)?.max(1));
    let mut resources=Vec::new();let mut unmapped=shape.office_shape_unmapped.clone();unmapped.push("SHEET_SMARTART_NATIVE_PRESENTATION_ONLY".into());let mut children=String::new();
    for(index,child)in shape.office_smart_art_shapes.iter().enumerate(){
        let id=*ids.get(&child.id).ok_or_else(||invalid("SmartArt presentation has no allocated native ID"))?;
        let mut native=super::write(child,id,ids)?;let mut anchor=xml::parse(&native.anchor)?;let mut mapping=BTreeMap::new();
        for(resource_index,resource)in native.resources.iter_mut().enumerate(){let old=resource.id.clone();resource.id=format!("rIdCached{index}Resource{resource_index}");mapping.insert(old,resource.id.clone());}
        remap(&mut anchor,&mapping);
        let body=anchor.children.iter().find(|n|native::drawing(n,"sp")||native::drawing(n,"cxnSp")||native::drawing(n,"grpSp")).ok_or_else(||invalid("SmartArt cache contains an unsupported native presentation object"))?;
        children.push_str(&anchor.detached_child(body).render());resources.extend(native.resources);unmapped.extend(native.unmapped);
        if child.metadata.as_ref().and_then(|m|m.get("smartArtSource")).is_some_and(|s|s.get("textGeometry").is_some()||s.get("textBodyPadding").is_some()){unmapped.push("SHEET_SMARTART_NATIVE_INDEPENDENT_TEXT_FRAME_PENDING".into());}
    }
    let hidden=if shape.visible==Some(false){" hidden=\"1\""}else{""};let locks=if shape.selectable==Some(false){"<a:grpSpLocks noSelect=\"1\"/>"}else{""};
    let body=format!("<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id=\"{native_id}\" name=\"{}\" descr=\"{}\"{hidden}/><xdr:cNvGrpSpPr>{locks}</xdr:cNvGrpSpPr></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x=\"{x}\" y=\"{y}\"/><a:ext cx=\"{w}\" cy=\"{h}\"/><a:chOff x=\"{x}\" y=\"{y}\"/><a:chExt cx=\"{w}\" cy=\"{h}\"/></a:xfrm></xdr:grpSpPr>{children}</xdr:grpSp>",xml::escape(shape.name.as_deref().unwrap_or(&shape.id)),xml::escape(shape.description.as_deref().unwrap_or("")));
    let bounds=Affine{width:right-left,height:bottom-top,matrix:Matrix{a:1.0,b:0.0,c:0.0,d:1.0,e:left,f:top}};
    unmapped.sort();unmapped.dedup();Ok(NativeShape{anchor:geometry::anchor(shape,&body,&bounds)?,resources,unmapped})
}
