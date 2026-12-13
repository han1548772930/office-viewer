//! Native axes are retained as author data. Character/line/column coordinates
//! are resolved by the existing document layout, never estimated during IO.
use super::*;

pub(super) fn axis(styles: &BTreeMap<String,String>, horizontal: bool) -> Result<contract::PositionAxis,String> {
    let name=if horizontal { "horizontal" } else { "vertical" };
    let raw=styles.get(&format!("mso-position-{name}-relative")).map(String::as_str).unwrap_or("margin");
    let base=match raw {
        "text" if horizontal=>"column", "text" if !horizontal=>"paragraph",
        "left-margin"=>"leftMargin", "right-margin"=>"rightMargin", "top-margin"=>"topMargin", "bottom-margin"=>"bottomMargin",
        "inner-margin"|"inside-margin"=>"insideMargin", "outer-margin"|"outside-margin"=>"outsideMargin", value=>value,
    };
    let bases:&[&str]=if horizontal { &["page","margin","leftMargin","rightMargin","insideMargin","outsideMargin","column","character"] }
        else { &["page","margin","topMargin","bottomMargin","insideMargin","outsideMargin","paragraph","line"] };
    if !bases.contains(&base) { return Err(invalid("nativeRelativePositionBase")); }
    let raw=styles.get(&format!("mso-position-{name}")).map(String::as_str).unwrap_or("absolute");
    let align=match raw { "absolute"=>"absolute", "center"=>"center", "left" if horizontal=>"start", "top" if !horizontal=>"start",
        "right" if horizontal=>"end", "bottom" if !horizontal=>"end", "inside"|"inner"=>"inside", "outside"|"outer"=>"outside", _=>return Err(invalid("nativePositionAlignment")) };
    let mut offset=styles.get(if horizontal { "margin-left" } else { "margin-top" }).map(|value|length(value)).transpose()?.unwrap_or(0.0);
    if align=="absolute" { offset+=styles.get(if horizontal { "left" } else { "top" }).map(|value|length(value)).transpose()?.unwrap_or(0.0); }
    if !offset.is_finite() || offset.abs()>100_000.0 { return Err(invalid("nativePositionOffsetBudget")); }
    Ok(contract::PositionAxis { relative_to:base.into(),align:align.into(),offset })
}
pub(super) fn needs_source(horizontal:&contract::PositionAxis,vertical:&contract::PositionAxis)->bool {
    [horizontal,vertical].iter().any(|axis|["column","character","paragraph","line"].contains(&axis.relative_to.as_str()))
}
pub(super) fn centre(axis:&contract::PositionAxis,horizontal:bool,extent:f64,page:Geometry,bidi:bool)->f64 {
    let start_inside=!bidi;
    let (start,end)=match (horizontal,axis.relative_to.as_str()) {
        (true,"page")=>(0.0,page.width),(false,"page")=>(0.0,page.height),
        (true,"margin")=>(page.left,page.width-page.right),(false,"margin")=>(page.top,page.height-page.bottom),
        (true,"leftMargin")=>(0.0,page.left),(true,"rightMargin")=>(page.width-page.right,page.width),
        (false,"topMargin")=>(0.0,page.top),(false,"bottomMargin")=>(page.height-page.bottom,page.height),
        (true,"insideMargin") if start_inside=>(0.0,page.left),(true,"outsideMargin") if !start_inside=>(0.0,page.left),
        (true,"insideMargin"|"outsideMargin")=>(page.width-page.right,page.width),
        (false,"insideMargin")=>(0.0,page.top),(false,"outsideMargin")=>(page.height-page.bottom,page.height),
        // The initial profile is only an author origin. Actual source boxes
        // are mandatory when the editor/print/export resolves this placement.
        (true,_)=>(page.left,page.width-page.right),(false,_)=>(page.top,page.height-page.bottom),
    };
    let align=match axis.align.as_str() { "inside"=>if start_inside { "start" } else { "end" }, "outside"=>if start_inside { "end" } else { "start" },value=>value };
    (if align=="center" { (start+end)/2.0 } else if align=="end" { end-extent/2.0 } else { start+extent/2.0 })+axis.offset
}
/// Real visible UTF-16 positions in the selected native story. Drawing text
/// boxes and field instructions are separate owners and do not consume source
/// characters. Paragraph order includes tables and supported inline wrappers.
pub(super) fn source(root_source:&Element,root:&Node,target:&Node)->Result<contract::PlacementSource,String> {
    fn paragraph(source:&Element,node:&Node,parent:&BTreeMap<String,String>,target:&Node,offset:&mut usize,depth:usize)->Result<Option<usize>,String> {
        if depth>64 || source.children.len()!=node.children.len() { return Err(invalid("nativePlacementSourceNesting")); }
        if std::ptr::eq(node,target) { return Ok(Some(*offset)); }
        let namespaces=scope(source,parent);
        if node.namespace.as_deref()==Some(MC) && node.name=="AlternateContent" {
            return match compatibility::selected(source,node,&namespaces)? {
                Some(index)=>paragraph(&source.children[index],&node.children[index],&namespaces,target,offset,depth+1),None=>Ok(None),
            };
        }
        if drawing::is_drawing(node) || node.namespace.as_deref()==Some(VML) && matches!(node.name.as_str(),"shape"|"shapetype")
            || word(node,"pPr") || word(node,"rPr") || word(node,"instrText") { return Ok(None); }
        let text=if word(node,"t") { Some(node.text.as_str()) } else if word(node,"tab") || word(node,"ptab") { Some("\t") }
            else if word(node,"br") || word(node,"cr") { Some("\n") } else if word(node,"noBreakHyphen") { Some("\u{2011}") }
            else if word(node,"softHyphen") { Some("\u{ad}") } else { None };
        if let Some(text)=text { *offset=offset.checked_add(text.encode_utf16().count()).filter(|offset|*offset<=1_000_000).ok_or_else(||invalid("nativePlacementSourceTextBudget"))?; return Ok(None); }
        for (source,child) in source.children.iter().zip(&node.children) { if let Some(found)=paragraph(source,child,&namespaces,target,offset,depth+1)? { return Ok(Some(found)); } } Ok(None)
    }
    fn visit(source:&Element,node:&Node,parent:&BTreeMap<String,String>,target:&Node,index:&mut u32,depth:usize)->Result<Option<contract::PlacementSource>,String> {
        if depth>64 || source.children.len()!=node.children.len() { return Err(invalid("nativePlacementSourceNesting")); }
        let namespaces=scope(source,parent);
        if node.namespace.as_deref()==Some(MC) && node.name=="AlternateContent" {
            return match compatibility::selected(source,node,&namespaces)? {
                Some(selected)=>visit(&source.children[selected],&node.children[selected],&namespaces,target,index,depth+1),None=>Ok(None),
            };
        }
        if word(node,"p") {
            let current=*index; *index=index.checked_add(1).filter(|index|*index<=1_000_000).ok_or_else(||invalid("nativePlacementSourceParagraphBudget"))?;
            if let Some(offset)=paragraph(source,node,parent,target,&mut 0,depth)? { return Ok(Some(contract::PlacementSource { paragraph_index:current,offset,block_id:None })); }
            return Ok(None);
        }
        if drawing::is_drawing(node) || node.namespace.as_deref()==Some(VML) && matches!(node.name.as_str(),"shape"|"shapetype") { return Ok(None); }
        for (source,child) in source.children.iter().zip(&node.children) { if let Some(found)=visit(source,child,&namespaces,target,index,depth+1)? { return Ok(Some(found)); } } Ok(None)
    }
    visit(root_source,root,&BTreeMap::new(),target,&mut 0,0)?.ok_or_else(||invalid("nativePlacementSourceParagraphMissing"))
}
