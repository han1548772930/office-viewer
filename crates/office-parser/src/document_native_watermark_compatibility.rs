//! MCE selects the first understood Choice, then Fallback. The complete
//! AlternateContent remains the source owner; inactive branches are not a
//! second watermark, and visible siblings must never be deleted with it.
use super::*;

fn mc(node: &Node, name: &str) -> bool { node.name == name && node.namespace.as_deref() == Some(MC) }
fn understood(namespace: &str) -> bool {
    matches!(namespace, contract::WORD_NS | contract::WORD_DRAWING_NS | contract::REL_NS | VML | OFFICE | WORD_VML
        | "http://purl.oclc.org/ooxml/wordprocessingml/main"
        | "http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing"
        | "http://schemas.openxmlformats.org/drawingml/2006/main"
        | "http://purl.oclc.org/ooxml/drawingml/main"
        | "http://schemas.openxmlformats.org/drawingml/2006/picture"
        | "http://purl.oclc.org/ooxml/drawingml/picture"
        | "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
        | "http://schemas.microsoft.com/office/word/2010/wordml"
        | "http://schemas.microsoft.com/office/word/2012/wordml")
}

pub(super) fn selected(source: &Element, node: &Node, namespaces: &BTreeMap<String,String>) -> Result<Option<usize>,String> {
    if !mc(node,"AlternateContent") || source.children.len()!=node.children.len() || node.children.len()>65 {
        return Err(invalid("nativeAlternateContentStructure"));
    }
    let mut chosen=None; let mut fallback=None; let mut choices=0;
    for (index,(source,child)) in source.children.iter().zip(&node.children).enumerate() {
        if mc(child,"Choice") {
            if fallback.is_some() { return Err(invalid("nativeAlternateChoiceAfterFallback")); }
            choices+=1;
            let required=child.attribute_ns("","Requires").ok_or_else(||invalid("nativeAlternateRequiresMissing"))?;
            let prefixes=required.split_whitespace().collect::<Vec<_>>();
            if prefixes.is_empty() || prefixes.len()>64 || prefixes.iter().any(|prefix|prefix.contains(':')) {
                return Err(invalid("nativeAlternateRequiresInvalid"));
            }
            let scope=scope(source,namespaces);
            if chosen.is_none() && prefixes.iter().all(|prefix|scope.get(*prefix).is_some_and(|namespace|understood(namespace))) { chosen=Some(index); }
        } else if mc(child,"Fallback") {
            if fallback.replace(index).is_some() { return Err(invalid("nativeAlternateFallbackDuplicate")); }
        } else { return Err(invalid("nativeAlternateBranchInvalid")); }
    }
    if choices==0 { return Err(invalid("nativeAlternateChoiceMissing")); }
    Ok(chosen.or(fallback))
}

/// Only the chosen branch contributes visible payload. Property nodes and
/// native text-path definitions are scaffolding; any other payload keeps the
/// complete wrapper authoritative until its own editor owner handles it.
fn dedicated(source: &Element, node: &Node, parent: &BTreeMap<String,String>, target: &Node, depth: usize) -> Result<bool,String> {
    if depth>64 || source.children.len()!=node.children.len() { return Err(invalid("nativeAlternateOwnerDepth")); }
    if std::ptr::eq(node,target) { return Ok(true); }
    let namespaces=scope(source,parent);
    if mc(node,"AlternateContent") {
        return match selected(source,node,&namespaces)? {
            Some(index)=>dedicated(&source.children[index],&node.children[index],&namespaces,target,depth+1), None=>Ok(true),
        };
    }
    if node.namespace.as_deref()==Some(VML) && node.name=="shapetype" { return Ok(true); }
    if ["pPr","rPr","sdtPr","sdtEndPr"].iter().any(|name|word(node,name)) { return Ok(true); }
    if !(mc(node,"Choice") || mc(node,"Fallback") || ["p","r","pict","sdt","sdtContent"].iter().any(|name|word(node,name))) || !node.text.trim().is_empty() {
        return Ok(false);
    }
    for (source,child) in source.children.iter().zip(&node.children) {
        if !dedicated(source,child,&namespaces,target,depth+1)? { return Ok(false); }
    }
    Ok(true)
}
pub(super) fn prove(shape: &Shape<'_>) -> Result<(),String> {
    if let Some(carrier)=&shape.alternate {
        if let Some(reason)=&carrier.retained_reason { return Err(reason.clone()); }
        if !dedicated(carrier.source,carrier.native,&carrier.namespaces,shape.native,0)? {
            return Err(invalid("nativeAlternateOwnerHasIndependentVisiblePayload"));
        }
    }
    Ok(())
}
