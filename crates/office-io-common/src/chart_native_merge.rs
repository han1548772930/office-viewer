//! Native chart updates use a three-way XML patch from the one chart writer.
//! Unchanged authored fields retain the original native subtree, including
//! unknown attributes, extension nodes, paints, effects and relationship IDs.
use std::collections::{BTreeMap,BTreeSet};
use serde_json::Value;
use crate::{conditional_format_xml::{self as xml,Element},chart_xml,chart_options};
pub const CHART_NS:&str="http://schemas.openxmlformats.org/drawingml/2006/chart";
pub const STRICT_CHART_NS:&str="http://purl.oclc.org/ooxml/drawingml/chart";
const MAIN_NS:&str="http://schemas.openxmlformats.org/drawingml/2006/main";
const STRICT_MAIN_NS:&str="http://purl.oclc.org/ooxml/drawingml/main";
const REL_NS:&str="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const STRICT_REL_NS:&str="http://purl.oclc.org/ooxml/officeDocument/relationships";
#[derive(Default)]
pub struct MergeOptions {pub refresh_data:bool,pub replace_external_data:bool}
pub struct MergeResult {pub xml:String,pub changed:bool}
pub fn invalid(message:&str)->String{format!("CHART_NATIVE_MERGE_INVALID: {message}")}
pub fn same_value(left:&Value,right:&Value)->bool{match(left,right){(Value::Number(a),Value::Number(b))=>a.as_f64()==b.as_f64(),(Value::Array(a),Value::Array(b))=>a.len()==b.len()&&a.iter().zip(b).all(|(a,b)|same_value(a,b)),(Value::Object(a),Value::Object(b))=>a.len()==b.len()&&a.iter().all(|(key,value)|b.get(key).is_some_and(|other|same_value(value,other))),_=>left==right}}
/// A deterministic, non-security fingerprint shared with the JS import
/// adapter. Float64 bytes avoid JSON integer/decimal spelling differences.
pub fn value_fingerprint(value:&Value)->Result<String,String>{fn bytes(hash:&mut u64,bytes:&[u8]){for byte in bytes{*hash^=u64::from(*byte);*hash=hash.wrapping_mul(0x100000001b3);}}fn visit(value:&Value,hash:&mut u64,depth:usize)->Result<(),String>{if depth>128{return Err(invalid("chart data fingerprint exceeds depth budget"));}match value{Value::Null=>bytes(hash,b"n"),Value::Bool(value)=>bytes(hash,if *value{b"t"}else{b"f"}),Value::Number(value)=>{bytes(hash,b"d");let number=value.as_f64().filter(|value|value.is_finite()).ok_or_else(||invalid("non-finite chart data fingerprint"))?;bytes(hash,&(if number==0.0{0.0}else{number}).to_le_bytes());},Value::String(value)=>{bytes(hash,b"s");bytes(hash,&(value.len()as u64).to_le_bytes());bytes(hash,value.as_bytes());},Value::Array(values)=>{bytes(hash,b"[");for value in values{visit(value,hash,depth+1)?;}bytes(hash,b"]");},Value::Object(values)=>{bytes(hash,b"{");for(key,value)in values.iter().collect::<BTreeMap<_,_>>(){visit(&Value::String(key.to_string()),hash,depth+1)?;visit(value,hash,depth+1)?;}bytes(hash,b"}");}}Ok(())}let mut hash=0xcbf29ce484222325u64;visit(value,&mut hash,0)?;Ok(format!("{hash:016x}"))}
fn namespace(value:&str)->&str{match value{STRICT_CHART_NS=>CHART_NS,STRICT_MAIN_NS=>MAIN_NS,STRICT_REL_NS=>REL_NS,other=>other}}
fn chart(node:&Element,name:&str)->bool{node.name==name&&namespace(&node.namespace)==CHART_NS}
pub fn is_chart_graphic(node:&Element)->bool{node.name=="graphicData"&&namespace(&node.namespace)==MAIN_NS
    &&node.attribute_ns("","uri").is_some_and(|uri|matches!(uri,CHART_NS|STRICT_CHART_NS))}
pub fn has_chart_graphic(node:&Element)->bool{if is_chart_graphic(node){return node.children.iter().any(|node|chart(node,"chart"));}
    node.children.iter().any(has_chart_graphic)}
fn cchild<'a>(node:&'a Element,name:&str)->Option<&'a Element>{node.children.iter().find(|node|chart(node,name))}
fn plot(node:&Element)->bool{namespace(&node.namespace)==CHART_NS&&node.name.ends_with("Chart")}
fn axis(node:&Element)->bool{namespace(&node.namespace)==CHART_NS&&matches!(node.name.as_str(),"catAx"|"valAx"|"dateAx"|"serAx")}
fn equal(left:&Element,right:&Element)->bool{left.fingerprint()==right.fingerprint()}
fn attributes(node:&Element)->BTreeMap<(String,String),(String,String)>{node.attrs.iter().filter(|(key,_)|key.as_str()!="xmlns"&&!key.starts_with("xmlns:")).map(|(key,value)|((namespace(node.attribute_namespaces.get(key).map(String::as_str).unwrap_or("")).to_owned(),key.rsplit(':').next().unwrap_or(key).to_owned()),(key.clone(),value.clone()))).collect()}
fn children(node:&Element)->Vec<(String,Element)>{let mut counts=BTreeMap::<String,usize>::new();node.children.iter().map(|child|{let key=format!("{}#{}",namespace(&child.namespace),child.name);let identity=if chart(child,"ser"){cchild(child,"idx").and_then(|index|index.attribute_ns("","val")).map(|value|format!("idx={value}"))}else if axis(child){cchild(child,"axId").and_then(|id|id.attribute_ns("","val")).map(|value|format!("axis={value}"))}else if ["dPt","dLbl","pt","legendEntry","bandFmt","pivotFmt"].contains(&child.name.as_str())&&namespace(&child.namespace)==CHART_NS{child.attribute_ns("","idx").or_else(||cchild(child,"idx").and_then(|index|index.attribute_ns("","val"))).map(|value|format!("idx={value}"))}else if child.name=="ext"{child.attribute_ns("","uri").map(|value|format!("uri={value}"))}else if chart(child,"errBars"){cchild(child,"errDir").and_then(|dir|dir.attribute_ns("","val")).map(|value|format!("dir={value}"))}else{None};let count=counts.entry(key.clone()).or_default();let identity=identity.unwrap_or_else(||{let value=count.to_string();*count+=1;value});(format!("{key}/{identity}"),child.clone())}).collect()}
fn rebase_namespace(node:&mut Element,target:&Element){
    let mut aliases=BTreeMap::<String,(String,String)>::new();
    fn collect(node:&Element,out:&mut BTreeMap<String,(String,String)>){
        let ns=namespace(&node.namespace).to_owned();let prefix=node.qualified_name.split_once(':').map(|(prefix,_)|prefix).unwrap_or("");
        out.entry(ns).or_insert_with(||(node.namespace.clone(),prefix.into()));
        for(name,ns)in &node.attribute_namespaces{if namespace(ns)==REL_NS{let prefix=name.split_once(':').map(|(prefix,_)|prefix).unwrap_or("r");out.entry(REL_NS.into()).or_insert_with(||(ns.clone(),prefix.into()));}}
        for child in &node.children{collect(child,out);}
    }
    collect(target,&mut aliases);
    let strict=matches!(target.namespace.as_str(),STRICT_CHART_NS|STRICT_MAIN_NS)
        || aliases.get(CHART_NS).is_some_and(|(ns,_)|ns==STRICT_CHART_NS);
    for(canonical,strict_ns,prefix)in [(CHART_NS,STRICT_CHART_NS,"c"),(MAIN_NS,STRICT_MAIN_NS,"a"),(REL_NS,STRICT_REL_NS,"r")]{
        aliases.entry(canonical.into()).or_insert_with(||((if strict{strict_ns}else{canonical}).into(),prefix.into()));
    }
    fn update(node:&mut Element,aliases:&BTreeMap<String,(String,String)>){
        if let Some((ns,prefix))=aliases.get(namespace(&node.namespace)){node.namespace=ns.clone();node.qualified_name=if prefix.is_empty(){node.name.clone()}else{format!("{prefix}:{}",node.name)};}
        let declarations=node.attrs.iter().filter(|(name,value)|(name.as_str()=="xmlns"||name.starts_with("xmlns:"))&&matches!(namespace(value),CHART_NS|MAIN_NS|REL_NS)).map(|(name,_)|name.clone()).collect::<Vec<_>>();
        for name in declarations{node.remove_attr(&name);}
        let attributes=node.attribute_namespaces.iter().filter_map(|(name,ns)|{
            if matches!(namespace(ns),CHART_NS|MAIN_NS|REL_NS){let(actual,prefix)=aliases.get(namespace(ns))?;let local=name.rsplit(':').next()?;let prefix=if prefix.is_empty(){if namespace(ns)==REL_NS{"r"}else{"a"}}else{prefix};Some((name.clone(),actual.clone(),format!("{prefix}:{local}"),node.attrs.get(name)?.clone()))}else{None}
        }).collect::<Vec<_>>();
        for(old,ns,name,value)in attributes{node.remove_attr(&old);node.set_attr_ns(&ns,&name,value);}
        for child in &mut node.children{update(child,aliases);}
    }
    update(node,&aliases);
}
fn update_title_text(original:&mut Element,baseline:&Element,current:&Element){
    fn text(node:&Element)->Vec<String>{node.descendants("p").into_iter().filter(|node|namespace(&node.namespace)==MAIN_NS).map(|paragraph|paragraph.descendants("t").into_iter().filter(|node|namespace(&node.namespace)==MAIN_NS).map(|node|node.text).collect::<String>()).collect()}
    let before=text(baseline);let after=text(current);if before==after{return;}
    let Some(target)=original.children.iter_mut().find(|node|chart(node,"tx")).and_then(|tx|tx.children.iter_mut().find(|node|chart(node,"rich")))else{return;};
    let paragraphs=target.children.iter().filter(|node|namespace(&node.namespace)==MAIN_NS&&node.name=="p").cloned().collect::<Vec<_>>();
    let mut next=Vec::new();
    for(index,content)in after.iter().enumerate(){
        let Some(template)=paragraphs.get(index).or_else(||paragraphs.first())else{continue;};let mut paragraph=template.clone();
        let mut run=paragraph.children.iter().find(|node|namespace(&node.namespace)==MAIN_NS&&node.name=="r").cloned().unwrap_or_else(||Element::prefixed(MAIN_NS,"a","r"));
        let mut text=run.children.iter().find(|node|namespace(&node.namespace)==MAIN_NS&&node.name=="t").cloned().unwrap_or_else(||Element::prefixed(MAIN_NS,"a","t"));text.set_text(content);
        run.replace_children(|node|namespace(&node.namespace)==MAIN_NS&&node.name=="t",vec![text]);
        paragraph.replace_children(|node|namespace(&node.namespace)==MAIN_NS&&matches!(node.name.as_str(),"r"|"br"|"fld"),vec![run]);
        rebase_namespace(&mut paragraph,target);next.push(paragraph);
    }
    if !next.is_empty(){target.replace_children(|node|namespace(&node.namespace)==MAIN_NS&&node.name=="p",next);}
}
fn converted_plot(original:&Element,baseline:&Element,current:&Element,depth:usize)->Result<Element,String>{let mut next=current.clone();let native_series=original.children.iter().filter(|node|plot(node)).flat_map(|node|node.children.iter().filter(|node|chart(node,"ser"))).collect::<Vec<_>>();let before_series=baseline.children.iter().filter(|node|plot(node)).flat_map(|node|node.children.iter().filter(|node|chart(node,"ser"))).collect::<Vec<_>>();for series in next.children.iter_mut().filter(|node|chart(node,"ser")){let id=cchild(series,"idx").and_then(|node|node.attribute_ns("","val"));if let(Some(native),Some(before))=(native_series.iter().find(|node|cchild(node,"idx").and_then(|node|node.attribute_ns("","val"))==id),before_series.iter().find(|node|cchild(node,"idx").and_then(|node|node.attribute_ns("","val"))==id)){let mut updated=(**native).clone();patch(&mut updated,before,series,depth+1)?;*series=updated;}}Ok(next)}
fn patch_choices(original:&mut Element,baseline:&Element,current:&Element){let fills=["noFill","solidFill","gradFill","blipFill","pattFill","grpFill"];let fill=|node:&Element|namespace(&node.namespace)==MAIN_NS&&fills.contains(&node.name.as_str());let old=baseline.children.iter().find(|node|fill(node));let new=current.children.iter().find(|node|fill(node));if old.map(Element::fingerprint)!=new.map(Element::fingerprint){let replacement=new.map(|node|{let mut node=node.clone();rebase_namespace(&mut node,original);node}).into_iter().collect();original.replace_children(fill,replacement);}
    if chart(original,"tx"){let choices=["rich","strRef","v"];let select=|node:&Element|namespace(&node.namespace)==CHART_NS&&choices.contains(&node.name.as_str());let old=baseline.children.iter().find(|node|select(node));let new=current.children.iter().find(|node|select(node));if old.map(Element::fingerprint)!=new.map(Element::fingerprint)&&original.children.iter().find(|node|select(node)).map(|node|node.name.as_str())!=new.map(|node|node.name.as_str()){original.replace_children(select,new.cloned().into_iter().collect());}}
}
fn patch(original:&mut Element,baseline:&Element,current:&Element,depth:usize)->Result<(),String>{
    if depth>128{return Err(invalid("chart patch exceeds XML depth budget"));}if equal(baseline,current){return Ok(());}
    if chart(original,"title"){update_title_text(original,baseline,current);}
    patch_choices(original,baseline,current);
    let old_attrs=attributes(baseline);let new_attrs=attributes(current);let actual_attrs=attributes(original);let keys=old_attrs.keys().chain(new_attrs.keys()).cloned().collect::<BTreeSet<_>>();
    for key in keys{if old_attrs.get(&key).map(|(_,value)|value)==new_attrs.get(&key).map(|(_,value)|value){continue;}if let Some((actual,_))=actual_attrs.get(&key){original.remove_attr(actual);}if let Some((name,value))=new_attrs.get(&key){if key.0.is_empty(){original.set_attr(name,value);}else{original.set_attr_ns(current.attribute_namespaces.get(name).map(String::as_str).unwrap_or(&key.0),name,value);}}}
    if baseline.text!=current.text{original.text=current.text.clone();original.content.retain(|item|!matches!(item,xml::Content::Text(_)));if !current.text.is_empty(){original.content.insert(0,xml::Content::Text(current.text.clone()));}}
    let previous=children(baseline).into_iter().collect::<BTreeMap<_,_>>();let after=children(current);let after_map=after.iter().map(|(key,node)|(key.clone(),node)).collect::<BTreeMap<_,_>>();let actual=children(original);let mut next=Vec::new();let mut present=BTreeSet::new();
    for(key,mut node)in actual{if let Some(old)=previous.get(&key){if let Some(new)=after_map.get(&key){patch(&mut node,old,new,depth+1)?;present.insert(key);next.push(node);}else{/* Only the explicitly removed authored node is retired. */}}else{present.insert(key);next.push(node);}}
    for(position,(key,node))in after.iter().enumerate(){if present.contains(key)||previous.contains_key(key){continue;}let mut node=if chart(original,"plotArea")&&plot(node){converted_plot(original,baseline,node,depth+1)?}else{node.clone()};rebase_namespace(&mut node,original);let following=after.iter().skip(position+1).find_map(|(key,_)|children_from(&next).iter().position(|present|present==key));if let Some(index)=following{next.insert(index,node);}else{next.push(node);}present.insert(key.clone());}
    // If the native source omitted a generated baseline container (e.g. theme
    // inherited spPr), add only the current delta rather than every default.
    for(key,new)in &after{if present.contains(key){continue;}if let Some(old)=previous.get(key){if !equal(old,new){let mut node=old.clone();patch(&mut node,old,new,depth+1)?;rebase_namespace(&mut node,original);next.push(node);}}}
    original.replace_children(|_|true,next);Ok(())
}
fn children_from(nodes:&[Element])->Vec<String>{let mut root=Element::new("","root");for node in nodes{root.push(node.clone());}children(&root).into_iter().map(|(key,_)|key).collect()}
fn plot_area(root:&Element)->Option<&Element>{cchild(cchild(root,"chart")?,"plotArea")}
fn align_generated(original:&Element,generated:&mut Element){
    let Some(native)=plot_area(original)else{return;};let native_series=native.children.iter().filter(|node|plot(node)).flat_map(|plot|plot.children.iter().filter(|node|chart(node,"ser"))).collect::<Vec<_>>();let axes=native.children.iter().filter(|node|axis(node)).collect::<Vec<_>>();let mut used=BTreeSet::new();let mut mapping=BTreeMap::new();
    if let Some(area)=generated.children.iter_mut().find(|node|chart(node,"chart")).and_then(|node|node.children.iter_mut().find(|node|chart(node,"plotArea"))){
        let mut index=0usize;let mut series_used=BTreeSet::new();
        for group in area.children.iter_mut().filter(|node|plot(node)){
            for series in group.children.iter_mut().filter(|node|chart(node,"ser")){
                fn binding(series:&Element)->Option<String>{["val","yVal","bubbleSize"].iter().find_map(|name|cchild(series,name).and_then(|node|node.descendants("f").into_iter().find(|node|chart(node,"f"))).map(|node|node.text.replace(['$','\''],"").to_ascii_lowercase()))}
                let key=binding(series);let selected=key.as_ref().and_then(|key|native_series.iter().enumerate().find(|(index,series)|!series_used.contains(index)&&binding(series).as_ref()==Some(key)).map(|(index,_)|index)).or_else(||(!series_used.contains(&index)&&index<native_series.len()).then_some(index));
                if let Some(selected)=selected{series_used.insert(selected);let native=native_series[selected];
                    for name in ["idx","order"]{
                        if let Some(value)=cchild(native,name).and_then(|node|node.attribute_ns("","val")){
                            if let Some(node)=series.children.iter_mut().find(|node|chart(node,name)){node.set_attr("val",value);}
                        }
                    }
                }
                index+=1;
            }
        }
        for generated in area.children.iter().filter(|node|axis(node)){let position=cchild(generated,"axPos").and_then(|node|node.attribute_ns("","val"));let selected=axes.iter().enumerate().find(|(index,node)|!used.contains(index)&&namespace(&node.namespace)==namespace(&generated.namespace)&&node.name==generated.name&&cchild(node,"axPos").and_then(|node|node.attribute_ns("","val"))==position).or_else(||axes.iter().enumerate().find(|(index,node)|!used.contains(index)&&node.name==generated.name));if let Some((index,actual))=selected{used.insert(index);if let(Some(old),Some(new))=(cchild(generated,"axId").and_then(|node|node.attribute_ns("","val")),cchild(actual,"axId").and_then(|node|node.attribute_ns("","val"))){mapping.insert(old.to_owned(),new.to_owned());}}}
    }
    fn ids(node:&mut Element,mapping:&BTreeMap<String,String>){if chart(node,"axId")||chart(node,"crossAx"){if let Some(value)=node.attribute_ns("","val").and_then(|value|mapping.get(value)).cloned(){node.set_attr("val",value);}}for child in &mut node.children{ids(child,mapping);}}ids(generated,&mapping);
}
fn refresh_reference(original:&mut Element,current:&Element)->Result<(),String>{
    // Preserve native formatCode, extensions and run/shape properties while
    // replacing only real formulas, literal/cached values and point counts.
    let names=["f","pt","ptCount","lvl","v"];
    if namespace(&original.namespace)==CHART_NS&&matches!(original.name.as_str(),"f"|"v"){original.set_text(&current.text);return Ok(());}
    if chart(original,"ptCount"){if let Some(value)=current.attribute_ns("","val"){original.set_attr("val",value);}return Ok(());}
    let same=current.children.iter().filter(|node|!names.contains(&node.name.as_str())).map(|node|((namespace(&node.namespace).to_owned(),node.name.clone()),node)).collect::<BTreeMap<_,_>>();
    let mut next=Vec::new();let mut replaced=BTreeSet::new();for node in &original.children{if namespace(&node.namespace)==CHART_NS&&names.contains(&node.name.as_str()){if replaced.insert(node.name.clone()){for(position,candidate)in current.children.iter().filter(|candidate|candidate.name==node.name&&namespace(&candidate.namespace)==CHART_NS).enumerate(){let retained=if chart(candidate,"pt"){original.children.iter().find(|old|chart(old,"pt")&&old.attribute_ns("","idx")==candidate.attribute_ns("","idx"))}else{original.children.iter().filter(|old|old.name==candidate.name&&namespace(&old.namespace)==CHART_NS).nth(position)};let mut updated=retained.cloned().unwrap_or_else(||candidate.clone());if retained.is_some(){refresh_reference(&mut updated,candidate)?;}next.push(updated);}}}else if let Some(current)=same.get(&(namespace(&node.namespace).to_owned(),node.name.clone())){let mut node=node.clone();refresh_reference(&mut node,current)?;replaced.insert(node.name.clone());next.push(node);}else{next.push(node.clone());}}
    for node in &current.children{if replaced.contains(&node.name){continue;}if names.contains(&node.name.as_str())||!original.children.iter().any(|old|old.name==node.name&&namespace(&old.namespace)==namespace(&node.namespace)){next.push(node.clone());}}
    // strRef/numRef or literal source kind changes are an actual data edit.
    let source=|node:&Element|namespace(&node.namespace)==CHART_NS&&matches!(node.name.as_str(),"strRef"|"numRef"|"strLit"|"numLit"|"multiLvlStrRef"|"v");if current.children.iter().any(source){next.retain(|node|!source(node)||current.children.iter().any(|current|current.name==node.name));}
    original.replace_children(|_|true,next);Ok(())
}
fn refresh_data(original:&mut Element,current:&Element)->Result<(),String>{let mut current_series=Vec::new();fn series<'a>(root:&'a Element,out:&mut Vec<&'a Element>){if chart(root,"ser"){out.push(root);return;}for node in &root.children{series(node,out);}}series(current,&mut current_series);let by_id=current_series.iter().filter_map(|node|Some((cchild(node,"idx")?.attribute_ns("","val")?.to_owned(),*node))).collect::<BTreeMap<_,_>>();let mut position=0usize;
    fn visit(node:&mut Element,current:&[&Element],by_id:&BTreeMap<String,&Element>,position:&mut usize)->Result<(),String>{if chart(node,"ser"){let id=cchild(node,"idx").and_then(|node|node.attribute_ns("","val"));let generated=id.and_then(|id|by_id.get(id).copied()).or_else(||current.get(*position).copied());*position+=1;if let Some(generated)=generated{for tag in ["tx","cat","val","xVal","yVal","bubbleSize"]{if let Some(value)=cchild(generated,tag){if let Some(target)=node.children.iter_mut().find(|node|chart(node,tag)){refresh_reference(target,value)?;}else{node.push(value.clone());}}else{node.replace_children(|node|chart(node,tag),Vec::new());}}for error in node.children.iter_mut().filter(|node|chart(node,"errBars")){let direction=cchild(error,"errDir").and_then(|node|node.attribute_ns("","val"));if let Some(current)=generated.children.iter().filter(|node|chart(node,"errBars")).find(|node|cchild(node,"errDir").and_then(|node|node.attribute_ns("","val"))==direction){for name in ["plus","minus"]{if let(Some(value),Some(target))=(cchild(current,name),error.children.iter_mut().find(|node|chart(node,name))){refresh_reference(target,value)?;}}}}}return Ok(());}for child in &mut node.children{visit(child,current,by_id,position)?;}Ok(())}visit(original,&current_series,&by_id,&mut position)
}
pub fn data_equivalent(original:&str,generated:&str)->Result<bool,String>{fn values(node:&Element,out:&mut Vec<Value>,numeric:bool){let numeric=if namespace(&node.namespace)==CHART_NS&&matches!(node.name.as_str(),"numRef"|"numCache"|"numLit"){true}else if namespace(&node.namespace)==CHART_NS&&matches!(node.name.as_str(),"strRef"|"strCache"|"strLit"|"multiLvlStrRef"){false}else{numeric};if namespace(&node.namespace)==CHART_NS&&matches!(node.name.as_str(),"f"|"v"){let number=(numeric&&node.name=="v").then(||node.text.parse::<f64>().ok().filter(|value|value.is_finite())).flatten();let value=number.map(Value::from).unwrap_or_else(||Value::String(node.text.clone()));out.push(Value::Array(vec![Value::String(node.name.clone()),value]));}if namespace(&node.namespace)==CHART_NS&&matches!(node.name.as_str(),"pt"|"ptCount"){out.push(Value::Array(vec![Value::String(node.name.clone()),Value::String(node.attribute_ns("",if node.name=="pt"{"idx"}else{"val"}).unwrap_or("").into())]));}for child in &node.children{values(child,out,numeric);}}fn series(node:&Element,out:&mut Vec<Value>){if chart(node,"ser"){let mut data=Vec::new();for child in &node.children{if namespace(&child.namespace)==CHART_NS&&matches!(child.name.as_str(),"tx"|"cat"|"val"|"xVal"|"yVal"|"bubbleSize"){data.push(Value::String(child.name.clone()));values(child,&mut data,false);}}out.push(Value::Array(data));return;}for child in &node.children{series(child,out);}}let original=xml::parse(original)?;let generated=xml::parse(generated)?;let mut left=Vec::new();let mut right=Vec::new();series(&original,&mut left);series(&generated,&mut right);Ok(same_value(&Value::Array(left),&Value::Array(right)))}
fn manifest(root:&mut Element,current:&Element)->Result<(),String>{let extension=current.children.iter().find(|node|chart(node,"extLst")).and_then(|list|list.children.iter().find(|node|chart(node,"ext")&&node.attribute_ns("","uri")==Some(chart_options::SOURCE_EXTENSION_URI))).cloned();let Some(mut extension)=extension else{return Ok(());};rebase_namespace(&mut extension,root);let signature=chart_xml::signature(&chart_xml::parse(&root.render())?);if let Some(source)=extension.children.iter_mut().find(|node|node.namespace==chart_options::SOURCE_EXTENSION_NS&&node.name=="source"){let mut author:Value=serde_json::from_str(&source.text).map_err(|error|invalid(&error.to_string()))?;author["nativeSignature"]=Value::String(signature);source.set_text(serde_json::to_string(&author).map_err(|error|invalid(&error.to_string()))?);}if let Some(list)=root.children.iter_mut().find(|node|chart(node,"extLst")){list.replace_children(|node|chart(node,"ext")&&node.attribute_ns("","uri")==Some(chart_options::SOURCE_EXTENSION_URI),vec![extension]);}else{let mut list=Element::prefixed(CHART_NS,"c","extLst");rebase_namespace(&mut list,root);list.push(extension);root.push(list);}Ok(())}
pub fn refresh_manifest(source:&str,generated:&str)->Result<String,String>{let mut root=xml::parse(source)?;manifest(&mut root,&xml::parse(generated)?)?;root.validate_fragment()?;Ok(root.render())}
pub fn merge(original:&str,baseline_generated:&str,current_generated:&str,options:MergeOptions)->Result<MergeResult,String>{
    let mut original_root=xml::parse(original)?;let mut before=xml::parse(baseline_generated)?;let mut after=xml::parse(current_generated)?;for root in [&original_root,&before,&after]{if !chart(root,"chartSpace"){return Err(invalid("native chart root must be chartSpace"));}}
    align_generated(&original_root,&mut before);align_generated(&original_root,&mut after);
    rebase_namespace(&mut before,&original_root);rebase_namespace(&mut after,&original_root);
    fn remove_author(root:&mut Element){if let Some(list)=root.children.iter_mut().find(|node|chart(node,"extLst")){list.replace_children(|node|node.attribute_ns("","uri")==Some(chart_options::SOURCE_EXTENSION_URI),Vec::new());if list.children.is_empty(){root.replace_children(|node|chart(node,"extLst"),Vec::new());}}}remove_author(&mut before);remove_author(&mut after);
    if equal(&before,&after)&&!options.refresh_data&&!options.replace_external_data{return Ok(MergeResult{xml:original.into(),changed:false});}
    // externalData and its relationships belong to the host resource planner.
    if !options.replace_external_data{before.replace_children(|node|chart(node,"externalData"),Vec::new());after.replace_children(|node|chart(node,"externalData"),Vec::new());}
    patch(&mut original_root,&before,&after,0)?;if options.refresh_data{refresh_data(&mut original_root,&after)?;}manifest(&mut original_root,&xml::parse(current_generated)?)?;original_root.validate_fragment()?;Ok(MergeResult{xml:original_root.render(),changed:true})
}

#[cfg(test)]
#[path = "chart_native_merge_tests.rs"]
mod tests;

