//! Namespace-aware shape/text paint shared by native Docs and Sheets adapters.
//! Callers resolve their own media and theme. Unmapped effects remain native
//! owners instead of becoming an inaccurate editable paint record.
use crate::{chart_xml::Node, drawingml_color, conditional_format_xml::Element};
use serde_json::{Value, json};
use std::collections::BTreeMap;
#[path = "sheet_shape_paint_validation.rs"]
mod validation;
#[path = "drawingml_effect_graph.rs"]
mod effect_graph;

pub fn validate(value: &Value, allow_source: bool) -> Result<(), String> { validation::validate(value, allow_source) }
pub fn validate_text_warp(value: &Value) -> Result<(), String> { validation::text_warp(value) }
pub fn validate_effect_graph(value: &Value) -> Result<(), String> { effect_graph::validate_graph(value) }
pub fn validate_bitmap_effects(value: &Value) -> Result<(), String> { effect_graph::validate_bitmap(value) }
pub fn read_bitmap_effects(node: &Node, palette: &BTreeMap<String,String>, media: &mut impl FnMut(&str)->Result<Value,String>) -> Result<Option<Value>,String> { effect_graph::read_bitmap(node,palette,media) }
pub fn write_effect_graph(value: &Value, resources: &mut Vec<crate::sheet_shape::Resource>) -> Result<String,String> { effect_graph::write_graph(value,resources) }
pub fn write_bitmap_effects(value: &Value, resources: &mut Vec<crate::sheet_shape::Resource>) -> Result<String,String> { effect_graph::write_bitmap(value,resources) }
pub fn write_effect(value: &Value, resources: &mut Vec<crate::sheet_shape::Resource>) -> Result<String,String> { effect_graph::write_effect(value,resources) }

fn fail(detail:&str)->String { format!("DRAWINGML_SHAPE_PAINT_INVALID: {detail}") }
pub fn is(node:&Node,name:&str)->bool { drawingml_color::is_paint(node,name) }
fn child<'a>(node:&'a Node,name:&str)->Option<&'a Node> { node.children.iter().find(|node|is(node,name)) }
fn attr<'a>(node:&'a Node,name:&str)->Result<Option<&'a str>,String> {
    let plain=node.attribute_ns("",name); let word=node.attribute_ns(drawingml_color::WORD14_NS,name);
    match (plain,word) { (Some(a),Some(b)) if a!=b=>Err(fail("ambiguous attribute")),(Some(value),_)|(_,Some(value))=>Ok(Some(value)),_=>Ok(None) }
}
fn number(node:&Node,name:&str,default:f64)->Result<f64,String> {
    attr(node,name)?.map(|value|value.parse::<f64>().ok().filter(|value|value.is_finite() && value.abs()<=1e12).ok_or_else(||fail("invalid number")))
        .transpose().map(|value|value.unwrap_or(default))
}
fn percent(node:&Node,name:&str,default:f64)->Result<f64,String> {
    let Some(value)=attr(node,name)? else { return Ok(default); };
    let (value,factor)=value.strip_suffix('%').map_or((value,0.00001),|value|(value,0.01));
    value.parse::<f64>().ok().map(|value|value*factor).filter(|value|value.is_finite() && value.abs()<=100_000.0).ok_or_else(||fail("invalid percentage"))
}
fn flag(node:&Node,name:&str,default:bool)->Result<bool,String> {
    match attr(node,name)? { None=>Ok(default),Some("1"|"true"|"on")=>Ok(true),Some("0"|"false"|"off")=>Ok(false),_=>Err(fail("invalid boolean")) }
}
pub fn color(node:&Node,palette:&BTreeMap<String,String>)->Result<(String,f64),String> {
    let colors=node.children.iter().filter(|node|matches!(node.name.as_str(),"srgbClr"|"scrgbClr"|"sysClr"|"schemeClr"|"prstClr"|"hslClr") && is(node,&node.name)).collect::<Vec<_>>();
    let [color]=colors.as_slice() else {return Err(fail("missing or ambiguous color"));};
    drawingml_color::resolve_color(color,|key|palette.get(key).map(String::as_str))
}
fn rect(node:&Node)->Result<Value,String> { let mut value=json!({});for key in ["l","t","r","b"] {value[match key{"l"=>"left","t"=>"top","r"=>"right",_=>"bottom"}]=json!(percent(node,key,0.0)?);}Ok(value) }

pub fn fill(node:&Node,palette:&BTreeMap<String,String>,media:&mut impl FnMut(&str)->Result<Value,String>)->Result<Option<Value>,String> {
    let fills=node.children.iter().filter(|node|["noFill","solidFill","gradFill","pattFill","blipFill","grpFill"].iter().any(|name|is(node,name))).collect::<Vec<_>>();
    let fill=match fills.as_slice() {[]=>return Ok(None),[fill]=>*fill,_=>return Err(fail("ambiguous fill"))};
    if is(fill,"noFill") {return Ok(Some(json!({"kind":"none"})));}
    if is(fill,"solidFill") {let(color,opacity)=color(fill,palette)?;return Ok(Some(json!({"kind":"solid","color":color,"opacity":opacity})));}
    if is(fill,"gradFill") {
        let stops=child(fill,"gsLst").ok_or_else(||fail("gradient stops missing"))?;
        if !(2..=256).contains(&stops.children.len()) {return Err(fail("gradient stop budget"));}
        let mut result=Vec::new();for stop in &stops.children {if !is(stop,"gs") {return Err(fail("gradient stop structure"));}let(color,opacity)=color(stop,palette)?;let position=percent(stop,"pos",0.0)?;if !(0.0..=1.0).contains(&position){return Err(fail("gradient position"));}result.push(json!({"position":position,"color":color,"opacity":opacity}));}
        let linear=child(fill,"lin");let path=child(fill,"path");if linear.is_some() && path.is_some(){return Err(fail("ambiguous gradient geometry"));}
        let mut gradient=json!({"kind":if linear.is_some(){"linear"}else{"radial"},"angle":linear.map(|node|number(node,"ang",0.0)).transpose()?.unwrap_or(0.0)/60000.0,"stops":result});
        if let Some(path)=path {let kind=attr(path,"path")?.unwrap_or("shape");if !["circle","rect","shape"].contains(&kind){return Err(fail("gradient path"));}gradient["path"]=json!(kind);if let Some(focus)=child(path,"fillToRect"){gradient["focus"]=rect(focus)?;}}
        if let Some(linear)=linear { gradient["scaled"]=json!(flag(linear,"scaled",false)?); }
        gradient["rotateWithShape"]=json!(flag(fill,"rotWithShape",true)?);
        if let Some(flip)=attr(fill,"flip")? {if !["none","x","y","xy"].contains(&flip){return Err(fail("gradient tile flip"));}gradient["flip"]=json!(flip);}
        if let Some(tile)=child(fill,"tileRect"){gradient["tileRect"]=rect(tile)?;}
        return Ok(Some(json!({"kind":"gradient","gradient":gradient})));
    }
    if is(fill,"pattFill") {
        let(foreground,fa)=color(child(fill,"fgClr").ok_or_else(||fail("pattern foreground"))?,palette)?;
        let(background,ba)=color(child(fill,"bgClr").ok_or_else(||fail("pattern background"))?,palette)?;
        let css=|color:&str,alpha:f64|crate::chart_color::rgba(color).map(|(rgb,_)|crate::chart_color::css_rgba(rgb,alpha));
        return Ok(Some(json!({"kind":"pattern","pattern":{"preset":attr(fill,"prst")?.ok_or_else(||fail("pattern preset"))?,"foreground":css(&foreground,fa)?,"background":css(&background,ba)?}})));
    }
    if is(fill,"blipFill") {
        let blip=child(fill,"blip").ok_or_else(||fail("picture fill blip"))?;
        let id=blip.attribute_ns(crate::sheet_shape::REL_NS,"embed").or_else(||blip.attribute_ns("http://purl.oclc.org/ooxml/officeDocument/relationships","embed")).ok_or_else(||fail("embedded picture fill relationship"))?;
        let mut picture=json!({"resource":media(id)?,"mode":"stretch"});
        if let Some(effects)=read_bitmap_effects(blip,palette,media)? {picture["effects"]=effects;}
        if let Some(crop)=child(fill,"srcRect"){picture["crop"]=rect(crop)?;}
        if let Some(stretch)=child(fill,"stretch").and_then(|node|child(node,"fillRect")){picture["stretch"]=rect(stretch)?;}
        if let Some(tile)=child(fill,"tile"){
            let alignment=attr(tile,"algn")?.unwrap_or("tl");if !["tl","t","tr","l","ctr","r","bl","b","br"].contains(&alignment){return Err(fail("picture tile alignment"));}
            picture["mode"]=json!("tile");picture["tile"]=json!({"scaleX":percent(tile,"sx",1.0)?,"scaleY":percent(tile,"sy",1.0)?,"offsetX":number(tile,"tx",0.0)?/9525.0,"offsetY":number(tile,"ty",0.0)?/9525.0,"alignment":alignment});
            let flip=attr(tile,"flip")?.unwrap_or("none");if !["none","x","y","xy"].contains(&flip){return Err(fail("picture fill tile flip"));}picture["tile"]["flip"]=json!(flip);
            let dpi=number(fill,"dpi",0.0)?;if dpi<0.0||dpi>100000.0{return Err(fail("picture fill DPI"));}if dpi>0.0{picture["tile"]["dpi"]=json!(dpi);}
        }
        picture["rotateWithShape"]=json!(flag(fill,"rotWithShape",true)?);
        return Ok(Some(json!({"kind":"picture","picture":picture})));
    }
    Err(fail("group fill requires its parent paint owner"))
}
pub fn stroke(node:&Node,palette:&BTreeMap<String,String>,media:&mut impl FnMut(&str)->Result<Value,String>)->Result<Option<Value>,String> {
    let line=node.children.iter().find(|node|is(node,"ln") || node.namespace.as_deref()==Some(drawingml_color::WORD14_NS) && node.name=="textOutline");
    let Some(line)=line else {return Ok(None);};
    let mut result=json!({"fill":fill(line,palette,media)?.unwrap_or_else(||json!({"kind":"solid","color":"#000000"})),"width":number(line,"w",9525.0)?/9525.0});
    if let Some(cap)=attr(line,"cap")? {result["cap"]=json!(match cap{"flat"=>"flat","rnd"=>"round","sq"=>"square",_=>return Err(fail("line cap"))});}
    if let Some(dash)=child(line,"prstDash") {result["dash"]=json!(match attr(dash,"val")?.unwrap_or("solid"){"solid"=>"solid","dot"=>"roundDot","dash"=>"dash","dashDot"=>"dashDot","lgDash"=>"longDash","lgDashDot"=>"longDashDot","lgDashDotDot"=>"longDashDotDot","sysDash"=>"systemDash","sysDashDot"=>"systemDashDot","sysDashDotDot"=>"systemDashDotDot",_=>return Err(fail("line dash"))});}
    if child(line,"custDash").is_some() {return Err(fail("custom dash has independent dash lengths"));}
    for (name,join) in [("round","round"),("bevel","bevel"),("miter","miter")] {if child(line,name).is_some(){result["join"]=json!(join);}}
    for (name,key) in [("headEnd","startArrow"),("tailEnd","endArrow")] {if let Some(arrow)=child(line,name){let size=|key|match attr(arrow,key)?.unwrap_or("med"){"sm"=>Ok("small"),"med"=>Ok("medium"),"lg"=>Ok("large"),_=>Err(fail("line arrow size"))};result[key]=json!({"kind":attr(arrow,"type")?.unwrap_or("none"),"width":size("w")?,"length":size("len")?});}}
    Ok(Some(result))
}
fn rotation(node:&Node)->Result<Option<Value>,String> {child(node,"rot").map(|node|Ok(json!({"latitude":number(node,"lat",0.0)?/60000.0,"longitude":number(node,"lon",0.0)?/60000.0,"revolution":number(node,"rev",0.0)?/60000.0}))).transpose()}
pub fn effects(node:&Node,palette:&BTreeMap<String,String>)->Result<Option<Value>,String> {
    effects_with_media(node,palette,&mut |_|Err(fail("effect media resolver missing")))
}
pub fn effects_with_media(node:&Node,palette:&BTreeMap<String,String>,media:&mut impl FnMut(&str)->Result<Value,String>)->Result<Option<Value>,String> {
    let mut result=json!({});let mut nodes=Vec::new();
    let carriers=node.children.iter().filter(|effect|is(effect,"effectLst")||is(effect,"effectDag")).count();if carriers>1{return Err(fail("ambiguous effect container"));}
    for effect in &node.children {if is(effect,"effectLst"){nodes.extend(effect.children.iter());}else if is(effect,"effectDag"){result["graph"]=effect_graph::read_graph(effect,palette,media)?;}else if effect.namespace.as_deref()==Some(drawingml_color::WORD14_NS) && ["shadow","glow","reflection","props3d"].contains(&effect.name.as_str()){nodes.push(effect);}}
    if nodes.len()>64 {return Err(fail("effect count"));}
    for effect in nodes {
        if is(effect,"blur")||is(effect,"fillOverlay") {let value=effect_graph::read_effect(effect,palette,media)?;if result.get("list").is_none(){result["list"]=json!([]);}let values=result["list"].as_array_mut().unwrap();if values.iter().any(|value|value["kind"]==effect.name){return Err(fail("duplicate effect list operation"));}values.push(value);continue;}
        let key=match effect.name.as_str(){"outerShdw"|"innerShdw"|"prstShdw"|"shadow"=>"shadow","glow"=>"glow","softEdge"=>"softEdge","reflection"=>"reflection","props3d"=>"shape3d",_=>return Err(fail("effect has independent composition semantics"))};
        if result.get(key).is_some(){return Err(fail("duplicate effect owner"));}
        if key=="shape3d" {continue;}
        if key=="shadow" {
            let(color,opacity)=color(effect,palette)?;let kind=if effect.name=="innerShdw"{"inner"}else if effect.name=="prstShdw"{"preset"}else{"outer"};
            result[key]=json!({"kind":kind,"color":color,"opacity":opacity,"blur":number(effect,"blurRad",0.0)?/9525.0,"distance":number(effect,"dist",0.0)?/9525.0,"angle":number(effect,"dir",0.0)?/60000.0,
                "scaleX":percent(effect,"sx",1.0)?,"scaleY":percent(effect,"sy",1.0)?,"skewX":number(effect,"kx",0.0)?/60000.0,"skewY":number(effect,"ky",0.0)?/60000.0,"rotateWithShape":flag(effect,"rotWithShape",true)?,"alignment":attr(effect,"algn")?.unwrap_or("b")});
            if kind=="preset"{result[key]["preset"]=json!(attr(effect,"prst")?.ok_or_else(||fail("shadow preset"))?);}
        } else if key=="glow" {let(color,opacity)=color(effect,palette)?;result[key]=json!({"color":color,"opacity":opacity,"radius":number(effect,"rad",0.0)?/9525.0});}
        else if key=="softEdge" {result[key]=json!(number(effect,"rad",0.0)?/9525.0);}
        else {result[key]=json!({"blur":number(effect,"blurRad",0.0)?/9525.0,"startAlpha":percent(effect,"stA",1.0)?,"endAlpha":percent(effect,"endA",0.0)?,"startPosition":percent(effect,"stPos",0.0)?,"endPosition":percent(effect,"endPos",1.0)?,
            "distance":number(effect,"dist",0.0)?/9525.0,"direction":number(effect,"dir",0.0)?/60000.0,"fadeDirection":number(effect,"fadeDir",5400000.0)?/60000.0,"scaleX":percent(effect,"sx",1.0)?,"scaleY":percent(effect,"sy",-1.0)?,
            "skewX":number(effect,"kx",0.0)?/60000.0,"skewY":number(effect,"ky",0.0)?/60000.0,"alignment":attr(effect,"algn")?.unwrap_or("b"),"rotateWithShape":flag(effect,"rotWithShape",true)?});}
    }
    if let Some(scene)=child(node,"scene3d") {
        let camera=child(scene,"camera").ok_or_else(||fail("3D camera missing"))?;let light=child(scene,"lightRig").ok_or_else(||fail("3D light missing"))?;
        let mut camera_value=json!({"preset":attr(camera,"prst")?.ok_or_else(||fail("3D camera preset"))?});
        if attr(camera,"fov")?.is_some(){camera_value["fieldOfView"]=json!(number(camera,"fov",0.0)?/60000.0);}if attr(camera,"zoom")?.is_some(){camera_value["zoom"]=json!(percent(camera,"zoom",1.0)?);}if let Some(rotation)=rotation(camera)?{camera_value["rotation"]=rotation;}
        let mut light_value=json!({"preset":attr(light,"rig")?.or(attr(light,"prst")?).ok_or_else(||fail("3D light preset"))?,"direction":attr(light,"dir")?.unwrap_or("t")});if let Some(rotation)=rotation(light)?{light_value["rotation"]=rotation;}
        result["scene3d"]=json!({"camera":camera_value,"light":light_value});
        if let Some(backdrop)=child(scene,"backdrop") {let mut record=json!({});for(name,key,axes)in[("anchor","anchor",["x","y","z"]),("norm","normal",["dx","dy","dz"]),("up","up",["dx","dy","dz"])]{let point=child(backdrop,name).ok_or_else(||fail("3D backdrop vector"))?;record[key]=json!({"x":number(point,axes[0],0.0)?/if name=="anchor"{9525.0}else{1.0},"y":number(point,axes[1],0.0)?/if name=="anchor"{9525.0}else{1.0},"z":number(point,axes[2],0.0)?/if name=="anchor"{9525.0}else{1.0}});}result["scene3d"]["backdrop"]=record;}
    }
    if let Some(shape)=child(node,"sp3d").or_else(||child(node,"props3d")) {
        let mut record=json!({"z":number(shape,"z",0.0)?/9525.0,"depth":number(shape,"extrusionH",0.0)?/9525.0,"contourWidth":number(shape,"contourW",0.0)?/9525.0});
        if let Some(material)=attr(shape,"prstMaterial")?{record["material"]=json!(material);}
        for(name,key)in[("bevelT","topBevel"),("bevelB","bottomBevel")]{if let Some(bevel)=child(shape,name){record[key]=json!({"preset":attr(bevel,"prst")?.unwrap_or("circle"),"width":number(bevel,"w",76200.0)?/9525.0,"height":number(bevel,"h",76200.0)?/9525.0});}}
        for(name,key)in[("extrusionClr","extrusionColor"),("contourClr","contourColor")]{if let Some(paint)=child(shape,name){let(color,alpha)=color(paint,palette)?;let(rgb,_)=crate::chart_color::rgba(&color)?;record[key]=json!(crate::chart_color::css_rgba(rgb,alpha));}}
        result["shape3d"]=record;
    }
    Ok((result.as_object().is_some_and(|value|!value.is_empty())).then_some(result))
}
/// Adapt the XML carrier only. Guide/path parsing is the existing shared
/// geometry parser, so watermarks never introduce another geometry engine.
pub fn geometry(node:&Node)->Result<Option<Value>,String> {
    fn convert(node:&Node)->Element {let mut value=Element::new(node.namespace.as_deref().unwrap_or(""),&node.name);value.text=node.text.clone();for(namespace,attributes)in &node.expanded_attrs{for(name,text)in attributes{value.set_attr_ns(namespace,name,text);}}value.children=node.children.iter().map(convert).collect();value}
    let nodes=node.children.iter().filter(|node|is(node,"prstGeom") || is(node,"custGeom")).collect::<Vec<_>>();
    match nodes.as_slice(){[]=>Ok(None),[node]=>crate::sheet_shape::native::geometry(&convert(node)).map(Some),_=>Err(fail("ambiguous geometry"))}
}
