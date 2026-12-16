//! Namespace-aware DrawingML shape reader. Uninterpreted native data stays
//! attached to a baseline and can be replayed only while that baseline matches.
use super::*;
#[path="sheet_shape_native_merge.rs"]mod native_merge;
#[path = "sheet_shape_effect_read.rs"]
mod native_effects;
pub fn drawing(node: &Element,name: &str)->bool{node.name==name && matches!(node.namespace.as_str(),DRAWING_NS|"http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing")}
pub fn drawing_identity(node: &Element) -> bool {
    drawing(node, "cNvPr") || main(node, "cNvPr")
        || node.is("http://schemas.microsoft.com/office/word/2010/wordml", "cNvPr")
        || node.is("http://schemas.microsoft.com/office/word/2010/wordprocessingInk", "cNvPr")
        || node.is("http://schemas.microsoft.com/office/excel/2010/spreadsheetDrawing", "cNvPr")
        || node.is("http://schemas.microsoft.com/office/drawing/2010/main", "cNvPr")
}

/// MS-ODRAWXML defines direct ink members for Word and compatibility
/// branches with an ink choice and optional DrawingML fallback for Excel.
pub fn ink_content_part(node: &Element) -> bool {
    node.name == "contentPart"
        && (drawing(node, "contentPart") || matches!(node.namespace.as_str(),
            "http://schemas.microsoft.com/office/word/2010/wordml"
            | "http://schemas.microsoft.com/office/word/2010/wordprocessingInk"
            | "http://schemas.microsoft.com/office/drawing/2010/main"
            | "http://schemas.microsoft.com/office/excel/2010/spreadsheetDrawing"))
}

pub fn grouped_ink_part(node: &Element) -> Option<&Element> {
    const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    if ink_content_part(node) {
        return Some(node);
    }
    if node.is(MC, "AlternateContent") {
        return node.children.iter().filter(|child| child.is(MC, "Choice")).find_map(|choice| {
            let [part] = choice.children.as_slice() else { return None };
            ink_content_part(part).then_some(part)
        });
    }
    None
}

pub fn ink_identity(part: &Element) -> Option<&Element> {
    part.children.iter().filter(|node| node.name == "nvContentPartPr")
        .flat_map(|node| node.children.iter()).find(|node| drawing_identity(node))
}
pub fn main(node: &Element,name: &str)->bool{node.name==name && matches!(node.namespace.as_str(),MAIN_NS|"http://purl.oclc.org/ooxml/drawingml/main")}
pub fn child<'a>(node: &'a Element,name: &str)->Option<&'a Element>{node.children.iter().find(|n|main(n,name)||drawing(n,name))}
fn numeric(node: &Element,key: &str,default: f64)->Result<f64,String>{node.attribute_ns("",key).map(|s|s.parse::<f64>().ok().filter(|v|v.is_finite()&&v.abs()<=1e16).ok_or_else(||invalid("invalid native drawing number"))).transpose().map(|v|v.unwrap_or(default))}
fn boolean(node: &Element,key: &str,default: bool)->bool{node.attribute_ns("",key).map(|v|v=="1"||v=="true").unwrap_or(default)}
fn coord(node: &Element,key: &str)->Value{let text=node.attribute_ns("",key).unwrap_or("0");text.parse::<f64>().ok().filter(|v|v.is_finite()).map_or_else(||json!(text),|v|json!(v))}
pub fn native_id(anchor: &Element)->Result<u32,String>{
    let object=anchor.children.iter().find(|n|drawing(n,"sp")||drawing(n,"cxnSp")||drawing(n,"grpSp")).ok_or_else(||invalid("missing native shape"))?;
    let nv=child(object,if drawing(object,"sp"){"nvSpPr"}else if drawing(object,"grpSp"){"nvGrpSpPr"}else{"nvCxnSpPr"}).ok_or_else(||invalid("missing nonvisual shape properties"))?;
    child(nv,"cNvPr").and_then(|n|n.attribute_ns("","id")).and_then(|s|s.parse::<u32>().ok()).filter(|id|*id>0).ok_or_else(||invalid("missing native shape identity"))
}
fn marker(node: &Element)->Result<Value,String>{
    let get=|name|child(node,name).map(|n|n.text.parse::<f64>().ok().filter(|v|v.is_finite()&&*v>=0.0).ok_or_else(||invalid("invalid cell marker"))).transpose().map(|v|v.unwrap_or(0.0));
    let row=get("row")?;let col=get("col")?;if row>1048575.0||col>16383.0||row.fract()!=0.0||col.fract()!=0.0{return Err(invalid("shape marker exceeds worksheet bounds"));}
    Ok(json!({"row":row as u32,"column":col as u32,"rowOffset":get("rowOff")?/9525.0,"columnOffset":get("colOff")?/9525.0}))
}
pub fn geometry(node: &Element)->Result<Value,String>{
    if main(node,"prstGeom"){
        let mut adjustments=serde_json::Map::new();
        if let Some(values)=child(node,"avLst"){for guide in &values.children{if !main(guide,"gd"){continue;}let formula=guide.attribute_ns("","fmla").unwrap_or("");let value=formula.strip_prefix("val ").and_then(|v|v.parse::<f64>().ok()).filter(|v|v.is_finite()).ok_or_else(||invalid("nonconstant native preset adjustment"))?;adjustments.insert(guide.attribute_ns("","name").unwrap_or("").into(),json!(value));}}
        return Ok(json!({"kind":"preset","preset":node.attribute_ns("","prst").unwrap_or("rect"),"adjustments":adjustments}));
    }
    let list=|name|child(node,name).map(|list|list.children.iter().filter(|n|main(n,"gd")).map(|n|json!({"name":n.attribute_ns("","name").unwrap_or(""),"formula":n.attribute_ns("","fmla").unwrap_or("")})).collect::<Vec<_>>()).unwrap_or_default();
    let mut handles=Vec::new();
    if let Some(list)=child(node,"ahLst"){for handle in &list.children{let polar=main(handle,"ahPolar");if !polar&&!main(handle,"ahXY"){continue;}let position=child(handle,"pos").ok_or_else(||invalid("missing native adjustment position"))?;let mut value=json!({"kind":if polar{"polar"}else{"xy"},"x":coord(position,"x"),"y":coord(position,"y")});for(key,target)in[("gdRefX","xGuide"),("gdRefY","yGuide"),("gdRefR","radiusGuide"),("gdRefAng","angleGuide"),("minX","minX"),("maxX","maxX"),("minY","minY"),("maxY","maxY"),("minR","minRadius"),("maxR","maxRadius"),("minAng","minAngle"),("maxAng","maxAngle")]{if handle.attribute_ns("",key).is_some(){value[target]=if key.starts_with("gdRef"){json!(handle.attribute_ns("",key).unwrap())}else{coord(handle,key)};}}handles.push(value);}}
    let mut connections=Vec::new();if let Some(list)=child(node,"cxnLst"){for site in &list.children{if !main(site,"cxn"){continue;}if let Some(position)=child(site,"pos"){connections.push(json!({"x":coord(position,"x"),"y":coord(position,"y"),"angle":coord(site,"ang")}));}}}
    let rect=child(node,"rect").map(|r|json!({"left":coord(r,"l"),"top":coord(r,"t"),"right":coord(r,"r"),"bottom":coord(r,"b")})).unwrap_or_else(||json!({"left":"l","top":"t","right":"r","bottom":"b"}));
    let mut paths=Vec::new();let mut count=0usize;
    if let Some(list)=child(node,"pathLst"){for path in &list.children{if !main(path,"path"){continue;}let mut commands=Vec::new();for command in &path.children{let kind=match command.name.as_str(){"moveTo"=>"move","lnTo"=>"line","cubicBezTo"=>"cubic","quadBezTo"=>"quadratic","arcTo"=>"arc","close"=>"close",_=>return Err(invalid("unrecognized native path command"))};let mut values=Vec::new();if kind=="arc"{for key in ["wR","hR","stAng","swAng"]{values.push(coord(command,key));}}else{for point in command.children.iter().filter(|n|main(n,"pt")){values.push(coord(point,"x"));values.push(coord(point,"y"));}}commands.push(json!({"kind":kind,"values":values}));}
        count+=commands.len();if count>100000{return Err(limit("too many native path commands"));}let mut value=json!({"commands":commands,"fill":path.attribute_ns("","fill").unwrap_or("norm"),"stroke":boolean(path,"stroke",true),"extrusion":boolean(path,"extrusionOk",true)});for(key,target)in[("w","width"),("h","height")]{if path.attribute_ns("",key).is_some(){value[target]=json!(numeric(path,key,0.0)?);}}paths.push(value);
    }}
    if paths.is_empty(){return Err(invalid("native custom geometry has no paths"));}
    Ok(json!({"kind":"custom","geometry":{"adjustments":list("avLst"),"guides":list("gdLst"),"handles":handles,"connections":connections,"textRect":rect,"paths":paths}}))
}
fn native_color(node: &Element,unresolved: &mut Vec<String>)->Option<(String,f64)>{
    if let Some(rgb)=node.children.iter().find(|n|main(n,"srgbClr")){
        let raw=rgb.attribute_ns("","val")?;if raw.len()!=6||!raw.bytes().all(|b|b.is_ascii_hexdigit()){return None;}
        let mut alpha=1.0;for item in &rgb.children{match item.name.as_str(){"alpha"=>alpha=numeric(item,"val",100000.0).ok()?/100000.0,"alphaMod"=>alpha*=numeric(item,"val",100000.0).ok()?/100000.0,"alphaOff"=>alpha+=numeric(item,"val",0.0).ok()?/100000.0,_=>unresolved.push("SHEET_SHAPE_NATIVE_COLOR_TRANSFORM".into())}}
        Some((format!("#{raw}"),alpha.clamp(0.0,1.0)))
    }else{unresolved.push("SHEET_SHAPE_NATIVE_THEME_COLOR".into());None}
}

fn native_percent(node: &Element, name: &str) -> Option<f64> {
    let raw = node.attribute_ns("", name)?;
    let (raw, scale) = raw.strip_suffix('%').map_or((raw, 1.0), |raw| (raw, 1000.0));
    raw.parse::<f64>().ok().map(|value| value * scale).filter(|value| value.is_finite())
}

fn gradient_rectangle(node: &Element) -> Value {
    let mut rect = json!({});
    for (name, side) in [("l", "left"), ("t", "top"), ("r", "right"), ("b", "bottom")] {
        rect[side] = json!(native_percent(node, name).unwrap_or_default() / 100_000.0);
    }
    rect
}

fn native_gradient(fill: &Element, unresolved: &mut Vec<String>) -> Option<Value> {
    let list = child(fill, "gsLst")?;
    if !(2..=256).contains(&list.children.len()) {
        return None;
    }
    let mut stops = Vec::with_capacity(list.children.len());
    for stop in &list.children {
        let position = native_percent(stop, "pos")? / 100_000.0;
        if !main(stop, "gs") || !(0.0..=1.0).contains(&position) {
            return None;
        }
        let (color, opacity) = native_color(stop, unresolved)?;
        stops.push(json!({"position":position,"color":color,"opacity":opacity}));
    }
    let path = child(fill, "path");
    let mut gradient = json!({
        "kind": if path.is_some() {"radial"} else {"linear"},
        "angle": 0.0,
        "stops": stops,
        "rotateWithShape": boolean(fill, "rotWithShape", true),
    });
    if let Some(linear) = child(fill, "lin") {
        gradient["scaled"] = json!(boolean(linear, "scaled", false));
        gradient["angle"] = json!(numeric(linear, "ang", 0.0).ok()? / 60_000.0);
    }
    if let Some(path) = path {
        let kind = path.attribute_ns("", "path").unwrap_or("shape");
        if !["circle", "rect", "shape"].contains(&kind) {
            return None;
        }
        gradient["path"] = json!(kind);
        if kind == "rect" {
            gradient["kind"] = json!("diamond");
        }
        if let Some(focus) = child(path, "fillToRect") {
            gradient["focus"] = gradient_rectangle(focus);
        }
    }
    if let Some(flip) = fill.attribute_ns("", "flip").filter(|value| ["none", "x", "y", "xy"].contains(value)) {
        gradient["flip"] = json!(flip);
    }
    if let Some(tile) = child(fill, "tileRect") {
        gradient["tileRect"] = gradient_rectangle(tile);
    }
    Some(json!({"kind":"gradient","gradient":gradient}))
}

fn native_fill(node: &Element,resources: &[Resource],unresolved: &mut Vec<String>)->Value{
    if let Some(fill)=child(node,"solidFill"){if let Some((color,opacity))=native_color(fill,unresolved){return json!({"kind":"solid","color":color,"opacity":opacity});}}
    if child(node,"noFill").is_some(){return json!({"kind":"none"});}
    if let Some(fill)=child(node,"gradFill").and_then(|fill| native_gradient(fill, unresolved)) {
        return fill;
    }
    if let Some(fill)=child(node,"pattFill"){let fg=child(fill,"fgClr").and_then(|n|native_color(n,unresolved));let bg=child(fill,"bgClr").and_then(|n|native_color(n,unresolved));if let(Some(fg),Some(bg))=(fg,bg){return json!({"kind":"pattern","pattern":{"preset":fill.attribute_ns("","prst").unwrap_or("pct50"),"foreground":fg.0,"background":bg.0}});}}
    if let Some(fill)=child(node,"blipFill"){
        if let Some(blip)=child(fill,"blip"){
            let id=blip.attribute_ns(REL_NS,"embed").or_else(||blip.attribute_ns(REL_NS,"link"));if let Some(resource)=id.and_then(|id|resources.iter().find(|r|r.id==id)){
                let source=resource.target.clone().or_else(||Some(format!("data:{};base64,{}",resource.mime_type.as_ref()?,resource.data_base64.as_ref()?)));
                let mime=resource.mime_type.as_deref().unwrap_or("image/png");
                if !["image/png","image/jpeg","image/gif","image/bmp","image/webp","image/svg+xml"].contains(&mime){unresolved.push("SHEET_SHAPE_NATIVE_VECTOR_IMAGE_SOURCE".into());return json!({"kind":"none"});}
                if let Some(source)=source{let length=resource.data_base64.as_ref().and_then(|s|crate::document_custom_xml::resource_byte_length(s).ok()).unwrap_or(0);unresolved.push("SHEET_SHAPE_NATIVE_IMAGE_DIMENSIONS".into());return json!({"kind":"picture","picture":{"resource":{"id":format!("native-{}",resource.id),"name":"Office shape image","mimeType":mime,"source":source,"width":1,"height":1,"byteLength":length},"mode":if child(fill,"tile").is_some(){"tile"}else{"stretch"}}});}
            }
        }
    }unresolved.push("SHEET_SHAPE_NATIVE_PAINT_SOURCE".into());json!({"kind":"none"})
}

fn native_stroke(line: &Element, resources: &[Resource], unresolved: &mut Vec<String>) -> Result<Value, String> {
    let mut stroke = json!({
        "fill": native_fill(line, resources, unresolved),
        "width": numeric(line, "w", 9525.0)? / 9525.0,
    });
    if let Some(dash) = child(line, "prstDash").and_then(|node| node.attribute_ns("", "val")) {
        stroke["dash"] = json!(match dash {
            "dot" => "roundDot",
            "dash" => "dash",
            "dashDot" => "dashDot",
            "lgDash" => "longDash",
            "lgDashDot" => "longDashDot",
            "lgDashDotDot" => "longDashDotDot",
            "sysDash" => "systemDash",
            "sysDashDot" => "systemDashDot",
            "sysDashDotDot" => "systemDashDotDot",
            _ => "solid",
        });
    }
    if let Some(cap) = line.attribute_ns("", "cap") {
        stroke["cap"] = json!(match cap {
            "rnd" => "round",
            "sq" => "square",
            _ => "flat",
        });
    }
    if let Some(join) = ["round", "bevel", "miter"].into_iter().find(|name| child(line, name).is_some()) {
        stroke["join"] = json!(join);
    }
    Ok(stroke)
}

fn text(body: &Element,resources: &[Resource],unresolved: &mut Vec<String>)->Value{
    let mut text=String::new();let mut runs=Vec::new();
    for(index,paragraph)in body.children.iter().filter(|n|main(n,"p")).enumerate(){
        if index>0{text.push('\n');runs.push(json!({"text":"\n"}));}
        for run in &paragraph.children{if main(run,"br"){text.push('\n');runs.push(json!({"text":"\n"}));continue;}if !main(run,"r")&&!main(run,"fld"){continue;}let content=child(run,"t").map(|n|n.text.as_str()).unwrap_or("");let mut value=json!({"text":content});text.push_str(content);
            if let Some(props)=child(run,"rPr"){for(key,target)in[("b","bold"),("i","italic")]{if props.attribute_ns("",key).is_some(){value[target]=json!(boolean(props,key,false));}}if props.attribute_ns("","sz").is_some(){value["fontSize"]=json!(numeric(props,"sz",1100.0).unwrap_or(1100.0)/75.0);}for(key,target,off)in[("u","underline","none"),("strike","strike","noStrike")]{if let Some(raw)=props.attribute_ns("",key){value[target]=json!(raw!=off);}}
                if let Some(font)=child(props,"latin").and_then(|n|n.attribute_ns("","typeface")){value["fontFamily"]=json!(font);}
                if let Some(fill)=child(props,"solidFill"){if let Some((color,opacity))=native_color(fill,unresolved){value["color"]=json!(if opacity==1.0{color}else{crate::chart_color::rgba(&color).map(|(rgb,_)|crate::chart_color::css_rgba(rgb,opacity)).unwrap_or(color)});}}
                else if props.children.iter().any(|node| ["gradFill","pattFill","blipFill","noFill"].iter().any(|name|main(node,name))) {value["fill"]=native_fill(props,resources,unresolved);}
                if let Some(line) = child(props, "ln") {
                    match native_stroke(line, resources, unresolved) {
                        Ok(stroke) => value["stroke"] = stroke,
                        Err(_) => unresolved.push("SHEET_SHAPE_NATIVE_TEXT_OUTLINE_SOURCE".into()),
                    }
                }
                if let Some(link)=child(props,"hlinkClick").and_then(|n|n.attribute_ns(REL_NS,"id")).and_then(|id|resources.iter().find(|r|r.id==id)).and_then(|r|r.target.as_ref()){value["hyperlink"]=json!(link);}
            }runs.push(value);
        }
    }
    let mut value=json!({"text":text,"runs":runs});
    if let Some(props)=child(body,"bodyPr"){
        value["wrap"]=json!(props.attribute_ns("","wrap")!=Some("none"));value["verticalAlign"]=json!(match props.attribute_ns("","anchor"){Some("ctr")=>"middle",Some("b")=>"bottom",_=>"top"});
        value["direction"]=json!(match props.attribute_ns("","vert"){Some("vert")=>"vertical",Some("vert270")=>"vertical270",Some("eaVert")=>"eastAsianVertical",Some("wordArtVert")=>"stacked",Some("mongolianVert")=>"mongolianVertical",Some("wordArtVertRtl")=>"wordArtVerticalRtl",_=>"horizontal"});
        value["padding"]=json!({});for(key,target,default)in[("lIns","left",91440.0),("rIns","right",91440.0),("tIns","top",45720.0),("bIns","bottom",45720.0)]{value["padding"][target]=json!(numeric(props,key,default).unwrap_or(default)/9525.0);}
        value["autoFit"]=json!(if child(props,"spAutoFit").is_some(){"resize"}else if child(props,"normAutofit").is_some(){"shrink"}else{"none"});
        if let Some(fit) = child(props, "normAutofit") {
            for (native, model) in [("fontScale", "fontScale"), ("lnSpcReduction", "lineSpaceReduction")] {
                if let Some(number) = native_percent(fit, native).filter(|number| (0.0..=100_000.0).contains(number)) {
                    value[model] = json!(number);
                }
            }
        }
        if let Some(warp)=child(props,"prstTxWarp"){match super::text_warp::read(warp){Ok(warp)=>value["warp"]=warp,Err(_)=>unresolved.push("SHEET_SHAPE_NATIVE_TEXT_WARP_SOURCE".into())}}
    }
    if let Some(props)=body.children.iter().find(|n|main(n,"p")).and_then(|p|child(p,"pPr")){value["align"]=json!(match props.attribute_ns("","algn"){Some("ctr")=>"center",Some("r")=>"right",Some("just")=>"justify",Some("dist")=>"distributed",_=>"left"});}
    value
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all="camelCase",deny_unknown_fields)]
pub struct NativeSource {pub version:u32,pub anchor_xml:String,pub resources:Vec<Resource>,pub baseline:Value,pub unresolved:Vec<String>,pub native_id_to_shape_id:BTreeMap<String,String>,#[serde(default,skip_serializing_if="Option::is_none")]pub theme_xml:Option<String>,#[serde(default,skip_serializing_if="std::ops::Not::not")]pub flattened_group:bool}
/** Native containers whose child host has not yet been normalized are retained
 * as actual anchors/resources, instead of silently removing them from Office. */
#[derive(Debug,Clone,Serialize,Deserialize)]
#[serde(rename_all="camelCase",deny_unknown_fields)]
pub struct NativeAnchor {
    pub version:u32,pub anchor_xml:String,pub resources:Vec<Resource>,pub native_id_to_shape_id:BTreeMap<String,String>,
    #[serde(default,skip_serializing_if="Option::is_none")]pub theme_xml:Option<String>,
    #[serde(default,skip_serializing_if="Vec::is_empty")]pub retained_authors:Vec<Shape>,
    #[serde(default,skip_serializing_if="Option::is_none")]pub retained_drawing_state:Option<Value>,
    #[serde(default,skip_serializing_if="Option::is_none")]pub package:Option<crate::document_drawing_package::Package>,
}
/// Excel emits an anonymous shape with ID zero as the visual fallback for
/// a slicer or timeline. It is not an independent target for connectors.
/// Recognize only that exact compatibility pair, never a live shape/group.
fn control_placeholder(node: &Element) -> Option<usize> {
    const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    if !node.is(MC, "AlternateContent") { return None; }
    let [choice, fallback] = node.children.as_slice() else { return None };
    if !choice.is(MC, "Choice") || !fallback.is(MC, "Fallback") { return None; }
    let [frame] = choice.children.as_slice() else { return None };
    let [shape] = fallback.children.as_slice() else { return None };
    if !drawing(frame, "graphicFrame") || !drawing(shape, "sp") { return None; }
    let data = child(child(frame, "graphic")?, "graphicData")?;
    let [control] = data.children.as_slice() else { return None };
    if !control.is("http://schemas.microsoft.com/office/drawing/2010/slicer", "slicer")
        && !control.is("http://schemas.microsoft.com/office/drawing/2012/timeslicer", "timeslicer")
    { return None; }
    let identity = child(child(shape, "nvSpPr")?, "cNvPr")?;
    if !drawing(identity, "cNvPr") || identity.attribute_ns("", "id") != Some("0")
        || identity.attribute_ns("", "name") != Some("") || shape.descendants("cNvPr").len() != 1
    { return None; }
    Some(1)
}

pub fn anchor_ids(anchor:&Element)->Result<Vec<u32>,String>{
    fn collect(node: &Element, ids: &mut Vec<u32>) -> Result<(), String> {
        if drawing_identity(node) {
            let id = node.attribute_ns("", "id").and_then(|s| s.parse::<u32>().ok())
                .filter(|v| *v > 0).ok_or_else(|| invalid("invalid retained drawing ID"))?;
            if ids.contains(&id) { return Err(invalid("duplicate retained drawing ID")); }
            ids.push(id);
        }
        if !ink_content_part(node) && grouped_ink_part(node).is_some() {
            let mut alternatives = Vec::new();
            for alternative in &node.children {
                let mut branch_ids = Vec::new();
                collect(alternative, &mut branch_ids)?;
                for id in branch_ids {
                    if !alternatives.contains(&id) { alternatives.push(id); }
                }
            }
            if alternatives.iter().any(|id| ids.contains(id)) {
                return Err(invalid("duplicate retained drawing ID"));
            }
            ids.extend(alternatives);
        } else {
            let placeholder = control_placeholder(node);
            for (index, child) in node.children.iter().enumerate() {
                if Some(index) != placeholder { collect(child, ids)?; }
            }
        }
        Ok(())
    }
    let mut ids=Vec::new();collect(anchor,&mut ids)?;if ids.len()>MAX_SHAPES{return Err(limit("too many retained drawing identities"));}Ok(ids)
}
pub fn remap_anchor_ids(anchor:&mut Element,declared:&BTreeMap<u32,u32>,linked:&BTreeMap<String,String>,ids:&BTreeMap<String,u32>)->Result<(),String>{
    if drawing_identity(anchor){let old=anchor.attribute_ns("","id").and_then(|v|v.parse::<u32>().ok()).ok_or_else(||invalid("invalid retained shape ID"))?;let id=declared.get(&old).ok_or_else(||invalid("missing retained shape ID mapping"))?;anchor.set_attr("id",id.to_string());}
    if main(anchor,"stCxn")||main(anchor,"endCxn"){
        let old=anchor.attribute_ns("","id").ok_or_else(||invalid("missing retained connector target"))?;
        let target=old.parse::<u32>().ok().and_then(|id|declared.get(&id)).copied().or_else(||linked.get(old).and_then(|id|ids.get(id)).copied()).ok_or_else(||invalid("retained connector target no longer exists"))?;anchor.set_attr("id",target.to_string());
    }
    let placeholder = control_placeholder(anchor);
    for (index, child) in anchor.children.iter_mut().enumerate() {
        if Some(index) != placeholder { remap_anchor_ids(child, declared, linked, ids)?; }
    }
    Ok(())
}
pub fn read(anchor:&Element,sheet_id:&str,resources:Vec<Resource>,ids:&BTreeMap<String,String>)->Result<Shape,String>{
    let id=native_id(anchor)?;let object=anchor.children.iter().find(|n|drawing(n,"sp")||drawing(n,"cxnSp")).unwrap();
    let props=child(object,"spPr").ok_or_else(||invalid("missing native shape properties"))?;
    let transform=child(props,"xfrm").ok_or_else(||invalid("native shape has no transform"))?;
    let offset=child(transform,"off").ok_or_else(||invalid("missing native shape offset"))?;let extent=child(transform,"ext").ok_or_else(||invalid("missing native shape extent"))?;
    let width=numeric(extent,"cx",0.0)?/9525.0;let height=numeric(extent,"cy",0.0)?/9525.0;
    // Degenerate native connectors get a nonzero author basis while the exact
    // zero extent is retained for unchanged native replay.
    let(w,h)=(width.max(0.000001),height.max(0.000001));let radians=numeric(transform,"rot",0.0)?/60000.0*std::f64::consts::PI/180.0;
    let(sin,cos)=radians.sin_cos();let sx=if boolean(transform,"flipH",false){-1.0}else{1.0};let sy=if boolean(transform,"flipV",false){-1.0}else{1.0};
    let(a,b,c,d)=(cos*sx,sin*sx,-sin*sy,cos*sy);let cx=numeric(offset,"x",0.0)?/9525.0+width/2.0;let cy=numeric(offset,"y",0.0)?/9525.0+height/2.0;
    let frame=Affine{width:w,height:h,matrix:Matrix{a,b,c,d,e:cx-a*w/2.0-c*h/2.0,f:cy-b*w/2.0-d*h/2.0}};
    let mut unresolved=Vec::new();let source=props.children.iter().find(|n|main(n,"prstGeom")||main(n,"custGeom")).map(geometry).transpose()?.unwrap_or_else(||{unresolved.push("SHEET_SHAPE_NATIVE_GEOMETRY_SOURCE".into());json!({"kind":"preset","preset":"rect"})});
    let mut data=json!({"version":1,"fill":native_fill(props,&resources,&mut unresolved)});
    if let Some(line)=child(props,"ln"){
        data["stroke"] = native_stroke(line, &resources, &mut unresolved)?;
    }else{data["stroke"]=json!({"fill":{"kind":"none"},"width":1});}
    if let Some(body)=child(object,"txBody"){data["text"]=text(body,&resources,&mut unresolved);}
    let nv=child(object,if drawing(object,"sp"){"nvSpPr"}else{"nvCxnSpPr"}).unwrap();let named=child(nv,"cNvPr").unwrap();
    if child(nv, "cNvSpPr").is_some_and(|props| boolean(props, "txBox", false)) {
        data["isTextBox"] = json!(true);
    }
    if drawing(object,"cxnSp"){
        let mut connector=json!({"start":{"x":0,"y":0},"end":{"x":w,"y":h},"routing":"straight"});
        if let Some(nv)=child(nv,"cNvCxnSpPr"){for(key,tag)in[("start","stCxn"),("end","endCxn")]{if let Some(connection)=child(nv,tag){if let Some(target)=connection.attribute_ns("","id").and_then(|id|ids.get(id)){connector[key]["shapeId"]=json!(target);connector[key]["connectionIndex"]=json!(numeric(connection,"idx",0.0)? as u32);}else{unresolved.push("SHEET_SHAPE_NATIVE_CONNECTOR_TARGET".into());}}}}
        data["connector"]=connector;
    }
    if let Some(effects) = native_effects::read(props, &mut unresolved) {
        data["effects"] = effects;
    }
    if child(object,"style").is_some(){unresolved.push("SHEET_SHAPE_NATIVE_THEME_STYLE".into());}
    let placement=if drawing(anchor,"twoCellAnchor") {Some(json!({"kind":"both","from":marker(child(anchor,"from").ok_or_else(||invalid("missing from marker"))?)?,"to":marker(child(anchor,"to").ok_or_else(||invalid("missing to marker"))?)?}))}
        else if drawing(anchor,"oneCellAnchor"){Some(json!({"kind":"position","from":marker(child(anchor,"from").ok_or_else(||invalid("missing from marker"))?)?,"width":w,"height":h}))}
        else{Some(json!({"kind":"none","left":cx-w/2.0,"top":cy-h/2.0,"width":w,"height":h}))};
    let mut shape=Shape{id:ids.get(&id.to_string()).cloned().unwrap_or_else(||format!("office-shape-{id}")),sheet_id:Some(sheet_id.into()),geometry:frame,source,name:named.attribute_ns("","name").map(str::to_owned),description:named.attribute_ns("","descr").map(str::to_owned),visible:Some(!boolean(named,"hidden",false)),selectable:Some(!nv.descendants("spLocks").iter().any(|n|boolean(n,"noSelect",false))),placement,shape_data:Some(data),metadata:None,office_shape_geometry:None,office_shape_transform:None,office_shape_unmapped:Vec::new(),office_smart_art_shapes:Vec::new()};
    let source=NativeSource{version:1,anchor_xml:anchor.render(),resources,baseline:semantic(&shape)?,unresolved,native_id_to_shape_id:ids.clone(),theme_xml:None,flattened_group:false};
    let mut metadata = json!({"officeShapeSource": source});
    if let Some(extension) = child(named, "extLst").and_then(|list| {
        list.children.iter().find(|element| {
            main(element, "ext") && element.attribute_ns("", "uri") == Some(EMBED_NAMESPACE)
        })
    }) {
        let [element] = extension.children.as_slice() else {
            return Err(invalid("invalid worksheet embed extension"));
        };
        metadata[SHEET_DRAWING_KEY] = serde_json::to_value(EmbeddedAnchor::from_element(element)?)
            .map_err(|error| error.to_string())?;
    }
    shape.metadata = Some(metadata);
    shape.validate()?;
    Ok(shape)
}
pub fn replay(shape:&Shape,id:u32,ids:&BTreeMap<String,u32>)->Result<Option<NativeShape>,String>{
    let Some(value)=shape.metadata.as_ref().and_then(|m|m.get("officeShapeSource"))else{return Ok(None);};
    let source:NativeSource=serde_json::from_value(value.clone()).map_err(|e|invalid(&e.to_string()))?;
    if source.version!=1{return Err(invalid("invalid native shape source version"));}
    if semantic(shape)?!=source.baseline{
        return native_merge::merge(shape,id,ids,&source).map(Some);
    }
    let mut anchor=xml::parse(&source.anchor_xml)?;
    fn update(node:&mut Element,id:u32,source:&NativeSource,ids:&BTreeMap<String,u32>)->Result<(),String>{
        if drawing(node,"cNvPr"){node.set_attr("id",id.to_string());}
        if main(node,"stCxn")||main(node,"endCxn"){let target=node.attribute_ns("","id").and_then(|n|source.native_id_to_shape_id.get(n)).and_then(|n|ids.get(n)).ok_or_else(||invalid("native connector target was removed"))?;node.set_attr("id",target.to_string());}
        for child in &mut node.children{update(child,id,source,ids)?;}Ok(())
    }update(&mut anchor,id,&source,ids)?;
    if source.flattened_group {
        let frame=shape.office_shape_transform.as_ref().unwrap_or(&shape.geometry);
        let object=anchor.children.iter_mut().find(|node|drawing(node,"sp")||drawing(node,"cxnSp")).ok_or_else(||invalid("flattened group member has no native object"))?;
        let properties=object.children.iter_mut().find(|node|drawing(node,"spPr")).ok_or_else(||invalid("flattened group member has no native properties"))?;
        let transform=xml::parse(&format!("<a:root xmlns:a=\"{MAIN_NS}\">{}</a:root>",geometry::transform(frame)?))?.children.remove(0);
        properties.replace_children(|node|main(node,"xfrm"),vec![transform]);
        if shape.office_shape_geometry.is_some() {
            let geometry=xml::parse(&format!("<a:root xmlns:a=\"{MAIN_NS}\">{}</a:root>",geometry::write(shape)?))?.children.remove(0);
            properties.replace_children(|node|main(node,"prstGeom")||main(node,"custGeom"),vec![geometry]);
        }
        return Ok(Some(NativeShape{anchor:geometry::anchor(shape,&object.render(),frame)?,resources:source.resources,unmapped:source.unresolved}));
    }
    Ok(Some(NativeShape{anchor:anchor.render(),resources:source.resources,unmapped:source.unresolved}))
}

#[test]
fn only_anonymous_excel_control_fallbacks_are_excluded_from_drawing_ids() {
    let source = format!(r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:xdr="{DRAWING_NS}" xmlns:a="{MAIN_NS}">
        <mc:Choice Requires="s" xmlns:s="http://schemas.microsoft.com/office/drawing/2010/slicer">
          <xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Region"/></xdr:nvGraphicFramePr>
          <a:graphic><a:graphicData><s:slicer name="Region"/></a:graphicData></a:graphic></xdr:graphicFrame>
        </mc:Choice><mc:Fallback><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="0" name=""/></xdr:nvSpPr></xdr:sp></mc:Fallback>
        </mc:AlternateContent>"#);
    let mut anchor = xml::parse(&source).unwrap();
    assert_eq!(anchor_ids(&anchor).unwrap(), [2]);
    remap_anchor_ids(&mut anchor, &BTreeMap::from([(2, 7)]), &BTreeMap::new(), &BTreeMap::new()).unwrap();
    assert_eq!(anchor_ids(&anchor).unwrap(), [7]);
    assert_eq!(anchor.descendants("cNvPr")[1].attribute_ns("", "id"), Some("0"));
    for invalid in [source.replace("s:slicer", "s:other"), source.replace(r#"name="""#, r#"name="live""#),
                    source.replace(r#"id="2""#, r#"id="0""#)] {
        assert!(anchor_ids(&xml::parse(&invalid).unwrap()).is_err());
    }
}
