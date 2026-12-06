//! Native shape fills, strokes, text and effects, shared across IO hosts.
use super::*;
use crate::conditional_format_xml::escape;
pub fn color(value: &str,opacity: f64) -> Result<String,String> {
    if !(0.0..=1.0).contains(&opacity) {return Err(invalid("invalid paint opacity"));}
    let (rgb,alpha)=crate::chart_color::rgba(value)?;
    Ok(format!("<a:srgbClr val=\"{:02X}{:02X}{:02X}\"><a:alpha val=\"{}\"/></a:srgbClr>",rgb[0],rgb[1],rgb[2],(alpha*opacity*100000.0).round() as u32))
}
fn resource(resources: &mut Vec<Resource>,mut value: Resource) -> String {value.id=format!("rIdShapeResource{}",resources.len()+1);let id=value.id.clone();resources.push(value);id}
pub fn fill(value: &Value,resources: &mut Vec<Resource>) -> Result<String,String> {
    let opacity=number(value,"opacity",1.0)?;
    match string(value,"kind","none") {
        "none"=>Ok("<a:noFill/>".into()),
        "solid"=>Ok(format!("<a:solidFill>{}</a:solidFill>",color(string(value,"color","#4472c4"),opacity)?)),
        "gradient"=>{
            let gradient=&value["gradient"]; let stops=gradient.get("stops").and_then(Value::as_array).filter(|v|(2..=256).contains(&v.len())).ok_or_else(||invalid("invalid gradient stops"))?;
            let mut out=format!("<a:gradFill rotWithShape=\"{}\" flip=\"{}\"><a:gsLst>",u8::from(flag(gradient,"rotateWithShape",true)),escape(string(gradient,"flip","none")));
            // Office requires ascending positions; author order remains in the
            // source metadata and is never silently rewritten in the model.
            let mut stops=stops.iter().collect::<Vec<_>>();stops.sort_by(|a,b|a["position"].as_f64().unwrap_or(-1.0).total_cmp(&b["position"].as_f64().unwrap_or(-1.0)));
            for stop in stops {let position=number(stop,"position",-1.0)?;if !(0.0..=1.0).contains(&position){return Err(invalid("invalid gradient position"));}out.push_str(&format!("<a:gs pos=\"{}\">{}</a:gs>",(position*100000.0).round() as u32,color(string(stop,"color",""),opacity*number(stop,"opacity",1.0)?)?));}
            out.push_str("</a:gsLst>");
            match string(gradient,"kind","linear") {
                "linear"=>out.push_str(&format!("<a:lin ang=\"{}\" scaled=\"{}\"/>",angle(number(gradient,"angle",0.0)?),u8::from(flag(gradient,"scaled",false)))),
                "radial"|"diamond"=>{
                    let path=string(gradient,"path",if string(gradient,"kind","")=="diamond" {"rect"}else{"circle"});
                    if !["circle","rect","shape"].contains(&path){return Err(invalid("invalid gradient path"));}
                    out.push_str(&format!("<a:path path=\"{path}\"><a:fillToRect"));
                    for (key,target) in [("left","l"),("top","t"),("right","r"),("bottom","b")] {out.push_str(&format!(" {target}=\"{}\"",(number(&gradient["focus"],key,0.5)?*100000.0).round() as i64));}out.push_str("/></a:path>");
                },
                _=>return Err(invalid("angular gradient requires a native mesh/raster preparation")),
            }if let Some(tile)=gradient.get("tileRect"){out.push_str("<a:tileRect");insets(&mut out,tile,100000.0)?;out.push_str("/>");}out.push_str("</a:gradFill>");Ok(out)
        },
        "pattern"=>{
            let pattern=&value["pattern"];let preset=string(pattern,"preset","");
            if preset.is_empty() || !preset.bytes().all(|b|b.is_ascii_alphanumeric()){return Err(invalid("invalid DrawingML pattern"));}
            Ok(format!("<a:pattFill prst=\"{}\"><a:fgClr>{}</a:fgClr><a:bgClr>{}</a:bgClr></a:pattFill>",escape(preset),color(string(pattern,"foreground","#000000"),opacity)?,color(string(pattern,"background","#ffffff"),opacity)?))
        },
        "picture"=>{
            let picture=&value["picture"];let image=&picture["resource"];let mime=string(image,"mimeType","");
            if !["image/png","image/jpeg","image/gif","image/bmp","image/webp"].contains(&mime){return Err(invalid("invalid shape image MIME type"));}
            let source=string(image,"source","");let id=if let Some(base64)=source.strip_prefix(&format!("data:{mime};base64,")) {
                let bytes=crate::document_custom_xml::decode_resource(base64)?;
                if bytes.len()>8*1024*1024 || bytes.is_empty(){return Err(limit("shape image is empty or exceeds 8 MiB"));}
                resource(resources,Resource{id:String::new(),kind:"image".into(),target:None,mime_type:Some(mime.into()),data_base64:Some(base64.into())})
            }else if source.starts_with("https://") || source.starts_with("http://") {
                resource(resources,Resource{id:String::new(),kind:"image".into(),target:Some(source.into()),mime_type:None,data_base64:None})
            }else{return Err(invalid("shape image requires embedded bytes or a public HTTP resource"));};
            let attribute=if source.starts_with("data:"){"embed"}else{"link"};
            let mut out=format!("<a:blipFill dpi=\"{}\" rotWithShape=\"{}\"><a:blip r:{attribute}=\"{id}\">",number(&picture["tile"],"dpi",96.0)?.round() as u32,u8::from(flag(picture,"rotateWithShape",true)));
            if let Some(effects)=picture.get("effects"){out.push_str(&crate::drawingml_shape_paint::write_bitmap_effects(effects,resources)?);}
            if opacity!=1.0{out.push_str(&format!("<a:alphaModFix amt=\"{}\"/>",(opacity*100000.0).round() as i64));}out.push_str("</a:blip>");
            if let Some(crop)=picture.get("crop"){out.push_str("<a:srcRect");insets(&mut out,crop,100000.0)?;out.push_str("/>");}
            if string(picture,"mode","stretch")=="tile" {
                let tile=&picture["tile"];out.push_str(&format!("<a:tile tx=\"{}\" ty=\"{}\" sx=\"{}\" sy=\"{}\" algn=\"{}\" flip=\"{}\"/>",emu(number(tile,"offsetX",0.0)?)?,emu(number(tile,"offsetY",0.0)?)?,(number(tile,"scaleX",1.0)?*100000.0).round() as i64,(number(tile,"scaleY",1.0)?*100000.0).round() as i64,escape(string(tile,"alignment","tl")),escape(string(tile,"flip","none"))));
            }else{out.push_str("<a:stretch><a:fillRect");insets(&mut out,&picture["stretch"],100000.0)?;out.push_str("/></a:stretch>");}out.push_str("</a:blipFill>");Ok(out)
        },_=>Err(invalid("unknown shape fill")),
    }
}
fn insets(out: &mut String,value: &Value,scale: f64)->Result<(),String>{for(key,target)in[("left","l"),("top","t"),("right","r"),("bottom","b")]{out.push_str(&format!(" {target}=\"{}\"",(number(value,key,0.0)?*scale).round() as i64));}Ok(())}
fn arrow(value: &Value,tag: &str)->Result<String,String>{
    let kind=string(value,"kind","none");if !["none","triangle","open","diamond","stealth","oval"].contains(&kind){return Err(invalid("invalid shape arrow"));}
    let size=|key|match string(value,key,"medium"){"small"=>"sm","large"=>"lg",_=>"med"};
    Ok(format!("<a:{tag} type=\"{kind}\" w=\"{}\" len=\"{}\"/>",size("width"),size("length")))
}
pub fn stroke(value: Option<&Value>,connector: Option<&Value>,resources: &mut Vec<Resource>)->Result<String,String>{
    let default=json!({"fill":{"kind":"solid","color":"#2f528f"},"width":1.0});let value=value.unwrap_or(&default);
    let dash=match string(value,"dash","solid"){"solid"=>"solid","roundDot"|"squareDot"=>"dot","dash"=>"dash","dashDot"=>"dashDot","longDash"=>"lgDash","longDashDot"=>"lgDashDot","longDashDotDot"=>"lgDashDotDot","systemDash"=>"sysDash","systemDashDot"=>"sysDashDot","systemDashDotDot"=>"sysDashDotDot",_=>return Err(invalid("invalid native line dash"))};
    let cap=match string(value,"cap",if string(value,"dash","")=="roundDot"{"round"}else{"flat"}){"round"=>"rnd","square"=>"sq",_=>"flat"};
    let mut out=format!("<a:ln w=\"{}\" cap=\"{cap}\">{}<a:prstDash val=\"{dash}\"/>",emu(number(value,"width",1.0)?)?,fill(&value["fill"],resources)?);
    out.push_str(match string(value,"join","miter"){"round"=>"<a:round/>","bevel"=>"<a:bevel/>",_=>"<a:miter lim=\"800000\"/>"});
    for(key,tag)in[("startArrow","headEnd"),("endArrow","tailEnd")]{out.push_str(&arrow(connector.and_then(|c|c.get(key)).or_else(||value.get(key)).unwrap_or(&Value::Null),tag)?);}out.push_str("</a:ln>");Ok(out)
}
pub fn effects(value: Option<&Value>,_unmapped: &mut Vec<String>,resources: &mut Vec<Resource>)->Result<String,String>{
    let Some(value)=value else{return Ok(String::new());};let mut out=String::new();
    let graph=value.get("graph");if let Some(graph)=graph{out.push_str(&crate::drawingml_shape_paint::write_effect_graph(graph,resources)?);}
    if graph.is_some()&&["shadow","glow","softEdge","reflection","list"].iter().any(|key|value.get(*key).is_some()){return Err(invalid("effect graph and effect list need an explicit composed graph"));}
    if graph.is_none(){out.push_str("<a:effectLst>");
    for node in value["list"].as_array().into_iter().flatten(){out.push_str(&crate::drawingml_shape_paint::write_effect(node,resources)?);}
    if let Some(shadow)=value.get("shadow"){
        let tag=match string(shadow,"kind","outer"){"inner"=>"innerShdw","preset"=>"prstShdw",_=>"outerShdw"};
        out.push_str(&format!("<a:{tag} dist=\"{}\" dir=\"{}\"",emu(number(shadow,"distance",0.0)?)?,angle(number(shadow,"angle",0.0)?)));
        if tag=="prstShdw" {out.push_str(&format!(" prst=\"{}\"",escape(string(shadow,"preset","shdw1"))));}
        else {out.push_str(&format!(" blurRad=\"{}\"",emu(number(shadow,"blur",0.0)?)?));}
        if tag=="outerShdw"{
            for (key,target,scale)in[("scaleX","sx",100000.0),("scaleY","sy",100000.0),("skewX","kx",60000.0),("skewY","ky",60000.0)]{out.push_str(&format!(" {target}=\"{}\"",(number(shadow,key,if key.starts_with("scale"){1.0}else{0.0})?*scale).round() as i64));}
            out.push_str(&format!(" algn=\"{}\" rotWithShape=\"{}\"",escape(string(shadow,"alignment","b")),u8::from(flag(shadow,"rotateWithShape",true))));
        }out.push_str(&format!(">{}</a:{tag}>",color(string(shadow,"color","#000000"),number(shadow,"opacity",1.0)?)?));
    }
    if let Some(glow)=value.get("glow"){out.push_str(&format!("<a:glow rad=\"{}\">{}</a:glow>",emu(number(glow,"radius",0.0)?)?,color(string(glow,"color","#000000"),number(glow,"opacity",1.0)?)?));}
    if let Some(edge)=value.get("softEdge"){out.push_str(&format!("<a:softEdge rad=\"{}\"/>",emu(edge.as_f64().ok_or_else(||invalid("invalid soft edge"))?)?));}
    if let Some(reflection)=value.get("reflection"){
        out.push_str("<a:reflection");
        for(key,target,scale,default)in[("blur","blurRad",9525.0,0.0),("distance","dist",9525.0,0.0),("direction","dir",60000.0,0.0),("fadeDirection","fadeDir",60000.0,90.0),("startAlpha","stA",100000.0,1.0),("endAlpha","endA",100000.0,0.0),("startPosition","stPos",100000.0,0.0),("endPosition","endPos",100000.0,1.0),("scaleX","sx",100000.0,1.0),("scaleY","sy",100000.0,1.0),("skewX","kx",60000.0,0.0),("skewY","ky",60000.0,0.0)]{out.push_str(&format!(" {target}=\"{}\"",(number(reflection,key,default)?*scale).round() as i64));}
        out.push_str(&format!(" algn=\"{}\" rotWithShape=\"{}\"/>",escape(string(reflection,"alignment","b")),u8::from(flag(reflection,"rotateWithShape",true))));
    }out.push_str("</a:effectLst>");}
    if let Some(scene)=value.get("scene3d"){
        out.push_str("<a:scene3d>");
        for(key,tag)in[("camera","camera"),("light","lightRig")]{
            let item=&scene[key];out.push_str(&format!("<a:{tag} {}=\"{}\"",if key=="camera"{"prst"}else{"rig"},escape(string(item,"preset",if key=="camera"{"orthographicFront"}else{"threePt"}))));
            if key=="camera"{if item.get("fieldOfView").is_some(){out.push_str(&format!(" fov=\"{}\"",(number(item,"fieldOfView",0.0)?*60000.0).round() as i64));}if item.get("zoom").is_some(){out.push_str(&format!(" zoom=\"{}\"",(number(item,"zoom",1.0)?*100000.0).round() as i64));}}
            else{out.push_str(&format!(" dir=\"{}\"",escape(string(item,"direction","t"))));}
            out.push('>');if let Some(rotation)=item.get("rotation"){out.push_str(&format!("<a:rot lat=\"{}\" lon=\"{}\" rev=\"{}\"/>",(number(rotation,"latitude",0.0)?*60000.0).round() as i64,(number(rotation,"longitude",0.0)?*60000.0).round() as i64,(number(rotation,"revolution",0.0)?*60000.0).round() as i64));}out.push_str(&format!("</a:{tag}>"));
        }
        if let Some(backdrop)=scene.get("backdrop"){
            out.push_str("<a:backdrop>");
            let anchor=&backdrop["anchor"];out.push_str(&format!("<a:anchor x=\"{}\" y=\"{}\" z=\"{}\"/>",emu(number(anchor,"x",0.0)?)?,emu(number(anchor,"y",0.0)?)?,emu(number(anchor,"z",0.0)?)?));
            for(key,tag)in[("normal","norm"),("up","up")]{let point=&backdrop[key];out.push_str(&format!("<a:{tag} dx=\"{}\" dy=\"{}\" dz=\"{}\"/>",number(point,"x",0.0)?.round() as i64,number(point,"y",0.0)?.round() as i64,number(point,"z",0.0)?.round() as i64));}
            out.push_str("</a:backdrop>");
        }out.push_str("</a:scene3d>");
    }
    if let Some(shape)=value.get("shape3d"){
        out.push_str(&format!("<a:sp3d z=\"{}\" extrusionH=\"{}\" contourW=\"{}\"",emu(number(shape,"z",0.0)?)?,emu(number(shape,"depth",0.0)?)?,emu(number(shape,"contourWidth",0.0)?)?));
        if let Some(material)=shape.get("material").and_then(Value::as_str){out.push_str(&format!(" prstMaterial=\"{}\"",escape(material)));}out.push('>');
        for(key,tag)in[("topBevel","bevelT"),("bottomBevel","bevelB")]{if let Some(bevel)=shape.get(key){out.push_str(&format!("<a:{tag} w=\"{}\" h=\"{}\" prst=\"{}\"/>",emu(number(bevel,"width",0.0)?)?,emu(number(bevel,"height",0.0)?)?,escape(string(bevel,"preset","circle"))));}}
        for(key,tag)in[("extrusionColor","extrusionClr"),("contourColor","contourClr")]{if let Some(value)=shape.get(key).and_then(Value::as_str){out.push_str(&format!("<a:{tag}>{}</a:{tag}>",color(value,1.0)?));}}out.push_str("</a:sp3d>");
    }Ok(out)
}
fn run_properties(run: &Value,base: &Value,resources: &mut Vec<Resource>)->Result<String,String>{
    let property=|key:&str|run.get(key).or_else(||base.get(key));
    let mut out=String::from("<a:rPr");
    for(key,target)in[("bold","b"),("italic","i")]{if let Some(v)=property(key).and_then(Value::as_bool){out.push_str(&format!(" {target}=\"{}\"",u8::from(v)));}}
    if let Some(v)=property("fontSize").and_then(Value::as_f64){out.push_str(&format!(" sz=\"{}\"",(v*75.0).round() as i64));}
    for(key,target,on,off)in[("underline","u","sng","none"),("strike","strike","sngStrike","noStrike")]{if let Some(v)=property(key).and_then(Value::as_bool){out.push_str(&format!(" {target}=\"{}\"",if v{on}else{off}));}}
    out.push('>');
    if let Some(outline) = property("stroke") {
        out.push_str(&stroke(Some(outline), None, resources)?);
    }
    if let Some(value)=property("fill"){out.push_str(&fill(value,resources)?);}else if let Some(value)=property("color").and_then(Value::as_str){out.push_str(&format!("<a:solidFill>{}</a:solidFill>",color(value,1.0)?));}
    if let Some(font)=property("fontFamily").and_then(Value::as_str){for tag in ["latin","ea","cs"]{out.push_str(&format!("<a:{tag} typeface=\"{}\"/>",escape(font)));}}
    if let Some(target)=run.get("hyperlink").and_then(Value::as_str){let id=resource(resources,Resource{id:String::new(),kind:"hyperlink".into(),target:Some(target.into()),mime_type:None,data_base64:None});out.push_str(&format!("<a:hlinkClick r:id=\"{id}\"/>"));}
    out.push_str("</a:rPr>");Ok(out)
}
pub fn text(value: Option<&Value>,resources: &mut Vec<Resource>,unmapped: &mut Vec<String>)->Result<String,String>{
    let Some(value)=value else{return Ok(String::new());};
    let direction=match string(value,"direction","horizontal"){"horizontal"=>"horz","vertical"=>"vert","vertical270"=>"vert270","stacked"=>"wordArtVert","eastAsianVertical"=>"eaVert","mongolianVertical"=>"mongolianVert","wordArtVerticalRtl"=>"wordArtVertRtl",_=>return Err(invalid("invalid shape text direction"))};
    let anchor=match string(value,"verticalAlign","top"){"middle"=>"ctr","bottom"=>"b",_=>"t"};
    let overflow=match string(value,"overflow","overflow"){"clip"=>"clip","ellipsis"=>"ellipsis",_=>"overflow"};
    let mut out=format!("<xdr:txBody><a:bodyPr vert=\"{direction}\" anchor=\"{anchor}\" wrap=\"{}\" vertOverflow=\"{overflow}\"",if flag(value,"wrap",true){"square"}else{"none"});
    for(key,target)in[("left","lIns"),("right","rIns"),("top","tIns"),("bottom","bIns")]{out.push_str(&format!(" {target}=\"{}\"",emu(number(&value["padding"],key,if key=="left"||key=="right"{9.6}else{4.8})?)?));}
    out.push('>');
    if let Some(warp)=value.get("warp") {out.push_str(&super::text_warp::write(warp)?);}
    match string(value, "autoFit", "none") {
        "shrink" => out.push_str(&format!(
            "<a:normAutofit fontScale=\"{:.0}\" lnSpcReduction=\"{:.0}\"/>",
            number(value, "fontScale", 100_000.0)?,
            number(value, "lineSpaceReduction", 0.0)?,
        )),
        "resize" => out.push_str("<a:spAutoFit/>"),
        _ => out.push_str("<a:noAutofit/>"),
    }
    out.push_str("</a:bodyPr><a:lstStyle/>");
    let align=match string(value,"align","left"){"center"=>"ctr","right"=>"r","justify"=>"just","distributed"=>"dist",_=>"l"};
    let fallback=json!([{"text":string(value,"text","")}]);let runs=value.get("runs").and_then(Value::as_array).unwrap_or(fallback.as_array().unwrap());
    out.push_str(&format!("<a:p><a:pPr algn=\"{align}\"/>"));
    for run in runs{let props=run_properties(run,value,resources)?;let content=string(run,"text","");for(index,line)in content.split('\n').enumerate(){if index>0{out.push_str(&format!("</a:p><a:p><a:pPr algn=\"{align}\"/>"));}out.push_str(&format!("<a:r>{props}<a:t xml:space=\"preserve\">{}</a:t></a:r>",escape(line)));}}
    out.push_str("<a:endParaRPr/></a:p></xdr:txBody>");
    if value.get("document").is_some(){unmapped.push("SHEET_SHAPE_NATIVE_STRUCTURED_TEXT_PENDING".into());}
    if value.get("effects").is_some(){unmapped.push("SHEET_SHAPE_NATIVE_TEXT_EFFECTS_PENDING".into());}Ok(out)
}
