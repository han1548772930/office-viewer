//! DrawingML geometry/anchors. Guide formulas remain data, never executable code.
use super::*;
use crate::conditional_format_xml::escape;

fn scalar(value: &Value) -> Result<String,String> {
    if let Some(number) = value.as_f64().filter(|v|v.is_finite() && v.abs()<=1e12) { return Ok(format!("{}",number.round() as i64)); }
    let text = value.as_str().filter(|s| !s.is_empty() && s.len()<=128 && s.bytes().all(|c| c.is_ascii_alphanumeric() || b"_.-".contains(&c))).ok_or_else(||invalid("invalid geometry coordinate"))?;
    Ok(escape(text))
}
fn attr(value: &Value,key: &str) -> Result<String,String> { scalar(value.get(key).ok_or_else(||invalid("missing geometry coordinate"))?) }
pub fn transform(frame: &Affine) -> Result<String,String> {
    frame.validate()?;
    let m = &frame.matrix; let sx = m.a.hypot(m.b); let sy = m.c.hypot(m.d);
    if (m.a*m.c+m.b*m.d).abs() > 1e-8*sx*sy { return Err(invalid("sheared shape requires detached native path preparation")); }
    let flip = m.a*m.d-m.b*m.c<0.0;
    let width = frame.width*sx; let height = frame.height*sy;
    let center_x = m.a*frame.width/2.0+m.c*frame.height/2.0+m.e;
    let center_y = m.b*frame.width/2.0+m.d*frame.height/2.0+m.f;
    Ok(format!("<a:xfrm rot=\"{}\" flipV=\"{}\"><a:off x=\"{}\" y=\"{}\"/><a:ext cx=\"{}\" cy=\"{}\"/></a:xfrm>",angle(m.b.atan2(m.a).to_degrees()),u8::from(flip),emu(center_x-width/2.0)?,emu(center_y-height/2.0)?,emu(width)?,emu(height)?))
}
/// A nonsingular affine map is a rotation, signed scale and rotation. Office
/// represents this with a group and one ordinary child, preserving real media.
pub fn split_affine(frame:&Affine)->Result<(Affine,Option<Affine>),String>{
    frame.validate()?;let m=&frame.matrix;let sx=m.a.hypot(m.b);let sy=m.c.hypot(m.d);
    if (m.a*m.c+m.b*m.d).abs()<=1e-8*sx*sy{return Ok((frame.clone(),None));}
    let(xx,yy,xy)=(m.a*m.a+m.b*m.b,m.c*m.c+m.d*m.d,m.a*m.c+m.b*m.d);
    let phi=0.5*(2.0*xy).atan2(xx-yy);let(sin,cos)=phi.sin_cos();
    let first=(m.a*cos+m.c*sin).hypot(m.b*cos+m.d*sin);let second=(m.a*m.d-m.b*m.c)/first;
    if !first.is_finite()||!second.is_finite()||first<=0.0||second==0.0{return Err(invalid("affine cannot be represented in Office bounds"));}
    let theta=(m.b*cos+m.d*sin).atan2(m.a*cos+m.c*sin);let(st,ct)=theta.sin_cos();
    let parent=Affine{width:1024.0,height:1024.0,matrix:Matrix{a:ct*first,b:st*first,c:-st*second,d:ct*second,e:m.e,f:m.f}};
    let child=Affine{width:frame.width,height:frame.height,matrix:Matrix{a:cos,b:-sin,c:sin,d:cos,e:0.0,f:0.0}};parent.validate()?;child.validate()?;Ok((child,Some(parent)))
}
pub fn inverse(matrix:&Matrix)->Result<Matrix,String>{
    let determinant=matrix.a*matrix.d-matrix.b*matrix.c;
    if !determinant.is_finite()||determinant.abs()<1e-12{return Err(invalid("native transform is singular"));}
    Ok(Matrix{a:matrix.d/determinant,b:-matrix.b/determinant,c:-matrix.c/determinant,d:matrix.a/determinant,e:(matrix.c*matrix.f-matrix.d*matrix.e)/determinant,f:(matrix.b*matrix.e-matrix.a*matrix.f)/determinant})
}
pub fn affine_group(frame:&Affine,native_id:u32,body:&str)->Result<String,String>{
    affine_group_with_properties(frame, native_id, "Affine drawing", "", "", "", body)
}
pub(super) fn affine_group_with_properties(
    frame: &Affine, native_id: u32, name: &str, description: &str, hidden: &str, effects: &str, body: &str,
) -> Result<String, String> {
    let mut transform=xml::parse(&format!("<a:root xmlns:a=\"{MAIN_NS}\">{}</a:root>",transform(frame)?))?.children.remove(0);
    let mut offset=Element::prefixed(MAIN_NS,"a","chOff");offset.set_attr("x","0");offset.set_attr("y","0");transform.push(offset);
    let mut extent=Element::prefixed(MAIN_NS,"a","chExt");extent.set_attr("cx",emu(frame.width)?.to_string());extent.set_attr("cy",emu(frame.height)?.to_string());transform.push(extent);
    let description = if description.is_empty() { String::new() } else { format!(" descr=\"{description}\"") };
    Ok(format!("<xdr:grpSp xmlns:xdr=\"{DRAWING_NS}\" xmlns:a=\"{MAIN_NS}\" xmlns:r=\"{REL_NS}\"><xdr:nvGrpSpPr><xdr:cNvPr id=\"{native_id}\" name=\"{name}\"{description}{hidden}/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr>{}{effects}</xdr:grpSpPr>{body}</xdr:grpSp>",transform.render()))
}
fn guides(value: Option<&Value>,tag: &str,adjustments: Option<&serde_json::Map<String,Value>>) -> Result<String,String> {
    let mut entries = Vec::<(String,String)>::new();
    if let Some(value) = value {
        let values = value.as_array().filter(|v|v.len()<=10000).ok_or_else(||invalid("invalid geometry guide list"))?;
        for item in values {
            let name = attr(item,"name")?; let formula = item.get("formula").and_then(Value::as_str).filter(|f|f.len()<=4096).ok_or_else(||invalid("invalid guide formula"))?;
            if entries.iter().any(|(key,_)| key == &name) { return Err(invalid("duplicate geometry guide")); }
            entries.push((name,escape(formula)));
        }
    }
    if let Some(values) = adjustments { for (name,value) in values {
        let name = scalar(&json!(name))?; let formula = format!("val {}",scalar(value)?);
        if let Some((_,existing)) = entries.iter_mut().find(|(key,_)| key == &name) { *existing = formula; } else { entries.push((name,formula)); }
    } }
    let mut out = format!("<a:{tag}>"); for (name,formula) in entries {out.push_str(&format!("<a:gd name=\"{name}\" fmla=\"{formula}\"/>"));} out.push_str(&format!("</a:{tag}>")); Ok(out)
}
pub fn write(shape: &Shape) -> Result<String,String> {
    let adjustments = shape.source.get("adjustments").and_then(Value::as_object);
    if shape.office_shape_geometry.is_none() && string(&shape.source,"kind","")=="preset" {
        let name = shape.source.get("preset").and_then(Value::as_str).filter(|name| !name.is_empty() && name.len()<=128 && name.bytes().all(|b|b.is_ascii_alphanumeric())).ok_or_else(||invalid("invalid preset shape"))?;
        return Ok(format!("<a:prstGeom prst=\"{}\">{}</a:prstGeom>",escape(name),guides(None,"avLst",adjustments)?));
    }
    let geometry = shape.office_shape_geometry.as_ref().or_else(||shape.source.get("geometry")).ok_or_else(||invalid("SVG paths require detached native geometry preparation"))?;
    let mut out = String::from("<a:custGeom>");
    out.push_str(&guides(geometry.get("adjustments"),"avLst",adjustments)?);
    let mut native_guides = geometry.get("guides").and_then(Value::as_array).cloned().ok_or_else(||invalid("missing geometry guides"))?;
    let baked = shape.office_shape_geometry.is_some();
    let frame = shape.office_shape_transform.as_ref().unwrap_or(&shape.geometry);
    let mut generated = 0usize;
    let mut native_coordinate = |value: &Value, horizontal: bool| -> Result<String,String> {
        if !baked || !value.is_number() { return scalar(value); }
        let number = value.as_f64().filter(|n|n.is_finite()).ok_or_else(||invalid("invalid baked coordinate"))?;
        let name = format!("_officeNativeCoord{generated}"); generated += 1;
        let denominator = if horizontal {frame.width} else {frame.height};
        native_guides.push(json!({"name":name,"formula":format!("*/ {} {} {}",if horizontal {"w"} else {"h"},(number*10000.0).round() as i64,(denominator*10000.0).round().max(1.0) as i64)}));
        Ok(name)
    };
    let rect = geometry.get("textRect").ok_or_else(||invalid("missing geometry text rectangle"))?;
    let rect = [native_coordinate(&rect["left"],true)?,native_coordinate(&rect["top"],false)?,native_coordinate(&rect["right"],true)?,native_coordinate(&rect["bottom"],false)?];
    let mut sites = Vec::new();
    for site in geometry.get("connections").and_then(Value::as_array).ok_or_else(||invalid("missing connection sites"))? {
        sites.push((attr(site,"angle")?,native_coordinate(&site["x"],true)?,native_coordinate(&site["y"],false)?));
    }
    out.push_str(&guides(Some(&json!(native_guides)),"gdLst",None)?);
    out.push_str("<a:ahLst>");
    for handle in geometry.get("handles").and_then(Value::as_array).ok_or_else(||invalid("missing geometry handles"))? {
        let polar = string(handle,"kind","")=="polar"; let tag = if polar {"ahPolar"} else {"ahXY"};
        out.push_str(&format!("<a:{tag}"));
        for (key,target) in if polar {vec![("radiusGuide","gdRefR"),("angleGuide","gdRefAng"),("minRadius","minR"),("maxRadius","maxR"),("minAngle","minAng"),("maxAngle","maxAng")]} else {vec![("xGuide","gdRefX"),("yGuide","gdRefY"),("minX","minX"),("maxX","maxX"),("minY","minY"),("maxY","maxY")]} {
            if let Some(value) = handle.get(key) {out.push_str(&format!(" {target}=\"{}\"",scalar(value)?));}
        }
        out.push_str(&format!("><a:pos x=\"{}\" y=\"{}\"/></a:{tag}>",attr(handle,"x")?,attr(handle,"y")?));
    }
    out.push_str("</a:ahLst><a:cxnLst>");
    for (angle,x,y) in sites {out.push_str(&format!("<a:cxn ang=\"{angle}\"><a:pos x=\"{x}\" y=\"{y}\"/></a:cxn>"));}
    out.push_str(&format!("</a:cxnLst><a:rect l=\"{}\" t=\"{}\" r=\"{}\" b=\"{}\"/><a:pathLst>",rect[0],rect[1],rect[2],rect[3]));
    let paths = geometry.get("paths").and_then(Value::as_array).filter(|v| !v.is_empty() && v.len()<=1024).ok_or_else(||invalid("invalid shape paths"))?;
    let mut count = 0usize;
    for path in paths {
        out.push_str("<a:path");
        let commands = path.get("commands").and_then(Value::as_array).ok_or_else(||invalid("invalid path commands"))?;
        count = count.saturating_add(commands.len()); if count>100000 { return Err(limit("too many path commands")); }
        let all_numeric = commands.iter().all(|c|c.get("values").and_then(Value::as_array).is_some_and(|v|v.iter().all(Value::is_number)));
        let numeric = all_numeric && (path.get("width").is_some() && path.get("height").is_some() || shape.office_shape_geometry.is_some());
        // A high-resolution local coordinate space preserves fractional SVG CSS
        // pixels. Native guide-backed paths retain their own coordinate space.
        let scale = if numeric {10000.0} else {1.0};
        for (key,target) in [("width","w"),("height","h")] { if let Some(value)=path.get(key) { let n=value.as_f64().filter(|v|v.is_finite() && *v>0.0).ok_or_else(||invalid("invalid path extent"))?; out.push_str(&format!(" {target}=\"{}\"",(n*scale).round() as i64)); } }
        if numeric {
            let frame = shape.office_shape_transform.as_ref().unwrap_or(&shape.geometry);
            if path.get("width").is_none() { out.push_str(&format!(" w=\"{}\"",(frame.width*scale).round() as i64)); }
            if path.get("height").is_none() { out.push_str(&format!(" h=\"{}\"",(frame.height*scale).round() as i64)); }
        }
        let fill = string(path,"fill","norm"); if !["none","norm","lighten","lightenLess","darken","darkenLess","evenodd"].contains(&fill) {return Err(invalid("invalid path fill"));}
        if fill=="evenodd" { return Err(invalid("even-odd paths require native contour preparation")); }
        out.push_str(&format!(" fill=\"{fill}\" stroke=\"{}\" extrusionOk=\"{}\">",u8::from(flag(path,"stroke",true)),u8::from(flag(path,"extrusion",true))));
        for command in commands {
            let kind=string(command,"kind",""); let values=command.get("values").and_then(Value::as_array).ok_or_else(||invalid("invalid path values"))?;
            let expected=match kind {"move"|"line"=>2,"cubic"=>6,"quadratic"|"arc"=>4,"close"=>0,_=>return Err(invalid("unknown path command"))};
            if values.len()!=expected {return Err(invalid("path command arity mismatch"));}
            let coord=|index:usize|->Result<String,String> { if numeric && !(kind=="arc" && index>=2) {scalar(&json!(values[index].as_f64().unwrap()*scale))} else {scalar(&values[index])} };
            if kind=="close" {out.push_str("<a:close/>");continue;}
            if kind=="arc" {out.push_str(&format!("<a:arcTo wR=\"{}\" hR=\"{}\" stAng=\"{}\" swAng=\"{}\"/>",coord(0)?,coord(1)?,coord(2)?,coord(3)?));continue;}
            let tag=match kind {"move"=>"moveTo","line"=>"lnTo","quadratic"=>"quadBezTo",_=>"cubicBezTo"};
            out.push_str(&format!("<a:{tag}>"));for index in (0..values.len()).step_by(2) {out.push_str(&format!("<a:pt x=\"{}\" y=\"{}\"/>",coord(index)?,coord(index+1)?));} out.push_str(&format!("</a:{tag}>"));
        } out.push_str("</a:path>");
    }out.push_str("</a:pathLst></a:custGeom>");Ok(out)
}
fn marker(value: &Value,tag: &str) -> Result<String,String> {
    let row=value.get("row").and_then(Value::as_u64).filter(|v|*v<=1048575).ok_or_else(||invalid("invalid shape anchor row"))?;
    let column=value.get("column").and_then(Value::as_u64).filter(|v|*v<=16383).ok_or_else(||invalid("invalid shape anchor column"))?;
    Ok(format!("<xdr:{tag}><xdr:col>{column}</xdr:col><xdr:colOff>{}</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>{}</xdr:rowOff></xdr:{tag}>",emu(number(value,"columnOffset",0.0)?)?,emu(number(value,"rowOffset",0.0)?)?))
}
pub fn anchor(shape: &Shape,body: &str,frame: &Affine) -> Result<String,String> {
    let m=&frame.matrix;let width=frame.width*m.a.hypot(m.b);let height=frame.height*m.c.hypot(m.d);
    let left=m.a*frame.width/2.0+m.c*frame.height/2.0+m.e-width/2.0;
    let top=m.b*frame.width/2.0+m.d*frame.height/2.0+m.f-height/2.0;
    let placement=shape.placement.as_ref().unwrap_or(&Value::Null);
    let (tag,start)=match string(placement,"kind","none") {
        "both"=>("twoCellAnchor",format!("{}{}",marker(&placement["from"],"from")?,marker(&placement["to"],"to")?)),
        "position"=>("oneCellAnchor",format!("{}<xdr:ext cx=\"{}\" cy=\"{}\"/>",marker(&placement["from"],"from")?,emu(width)?,emu(height)?)),
        "none"=>("absoluteAnchor",format!("<xdr:pos x=\"{}\" y=\"{}\"/><xdr:ext cx=\"{}\" cy=\"{}\"/>",emu(left)?,emu(top)?,emu(width)?,emu(height)?)),
        _=>return Err(invalid("unknown shape anchor kind")),
    };
    Ok(format!("<xdr:{tag} xmlns:xdr=\"{DRAWING_NS}\" xmlns:a=\"{MAIN_NS}\" xmlns:r=\"{REL_NS}\">{start}{body}<xdr:clientData/></xdr:{tag}>"))
}
