//! Native shape groups share one affine decoder in the Sheets and Docs hosts.
//! Only actual shapes/connectors enter this adapter. Other drawing types keep
//! their complete native owner until their corresponding typed adapter runs.
use super::*;
use super::native::{child,drawing,main};
use std::collections::BTreeSet;

pub struct GroupRead { pub shapes:Vec<Shape>,pub groups:Vec<Value>,pub root:Value }
fn identity()->Matrix{Matrix{a:1.0,b:0.0,c:0.0,d:1.0,e:0.0,f:0.0}}
pub fn multiply(left:&Matrix,right:&Matrix)->Matrix{Matrix{a:left.a*right.a+left.c*right.b,b:left.b*right.a+left.d*right.b,c:left.a*right.c+left.c*right.d,d:left.b*right.c+left.d*right.d,e:left.a*right.e+left.c*right.f+left.e,f:left.b*right.e+left.d*right.f+left.f}}
fn number(node:&Element,key:&str,default:f64)->Result<f64,String>{node.attribute_ns("",key).map(|value|value.parse::<f64>().ok().filter(|v|v.is_finite()&&v.abs()<=1e16).ok_or_else(||invalid("invalid native group coordinate"))).transpose().map(|value|value.unwrap_or(default))}
fn vector(node:&Element,name:&str,x:&str,y:&str)->Result<(f64,f64),String>{let value=child(node,name).ok_or_else(||invalid("native group transform is incomplete"))?;Ok((number(value,x,0.0)?/9525.0,number(value,y,0.0)?/9525.0))}
fn transform(group:&Element)->Result<(Matrix,Affine),String>{
    let properties=child(group,"grpSpPr").ok_or_else(||invalid("native group has no properties"))?;
    if properties.children.iter().any(|node|!main(node,"xfrm")){return Err(invalid("native group properties require an additional typed adapter"));}
    let node=child(properties,"xfrm").ok_or_else(||invalid("native group has no transform"))?;
    let(x,y)=vector(node,"off","x","y")?;let(w,h)=vector(node,"ext","cx","cy")?;let(cx,cy)=vector(node,"chOff","x","y")?;let(cw,ch)=vector(node,"chExt","cx","cy")?;
    if [w,h,cw,ch].iter().any(|v|*v<=0.0){return Err(invalid("native group has a nonpositive coordinate basis"));}
    let(sin,cos)=(number(node,"rot",0.0)?/60000.0).to_radians().sin_cos();
    let sx=if node.attribute_ns("","flipH").is_some_and(|v|v=="1"||v=="true"){-1.0}else{1.0};
    let sy=if node.attribute_ns("","flipV").is_some_and(|v|v=="1"||v=="true"){-1.0}else{1.0};
    let(a,b,c,d)=(cos*sx,sin*sx,-sin*sy,cos*sy);
    let frame=Affine{width:w,height:h,matrix:Matrix{a,b,c,d,e:x+w/2.0-a*w/2.0-c*h/2.0,f:y+h/2.0-b*w/2.0-d*h/2.0}};
    frame.validate()?;
    let map=multiply(&frame.matrix,&Matrix{a:w/cw,b:0.0,c:0.0,d:h/ch,e:-cx*w/cw,f:-cy*h/ch});
    Ok((map,frame))
}
pub fn supported(group:&Element)->bool{
    drawing(group,"grpSp")&&group.children.iter().all(|node|drawing(node,"nvGrpSpPr")||drawing(node,"grpSpPr")||drawing(node,"sp")||drawing(node,"cxnSp")||drawing(node,"grpSp")&&supported(node))
        &&child(group,"grpSpPr").is_some_and(|properties|properties.children.iter().all(|node|main(node,"xfrm")))
}
pub fn read(anchor:&Element,sheet_id:&str,resources:Vec<Resource>,ids:&BTreeMap<String,String>,prefix:&str)->Result<GroupRead,String>{
    let group=anchor.children.iter().find(|node|drawing(node,"grpSp")).ok_or_else(||invalid("missing native shape group"))?;
    if !supported(group){return Err(invalid("native group includes drawing types requiring another typed adapter"));}
    let mut result=GroupRead{shapes:Vec::new(),groups:Vec::new(),root:Value::Null};let mut seen=BTreeSet::new();
    fn visit(group:&Element,parent:&Matrix,sheet_id:&str,resources:&[Resource],ids:&BTreeMap<String,String>,prefix:&str,seen:&mut BTreeSet<u32>,bytes:&mut usize,out:&mut GroupRead)->Result<Value,String>{
        let nv=child(group,"nvGrpSpPr").and_then(|node|child(node,"cNvPr")).ok_or_else(||invalid("native group has no identity"))?;
        let native_id=nv.attribute_ns("","id").and_then(|value|value.parse::<u32>().ok()).filter(|id|*id>0).ok_or_else(||invalid("invalid native group identity"))?;
        if !seen.insert(native_id)||seen.len()>MAX_SHAPES{return Err(invalid("duplicate or excessive native group identity"));}
        let id=format!("{prefix}-group-{native_id}");let(map,mut frame)=transform(group)?;frame.matrix=multiply(parent,&frame.matrix);frame.validate()?;let world=multiply(parent,&map);let mut members=Vec::new();
        for node in &group.children{
            if drawing(node,"grpSp"){members.push(visit(node,&world,sheet_id,resources,ids,prefix,seen,bytes,out)?);continue;}
            if !drawing(node,"sp")&&!drawing(node,"cxnSp"){continue;}
            let mut holder=Element::prefixed(DRAWING_NS,"xdr","absoluteAnchor");holder.push(node.clone());
            let native_id=native::native_id(&holder)?;if !seen.insert(native_id)||seen.len()>MAX_SHAPES{return Err(invalid("duplicate or excessive native group child identity"));}
            fn references(node:&Element,out:&mut BTreeSet<String>){for(name,value)in &node.attrs{if node.attribute_namespaces.get(name).is_some_and(|namespace|namespace==REL_NS){out.insert(value.clone());}}for child in &node.children{references(child,out);}}
            let mut used_resources=BTreeSet::new();references(node,&mut used_resources);
            let mut shape=native::read(&holder,sheet_id,resources.iter().filter(|resource|used_resources.contains(&resource.id)).cloned().collect(),ids)?;shape.geometry.matrix=multiply(&world,&shape.geometry.matrix);shape.geometry.validate()?;
            let m=&shape.geometry.matrix;let points=[(0.0,0.0),(shape.geometry.width,0.0),(0.0,shape.geometry.height),(shape.geometry.width,shape.geometry.height)].map(|(x,y)|(m.a*x+m.c*y+m.e,m.b*x+m.d*y+m.f));
            let left=points.iter().map(|p|p.0).fold(f64::INFINITY,f64::min);let top=points.iter().map(|p|p.1).fold(f64::INFINITY,f64::min);let right=points.iter().map(|p|p.0).fold(f64::NEG_INFINITY,f64::max);let bottom=points.iter().map(|p|p.1).fold(f64::NEG_INFINITY,f64::max);
            shape.placement=Some(json!({"kind":"none","left":left,"top":top,"width":(right-left).max(0.000001),"height":(bottom-top).max(0.000001)}));
            let baseline=semantic(&shape)?;
            if let Some(source)=shape.metadata.as_mut().and_then(|metadata|metadata.get_mut("officeShapeSource")){source["baseline"]=baseline;source["flattenedGroup"]=json!(true);}
            *bytes=bytes.saturating_add(serde_json::to_vec(&shape).map_err(|error|invalid(&error.to_string()))?.len());if *bytes>MAX_BYTES{return Err(limit("native group authors exceed 32 MiB"));}
            members.push(json!({"kind":"shape","id":shape.id}));out.shapes.push(shape);
        }
        if members.is_empty(){return Err(invalid("native group has no real shape members"));}
        out.groups.push(json!({"id":id,"members":members,"frame":frame,"metadata":{"nativeGroupName":nv.attribute_ns("","name"),"nativeGroupId":native_id}}));
        Ok(json!({"kind":"group","id":id}))
    }
    result.root=visit(group,&identity(),sheet_id,&resources,ids,prefix,&mut seen,&mut 0usize,&mut result)?;
    Ok(result)
}
