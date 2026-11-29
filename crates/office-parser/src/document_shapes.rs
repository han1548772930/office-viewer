//! Native shape preparation before the one Duke parse. Actual WPS/WPG content
//! is verified first; its replacement is a real reference atom, not author text.
use std::collections::{BTreeMap,BTreeSet};
use std::io::{BufReader,Cursor,Read,Write};
use serde_json::{Value,json};
use zip::{ZipArchive,ZipWriter,write::FileOptions};
use office_io_common::{document_shape as contract,document_custom_xml as opc,sheet_shape as shapes,conditional_format_xml::{self as xml,Element}};
use duke_pages::{DocModel,StructuredDocument,DocumentBlock,BlockDetails};
use crate::document_story_source::{SourceAddress,stories,collect};
#[derive(Default)]
pub(crate) struct Restoration {pub sanitized_package:Option<Vec<u8>>,pub shapes:Vec<Value>,pub drawing_state:Option<Value>,pub retained_native:Vec<Value>,pub warnings:Vec<String>,pub markers:BTreeMap<String,Value>,fresh_count:usize,current_groups:Vec<Value>,current_roots:Vec<Value>}
fn invalid(message:&str)->String{format!("DOCUMENT_SHAPE_NATIVE_INVALID: {message}")}
fn read(archive:&mut ZipArchive<Cursor<&[u8]>>,path:&str,maximum:usize)->Result<Vec<u8>,String>{let file=archive.by_name(path).map_err(|e|invalid(&e.to_string()))?;if file.size()>maximum as u64{return Err("DOCUMENT_SHAPE_LIMIT: native part exceeds budget".into());}let mut bytes=Vec::new();file.take(maximum as u64+1).read_to_end(&mut bytes).map_err(|e|invalid(&e.to_string()))?;if bytes.len()>maximum{return Err("DOCUMENT_SHAPE_LIMIT: native part exceeds budget".into());}Ok(bytes)}
fn text(archive:&mut ZipArchive<Cursor<&[u8]>>,path:&str)->Result<String,String>{opc::decode_xml_text(&read(archive,path,16*1024*1024)?,16*1024*1024).map(|value|value.0)}
fn relations(archive:&mut ZipArchive<Cursor<&[u8]>>,part:&str)->Result<Vec<opc::CustomXmlRelationship>,String>{let name=opc::relationship_part(part);let exists=match archive.by_name(&name){Ok(_)=>true,Err(zip::result::ZipError::FileNotFound)=>false,Err(e)=>return Err(invalid(&e.to_string()))};if exists{opc::relationships(&text(archive,&name)?)}else{Ok(Vec::new())}}
fn resources(archive:&mut ZipArchive<Cursor<&[u8]>>,part:&str,drawing:&Element,relations:&[opc::CustomXmlRelationship])->Result<Vec<shapes::Resource>,String>{
    fn collect(node:&Element,ids:&mut BTreeSet<String>){for(name,value)in &node.attrs{if node.attribute_namespaces.get(name).is_some_and(|ns|ns==shapes::REL_NS||ns=="http://purl.oclc.org/ooxml/officeDocument/relationships"){ids.insert(value.clone());}}for child in &node.children{collect(child,ids);}}
    let mut used=BTreeSet::new();collect(drawing,&mut used);let mut result=Vec::new();let types=xml::parse(&text(archive,"[Content_Types].xml")?)?;
    for id in used{let relationship=relations.iter().find(|r|r.id==id).ok_or_else(||invalid("missing native shape relationship"))?;let kind=relationship.kind.rsplit('/').next().unwrap_or("");if !["image","hyperlink"].contains(&kind){return Err(invalid("shape dependency needs an additional typed adapter"));}
        if relationship.external{result.push(shapes::Resource{id,kind:kind.into(),target:Some(relationship.target.clone()),mime_type:None,data_base64:None});continue;}
        let path=opc::resolve_target(part,&relationship.target)?;let mime=types.children.iter().find(|n|n.name=="Override"&&n.attribute_ns("","PartName").is_some_and(|name|name.trim_start_matches('/')==path)).or_else(||types.children.iter().find(|n|n.name=="Default"&&n.attribute_ns("","Extension").is_some_and(|ext|path.rsplit('.').next().is_some_and(|value|value.eq_ignore_ascii_case(ext))))).and_then(|n|n.attribute_ns("","ContentType")).ok_or_else(||invalid("shape image has no MIME type"))?;
        let bytes=read(archive,&path,8*1024*1024)?;result.push(shapes::Resource{id,kind:kind.into(),target:None,mime_type:Some(mime.into()),data_base64:Some(opc::encode_resource(&bytes))});
    }Ok(result)
}
fn native_position(node:&Element,vertical:bool)->Result<Value,String>{
    let values=if vertical{["page","paragraph","line","margin","topMargin","bottomMargin","insideMargin","outsideMargin"]}else{["page","column","character","margin","insideMargin","outsideMargin","leftMargin","rightMargin"]};let basis=node.attribute_ns("","relativeFrom").and_then(|name|values.iter().position(|value|*value==name)).ok_or_else(||invalid("unknown native shape positioning basis"))?;let mut value=json!({"relativeFrom":basis});
    if let Some(align)=node.children.iter().find(|n|n.name=="align"){let choices=if vertical{vec!["bottom","center","inside","outside","top"]}else{vec!["center","inside","left","outside","right","both","distribute"]};let align=choices.iter().position(|name|*name==align.text).ok_or_else(||invalid("unknown native shape alignment"))?;value["align"]=json!(align);}else if let Some(offset)=node.children.iter().find(|n|n.name=="posOffset"){let offset=offset.text.parse::<f64>().ok().filter(|value|value.is_finite()&&value.abs()<=9525.0*100000.0).ok_or_else(||invalid("invalid shape offset"))?;value["posOffset"]=json!(offset/9525.0);}else if let Some(percent)=node.children.iter().find(|child|child.is(contract::WP14_NS,if vertical{"pctPosVOffset"}else{"pctPosHOffset"})){let(raw,scale)=percent.text.trim().strip_suffix('%').map(|raw|(raw,1.0)).unwrap_or((percent.text.trim(),1000.0));let percent=raw.parse::<f64>().ok().map(|value|value/scale).filter(|value|value.is_finite()&&value.abs()<=1000.0).ok_or_else(||invalid("invalid native shape percentage"))?;value["percent"]=json!(percent);}Ok(value)
}
fn to_xdr_shape(node:&Element,identity:Option<&Element>)->Result<Element,String>{
    let connector=node.children.iter().any(|n|n.name=="cNvCnPr"||n.name=="cNvCxnSpPr");let mut shape=Element::prefixed(shapes::DRAWING_NS,"xdr",if connector{"cxnSp"}else{"sp"});let mut nv=Element::prefixed(shapes::DRAWING_NS,"xdr",if connector{"nvCxnSpPr"}else{"nvSpPr"});
    let mut props=node.children.iter().find(|n|n.name=="cNvPr").or(identity).ok_or_else(||invalid("native Word shape has no identity"))?.clone();props.name="cNvPr".into();props.namespace=shapes::DRAWING_NS.into();props.qualified_name="xdr:cNvPr".into();nv.push(props);
    if let Some(props)=node.children.iter().find(|n|if connector{n.name=="cNvCnPr"||n.name=="cNvCxnSpPr"}else{n.name=="cNvSpPr"}){let mut props=props.clone();props.namespace=shapes::DRAWING_NS.into();props.name=if connector{"cNvCxnSpPr"}else{"cNvSpPr"}.into();props.qualified_name=format!("xdr:{}",props.name);nv.push(props);}shape.push(nv);
    let mut props=node.children.iter().find(|n|n.name=="spPr").ok_or_else(||invalid("native WPS shape has no properties"))?.clone();props.namespace=shapes::DRAWING_NS.into();props.qualified_name="xdr:spPr".into();shape.push(props);
    if let Some(body)=node.children.iter().find(|n|n.name=="txbx").and_then(|n|n.children.iter().find(|n|n.name=="txbxContent")){
        let mut tx=Element::prefixed(shapes::DRAWING_NS,"xdr","txBody");if let Some(props)=node.children.iter().find(|n|n.name=="bodyPr"){let mut props=props.clone();props.namespace=shapes::MAIN_NS.into();props.qualified_name="a:bodyPr".into();tx.push(props);}
        for paragraph in body.children.iter().filter(|n|n.name=="p"){
            let mut p=Element::prefixed(shapes::MAIN_NS,"a","p");for run in paragraph.children.iter().filter(|n|n.name=="r"){
                let mut r=Element::prefixed(shapes::MAIN_NS,"a","r");let mut props=Element::prefixed(shapes::MAIN_NS,"a","rPr");if let Some(style)=run.children.iter().find(|n|n.name=="rPr"){
                    for(key,target)in[("b","b"),("i","i")]{if let Some(flag)=style.children.iter().find(|n|n.name==key){props.set_attr(target,if flag.attribute_ns(contract::WORD_NS,"val").is_some_and(|v|v=="0"||v=="false"){"0"}else{"1"});}}
                    if let Some(size)=style.children.iter().find(|n|n.name=="sz").and_then(|n|n.attribute_ns(contract::WORD_NS,"val")).and_then(|s|s.parse::<f64>().ok()){props.set_attr("sz",(size*50.0).round().to_string());}
                    if let Some(font)=style.children.iter().find(|n|n.name=="rFonts").and_then(|n|n.attribute_ns(contract::WORD_NS,"ascii")){let mut latin=Element::prefixed(shapes::MAIN_NS,"a","latin");latin.set_attr("typeface",font);props.push(latin);}
                    if let Some(color)=style.children.iter().find(|n|n.name=="color").and_then(|n|n.attribute_ns(contract::WORD_NS,"val")){let mut fill=Element::prefixed(shapes::MAIN_NS,"a","solidFill");let mut rgb=Element::prefixed(shapes::MAIN_NS,"a","srgbClr");rgb.set_attr("val",color);fill.push(rgb);props.push(fill);}
                }r.push(props);for text in run.children.iter().filter(|n|n.name=="t"){let mut t=Element::prefixed(shapes::MAIN_NS,"a","t");t.set_text(&text.text);r.push(t);}p.push(r);
            }tx.push(p);
        }shape.push(tx);
    }Ok(shape)
}
fn to_xdr_group(node:&Element,identity:Option<&Element>)->Result<Element,String>{
    let mut group=Element::prefixed(shapes::DRAWING_NS,"xdr","grpSp");let mut nonvisual=Element::prefixed(shapes::DRAWING_NS,"xdr","nvGrpSpPr");
    let props=node.children.iter().find(|child|child.name=="cNvPr").or(identity).ok_or_else(||invalid("Word group has no native identity"))?;
    let mut props=props.clone();props.name="cNvPr".into();props.namespace=shapes::DRAWING_NS.into();props.qualified_name="xdr:cNvPr".into();nonvisual.push(props);nonvisual.push(Element::prefixed(shapes::DRAWING_NS,"xdr","cNvGrpSpPr"));group.push(nonvisual);
    let mut properties=node.children.iter().find(|child|child.name=="grpSpPr").ok_or_else(||invalid("Word group has no properties"))?.clone();properties.namespace=shapes::DRAWING_NS.into();properties.qualified_name="xdr:grpSpPr".into();group.push(properties);
    for child in &node.children{if child.is(contract::WPS_NS,"wsp"){group.push(to_xdr_shape(child,None)?);}else if child.namespace==contract::WPG_NS&&["wgp","grpSp"].contains(&child.name.as_str()){group.push(to_xdr_group(child,None)?);}else if !["cNvPr","cNvGrpSpPr","grpSpPr"].contains(&child.name.as_str()){return Err(invalid("Word group member requires another native drawing adapter"));}}
    Ok(group)
}
fn current_placement(drawing:&Element,part:&str,id:u32)->Result<Value,String>{
    let wp=drawing.children.iter().find(|node|node.namespace==contract::WP_NS&&["anchor","inline"].contains(&node.name.as_str())).ok_or_else(||invalid("shape has no native placement"))?;
    let mut placement=json!({"anchor":{"paragraphId":"pending-native-paragraph","runId":format!("office-shape-run-{part}-{id}")},"wrappingStyle":"inline"});
    if wp.name=="anchor"{placement["wrappingStyle"]=json!(if wp.children.iter().any(|node|node.name=="wrapSquare"){"wrapSquare"}else if wp.children.iter().any(|node|node.name=="wrapTopAndBottom"){"wrapTopAndBottom"}else if wp.attribute_ns("","behindDoc").is_some_and(|value|value=="1"||value=="true"){"behindText"}else{"inFrontOfText"});for(name,vertical)in[("positionH",false),("positionV",true)]{if let Some(node)=wp.children.iter().find(|node|node.name==name){placement[name]=native_position(node,vertical)?;}}}
    placement["distances"]=json!({});for(key,target)in[("distT","top"),("distB","bottom"),("distL","left"),("distR","right")]{placement["distances"][target]=json!(wp.attribute_ns("",key).and_then(|value|value.parse::<f64>().ok()).unwrap_or(0.0)/9525.0);}
    for(key,target,default)in[("allowOverlap","allowOverlap",true),("layoutInCell","layoutInCell",true),("locked","lockAnchor",false)]{placement[target]=json!(wp.attribute_ns("",key).map(|value|value=="1"||value=="true").unwrap_or(default));}
    if let Some(wrap)=wp.children.iter().find(|node|node.name=="wrapSquare"){placement["wrapSide"]=json!(match wrap.attribute_ns("","wrapText"){Some("left")=>"left",Some("right")=>"right",Some("largest")=>"largest",_=>"both"});}
    placement["layer"]=json!(wp.attribute_ns("","relativeHeight").and_then(|value|value.parse::<u32>().ok()).unwrap_or(0).min(1_000_000));Ok(placement)
}
fn current_group(drawing:&Element,part:&str,id:u32,resources:Vec<shapes::Resource>,previous:Option<&contract::GroupProjection>)->Result<shapes::native_groups::GroupRead,String>{
    let source=drawing.descendants("wgp").into_iter().find(|node|node.namespace==contract::WPG_NS).ok_or_else(||invalid("Word group has no real root"))?;
    let identity=drawing.descendants("docPr").into_iter().find(|node|node.namespace==contract::WP_NS).ok_or_else(||invalid("Word group has no drawing identity"))?;
    let mut anchor=Element::prefixed(shapes::DRAWING_NS,"xdr","absoluteAnchor");anchor.push(to_xdr_group(&source,Some(&identity))?);
    let mut ids=previous.map(|group|group.child_ids.iter().map(|(id,native_id)|(native_id.to_string(),id.clone())).collect::<BTreeMap<_,_>>()).unwrap_or_default();
    for native_id in shapes::native::anchor_ids(&anchor)?{ids.entry(native_id.to_string()).or_insert_with(||format!("office-shape-{part}-{native_id}"));}
    let mut decoded=shapes::native_groups::read(&anchor,"native-docs",resources.clone(),&ids,&format!("office-doc-{part}-{id}"))?;
    for shape in &mut decoded.shapes{
        shape.sheet_id=None;let native_id=ids.iter().find_map(|(native_id,shape_id)|(shape_id==&shape.id).then(||native_id.parse::<u32>().ok()).flatten()).ok_or_else(||invalid("missing Word group member native ID"))?;
        let mut placement=current_placement(drawing,part,native_id)?;placement["anchor"]["runId"]=json!(format!("office-shape-run-{part}-{native_id}"));shape.placement=Some(placement);
        let baseline=shapes::semantic(shape)?;if let Some(source)=shape.metadata.as_mut().and_then(|metadata|metadata.get_mut("officeShapeSource")){source["baseline"]=baseline;}
        if let Some(prior)=previous.and_then(|group|group.authors.iter().find(|author|author["id"].as_str()==Some(&shape.id))){shape.metadata.get_or_insert_with(||json!({}))["retainedShapeAuthors"]=json!([prior]);}
    }
    let root_id=decoded.root["id"].as_str().ok_or_else(||invalid("decoded group has no owner"))?.to_owned();
    let baseline=json!({"authors":decoded.shapes.iter().map(|shape|Ok((shape.id.clone(),contract::semantic(&serde_json::to_value(shape).map_err(|error|invalid(&error.to_string()))?)))).collect::<Result<BTreeMap<_,_>,String>>()?,"groups":decoded.groups.iter().map(|group|{let mut group=group.clone();let key=group["id"].as_str().unwrap().to_owned();group.as_object_mut().unwrap().remove("metadata");group.as_object_mut().unwrap().remove("host");(key,group)}).collect::<BTreeMap<_,_>>()});
    let group_ids=decoded.groups.iter().filter_map(|group|Some((group["metadata"]["nativeGroupId"].as_u64()?.to_string(),group["id"].as_str()?.to_owned()))).collect::<BTreeMap<_,_>>();
    if let Some(group)=decoded.groups.iter_mut().find(|group|group["id"].as_str()==Some(&root_id)){group["metadata"]["officeDocumentGroupSource"]=json!({"version":1,"drawingXml":drawing.render(),"resources":resources,"baseline":baseline,"childIds":ids,"groupIds":group_ids});}
    Ok(decoded)
}
fn add_marker(output:&mut Restoration,author:Value)->Result<String,String>{
    if output.markers.len()>=shapes::MAX_SHAPES{return Err("DOCUMENT_SHAPE_LIMIT: too many native shapes".into());}
    if output.shapes.iter().any(|shape|shape["id"]==author["id"]){return Err(invalid("shape has multiple native owners"));}
    let token=format!("shape-{}",output.markers.len());output.shapes.push(author.clone());output.markers.insert(token.clone(),author);Ok(token)
}
fn marker_atom(token:&str)->Element{let mut atom=Element::prefixed(contract::WORD_NS,"w","t");atom.set_attr_ns(contract::SOURCE_NS,"osDocShape:shapeRef",token);atom.set_attr("xmlns:osDocShape",contract::SOURCE_NS);atom.set_text("\u{fffc}");atom}
fn supported_word_group(node:&Element)->bool{
    if node.namespace!=contract::WPG_NS||!["wgp","grpSp"].contains(&node.name.as_str()){return false;}
    node.children.iter().all(|child|child.is(contract::WPS_NS,"wsp")||child.namespace==contract::WPG_NS&&match child.name.as_str(){"wgp"|"grpSp"=>supported_word_group(child),"cNvPr"|"cNvGrpSpPr"=>true,"grpSpPr"=>child.children.iter().all(|property|shapes::native::main(property,"xfrm")),_=>false})
}
fn current_author(drawing:&Element,part:&str,id:u32,resources:Vec<shapes::Resource>,previous:Option<&Value>)->Result<Value,String>{
    let wps=drawing.descendants("wsp").into_iter().find(|n|n.namespace==contract::WPS_NS).ok_or_else(||invalid("native group needs its full normalization adapter"))?;
    let wp=drawing.children.iter().find(|n|n.namespace==contract::WP_NS&&["anchor","inline"].contains(&n.name.as_str())).ok_or_else(||invalid("shape has no native placement"))?;
    let mut anchor=Element::prefixed(shapes::DRAWING_NS,"xdr","absoluteAnchor");let mut pos=Element::prefixed(shapes::DRAWING_NS,"xdr","pos");pos.set_attr("x","0");pos.set_attr("y","0");anchor.push(pos);
    let extent=wp.children.iter().find(|n|n.name=="extent").ok_or_else(||invalid("shape has no native extent"))?;let mut ext=extent.clone();ext.namespace=shapes::DRAWING_NS.into();ext.qualified_name="xdr:ext".into();anchor.push(ext);let identity=wp.children.iter().find(|node|node.is(contract::WP_NS,"docPr")).ok_or_else(||invalid("Word shape has no drawing identity"))?;anchor.push(to_xdr_shape(&wps,Some(identity))?);
    let mut shape=shapes::native::read(&anchor,"native-docs",resources,&BTreeMap::new())?;shape.sheet_id=None;shape.id=previous.and_then(|p|p.get("id")).and_then(Value::as_str).map(str::to_owned).unwrap_or_else(||format!("office-shape-{part}-{id}"));
    let mut value=serde_json::to_value(&shape).map_err(|e|invalid(&e.to_string()))?;
    let mut placement=json!({"anchor":{"paragraphId":"pending-native-paragraph","runId":format!("office-shape-run-{part}-{id}")},"wrappingStyle":"inline"});
    if wp.name=="anchor"{
        placement["wrappingStyle"]=json!(if wp.children.iter().any(|n|n.name=="wrapSquare"){"wrapSquare"}else if wp.children.iter().any(|n|n.name=="wrapTopAndBottom"){"wrapTopAndBottom"}else if wp.attribute_ns("","behindDoc").is_some_and(|v|v=="1"||v=="true"){"behindText"}else{"inFrontOfText"});
        for(name,target,vertical)in[("positionH","positionH",false),("positionV","positionV",true)]{if let Some(node)=wp.children.iter().find(|n|n.name==name){placement[target]=native_position(node,vertical)?;}}
    }
    placement["distances"]=json!({});for(key,target)in[("distT","top"),("distB","bottom"),("distL","left"),("distR","right")]{placement["distances"][target]=json!(wp.attribute_ns("",key).and_then(|s|s.parse::<f64>().ok()).unwrap_or(0.0)/9525.0);}
    placement["layer"]=json!(wp.attribute_ns("","relativeHeight").and_then(|s|s.parse::<u32>().ok()).unwrap_or(0).min(1_000_000));value["placement"]=placement;
    value["metadata"].as_object_mut().unwrap().remove("officeShapeSource");
    let baseline=contract::semantic(&value);
    value["metadata"]["officeDocumentShapeSource"]=json!({"version":1,"partName":part,"nativeId":id,"drawingXml":drawing.render(),"resources":shape.metadata.as_ref().and_then(|m|m.get("officeShapeSource")).and_then(|m|m.get("resources")).cloned().unwrap_or_else(||json!([])),"baseline":baseline,"unresolved":shape.metadata.as_ref().and_then(|m|m.get("officeShapeSource")).and_then(|m|m.get("unresolved")).cloned().unwrap_or_else(||json!([]))});
    if let Some(previous)=previous{value["metadata"]["retainedShapeAuthors"]=json!([previous]);}Ok(value)
}
pub(crate) fn prepare(bytes:&[u8])->Result<Restoration,String>{
    let mut archive=ZipArchive::new(Cursor::new(bytes)).map_err(|e|invalid(&e.to_string()))?;
    let root=opc::relationships(&text(&mut archive,"_rels/.rels")?)?;let main=root.iter().find(|r|opc::relationship_is(&r.kind,"officeDocument")&&!r.external).ok_or_else(||invalid("missing document part"))?;let main=opc::resolve_target("",&main.target)?;
    let main_relations=relations(&mut archive,&main)?;let mut parts=BTreeSet::from([main.clone()]);let mut saved=None;let mut theme=None;
    for relation in &main_relations{if relation.external{continue;}let target=opc::resolve_target(&main,&relation.target)?;
        if ["header","footer","footnotes","endnotes"].iter().any(|kind|opc::relationship_is(&relation.kind,kind)){parts.insert(target.clone());}
        if opc::relationship_is(&relation.kind,"theme"){if theme.replace(xml::parse(&text(&mut archive,&target)?)?.fingerprint()).is_some(){return Err(invalid("multiple native themes"));}}
        if opc::relationship_is(&relation.kind,"customXml"){
            let mut file=archive.by_name(&target).map_err(|e|invalid(&e.to_string()))?;let mut prefix=[0u8;4096];let length=file.read(&mut prefix).map_err(|e|invalid(&e.to_string()))?;
            if target!=contract::SOURCE_PART&&!String::from_utf8_lossy(&prefix[..length]).contains(contract::SOURCE_NS){continue;}
            drop(file);let source=contract::Source::from_xml(&opc::decode_xml_text(&read(&mut archive,&target,shapes::MAX_BYTES)?,shapes::MAX_BYTES)?.0)?;if saved.replace(source).is_some(){return Err(invalid("duplicate document shape sources"));}
        }
    }
    let mut restoration=Restoration::default();let mut replacements=BTreeMap::new();
    for part in parts{
        let file=archive.by_name(&part).map_err(|e|invalid(&e.to_string()))?;
        if file.size()>512*1024*1024{return Err("DOCUMENT_SHAPE_LIMIT: native story scan exceeds 512 MiB".into());}
        let selected=xml::extract(BufReader::new(file),xml::XmlSelectionLimits::default(),|_,node|Ok(node.is(contract::WORD_NS,"drawing")))?;
        if !selected.fragments.iter().any(|node|node.descendants("wsp").iter().any(|n|n.namespace==contract::WPS_NS)){continue;}
        let source=text(&mut archive,&part)?;
        if !source.contains(contract::WPS_NS)&&!source.contains(contract::WPG_NS){continue;}
        let mut root=xml::parse(&source)?;let part_relations=relations(&mut archive,&part)?;
        let mut bookmark_counts=BTreeMap::<String,usize>::new();for node in root.descendants("bookmarkStart"){if let Some(name)=node.attribute_ns(contract::WORD_NS,"name"){*bookmark_counts.entry(name.into()).or_default()+=1;}}
        let mut bookmark_tokens=BTreeMap::<String,String>::new();
        fn walk(node:&mut Element,part:&str,archive:&mut ZipArchive<Cursor<&[u8]>>,relations:&[opc::CustomXmlRelationship],saved:Option<&contract::Source>,theme:Option<&String>,output:&mut Restoration,bookmark_counts:&BTreeMap<String,usize>,bookmark_tokens:&mut BTreeMap<String,String>)->Result<bool,String>{
            if node.is(contract::WORD_NS,"drawing")&&node.descendants("wsp").iter().any(|n|n.namespace==contract::WPS_NS){
                let identity=node.descendants("docPr").into_iter().find(|n|n.namespace==contract::WP_NS).ok_or_else(||invalid("shape is missing native docPr"))?;
                let id=identity.attribute_ns("","id").and_then(|s|s.parse::<u32>().ok()).ok_or_else(||invalid("invalid native docPr ID"))?;
                let resources=self::resources(archive,part,node,relations)?;let prior=saved.and_then(|s|s.projections.iter().find(|p|p.part_name==part&&p.native_id==id));
                let fresh=prior.is_some_and(|p|shapes::fingerprint(node,&resources).is_ok_and(|fingerprint|fingerprint==p.fingerprint)
                    &&p.theme_fingerprint.as_ref().is_none_or(|expected|Some(expected)==theme));
                if fresh{output.fresh_count+=1;}
                if !fresh&&node.descendants("wgp").iter().any(|n|n.namespace==contract::WPG_NS){
                    let previous=saved.and_then(|source|source.groups.iter().find(|group|group.part_name==part&&group.native_id==id));
                    let group_fresh=previous.is_some_and(|group|shapes::fingerprint(node,&resources).is_ok_and(|fingerprint|fingerprint==group.fingerprint)&&group.theme_fingerprint.as_ref().is_none_or(|expected|Some(expected)==theme));
                    let group=node.descendants("wgp").into_iter().find(|group|group.namespace==contract::WPG_NS).unwrap();
                    let(authors,groups,roots)=if group_fresh{let previous=previous.unwrap();output.fresh_count+=previous.authors.len();(previous.authors.clone(),previous.state["groups"].as_array().cloned().ok_or_else(||invalid("invalid native group source graph"))?,previous.state["rootOrder"].as_array().cloned().ok_or_else(||invalid("invalid native group roots"))?)}
                        else if supported_word_group(&group){let decoded=current_group(node,part,id,resources,previous)?;(decoded.shapes.into_iter().map(|shape|serde_json::to_value(shape).map_err(|error|invalid(&error.to_string()))).collect::<Result<Vec<_>,_>>()?,decoded.groups,vec![decoded.root])}
                        else{output.retained_native.push(json!({"version":1,"partName":part,"nativeId":id,"drawingXml":node.render(),"resources":resources,"retainedAuthor":prior.map(|projection|&projection.author),"retainedGroup":previous.map(|group|&group.state)}));output.warnings.push(format!("DOCUMENT_SHAPE_NATIVE_GROUP_PENDING: {part}/{id}; current complete Word group/resources retained, old author not applied"));return Ok(false);};
                    output.current_groups.extend(groups);output.current_roots.extend(roots);
                    let use_bookmarks=previous.is_some_and(|group|authors.iter().all(|author|author["id"].as_str().and_then(|id|group.child_ids.get(id)).is_some_and(|native_id|bookmark_counts.get(&format!("_OfficeShapeRef{native_id}"))==Some(&1))));
                    let mut tokens=Vec::new();for author in authors{let native_id=previous.and_then(|group|author["id"].as_str().and_then(|id|group.child_ids.get(id))).copied();let token=add_marker(output,author)?;if use_bookmarks{bookmark_tokens.insert(format!("_OfficeShapeRef{}",native_id.unwrap()),token);}else{tokens.push(token);}}
                    let mut atom=Element::prefixed(contract::WORD_NS,"w","t");if !tokens.is_empty(){atom.set_attr_ns(contract::SOURCE_NS,"osDocShape:shapeRefs",serde_json::to_string(&tokens).map_err(|error|invalid(&error.to_string()))?);atom.set_attr("xmlns:osDocShape",contract::SOURCE_NS);atom.set_text("\u{fffc}".repeat(tokens.len()));}*node=atom;return Ok(true);
                }
                let author=if fresh{prior.unwrap().author.clone()}else{current_author(node,part,id,resources,prior.map(|p|&p.author))?};
                if !fresh&&prior.is_some(){output.warnings.push(format!("DOCUMENT_SHAPE_NATIVE_EDITS: {part}/{id}; current drawing takes precedence over previous author"));}
                output.current_roots.push(json!({"kind":"shape","id":author["id"]}));let token=add_marker(output,author)?;*node=marker_atom(&token);return Ok(true);
            }
            let mut changed=false;for child in &mut node.children{changed|=walk(child,part,archive,relations,saved,theme,output,bookmark_counts,bookmark_tokens)?;}Ok(changed)
        }
        if walk(&mut root,&part,&mut archive,&part_relations,saved.as_ref(),theme.as_ref(),&mut restoration,&bookmark_counts,&mut bookmark_tokens)?{
            let known=saved.as_ref().map(|source|source.groups.iter().filter(|group|group.part_name==part).flat_map(|group|group.child_ids.values()).map(|id|id.to_string()).collect::<BTreeSet<_>>()).unwrap_or_default();
            fn replace_bookmarks(node:&mut Element,tokens:&BTreeMap<String,String>,known:&BTreeSet<String>){
                if node.is(contract::WORD_NS,"bookmarkStart"){
                    if let Some(token)=node.attribute_ns(contract::WORD_NS,"name").and_then(|name|tokens.get(name)){let mut run=Element::prefixed(contract::WORD_NS,"w","r");run.push(marker_atom(token));*node=run;return;}
                    if node.attribute_ns(contract::WORD_NS,"id").is_some_and(|id|known.contains(id))&&node.attribute_ns(contract::WORD_NS,"name").is_some_and(|name|name.starts_with("_OfficeShapeRef")){*node=Element::prefixed(contract::WORD_NS,"w","r");return;}
                }else if node.is(contract::WORD_NS,"bookmarkEnd")&&node.attribute_ns(contract::WORD_NS,"id").is_some_and(|id|known.contains(id)){*node=Element::prefixed(contract::WORD_NS,"w","r");return;}
                for child in &mut node.children{replace_bookmarks(child,tokens,known);}
            }replace_bookmarks(&mut root,&bookmark_tokens,&known);replacements.insert(part,root.render().into_bytes());
        }
    }
    if replacements.is_empty(){return Ok(restoration);}
    if let Some(saved)=saved{let expected=saved.projections.len()+saved.groups.iter().map(|group|group.authors.len()).sum::<usize>();if restoration.fresh_count==expected&&restoration.shapes.len()==expected{restoration.drawing_state=saved.drawing_state;}else if saved.drawing_state.is_some(){restoration.warnings.push("DOCUMENT_SHAPE_NATIVE_GROUP_CHANGED: old drawing graph retained as source; current native shapes take precedence".into());}}
    if restoration.drawing_state.is_none()&&!restoration.current_groups.is_empty(){restoration.drawing_state=Some(json!({"version":1,"revision":0,"groups":restoration.current_groups,"rootOrder":restoration.current_roots}));}
    let mut writer=ZipWriter::new(Cursor::new(Vec::new()));let options=FileOptions::<()>::default().compression_method(zip::CompressionMethod::Deflated);let mut total=0usize;
    for index in 0..archive.len(){let mut file=archive.by_index(index).map_err(|e|invalid(&e.to_string()))?;if file.is_dir(){continue;}let name=file.name().map_err(|e|invalid(&e.to_string()))?.into_owned();let bytes=if let Some(bytes)=replacements.remove(&name){bytes}else{if file.size()>256*1024*1024{return Err("DOCUMENT_SHAPE_LIMIT: native package part exceeds budget".into());}let mut bytes=Vec::new();file.read_to_end(&mut bytes).map_err(|e|invalid(&e.to_string()))?;bytes};total=total.saturating_add(bytes.len());if total>256*1024*1024{return Err("DOCUMENT_SHAPE_LIMIT: sanitized package exceeds 256 MiB".into());}writer.start_file(name,options).map_err(|e|invalid(&e.to_string()))?;writer.write_all(&bytes).map_err(|e|invalid(&e.to_string()))?;}
    restoration.sanitized_package=Some(writer.finish().map_err(|e|invalid(&e.to_string()))?.into_inner());Ok(restoration)
}
fn slice_utf16(value:&str,start:usize,end:usize)->Option<String>{let values=value.encode_utf16().collect::<Vec<_>>();String::from_utf16(values.get(start..end)?).ok()}
pub(crate) fn restore_markers(document:&mut StructuredDocument,source:&DocModel,restoration:&Restoration)->Result<(),String>{
    if restoration.markers.is_empty(){return Ok(());}
    let paragraphs=stories(source).iter().flat_map(|story|collect(story).paragraphs).collect::<std::collections::HashMap<_,_>>();
    fn visit(blocks:&mut[DocumentBlock],note:Option<i64>,paragraphs:&std::collections::HashMap<SourceAddress,&duke_pages::ParagraphNode>,restoration:&Restoration)->Result<(),String>{
        for block in blocks{let note=block.note_id.or(note);if let Some(paragraph)=block.source_refs.iter().find_map(|r|paragraphs.get(&SourceAddress::from_ref(r,note))){
            if let Some(source)=paragraph.source_xml.as_deref().filter(|s|s.contains("shapeRef")){
                let root=crate::document_format_sidecar::parse_xml(source)?;let mut markers=Vec::<(usize,String)>::new();let mut offset=0usize;
                fn walk(node:&crate::document_format_sidecar::Element,offset:&mut usize,markers:&mut Vec<(usize,String)>){if node.name=="t"{if let Some(id)=node.attribute("shapeRef"){markers.push((*offset,id.into()));}if let Some(ids)=node.attribute("shapeRefs").and_then(|value|serde_json::from_str::<Vec<String>>(value).ok()){for(index,id)in ids.into_iter().enumerate(){markers.push((*offset+index,id));}}*offset+=node.text.encode_utf16().count();}else if ["tab","br","cr"].contains(&node.name.as_str()){*offset+=1;}else{for child in &node.children{walk(child,offset,markers);}}}
                walk(&root,&mut offset,&mut markers);let mut details=block.details.to_json_value();let mut result=Vec::new();let mut position=0usize;
                for inline in details.get("inlines").and_then(Value::as_array).into_iter().flatten(){if !matches!(inline["type"].as_str(),Some("text"|"form_field")){result.push(inline.clone());continue;}let text=inline["text"].as_str().unwrap_or("");let start=inline["start"].as_u64().map(|v|v as usize).unwrap_or(position);let end=start+text.encode_utf16().count();let mut boundaries=vec![start,end];for(offset,_)in &markers{if *offset>=start&&*offset<end{boundaries.push(*offset);boundaries.push(*offset+1);}}boundaries.sort_unstable();boundaries.dedup();for pair in boundaries.windows(2){let mut item=inline.clone();item["text"]=json!(slice_utf16(text,pair[0]-start,pair[1]-start).ok_or_else(||invalid("shape marker splits a surrogate"))?);item["start"]=json!(pair[0]);item["end"]=json!(pair[1]);if let Some((_,token))=markers.iter().find(|(offset,_)|*offset==pair[0]&&pair[1]==pair[0]+1){let author=restoration.markers.get(token).ok_or_else(||invalid("unknown parser shape marker"))?;item["documentShapeRef"]=json!({"version":1,"shapeId":author["id"],"runId":author["placement"]["anchor"]["runId"]});}result.push(item);}position=end;}
                details["inlines"]=json!(result);block.details=BlockDetails::Raw(details);
            }
        }visit(&mut block.children,note,paragraphs,restoration)?;}Ok(())
    }visit(&mut document.blocks,None,&paragraphs,restoration)
}
