//! The actual DiagramML semantic graph; presentation objects never stand in
//! for its point/connection lists, properties, variables, or native programs.
use std::collections::{BTreeMap, BTreeSet};
use serde_json::{Map, Value, json};
use crate::{conditional_format_xml::{self as xml, Element}, sheet_shape::{self as shape, Resource}};
use super::smart_art_instructions::{self as program, Instruction, DIAGRAM_NS, DRAWING_NS, diagram, child, invalid, limit};

pub struct DataProjection {
    pub root: Element, pub resources: Vec<Resource>, pub unmapped: Vec<String>,
    pub point_ids: BTreeMap<String,String>, pub presentation_points: BTreeMap<String,String>,
    pub native_program: Instruction,
}
pub fn point_kind(value: &str) -> &str { match value { "doc"=>"document","node"=>"content","asst"=>"assistant","parTrans"=>"parentTransition","sibTrans"=>"siblingTransition","pres"=>"presentation",other=>other } }
fn native_kind(value: &str) -> &str { match value { "document"=>"doc","content"|"node"=>"node","assistant"=>"asst","parentTransition"=>"parTrans","siblingTransition"=>"sibTrans","presentation"=>"pres",other=>other } }
fn attr<'a>(node:&'a Element,key:&str,default:&'a str)->&'a str { node.attribute_ns("",key).unwrap_or(default) }
fn strings(node:&Element,exclude:&[&str])->Map<String,Value> {
    node.attrs.iter().filter(|(name,_)| !name.starts_with("xmlns") && !name.contains(':') && !exclude.contains(&name.as_str())).map(|(key,value)|(key.clone(),json!(value))).collect()
}
fn node_program<'a>(root:&'a Instruction,id:&str)->Option<&'a Instruction> {
    root.children.iter().find(|n|n.operation=="ptLst" && n.scope=="diagram")?.children.iter().find(|n|n.operation=="pt" && n.scope=="diagram" && n.attributes.get("modelId").is_some_and(|value|value==id))
}
fn synthetic(props:Option<&Element>,text:Option<&Element>,resources:&[Resource])->Result<shape::Shape,String> {
    let mut anchor=Element::prefixed(shape::DRAWING_NS,"xdr","absoluteAnchor");
    let mut object=xml::parse(&format!("<xdr:sp xmlns:xdr=\"{}\" xmlns:a=\"{DRAWING_NS}\"><xdr:nvSpPr><xdr:cNvPr id=\"1\" name=\"Diagram node\"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"952500\" cy=\"952500\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp>",shape::DRAWING_NS))?;
    if let Some(props)=props { let mut native=props.clone();native.name="spPr".into();native.qualified_name="xdr:spPr".into();native.namespace=shape::DRAWING_NS.into();
        if !native.children.iter().any(|n|shape::native::main(n,"xfrm")) { native.insert_before(|_|true,object.children[1].children[0].clone()); }
        object.replace_children(|n|shape::native::drawing(n,"spPr"),vec![native]); }
    if let Some(text)=text { let mut native=text.clone();native.name="txBody".into();native.qualified_name="xdr:txBody".into();native.namespace=shape::DRAWING_NS.into();object.push(native); }
    anchor.push(object);shape::native::read(&anchor,"diagram",resources.to_vec(),&BTreeMap::new())
}
pub fn read_text(text:&Element,resources:&[Resource])->Result<Value,String> {
    Ok(synthetic(None,Some(text),resources)?.shape_data.and_then(|data|data.get("text").cloned()).unwrap_or_else(||json!({"text":""})))
}
fn number(node:&Element,key:&str)->Result<u64,String> { attr(node,key,"0").parse::<u64>().ok().filter(|n|*n<=1000000).ok_or_else(||invalid("connection order is invalid")) }
/// Read the current native semantic tree. Full point programs retain native
/// extensions and rich text that have no direct field in the editable DTO.
pub fn read(root:&Element,instruction:&Instruction,resources:&[Resource])->Result<Value,String> {
    if !diagram(root,"dataModel") { return Err(invalid("diagram data part has an invalid root")); }
    let list=child(root,"ptLst").ok_or_else(||invalid("diagram data is missing ptLst"))?;
    let mut points=Map::new();let mut point_order=Vec::new();let mut nodes=Map::new();let mut document_ids=BTreeSet::new();
    for point in list.children.iter().filter(|n|diagram(n,"pt")) {
        let id=attr(point,"modelId","");if id.is_empty()||id.len()>4096||points.contains_key(id) { return Err(invalid("duplicate/missing diagram point identity")); }
        if point_order.len()>=shape::MAX_SHAPES { return Err(limit("diagram points exceed 10000")); }
        let kind=point_kind(attr(point,"type","node"));let props=child(point,"prSet");
        let text=child(point,"t").map(|node|read_text(node,resources)).transpose()?;
        let mut value=json!({"id":id,"kind":kind,"properties":props.map(|n|strings(n,&[])).unwrap_or_default()});
        if let Some(text)=&text { value["text"]=text.clone(); }
        if let Some(connection)=point.attribute_ns("","cxnId") { value["connectionId"]=json!(connection); }
        let native_program=node_program(instruction,id).cloned().unwrap_or_else(||program::from_element(point));value["program"]=program::value(&native_program)?;
        if let Some(vars)=props.and_then(|n|child(n,"presLayoutVars")) { let mut order=Vec::new();let mut variables=Map::new();
            for variable in &vars.children { if variable.namespace!=DIAGRAM_NS && variable.namespace!=program::STRICT_DIAGRAM_NS { continue; }
                if variables.contains_key(&variable.name) { return Err(invalid("duplicate diagram layout variable")); }
                order.push(variable.name.clone());variables.insert(variable.name.clone(),Value::Object(strings(variable,&[]))); }
            value["layoutVariableOrder"]=json!(order);value["layoutVariables"]=Value::Object(variables);
        }
        if let Some(props)=child(point,"spPr") { value["data"]=synthetic(Some(props),None,resources)?.shape_data.unwrap_or_else(||json!({"version":1})); }
        if kind=="document" { document_ids.insert(id.to_owned()); }
        if kind=="content"||kind=="assistant" { nodes.insert(id.into(),json!({"id":id,"childIds":[],"role":if kind=="assistant"{"assistant"}else{"node"},"text":text.unwrap_or_else(||json!({"text":""}))})); }
        point_order.push(id.to_owned());points.insert(id.into(),value);
    }
    let mut connections=Map::new();let mut connection_order=Vec::new();let mut parents=BTreeMap::<String,(String,u64,u64)>::new();
    if let Some(list)=child(root,"cxnLst") { for connection in list.children.iter().filter(|n|diagram(n,"cxn")) {
        let id=attr(connection,"modelId","");let source=attr(connection,"srcId","");let target=attr(connection,"destId","");
        if id.is_empty()||points.contains_key(id)||connections.contains_key(id)||!points.contains_key(source)||!points.contains_key(target) { return Err(invalid("diagram connection has invalid identities/endpoints")); }
        if connection_order.len()>=shape::MAX_SHAPES { return Err(limit("diagram connections exceed 10000")); }
        let kind=attr(connection,"type","parOf");let source_order=number(connection,"srcOrd")?;let target_order=number(connection,"destOrd")?;
        let mut value=json!({"id":id,"kind":kind,"sourceId":source,"targetId":target,"sourceOrder":source_order,"targetOrder":target_order,"properties":strings(connection,&["modelId","type","srcId","destId","srcOrd","destOrd","presId"])});
        if let Some(presentation)=connection.attribute_ns("","presId") { value["presentationId"]=json!(presentation); }
        if kind=="parOf" && nodes.contains_key(target) && (nodes.contains_key(source)||document_ids.contains(source)) {
            if parents.insert(target.into(),(source.into(),source_order,target_order)).is_some() { return Err(invalid("logical diagram node has more than one parent")); }
        }
        connection_order.push(id.to_owned());connections.insert(id.into(),value);
    }}
    let mut child_lists=BTreeMap::<String,Vec<(u64,u64,String)>>::new();let mut roots=Vec::new();
    for id in nodes.keys() { if let Some((parent,source_order,target_order))=parents.get(id) {
        if nodes.contains_key(parent) { child_lists.entry(parent.clone()).or_default().push((*source_order,*target_order,id.clone())); }
        else { roots.push((*source_order,*target_order,id.clone())); }
    }else{roots.push((1000000,0,id.clone()));} }
    for(id,list)in child_lists.iter_mut(){list.sort();nodes.get_mut(id).unwrap()["childIds"]=json!(list.iter().map(|(_,_,id)|id).collect::<Vec<_>>());for(_,_,child)in list.iter(){nodes.get_mut(child).unwrap()["parentId"]=json!(id);}}
    roots.sort();
    fn visit(id:&str,nodes:&Map<String,Value>,seen:&mut BTreeSet<String>,depth:usize)->Result<(),String>{if depth>64||!seen.insert(id.into()){return Err(invalid("logical diagram tree has a cycle or exceeds depth 64"));}for child in nodes[id]["childIds"].as_array().unwrap(){visit(child.as_str().unwrap(),nodes,seen,depth+1)?;}Ok(())}
    let mut seen=BTreeSet::new();for(_,_,id)in &roots{visit(id,&nodes,&mut seen,0)?;}if seen.len()!=nodes.len(){return Err(invalid("logical diagram graph contains an unrooted cycle"));}
    Ok(json!({"rootNodeIds":roots.into_iter().map(|(_,_,id)|id).collect::<Vec<_>>(),"nodes":nodes,"topology":{"pointOrder":point_order,"points":points,"connectionOrder":connection_order,"connections":connections}}))
}
fn raw_fragment(source:&str)->Result<Element,String>{let root=xml::parse(&format!("<root xmlns:a=\"{DRAWING_NS}\" xmlns:xdr=\"{}\" xmlns:r=\"{}\">{source}</root>",shape::DRAWING_NS,shape::REL_NS))?;if root.children.len()!=1{return Err(invalid("native fragment has an invalid root count"));}Ok(root.detached_child(&root.children[0]))}
fn append_resources(node:&mut Element,mut generated:Vec<Resource>,resources:&mut Vec<Resource>){let mut mapping=BTreeMap::new();let mut counter=resources.len();for resource in &mut generated{let next=loop{counter+=1;let candidate=format!("rIdSmartArtGenerated{counter}");if !resources.iter().any(|r|r.id==candidate)&&!mapping.values().any(|id|id==&candidate){break candidate;}};mapping.insert(resource.id.clone(),next.clone());resource.id=next;}
    fn update(node:&mut Element,mapping:&BTreeMap<String,String>){let keys=node.attribute_namespaces.iter().filter(|(_,ns)|ns.as_str()==shape::REL_NS||ns.as_str()=="http://purl.oclc.org/ooxml/officeDocument/relationships").map(|(key,_)|key.clone()).collect::<Vec<_>>();for key in keys{if let Some(value)=node.attrs.get_mut(&key){if let Some(next)=mapping.get(value){*value=next.clone();}}}for child in &mut node.children{update(child,mapping);}}
    update(node,&mapping);resources.extend(generated);
}
fn native_text(value:&Value,resources:&mut Vec<Resource>,unmapped:&mut Vec<String>)->Result<Element,String>{let mut generated=Vec::new();let mut node=raw_fragment(&shape::paint::text(Some(value),&mut generated,unmapped)?)?;append_resources(&mut node,generated,resources);node.name="t".into();node.qualified_name="dgm:t".into();node.namespace=DIAGRAM_NS.into();Ok(node)}
fn set_properties(node:&mut Element,value:&Value)->Result<(),String>{if let Some(map)=value.as_object(){for(key,value)in map{let value=value.as_str().ok_or_else(||invalid("diagram property must be a string"))?;if key.contains(':')||key.starts_with("xmlns"){return Err(invalid("qualified diagram properties require the native program"));}node.set_attr(key,value);}}Ok(())}
fn ordered(value:&Value,key:&str,records:&Value)->Result<Vec<String>,String>{let values=value.get(key).and_then(Value::as_array).ok_or_else(||invalid("missing diagram order"))?;let map=records.as_object().ok_or_else(||invalid("missing diagram records"))?;let mut seen=BTreeSet::new();let mut out=Vec::new();for id in values{let id=id.as_str().ok_or_else(||invalid("invalid diagram order ID"))?;if !map.contains_key(id)||!seen.insert(id.to_owned()){return Err(invalid("duplicate/dangling diagram order"));}out.push(id.to_owned());}if out.len()!=map.len()||out.len()>shape::MAX_SHAPES{return Err(limit("diagram order/count is incomplete or too large"));}Ok(out)}
fn remap(node:&mut Element,ids:&BTreeMap<String,String>){for key in ["modelId","cxnId","srcId","destId","parTransId","sibTransId","presId","presAssocID"]{if let Some(old)=node.attribute_ns("",key){if let Some(next)=ids.get(old){let next=next.clone();node.set_attr(key,next);}}}for child in &mut node.children{remap(child,ids);}}
/// Write every current semantic node and edge. Native identities are allocated
/// as valid Office integers, while exact domain identities remain author data.
pub fn write(data:&Value,mut resources:Vec<Resource>)->Result<DataProjection,String>{
    let nodes=data.get("nodes").and_then(Value::as_object).ok_or_else(||invalid("missing SmartArt nodes"))?;
    let mut topology=data.get("topology").cloned().unwrap_or_else(||json!({"pointOrder":[],"points":{},"connectionOrder":[],"connections":{}}));
    let mut point_order=ordered(&topology,"pointOrder",&topology["points"])?;let mut connection_order=ordered(&topology,"connectionOrder",&topology["connections"])?;
    let mut points=topology["points"].as_object_mut().unwrap().clone();let mut connections=topology["connections"].as_object_mut().unwrap().clone();
    let mut used=points.keys().chain(connections.keys()).chain(nodes.keys()).cloned().collect::<BTreeSet<_>>();let mut counter=0usize;
    let mut unique=|prefix:&str|{loop{counter+=1;let id=format!("{prefix}-{counter}");if used.insert(id.clone()){break id;}}};
    let document=point_order.iter().find(|id|points[*id]["kind"]=="document").cloned().unwrap_or_else(||unique("document"));
    if !points.contains_key(&document){points.insert(document.clone(),json!({"id":document,"kind":"document","properties":{}}));point_order.insert(0,document.clone());}
    for(id,node)in nodes{if !points.contains_key(id){point_order.push(id.clone());points.insert(id.clone(),json!({"id":id,"properties":{}}));}let point=points.get_mut(id).unwrap();let kind=match node["role"].as_str(){Some("assistant")=>"assistant",Some("document")=>"document",Some("transition")=>if point["kind"]=="siblingTransition"{"siblingTransition"}else{"parentTransition"},_=>"content"};point["kind"]=json!(kind);point["text"]=node["text"].clone();}
    // Synchronize managed parOf edges without removing presentation/transition
    // edges, IDs, native properties or custom graph programs.
    let managed=connections.iter().filter(|(_,edge)|edge.get("kind").and_then(Value::as_str).unwrap_or("parOf")=="parOf"&&edge["targetId"].as_str().is_some_and(|id|nodes.contains_key(id))).map(|(id,edge)|(edge["targetId"].as_str().unwrap().to_owned(),id.clone())).collect::<BTreeMap<_,_>>();
    for(id,node)in nodes{let parent=node.get("parentId").and_then(Value::as_str).unwrap_or(&document);if parent!=document&&!nodes.contains_key(parent){return Err(invalid("SmartArt node parent does not exist"));}let siblings=if parent==document{&data["rootNodeIds"]}else{&nodes[parent]["childIds"]};let position=siblings.as_array().and_then(|a|a.iter().position(|v|v.as_str()==Some(id))).ok_or_else(||invalid("SmartArt node is missing from its parent's order"))?;
        let edge_id=managed.get(id).cloned().unwrap_or_else(||unique("parent-edge"));if !connections.contains_key(&edge_id){connection_order.push(edge_id.clone());connections.insert(edge_id.clone(),json!({"id":edge_id}));}let edge=connections.get_mut(&edge_id).unwrap();edge["kind"]=json!("parOf");edge["sourceId"]=json!(parent);edge["targetId"]=json!(id);edge["sourceOrder"]=json!(position);if edge.get("targetOrder").is_none(){edge["targetOrder"]=json!(0);}}
    let presentation=data.get("presentationShapes").and_then(Value::as_object).ok_or_else(||invalid("missing SmartArt presentation shapes"))?;let presentation_order=ordered(data,"presentationOrder",&data["presentationShapes"])?;
    let mut presentation_points=BTreeMap::new();
    for id in &presentation_order{let visual=&presentation[id];let point_id=visual.get("presentationPointId").and_then(Value::as_str).filter(|id|points.get(*id).is_some_and(|point|point["kind"]=="presentation")).map(str::to_owned).unwrap_or_else(||unique("presentation"));
        if !points.contains_key(&point_id){point_order.push(point_id.clone());points.insert(point_id.clone(),json!({"id":point_id,"kind":"presentation","properties":{"presName":visual.get("name").and_then(Value::as_str).unwrap_or(id),"presStyleLbl":"node0"}}));}
        let bindings=visual.get("textBindings").and_then(Value::as_array).cloned().unwrap_or_else(||visual["dataNodeIds"].as_array().map(|ids|ids.iter().enumerate().map(|(index,id)|json!({"nodeId":id,"paragraphIndex":index})).collect()).unwrap_or_default());
        if let Some(source)=bindings.first().and_then(|binding|binding.get("nodeId")).and_then(Value::as_str){let point=points.get_mut(&point_id).unwrap();if point["properties"].get("presAssocID").is_none(){point["properties"]["presAssocID"]=json!(source);}}
        for binding in &bindings{let source=binding["nodeId"].as_str().ok_or_else(||invalid("invalid presentation binding"))?;if !nodes.contains_key(source){return Err(invalid("presentation binding refers to a deleted node"));}let paragraph=binding["paragraphIndex"].as_u64().unwrap_or(0);if paragraph>1000000{return Err(limit("presentation paragraph index exceeds budget"));}
            if !connections.values().any(|edge|edge["kind"]=="presOf"&&edge["sourceId"]==source&&edge["targetId"]==point_id&&edge["targetOrder"].as_u64().unwrap_or(0)==paragraph){let edge=unique("presentation-edge");connection_order.push(edge.clone());connections.insert(edge.clone(),json!({"id":edge,"kind":"presOf","sourceId":source,"targetId":point_id,"sourceOrder":0,"targetOrder":paragraph}));}}
        if visual.get("textSource").and_then(Value::as_str)==Some("presentation"){if let Some(text)=visual.get("data").and_then(|v|v.get("text")){points.get_mut(&point_id).unwrap()["text"]=text.clone();}}
        presentation_points.insert(id.clone(),point_id);
    }
    if point_order.len()>shape::MAX_SHAPES||connection_order.len()>shape::MAX_SHAPES{return Err(limit("complete SmartArt topology exceeds 10000 points/edges"));}
    let point_ids=point_order.iter().chain(connection_order.iter()).enumerate().map(|(index,id)|(id.clone(),(index+1).to_string())).collect::<BTreeMap<_,_>>();
    let mut root=Element::prefixed(DIAGRAM_NS,"dgm","dataModel");let mut list=Element::prefixed(DIAGRAM_NS,"dgm","ptLst");let mut unmapped=Vec::new();let mut point_programs=Vec::new();
    for id in &point_order{let point=&points[id];let mut native=point.get("program").map(program::write).transpose()?.filter(|n|diagram(n,"pt")).unwrap_or_else(||Element::prefixed(DIAGRAM_NS,"dgm","pt"));native.set_attr("modelId",id);native.set_attr("type",native_kind(shape::string(point,"kind","content")));if let Some(connection)=point.get("connectionId").and_then(Value::as_str){if !point_ids.contains_key(connection){return Err(invalid("transition refers to a deleted connection"));}native.set_attr("cxnId",connection);}
        let mut props=child(&native,"prSet").cloned().unwrap_or_else(||Element::prefixed(DIAGRAM_NS,"dgm","prSet"));set_properties(&mut props,&point["properties"])?;
        if id==&document{for(key,value)in[("loTypeId",data["layout"]["id"].as_str()),("loCatId",data["layout"]["category"].as_str()),("qsTypeId",data["quickStyleId"].as_str()),("csTypeId",data["colorStyleId"].as_str())]{if let Some(value)=value{props.set_attr(key,value);}}}
        if let Some(variables)=point.get("layoutVariables").and_then(Value::as_object){let mut vars=Element::prefixed(DIAGRAM_NS,"dgm","presLayoutVars");let order=point.get("layoutVariableOrder").and_then(Value::as_array).map(|a|a.iter().filter_map(Value::as_str).map(str::to_owned).collect::<Vec<_>>()).unwrap_or_else(||variables.keys().cloned().collect());for key in order{let value=variables.get(&key).ok_or_else(||invalid("layout variable order is dangling"))?;let mut variable=Element::prefixed(DIAGRAM_NS,"dgm",&key);set_properties(&mut variable,value)?;vars.push(variable);}props.replace_children(|n|diagram(n,"presLayoutVars"),vec![vars]);}
        if id==&document{let mut vars=child(&props,"presLayoutVars").cloned().unwrap_or_else(||Element::prefixed(DIAGRAM_NS,"dgm","presLayoutVars"));let mut direction=Element::prefixed(DIAGRAM_NS,"dgm","dir");direction.set_attr("val",if data["direction"]=="rtl"{"rev"}else{"norm"});vars.replace_children(|n|diagram(n,"dir"),vec![direction]);props.replace_children(|n|diagram(n,"presLayoutVars"),vec![vars]);}
        native.replace_children(|n|diagram(n,"prSet"),vec![props]);
        if let Some(text)=point.get("text"){let current=child(&native,"t").map(|n|read_text(n,&resources)).transpose()?;if current.as_ref()!=Some(text){let text=native_text(text,&mut resources,&mut unmapped)?;native.replace_children(|n|diagram(n,"t"),vec![text]);}}
        if let Some(data)=point.get("data"){let mut props=child(&native,"spPr").cloned().unwrap_or_else(||Element::prefixed(DIAGRAM_NS,"dgm","spPr"));for(key,tags)in[("fill",vec!["noFill","solidFill","gradFill","pattFill","blipFill","grpFill"]),("stroke",vec!["ln"]),("effects",vec!["effectLst","effectDag","scene3d","sp3d"]) ]{if let Some(value)=data.get(key){let mut generated=Vec::new();let fragment=match key{"fill"=>shape::paint::fill(value,&mut generated)?,"stroke"=>shape::paint::stroke(Some(value),None,&mut generated)?,_=>shape::paint::effects(Some(value),&mut unmapped,&mut generated)?};let mut wrapper=xml::parse(&format!("<root xmlns:a=\"{DRAWING_NS}\" xmlns:r=\"{}\">{fragment}</root>",shape::REL_NS))?;append_resources(&mut wrapper,generated,&mut resources);props.replace_children(|n|shape::native::main(n,&n.name)&&tags.contains(&n.name.as_str()),wrapper.children);}}native.replace_children(|n|diagram(n,"spPr"),vec![props]);}
        native.order_children(&["prSet","spPr","t","extLst"]);remap(&mut native,&point_ids);point_programs.push(if let Some(original)=point.get("program"){program::merge_element(&program::model(original)?,&native)}else{program::from_element(&native)});list.push(native);
    }
    root.push(list);let mut list=Element::prefixed(DIAGRAM_NS,"dgm","cxnLst");
    for id in &connection_order{let edge=&connections[id];let mut node=Element::prefixed(DIAGRAM_NS,"dgm","cxn");set_properties(&mut node,&edge["properties"])?;node.set_attr("modelId",id);node.set_attr("type",shape::string(edge,"kind","parOf"));for(key,target)in[("sourceId","srcId"),("targetId","destId")]{let source=edge.get(key).and_then(Value::as_str).ok_or_else(||invalid("missing graph endpoint"))?;if !point_ids.contains_key(source){return Err(invalid("graph endpoint was removed"));}node.set_attr(target,source);}for(key,target)in[("sourceOrder","srcOrd"),("targetOrder","destOrd")]{let order=edge.get(key).and_then(Value::as_u64).filter(|v|*v<=1000000).ok_or_else(||invalid("invalid graph endpoint order"))?;node.set_attr(target,order.to_string());}if let Some(id)=edge.get("presentationId").and_then(Value::as_str){node.set_attr("presId",id);}remap(&mut node,&point_ids);list.push(node);}
    root.push(list);root.push(Element::prefixed(DIAGRAM_NS,"dgm","bg"));root.push(Element::prefixed(DIAGRAM_NS,"dgm","whole"));root.validate_fragment()?;
    let presentation_points=presentation_points.into_iter().map(|(id,point)|(id,point_ids[&point].clone())).collect();
    let mut native_program=program::from_element(&root);if let Some(list)=native_program.children.iter_mut().find(|node|node.operation=="ptLst"&&node.scope=="diagram"){list.children=point_programs;}
    Ok(DataProjection{root,resources,unmapped,point_ids,presentation_points,native_program})
}

