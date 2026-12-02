//! Native mixed/multiline WordArt and transparent textboxes project to author
//! runs. Geometry and source proof remain owned by the watermark adapter.
use super::*;

fn word_property<'a>(properties: &'a Node, name: &str) -> Option<&'a Node> { properties.children.iter().find(|node|word(node,name)) }
fn flag(properties: &Node, name: &str, complex: bool) -> Result<bool,String> {
    let value=if word(properties,"rPr") {
        let alternate=if complex && matches!(name,"b"|"i") { word_property(properties,&format!("{name}Cs")) } else { None };
        alternate.or_else(||word_property(properties,name)).map(|node|word_attribute(node,"val").unwrap_or("1"))
    } else { properties.attribute_ns("",name) };
    match value { None=>Ok(false),Some(value) if true_value(Some(value))=>Ok(true),Some(value) if false_value(Some(value))=>Ok(false),_=>Err(invalid("drawingTextFlagValue")) }
}
fn size(properties: &Node, complex: bool) -> Result<f64,String> {
    let native=if word(properties,"rPr") {
        (if complex { word_property(properties,"szCs") } else { None }).or_else(||word_property(properties,"sz"))
            .and_then(|node|word_attribute(node,"val")).map(|value|(value,2.0/3.0))
    } else { properties.attribute_ns("","sz").map(|value|(value,1.0/75.0)) };
    let (value,factor)=native.ok_or_else(||invalid("drawingTextSizeUnmapped"))?;
    (if word(properties,"rPr") { measurement::half_points(value) } else { measurement::decimal(value) }).ok()
        .map(|value|value*factor).filter(|value|value.is_finite() && (1.0..=512.0).contains(value)).ok_or_else(||invalid("drawingTextSizeUnmapped"))
}
fn run_color(properties: &Node, theme: Option<&Node>) -> Result<(String,f64),String> {
    if main_child(properties,"noFill").is_some() { return Ok(("#000000".into(),0.0)); }
    let fill=properties.children.iter().find(|node|node.name=="textFill" && node.namespace.as_deref()==Some(WORD14));
    if let Some(fill)=fill {
        if fill.children.iter().any(|node|paint(node,"noFill")) { return Ok(("#000000".into(),0.0)); }
        let solid=fill.children.iter().filter(|node|paint(node,"solidFill")).collect::<Vec<_>>();
        let [solid]=solid.as_slice() else { return Ok(("#000000".into(),1.0)); }; return color(solid,theme);
    }
    if let Some(fill)=main_child(properties,"solidFill") { return color(fill,theme); }
    if let Some(value)=word_property(properties,"color") {
        if word_attribute(value,"val")==Some("auto") && word_attribute(value,"themeColor").is_none() { return Ok(("#000000".into(),1.0)); }
        return text_style::word_color(value,theme);
    }
    // Automatic text on a transparent watermark uses the paper's dark text.
    // Explicit theme colors and source fontRef paint were resolved above.
    Ok(("#000000".into(),1.0))
}
fn decoration(properties: &Node) -> Result<(bool,bool,&'static str),String> {
    if word(properties,"rPr") {
        for name in ["outline","shadow","emboss","imprint","caps","smallCaps","vanish","webHidden","dstrike"] {
            if flag(properties,name,false)? { return Err(invalid("drawingTextDecorationOrEffect")); }
        }
        for name in ["spacing","position"] {
            if word_property(properties,name).is_some_and(|node|word_attribute(node,"val")!=Some("0")) { return Err(invalid("drawingTextCharacterPositionOrSpacing")); }
        }
        if word_property(properties,"w").is_some_and(|node|word_attribute(node,"val")!=Some("100")) { return Err(invalid("drawingTextCharacterScale")); }
        if word_property(properties,"highlight").is_some_and(|node|word_attribute(node,"val")!=Some("none")) || word_property(properties,"shd").is_some() { return Err(invalid("drawingTextCharacterBackground")); }
        let underline=match word_property(properties,"u").map(|node|word_attribute(node,"val").unwrap_or("single")) {
            None|Some("none")=>false,Some("single")=>true,_=>return Err(invalid("drawingTextUnderlineStyle")) };
        let vertical=match word_property(properties,"vertAlign").and_then(|node|word_attribute(node,"val")) {
            None|Some("baseline")=>"baseline",Some("subscript")=>"subscript",Some("superscript")=>"superscript",_=>return Err(invalid("drawingTextBaseline")) };
        Ok((underline,flag(properties,"strike",false)?,vertical))
    } else {
        if properties.attribute_ns("","spc").is_some_and(|value|value!="0") || properties.attribute_ns("","cap").is_some_and(|value|value!="none") { return Err(invalid("drawingTextCharacterPositionOrSpacing")); }
        let underline=match properties.attribute_ns("","u") { None|Some("none")=>false,Some("sng")=>true,_=>return Err(invalid("drawingTextUnderlineStyle")) };
        let strike=match properties.attribute_ns("","strike") { None|Some("noStrike")=>false,Some("sngStrike")=>true,_=>return Err(invalid("drawingTextStrikeStyle")) };
        let vertical=match properties.attribute_ns("","baseline") { None|Some("0")=>"baseline",Some("30000")=>"superscript",Some("-30000")=>"subscript",_=>return Err(invalid("drawingTextBaseline")) };
        Ok((underline,strike,vertical))
    }
}
fn project(properties: &Node, theme: Option<&Node>, value: &str, palette: &BTreeMap<String, String>, media: &mut impl FnMut(&str) -> Result<Value, String>, paint_group: &str) -> Result<Vec<Value>,String> {
    let (underline,strike,vertical)=decoration(properties)?; let (color,alpha)=run_color(properties,theme)?;
    let paint = shape_paint::text(properties, &(color.clone(), alpha), palette, media)?;
    let right_to_left = word_property(properties,"rtl").map(|node| word_attribute(node,"val").unwrap_or("1"));
    if right_to_left.is_some_and(|value|!true_value(Some(value)) && !false_value(Some(value))) {return Err(invalid("drawingTextRtlFlagValue"));}
    text_style::font_runs(properties,theme,value)?.into_iter().map(|(family,text,complex)| {
        let mut run=json!({"text":text,"fontFamily":family,"fontSize":size(properties,complex)?,
            "color":color,"opacity":if paint.is_some(){1.0}else{alpha},"bold":flag(properties,"b",complex)?,"italic":flag(properties,"i",complex)?,"underline":underline,"strike":strike,"verticalAlign":vertical});
        if let Some(paint) = &paint { run["paint"] = paint.clone(); run["paintGroup"] = json!(paint_group); }
        if let Some(value)=right_to_left {run["rightToLeft"]=json!(true_value(Some(value)));}
        Ok(run)
    }).collect()
}
fn inline_value(run: &Node) -> Result<String,String> {
    let mut value=String::new();
    for child in &run.children {
        if word(child,"rPr") || main(child,"rPr") { continue; }
        if word(child,"t") || main(child,"t") { value.push_str(&child.text); }
        else if word(child,"tab") { value.push('\t'); }
        else if word(child,"br") || word(child,"cr") {
            if word_attribute(child,"type").is_some_and(|kind|kind!="textWrapping") || word_attribute(child,"clear").is_some_and(|kind|kind!="none") { return Err(invalid("drawingTextboxStructuralBreak")); }
            value.push('\u{2028}');
        } else if word(child,"noBreakHyphen") { value.push('\u{2011}'); }
        else if word(child,"softHyphen") { value.push('\u{ad}'); }
        else { return Err(invalid("drawingWatermarkFieldOrInline")); }
    }
    Ok(value.replace("\r\n","\u{2028}").replace(['\r','\n'],"\u{2028}"))
}
fn no_paragraph_format(paragraph: &Value) -> bool {
    paragraph["align"]=="left" && matches!(paragraph["direction"].as_str(),Some("auto"|"ltr")) && paragraph["spacingRule"]=="auto" && paragraph["lineHeight"]==1.0
        && ["spaceBefore","spaceAfter","indentStart","indentEnd","indentFirstLine"].iter().all(|key|paragraph[*key]==0.0)
}
fn uniform(runs: &[Value]) -> Option<Value> {
    let mut first=runs.first()?.as_object()?.clone(); first.remove("text");
    if runs.iter().any(|run| { let mut value=run.as_object().cloned().unwrap_or_default(); value.remove("text");value!=first }) { return None; }
    if first.contains_key("paint") || first.contains_key("rightToLeft") || first.get("underline")==Some(&json!(true)) || first.get("strike")==Some(&json!(true)) || first.get("verticalAlign")!=Some(&json!("baseline")) { return None; }
    for key in ["underline","strike","verticalAlign"] { first.remove(key); }
    Some(Value::Object(first))
}
pub(super) fn profile(_shape: &Node, object: &Node, body: &Node, body_properties: &Node, theme: Option<&Node>, styles: Option<&Node>, width: f64, height: f64, default_tab_stop: f64,
    palette: &BTreeMap<String, String>, media: &mut impl FnMut(&str) -> Result<Value, String>) -> Result<(Value,String),String> {
    let word_art=true_value(body_properties.attribute_ns("","fromWordArt"));
    let sources=body.children.iter().filter(|node|word(node,"p") || main(node,"p")).collect::<Vec<_>>();
    if sources.is_empty() || sources.len()>256 || body.children.iter().any(|node|!word(node,"p") && !main(node,"p") && !main(node,"bodyPr") && !main(node,"lstStyle")) { return Err(invalid("drawingTextboxParagraphStructure")); }
    let mut paragraphs=Vec::new(); let mut content=String::new(); let mut total_runs=0usize; let mut first_direction="ltr";
    for (index,paragraph) in sources.iter().enumerate() {
        let is_word=word(paragraph,"p");
        let (mut base,paragraph_properties)=if is_word { text_defaults::word_paragraph(paragraph,styles)? } else { text_defaults::drawing_paragraph(body,paragraph)? };
        let mut reference=text_defaults::font_reference(object,is_word)?; text_defaults::overlay(&mut reference,&base,false); base=reference;
        let mut layout_paragraph=(*paragraph).clone(); layout_paragraph.children.retain(|node|!word(node,"pPr") && !main(node,"pPr")); layout_paragraph.children.insert(0,paragraph_properties.clone());
        let mut author=text_layout::paragraph(&layout_paragraph,default_tab_stop)?; let mut runs=Vec::new();
        for (source_index,source) in paragraph.children.iter().enumerate() {
            if word(source,"pPr") || main(source,"pPr") || main(source,"endParaRPr") { continue; }
            let (properties,value)=if word(source,"r") || main(source,"r") {
                let direct=source.children.iter().find(|node|word(node,"rPr") || main(node,"rPr"));
                let properties=if is_word { text_defaults::word_run(&base,direct,styles)? } else { let mut value=base.clone();if let Some(direct)=direct {text_defaults::overlay(&mut value,direct,false);}value };
                (properties,inline_value(source)?)
            } else if main(source,"br") {
                let mut properties=base.clone();if let Some(direct)=main_child(source,"rPr") {text_defaults::overlay(&mut properties,direct,false);} (properties,"\u{2028}".into())
            } else { return Err(invalid("drawingWatermarkFieldOrInline")); };
            if value.is_empty() { continue; }
            let direction=text_style::direction(&layout_paragraph); if index==0 && runs.is_empty() { first_direction=direction; }
            let projected=project(&properties,theme,&value,palette,media,&format!("native-drawing:{index}:{source_index}"))?; total_runs+=projected.len();
            if total_runs>4096 { return Err(invalid("drawingTextboxRunBudget")); } runs.extend(projected);
        }
        if runs.is_empty() {
            let mark=if is_word { word_property(&paragraph_properties,"rPr") } else { main_child(paragraph,"endParaRPr") };
            let properties=if is_word {text_defaults::word_run(&base,mark,styles)?}else{let mut value=base.clone();if let Some(mark)=mark{text_defaults::overlay(&mut value,mark,false);}value};
            runs=project(&properties,theme,"",palette,media,&format!("native-drawing:{index}:mark"))?; total_runs+=runs.len();
        }
        if index>0 {content.push('\n');} for run in &runs {content.push_str(run["text"].as_str().unwrap_or(""));}
        if total_runs>4096 || content.encode_utf16().count()>32_768 {return Err(invalid("drawingTextContentBudget"));}
        author["runs"]=json!(runs); paragraphs.push(author);
    }
    if content.is_empty() {return Err(invalid("drawingEmptyWatermarkText"));}
    let signature=media_fingerprint(content.as_bytes());
    let flat=word_art && paragraphs.len()==1 && !content.contains(['\n','\u{2028}','\t']) && no_paragraph_format(&paragraphs[0])
        && body_properties.expanded_attrs.values().flat_map(|attributes|attributes.keys()).all(|key|key=="fromWordArt")
        && body_properties.children.iter().all(|node|main(node,"prstTxWarp") && matches!(node.attribute_ns("","prst"),Some("textPlain"|"textNoShape"))
            && node.children.iter().all(|child| main(child,"avLst") && child.children.is_empty()));
    if flat {
        if let Some(mut value)=uniform(paragraphs[0]["runs"].as_array().ok_or_else(||invalid("drawingTextboxRuns"))?) {
            value["content"]=json!(content);value["direction"]=json!(first_direction);value["fitWidth"]=json!(width);value["fitHeight"]=json!(height);return Ok((value,signature));
        }
    }
    let first=paragraphs.iter().flat_map(|paragraph|paragraph["runs"].as_array().into_iter().flatten()).find(|run|run["text"].as_str().is_some_and(|text|!text.is_empty())).ok_or_else(||invalid("drawingEmptyWatermarkText"))?;
    let mut profile=json!({"content":content,"fontFamily":first["fontFamily"],"fontSize":first["fontSize"],"color":first["color"],"opacity":1.0,
        "bold":first["bold"],"italic":first["italic"],"direction":first_direction});
    profile["richText"]=text_layout::body(body_properties,paragraphs,width,height,word_art)?;
    Ok((profile,signature))
}
