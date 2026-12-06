//! Resolve source inheritance before projecting runs. Paragraph-mark rPr is
//! used only for an empty paragraph; it is not a second default run style.
use super::*;

pub(super) fn empty(word_properties: bool, name: &str) -> Node {
    Node { name:name.into(), namespace:Some(if word_properties { contract::WORD_NS } else { DRAWING }.into()), ..Node::default() }
}
fn canonical(node: &Node) -> Node {
    let mut value = node.clone();
    if word(node,&node.name) { value.namespace=Some(contract::WORD_NS.into()); }
    else if main(node,&node.name) { value.namespace=Some(DRAWING.into()); }
    if let Some(attributes)=value.expanded_attrs.remove("http://purl.oclc.org/ooxml/wordprocessingml/main") {
        value.expanded_attrs.entry(contract::WORD_NS.into()).or_default().extend(attributes);
    }
    value.children=node.children.iter().map(canonical).collect(); value
}
fn set_word(node: &mut Node, key: &str, value: &str) {
    node.expanded_attrs.entry(contract::WORD_NS.into()).or_default().insert(key.into(),value.into());
}
fn same(left: &Node, right: &Node) -> bool { left.name==right.name && left.namespace==right.namespace }
/// Child properties replace at the same expanded name. Fonts, language,
/// indentation and spacing inherit individual source attributes.
pub(super) fn overlay(target: &mut Node, source: &Node, style_toggle: bool) {
    let source=canonical(source);
    for (namespace,attributes) in &source.expanded_attrs { target.expanded_attrs.entry(namespace.clone()).or_default().extend(attributes.clone()); }
    for property in &source.children {
        let text_paint=|node:&Node|word(node,"color") || main(node,"solidFill") || main(node,"noFill") || main(node,"gradFill") || main(node,"pattFill")
            || node.name=="textFill" && node.namespace.as_deref()==Some(WORD14);
        if text_paint(property) { target.children.retain(|node|!text_paint(node)); }
        let at=target.children.iter().position(|previous|same(previous,property));
        if style_toggle && word(property,&property.name) && matches!(property.name.as_str(),"b"|"bCs"|"i"|"iCs"|"caps"|"smallCaps"|"strike"|"dstrike"|"outline"|"shadow"|"emboss"|"imprint"|"vanish") {
            if false_value(word_attribute(property,"val")) { continue; }
            let enabled=at.is_some_and(|at|!false_value(word_attribute(&target.children[at],"val")));
            let mut toggle=property.clone(); set_word(&mut toggle,"val",if enabled { "0" } else { "1" });
            if let Some(at)=at { target.children[at]=toggle; } else { target.children.push(toggle); } continue;
        }
        if let Some(at)=at {
            if word(property,"tabs") {
                target.children[at].children.extend(property.children.clone());
                continue;
            }
            if word(property,&property.name) && matches!(property.name.as_str(),"rFonts"|"lang"|"ind"|"spacing") {
                let previous=&mut target.children[at];
                if word(property,"rFonts") {
                    for (direct,themed) in [("ascii","asciiTheme"),("hAnsi","hAnsiTheme"),("eastAsia","eastAsiaTheme"),("cs","cstheme")] {
                        if word_attribute(property,direct).is_some() && word_attribute(property,themed).is_none() {
                            if let Some(attributes)=previous.expanded_attrs.get_mut(contract::WORD_NS) { attributes.remove(themed); }
                        }
                    }
                }
                overlay(previous,property,false);
            } else { target.children[at]=property.clone(); }
        } else { target.children.push(property.clone()); }
    }
}
fn style_chain<'a>(styles: &'a Node, id: &str, kind: &str) -> Result<Vec<&'a Node>,String> {
    let entries=styles.children.iter().filter(|node|word(node,"style")).collect::<Vec<_>>();
    if entries.len()>4096 { return Err(invalid("drawingTextboxStyleBudget")); }
    let mut current=Some(id); let mut chain=Vec::new(); let mut seen=BTreeSet::new();
    while let Some(id)=current {
        if chain.len()>=64 || !seen.insert(id) { return Err(invalid("drawingTextboxStyleCycle")); }
        let matches=entries.iter().filter(|node|word_attribute(node,"styleId")==Some(id) && word_attribute(node,"type")==Some(kind)).collect::<Vec<_>>();
        let [entry]=matches.as_slice() else { return Err(invalid("drawingTextboxStyleMissingOrAmbiguous")); };
        chain.push(**entry); current=entry.children.iter().find(|node|word(node,"basedOn")).and_then(|node|word_attribute(node,"val"));
    }
    chain.reverse(); Ok(chain)
}
fn apply_style(styles: Option<&Node>, id: &str, kind: &str, run: &mut Node, paragraph: &mut Node) -> Result<(),String> {
    let styles=styles.ok_or_else(||invalid("drawingTextboxStylesPartMissing"))?;
    for style in style_chain(styles,id,kind)? {
        if let Some(properties)=style.children.iter().find(|node|word(node,"rPr")) { overlay(run,properties,true); }
        if let Some(properties)=style.children.iter().find(|node|word(node,"pPr")) { overlay(paragraph,properties,false); }
    }
    Ok(())
}
pub(super) fn word_paragraph(paragraph: &Node, styles: Option<&Node>) -> Result<(Node,Node),String> {
    let mut run=empty(true,"rPr"); let mut result=empty(true,"pPr");
    if let Some(styles)=styles {
        if !word(styles,"styles") { return Err(invalid("drawingTextboxStylesRoot")); }
        if let Some(defaults)=styles.children.iter().find(|node|word(node,"docDefaults")) {
            for (container,name,target) in [("rPrDefault","rPr",&mut run),("pPrDefault","pPr",&mut result)] {
                if let Some(properties)=defaults.children.iter().find(|node|word(node,container)).and_then(|node|node.children.iter().find(|node|word(node,name))) { overlay(target,properties,false); }
            }
        }
    }
    let direct=paragraph.children.iter().find(|node|word(node,"pPr"));
    let selected=direct.and_then(|node|node.children.iter().find(|node|word(node,"pStyle"))).and_then(|node|word_attribute(node,"val"));
    let default=styles.map(|styles|styles.children.iter().filter(|node|word(node,"style") && word_attribute(node,"type")==Some("paragraph") && true_value(word_attribute(node,"default"))).collect::<Vec<_>>()).unwrap_or_default();
    if default.len()>1 { return Err(invalid("drawingTextboxDefaultStyleAmbiguous")); }
    let id=selected.or_else(||default.first().and_then(|node|word_attribute(node,"styleId")));
    if let Some(id)=id { apply_style(styles,id,"paragraph",&mut run,&mut result)?; }
    if let Some(direct)=direct { overlay(&mut result,direct,false); }
    Ok((run,result))
}
pub(super) fn word_run(base: &Node, direct: Option<&Node>, styles: Option<&Node>) -> Result<Node,String> {
    let mut result=base.clone();
    if let Some(id)=direct.and_then(|node|node.children.iter().find(|node|word(node,"rStyle"))).and_then(|node|word_attribute(node,"val")) {
        apply_style(styles,id,"character",&mut result,&mut empty(true,"pPr"))?;
    }
    if let Some(direct)=direct { overlay(&mut result,direct,false); } Ok(result)
}
pub(super) fn drawing_paragraph(body: &Node, paragraph: &Node) -> Result<(Node,Node),String> {
    let mut run=empty(false,"rPr"); let mut result=empty(false,"pPr");
    let direct=main_child(paragraph,"pPr"); let level=direct.and_then(|node|node.attribute_ns("","lvl")).unwrap_or("0").parse::<u8>().map_err(|_|invalid("drawingTextboxListLevel"))?;
    if level>8 { return Err(invalid("drawingTextboxListLevel")); }
    if let Some(list)=main_child(body,"lstStyle") {
        if let Some(default)=main_child(list,"defPPr") { overlay(&mut result,default,false); }
        if let Some(level)=main_child(list,&format!("lvl{}pPr",level+1)) { overlay(&mut result,level,false); }
    }
    if let Some(direct)=direct { overlay(&mut result,direct,false); }
    if let Some(default)=main_child(&result,"defRPr") { overlay(&mut run,default,false); }
    Ok((run,result))
}
pub(super) fn font_reference(object: &Node, word_properties: bool) -> Result<Node,String> {
    let mut result=empty(word_properties,"rPr");
    let style=object.children.iter().find(|node|main(node,"style") || node.name=="style" && node.namespace.as_deref()==Some(WPS));
    let Some(reference)=style.and_then(|node|main_child(node,"fontRef")) else { return Ok(result); };
    let major=match reference.attribute_ns("","idx") { Some("major")=>Some(true),Some("minor")=>Some(false),Some("none")=>None,_=>return Err(invalid("drawingTextboxFontReference")) };
    if let Some(major)=major {
        if word_properties {
            let mut fonts=empty(true,"rFonts");
            for (key,category) in [("asciiTheme","Ascii"),("hAnsiTheme","HAnsi"),("eastAsiaTheme","EastAsia"),("cstheme","Bidi")] { set_word(&mut fonts,key,&format!("{}{category}",if major { "major" } else { "minor" })); }
            result.children.push(fonts);
        } else {
            for (name,category) in [("latin","lt"),("ea","ea"),("cs","cs")] {
                let mut font=empty(false,name); font.expanded_attrs.entry(String::new()).or_default().insert("typeface".into(),format!("+{}-{category}",if major { "mj" } else { "mn" })); result.children.push(font);
            }
        }
    }
    if !reference.children.is_empty() {
        if reference.children.len()!=1 { return Err(invalid("drawingTextboxFontReferenceColor")); }
        let mut fill=empty(false,"solidFill"); fill.children.push(canonical(&reference.children[0])); result.children.push(fill);
    }
    Ok(result)
}
