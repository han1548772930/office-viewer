//! Native body/paragraph properties map to the shared editable textbox model.
use super::*;
fn word_number(node: &Node, key: &str, default: f64) -> Result<f64,String> {
    word_attribute(node,key).map(measurement::twips)
        .transpose().map(|value| value.unwrap_or(default)).and_then(|value| if value.is_finite() && value.abs() <= 1e12 { Ok(value) } else { Err(invalid("drawingParagraphMeasurement")) })
}
fn word_tabs(properties: &Node) -> Result<Vec<Value>,String> {
    let mut stops: Vec<(f64,Value)> = Vec::new();
    for tabs in properties.children.iter().filter(|node|word(node,"tabs")) {
        if tabs.children.len()>4096 || tabs.children.iter().any(|node|!word(node,"tab")) {return Err(invalid("drawingTextboxTabStructure"));}
        for tab in &tabs.children {
            let position=measurement::twips(word_attribute(tab,"pos").ok_or_else(||invalid("drawingTextboxTabPosition"))?)?/15.0;
            if !(0.0..=100_000.0).contains(&position) {return Err(invalid("drawingTextboxTabPosition"));}
            stops.retain(|(previous,_)|*previous!=position);
            let align=match word_attribute(tab,"val").unwrap_or("left") {"clear"=>continue,"left"|"start"=>"left","right"|"end"=>"right","center"=>"center","decimal"=>"decimal","bar"=>"bar",_=>return Err(invalid("drawingTextboxTabAlignment"))};
            let leader=match word_attribute(tab,"leader").unwrap_or("none") {"none"=>"none","dot"=>"dots","hyphen"=>"dashes","underscore"=>"underline","middleDot"=>"middleDots",_=>return Err(invalid("drawingTextboxTabLeader"))};
            stops.push((position,json!({"position":position,"align":align,"leader":leader})));
            if stops.len()>4096 {return Err(invalid("drawingTextboxTabBudget"));}
        }
    }
    stops.sort_by(|left,right|left.0.total_cmp(&right.0)); Ok(stops.into_iter().map(|(_,value)|value).collect())
}
fn drawing_tabs(properties: &Node) -> Result<Vec<Value>,String> {
    let lists=properties.children.iter().filter(|node|main(node,"tabLst")).collect::<Vec<_>>();
    if lists.len()>1 {return Err(invalid("drawingTextboxTabStructure"));}
    let Some(list)=lists.first() else {return Ok(Vec::new());};
    if list.children.len()>4096 || list.children.iter().any(|node|!main(node,"tab")) {return Err(invalid("drawingTextboxTabStructure"));}
    let mut stops: Vec<(f64,Value)>=Vec::new();
    for tab in &list.children {
        let position=numeric(tab,"pos",None)?/9525.0;
        if !(0.0..=100_000.0).contains(&position) {return Err(invalid("drawingTextboxTabPosition"));}
        let align=match tab.attribute_ns("","algn").unwrap_or("l") {"l"=>"left","r"=>"right","ctr"=>"center","dec"=>"decimal",_=>return Err(invalid("drawingTextboxTabAlignment"))};
        stops.retain(|(previous,_)|*previous!=position);stops.push((position,json!({"position":position,"align":align,"leader":"none"})));
    }
    stops.sort_by(|left,right|left.0.total_cmp(&right.0));Ok(stops.into_iter().map(|(_,value)|value).collect())
}
pub(super) fn paragraph(node: &Node, default_tab_stop: f64) -> Result<Value,String> {
    let properties = node.children.iter().find(|node| word(node,"pPr") || main(node,"pPr"));
    let mut value = json!({"runs":[],"align":"left","direction":"auto","spacingRule":"auto","lineHeight":1.0,
        "spaceBefore":0.0,"spaceAfter":0.0,"indentStart":0.0,"indentEnd":0.0,"indentFirstLine":0.0,"defaultTabSize":default_tab_stop});
    let Some(properties) = properties else { return Ok(value); };
    if word(properties,"pPr") {
        if properties.children.iter().any(|node| word(node,"numPr") || word(node,"pBdr") || word(node,"shd")) { return Err(invalid("drawingTextboxParagraphDecoration")); }
        let tabs=word_tabs(properties)?;if !tabs.is_empty() {value["tabStops"]=json!(tabs);}
        let rtl=properties.children.iter().any(|node| word(node,"bidi") && !false_value(word_attribute(node,"val")));
        if rtl {value["direction"]=json!("rtl");}
        if let Some(align) = properties.children.iter().find(|node| word(node,"jc")) {
            value["align"] = json!(match word_attribute(align,"val") { Some("left") => "left",Some("right")=>"right",Some("start")=>if rtl{"right"}else{"left"},Some("end")=>if rtl{"left"}else{"right"}, Some("center") => "center",
                Some("both") => "justify", _ => return Err(invalid("drawingTextboxParagraphAlignment")) });
        }
        if let Some(spacing) = properties.children.iter().find(|node| word(node,"spacing")) {
            for (native,field) in [("before","spaceBefore"),("after","spaceAfter")] { value[field] = json!(word_number(spacing,native,0.0)?/15.0); }
            if word_attribute(spacing,"beforeLines").is_some() || word_attribute(spacing,"afterLines").is_some() { return Err(invalid("drawingTextboxParagraphLineSpacing")); }
            let rule = word_attribute(spacing,"lineRule").unwrap_or("auto");
            if !["auto","exact","atLeast"].contains(&rule) { return Err(invalid("drawingTextboxParagraphSpacingRule")); }
            value["spacingRule"] = json!(rule); value["lineHeight"] = json!(word_number(spacing,"line",240.0)?/if rule == "auto" { 240.0 } else { 15.0 });
        }
        if let Some(indent) = properties.children.iter().find(|node| word(node,"ind")) {
            for (native,fallback,field) in [("start","left","indentStart"),("end","right","indentEnd")] {
                let physical=if rtl {if native=="start"{"right"}else{"left"}}else{fallback};
                let key = if word_attribute(indent,native).is_some() { native } else { physical }; value[field] = json!(word_number(indent,key,0.0)?/15.0);
            }
            value["indentFirstLine"] = json!((word_number(indent,"firstLine",0.0)?-word_number(indent,"hanging",0.0)?)/15.0);
        }
    } else {
        if properties.children.iter().any(|node| node.name.starts_with("bu") && !main(node,"buNone")) { return Err(invalid("drawingTextboxParagraphList")); }
        let tabs=drawing_tabs(properties)?;if !tabs.is_empty() {value["tabStops"]=json!(tabs);}
        value["defaultTabSize"]=json!(numeric(properties,"defTabSz",Some(default_tab_stop*9525.0))?/9525.0);
        value["align"] = json!(match properties.attribute_ns("","algn").unwrap_or("l") { "l"=>"left","r"=>"right","ctr"=>"center","just"|"justLow"=>"justify",_=>return Err(invalid("drawingTextboxParagraphAlignment")) });
        let rtl=true_value(properties.attribute_ns("","rtl"));if rtl { value["direction"] = json!("rtl"); }
        for (native,field) in [(if rtl{"marR"}else{"marL"},"indentStart"),(if rtl{"marL"}else{"marR"},"indentEnd"),("indent","indentFirstLine")] { value[field] = json!(numeric(properties,native,Some(0.0))?/9525.0); }
        for (native,field) in [("spcBef","spaceBefore"),("spcAft","spaceAfter"),("lnSpc","lineHeight")] {
            if let Some(spacing) = main_child(properties,native) {
                if spacing.children.len()!=1 { return Err(invalid("drawingTextboxParagraphSpacing")); } let amount=&spacing.children[0];
                if main(amount,"spcPts") { value[field] = json!(numeric(amount,"val",None)?/75.0); if native=="lnSpc" { value["spacingRule"]=json!("exact"); } }
                else if main(amount,"spcPct") && native=="lnSpc" { value[field]=json!(percentage(amount,"val",None)?); }
                else { return Err(invalid("drawingTextboxParagraphRelativeSpacing")); }
            }
        }
    }
    Ok(value)
}
pub(super) fn body(node: &Node, paragraphs: Vec<Value>, width: f64, height: f64, word_art: bool) -> Result<Value,String> {
    let mut value = json!({"paragraphs":paragraphs,"width":width,"height":height,"marginLeft":0.0,"marginTop":0.0,"marginRight":0.0,"marginBottom":0.0,
        "anchor":"top","wrap":!word_art,"fit":if word_art { "box" } else { "none" }});
    for (native,field,default) in [("lIns","marginLeft",9.6),("rIns","marginRight",9.6),("tIns","marginTop",4.8),("bIns","marginBottom",4.8)] {
        value[field]=json!(numeric(node,native,Some(if word_art { 0.0 } else { default*9525.0 }))?/9525.0);
    }
    value["anchor"]=json!(match node.attribute_ns("","anchor").unwrap_or("t") { "t"=>"top","ctr"=>"center","b"=>"bottom","just"=>"justify","dist"=>"distributed",_=>return Err(invalid("drawingTextboxVerticalAnchor")) });
    value["direction"]=json!(match node.attribute_ns("","vert").unwrap_or("horz") { "horz"=>"horizontal","vert"=>"vertical","vert270"=>"vertical270","wordArtVert"=>"stacked","eaVert"=>"eastAsianVertical","mongolianVert"=>"mongolianVertical","wordArtVertRtl"=>"wordArtVerticalRtl",_=>return Err(invalid("drawingTextboxWritingDirection")) });
    value["rotation"]=json!(numeric(node,"rot",Some(0.0))?/60_000.0);
    let columns = numeric(node,"numCol",Some(1.0))?;
    if columns.fract()!=0.0 || !(1.0..=16.0).contains(&columns) { return Err(invalid("drawingTextboxColumnCount")); }
    value["columnCount"]=json!(columns); value["columnSpacing"]=json!(numeric(node,"spcCol",Some(0.0))?/9525.0);
    for (native,key,default) in [("rtlCol","rightToLeftColumns",false),("upright","upright",false),("anchorCtr","anchorCenter",false),("spcFirstLastPara","firstLastParagraphSpacing",false)] {
        let flag=match node.attribute_ns("",native) {None=>default,Some(value) if true_value(Some(value))=>true,Some(value) if false_value(Some(value))=>false,_=>return Err(invalid("drawingTextboxBoolean"))};
        value[key]=json!(flag);
    }
    for (native,key) in [("horzOverflow","overflowX"),("vertOverflow","overflowY")] {
        value[key]=json!(match node.attribute_ns("",native).unwrap_or("overflow") {"overflow"=>"overflow","clip"=>"clip",_=>return Err(invalid("drawingTextboxOverflow"))});
    }
    if let Some(warp) = main_child(node,"prstTxWarp") {
        let mut adjustments = serde_json::Map::new();
        if let Some(values) = main_child(warp,"avLst") {
            if values.children.len()>1024 {return Err(invalid("drawingTextboxWarpAdjustmentBudget"));}
            for guide in &values.children {
                if !main(guide,"gd") {return Err(invalid("drawingTextboxWarpAdjustment"));}
                let name=guide.attribute_ns("","name").ok_or_else(||invalid("drawingTextboxWarpAdjustment"))?;
                let formula=guide.attribute_ns("","fmla").and_then(|value|value.strip_prefix("val ")).ok_or_else(||invalid("drawingTextboxWarpAdjustmentFormula"))?;
                let amount=measurement::decimal(formula)?;
                if adjustments.insert(name.into(),json!(amount)).is_some(){return Err(invalid("drawingTextboxDuplicateWarpAdjustment"));}
            }
        }
        let author=json!({"preset":warp.attribute_ns("","prst").ok_or_else(||invalid("drawingTextboxWarpPreset"))?,"adjustments":adjustments});
        office_io_common::drawingml_shape_paint::validate_text_warp(&author)?; value["warp"]=author;
    }
    if let Some(wrap)=node.attribute_ns("","wrap") { value["wrap"]=json!(match wrap { "none"=>false,"square"=>true,_=>return Err(invalid("drawingTextboxWrap")) }); }
    let fits = node.children.iter().filter(|node| main(node,"noAutofit") || main(node,"normAutofit") || main(node,"spAutoFit")).collect::<Vec<_>>();
    if fits.len()>1 { return Err(invalid("drawingTextboxAmbiguousAutofit")); }
    if let Some(fit)=fits.first() {
        if main(fit,"normAutofit") {
            value["fit"]=json!("shrink");
            if fit.attribute_ns("","fontScale").is_some() {value["fontScale"]=json!(percentage(fit,"fontScale",None)?);}
            if fit.attribute_ns("","lnSpcReduction").is_some() {value["lineSpacingReduction"]=json!(percentage(fit,"lnSpcReduction",None)?);}
        } else if main(fit,"spAutoFit") { value["fit"]=json!("resize"); }
        else if !word_art { value["fit"]=json!("none"); }
    }
    Ok(value)
}
