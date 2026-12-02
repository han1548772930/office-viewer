//! Author runs and textbox properties are bounded controls, never layout data.
use super::*;
pub(super) fn validate(value: &Value, content: Option<&Value>) -> Result<(),String> {
    fn object<'a>(value: &'a Value, keys: &[&str]) -> Result<&'a Map<String,Value>,String> {
        let value = value.as_object().ok_or_else(|| fail("invalid rich text object"))?;
        if value.keys().any(|key| !keys.contains(&key.as_str())) { return Err(fail("unknown rich text field")); } Ok(value)
    }
    let value = object(value,&["paragraphs","width","height","marginLeft","marginTop","marginRight","marginBottom","anchor","wrap","fit","fontScale","lineSpacingReduction","overflowX","overflowY",
        "direction","rotation","upright","columnCount","columnSpacing","rightToLeftColumns","firstLastParagraphSpacing","anchorCenter","warp"])?;
    let width = number(value,"width",1.0,100_000.0)?; let height = number(value,"height",1.0,100_000.0)?;
    let left = number(value,"marginLeft",0.0,100_000.0)?; let right = number(value,"marginRight",0.0,100_000.0)?;
    let top = number(value,"marginTop",0.0,100_000.0)?; let bottom = number(value,"marginBottom",0.0,100_000.0)?;
    if width <= left+right || height <= top+bottom { return Err(fail("rich text box must have positive inner extents")); }
    if !["top","center","bottom","justify","distributed"].contains(&text(value,"anchor",11)?) || !["box","shrink","none","resize"].contains(&text(value,"fit",6)?) { return Err(fail("invalid rich text box alignment or fit")); }
    for key in ["overflowX","overflowY"] { if value.contains_key(key) && !["clip","overflow"].contains(&text(value,key,8)?) {return Err(fail("invalid rich text overflow"));} }
    boolean(value,"wrap")?;
    if value.contains_key("fontScale") { number(value,"fontScale",0.00001,1.0)?; }
    if value.contains_key("lineSpacingReduction") { number(value,"lineSpacingReduction",0.0,0.99999)?; }
    let direction = if value.contains_key("direction") { text(value,"direction",20)? } else { "horizontal" };
    if !["horizontal","vertical","vertical270","stacked","eastAsianVertical","mongolianVertical","wordArtVerticalRtl"].contains(&direction) { return Err(fail("invalid rich text writing direction")); }
    if value.contains_key("rotation") { number(value,"rotation",-360000.0,360000.0)?; }
    for key in ["upright","rightToLeftColumns","firstLastParagraphSpacing","anchorCenter"] { if value.contains_key(key) { boolean(value,key)?; } }
    let columns = if value.contains_key("columnCount") { number(value,"columnCount",1.0,16.0)? } else { 1.0 };
    if columns.fract() != 0.0 { return Err(fail("rich text column count must be an integer")); }
    let spacing = if value.contains_key("columnSpacing") { number(value,"columnSpacing",0.0,100_000.0)? } else { 0.0 };
    if (if direction == "horizontal" { width-left-right } else { height-top-bottom }) <= (columns-1.0)*spacing { return Err(fail("rich text column spacing leaves no width")); }
    if let Some(value) = value.get("warp") { crate::drawingml_shape_paint::validate_text_warp(value)?; }
    let paragraphs = value.get("paragraphs").and_then(Value::as_array).filter(|values| !values.is_empty() && values.len() <= 256).ok_or_else(|| fail("invalid rich text paragraphs"))?;
    let mut count = 0; let mut tab_count = 0; let mut visible = String::new(); let mut paint_groups = std::collections::BTreeMap::new();
    for (index,paragraph) in paragraphs.iter().enumerate() {
        if index > 0 { visible.push('\n'); }
        let paragraph = object(paragraph,&["runs","align","direction","lineHeight","spacingRule","spaceBefore","spaceAfter","indentStart","indentEnd","indentFirstLine","tabStops","defaultTabSize"])?;
        if !["left","center","right","justify"].contains(&text(paragraph,"align",7)?) || !["ltr","rtl","auto"].contains(&text(paragraph,"direction",4)?) { return Err(fail("invalid rich text paragraph alignment")); }
        let rule = text(paragraph,"spacingRule",7)?; if !["auto","exact","atLeast"].contains(&rule) { return Err(fail("invalid rich text spacing rule")); }
        number(paragraph,"lineHeight",0.01,if rule == "auto" { 100.0 } else { 100_000.0 })?;
        for key in ["spaceBefore","spaceAfter"] { number(paragraph,key,0.0,100_000.0)?; }
        for key in ["indentStart","indentEnd","indentFirstLine"] { number(paragraph,key,-100_000.0,100_000.0)?; }
        if paragraph.contains_key("defaultTabSize") {number(paragraph,"defaultTabSize",0.01,100_000.0)?;}
        if let Some(stops)=paragraph.get("tabStops") {
            let stops=stops.as_array().ok_or_else(||fail("invalid rich text tab stops"))?;tab_count+=stops.len();
            if tab_count>4096 {return Err(fail("rich text exceeds its tab stop budget"));}
            let mut positions=Vec::new();
            for stop in stops {
                let stop=object(stop,&["position","align","leader"])?;let position=number(stop,"position",0.0,100_000.0)?;
                if positions.contains(&position) {return Err(fail("duplicate rich text tab position"));}positions.push(position);
                if !["left","center","right","decimal","bar"].contains(&text(stop,"align",7)?) || !["none","dots","dashes","underline","middleDots"].contains(&text(stop,"leader",10)?) {return Err(fail("invalid rich text tab alignment or leader"));}
            }
        }
        let runs = paragraph.get("runs").and_then(Value::as_array).filter(|values| !values.is_empty()).ok_or_else(|| fail("missing rich text runs"))?;
        count += runs.len(); if count > 4096 { return Err(fail("rich text exceeds its run budget")); }
        for run in runs {
            let run = object(run,&["text","fontFamily","fontSize","color","opacity","bold","italic","underline","strike","verticalAlign","rightToLeft","paint","paintGroup"])?;
            let body = text(run,"text",32_768)?; if body.contains(['\r','\n']) { return Err(fail("rich text run must use paragraph or line separators")); } visible.push_str(body);
            let family = text(run,"fontFamily",256)?; let color = text(run,"color",128)?;
            if family.trim().is_empty() || family.chars().any(char::is_control) || color.trim().is_empty() || color.chars().any(|ch| ch <= '\u{1f}') { return Err(fail("invalid rich text font or color")); }
            number(run,"fontSize",1.0,512.0)?; number(run,"opacity",0.0,1.0)?;
            if let Some(value)=run.get("paint") {crate::drawingml_shape_paint::validate(value,false)?;}
            if run.contains_key("paintGroup") {
                let group = text(run,"paintGroup",1024)?;
                if group.trim().is_empty() || !run.contains_key("paint") { return Err(fail("rich text paint group needs an owner and paint")); }
                let signature = serde_json::json!([run["paint"],run["opacity"]]);
                if paint_groups.get(group).is_some_and(|previous| previous != &signature) { return Err(fail("rich text paint group has conflicting controls")); }
                paint_groups.insert(group.to_owned(),signature);
            }
            for key in ["bold","italic","underline","strike"] { boolean(run,key)?; }
            if run.contains_key("rightToLeft") {boolean(run,"rightToLeft")?;}
            if !["baseline","subscript","superscript"].contains(&text(run,"verticalAlign",11)?) { return Err(fail("invalid rich text baseline")); }
        }
    }
    if visible.encode_utf16().count() > 32_768 || content.is_some_and(|value| value.as_str() != Some(visible.as_str())) { return Err(fail("rich text content and author runs disagree or exceed budget")); }
    Ok(())
}
