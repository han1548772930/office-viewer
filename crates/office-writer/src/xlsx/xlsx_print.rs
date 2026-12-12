//! Native print layout shares the worksheet and defined-name owners.
use super::{WorkbookInput, SheetInput};
use crate::{ExportError, ExportWarning, opc::Package};
use office_io_common::{sheet_print as contract, conditional_format_xml::{self as xml, Element, MAIN_NAMESPACE}};
use serde_json::{Value, json};
use std::collections::BTreeSet;

pub(super) struct PreparedPrint { author: Value, projections: Vec<contract::PrintProjection>, retained_authors: Vec<Value> }
pub(super) fn prepare(workbook: &mut WorkbookInput, warnings: &mut Vec<ExportWarning>) -> Result<Option<PreparedPrint>, ExportError> {
    let Some(raw) = workbook.print_settings.take() else { return Ok(None); };
    let author = contract::normalize(raw).map_err(ExportError::invalid)?;
    let ids = workbook.sheets.iter().map(|sheet| sheet.id.as_str()).collect::<BTreeSet<_>>();
    if author.get("sheets").and_then(Value::as_object).is_some_and(|sheets| sheets.keys().any(|id| !ids.contains(id.as_str())))
        || author["layout"]["subUnitIds"].as_array().unwrap().iter().any(|target| !ids.contains(target.as_str().or_else(|| target["id"].as_str()).unwrap())) {
        return Err(ExportError::invalid("SHEET_PRINT_INVALID: print settings refer to an unknown worksheet"));
    }
    let safe_names = super::safe_sheet_names(workbook.sheets.iter().map(|sheet| sheet.name.as_str()));
    let mut projections = Vec::new();
    for (index, sheet) in workbook.sheets.iter_mut().enumerate() {
        if sheet.metadata.as_ref().and_then(|v| v.get("formulaCalendarHelper")).is_some_and(|v| v["version"] == 1) { continue; }
        let settings = author.get("sheets").and_then(|sheets| sheets.get(&sheet.id));
        let layout = contract::projection_config(&author["layout"], settings.and_then(|v| v.get("layout")),&["area","subUnitIds"]);
        let render = contract::projection_config(&author["render"], settings.and_then(|v| v.get("render")),&["watermark"]);
        let retained = sheet.metadata.as_ref().and_then(|v| v.get("printOfficeSource"));
        let mut native = retained.and_then(|v| v.get("native")).map(|v| serde_json::from_value::<contract::NativePrint>(v.clone())
            .map_err(|e| ExportError::invalid(format!("SHEET_PRINT_INVALID: {e}")))).transpose()?.unwrap_or_else(contract::NativePrint::empty);
        native.fingerprint().map_err(ExportError::invalid)?;
        // Rebind only the known printer-settings relationship, avoiding IDs
        // already reserved by drawings, hyperlinks, tables and pivot output.
        if let Some(printer) = native.printer_settings.as_mut() { printer.relationship_id = "rIdOfficePrinterSettings".into();
            let mut setup = native.node("pageSetup").map_err(ExportError::invalid)?.ok_or_else(|| ExportError::invalid("SHEET_PRINT_INVALID: orphan native printer settings"))?;
            let keys = setup.attrs.keys().filter(|key| key.rsplit(':').next() == Some("id")
                && setup.attribute_namespaces.get(*key).is_some_and(|ns| [contract::REL_NAMESPACE,contract::STRICT_REL_NAMESPACE].contains(&ns.as_str()))).cloned().collect::<Vec<_>>();
            for key in keys { setup.remove_attr(&key); }
            setup.set_attr_ns(contract::REL_NAMESPACE,"r:id","rIdOfficePrinterSettings"); store(&mut native,setup)?;
        }
        if let Some(drawing) = native.header_footer_drawing.as_mut() { drawing.relationship_id = "rIdOfficeHeaderFooter".into();
            let mut node = native.node("legacyDrawingHF").map_err(ExportError::invalid)?.ok_or_else(|| ExportError::invalid("SHEET_PRINT_INVALID: orphan VML header drawing"))?;
            let keys = node.attrs.keys().filter(|key| key.rsplit(':').next() == Some("id")
                && node.attribute_namespaces.get(*key).is_some_and(|ns| [contract::REL_NAMESPACE,contract::STRICT_REL_NAMESPACE].contains(&ns.as_str()))).cloned().collect::<Vec<_>>();
            for key in keys { node.remove_attr(&key); } node.set_attr_ns(contract::REL_NAMESPACE,"r:id","rIdOfficeHeaderFooter"); store(&mut native,node)?;
        }
        if let Some(drawing) = native.header_footer_drawingml.as_mut() { drawing.relationship_id = "rIdOfficeHeaderFooterDrawingML".into();
            let mut node = native.node("drawingHF").map_err(ExportError::invalid)?.ok_or_else(|| ExportError::invalid("SHEET_PRINT_INVALID: orphan DrawingML header drawing"))?;
            let keys = node.attrs.keys().filter(|key| key.rsplit(':').next() == Some("id")
                && node.attribute_namespaces.get(*key).is_some_and(|ns| [contract::REL_NAMESPACE,contract::STRICT_REL_NAMESPACE].contains(&ns.as_str()))).cloned().collect::<Vec<_>>();
            for key in keys { node.remove_attr(&key); } node.set_attr_ns(contract::REL_NAMESPACE,"r:id","rIdOfficeHeaderFooterDrawingML"); store(&mut native,node)?;
        }
        if let Some(before) = retained.and_then(|v| v.get("sheetName")).and_then(Value::as_str).filter(|before| *before != safe_names[index]) {
            let renamed = std::collections::BTreeMap::from([(before.to_lowercase(),safe_names[index].clone())]);
            for reference in native.defined_names.values_mut() { *reference = office_io_common::formula_references::rewrite_sheet_qualifiers(reference,&renamed); }
        }
        let baseline = retained.and_then(|v| v.get("baseline"));
        project(&mut native, &layout, &render, settings, baseline, sheet, &safe_names[index], warnings)?;
        if super::chart_sheets::is_chart_sheet(sheet) {
            super::chart_sheets::project_print(&mut native, &safe_names[index], warnings)?;
        }
        if settings.and_then(|v| v.get("render")).and_then(|v| v.get("watermark")).or_else(|| author["render"].get("watermark")).is_some_and(|v| !v.is_null()) {
            warnings.push(ExportWarning::new("SHEET_PRINT_WATERMARK_NATIVE_PENDING",format!("{}: print-only watermark is retained as editable print author data; native Excel print projection is not yet implemented",safe_names[index])));
        }
        let unresolved = retained.and_then(|v| v.get("unresolved")).map(|value| serde_json::from_value::<Vec<String>>(value.clone()).map_err(|e| ExportError::invalid(format!("SHEET_PRINT_INVALID: {e}")))).transpose()?.unwrap_or_default()
            .into_iter().filter(|code| unresolved(code,&layout,&render,settings,retained.and_then(|v| v.get("diagnosticBaseline")).or(baseline))).collect();
        projections.push(contract::PrintProjection { office_sheet_id: (index + 1) as u32, author_sheet_id: sheet.id.clone(), fingerprint: native.fingerprint().map_err(ExportError::invalid)?, unresolved });
        sheet.print_projection = Some(native);
    }
    let retained_authors = workbook.metadata.as_mut().and_then(Value::as_object_mut).and_then(|v| v.get_mut("printOfficeSource"))
        .and_then(Value::as_object_mut).and_then(|v| v.remove("retainedAuthors")).map(|raw| serde_json::from_value::<Vec<Value>>(raw).map_err(|e| ExportError::invalid(format!("SHEET_PRINT_INVALID: {e}")))).transpose()?.unwrap_or_default();
    Ok(Some(PreparedPrint { author, projections, retained_authors }))
}
fn changed(current: &Value, baseline: Option<&Value>, group: &str, key: &str) -> bool { baseline.and_then(|v| v.get(group)).and_then(|v| v.get(key)) != current.get(key) }
fn unresolved(code: &str,layout: &Value,render: &Value,settings: Option<&Value>,baseline: Option<&Value>) -> bool {
    let local = |keys: &[&str]| keys.iter().any(|key| settings.and_then(|v| v.get(*key)) != baseline.and_then(|v| v.get(*key)));
    match code {
        "SHEET_PRINT_NATIVE_BLACKANDWHITE" => settings.and_then(|v| v.get("blackAndWhite")).is_none(),
        "SHEET_PRINT_NATIVE_DRAFT" => settings.and_then(|v| v.get("draft")).is_none(),
        "SHEET_PRINT_PAPER_SIZE_UNMAPPED" => !["paperSize","pageSizeCustom"].iter().any(|key| changed(layout,baseline,"layout",key)),
        "SHEET_PRINT_NATIVE_MULTI_PAGE_FIT" => !["scale","customScale","fitToPages"].iter().any(|key| changed(layout,baseline,"layout",key)),
        "SHEET_PRINT_NATIVE_DYNAMIC_AREA" => !local(&["printAreas"]),
        "SHEET_PRINT_NATIVE_DYNAMIC_TITLES" => !local(&["repeatRows","repeatColumns"]) && !changed(layout,baseline,"layout","freeze"),
        "SHEET_PRINT_NATIVE_PARTIAL_BREAK" => !local(&["rowBreaks","columnBreaks"]),
        "SHEET_PRINT_NATIVE_RICH_HEADER" | "SHEET_PRINT_NATIVE_PAGE_VARIANT_HEADER" => !["headerFooter","headerFooterSetting","isCustomHeaderFooter"].iter().any(|key| changed(render,baseline,"render",key)),
        _ => true,
    }
}
fn node(source: &contract::NativePrint, name: &str) -> Result<Element, ExportError> {
    let mut node = source.node(name).map_err(ExportError::invalid)?.unwrap_or_else(|| Element::new(MAIN_NAMESPACE,name));
    contract::normalize_namespace(&mut node); Ok(node)
}
fn store(source: &mut contract::NativePrint, node: Element) -> Result<(), ExportError> {
    node.validate_fragment().map_err(ExportError::invalid)?; source.nodes.insert(node.name.clone(), node.render()); Ok(())
}
fn project(source: &mut contract::NativePrint, layout: &Value, render: &Value, settings: Option<&Value>, baseline: Option<&Value>, sheet: &SheetInput, name: &str,
    warnings: &mut Vec<ExportWarning>) -> Result<(), ExportError> {
    let mut setup = node(source,"pageSetup")?; let mut properties = node(source,"pageSetUpPr")?;
    if changed(layout,baseline,"layout","paperSize") || changed(layout,baseline,"layout","pageSizeCustom") {
        if let Some(size) = layout.get("pageSizeCustom") {
            setup.set_attr("paperSize","0"); setup.set_attr("paperWidth",format!("{}in",size["w"].as_f64().unwrap() / 96.0)); setup.set_attr("paperHeight",format!("{}in",size["h"].as_f64().unwrap() / 96.0));
        } else { setup.set_attr("paperSize",contract::paper_code(layout["paperSize"].as_str().unwrap()).to_string()); setup.remove_attr("paperWidth"); setup.remove_attr("paperHeight"); }
    }
    if changed(layout,baseline,"layout","direction") { setup.set_attr("orientation", if layout["direction"] == "Landscape" { "landscape" } else { "portrait" }); }
    if changed(layout,baseline,"layout","pageOrder") { setup.set_attr("pageOrder",layout["pageOrder"].as_str().unwrap()); }
    if ["scale", "customScale", "fitToPages"].iter().any(|key| changed(layout, baseline, "layout", key)) {
        let scale = layout["scale"].as_str().expect("normalized print scale");
        let fit = match scale {
            "FitWidth" => Some((1, 0)),
            "FitHeight" => Some((0, 1)),
            "FitPage" => Some((1, 1)),
            "FitPages" => Some((
                layout["fitToPages"]["width"].as_f64().unwrap_or(1.0) as u32,
                layout["fitToPages"]["height"].as_f64().unwrap_or(0.0) as u32,
            )),
            _ => None,
        };
        properties.set_attr("fitToPage", if fit.is_some() { "1" } else { "0" });
        if let Some((width, height)) = fit {
            setup.set_attr("fitToWidth", width.to_string());
            setup.set_attr("fitToHeight", height.to_string());
            setup.remove_attr("scale");
        } else {
            setup.remove_attr("fitToWidth");
            setup.remove_attr("fitToHeight");
            let percent = if scale == "Custom" {
                (layout["customScale"].as_f64().expect("normalized print percentage") * 100.0)
                    .round().clamp(10.0, 400.0).to_string()
            } else { "100".into() };
            setup.set_attr("scale", percent);
        }
        if scale == "Custom" && layout["customScale"].as_f64().unwrap() < 0.1 { warnings.push(ExportWarning::new("SHEET_PRINT_SCALE_NATIVE_LIMIT",format!("{name}: standard XLSX scale is limited to 10–400%; exact author scale remains in the print source"))); }
    }
    for key in ["blackAndWhite", "draft"] {
        let flag = settings.and_then(|value| value.get(key));
        if flag != baseline.and_then(|value| value.get(key)) {
            match flag.and_then(Value::as_bool) {
                Some(enabled) => setup.set_attr(key, if enabled { "1" } else { "0" }),
                None => setup.remove_attr(key),
            }
        }
    }
    let comments = settings.and_then(|value| value.get("cellComments"));
    let previous_comments = baseline.and_then(|value| value.get("cellComments"));
    if comments != previous_comments {
        if let Some(mode) = comments.and_then(Value::as_str) {
            setup.set_attr("cellComments", mode);
        } else {
            setup.remove_attr("cellComments");
        }
    }
    let errors = settings.and_then(|value| value.get("printErrors"));
    let previous_errors = baseline.and_then(|value| value.get("printErrors"));
    if errors != previous_errors {
        if let Some(mode) = errors.and_then(Value::as_str) {
            setup.set_attr("errors", mode);
        } else {
            setup.remove_attr("errors");
        }
    }
    let first = settings.and_then(|v| v.get("firstPageNumber")); let old_first = baseline.and_then(|v| v.get("firstPageNumber"));
    if first != old_first { if let Some(first) = first { setup.set_attr("firstPageNumber", (first.as_f64().unwrap() as u32).to_string()); setup.set_attr("useFirstPageNumber","1"); } else { setup.remove_attr("firstPageNumber"); setup.remove_attr("useFirstPageNumber"); } }
    store(source,setup)?; store(source,properties)?;
    let mut options = node(source,"printOptions")?;
    for (key, attr) in [("gridlines","gridLines"),("rowColumnHeadings","headings")] { if changed(render,baseline,"render",key) { options.set_attr(attr,if render[key] == true {"1"} else {"0"}); if key == "gridlines" { options.set_attr("gridLinesSet","1"); } } }
    for (key, attr) in [("hAlign","horizontalCentered"),("vAlign","verticalCentered")] { if changed(render,baseline,"render",key) { options.set_attr(attr,if render[key] == "Middle" {"1"} else {"0"}); } }
    if render["hAlign"] == "End" || render["vAlign"] == "End" { warnings.push(ExportWarning::new("SHEET_PRINT_END_ALIGN_PROJECT_ONLY",format!("{name}: XLSX has no page-end alignment flag; exact alignment remains in the author print source"))); }
    store(source,options)?;
    if changed(layout,baseline,"layout","margin") || changed(layout,baseline,"layout","marginCustom") {
        let mut margins = node(source,"pageMargins")?;
        for (key,value) in ["top","right","bottom","left"].into_iter().zip(contract::effective_margins(layout)) { margins.set_attr(key,(value / 96.0).to_string()); }
        if margins.attribute_ns("","header").is_none() { margins.set_attr("header","0.15"); } if margins.attribute_ns("","footer").is_none() { margins.set_attr("footer","0.15"); }
        store(source,margins)?;
    }
    if ["headerFooter","headerFooterSetting","isCustomHeaderFooter"].iter().any(|key| changed(render,baseline,"render",key)) {
        let mut header = node(source,"headerFooter")?;
        let previous = baseline.and_then(|value| value.get("render"))
            .filter(|before| before["isCustomHeaderFooter"] == true && render["isCustomHeaderFooter"] == true)
            .and_then(|before| before.get("headerFooterSetting")).filter(|fields| fields.is_object());
        if previous.is_none() {
            header.set_attr("differentOddEven","0"); header.set_attr("differentFirst","0");
        }
        let fields = header_fields(render);
        for (name,keys) in [("oddHeader",["topLeft","topCenter","topRight"]),("oddFooter",["bottomLeft","bottomCenter","bottomRight"])] {
            if previous.is_some_and(|before| keys.iter().all(|key| before[*key] == fields[*key])) {
                continue;
            }
            let text = if let Some(before) = previous {
                let original = header.child(name).map_or("", |child| child.text.as_str());
                patch_header_portions(original, keys, before, &fields)?
            } else {
                let mut text = String::new();
                for (section, key) in ["&L", "&C", "&R"].into_iter().zip(keys) {
                    let value = fields[key].as_str().unwrap_or("");
                    if !value.is_empty() { text.push_str(section); text.push_str(&header_text(value)); }
                }
                text
            };
            // Excel's native header/footer payload is bounded at 255 UTF-16 units.
            // Refuse truncation; the browser print pipeline supports longer text.
            if text.encode_utf16().count() > 255 { return Err(ExportError::unsupported(format!("SHEET_PRINT_HEADER_NATIVE_LIMIT: {name} exceeds the 255-character XLSX header/footer limit"))); }
            let mut value = Element::new(MAIN_NAMESPACE,name); value.set_text(text); header.replace_children(|v| v.is_main(name),vec![value]);
        }
        header.order_children(&["oddHeader","oddFooter","evenHeader","evenFooter","firstHeader","firstFooter"]); store(source,header)?;
    }
    if source.header_footer_drawing.is_none() && source.header_footer_drawingml.is_none() && source.node("headerFooter").map_err(ExportError::invalid)?.is_some_and(|node| node.children.iter().any(|n| contains_header_picture(&n.text))) {
        return Err(ExportError::unsupported("SHEET_PRINT_HEADER_PICTURE_SOURCE_REQUIRED: native header/footer picture VML resources need a complete print-source adapter; export cannot emit a broken &G reference"));
    }
    for (key,native,max) in [("rowBreaks","rowBreaks",16_383),("columnBreaks","colBreaks",1_048_575)] {
        let value = settings.and_then(|v| v.get(key)); let old = baseline.and_then(|v| v.get(key));
        if value != old {
            if let Some(breaks) = value.and_then(Value::as_array).filter(|v| !v.is_empty()) {
                let breaks = breaks.iter().map(|v| v.as_f64().unwrap() as u32).collect::<BTreeSet<_>>(); let mut root = node(source,native)?;
                root.set_attr("count",breaks.len().to_string()); root.set_attr("manualBreakCount",breaks.len().to_string());
                let nodes = breaks.into_iter().map(|index| { let mut n = Element::new(MAIN_NAMESPACE,"brk"); n.set_attr("id",index.to_string()); n.set_attr("min","0"); n.set_attr("max",max.to_string()); n.set_attr("man","1"); n }).collect();
                root.replace_children(|v| v.is_main("brk"),nodes); store(source,root)?;
            } else { source.nodes.remove(native); }
        }
    }
    let qualified = format!("'{}'!", name.replace('\'',"''"));
    if let Some(areas) = settings.and_then(|v| v.get("printAreas")).and_then(Value::as_array) {
        if areas.is_empty() {
            source.defined_names.remove(contract::PRINT_AREA);
            warnings.push(ExportWarning::new("SHEET_PRINT_EMPTY_AREA_NATIVE_LIMIT",format!("{name}: Excel has no empty print-area definition; the project retains an explicit empty area and refuses its browser print job")));
        }
        else { source.defined_names.insert(contract::PRINT_AREA.into(),areas.iter().map(|r| format!("{qualified}{}:{}",absolute_cell(r["startRow"].as_f64().unwrap() as u32,r["startCol"].as_f64().unwrap() as u32),absolute_cell(r["endRow"].as_f64().unwrap() as u32,r["endCol"].as_f64().unwrap() as u32))).collect::<Vec<_>>().join(",")); }
    }
    let repeats_changed = ["repeatRows","repeatColumns"].iter().any(|key| settings.and_then(|v| v.get(key)) != baseline.and_then(|v| v.get(key))) || changed(layout,baseline,"layout","freeze");
    if repeats_changed {
        let has_freeze = |name| layout["freeze"].as_array().unwrap().iter().any(|v| v == name);
        let mut titles = Vec::new();
        if let Some(range) = settings.and_then(|v| v.get("repeatRows")) { titles.push(format!("{qualified}${}:${}",range["start"].as_f64().unwrap() as u32 + 1,range["end"].as_f64().unwrap() as u32 + 1)); }
        else if has_freeze("Row") && sheet.frozen_rows > 0 { titles.push(format!("{qualified}$1:${}",sheet.frozen_rows)); }
        if let Some(range) = settings.and_then(|v| v.get("repeatColumns")) { titles.push(format!("{qualified}${}:${}",column(range["start"].as_f64().unwrap() as u32),column(range["end"].as_f64().unwrap() as u32))); }
        else if has_freeze("Column") && sheet.frozen_cols > 0 { titles.push(format!("{qualified}$A:${}",column(sheet.frozen_cols - 1))); }
        if titles.is_empty() { source.defined_names.remove(contract::PRINT_TITLES); } else { source.defined_names.insert(contract::PRINT_TITLES.into(),titles.join(",")); }
    }
    if render["includeHiddenRows"] == true || render["includeHiddenColumns"] == true || !layout["maxRowsEachPage"].is_null() || !layout["maxColumnsEachPage"].is_null() {
        warnings.push(ExportWarning::new("SHEET_PRINT_BROWSER_PAGINATION_OPTIONS",format!("{name}: hidden-axis inclusion and per-page record limits use the browser print planner and remain in the XLSX author source")));
    }
    source.validate().map_err(ExportError::invalid)
}
fn column(col: u32) -> String { super::column_name(col) }
fn absolute_cell(row: u32,col: u32) -> String { format!("${}${}",column(col),row + 1) }
fn header_fields(render: &Value) -> Value {
    if render["isCustomHeaderFooter"] == true { return render["headerFooterSetting"].clone(); }
    let presets = render["headerFooter"].as_array().unwrap(); let mut fields = contract::default_render()["headerFooterSetting"].clone();
    for (preset,key,value) in [("WorkbookTitle","topLeft","@WorkbookTitle"),("WorksheetTitle","topRight","@WorksheetTitle"),("Date","bottomLeft","@DateC"),("PageSize","bottomRight","@Page")] {
        if presets.iter().any(|v| v == preset) { fields[key] = json!(value); }
    }
    if presets.iter().any(|v| v == "Time") { fields["bottomLeft"] = json!(format!("{}@TimeA",if fields["bottomLeft"] == "" {"".to_owned()} else {format!("{} ",fields["bottomLeft"].as_str().unwrap())})); }
    fields
}
/// Retain the original run stream for untouched portions, including repeated sections,
/// escaped ampersands, font names and VML picture references. Untagged text is centered.
fn patch_header_portions(source: &str, keys: [&str; 3], before: &Value, fields: &Value) -> Result<String, ExportError> {
    let tags = ["&L", "&C", "&R"];
    let changed = keys.map(|key| before[key] != fields[key]);
    let mut output = String::new();
    let mut start = 0;
    let mut section = 1;
    let mut chars = source.char_indices();
    while let Some((index, ch)) = chars.next() {
        if ch != '&' { continue; }
        let Some((_, code)) = chars.next() else { break };
        let next = match code {
            'L' => 0, 'C' => 1, 'R' => 2,
            '"' => {
                if !chars.by_ref().any(|(_, value)| value == '"') {
                    return Err(ExportError::unsupported("SHEET_PRINT_HEADER_PORTION_INVALID: unclosed header font name"));
                }
                continue;
            }
            _ => continue,
        };
        if !changed[section] { output.push_str(&source[start..index]); }
        start = index;
        section = next;
    }
    if !changed[section] { output.push_str(&source[start..]); }
    for (index, key) in keys.into_iter().enumerate() {
        let value = fields[key].as_str().unwrap_or("");
        if changed[index] && !value.is_empty() {
            output.push_str(tags[index]);
            output.push_str(&header_text(value));
        }
    }
    Ok(output)
}
fn header_text(source: &str) -> String {
    let mut result = String::new(); let mut rest = source;
    const TOKENS: &[(&str,&str)] = &[("@TotalSheetPage","&N"),("@TotalPage","&N"),("@SheetPage","&P"),("@Page","&P"),("@WorkbookTitle","&F"),("@WorksheetTitle","&A"),
        ("@DateA","&D"),("@DateB","&D"),("@DateC","&D"),("@DateD","&D"),("@DateE","&D"),("@TimeA","&T"),("@TimeB","&T"),("@TimeC","&T"),("@TimeD","&T")];
    while !rest.is_empty() { if let Some((token,code)) = TOKENS.iter().find(|(token,_)| rest.starts_with(token)) { result.push_str(code); rest = &rest[token.len()..]; }
        else { let ch = rest.chars().next().unwrap(); if ch == '&' { result.push('&'); } result.push(ch); rest = &rest[ch.len_utf8()..]; } } result
}
fn contains_header_picture(source: &str) -> bool {
    let mut chars = source.chars();
    while let Some(ch) = chars.next() { if ch == '&' && chars.next() == Some('G') { return true; } } false
}
pub(super) fn sheet_properties(
    sheet: &SheetInput,
    original: String,
) -> Result<String, ExportError> {
    let print = sheet
        .print_projection
        .as_ref()
        .map(|source| source.node("pageSetUpPr"))
        .transpose()
        .map_err(ExportError::invalid)?
        .flatten();
    let mut tab = Element::new(MAIN_NAMESPACE, "tabColor");
    if let Some(color) = sheet
        .tab_color
        .as_deref()
        .filter(|color| !color.trim().is_empty())
    {
        let rgb = super::normalize_color(color);
        if rgb != "none" {
            tab.set_attr("rgb", rgb);
        }
    } else if let Some(native) = sheet
        .metadata
        .as_ref()
        .and_then(|metadata| metadata.get("nativeTabColor"))
    {
        for key in ["rgb", "theme", "indexed", "tint", "auto"] {
            if let Some(value) = native.get(key).and_then(Value::as_str) {
                tab.set_attr(key, value);
            }
        }
    }
    if print.is_none() && tab.attrs.is_empty() {
        return Ok(original);
    }
    let mut root = if original.is_empty() {
        Element::new(MAIN_NAMESPACE, "sheetPr")
    } else {
        xml::parse(&original).map_err(ExportError::invalid)?
    };
    if let Some(node) = print {
        root.replace_children(|v| v.is_main("pageSetUpPr"), vec![node]);
    }
    if !tab.attrs.is_empty() {
        root.replace_children(|v| v.is_main("tabColor"), vec![tab]);
    }
    root.order_children(&["tabColor", "outlinePr", "pageSetUpPr"]);
    Ok(root.render())
}
pub(super) fn worksheet_xml(sheet: &SheetInput) -> String {
    let Some(source) = &sheet.print_projection else { return String::new(); };
    ["printOptions","pageMargins","pageSetup","headerFooter","rowBreaks","colBreaks"].iter().filter_map(|name| source.nodes.get(*name)).cloned().collect()
}
pub(super) fn worksheet_legacy_xml(sheet: &SheetInput) -> String {
    ["legacyDrawingHF","drawingHF"].iter().filter_map(|name| sheet.print_projection.as_ref().and_then(|source| source.nodes.get(*name))).cloned().collect()
}
pub(super) fn write_resources(workbook: &mut WorkbookInput,package: &mut Package) -> Result<(),ExportError> {
    for (index,sheet) in workbook.sheets.iter_mut().enumerate() {
        let owner = super::chart_sheets::part_path(sheet, index);
        if let Some(printer) = sheet.print_projection.as_mut().and_then(|native| native.printer_settings.take()) {
            let path = format!("xl/printerSettings/printerSettings{}.bin",index + 1);
            package.add_binary(&path,contract::PRINTER_CONTENT_TYPE,printer.bytes().map_err(ExportError::invalid)?)?;
            package.add_relationship(Some(&owner),&printer.relationship_id,
                &format!("{}/printerSettings",contract::REL_NAMESPACE),&format!("../printerSettings/printerSettings{}.bin",index + 1),false)?;
        }
        let drawings = sheet.print_projection.as_mut().map(|native| [native.header_footer_drawing.take(),native.header_footer_drawingml.take()]).unwrap_or([None,None]);
        for source in drawings.into_iter().flatten() {
            source.validate().map_err(ExportError::invalid)?;
            let drawingml = source.is_drawingml().map_err(ExportError::invalid)?;
            let suffix = if drawingml {"DrawingML"} else {""}; let extension = if drawingml {"xml"} else {"vml"};
            let filename = format!("officeHeaderFooter{}{suffix}.{extension}",index + 1);
            let path = format!("xl/drawings/{filename}");
            package.add_xml(&path,if drawingml {contract::DRAWING_CONTENT_TYPE} else {contract::VML_CONTENT_TYPE},source.drawing_xml)?;
            package.add_relationship(Some(&owner),&source.relationship_id,
                &format!("{}/{}",contract::REL_NAMESPACE,if drawingml {"drawing"} else {"vmlDrawing"}),&format!("../drawings/{filename}"),false)?;
            for (image_index,image) in source.images.into_iter().enumerate() {
                let target = if let Some(target) = &image.external_target { target.clone() } else {
                    let filename = format!("officeHeaderFooter{}{suffix}_{}.{}",index + 1,image_index + 1,image.extension);
                    package.add_binary(&format!("xl/media/{filename}"),&image.content_type,image.bytes().map_err(ExportError::invalid)?)?;
                    format!("../media/{filename}")
                };
                package.add_relationship(Some(&path),&image.relationship_id,&format!("{}/image",contract::REL_NAMESPACE),&target,image.external_target.is_some())?;
            }
        }
    } Ok(())
}
impl PreparedPrint {
    pub(super) fn bind_sheet_ids(&mut self, ids: &[u32]) -> Result<(), ExportError> {
        for entry in &mut self.projections {
            super::revisions::bind_projection_id(ids, &mut entry.office_sheet_id)?;
        }
        Ok(())
    }

    pub(super) fn finish(self, package: &mut Package) -> Result<(), ExportError> {
        let source = contract::PrintSource { version:1, author:self.author, projections:self.projections, retained_authors:self.retained_authors };
        package.add_xml(contract::PART_NAME,"application/xml",source.to_xml().map_err(ExportError::invalid)?)?;
        package.add_relationship(Some("xl/workbook.xml"),"rIdSheetPrint","http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml",&format!("../{}",contract::PART_NAME),false)
    }
}
