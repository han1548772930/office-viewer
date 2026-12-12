//! Print metadata uses OPC identities and bounded selected XML, not cell trees.
use std::{collections::BTreeMap, io::{BufReader, Cursor, Read}};
use office_io_common::{sheet_print as contract, conditional_format_xml::{self as xml, Element, XmlSelectionLimits}};
use serde_json::{Value, json};
use zip::ZipArchive;
use crate::{model::WorkbookPayload, xlsx_parts::{self, WorkbookParts}};
#[path = "sheet_print_resources.rs"]
mod resources;
#[path = "sheet_print_header.rs"]
mod header_layout;

fn invalid(message: &str) -> String { format!("SHEET_PRINT_SOURCE_INVALID: {message}") }
pub(crate) fn restore(bytes: &[u8], workbook: &mut WorkbookPayload) -> Result<Vec<String>, String> {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).map_err(|e| invalid(&e.to_string()))?;
    let parts = xlsx_parts::workbook_parts(&mut archive)?;
    let saved = read_source(&mut archive,&parts)?;
    let mut names = read_names(&mut archive,&parts)?;
    let mut observed = Vec::new(); let mut total = 0usize;
    for part in parts.sheets.iter().chain(&parts.chart_sheets) {
        if workbook.formula_calendar_source.as_ref().is_some_and(|source| source.helpers.iter().any(|helper| helper.office_sheet_id == part.office_sheet_id)) { continue; }
        if !workbook.sheets.iter().any(|sheet| sheet.name == part.name) { continue; }
        let file = archive.by_name(&part.path).map_err(|e| invalid(&e.to_string()))?;
        if file.size() > 512 * 1024 * 1024 { return Err("SHEET_PRINT_LIMIT: worksheet scan exceeds 512 MiB".into()); }
        let mut native = contract::read_worksheet(BufReader::new(file))?;
        native.defined_names = names.remove(&part.workbook_index).unwrap_or_default();
        native.printer_settings = read_printer_settings(&mut archive,&part.path,&native)?;
        native.header_footer_drawing = resources::read_header_footer(&mut archive,&part.path,&native,"legacyDrawingHF")?;
        native.header_footer_drawingml = resources::read_header_footer(&mut archive,&part.path,&native,"drawingHF")?;
        total = total.saturating_add(native.nodes.values().map(String::len).sum::<usize>()).saturating_add(native.defined_names.values().map(String::len).sum::<usize>())
            .saturating_add(native.printer_settings.as_ref().map_or(0,|printer| printer.data_base64.len()));
        for drawing in [&native.header_footer_drawing,&native.header_footer_drawingml].into_iter().flatten() { total = total.saturating_add(drawing.drawing_xml.len()).saturating_add(drawing.images.iter().map(|image| image.data_base64.len()).sum::<usize>()); }
        if total > contract::MAX_SETTINGS_BYTES { return Err("SHEET_PRINT_LIMIT: aggregate native print metadata exceeds 32 MiB".into()); }
        if !native.nodes.is_empty() || !native.defined_names.is_empty() || saved.is_some() {
            observed.push((part,native));
        }
    }
    if observed.is_empty() && saved.is_none() { return Ok(Vec::new()); }
    let fresh = if let Some(saved) = &saved {
        saved.projections.iter().map(|projection| observed.iter().find(|(part,_)| part.office_sheet_id == projection.office_sheet_id)
            .map(|(_,native)| native.fingerprint().map(|fingerprint| fingerprint == projection.fingerprint)).transpose().map(|matched| matched.unwrap_or(false)))
            .collect::<Result<Vec<_>,_>>()?.into_iter().all(|matched| matched)
    } else { false };
    let mut warnings = Vec::new();
    if saved.is_some() && !fresh { warnings.push("SHEET_PRINT_NATIVE_EDITS: current Office print fields take precedence; previous author settings remain in source metadata".into()); }
    let mut settings = if fresh { saved.as_ref().unwrap().author.clone() } else { contract::normalize(json!({"version":1}))? };
    let mut rows = Vec::new();
    for (part,native) in observed {
        let projection = saved.as_ref().filter(|_| fresh).and_then(|saved| saved.projections.iter().find(|p| p.office_sheet_id == part.office_sheet_id));
        let id = projection.map(|p| p.author_sheet_id.clone()).unwrap_or_else(|| format!("office-sheet-{}",part.office_sheet_id));
        let (inferred,mut unresolved) = infer(&native,&part.name)?;
        let baseline = if let Some(projection) = projection {
            // Migrate both attributes from the original pageSetup without overriding
            // an explicit author choice. Unknown values retain the diagnostic.
            let unsupported = "SHEET_PRINT_NATIVE_COMMENTS_ERRORS";
            let pending = unresolved.iter().any(|code| code == unsupported);
            // A custom edit may retain rich portions and separate first/even pages.
            // Old author projections cleared both diagnostics on any field change.
            let header_codes = unresolved.iter().filter(|code| matches!(code.as_str(),
                "SHEET_PRINT_NATIVE_RICH_HEADER" | "SHEET_PRINT_NATIVE_PAGE_VARIANT_HEADER"))
                .cloned().collect::<Vec<_>>();
            unresolved = projection.unresolved.clone();
            for code in header_codes {
                if !unresolved.contains(&code) { unresolved.push(code); }
            }
            if pending && !unresolved.iter().any(|code| code == unsupported) {
                unresolved.push(unsupported.into());
            } else if !pending && unresolved.iter().any(|code| code == unsupported) {
                let mut restored = false;
                for key in ["printErrors", "cellComments"] {
                    if let Some(mode) = inferred.get(key) {
                        if settings["sheets"][&id].get(key).is_none() {
                            settings["sheets"][&id][key] = mode.clone();
                        }
                        restored = true;
                    }
                }
                if restored {
                    unresolved.retain(|code| code != unsupported);
                }
            }
            for (key, code) in [("blackAndWhite", "SHEET_PRINT_NATIVE_BLACKANDWHITE"), ("draft", "SHEET_PRINT_NATIVE_DRAFT")] {
                if unresolved.iter().any(|item| item == code) {
                    if let Some(value) = inferred.get(key) {
                        if settings["sheets"][&id].get(key).is_none() {
                            settings["sheets"][&id][key] = value.clone();
                        }
                        unresolved.retain(|item| item != code);
                    }
                }
            }
            if unresolved.iter().any(|code| code == "SHEET_PRINT_NATIVE_MULTI_PAGE_FIT") {
                let layout = &mut settings["sheets"][&id]["layout"];
                for key in ["scale", "fitToPages", "customScale"] {
                    if let Some(value) = inferred["layout"].get(key) {
                        layout[key] = value.clone();
                    }
                }
                unresolved.retain(|code| code != "SHEET_PRINT_NATIVE_MULTI_PAGE_FIT");
            }
            effective(&settings,&id)
        } else {
            if !settings.get("sheets").is_some_and(Value::is_object) { settings["sheets"] = json!({}); }
            settings["sheets"][&id] = inferred.clone(); effective(&settings,&id)
        };
        for code in &unresolved { warnings.push(format!("{}: {code}; native print source retained",part.name)); }
        let native_header_footer = header_layout::project(&native);
        rows.push(json!({"id":id,"officeSheetId":part.office_sheet_id,"sheetName":part.name,"native":native,"baseline":baseline,"unresolved":unresolved,"nativeHeaderFooter":native_header_footer}));
    }
    let settings = contract::normalize(settings)?;
    let mut retained = Vec::new();
    if let Some(saved) = saved { retained = saved.retained_authors; if !fresh { retained.push(saved.author); } }
    if retained.len() > 16 { return Err("SHEET_PRINT_LIMIT: too many retained print authors".into()); }
    workbook.print_settings = Some(json!({"version":1,"settings":settings,"sheets":rows,"retainedAuthors":retained}));
    contract::budget(workbook.print_settings.as_ref().unwrap(),contract::MAX_SETTINGS_BYTES * 2 + 1024 * 1024)?;
    Ok(warnings)
}
pub(super) fn effective(settings: &Value,id: &str) -> Value {
    let sheet = settings.get("sheets").and_then(|sheets| sheets.get(id));
    let mut value = contract::projection_config(&json!({}),sheet,&["layout","render"]);
    value["layout"] = contract::projection_config(&settings["layout"],sheet.and_then(|v| v.get("layout")),&["area","subUnitIds"]);
    value["render"] = contract::projection_config(&settings["render"],sheet.and_then(|v| v.get("render")),&["watermark"]); value
}
fn read_printer_settings(archive: &mut ZipArchive<Cursor<&[u8]>>,owner: &str,native: &contract::NativePrint) -> Result<Option<contract::PrinterSettings>,String> {
    let Some(setup) = native.node("pageSetup")? else { return Ok(None); };
    let Some(id) = setup.attribute_ns(contract::REL_NAMESPACE,"id").or_else(|| setup.attribute_ns(contract::STRICT_REL_NAMESPACE,"id")) else { return Ok(None); };
    let relations = xlsx_parts::relationships(&xlsx_parts::required_xml_part(archive,&xlsx_parts::relationship_part_path(owner))?)?;
    let relation = relations.iter().find(|r| r.id == id).ok_or_else(|| invalid("printer settings relationship is missing"))?;
    if relation.external || relation.kind != "printerSettings" { return Err(invalid("printer settings must use the internal typed resource relationship")); }
    let path = xlsx_parts::resolve_target(owner,&relation.target).ok_or_else(|| invalid("printer settings escape the OPC package"))?;
    let file = archive.by_name(&path).map_err(|e| invalid(&e.to_string()))?;
    if file.size() > contract::MAX_PRINTER_BYTES as u64 { return Err("SHEET_PRINT_LIMIT: native printer settings exceed 8 MiB".into()); }
    let mut bytes = Vec::new(); file.take(contract::MAX_PRINTER_BYTES as u64 + 1).read_to_end(&mut bytes).map_err(|e| invalid(&e.to_string()))?;
    if bytes.len() > contract::MAX_PRINTER_BYTES { return Err("SHEET_PRINT_LIMIT: native printer settings exceed 8 MiB".into()); }
    Ok(Some(contract::PrinterSettings {relationship_id:id.into(),data_base64:office_io_common::document_custom_xml::encode_resource(&bytes),fingerprint:office_io_common::sheet_watermark::media_fingerprint(&bytes)}))
}
fn read_source(archive: &mut ZipArchive<Cursor<&[u8]>>,parts: &WorkbookParts) -> Result<Option<contract::PrintSource>,String> {
    let mut result = None;
    for path in &parts.custom_xml {
        let mut file = archive.by_name(path).map_err(|e| invalid(&e.to_string()))?;
        let mut prefix = [0u8;4096]; let count = file.read(&mut prefix).map_err(|e| invalid(&e.to_string()))?;
        let owned = path == contract::PART_NAME || String::from_utf8_lossy(&prefix[..count]).contains(contract::NAMESPACE);
        if !owned { continue; }
        if file.size() > contract::MAX_SOURCE_BYTES as u64 { return Err("SHEET_PRINT_LIMIT: print source XML exceeds 64 MiB".into()); }
        let mut bytes = prefix[..count].to_vec(); file.take(contract::MAX_SOURCE_BYTES as u64 + 1).read_to_end(&mut bytes).map_err(|e| invalid(&e.to_string()))?;
        let text = String::from_utf8(bytes).map_err(|e| invalid(&e.to_string()))?;
        if result.is_some() { return Err(invalid("duplicate related print source")); } result = Some(contract::PrintSource::from_xml(&text)?);
    } Ok(result)
}
fn read_names(archive: &mut ZipArchive<Cursor<&[u8]>>,parts: &WorkbookParts) -> Result<BTreeMap<usize,BTreeMap<String,String>>,String> {
    let file = archive.by_name(&parts.workbook_path).map_err(|e| invalid(&e.to_string()))?;
    let selected = xml::extract(BufReader::new(file),XmlSelectionLimits::default(),|path,node| Ok(path.len() == 3 && path[0].is_main("workbook") && path[1].is_main("definedNames")
        && node.is_main("definedName") && node.attribute_ns("","name").is_some_and(|name| [contract::PRINT_AREA,contract::PRINT_TITLES].iter().any(|reserved| reserved.eq_ignore_ascii_case(name)))))?;
    let mut result = BTreeMap::<usize,BTreeMap<String,String>>::new();
    for node in selected.fragments {
        let scope = node.attribute_ns("","localSheetId").and_then(|v| v.parse::<usize>().ok()).ok_or_else(|| invalid("print name has no valid local worksheet owner"))?;
        if !parts.sheets.iter().chain(&parts.chart_sheets).any(|part| part.workbook_index == scope) { continue; }
        let name = if node.attribute_ns("","name").unwrap().eq_ignore_ascii_case(contract::PRINT_AREA) {contract::PRINT_AREA} else {contract::PRINT_TITLES};
        if result.entry(scope).or_default().insert(name.into(),node.text).is_some() { return Err(invalid("duplicate scoped print definition")); }
    } Ok(result)
}
fn boolean(node: Option<&Element>,key: &str,default: bool) -> Result<bool,String> {
    match node.and_then(|node| node.attribute_ns("",key)) { None => Ok(default),Some("true"|"1") => Ok(true),Some("false"|"0") => Ok(false),_ => Err(invalid("invalid native print flag")) }
}
fn number(node: &Element,key: &str) -> Result<Option<f64>,String> {
    node.attribute_ns("",key).map(|v| v.parse::<f64>().ok().filter(|n| n.is_finite() && *n >= 0.0).ok_or_else(|| invalid("invalid native print number"))).transpose()
}
fn fit_page_count(node: &Element, key: &str) -> Result<u32, String> {
    match node.attribute_ns("", key) {
        Some(value) => value.parse().map_err(|_| invalid("invalid native fit page count")),
        None => Ok(1),
    }
}
fn length(text: &str) -> Option<f64> {
    for (unit,scale) in [("in",96.0),("mm",96.0/25.4),("cm",96.0/2.54),("pt",96.0/72.0),("pc",16.0)] {
        if let Some(n) = text.strip_suffix(unit) { return n.parse::<f64>().ok().filter(|n| n.is_finite() && *n > 0.0).map(|n| n * scale); }
    } None
}
pub(super) fn infer(source: &contract::NativePrint,owner: &str) -> Result<(Value,Vec<String>),String> {
    let mut settings = json!({"layout":contract::default_layout(),"render":contract::default_render()});
    settings["layout"].as_object_mut().unwrap().remove("area"); settings["layout"].as_object_mut().unwrap().remove("subUnitIds");
    settings["layout"]["freeze"] = json!([]); settings["render"]["gridlines"] = json!(false); settings["render"]["hAlign"] = json!("Start");
    let mut unresolved = Vec::new();
    if source.header_footer_drawingml.is_some() { unresolved.push("SHEET_PRINT_NATIVE_HEADER_DRAWINGML".into()); }
    let setup = source.node("pageSetup")?; let properties = source.node("pageSetUpPr")?;
    if boolean(properties.as_ref(), "fitToPage", false)? {
        let (width, height) = match &setup {
            Some(setup) => (fit_page_count(setup, "fitToWidth")?, fit_page_count(setup, "fitToHeight")?),
            None => (1, 1),
        };
        let scale = match (width, height) {
            (0, 0) => "Origin",
            (1, 0) => "FitWidth",
            (0, 1) => "FitHeight",
            (1, 1) => "FitPage",
            _ => {
                settings["layout"]["fitToPages"] = json!({"width": width, "height": height});
                "FitPages"
            }
        };
        settings["layout"]["scale"] = json!(scale);
    }
    if let Some(setup) = &setup {
        if let Some(code) = number(setup,"paperSize")? { if let Some(name) = contract::paper_name(code as u32) { settings["layout"]["paperSize"] = json!(name); } else if code != 0.0 { unresolved.push("SHEET_PRINT_PAPER_SIZE_UNMAPPED".into()); } }
        if let (Some(w),Some(h)) = (setup.attribute_ns("","paperWidth").and_then(length),setup.attribute_ns("","paperHeight").and_then(length)) { settings["layout"]["pageSizeCustom"] = json!({"w":w,"h":h}); }
        else if setup.attribute_ns("","paperWidth").is_some() || setup.attribute_ns("","paperHeight").is_some() { unresolved.push("SHEET_PRINT_PAPER_SIZE_UNMAPPED".into()); }
        settings["layout"]["direction"] = json!(if setup.attribute_ns("","orientation") == Some("landscape") {"Landscape"} else {"Portrait"});
        settings["layout"]["pageOrder"] = json!(setup.attribute_ns("","pageOrder").unwrap_or("downThenOver"));
        if settings["layout"]["scale"] == "Origin" {
            if let Some(scale) = number(setup, "scale")? {
                settings["layout"]["scale"] = json!(if scale == 100.0 { "Origin" } else { "Custom" });
                settings["layout"]["customScale"] = json!(scale / 100.0);
            }
        }
        if boolean(Some(setup),"useFirstPageNumber",false)? { if let Some(first) = number(setup,"firstPageNumber")? { settings["firstPageNumber"] = json!(first); } }
        for key in ["blackAndWhite", "draft"] {
            if setup.attribute_ns("", key).is_some() {
                settings[key] = json!(boolean(Some(setup), key, false)?);
            }
        }
        if boolean(Some(setup),"usePrinterDefaults",false)? { unresolved.push("SHEET_PRINT_NATIVE_PRINTER_DEFAULTS".into()); }
        let unsupported_error = match setup.attribute_ns("", "errors") {
            Some(mode @ ("displayed" | "blank" | "dash" | "NA")) => {
                settings["printErrors"] = json!(mode);
                false
            }
            Some(_) => true,
            None => false,
        };
        let unsupported_comments = match setup.attribute_ns("", "cellComments") {
            Some(mode @ ("none" | "asDisplayed" | "atEnd")) => {
                settings["cellComments"] = json!(mode);
                false
            }
            Some(_) => true,
            None => false,
        };
        if unsupported_error || unsupported_comments {
            unresolved.push("SHEET_PRINT_NATIVE_COMMENTS_ERRORS".into());
        }
    }
    let options = source.node("printOptions")?;
    settings["render"]["gridlines"] = json!(boolean(options.as_ref(),"gridLines",false)?);
    settings["render"]["rowColumnHeadings"] = json!(boolean(options.as_ref(),"headings",false)?);
    for (key,attr) in [("hAlign","horizontalCentered"),("vAlign","verticalCentered")] { settings["render"][key] = json!(if boolean(options.as_ref(),attr,false)? {"Middle"} else {"Start"}); }
    if let Some(margins) = source.node("pageMargins")? {
        settings["layout"]["margin"] = json!("Custom");
        for key in ["top","right","bottom","left"] { settings["layout"]["marginCustom"][key] = json!(number(&margins,key)?.unwrap_or(0.75) * 96.0); }
    } else { settings["layout"]["margin"] = json!("Custom"); settings["layout"]["marginCustom"] = json!({"top":72,"bottom":72,"left":67.2,"right":67.2}); }
    if let Some(header) = source.node("headerFooter")? {
        settings["render"]["isCustomHeaderFooter"] = json!(true);
        if boolean(Some(&header),"differentOddEven",false)? || boolean(Some(&header),"differentFirst",false)? { unresolved.push("SHEET_PRINT_NATIVE_PAGE_VARIANT_HEADER".into()); }
        for (name,keys) in [("oddHeader",["topLeft","topCenter","topRight"]),("oddFooter",["bottomLeft","bottomCenter","bottomRight"])] {
            if let Some(node) = header.child(name) { let (values,unknown) = header_fields(&node.text); for (key,text) in keys.into_iter().zip(values) { settings["render"]["headerFooterSetting"][key] = json!(text); }
                if unknown { unresolved.push("SHEET_PRINT_NATIVE_RICH_HEADER".into()); }
            }
        }
    }
    for (native,key,max) in [("rowBreaks","rowBreaks",1_048_575),("colBreaks","columnBreaks",16_383)] {
        if let Some(node) = source.node(native)? {
            let mut breaks = Vec::new();
            for brk in node.children.iter().filter(|n| n.is_main("brk")) {
                if !boolean(Some(brk),"man",false)? { continue; }
                let id = number(brk,"id")?.filter(|n| n.fract() == 0.0 && *n >= 1.0 && *n <= max as f64).ok_or_else(|| invalid("invalid manual page break"))? as u32;
                breaks.push(id);
                let limit = if key == "rowBreaks" {16_383.0} else {1_048_575.0};
                if number(brk,"min")?.is_some_and(|min| min != 0.0) || number(brk,"max")?.is_some_and(|max| max != limit) { unresolved.push("SHEET_PRINT_NATIVE_PARTIAL_BREAK".into()); }
            } breaks.sort_unstable(); breaks.dedup(); settings[key] = json!(breaks);
        }
    }
    if let Some(areas) = source.defined_names.get(contract::PRINT_AREA) {
        match parse_areas(areas,owner) { Some(areas) => settings["printAreas"] = json!(areas),None => unresolved.push("SHEET_PRINT_NATIVE_DYNAMIC_AREA".into()) }
    }
    if let Some(titles) = source.defined_names.get(contract::PRINT_TITLES) {
        if !parse_titles(titles,owner,&mut settings) { unresolved.push("SHEET_PRINT_NATIVE_DYNAMIC_TITLES".into()); }
    }
    unresolved.sort(); unresolved.dedup(); Ok((settings,unresolved))
}
fn header_fields(source: &str) -> ([String;3],bool) {
    let mut result = [String::new(),String::new(),String::new()]; let mut section = 1usize; let mut chars = source.chars().peekable(); let mut unknown = false;
    while let Some(ch) = chars.next() {
        if ch != '&' { result[section].push(ch); continue; }
        match chars.next() {
            Some('L') => section = 0, Some('C') => section = 1, Some('R') => section = 2, Some('&') => result[section].push('&'),
            Some(code @ ('P'|'N'|'F'|'A'|'D'|'T')) => result[section].push_str(match code {'P'=>"@Page",'N'=>"@TotalPage",'F'=>"@WorkbookTitle",'A'=>"@WorksheetTitle",'D'=>"@DateA",_=>"@TimeA"}),
            Some('"') => { unknown = true; for ch in chars.by_ref() { if ch == '"' { break; } } },
            Some(ch) if ch.is_ascii_digit() => { unknown = true; while chars.peek().is_some_and(char::is_ascii_digit) { chars.next(); } },
            Some('K') => { unknown = true; for _ in 0..6 { chars.next(); } },
            _ => unknown = true,
        }
    } (result,unknown)
}
fn union(source: &str) -> Option<Vec<&str>> {
    let mut parts = Vec::new(); let mut quoted = false; let mut start = 0usize; let mut chars = source.char_indices().peekable();
    while let Some((index,ch)) = chars.next() { if ch == '\'' { if quoted && chars.peek().is_some_and(|(_,ch)| *ch == '\'') { chars.next(); } else { quoted = !quoted; } }
        else if ch == ',' && !quoted { parts.push(source[start..index].trim()); start = index + 1; } }
    if quoted { return None; } parts.push(source[start..].trim()); Some(parts)
}
fn coordinate(source: &str) -> Option<(u32,u32)> {
    let source = source.replace('$',""); let split = source.find(|ch:char| ch.is_ascii_digit())?; let (column,row) = source.split_at(split);
    if column.is_empty() || column.len() > 3 || !column.bytes().all(|b| b.is_ascii_alphabetic()) { return None; }
    let col = column.bytes().try_fold(0u32,|n,ch| n.checked_mul(26)?.checked_add(u32::from(ch.to_ascii_uppercase() - b'A' + 1)))?.checked_sub(1)?;
    let row = row.parse::<u32>().ok()?.checked_sub(1)?; (row <= 1_048_575 && col <= 16_383).then_some((row,col))
}
fn local_reference<'a>(source: &'a str,owner: &str) -> Option<&'a str> {
    let (sheet,reference) = source.rsplit_once('!')?;
    let sheet = sheet.strip_prefix('\'').and_then(|v| v.strip_suffix('\'')).unwrap_or(sheet).replace("''","'");
    sheet.eq_ignore_ascii_case(owner).then_some(reference)
}
fn parse_areas(source: &str,owner: &str) -> Option<Vec<Value>> {
    let mut areas = Vec::new();
    for item in union(source.trim_start_matches('='))? { let reference = local_reference(item,owner)?;
        let (first,last) = reference.split_once(':').unwrap_or((reference,reference));
        let ((start_row,start_col),(end_row,end_col)) = if let (Some(first),Some(last)) = (coordinate(first),coordinate(last)) { (first,last) }
        else if let (Some((_,first)),Some((_,last))) = (coordinate(&format!("{first}1")),coordinate(&format!("{last}1"))) { ((0,first),(1_048_575,last)) }
        else { let first = first.trim_start_matches('$').parse::<u32>().ok()?.checked_sub(1)?; let last = last.trim_start_matches('$').parse::<u32>().ok()?.checked_sub(1)?; ((first,0),(last,16_383)) };
        let range = json!({"startRow":start_row,"endRow":end_row,"startCol":start_col,"endCol":end_col}); contract::range(&range).ok()?; areas.push(range);
    } Some(areas)
}
fn parse_titles(source: &str,owner: &str,settings: &mut Value) -> bool {
    let Some(parts) = union(source.trim_start_matches('=')) else { return false; };
    let mut pending = BTreeMap::new();
    for item in parts {
        let Some(reference) = local_reference(item,owner) else { return false; }; let Some((first,last)) = reference.split_once(':') else { return false; };
        let first = first.trim_start_matches('$'); let last = last.trim_start_matches('$');
        let (key,start,end) = if let (Ok(start),Ok(end)) = (first.parse::<u32>(),last.parse::<u32>()) {
            if start == 0 || end < start || end > 1_048_576 { return false; } ("repeatRows",start - 1,end - 1)
        } else {
            let (Some((_,start)),Some((_,end))) = (coordinate(&format!("{first}1")),coordinate(&format!("{last}1"))) else { return false; };
            if end < start { return false; } ("repeatColumns",start,end)
        };
        if pending.insert(key,json!({"start":start,"end":end})).is_some() { return false; }
    }
    for (key,value) in pending { settings[key] = value; } true
}
