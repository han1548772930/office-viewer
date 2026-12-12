//! Author print settings, native SpreadsheetML fragments and freshness guards.
//! Physical measurements use CSS pixels (96 per inch), never device pixels.
use std::{collections::{BTreeMap, BTreeSet}, io::BufRead};
use serde::{Deserialize, Serialize};
use serde_json::{Value, Map, json};
use crate::conditional_format_xml::{self as xml, Element, XmlSelectionLimits, MAIN_NAMESPACE};
#[path = "sheet_print_resources.rs"]
mod resources;
pub use resources::{HeaderFooterDrawing,HeaderFooterImage,VML_CONTENT_TYPE,DRAWING_CONTENT_TYPE};

pub const NAMESPACE: &str = "urn:office-studio:sheet-print:1";
pub const PART_NAME: &str = "customXml/officeSheetPrint.xml";
pub const MAX_SETTINGS_BYTES: usize = 32 * 1024 * 1024;
pub const MAX_SOURCE_BYTES: usize = 64 * 1024 * 1024;
pub const MAX_NATIVE_BYTES: usize = 16 * 1024 * 1024;
pub const MAX_PRINTER_BYTES: usize = 8 * 1024 * 1024;
pub const REL_NAMESPACE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
pub const STRICT_REL_NAMESPACE: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";
pub const PRINTER_CONTENT_TYPE: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings";
pub const NODE_NAMES: &[&str] = &["pageSetUpPr", "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks", "legacyDrawingHF", "drawingHF"];
pub const PRINT_AREA: &str = "_xlnm.Print_Area";
pub const PRINT_TITLES: &str = "_xlnm.Print_Titles";
fn invalid(detail: &str) -> String { format!("SHEET_PRINT_INVALID: {detail}") }

pub fn budget<T: Serialize + ?Sized>(value: &T, maximum: usize) -> Result<(), String> {
    struct Count { used: usize, maximum: usize }
    impl std::io::Write for Count {
        fn write(&mut self, bytes: &[u8]) -> std::io::Result<usize> {
            self.used = self.used.saturating_add(bytes.len());
            if self.used > self.maximum { return Err(std::io::Error::other("print source exceeds its byte budget")); }
            Ok(bytes.len())
        }
        fn flush(&mut self) -> std::io::Result<()> { Ok(()) }
    }
    serde_json::to_writer(Count { used: 0, maximum }, value).map_err(|error| format!("SHEET_PRINT_LIMIT: {error}"))
}
pub fn default_layout() -> Value { json!({"area":"CurrentSheet","subUnitIds":[],"paperSize":"A4","direction":"Portrait","scale":"Origin","customScale":1,
    "freeze":["Row","Column"],"margin":"Normal","maxRowsEachPage":null,"maxColumnsEachPage":null,
    "marginCustom":{"top":0,"right":0,"bottom":0,"left":0},"pageOrder":"overThenDown"}) }
pub fn default_render() -> Value { json!({"gridlines":true,"hAlign":"Middle","vAlign":"Start","headerFooter":[],
    "headerFooterSetting":{"topLeft":"","topCenter":"","topRight":"","bottomLeft":"","bottomCenter":"","bottomRight":""},
    "isCustomHeaderFooter":false,"rowColumnHeadings":false,"includeHiddenRows":false,"includeHiddenColumns":false}) }
pub fn merge(base: &Value, overrides: Option<&Value>) -> Value {
    let mut result = base.clone();
    if let Some(overrides) = overrides.and_then(Value::as_object) { for (key, value) in overrides { result[key] = value.clone(); } }
    result
}
/// Native projections do not duplicate global print targets or embedded
/// watermark media once per sheet. These remain in the single author source.
pub fn projection_config(base: &Value, overrides: Option<&Value>, omitted: &[&str]) -> Value {
    let mut result = Map::new();
    for source in [Some(base),overrides].into_iter().flatten().filter_map(Value::as_object) {
        for (key,value) in source { if !omitted.contains(&key.as_str()) { result.insert(key.clone(),value.clone()); } }
    } Value::Object(result)
}
fn object<'a>(value: &'a Value, keys: &[&str]) -> Result<&'a Map<String, Value>, String> {
    let object = value.as_object().ok_or_else(|| invalid("expected an object"))?;
    if object.keys().any(|key| !keys.contains(&key.as_str())) { return Err(invalid("unknown field")); } Ok(object)
}
fn member(value: &Value, choices: &[&str]) -> Result<(), String> {
    if !value.as_str().is_some_and(|value| choices.contains(&value)) { return Err(invalid("unknown option")); } Ok(())
}
fn number(value: &Value, min: f64, max: f64, integer: bool) -> Result<(), String> {
    if !value.as_f64().is_some_and(|n| n.is_finite() && n >= min && n <= max && (!integer || n.fract() == 0.0)) { return Err(invalid("number outside valid bounds")); } Ok(())
}
fn text(value: &Value, max: usize) -> Result<(), String> {
    if !value.as_str().is_some_and(|text| text.encode_utf16().count() <= max) { return Err(invalid("invalid or oversized text")); } Ok(())
}
fn list(value: &Value, choices: &[&str]) -> Result<(), String> {
    let values = value.as_array().ok_or_else(|| invalid("expected an array"))?; let mut seen = BTreeSet::new();
    for value in values { member(value, choices)?; if !seen.insert(value.as_str()) { return Err(invalid("duplicate option")); } } Ok(())
}
pub fn range(value: &Value) -> Result<(), String> {
    object(value, &["startRow","endRow","startCol","endCol"])?;
    for (start, end, max) in [("startRow","endRow",1_048_575.0),("startCol","endCol",16_383.0)] {
        number(&value[start], 0.0, max, true)?; number(&value[end], value[start].as_f64().unwrap(), max, true)?;
    } Ok(())
}
fn margins(value: &Value) -> Result<(), String> {
    object(value, &["top","right","bottom","left"])?; for key in ["top","right","bottom","left"] { number(&value[key], 0.0, 5000.0, false)?; } Ok(())
}
pub fn normalize_layout(value: &Value) -> Result<Value, String> {
    const KEYS: &[&str] = &["area","subUnitIds","paperSize","direction","scale","customScale","fitToPages","freeze","margin","pageSizeCustom","maxRowsEachPage","maxColumnsEachPage","marginCustom","pageOrder"];
    object(value, KEYS)?; let result = merge(&default_layout(), Some(value));
    member(&result["area"], &["CurrentSheet","Workbook","CurrentSelection","AllSelection"])?;
    let targets = result["subUnitIds"].as_array().filter(|list| list.len() <= 2048).ok_or_else(|| invalid("invalid sheet targets"))?;
    for target in targets {
        let id = if target.is_string() { target } else { object(target, &["id","range"])?; range(&target["range"])?; &target["id"] };
        text(id, 1024)?; if id.as_str().unwrap().trim().is_empty() { return Err(invalid("empty target ID")); }
    }
    member(&result["paperSize"], &["A3","A4","A5","B4","B5","Letter","Tabloid","Legal","Statement","Executive","Folio"])?;
    member(&result["direction"], &["Portrait","Landscape"])?; member(&result["scale"], &["Origin","FitWidth","FitHeight","FitPage","FitPages","Custom"])?;
    number(&result["customScale"], 0.01, 4.0, false)?; list(&result["freeze"], &["Row","Column"])?;
    if let Some(fit) = result.get("fitToPages") {
        object(fit, &["width", "height"])?;
        for key in ["width", "height"] {
            number(&fit[key], 0.0, f64::from(u32::MAX), true)?;
        }
        if fit["width"].as_f64() == Some(0.0) && fit["height"].as_f64() == Some(0.0) {
            return Err(invalid("at least one fit page axis must be constrained"));
        }
    }
    member(&result["margin"], &["Normal","Narrow","Wide","None","Custom"])?; margins(&result["marginCustom"])?;
    member(&result["pageOrder"], &["downThenOver","overThenDown"])?;
    for (key, max) in [("maxRowsEachPage",1_048_576.0),("maxColumnsEachPage",16_384.0)] { if !result[key].is_null() { number(&result[key], 1.0, max, true)?; } }
    if let Some(size) = result.get("pageSizeCustom") { object(size, &["w","h"])?; for key in ["w","h"] { number(&size[key], 100.0, 10000.0, false)?; } }
    let (w, h) = paper_pixels(&result); let m = effective_margins(&result);
    if m[0] + m[2] >= h || m[1] + m[3] >= w { return Err(invalid("margins leave no printable space")); } Ok(result)
}
pub fn normalize_render(value: &Value) -> Result<Value, String> {
    object(value, &["gridlines","hAlign","vAlign","headerFooter","headerFooterSetting","isCustomHeaderFooter","watermark","rowColumnHeadings","includeHiddenRows","includeHiddenColumns"])?;
    let result = merge(&default_render(), Some(value));
    for key in ["gridlines","isCustomHeaderFooter","rowColumnHeadings","includeHiddenRows","includeHiddenColumns"] { if !result[key].is_boolean() { return Err(invalid("invalid print flag")); } }
    for key in ["hAlign","vAlign"] { member(&result[key], &["Start","End","Middle"])?; }
    list(&result["headerFooter"], &["PageSize","WorkbookTitle","WorksheetTitle","Date","Time"])?;
    const FIELDS: &[&str] = &["topLeft","topCenter","topRight","bottomLeft","bottomCenter","bottomRight"];
    object(&result["headerFooterSetting"], FIELDS)?; for key in FIELDS { text(&result["headerFooterSetting"][*key], 16384)?; }
    if let Some(watermark) = result.get("watermark").filter(|v| !v.is_null()) {
        let model: crate::sheet_watermark::Watermark = serde_json::from_value(watermark.clone()).map_err(|error| invalid(&error.to_string()))?; model.validate()?;
    } Ok(result)
}
pub fn normalize(mut value: Value) -> Result<Value, String> {
    fn structure(value: &Value, depth: usize, nodes: &mut usize) -> Result<(), String> {
        *nodes += 1; if *nodes > 100_000 || depth > 32 { return Err("SHEET_PRINT_LIMIT: settings exceed structure budget".into()); }
        match value { Value::Array(items) => for item in items { structure(item, depth + 1, nodes)?; }, Value::Object(items) => {
            *nodes += items.len(); for item in items.values() { structure(item, depth + 1, nodes)?; }
        }, _ => {} } Ok(())
    }
    structure(&value, 0, &mut 0)?; budget(&value, MAX_SETTINGS_BYTES)?;
    object(&value, &["version","layout","render","sheets"])?; if value["version"] != 1 { return Err(invalid("unsupported settings version")); }
    value["layout"] = normalize_layout(value.get("layout").filter(|v| !v.is_null()).unwrap_or(&json!({})))?;
    value["render"] = normalize_render(value.get("render").filter(|v| !v.is_null()).unwrap_or(&json!({})))?;
    if let Some(sheets) = value.get("sheets") {
        let sheets = sheets.as_object().filter(|v| v.len() <= 2048).ok_or_else(|| invalid("invalid sheet settings"))?;
        for (id, settings) in sheets {
            if id.trim().is_empty() || id.encode_utf16().count() > 1024 || ["__proto__","prototype","constructor"].contains(&id.as_str()) { return Err(invalid("invalid sheet ID")); }
            object(settings, &["layout","render","printAreas","repeatRows","repeatColumns","rowBreaks","columnBreaks","firstPageNumber","printErrors","cellComments","blackAndWhite","draft"])?;
            if let Some(layout) = settings.get("layout") {
                if layout.get("area").is_some() || layout.get("subUnitIds").is_some() { return Err(invalid("sheet layout cannot change output scope")); }
                normalize_layout(&merge(&value["layout"], Some(layout)))?;
                // Validate the partial object itself before merging; arrays/null must not silently disappear.
                if !layout.is_object() { return Err(invalid("invalid sheet layout")); }
            }
            if let Some(render) = settings.get("render") { if !render.is_object() { return Err(invalid("invalid sheet render")); } normalize_render(&merge(&value["render"], Some(render)))?; }
            if let Some(areas) = settings.get("printAreas") {
                for area in areas.as_array().filter(|v| v.len() <= 1024).ok_or_else(|| invalid("invalid print areas"))? { range(area)?; }
            }
            for (key, max) in [("repeatRows",1_048_575.0),("repeatColumns",16_383.0)] {
                if let Some(axis) = settings.get(key) { object(axis, &["start","end"])?; number(&axis["start"], 0.0, max, true)?; number(&axis["end"], axis["start"].as_f64().unwrap(), max, true)?; }
            }
            for (key, max) in [("rowBreaks",1_048_575.0),("columnBreaks",16_383.0)] {
                if let Some(breaks) = settings.get(key) { for n in breaks.as_array().filter(|v| v.len() <= 10000).ok_or_else(|| invalid("invalid manual breaks"))? { number(n, 1.0, max, true)?; } }
            }
            for key in ["blackAndWhite", "draft"] {
                if settings.get(key).is_some_and(|flag| !flag.is_boolean()) {
                    return Err(invalid("invalid sheet printer flag"));
                }
            }
            if let Some(comments) = settings.get("cellComments") {
                member(comments, &["none", "asDisplayed", "atEnd"])?;
            }
            if let Some(errors) = settings.get("printErrors") {
                member(errors, &["displayed", "blank", "dash", "NA"])?;
            }
            if let Some(first) = settings.get("firstPageNumber") { number(first, 1.0, 32767.0, true)?; }
        }
    } budget(&value, MAX_SETTINGS_BYTES)?; Ok(value)
}
pub fn paper_code(name: &str) -> u32 { match name { "Letter" => 1, "Tabloid" => 3, "Legal" => 5, "Statement" => 6, "Executive" => 7, "A3" => 8, "A5" => 11, "B4" => 12, "B5" => 13, "Folio" => 14, _ => 9 } }
pub fn paper_name(code: u32) -> Option<&'static str> { Some(match code { 1 => "Letter", 3 => "Tabloid", 5 => "Legal", 6 => "Statement", 7 => "Executive", 8 => "A3", 9 => "A4", 11 => "A5", 12 => "B4", 13 => "B5", 14 => "Folio", _ => return None }) }
pub fn paper_pixels(layout: &Value) -> (f64, f64) {
    let (w, h): (f64,f64) = if let Some(size) = layout.get("pageSizeCustom") { (size["w"].as_f64().unwrap_or(794.0), size["h"].as_f64().unwrap_or(1124.0)) }
    else { match layout["paperSize"].as_str().unwrap_or("A4") { "A3" => (1123.0,1587.0), "A5" => (559.0,794.0), "B4" => (944.0,1344.0), "B5" => (665.0,944.0),
        "Letter" => (816.0,1056.0), "Tabloid" => (1056.0,1632.0), "Legal" => (816.0,1344.0), "Statement" => (528.0,816.0), "Executive" => (696.0,1008.0), "Folio" => (816.0,1248.0), _ => (794.0,1124.0) } };
    if layout["direction"] == "Landscape" { (w.max(h), w.min(h)) } else { (w.min(h), w.max(h)) }
}
pub fn effective_margins(layout: &Value) -> [f64;4] { match layout["margin"].as_str().unwrap_or("Normal") {
    "Narrow" => [56.0,19.0,56.0,19.0], "Wide" => [75.0;4], "None" => [0.0;4], "Custom" => ["top","right","bottom","left"].map(|key| layout["marginCustom"][key].as_f64().unwrap_or(0.0)), _ => [56.0,53.0,56.0,53.0] } }

#[derive(Debug, Default, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct NativePrint {
    pub version: u32, pub nodes: BTreeMap<String, String>, pub defined_names: BTreeMap<String, String>,
    #[serde(default, skip_serializing_if = "Option::is_none")] pub printer_settings: Option<PrinterSettings>,
    #[serde(default, skip_serializing_if = "Option::is_none")] pub header_footer_drawing: Option<HeaderFooterDrawing>,
    #[serde(default, skip_serializing_if = "Option::is_none")] pub header_footer_drawingml: Option<HeaderFooterDrawing>,
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct PrinterSettings { pub relationship_id: String, pub data_base64: String, pub fingerprint: String }
impl PrinterSettings {
    pub fn bytes(&self) -> Result<Vec<u8>,String> {
        if self.relationship_id.is_empty() || self.relationship_id.len() > 1024 || self.data_base64.len() > MAX_PRINTER_BYTES.div_ceil(3) * 4 { return Err(invalid("invalid printer settings source")); }
        let bytes = crate::document_custom_xml::decode_resource(&self.data_base64)?;
        if bytes.len() > MAX_PRINTER_BYTES || crate::sheet_watermark::media_fingerprint(&bytes) != self.fingerprint { return Err(invalid("printer settings bytes do not match their current source")); } Ok(bytes)
    }
}
impl NativePrint {
    pub fn empty() -> Self { Self { version: 1, ..Self::default() } }
    pub fn node(&self, name: &str) -> Result<Option<Element>, String> { self.nodes.get(name).map(|text| xml::parse(text)).transpose() }
    pub fn validate(&self) -> Result<(), String> {
        budget(self, MAX_NATIVE_BYTES)?;
        if self.version != 1 || self.nodes.keys().any(|key| !NODE_NAMES.contains(&key.as_str())) || self.defined_names.keys().any(|key| ![PRINT_AREA,PRINT_TITLES].contains(&key.as_str())) { return Err(invalid("invalid native print source")); }
        for (key, source) in &self.nodes { let node = xml::parse(source)?; if !node.is_main(key) || node.namespace.is_empty() { return Err(invalid("foreign native print namespace")); } }
        if let Some(settings) = &self.printer_settings { settings.bytes()?; }
        if let Some(drawing) = &self.header_footer_drawing { drawing.validate()?; if drawing.is_drawingml()? { return Err(invalid("legacy header/footer owner requires VML")); } }
        if let Some(drawing) = &self.header_footer_drawingml { drawing.validate()?; if !drawing.is_drawingml()? { return Err(invalid("DrawingML header/footer owner requires a DrawingML part")); } }
        Ok(())
    }
    pub fn fingerprint(&self) -> Result<String, String> {
        self.validate()?;
        for (name,expected) in [("pageSetup",self.printer_settings.as_ref().map(|source| source.relationship_id.as_str())),
            ("legacyDrawingHF",self.header_footer_drawing.as_ref().map(|source| source.relationship_id.as_str())),
            ("drawingHF",self.header_footer_drawingml.as_ref().map(|source| source.relationship_id.as_str()))] {
            let node = self.node(name)?;
            let id = node.as_ref().and_then(|node| node.attribute_ns(REL_NAMESPACE,"id").or_else(|| node.attribute_ns(STRICT_REL_NAMESPACE,"id")));
            if id != expected { return Err(invalid("native print resource relationship and owned bytes disagree")); }
        }
        let mut root = Element::new(NAMESPACE, "printProjection");
        for name in NODE_NAMES { if let Some(node) = self.node(name)? { root.push(node); } }
        for (name, text) in &self.defined_names { let mut node = Element::new(NAMESPACE,"definedName"); node.set_attr("name",name); node.set_text(text); root.push(node); }
        if let Some(settings) = &self.printer_settings { let mut node = Element::new(NAMESPACE,"printerSettings"); node.set_attr("relationshipId",&settings.relationship_id); node.set_text(&settings.fingerprint); root.push(node); }
        if let Some(drawing) = &self.header_footer_drawing { root.push(drawing.fingerprint_node()?); }
        if let Some(drawing) = &self.header_footer_drawingml { let mut node = drawing.fingerprint_node()?; node.set_attr("format","drawingml"); root.push(node); }
        Ok(root.fingerprint())
    }
}
pub fn read_worksheet<R: BufRead>(input: R) -> Result<NativePrint, String> {
    let limits = XmlSelectionLimits { total_bytes: MAX_NATIVE_BYTES, ..XmlSelectionLimits::default() };
    let selected = xml::extract(input, limits, |path, node| Ok(
        path.len() == 2 && (path[0].is_main("worksheet") || path[0].is_main("chartsheet")) && node.is_main(&node.name) && NODE_NAMES.contains(&node.name.as_str()) && node.name != "pageSetUpPr"
        || path.len() == 3 && path[0].is_main("worksheet") && path[1].is_main("sheetPr") && node.is_main("pageSetUpPr")))?;
    if !(selected.root.is_main("worksheet") || selected.root.is_main("chartsheet")) || selected.root.namespace.is_empty() { return Err(invalid("invalid worksheet/chartsheet root")); }
    let mut source = NativePrint::empty();
    for node in selected.fragments { if source.nodes.insert(node.name.clone(), node.render()).is_some() { return Err(invalid("duplicate native print node")); } }
    source.validate()?; Ok(source)
}
pub fn normalize_namespace(node: &mut Element) {
    if node.namespace == xml::STRICT_MAIN_NAMESPACE { node.namespace = MAIN_NAMESPACE.into(); }
    for (key, value) in &mut node.attrs { if (key == "xmlns" || key.starts_with("xmlns:")) && value == xml::STRICT_MAIN_NAMESPACE { *value = MAIN_NAMESPACE.into(); } }
    for child in &mut node.children { normalize_namespace(child); }
}
#[derive(Debug, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct PrintProjection {
    pub office_sheet_id: u32, pub author_sheet_id: String, pub fingerprint: String,
    #[serde(default, skip_serializing_if = "Vec::is_empty")] pub unresolved: Vec<String>,
}
#[derive(Debug, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct PrintSource {
    pub version: u32, pub author: Value, pub projections: Vec<PrintProjection>,
    /// Stale authors remain inspectable source data; they never drive printing.
    #[serde(default, skip_serializing_if = "Vec::is_empty")] pub retained_authors: Vec<Value>,
}
impl PrintSource {
    pub fn validate(&self) -> Result<(), String> {
        // Validate without changing the frozen author data used by the writer.
        normalize(self.author.clone())?; budget(self, MAX_SETTINGS_BYTES * 2 + 1024 * 1024)?;
        if self.retained_authors.len() > 16 { return Err("SHEET_PRINT_LIMIT: too many retained print authors".into()); }
        for author in &self.retained_authors { normalize(author.clone())?; }
        let mut native = BTreeSet::new(); let mut author = BTreeSet::new();
        if self.version != 1 || self.projections.is_empty() || self.projections.len() > 2048 { return Err(invalid("invalid print projections")); }
        for item in &self.projections {
            if item.office_sheet_id == 0 || item.author_sheet_id.trim().is_empty() || item.author_sheet_id.len() > 4096 || !native.insert(item.office_sheet_id) || !author.insert(&item.author_sheet_id)
                || item.fingerprint.len() != 16 || !item.fingerprint.bytes().all(|b| b.is_ascii_hexdigit()) { return Err(invalid("invalid print projection identity")); }
            if item.unresolved.len() > 128 || item.unresolved.iter().any(|code| code.len() > 256) { return Err(invalid("invalid native print diagnostics")); }
        } Ok(())
    }
    pub fn to_xml(&self) -> Result<String, String> {
        self.validate()?; let json = crate::xml_json::text(self).map_err(|error| invalid(&error.to_string()))?;
        let mut node = Element::new(NAMESPACE,"sheetPrint"); node.set_attr("version","1"); node.set_text(json);
        if node.rendered_size() > MAX_SOURCE_BYTES { return Err("SHEET_PRINT_LIMIT: print source XML exceeds budget".into()); } Ok(node.render())
    }
    pub fn from_xml(text: &str) -> Result<Self, String> {
        if text.len() > MAX_SOURCE_BYTES { return Err("SHEET_PRINT_LIMIT: print source XML exceeds budget".into()); }
        // The generic fragment parser has its own 16-MiB limit. Print sources can
        // embed images; stream only the text content through quick-xml instead.
        use quick_xml::{NsReader, events::Event, name::ResolveResult, XmlVersion};
        let mut reader = NsReader::from_str(text); reader.config_mut().enable_all_checks(true);
        let mut open = false; let mut closed = false; let mut state = String::new();
        loop { match reader.read_event().map_err(|e| invalid(&e.to_string()))? {
            Event::Start(node) if !open && !closed => {
                if node.local_name().as_ref() != "sheetPrint" || !matches!(reader.resolver().resolve_element(node.name()).0, ResolveResult::Bound(ns) if ns.as_ref() == NAMESPACE) { return Err(invalid("invalid print source root")); }
                let mut version = None;
                for attr in node.attributes() { let attr = attr.map_err(|e| invalid(&e.to_string()))?; let name = attr.key.as_ref();
                    if name == "xmlns" || name.starts_with("xmlns:") { continue; }
                    if name != "version" || version.is_some() { return Err(invalid("invalid print source attributes")); }
                    version = Some(attr.normalized_value(quick_xml::XmlVersion::Implicit1_0).map_err(|e| invalid(&e.to_string()))?.into_owned());
                }
                if version.as_deref() != Some("1") { return Err(invalid("unsupported print source version")); }
                open = true;
            },
            Event::Text(value) if open => state.push_str(&value.xml_content(XmlVersion::Implicit1_0)),
            Event::GeneralRef(value) if open => {
                let resolved = value.resolve_char_ref().map_err(|e| invalid(&e.to_string()))?.map(|ch| ch.to_string())
                    .or_else(|| quick_xml::escape::resolve_xml_entity(value.as_ref()).map(str::to_owned)).ok_or_else(|| invalid("unknown XML entity"))?;
                state.push_str(&resolved);
            },
            Event::End(_) if open => { open = false; closed = true; },
            Event::Text(value) if value.xml_content(XmlVersion::Implicit1_0).trim().is_empty() => {},
            Event::Decl(_) | Event::Comment(_) => {}, Event::Eof => break,
            _ => return Err(invalid("invalid print source content")),
        } if state.len() > MAX_SETTINGS_BYTES * 2 + 1024 * 1024 { return Err("SHEET_PRINT_LIMIT: print source JSON exceeds budget".into()); } }
        if open || !closed { return Err(invalid("incomplete print source")); }
        let result: Self = serde_json::from_str(&state).map_err(|e| invalid(&e.to_string()))?; result.validate()?; Ok(result)
    }
}

#[cfg(test)]
#[path = "sheet_print_tests.rs"]
mod tests;
