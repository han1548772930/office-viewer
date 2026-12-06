//! Native Word watermark import. Identification requires an actual header
//! owner plus compatible VML content/placement; a drawing name is not proof.
//! Supported shapes become editable author rules before the one Duke parse.
//! Every unresolved shape keeps its native package bytes and an explicit reason.
use std::{collections::{BTreeMap, BTreeSet}, io::{Read, Seek}};
use office_io_common::{
    chart_xml::{self, Node},
    document_content_controls::{word, word_attribute},
    document_custom_xml as opc,
    document_watermark as contract,
    sheet_watermark::{image_dimensions, media_fingerprint},
};
use serde_json::{Value, json};
use zip::ZipArchive;
use crate::{
    document_format_sidecar::{Element, parse_xml},
    document_native_xml::{complete_fragment, scope},
    document_watermark::{DocumentWatermarkRestoration, Names, sanitize_package},
};

#[cfg(test)]
#[path = "document_native_watermark_tests.rs"]
mod tests;
#[path = "document_native_drawing_watermark.rs"]
mod drawing;
#[path = "document_native_watermark_measure.rs"]
mod measurement;
#[path = "document_native_watermark_compatibility.rs"]
mod compatibility;
#[path = "document_native_watermark_placement.rs"]
mod placement;

const VML: &str = "urn:schemas-microsoft-com:vml";
const OFFICE: &str = "urn:schemas-microsoft-com:office:office";
const WORD_VML: &str = "urn:schemas-microsoft-com:office:word";
const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const STRICT_REL: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";
const MAX_RULES: usize = 256;
const MAX_SOURCE: usize = 16 * 1024 * 1024;
const MAX_IMAGE: usize = 5 * 1024 * 1024;

fn invalid(detail: &str) -> String { format!("DOCX_NATIVE_WATERMARK: {detail}") }
fn child<'a>(node: &'a Node, ns: &str, name: &str) -> Option<&'a Node> {
    node.children.iter().find(|node| node.name == name && node.namespace.as_deref() == Some(ns))
}
fn false_value(value: Option<&str>) -> bool { matches!(value, Some("0" | "false" | "off" | "f")) }
fn true_value(value: Option<&str>) -> bool { matches!(value, Some("1" | "true" | "on" | "t")) }
fn relationship_attribute<'a>(node: &'a Node, name: &str) -> Option<&'a str> {
    node.attribute_ns(contract::REL_NS, name).or_else(|| node.attribute_ns(STRICT_REL, name))
}

/// Parse only the bounded style declaration vocabulary needed for VML.
/// Semicolons inside quoted family names are not declaration separators.
fn style(value: &str) -> Result<BTreeMap<String, String>, String> {
    if value.len() > 32_768 { return Err(invalid("styleBudget")); }
    let mut result = BTreeMap::new();
    let mut start = 0; let mut quote = None; let mut escaped = false;
    for (offset, character) in value.char_indices().chain(std::iter::once((value.len(), ';'))) {
        if escaped { escaped = false; continue; }
        if character == '\\' && quote.is_some() { escaped = true; continue; }
        if matches!(character, '"' | '\'') {
            if quote == Some(character) { quote = None; }
            else if quote.is_none() { quote = Some(character); }
        }
        if character != ';' || quote.is_some() { continue; }
        let declaration = value[start..offset].trim(); start = offset + 1;
        if declaration.is_empty() { continue; }
        let (name, value) = declaration.split_once(':').ok_or_else(|| invalid("invalidStyleDeclaration"))?;
        result.insert(name.trim().to_ascii_lowercase(), value.trim().to_owned());
    }
    if quote.is_some() { return Err(invalid("unclosedStyleString")); }
    Ok(result)
}
fn length(value: &str) -> Result<f64, String> {
    let value = value.trim().to_ascii_lowercase();
    let (number, factor) = if let Some(value) = value.strip_suffix("pt") { (value, 96.0 / 72.0) }
        else if let Some(value) = value.strip_suffix("px") { (value, 1.0) }
        else if let Some(value) = value.strip_suffix("in") { (value, 96.0) }
        else if let Some(value) = value.strip_suffix("cm") { (value, 96.0 / 2.54) }
        else if let Some(value) = value.strip_suffix("mm") { (value, 96.0 / 25.4) }
        else if value == "0" { ("0", 1.0) }
        else { return Err(invalid("unsupportedLengthUnit")); };
    number.parse::<f64>().ok().map(|value| value * factor).filter(|value| value.is_finite() && value.abs() <= 100_000.0)
        .ok_or_else(|| invalid("invalidNativeLength"))
}
fn opacity(value: Option<&str>) -> Result<f64, String> {
    let Some(value) = value else { return Ok(1.0); };
    let (number, factor) = if let Some(value) = value.strip_suffix('%') { (value, 0.01) }
        else if let Some(value) = value.strip_suffix('f') { (value, 1.0 / 65_536.0) } else { (value, 1.0) };
    number.parse::<f64>().ok().map(|value| value * factor).filter(|value| value.is_finite() && (0.0..=1.0).contains(value))
        .ok_or_else(|| invalid("invalidNativeOpacity"))
}

#[derive(Clone, Copy)]
struct Geometry { width: f64, height: f64, left: f64, top: f64, right: f64, bottom: f64 }
fn geometry(section: &Node) -> Result<Geometry, String> {
    let size = section.children.iter().find(|node| word(node, "pgSz")).ok_or_else(|| invalid("missingNativePageSize"))?;
    let margins = section.children.iter().find(|node| word(node, "pgMar")).ok_or_else(|| invalid("missingNativePageMargins"))?;
    let pixels = |node: &Node, key: &str| word_attribute(node, key).map(measurement::twips).transpose()?.map(|value| value / 15.0)
        .filter(|value| value.is_finite() && value.abs() <= 100_000.0).ok_or_else(|| invalid("missingNativePageMeasurement"));
    let result = Geometry { width: pixels(size, "w")?, height: pixels(size, "h")?, left: pixels(margins, "left")?, top: pixels(margins, "top")?,
        right: pixels(margins, "right")?, bottom: pixels(margins, "bottom")? };
    if result.width <= 0.0 || result.height <= 0.0 || result.width <= result.left + result.right || result.height <= result.top + result.bottom {
        return Err(invalid("invalidNativePageArea"));
    }
    Ok(result)
}
#[derive(Clone)]
struct AlternateCarrier<'a> { source: &'a Element, native: &'a Node, namespaces: BTreeMap<String,String>, retained_reason: Option<String> }
struct Shape<'a> { source: &'a Element, native: &'a Node, namespaces: BTreeMap<String, String>, gallery: bool, grouped: bool, alternate: Option<AlternateCarrier<'a>> }
fn shapes<'a>(source: &'a Element, native: &'a Node, inherited: &BTreeMap<String, String>, gallery: bool, grouped: bool, alternate: Option<AlternateCarrier<'a>>,
    result: &mut Vec<Shape<'a>>, types: &mut BTreeMap<String, Option<(&'a Element, &'a Node, BTreeMap<String, String>)>>) -> Result<(), String> {
    if source.children.len() != native.children.len() { return Err(invalid("nativeSourceTreeMismatch")); }
    let namespaces = scope(source, inherited);
    let gallery = gallery || word(native, "sdt") && native.descendants("docPartGallery").iter()
        .any(|node| word(node, "docPartGallery") && word_attribute(node, "val") == Some("Watermarks"));
    let grouped = grouped || native.namespace.as_deref() == Some(VML) && native.name == "group";
    if native.namespace.as_deref()==Some(MC) && native.name=="AlternateContent" {
        match compatibility::selected(source,native,&namespaces) {
            Ok(Some(index)) => {
                let carrier=alternate.or_else(||Some(AlternateCarrier { source,native,namespaces:namespaces.clone(), retained_reason:None }));
                shapes(&source.children[index],&native.children[index],&namespaces,gallery,grouped,carrier,result,types)?;
            },
            Ok(None) => {},
            Err(reason) => {
                let mut carrier=alternate.unwrap_or_else(||AlternateCarrier {
                    source,native,namespaces:namespaces.clone(),retained_reason:None,
                });
                carrier.retained_reason=Some(invalid(&format!("alternateContentNeedsNativeProof: {reason}")));
                for (source, branch) in source.children.iter().zip(&native.children) {
                    shapes(source,branch,&namespaces,gallery,grouped,Some(carrier.clone()),result,types)?;
                }
            },
        }
        return Ok(());
    }
    if native.namespace.as_deref() == Some(VML) && native.name == "shapetype" {
        if let Some(id) = native.attribute_ns("", "id") {
            if let Some(previous) = types.get(id) {
                if previous.as_ref().is_none_or(|(_, node, _)| contract::native_signature(node) != contract::native_signature(native)) { types.insert(id.into(), None); }
            } else { types.insert(id.into(), Some((source, native, namespaces.clone()))); }
        }
    }
    if native.namespace.as_deref() == Some(VML) && native.name == "shape" || drawing::is_drawing(native) {
        result.push(Shape { source, native, namespaces: namespaces.clone(), gallery, grouped, alternate:alternate.clone() });
    }
    for (source, native) in source.children.iter().zip(&native.children) { shapes(source, native, &namespaces, gallery, grouped, alternate.clone(), result, types)?; }
    Ok(())
}
fn watermark_name(id: &str) -> bool {
    ["powerpluswatermarkobject", "wordpicturewatermark", "wordwatermark", "office studio author watermark", "watermark"].iter().any(|prefix| id.to_ascii_lowercase().starts_with(prefix))
}
fn source_xml(xml: &str, shape: &Shape<'_>, template: Option<(&Element, &Node, BTreeMap<String, String>)>) -> Result<String, String> {
    let carrier=shape.alternate.as_ref();
    let owner=carrier.map_or(shape.source,|carrier|carrier.source);
    let namespaces=carrier.map_or(&shape.namespaces,|carrier|&carrier.namespaces);
    let template = template.filter(|(source,_,_)| !(owner.start<=source.start && source.end<=owner.end))
        .map(|(source, _, namespaces)| complete_fragment(xml, source, &namespaces)).transpose()?.unwrap_or_default();
    let shape = complete_fragment(xml, owner, namespaces)?;
    let result = format!("<nativeWatermarkSource>{template}{shape}</nativeWatermarkSource>");
    if result.len() > 1024 * 1024 { return Err(invalid("nativeShapeSourceBudget")); }
    Ok(result)
}

struct Content { profile: Value, kind: &'static str, relationship: String, media_signature: String, width: f64, height: f64, rotate: f64, layer: &'static str,
    position: Option<BTreeMap<String, String>> }
fn content<R: Read + Seek>(archive: &mut ZipArchive<R>, names: &Names, part: &str, shape: &Shape<'_>, template: Option<&Node>) -> Result<Content, String> {
    if shape.grouped { return Err(invalid("groupedVmlWatermark")); }
    compatibility::prove(shape)?;
    let node = shape.native;
    let styles = style(node.attribute_ns("", "style").unwrap_or(""))?;
    if styles.get("position").map(String::as_str) != Some("absolute") { return Err(invalid("nativeWatermarkIsNotAbsolute")); }
    if styles.get("visibility").is_some_and(|value| value != "visible") || styles.get("display").is_some_and(|value| value == "none") {
        return Err(invalid("nativeHiddenWatermark"));
    }
    if styles.contains_key("flip") || node.attribute_ns("", "path").is_some() || node.attribute_ns("", "adj").is_some() { return Err(invalid("nativeWarpOrFlip")); }
    let width = styles.get("width").ok_or_else(|| invalid("missingNativeWidth")).and_then(|value| length(value))?;
    let height = styles.get("height").ok_or_else(|| invalid("missingNativeHeight")).and_then(|value| length(value))?;
    if width < 1.0 || height < 1.0 { return Err(invalid("invalidNativeShapeExtent")); }
    let rotate = styles.get("rotation").map(|value| value.parse::<f64>().map_err(|_| invalid("invalidNativeRotation"))).transpose()?.unwrap_or(0.0);
    if !rotate.is_finite() || rotate.abs() > 360_000.0 { return Err(invalid("invalidNativeRotation")); }
    let layer = match styles.get("z-index").map(|value| value.parse::<i64>()).transpose().map_err(|_| invalid("invalidNativeStackOrder"))? {
        Some(value) if value < 0 => "behindText", _ => "inFrontOfText",
    };
    if let Some(wrap) = child(node, WORD_VML, "wrap") {
        if wrap.attribute_ns("", "type").is_some_and(|value| value != "none") { return Err(invalid("nativeWrapChangesBodyLayout")); }
    }
    for child in &node.children {
        if child.namespace.as_deref() == Some(VML) && matches!(child.name.as_str(), "shadow" | "extrusion" | "skew")
            && !false_value(child.attribute_ns("", "on")) { return Err(invalid("nativeShapeEffect")); }
    }
    let fill = child(node, VML, "fill");
    if fill.and_then(|node| node.attribute_ns("", "type")).is_some_and(|kind| !matches!(kind, "solid" | "frame")) {
        return Err(invalid("nativeGradientOrPattern"));
    }
    let opacity = opacity(fill.and_then(|node| node.attribute_ns("", "opacity")))?;
    let general = json!({ "x":0.0, "y":0.0, "repeat":false, "spacingX":0.0, "spacingY":0.0, "rotate":rotate, "opacity":opacity });
    let texts = node.children.iter().filter(|node| node.namespace.as_deref() == Some(VML) && node.name == "textpath").collect::<Vec<_>>();
    let images = node.children.iter().filter(|node| node.namespace.as_deref() == Some(VML) && node.name == "imagedata").collect::<Vec<_>>();
    if let [text] = texts.as_slice() {
        if !images.is_empty() || false_value(text.attribute_ns("", "on")) || false_value(node.attribute_ns("", "filled")) { return Err(invalid("nativeTextShapeVisibility")); }
        let plain_type = node.attribute_ns("", "type") == Some("#_x0000_t136") || template.and_then(|node| node.attribute_ns(OFFICE, "spt")) == Some("136");
        let fitted = true_value(text.attribute_ns("", "fitshape")) || template.and_then(|node| child(node, VML, "textpath"))
            .is_some_and(|node| true_value(node.attribute_ns("", "fitshape")));
        if !plain_type || !fitted { return Err(invalid("nonPlainOrUnfittedVmlTextPath")); }
        if !false_value(node.attribute_ns("", "stroked").or_else(|| template.and_then(|node| node.attribute_ns("", "stroked")))) { return Err(invalid("nativeTextOutline")); }
        let text_style = style(text.attribute_ns("", "style").unwrap_or(""))?;
        if text_style.get("letter-spacing").is_some_and(|value| value != "0" && value != "0pt" && value != "normal") { return Err(invalid("nativeTextSpacing")); }
        let family = text_style.get("font-family").map(|value| value.trim().trim_matches(['"', '\'']).to_owned()).unwrap_or_else(|| "Arial".into());
        if family.trim().is_empty() || family.encode_utf16().count() > 512 || family.contains([',', '\\']) || family.chars().any(char::is_control) { return Err(invalid("unsupportedNativeFontFamily")); }
        let text = text.attribute_ns("", "string").ok_or_else(|| invalid("missingNativeTextPathString"))?;
        if text.is_empty() || text.contains(['\r', '\n']) || text.encode_utf16().count() > 32_768 { return Err(invalid("nativeTextPathContentBudget")); }
        let font_size = text_style.get("font-size").map(|value| length(value)).transpose()?.unwrap_or(16.0).clamp(1.0, 512.0);
        let color = fill.and_then(|node| node.attribute_ns("", "color")).or_else(|| node.attribute_ns("", "fillcolor")).unwrap_or("black");
        if color.is_empty() || color.len() > 128 || color.chars().any(char::is_control) { return Err(invalid("nativeTextColor")); }
        let mut profile = general.as_object().cloned().ok_or_else(|| invalid("profile"))?;
        profile.extend(json!({ "content":text, "fontFamily":family, "fontSize":font_size, "fitWidth":width, "fitHeight":height,
            "color":color, "bold":text_style.get("font-weight").is_some_and(|value| value == "bold" || value.parse::<u16>().is_ok_and(|value| value >= 600)),
            "italic":text_style.get("font-style").is_some_and(|value| value == "italic" || value == "oblique"), "direction":"ltr" }).as_object().cloned().ok_or_else(|| invalid("profile"))?);
        return Ok(Content { profile: Value::Object(profile), kind:"text", relationship:"native-vml-textpath".into(), media_signature:media_fingerprint(text.as_bytes()), width, height, rotate, layer, position:None });
    }
    if let [image] = images.as_slice() {
        if !texts.is_empty() { return Err(invalid("nativeMixedShapeContent")); }
        if ["cropleft", "cropright", "croptop", "cropbottom", "gain", "blacklevel", "gamma", "grayscale", "bilevel"].iter()
            .any(|key| image.attribute_ns("", key).is_some()) { return Err(invalid("nativeImageCropOrEffect")); }
        let relationship = relationship_attribute(image, "id").ok_or_else(|| invalid("missingNativeImageRelationship"))?;
        let relations = names.relationships(archive, part)?;
        let choices = relations.iter().filter(|relation| relation.id == relationship && opc::relationship_is(&relation.kind, "image") && !relation.external).collect::<Vec<_>>();
        let [relation] = choices.as_slice() else { return Err(invalid("ambiguousOrExternalNativeImage")); };
        let target = opc::resolve_target(part, &relation.target)?;
        let bytes = names.bytes(archive, &target, MAX_IMAGE)?.ok_or_else(|| invalid("missingNativeImageBytes"))?;
        let (mime, source_width, source_height) = image_dimensions(&bytes)?;
        let source = format!("data:{mime};base64,{}", opc::encode_resource(&bytes));
        let signature = media_fingerprint(&bytes);
        let mut profile = general.as_object().cloned().ok_or_else(|| invalid("profile"))?;
        profile.extend(json!({ "url":source, "width":width, "height":height, "maintainAspectRatio":false, "originRatio":f64::from(source_width)/f64::from(source_height),
            "resource":{ "id":format!("native-watermark-{signature}"), "name":node.attribute_ns("", "id").unwrap_or("Word watermark"), "mimeType":mime,
                "source":source, "width":source_width, "height":source_height, "byteLength":bytes.len() } }).as_object().cloned().ok_or_else(|| invalid("profile"))?);
        return Ok(Content { profile:Value::Object(profile), kind:"image", relationship:relationship.into(), media_signature:signature, width, height, rotate, layer, position:None });
    }
    Err(invalid("unmappedNativeWatermarkContent"))
}

fn current_sections<'a>(node: &'a Node, result: &mut Vec<&'a Node>) {
    if word(node, "sectPrChange") { return; }
    if word(node, "sectPr") { result.push(node); return; }
    for child in &node.children { current_sections(child, result); }
}
struct Owner { section: usize, story: String }

fn covered(source: &Element, ranges: &[(usize, usize)]) -> bool { ranges.iter().any(|(start, end)| *start <= source.start && source.end <= *end) }
fn scaffold(source: &Element, native: &Node, ranges: &[(usize, usize)]) -> bool {
    if covered(source, ranges) { return true; }
    if native.namespace.as_deref() == Some(VML) && native.name == "shapetype" { return true; }
    if ["pPr", "rPr"].iter().any(|name| word(native, name)) { return true; }
    if !["p", "r", "pict", "sdtContent"].iter().any(|name| word(native, name)) { return false; }
    native.text.trim().is_empty() && source.children.iter().zip(&native.children).all(|(source, native)| scaffold(source, native, ranges))
}
/// Drop only containers whose complete visible payload was already imported.
/// Word's watermark gallery, text-path definition and dedicated empty run are
/// derived ownership scaffolding, rather than editable story content.
fn remove_scaffolding(source: &Element, native: &Node, ranges: &mut Vec<(usize, usize)>, preserve_paragraphs: bool) {
    for (source, native) in source.children.iter().zip(&native.children) { remove_scaffolding(source, native, ranges, preserve_paragraphs); }
    let gallery = word(native, "sdt") && native.descendants("docPartGallery").iter()
        .any(|node| word(node, "docPartGallery") && word_attribute(node, "val") == Some("Watermarks"));
    let eligible = if gallery && preserve_paragraphs { false } else if gallery {
        source.children.iter().zip(&native.children).all(|(source, native)| word(native, "sdtPr") || word(native, "sdtEndPr")
            || word(native, "sdtContent") && scaffold(source, native, ranges))
    } else { (word(native, "pict") || word(native, "r")) && scaffold(source, native, ranges) };
    if eligible && ranges.iter().any(|(start, end)| source.start <= *start && *end <= source.end) {
        ranges.retain(|(start, end)| !(source.start <= *start && *end <= source.end));
        ranges.push((source.start, source.end));
    }
}

#[cfg(test)]
fn restore<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    maximum_rules: usize,
) -> Result<DocumentWatermarkRestoration, String> {
    restore_with_owned(archive, maximum_rules, &BTreeSet::new())
}
pub(crate) fn restore_with_owned<R: Read + Seek>(archive: &mut ZipArchive<R>, maximum_rules: usize,
    native_projection_owners: &BTreeSet<(String, String)>) -> Result<DocumentWatermarkRestoration, String> {
    let names = Names::read(archive)?;
    let root_relations = names.xml(archive, "_rels/.rels", opc::MAX_PART_BYTES)?.map(|xml| opc::relationships(&xml)).transpose()?.unwrap_or_default();
    let mains = root_relations.iter().filter(|relation| opc::relationship_is(&relation.kind, "officeDocument")).collect::<Vec<_>>();
    let main = match mains.as_slice() {
        [] => "word/document.xml".into(), [relation] if !relation.external => opc::resolve_target("", &relation.target)?,
        _ => return Err(invalid("ambiguousMainPart")),
    };
    let Some(document_xml) = names.xml(archive, &main, chart_xml::MAX_XML_BYTES)? else { return Ok(DocumentWatermarkRestoration::default()); };
    let document = chart_xml::parse(&document_xml)?;
    let relations = names.relationships(archive, &main)?;
    let themes = relations.iter().filter(|relation| opc::relationship_is(&relation.kind, "theme") && !relation.external).collect::<Vec<_>>();
    let theme = match themes.as_slice() { [] => None, [relation] => names.xml(archive, &opc::resolve_target(&main, &relation.target)?, chart_xml::MAX_XML_BYTES)?.map(|xml| chart_xml::parse(&xml)).transpose()?,
        _ => return Err(invalid("ambiguousWatermarkTheme")) };
    let style_relations = relations.iter().filter(|relation| opc::relationship_is(&relation.kind, "styles") && !relation.external).collect::<Vec<_>>();
    let styles = match style_relations.as_slice() { [] => None,
        [relation] => names.xml(archive, &opc::resolve_target(&main, &relation.target)?, chart_xml::MAX_XML_BYTES)?.map(|xml| chart_xml::parse(&xml)).transpose()?,
        _ => return Err(invalid("ambiguousWatermarkStyles")) };
    let mut mirror_margins = false; let mut gutter_at_top = false; let mut default_tab_stop = 48.0;
    let settings_relations = relations.iter().filter(|relation| opc::relationship_is(&relation.kind, "settings") && !relation.external).collect::<Vec<_>>();
    if settings_relations.len() > 1 { return Err(invalid("ambiguousWatermarkSettings")); }
    for relation in settings_relations {
        if let Some(xml) = names.xml(archive, &opc::resolve_target(&main, &relation.target)?, opc::MAX_PART_BYTES)? {
            let settings = chart_xml::parse(&xml)?;
            mirror_margins |= settings.descendants("mirrorMargins").iter()
                .any(|node| word(node, "mirrorMargins") && !false_value(word_attribute(node, "val")));
            gutter_at_top |= settings.children.iter().any(|node| word(node,"gutterAtTop") && !false_value(word_attribute(node,"val")));
            let stops = settings.children.iter().filter(|node| word(node, "defaultTabStop")).collect::<Vec<_>>();
            match stops.as_slice() { [] => {}, [stop] => { default_tab_stop = measurement::twips(word_attribute(stop, "val").ok_or_else(|| invalid("nativeDefaultTabStopMissing"))?)? / 15.0; },
                _ => return Err(invalid("ambiguousNativeDefaultTabStop")) }
            if !(0.01..=100_000.0).contains(&default_tab_stop) { return Err(invalid("nativeDefaultTabStopBudget")); }
        }
    }
    let mut sections = Vec::new(); current_sections(&document, &mut sections);
    if sections.len() > 40_000 { return Err(invalid("nativeSectionBudget")); }
    let mut owners = BTreeMap::<String, Vec<Owner>>::new();
    let mut inherited = BTreeMap::<String, String>::new();
    let mut explicit = BTreeSet::new();
    for (index, section) in sections.iter().enumerate() {
        explicit.clear();
        for reference in section.children.iter().filter(|node| word(node, "headerReference")) {
            let story = match word_attribute(reference, "type") { Some("default") => "header", Some("first") => "firstPageHeader", Some("even") => "evenPageHeader", _ => continue };
            if !explicit.insert(story) { return Err(invalid("duplicateNativeHeaderReference")); }
            let id = relationship_attribute(reference, "id").ok_or_else(|| invalid("missingHeaderRelationship"))?;
            let candidates = relations.iter().filter(|relation| relation.id == id && opc::relationship_is(&relation.kind, "header") && !relation.external).collect::<Vec<_>>();
            let [relation] = candidates.as_slice() else { return Err(invalid("ambiguousHeaderRelationship")); };
            inherited.insert(story.into(), opc::resolve_target(&main, &relation.target)?);
        }
        for (story, part) in &inherited { owners.entry(opc::part_name_key(part)?).or_default().push(Owner { section:index, story:story.clone() }); }
    }
    let mut rules = Vec::new(); let mut section_indices = BTreeMap::new(); let mut projections = Vec::new();
    let mut imported = Vec::new(); let mut retained = Vec::new(); let mut replacements = BTreeMap::new(); let mut source_bytes = 0usize;
    let mut warnings = Vec::new();
    for (part, owners) in owners {
        let Some(xml) = names.xml(archive, &part, chart_xml::MAX_XML_BYTES)? else { continue; };
        let native = chart_xml::parse(&xml)?; if !word(&native, "hdr") { continue; }
        let raw = parse_xml(&xml)?; let mut candidates = Vec::new(); let mut types = BTreeMap::new();
        shapes(&raw, &native, &BTreeMap::new(), false, false, None, &mut candidates, &mut types)?;
        let mut ids = BTreeMap::<String, usize>::new();
        for shape in &candidates { if let Some(id) = drawing::identity(shape.native) { *ids.entry(id.into()).or_default() += 1; } }
        let mut removals = Vec::new(); let mut retained_owners=BTreeSet::new(); let mut preserve_paragraphs=false;
        for shape in candidates {
            let id = drawing::identity(shape.native).unwrap_or("");
            if !shape.gallery && !watermark_name(id) && !drawing::named(shape.native).is_some_and(watermark_name) { continue; }
            let type_id = shape.native.attribute_ns("", "type").and_then(|value| value.strip_prefix('#'));
            let template = type_id.and_then(|id| types.get(id)).and_then(Option::as_ref);
            let source_xml = source_xml(&xml, &shape, template.map(|(source, node, namespaces)| (*source, *node, namespaces.clone())))?;
            let sidecar_owned = native_projection_owners.contains(&(part.clone(), id.into()))
                || drawing::named(shape.native).is_some_and(|name| name.to_ascii_lowercase().starts_with("office studio author watermark"))
                    && native_projection_owners.iter().any(|(_, drawing_id)| drawing_id == id);
            let data = if sidecar_owned { Err(invalid("authoredNativeWatermarkChanged")) }
                else if id.is_empty() || ids.get(id) != Some(&1) { Err(invalid("ambiguousNativeWatermarkIdentity")) }
                else if type_id.is_some_and(|id| types.get(id).is_some_and(Option::is_none)) { Err(invalid("ambiguousNativeShapeType")) }
                else if drawing::is_drawing(shape.native) { drawing::content(archive, &names, &part, &shape, theme.as_ref(), styles.as_ref(), default_tab_stop) }
                else { content(archive, &names, &part, &shape, template.map(|(_, node, _)| *node)) };
            let conversion = data.and_then(|data| {
                if rules.len() + owners.len() > maximum_rules.min(MAX_RULES) { return Err(invalid("nativeRuleBudget")); }
                let styles = data.position.clone().map(Ok).unwrap_or_else(|| style(shape.native.attribute_ns("", "style").unwrap_or("")))?;
                let horizontal=placement::axis(&styles,true)?; let vertical=placement::axis(&styles,false)?;
                let needs_source=placement::needs_source(&horizontal,&vertical);
                let placement_source=if needs_source { Some(placement::source(&raw,&native,shape.native)?) } else { None };
                let mut mapped = Vec::new();
                for owner in &owners {
                    let page = geometry(sections[owner.section])?;
                    let section=sections[owner.section];
                    let margins=section.children.iter().find(|node|word(node,"pgMar")).ok_or_else(||invalid("nativePlacementPageMargins"))?;
                    let gutter=word_attribute(margins,"gutter").map(measurement::twips).transpose()?.unwrap_or(0.0)/15.0;
                    if !gutter.is_finite() || !(0.0..=100_000.0).contains(&gutter) { return Err(invalid("nativePlacementGutterBudget")); }
                    let bidi=section.children.iter().any(|node|word(node,"bidi") && !false_value(word_attribute(node,"val")))
                        || section.children.iter().any(|node|word(node,"rtlGutter") && !false_value(word_attribute(node,"val")));
                    let x = placement::centre(&horizontal,true,data.width,page,bidi);
                    let y = placement::centre(&vertical,false,data.height,page,bidi);
                    let mut profile = data.profile.clone();
                    if data.kind == "text" { profile["x"] = json!(x); profile["y"] = json!(y); }
                    else {
                        // Existing image author profiles rotate around their top-left.
                        // Shift that origin so native centre rotation remains exact.
                        let radians = data.rotate.to_radians();
                        let cosine = radians.cos();
                        let sine = radians.sin();
                        profile["x"] = json!(x - data.width/2.0*cosine + data.height/2.0*sine);
                        profile["y"] = json!(y - data.width/2.0*sine - data.height/2.0*cosine);
                    }
                    let signature = media_fingerprint(format!("{part}\u{0}{id}\u{0}{}\u{0}{}", owner.section, owner.story).as_bytes());
                    let rule_id = format!("native-watermark-{signature}");
                    let base_x=profile["x"].as_f64().ok_or_else(||invalid("nativePlacementOrigin"))?;
                    let base_y=profile["y"].as_f64().ok_or_else(||invalid("nativePlacementOrigin"))?;
                    let watermark = json!({ "version":1, "type":data.kind, "config":{ (data.kind):profile } });
                    let dynamic=needs_source || mirror_margins || gutter!=0.0 || [horizontal.relative_to.as_str(),vertical.relative_to.as_str()].iter().any(|value|*value!="page")
                        || [horizontal.align.as_str(),vertical.align.as_str()].iter().any(|value|*value!="absolute");
                    let native_placement=contract::Placement { width:data.width,height:data.height,base_x,base_y,horizontal:horizontal.clone(),vertical:vertical.clone(),
                        mirror_margins,gutter,gutter_at_top,bidi,source:placement_source.clone() };
                    let mut rule = json!({ "id":rule_id, "scope":{ "kind":"section", "sectionId":format!("native-section-{}", owner.section) },
                        "layer":data.layer, "headerStories":[owner.story], "watermark":watermark });
                    if dynamic { rule["placement"]=serde_json::to_value(native_placement).map_err(|error|invalid(&error.to_string()))?; }
                    mapped.push((rule_id, rule, owner));
                }
                Ok((data, mapped))
            });
            match conversion {
                Ok((data, mapped)) => {
                    for (rule_id, rule, owner) in mapped {
                        preserve_paragraphs |= !rule["placement"]["source"].is_null();
                        source_bytes = source_bytes.checked_add(source_xml.len()).filter(|value| *value <= MAX_SOURCE).ok_or_else(|| invalid("nativeSourceBudget"))?;
                        section_indices.insert(rule_id.clone(), owner.section as u32);
                        imported.push(json!({ "ruleId":rule_id, "partName":part, "drawingId":id, "sectionIndex":owner.section, "story":owner.story,
                            "kind":data.kind, "sourceXml":source_xml }));
                        rules.push(rule);
                    }
                    projections.push(json!({ "partName":part, "drawingId":id, "relationshipId":data.relationship,
                        "nativeSignature":contract::native_signature(shape.native), "mediaSignature":data.media_signature }));
                    let owner=shape.alternate.as_ref().map_or(shape.source,|carrier|carrier.source);
                    removals.push((owner.start, owner.end));
                },
                Err(reason) => {
                    let owner=shape.alternate.as_ref().map_or(shape.source,|carrier|carrier.source);
                    if !retained_owners.insert((owner.start,owner.end)) { continue; }
                    source_bytes = source_bytes.checked_add(source_xml.len()).filter(|value| *value <= MAX_SOURCE).ok_or_else(|| invalid("nativeSourceBudget"))?;
                    warnings.push(format!("DOCX_WATERMARK_NATIVE_RETAINED: {part}#{id}; {reason}; current native bytes remain authoritative."));
                    retained.push(json!({ "partName":part, "drawingId":id, "reason":reason, "sourceXml":source_xml }));
                },
            }
        }
        if !removals.is_empty() {
            remove_scaffolding(&raw, &native, &mut removals, preserve_paragraphs);
            removals.sort_unstable();
            if removals.windows(2).any(|pair| pair[0].1 > pair[1].0) { return Err(invalid("overlappingNativeWatermarkSources")); }
            let mut xml = xml;
            for (start, end) in removals.into_iter().rev() { xml.replace_range(start..end, ""); }
            let remaining = chart_xml::parse(&xml)?;
            if !remaining.children.iter().any(|node| ["p", "tbl", "sdt"].iter().any(|name| word(node, name))) {
                let paragraph = raw.qualified_name.split_once(':').map_or_else(|| "<p/>".into(), |(prefix, _)| format!("<{prefix}:p/>"));
                let close = xml.rfind("</").ok_or_else(|| invalid("headerClosingTag"))?;
                xml.insert_str(close, &paragraph);
            }
            // Media and image relations remain in the native source package:
            // another drawing may use the same bytes or relationship.
            replacements.insert(opc::part_name_key(&part)?, xml.into_bytes());
        }
    }
    if imported.is_empty() && retained.is_empty() { return Ok(DocumentWatermarkRestoration::default()); }
    let author: contract::Author = serde_json::from_value(json!({ "version":1, "rules":rules })).map_err(|error| invalid(&error.to_string()))?;
    author.validate()?;
    let watermark = json!({ "version":1, "author":author, "sectionIndices":section_indices, "projections":projections,
        "nativeSource":{ "version":1, "imported":imported, "retained":retained } });
    let serialized = serde_json::to_vec(&watermark).map_err(|error| invalid(&error.to_string()))?;
    if serialized.len() > contract::MAX_SOURCE_BYTES { return Err(invalid("nativeImportPayloadBudget")); }
    let sanitized_package = if replacements.is_empty() { None } else { Some(sanitize_package(archive, &names, &replacements)?) };
    Ok(DocumentWatermarkRestoration { watermark:Some(watermark), warnings, sanitized_package,
        ..DocumentWatermarkRestoration::default() })
}

/// Author restoration and native import share one final package/model owner.
pub(crate) fn merge(mut authored: DocumentWatermarkRestoration, mut native: DocumentWatermarkRestoration) -> Result<DocumentWatermarkRestoration, String> {
    authored.warnings.append(&mut native.warnings);
    if let Some(package) = native.sanitized_package { authored.sanitized_package = Some(package); }
    let Some(mut incoming) = native.watermark else { return Ok(authored); };
    let Some(current) = authored.watermark.as_mut() else { authored.watermark = Some(incoming); return Ok(authored); };
    let mut ids = current["author"]["rules"].as_array().ok_or_else(|| invalid("authoredRuleCollection"))?.iter()
        .filter_map(|rule| rule["id"].as_str().map(str::to_owned)).collect::<BTreeSet<_>>();
    let mut rename = BTreeMap::new();
    for rule in incoming["author"]["rules"].as_array_mut().ok_or_else(|| invalid("nativeRuleCollection"))? {
        let previous = rule["id"].as_str().ok_or_else(|| invalid("nativeRuleIdentity"))?.to_owned();
        let mut id = previous.clone(); let mut index = 1;
        while ids.contains(&id) { id = format!("{previous}-{index}"); index += 1; }
        ids.insert(id.clone()); rename.insert(previous, id.clone()); rule["id"] = json!(id);
    }
    if let Some(entries) = incoming["nativeSource"]["imported"].as_array_mut() {
        for entry in entries { if let Some(id) = entry["ruleId"].as_str().and_then(|id| rename.get(id)) { entry["ruleId"] = json!(id); } }
    }
    let rules = incoming["author"]["rules"].as_array().ok_or_else(|| invalid("nativeRuleCollection"))?.clone();
    current["author"]["rules"].as_array_mut().ok_or_else(|| invalid("authoredRuleCollection"))?.extend(rules);
    if let Some(indices) = incoming["sectionIndices"].as_object() {
        for (id, index) in indices { current["sectionIndices"][rename.get(id).unwrap_or(id)] = index.clone(); }
    }
    if let Some(projections) = incoming["projections"].as_array() {
        current["projections"].as_array_mut().ok_or_else(|| invalid("authoredProjectionCollection"))?.extend(projections.iter().cloned());
    }
    current["nativeSource"] = incoming["nativeSource"].clone();
    let author: contract::Author = serde_json::from_value(current["author"].clone()).map_err(|error| invalid(&error.to_string()))?;
    author.validate()?;
    if serde_json::to_vec(current).map_err(|error| invalid(&error.to_string()))?.len() > contract::MAX_SOURCE_BYTES { return Err(invalid("mergedImportPayloadBudget")); }
    Ok(authored)
}
