//! Authored table themes and their native differential-style dependencies.
use serde::{Deserialize, Serialize};
use serde_json::{Map, Value, json};
use crate::{conditional_format_xml::Element, OfficeFilterNode};

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct NativeStyleSource {
    pub style_xml: String, pub differential_formats_xml: Vec<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub theme_xml: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub indexed_colors: Option<Vec<String>>,
}
impl NativeStyleSource {
    /// Raw, currently unprojectable resources still have a bounded DTO. The
    /// reader retains them; semantic validation remains mandatory on export.
    pub fn validate_budget(&self) -> Result<(), String> {
        let bytes = self.differential_formats_xml.iter().try_fold(self.style_xml.len(), |total, source| total.checked_add(source.len()))
            .ok_or("TABLE_THEME_LIMIT: byte counter overflow")?;
        if bytes > 16 * 1024 * 1024 || self.differential_formats_xml.len() > 4096
            || self.theme_xml.as_ref().is_some_and(|theme| theme.len() > 16 * 1024 * 1024)
            || self.indexed_colors.as_ref().is_some_and(|colors| colors.len() > 256) {
            return Err("TABLE_THEME_LIMIT: native style resource budget exceeded".into());
        }
        Ok(())
    }
    pub fn theme(&self) -> Result<Option<Element>, String> {
        self.theme_xml.as_ref().map(|source| {
            if source.len() > 16 * 1024 * 1024 { return Err("TABLE_THEME_LIMIT: theme resource exceeds 16 MiB".into()); }
            let root = crate::conditional_format_xml::parse(source)?;
            if root.name != "theme" || !matches!(root.namespace.as_str(), "http://schemas.openxmlformats.org/drawingml/2006/main" | "http://purl.oclc.org/ooxml/drawingml/main") {
                return Err("TABLE_THEME_INVALID: invalid theme resource namespace".into());
            }
            Ok(root)
        }).transpose()
    }
    pub fn read(&self) -> Result<(Element, Vec<Element>), String> {
        self.validate_budget()?;
        let style = crate::conditional_format_xml::parse(&self.style_xml)?;
        if !crate::sheet_table_source::spreadsheet(&style, "tableStyle") { return Err("TABLE_THEME_INVALID: invalid native table style".into()); }
        let dxfs = self.differential_formats_xml.iter().map(|source| {
            let dxf = crate::conditional_format_xml::parse(source)?;
            if !crate::sheet_table_source::spreadsheet(&dxf, "dxf") { return Err("TABLE_THEME_INVALID: invalid native differential format".into()); }
            Ok(dxf)
        }).collect::<Result<Vec<_>, String>>()?;
        let theme = self.theme()?;
        if let Some(colors) = &self.indexed_colors {
            if colors.len() > 256 || colors.iter().any(|value| !matches!(value.len(), 6 | 8) || !value.bytes().all(|value| value.is_ascii_hexdigit())) { return Err("TABLE_THEME_INVALID: invalid indexed palette".into()); }
        }
        for node in std::iter::once(&style).chain(dxfs.iter()) {
            crate::conditional_format_color::validate_theme_references(node, theme.as_ref())?;
            let mut checked = node.clone(); materialize_indexed_colors(&mut checked, self.indexed_colors.as_deref())?;
        }
        for part in &style.children {
            if !crate::sheet_table_source::spreadsheet(part, "tableStyleElement") { continue; }
            if let Some(id) = part.attrs.get("dxfId") {
                if id.parse::<usize>().ok().is_none_or(|id| id >= dxfs.len()) { return Err("TABLE_THEME_INVALID: missing native differential style".into()); }
            }
        }
        Ok((style, dxfs))
    }
}

/// Resolve palettes for source comparison. Native output keeps indexed links;
/// the writer rejects a shared palette that would change a retained source.
pub fn materialize_indexed_colors(node: &mut Element, palette: Option<&[String]>) -> Result<(), String> {
    if matches!(node.namespace.as_str(), crate::conditional_format_xml::MAIN_NAMESPACE | crate::conditional_format_xml::STRICT_MAIN_NAMESPACE | crate::conditional_format_xml::X14_NAMESPACE)
        && matches!(node.name.as_str(), "color" | "fgColor" | "bgColor" | "fillColor" | "borderColor" | "negativeFillColor" | "negativeBorderColor" | "axisColor") {
        if node.attrs.get("tint").is_some_and(|value| value.parse::<f64>().ok().is_none_or(|value| !value.is_finite() || !(-1.0..=1.0).contains(&value))) {
            return Err("TABLE_THEME_INVALID: invalid color tint".into());
        }
        if let Some(index) = node.attribute_ns("", "indexed") {
            let index = index.parse::<usize>().map_err(|_| "TABLE_THEME_INVALID: invalid indexed color")?;
            if index < 64 {
                let value = if let Some(palette) = palette { palette.get(index).cloned().ok_or("TABLE_THEME_INVALID: indexed palette entry is missing")? }
                    else {
                        let mut base = node.clone(); base.remove_attr("tint");
                        crate::conditional_format_color::color_value(&base, None).ok_or("TABLE_THEME_INVALID: unknown default palette color")?.trim_start_matches('#').to_owned()
                    };
                node.remove_attr("indexed"); node.set_attr("rgb", if value.len() == 6 { format!("FF{}", value.to_ascii_uppercase()) } else { value.to_ascii_uppercase() });
            } else if index > 65 { return Err("TABLE_THEME_INVALID: unsupported automatic palette index".into()); }
        }
    }
    for child in &mut node.children { materialize_indexed_colors(child, palette)?; }
    Ok(())
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ThemeState {
    pub name: String,
    pub definition: Map<String, Value>,
    pub native_name: String,
    pub fingerprint: String,
    /// Restore a shared catalog consumer only when both its native variant
    /// and the current catalog master still match their independent proofs.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub catalog_name: Option<String>,
    #[serde(default)]
    pub flags: Map<String, Value>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub cell_styles: Vec<CellStyleProof>,
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct CellStyleProof {
    pub row: u32, pub column: u32, pub fingerprint: String, pub direct_style: Map<String, Value>,
    #[serde(skip)]
    pub native_index: usize,
}

pub const CATALOG_NAMESPACE: &str = "urn:office-studio:table-theme-catalog:1";
pub const CATALOG_EXTENSION_URI: &str = "{8BDE78FE-55DB-4C60-884E-6B776F12C481}";
pub const CATALOG_MAXIMUM_ENTRIES: usize = 4096;
pub const CATALOG_MAXIMUM_BYTES: usize = 16 * 1024 * 1024;

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ThemeCatalogEntry {
    pub name: String,
    pub definition: Map<String, Value>,
    pub native_name: String,
    pub fingerprint: String,
}
impl ThemeCatalogEntry {
    pub fn validate(&self) -> Result<(), String> {
        if self.name.trim().is_empty() || self.native_name.trim().is_empty() || self.name.chars().count() > 255 || self.native_name.chars().count() > 255
            || self.name.chars().any(char::is_control) || self.native_name.chars().any(char::is_control) || self.fingerprint.is_empty() {
            return Err("TABLE_THEME_CATALOG_INVALID: invalid catalog identity or proof".into());
        }
        ThemeState { name: self.name.clone(), definition: self.definition.clone(), native_name: self.native_name.clone(),
            fingerprint: self.fingerprint.clone(), catalog_name: None, flags: Map::new(), cell_styles: Vec::new() }.validate()
    }
}

pub fn validate_catalog(entries: &[ThemeCatalogEntry]) -> Result<(), String> {
    if entries.len() > CATALOG_MAXIMUM_ENTRIES || serde_json::to_vec(entries).map_err(|error| error.to_string())?.len() > CATALOG_MAXIMUM_BYTES {
        return Err("TABLE_THEME_CATALOG_LIMIT: catalog exceeds entry or byte budget".into());
    }
    let mut names = std::collections::BTreeSet::new(); let mut native_names = std::collections::BTreeSet::new();
    for entry in entries {
        entry.validate()?;
        if !names.insert(entry.name.as_str()) || !native_names.insert(entry.native_name.to_lowercase()) {
            return Err("TABLE_THEME_CATALOG_INVALID: duplicate author or native catalog identity".into());
        }
    }
    Ok(())
}

/// A catalog entry owns a native style, not any particular table or its flags.
/// Only the referenced DXFs enter the proof; unrelated styles can be edited.
pub fn catalog_fingerprint(style: &Element, dxfs: &[Element]) -> Result<String, String> {
    let mut info = Element::new(crate::conditional_format_xml::MAIN_NAMESPACE, "tableStyleInfo");
    info.set_attr("name", style.attribute_ns("", "name").ok_or("TABLE_THEME_CATALOG_INVALID: native style has no name")?);
    fingerprint(&info, style, dxfs)
}
impl ThemeState {
    pub fn validate(&self) -> Result<(), String> {
        if self.name.is_empty() || self.native_name.is_empty() || self.name.len() > 1024 || self.native_name.len() > 1024
            || self.fingerprint.len() > 256 || self.definition.get("name").and_then(Value::as_str) != Some(self.name.as_str())
            || self.catalog_name.as_ref().is_some_and(|name| name != &self.name) {
            return Err("TABLE_THEME_INVALID: invalid authored or native theme identity".into());
        }
        if self.flags.iter().any(|(name, value)| !matches!(name.as_str(), "showFirstColumn" | "showLastColumn" | "showRowStripes" | "showColumnStripes") || !value.is_null() && !value.is_boolean()) {
            return Err("TABLE_THEME_INVALID: invalid table style flags".into());
        }
        let encoded = serde_json::to_vec(&self.definition).map_err(|error| error.to_string())?;
        if encoded.len() > 1024 * 1024 { return Err("TABLE_THEME_LIMIT: theme exceeds 1 MiB".into()); }
        if self.cell_styles.len() > 16_384 || self.cell_styles.iter().any(|proof| proof.row >= 1_048_576 || proof.column >= 16_384 || proof.fingerprint.len() > 256) {
            return Err("TABLE_THEME_LIMIT: invalid last-row style proof".into());
        }
        Ok(())
    }
}

pub fn preset(name: &str) -> Result<Option<Map<String, Value>>, String> {
    let colors: Vec<Value> = serde_json::from_str(include_str!("../../../../../packages/office-studio/src/features/sheet-tables/sheet-table-theme-colors.json")).map_err(|error| error.to_string())?;
    let Some(colors) = colors.iter().find(|color| color["name"].as_str() == Some(name)) else { return Ok(None); };
    let border = json!({"style":"thin","color":"rgb(95,101,116)"});
    let result = json!({"name":name, "headerRowStyle":{"fill":colors["header"],"font":{"color":colors["text"]},"border":{"top":border}},
        "headerColumnStyle":{"border":{"left":border}}, "firstRowStyle":{"fill":colors["first"]},
        "secondRowStyle":{"fill":colors["second"]}, "lastRowStyle":{"fill":colors["last"],"border":{"bottom":border}},
        "lastColumnStyle":{"border":{"right":border}}});
    Ok(result.as_object().cloned())
}

/// The current native style info, definition and every referenced DXF own the
/// projection. Unrelated differential formats do not invalidate the theme.
pub fn fingerprint(info: &Element, style: &Element, dxfs: &[Element]) -> Result<String, String> {
    let mut style = style.clone();
    for part in &mut style.children {
        if part.name != "tableStyleElement" { continue; }
        if let Some(id) = part.attrs.get("dxfId") {
            let index = id.parse::<usize>().map_err(|_| "TABLE_THEME_INVALID: invalid dxf index")?;
            let dxf = dxfs.get(index).ok_or("TABLE_THEME_INVALID: missing differential style")?;
            part.remove_attr("dxfId"); part.push(dxf.clone());
        }
    }
    let mut node = OfficeFilterNode::from_element(info); node.children.push(OfficeFilterNode::from_element(&style));
    canonical_style_node(&mut node);
    crate::office_filter_fingerprint(Some(&node), |_| Ok(None))
}

fn canonical_style_node(node: &mut OfficeFilterNode) {
    if node.namespace == crate::conditional_format_xml::STRICT_MAIN_NAMESPACE { node.namespace = crate::conditional_format_xml::MAIN_NAMESPACE.into(); }
    if node.text.trim().is_empty() { node.text.clear(); }
    for child in &mut node.children { canonical_style_node(child); }
}

pub fn cell_style_fingerprint(root: &Element, index: usize) -> Result<String, String> {
    let xf = root.child("cellXfs").and_then(|group| group.children.get(index)).ok_or("TABLE_STYLE_INVALID: missing cell XF")?;
    fn expand(root: &Element, xf: &Element, parent: bool) -> Result<Element, String> {
        let mut result = xf.clone();
        for (attribute, group) in [("fontId", "fonts"), ("fillId", "fills"), ("borderId", "borders")] {
            let index = xf.attrs.get(attribute).map_or(Ok(0), |value| value.parse::<usize>().map_err(|_| "TABLE_STYLE_INVALID: invalid XF resource"))?;
            let resource = root.child(group).and_then(|group| group.children.get(index)).ok_or("TABLE_STYLE_INVALID: missing XF resource")?;
            result.remove_attr(attribute); result.push(resource.clone());
        }
        if let Some(index) = xf.attrs.get("numFmtId").and_then(|value| value.parse::<u32>().ok()).filter(|index| *index >= 164) {
            let format = root.child("numFmts").and_then(|formats| formats.children.iter().find(|format| format.attrs.get("numFmtId").is_some_and(|value| value.parse::<u32>().ok() == Some(index))))
                .ok_or("TABLE_STYLE_INVALID: missing number format")?;
            let mut format = format.clone(); format.remove_attr("numFmtId"); result.remove_attr("numFmtId"); result.push(format);
        }
        if !parent {
            let index = xf.attrs.get("xfId").map_or(Ok(0), |value| value.parse::<usize>().map_err(|_| "TABLE_STYLE_INVALID: invalid parent XF"))?;
            if let Some(source) = root.child("cellStyleXfs").and_then(|group| group.children.get(index)) { result.remove_attr("xfId"); result.push(expand(root, source, true)?); }
        }
        Ok(result)
    }
    let mut node = OfficeFilterNode::from_element(&expand(root, xf, false)?);
    canonical_style_node(&mut node); crate::office_filter_fingerprint(Some(&node), |_| Ok(None))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::conditional_format_xml::{self as xml, Element};
    fn parse(source: &str) -> Element { xml::parse(&format!("<root xmlns=\"{}\">{source}</root>", xml::MAIN_NAMESPACE)).unwrap().children.remove(0) }
    #[test]
    fn fingerprints_follow_current_flags_and_referenced_dxf_without_following_unrelated_styles() {
        let info = parse("<tableStyleInfo name=\"Custom\" showRowStripes=\"1\"/>");
        let style = parse("<tableStyle name=\"Custom\"><tableStyleElement type=\"wholeTable\" dxfId=\"0\"/></tableStyle>");
        let mut dxfs = vec![parse("<dxf><fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF123456\"/></patternFill></fill></dxf>")];
        let baseline = fingerprint(&info, &style, &dxfs).unwrap();
        dxfs.push(parse("<dxf><font><b/></font></dxf>")); assert_eq!(baseline, fingerprint(&info, &style, &dxfs).unwrap());
        let mut changed = info.clone(); changed.set_attr("showRowStripes", "0"); assert_ne!(baseline, fingerprint(&changed, &style, &dxfs).unwrap());
        dxfs[0] = parse("<dxf><fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF654321\"/></patternFill></fill></dxf>");
        assert_ne!(baseline, fingerprint(&info, &style, &dxfs).unwrap());
    }
    #[test]
    fn native_resources_require_current_style_and_valid_dxf_references() {
        let source = NativeStyleSource { style_xml: parse("<tableStyle name=\"Custom\"><tableStyleElement type=\"wholeTable\" dxfId=\"1\"/></tableStyle>").render(),
            differential_formats_xml: vec![parse("<dxf/>").render()], theme_xml: None, indexed_colors: None };
        assert!(source.read().is_err());
        let mut state = ThemeState { name: "Custom".into(), definition: serde_json::from_value(json!({"name":"Custom"})).unwrap(), native_name: "Native".into(), fingerprint: "valid".into(), catalog_name: None, flags: Map::new(), cell_styles: Vec::new() };
        state.validate().unwrap(); state.flags.insert("showRowStripes".into(), json!(1)); assert!(state.validate().is_err());
    }
    #[test]
    fn native_theme_and_font_scheme_dependencies_are_preserved_in_both_drawing_dialects() {
        let mut source = NativeStyleSource { style_xml: parse("<tableStyle name=\"Custom\"><tableStyleElement type=\"wholeTable\" dxfId=\"0\"/></tableStyle>").render(),
            differential_formats_xml: vec![parse("<dxf><font><color theme=\"4\" tint=\"0.5\"/><scheme val=\"major\"/></font></dxf>").render()], theme_xml: None, indexed_colors: None };
        assert!(source.read().is_err());
        for namespace in ["http://schemas.openxmlformats.org/drawingml/2006/main", "http://purl.oclc.org/ooxml/drawingml/main"] {
            source.theme_xml = Some(format!("<a:theme xmlns:a=\"{namespace}\"><a:themeElements><a:clrScheme><a:accent1><a:srgbClr val=\"336699\"/></a:accent1></a:clrScheme><a:fontScheme><a:majorFont/><a:minorFont/></a:fontScheme></a:themeElements></a:theme>"));
            let (_, dxfs) = source.read().unwrap(); assert_eq!(dxfs[0].child("font").unwrap().child("color").unwrap().attrs["theme"], "4");
        }
        source.theme_xml = Some("<theme xmlns=\"urn:vendor\"/>".into()); assert!(source.read().is_err());
    }
    #[test]
    fn indexed_comparison_preserves_the_authored_links_tints_and_automatic_colors() {
        let source = parse("<dxf><fill><patternFill><fgColor indexed=\"0\" tint=\"0.25\"/><bgColor indexed=\"64\"/></patternFill></fill></dxf>");
        let original = source.render(); let mut resolved = source.clone();
        materialize_indexed_colors(&mut resolved, Some(&["123abc".into()])).unwrap();
        let pattern = resolved.child("fill").unwrap().child("patternFill").unwrap();
        assert_eq!(pattern.child("fgColor").unwrap().attrs["rgb"], "FF123ABC"); assert_eq!(pattern.child("fgColor").unwrap().attrs["tint"], "0.25");
        assert_eq!(pattern.child("bgColor").unwrap().attrs["indexed"], "64"); assert_eq!(source.render(), original);
        assert!(materialize_indexed_colors(&mut parse("<color indexed=\"66\"/>"), None).is_err());
        assert!(materialize_indexed_colors(&mut parse("<color indexed=\"2\"/>"), Some(&["FF000000".into()])).is_err());
        assert!(materialize_indexed_colors(&mut parse("<color indexed=\"0\" tint=\"NaN\"/>"), None).is_err());
    }
    #[test]
    fn catalog_identity_rejects_ambiguous_native_names_mismatched_authors_and_unknown_fields() {
        let entry = ThemeCatalogEntry { name: "作者".into(), definition: serde_json::from_value(json!({"name":"作者"})).unwrap(), native_name: "Native".into(), fingerprint: "proof".into() };
        validate_catalog(std::slice::from_ref(&entry)).unwrap();
        let mut peer = entry.clone(); peer.name = "peer".into(); peer.definition.insert("name".into(), json!("peer")); peer.native_name = "NATIVE".into();
        assert!(validate_catalog(&[entry.clone(), peer.clone()]).is_err());
        peer.native_name = "Other".into(); validate_catalog(&[entry.clone(), peer.clone()]).unwrap();
        peer.definition.insert("name".into(), json!("not peer")); assert!(validate_catalog(&[peer]).is_err());
        let mut raw = serde_json::to_value(entry).unwrap(); raw["futureVersion"] = json!(2);
        assert!(serde_json::from_value::<ThemeCatalogEntry>(raw).is_err());
    }
    #[test]
    fn catalog_proofs_survive_dxf_reindexing_whitespace_and_strict_conversion_but_follow_current_resources() {
        let style = parse("<tableStyle name=\"Current\"><tableStyleElement type=\"headerRow\" dxfId=\"0\"/></tableStyle>");
        let red = parse("<dxf><font><color rgb=\"FF123456\"/></font></dxf>");
        let baseline = catalog_fingerprint(&style, std::slice::from_ref(&red)).unwrap();
        let reindexed = parse("<tableStyle name=\"Current\">\n  <tableStyleElement type=\"headerRow\" dxfId=\"1\"/>\n</tableStyle>");
        assert_eq!(baseline, catalog_fingerprint(&reindexed, &[parse("<dxf/>"), red.clone()]).unwrap());
        let strict = |node: &Element| xml::parse(&node.render().replace(xml::MAIN_NAMESPACE, xml::STRICT_MAIN_NAMESPACE)).unwrap();
        assert_eq!(baseline, catalog_fingerprint(&strict(&style), &[strict(&red)]).unwrap());
        assert_ne!(baseline, catalog_fingerprint(&style, &[parse("<dxf><font><color rgb=\"FF654321\"/></font></dxf>")]).unwrap());
        assert!(catalog_fingerprint(&reindexed, &[red]).is_err());
    }
    #[test]
    fn raw_incomplete_native_sources_remain_bounded_while_semantic_export_validation_refuses_them() {
        let mut source = NativeStyleSource { style_xml: parse("<tableStyle name=\"Incomplete\"><tableStyleElement type=\"wholeTable\" dxfId=\"99\"/></tableStyle>").render(),
            differential_formats_xml: vec![parse("<dxf/>").render()], theme_xml: None, indexed_colors: None };
        source.validate_budget().unwrap(); assert!(source.read().is_err());
        source.differential_formats_xml = vec![String::new(); 4097]; assert!(source.validate_budget().is_err());
        source.differential_formats_xml.clear(); source.theme_xml = Some(" ".repeat(16 * 1024 * 1024 + 1)); assert!(source.validate_budget().is_err());
        let entry = ThemeCatalogEntry { name: "Budget".into(), definition: serde_json::from_value(json!({"name":"Budget","metadata":{"text":"x".repeat(1024 * 1024)}})).unwrap(), native_name: "Native".into(), fingerprint: "proof".into() };
        assert!(validate_catalog(&[entry]).is_err());
    }
}
