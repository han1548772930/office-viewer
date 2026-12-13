//! Current table-style resources, resolved from the real workbook relationship.
use crate::xlsx_parts;
use office_io_common::{
    conditional_format_xml::{self as xml, Element},
    sheet_table_source as source,
    table_theme::{NativeStyleSource, ThemeCatalogEntry, ThemeState},
};
use quick_xml::{NsReader, events::Event};
use serde_json::{Value, json};
use std::{
    collections::BTreeMap,
    io::{Read, Seek},
};
use zip::ZipArchive;

pub(super) struct TableThemes {
    styles: BTreeMap<String, Element>,
    dxfs: Vec<Element>,
    cell_xfs: Vec<Element>,
    default_font: Option<Value>,
    stylesheet: Element,
    theme: Option<Element>,
    indexed_colors: Option<Vec<String>>,
    catalog: BTreeMap<String, ThemeCatalogEntry>,
    catalog_order: Vec<String>,
    warnings: Vec<String>,
}
impl TableThemes {
    pub(super) fn read<R: Read + Seek>(
        archive: &mut ZipArchive<R>,
        workbook: &str,
    ) -> Result<Self, String> {
        let rels =
            xlsx_parts::required_xml_part(archive, &xlsx_parts::relationship_part_path(workbook))?;
        let rels = xlsx_parts::relationships(&rels)?;
        let paths = rels
            .iter()
            .filter(|rel| rel.kind == "styles" && !rel.external)
            .collect::<Vec<_>>();
        if paths.len() > 1 || rels.iter().any(|rel| rel.kind == "styles" && rel.external) {
            return Err("TABLE_THEME_INVALID: ambiguous or external styles relationship".into());
        }
        let root = if let Some(rel) = paths.first() {
            let path = xlsx_parts::resolve_target(workbook, &rel.target)
                .ok_or("TABLE_THEME_INVALID: invalid styles relationship target")?;
            xml::parse(&xlsx_parts::required_xml_part(archive, &path)?)?
        } else {
            Element::new(xml::MAIN_NAMESPACE, "styleSheet")
        };
        if !source::spreadsheet(&root, "styleSheet") {
            return Err("TABLE_THEME_INVALID: invalid stylesheet namespace".into());
        }
        let themes = rels
            .iter()
            .filter(|rel| rel.kind == "theme")
            .collect::<Vec<_>>();
        if themes.len() > 1 || themes.first().is_some_and(|rel| rel.external) {
            return Err(
                "TABLE_THEME_INVALID: workbook theme relationship is ambiguous or external".into(),
            );
        }
        let theme = themes
            .first()
            .map(|rel| -> Result<Element, String> {
                let path = xlsx_parts::resolve_target(workbook, &rel.target)
                    .ok_or("TABLE_THEME_INVALID: invalid theme target")?;
                let theme = xml::parse(&xlsx_parts::required_xml_part(archive, &path)?)?;
                if theme.name != "theme"
                    || !matches!(
                        theme.namespace.as_str(),
                        "http://schemas.openxmlformats.org/drawingml/2006/main"
                            | "http://purl.oclc.org/ooxml/drawingml/main"
                    )
                {
                    return Err("TABLE_THEME_INVALID: invalid workbook theme root".into());
                }
                Ok(theme)
            })
            .transpose()?;
        let indexed_colors = indexed_palette(&root)?;
        let default_font =
            root.child("fonts")
                .and_then(|fonts| {
                    fonts
                        .children
                        .iter()
                        .find(|font| source::spreadsheet(font, "font"))
                })
                .map(|font| {
                    let mut result = serde_json::Map::new();
                    if let Some(name) = font.child("name").and_then(|node| node.attrs.get("val")) {
                        result.insert("family".into(), json!(name));
                    }
                    if let Some(size) = font
                        .child("sz")
                        .and_then(|node| node.attrs.get("val"))
                        .and_then(|value| value.parse::<f64>().ok())
                        .filter(|value| value.is_finite() && *value > 0.0)
                    {
                        result.insert("size".into(), json!(size));
                    }
                    for (name, field) in [("b", "bold"), ("i", "italic"), ("strike", "strike")] {
                        result.insert(
                            field.into(),
                            json!(font.child(name).is_some_and(|node| {
                                node.attrs.get("val").is_none_or(|value| {
                                    !matches!(value.as_str(), "0" | "false" | "off")
                                })
                            })),
                        );
                    }
                    result.insert(
                        "underline".into(),
                        json!(font.child("u").is_some_and(|node| {
                            node.attrs.get("val").is_none_or(|value| value != "none")
                        })),
                    );
                    if let Some(source) = font.child("color") {
                        let mut color = source.clone();
                        if office_io_common::table_theme::materialize_indexed_colors(
                            &mut color,
                            indexed_colors.as_deref(),
                        )
                        .is_ok()
                        {
                            if let Some(color) =
                                office_io_common::conditional_format_color::color_value(
                                    &color,
                                    theme.as_ref(),
                                )
                            {
                                result.insert("color".into(), json!(color));
                            }
                        }
                    }
                    Value::Object(result)
                });
        let cell_xfs = root
            .child("cellXfs")
            .map(|root| {
                root.children
                    .iter()
                    .filter(|node| source::spreadsheet(node, "xf"))
                    .cloned()
                    .collect()
            })
            .unwrap_or_default();
        let dxfs = root
            .child("dxfs")
            .map(|root| {
                root.children
                    .iter()
                    .filter(|node| source::spreadsheet(node, "dxf"))
                    .cloned()
                    .collect()
            })
            .unwrap_or_default();
        let mut styles = BTreeMap::new();
        let mut style_names = std::collections::BTreeSet::new();
        if let Some(root) = root.child("tableStyles") {
            for style in root
                .children
                .iter()
                .filter(|node| source::spreadsheet(node, "tableStyle"))
            {
                let name = style
                    .attrs
                    .get("name")
                    .filter(|name| !name.is_empty())
                    .ok_or("TABLE_THEME_INVALID: missing custom style name")?;
                if !style_names.insert(name.to_lowercase()) {
                    return Err("TABLE_THEME_INVALID: duplicate custom style name".into());
                }
                styles.insert(name.clone(), style.clone());
            }
        }
        let mut result = Self {
            styles,
            dxfs,
            cell_xfs,
            default_font,
            stylesheet: root,
            theme,
            indexed_colors,
            catalog: BTreeMap::new(),
            catalog_order: Vec::new(),
            warnings: Vec::new(),
        };
        result.read_catalog();
        Ok(result)
    }
    fn read_catalog(&mut self) {
        let extensions = self
            .stylesheet
            .children
            .iter()
            .filter(|node| source::spreadsheet(node, "extLst"))
            .flat_map(|node| node.children.iter())
            .filter(|node| {
                source::spreadsheet(node, "ext")
                    && node.attribute_ns("", "uri")
                        == Some(office_io_common::table_theme::CATALOG_EXTENSION_URI)
            })
            .collect::<Vec<_>>();
        if extensions.is_empty() {
            return;
        }
        let read = || -> Result<Vec<ThemeCatalogEntry>, String> {
            if extensions.len() != 1 {
                return Err("duplicate catalog snapshots".into());
            }
            let states = extensions[0]
                .children
                .iter()
                .filter(|node| node.is(office_io_common::table_theme::CATALOG_NAMESPACE, "catalog"))
                .collect::<Vec<_>>();
            if states.len() != 1
                || states[0].attribute_ns("", "version") != Some("1")
                || !states[0].children.is_empty()
                || states[0].text.len() > office_io_common::table_theme::CATALOG_MAXIMUM_BYTES
            {
                return Err("invalid catalog snapshot or byte budget".into());
            }
            let entries: Vec<ThemeCatalogEntry> =
                serde_json::from_str(&states[0].text).map_err(|error| error.to_string())?;
            office_io_common::table_theme::validate_catalog(&entries)?;
            Ok(entries)
        };
        match read() {
            Ok(entries) => {
                for entry in entries {
                    let current = self.style(&entry.native_name).and_then(|style| {
                        office_io_common::table_theme::catalog_fingerprint(style, &self.dxfs).ok()
                    });
                    if current.as_deref() == Some(entry.fingerprint.as_str()) {
                        self.catalog_order.push(entry.name.clone());
                        self.catalog.insert(entry.native_name.to_lowercase(), entry);
                    } else {
                        self.warnings.push(format!(
                            "TABLE_THEME_CATALOG_STALE: {}: current native style takes precedence",
                            entry.name
                        ));
                    }
                }
            }
            Err(error) => self.warnings.push(format!(
                "TABLE_THEME_CATALOG_INVALID: {error}; current native styles are retained"
            )),
        }
    }
    fn style(&self, name: &str) -> Option<&Element> {
        self.styles.get(name).or_else(|| {
            self.styles
                .iter()
                .find(|(current, _)| current.to_lowercase() == name.to_lowercase())
                .map(|(_, style)| style)
        })
    }
    pub(super) fn table_source(
        &self,
        part_name: String,
        text: String,
        root: &Element,
    ) -> Result<source::OfficeTableSource, String> {
        let mut formats = BTreeMap::new();
        let mut needs_theme = false;
        let ids = source::differential_ids(root)?;
        if ids.iter().any(|&id| id as usize >= self.dxfs.len()) {
            // A missing color predicate prevents filter projection, not table
            // import. All formatting and sort resources remain mandatory.
            let mut required = root.clone();
            for filter in required.children.iter_mut().filter(|node| source::spreadsheet(node, "autoFilter")) {
                for column in filter.children.iter_mut().filter(|node| source::spreadsheet(node, "filterColumn")) {
                    for color in column.children.iter_mut().filter(|node| source::spreadsheet(node, "colorFilter")) {
                        color.attrs.remove("dxfId");
                    }
                }
            }
            if source::differential_ids(&required)?.iter().any(|&id| id as usize >= self.dxfs.len()) {
                return Err("TABLE_SOURCE_INVALID: table differential format is missing".into());
            }
        }
        for id in ids {
            // Preserve the original XML and let the filter importer issue its
            // diagnostic while retaining the actual hidden rows.
            let Some(dxf) = self.dxfs.get(id as usize) else { continue };
            needs_theme |= office_io_common::conditional_format_color::uses_theme(dxf);
            formats.insert(id.to_string(), dxf.render());
        }
        let indexed_colors = if formats.is_empty() {
            None
        } else {
            self.indexed_colors.clone()
        };
        Ok(source::OfficeTableSource {
            part_name,
            xml: text,
            differential_formats_xml: formats,
            theme_xml: if needs_theme {
                self.theme.as_ref().map(Element::render)
            } else {
                None
            },
            indexed_colors,
        })
    }

    pub(super) fn catalog_author(&self, name: &str) -> Option<&ThemeCatalogEntry> {
        self.catalog.values().find(|entry| entry.name == name)
    }
    pub(super) fn catalog(&self) -> serde_json::Map<String, Value> {
        self.catalog
            .values()
            .map(|entry| (entry.name.clone(), Value::Object(entry.definition.clone())))
            .collect()
    }
    pub(super) fn catalog_order(&self) -> Vec<String> {
        self.catalog_order.clone()
    }
    pub(super) fn warnings(&self) -> &[String] {
        &self.warnings
    }
    pub(super) fn native_styles(
        &self,
        regenerated: &std::collections::BTreeSet<String>,
        warnings: &mut Vec<String>,
    ) -> Result<BTreeMap<String, NativeStyleSource>, String> {
        let names = self.styles.keys().filter(|name| {
            !self.catalog.contains_key(&name.to_lowercase())
                && !regenerated.contains(&name.to_lowercase())
        });
        let mut result = BTreeMap::new();
        let mut bytes = 0usize;
        for name in names {
            let Some(source) = self.source(name, warnings)? else {
                continue;
            };
            for text in std::iter::once(&source.style_xml)
                .chain(source.differential_formats_xml.iter())
                .chain(source.theme_xml.iter())
            {
                bytes = bytes
                    .checked_add(text.len())
                    .filter(|bytes| *bytes <= 64 * 1024 * 1024)
                    .ok_or("TABLE_THEME_LIMIT: retained styles exceed 64 MiB")?;
            }
            result.insert(name.clone(), source);
            if result.len() > office_io_common::table_theme::CATALOG_MAXIMUM_ENTRIES {
                return Err("TABLE_THEME_LIMIT: too many retained styles".into());
            }
        }
        Ok(result)
    }
    pub(super) fn default_font(&self) -> Option<Value> {
        self.default_font.clone()
    }
    pub(super) fn cell_fingerprint(&self, index: usize) -> Result<String, String> {
        office_io_common::table_theme::cell_style_fingerprint(&self.stylesheet, index)
    }
    pub(super) fn sheet_properties<R: std::io::BufRead>(
        &self,
        input: R,
        ranges: &[[u32; 4]],
    ) -> Result<BTreeMap<(u32, u16), Vec<String>>, String> {
        if self.cell_xfs.is_empty() {
            return Ok(BTreeMap::new());
        }
        let mut reader = NsReader::from_reader(input);
        let mut path = Vec::new();
        let mut result = BTreeMap::new();
        let mut buffer = Vec::new();
        loop {
            let event = reader
                .read_event_into(&mut buffer)
                .map_err(|error| error.to_string())?;
            let empty = matches!(&event, Event::Empty(_));
            match event {
                Event::Start(node) | Event::Empty(node) => {
                    let (namespace, local) = reader.resolver().resolve_element(node.name());
                    let name = local.as_ref().to_owned();
                    let standard = xlsx_parts::spreadsheet_namespace(namespace);
                    if standard && name == "c" && path == ["worksheet", "sheetData", "row"] {
                        let attrs = xlsx_parts::unqualified_attributes(&reader, &node)?;
                        if let Some(reference) = attrs
                            .get("r")
                            .and_then(|reference| source::range(reference))
                            .filter(|range| range[0] == range[2] && range[1] == range[3])
                        {
                            if ranges.iter().any(|range| {
                                reference[0] >= range[0]
                                    && reference[0] <= range[2]
                                    && reference[1] >= range[1]
                                    && reference[1] <= range[3]
                            }) {
                                let index = attrs.get("s").map_or(Ok(0), |value| {
                                    value.parse::<usize>().map_err(
                                        |_| "TABLE_STYLE_INVALID: invalid cell format index",
                                    )
                                })?;
                                let xf = self
                                    .cell_xfs
                                    .get(index)
                                    .ok_or("TABLE_STYLE_INVALID: missing cell format")?;
                                // Named cell styles retain their full source until their inheritance is modeled.
                                if xf.attrs.get("xfId").is_none_or(|value| value == "0") {
                                    let mut properties = Vec::new();
                                    for (id, flag, field) in [
                                        ("fontId", "applyFont", "font"),
                                        ("fillId", "applyFill", "fill"),
                                        ("borderId", "applyBorder", "border"),
                                        ("numFmtId", "applyNumberFormat", "numberFormat"),
                                    ] {
                                        let apply = source::flag(xf, flag)?;
                                        if apply == Some(true)
                                            || apply.is_none()
                                                && xf
                                                    .attrs
                                                    .get(id)
                                                    .is_some_and(|value| value != "0")
                                        {
                                            properties.push(field.into());
                                        }
                                    }
                                    if source::flag(xf, "applyAlignment")? != Some(false)
                                        && xf.child("alignment").is_some()
                                    {
                                        properties.extend(
                                            [
                                                "horizontal",
                                                "vertical",
                                                "wrap",
                                                "rotation",
                                                "rotationVertical",
                                                "indent",
                                                "shrinkToFit",
                                            ]
                                            .into_iter()
                                            .map(String::from),
                                        );
                                    }
                                    if source::flag(xf, "applyProtection")? != Some(false)
                                        && xf.child("protection").is_some()
                                    {
                                        properties.push("protection".into());
                                    }
                                    result.insert(
                                        (
                                            reference[0],
                                            u16::try_from(reference[1]).map_err(
                                                |_| "TABLE_STYLE_INVALID: cell column overflow",
                                            )?,
                                        ),
                                        properties,
                                    );
                                }
                            }
                        }
                    }
                    if !empty {
                        path.push(if standard { name } else { String::new() });
                    }
                }
                Event::End(_) => {
                    path.pop();
                }
                Event::DocType(_) => {
                    return Err("TABLE_STYLE_INVALID: worksheet DTD is unsupported".into());
                }
                Event::Eof => break,
                _ => {}
            }
            buffer.clear();
        }
        Ok(result)
    }
    pub(super) fn fingerprint(&self, info: &Element, theme: &ThemeState) -> Result<String, String> {
        let style = self
            .style(&theme.native_name)
            .ok_or("TABLE_THEME_INVALID: current custom table style is missing")?;
        office_io_common::table_theme::fingerprint(info, style, &self.dxfs)
    }
    pub(super) fn source(
        &self,
        name: &str,
        warnings: &mut Vec<String>,
    ) -> Result<Option<NativeStyleSource>, String> {
        let Some(source) = self.style(name) else {
            return Ok(None);
        };
        let mut style = source.clone();
        let mut dxfs = Vec::new();
        let mut remap = BTreeMap::new();
        let mut incomplete = false;
        for part in &mut style.children {
            if !source::spreadsheet(part, "tableStyleElement") {
                continue;
            }
            let Some(id) = part.attrs.get("dxfId") else {
                continue;
            };
            let Some((index, dxf)) = id
                .parse::<usize>()
                .ok()
                .and_then(|index| self.dxfs.get(index).map(|dxf| (index, dxf)))
            else {
                incomplete = true;
                break;
            };
            let next = *remap.entry(index).or_insert_with(|| {
                let index = dxfs.len();
                dxfs.push(dxf.render());
                index
            });
            part.set_attr("dxfId", next.to_string());
        }
        // Keep the original index space if it cannot be safely compacted. An
        // unrelated incomplete style must not erase every table's metadata.
        if incomplete {
            style = source.clone();
            dxfs = self.dxfs.iter().map(Element::render).collect();
        }
        let needs_theme = office_io_common::conditional_format_color::uses_theme(&style)
            || dxfs.iter().any(|dxf| {
                xml::parse(dxf)
                    .is_ok_and(|dxf| office_io_common::conditional_format_color::uses_theme(&dxf))
            });
        let result = NativeStyleSource {
            style_xml: style.render(),
            differential_formats_xml: dxfs,
            theme_xml: if needs_theme {
                self.theme.as_ref().map(Element::render)
            } else {
                None
            },
            indexed_colors: self.indexed_colors.clone(),
        };
        result.validate_budget()?;
        if let Err(error) = result.read() {
            let warning = format!(
                "TABLE_THEME_SOURCE_RETAINED: {name}: {error}; raw style resources are retained and require repair before Office export"
            );
            if !warnings.contains(&warning) {
                warnings.push(warning);
            }
        }
        Ok(Some(result))
    }
}

fn indexed_palette(root: &Element) -> Result<Option<Vec<String>>, String> {
    let palettes = root
        .children
        .iter()
        .filter(|node| source::spreadsheet(node, "colors"))
        .flat_map(|colors| {
            colors
                .children
                .iter()
                .filter(|node| source::spreadsheet(node, "indexedColors"))
        })
        .collect::<Vec<_>>();
    if palettes.len() > 1 {
        return Err("TABLE_THEME_INVALID: multiple indexed palettes".into());
    }
    palettes
        .first()
        .map(|colors| {
            if colors.children.len() > 256 {
                return Err("TABLE_THEME_LIMIT: indexed palette exceeds 256 entries".into());
            }
            colors
                .children
                .iter()
                .map(|color| {
                    let value = color
                        .attribute_ns("", "rgb")
                        .filter(|value| {
                            source::spreadsheet(color, "rgbColor")
                                && matches!(value.len(), 6 | 8)
                                && value.bytes().all(|value| value.is_ascii_hexdigit())
                        })
                        .ok_or("TABLE_THEME_INVALID: invalid indexed palette entry")?;
                    Ok(if value.len() == 6 {
                        format!("FF{}", value.to_ascii_uppercase())
                    } else {
                        value.to_ascii_uppercase()
                    })
                })
                .collect::<Result<Vec<_>, String>>()
        })
        .transpose()
}

pub(super) fn cell_style_indices<R: std::io::BufRead>(
    input: R,
) -> Result<BTreeMap<(u32, u16), usize>, String> {
    let mut reader = NsReader::from_reader(input);
    let mut path = Vec::new();
    let mut result = BTreeMap::new();
    let mut buffer = Vec::new();
    loop {
        let event = reader
            .read_event_into(&mut buffer)
            .map_err(|error| error.to_string())?;
        let empty = matches!(&event, Event::Empty(_));
        match event {
            Event::Start(node) | Event::Empty(node) => {
                let (namespace, local) = reader.resolver().resolve_element(node.name());
                let name = local.as_ref().to_owned();
                let standard = xlsx_parts::spreadsheet_namespace(namespace);
                if standard && name == "c" && path == ["worksheet", "sheetData", "row"] {
                    let attrs = xlsx_parts::unqualified_attributes(&reader, &node)?;
                    if let Some(reference) = attrs
                        .get("r")
                        .and_then(|reference| source::range(reference))
                        .filter(|range| range[0] == range[2] && range[1] == range[3])
                    {
                        let index = attrs.get("s").map_or(Ok(0), |value| {
                            value
                                .parse::<usize>()
                                .map_err(|_| "TABLE_STYLE_INVALID: invalid cell format index")
                        })?;
                        result.insert(
                            (
                                reference[0],
                                u16::try_from(reference[1])
                                    .map_err(|_| "TABLE_STYLE_INVALID: cell column overflow")?,
                            ),
                            index,
                        );
                        if result.len() > 1_048_576 {
                            return Err(
                                "TABLE_STYLE_LIMIT: cell style index budget exceeded".into()
                            );
                        }
                    }
                }
                if !empty {
                    path.push(if standard { name } else { String::new() });
                }
            }
            Event::End(_) => {
                path.pop();
            }
            Event::DocType(_) => {
                return Err("TABLE_STYLE_INVALID: worksheet DTD is unsupported".into());
            }
            Event::Eof => break,
            _ => {}
        }
        buffer.clear();
    }
    Ok(result)
}
