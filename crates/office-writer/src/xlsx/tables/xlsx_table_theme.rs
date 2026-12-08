//! Native tableStyle/DXF projection, sharing the authored palette with Canvas.
use super::{StyleRegistry, WorkbookInput};
use crate::ExportError;
use office_io_common::{
    conditional_format_xml::{self as xml, Element},
    table_theme::{NativeStyleSource, ThemeCatalogEntry, ThemeState},
};
use serde_json::{Map, Value, json};

fn invalid(message: impl Into<String>) -> ExportError {
    ExportError::invalid(format!("TABLE_THEME_INVALID: {}", message.into()))
}

fn native_sources(workbook: &WorkbookInput) -> impl Iterator<Item = &NativeStyleSource> {
    workbook
        .tables
        .iter()
        .filter(|table| table.style_definition.is_none())
        .filter_map(|table| table.native_style_source.as_ref())
        .chain(workbook.native_table_themes.values())
}

fn assert_source_budget(workbook: &WorkbookInput) -> Result<(), ExportError> {
    let mut bytes = 0usize;
    let mut admit = |text: &str| -> Result<(), ExportError> {
        bytes = bytes
            .checked_add(text.len())
            .filter(|bytes| *bytes <= office_io_common::sheet_table_source::WORKBOOK_BYTE_LIMIT)
            .ok_or_else(|| {
                ExportError::invalid(
                    "TABLE_THEME_LIMIT: retained table XML and style dependencies exceed 64 MiB",
                )
            })?;
        Ok(())
    };
    for table in &workbook.tables {
        if let Some(source) = &table.office_source {
            for text in source.resource_texts() {
                admit(text)?;
            }
        }
    }
    for source in workbook
        .tables
        .iter()
        .filter_map(|table| table.native_style_source.as_ref())
        .chain(workbook.native_table_themes.values())
    {
        source.validate_budget().map_err(invalid)?;
        for text in std::iter::once(&source.style_xml)
            .chain(source.differential_formats_xml.iter())
            .chain(source.theme_xml.iter())
        {
            admit(text)?;
        }
    }
    Ok(())
}

/// Office has one workbook theme. Keep declared table dependencies together
/// with the theme already selected by conditional formats and sparklines.
pub(super) fn merge_theme(
    workbook: &WorkbookInput,
    previous: Option<String>,
) -> Result<Option<String>, ExportError> {
    assert_source_budget(workbook)?;
    let mut selected = previous
        .map(|source| xml::parse(&source).map(|node| (node.fingerprint(), source)))
        .transpose()
        .map_err(invalid)?;
    for source in native_sources(workbook) {
        let (style, dxfs) = source.read().map_err(invalid)?;
        if !std::iter::once(&style)
            .chain(dxfs.iter())
            .any(office_io_common::conditional_format_color::uses_theme)
        {
            continue;
        }
        if let Some(theme) = source.theme().map_err(invalid)? {
            let fingerprint = theme.fingerprint();
            if selected
                .as_ref()
                .is_some_and(|(current, _)| current != &fingerprint)
            {
                return Err(ExportError::invalid(
                    "TABLE_THEME_CONFLICT: native table styles and other workbook resources declare different themes",
                ));
            }
            if selected.is_none() {
                selected = Some((fingerprint, source.theme_xml.clone().unwrap()));
            }
        }
    }
    for source in workbook
        .tables
        .iter()
        .filter_map(|table| table.office_source.as_ref())
    {
        let dxfs = source.differential_formats().map_err(invalid)?;
        if !dxfs
            .values()
            .any(office_io_common::conditional_format_color::uses_theme)
        {
            continue;
        }
        if let Some(theme) = source.theme().map_err(invalid)? {
            let fingerprint = theme.fingerprint();
            if selected
                .as_ref()
                .is_some_and(|(current, _)| current != &fingerprint)
            {
                return Err(ExportError::invalid(
                    "TABLE_THEME_CONFLICT: native table column formats declare a different workbook theme",
                ));
            }
            if selected.is_none() {
                selected = Some((fingerprint, source.theme_xml.clone().unwrap()));
            }
        }
    }
    Ok(selected.map(|(_, source)| source))
}

fn uses_indexed(node: &Element) -> bool {
    (matches!(
        node.namespace.as_str(),
        xml::MAIN_NAMESPACE | xml::STRICT_MAIN_NAMESPACE | xml::X14_NAMESPACE
    ) && matches!(
        node.name.as_str(),
        "color"
            | "fgColor"
            | "bgColor"
            | "fillColor"
            | "borderColor"
            | "negativeFillColor"
            | "negativeBorderColor"
            | "axisColor"
    ) && node.attribute_ns("", "indexed").is_some())
        || node.children.iter().any(uses_indexed)
}
pub(super) fn selected_palette(
    workbook: &WorkbookInput,
) -> Result<Option<Vec<String>>, ExportError> {
    for source in native_sources(workbook) {
        let Some(palette) = &source.indexed_colors else {
            continue;
        };
        let (style, dxfs) = source.read().map_err(invalid)?;
        if std::iter::once(&style).chain(dxfs.iter()).any(uses_indexed) {
            return Ok(Some(
                palette
                    .iter()
                    .map(|color| {
                        if color.len() == 6 {
                            format!("FF{}", color.to_ascii_uppercase())
                        } else {
                            color.to_ascii_uppercase()
                        }
                    })
                    .collect(),
            ));
        }
    }
    Ok(None)
}
pub(super) fn assert_palette(
    workbook: &WorkbookInput,
    selected: Option<&[String]>,
) -> Result<(), ExportError> {
    for source in native_sources(workbook) {
        let (style, dxfs) = source.read().map_err(invalid)?;
        for node in std::iter::once(&style)
            .chain(dxfs.iter())
            .filter(|node| uses_indexed(node))
        {
            let mut original = node.clone();
            let mut output = node.clone();
            office_io_common::table_theme::materialize_indexed_colors(
                &mut original,
                source.indexed_colors.as_deref(),
            )
            .map_err(invalid)?;
            office_io_common::table_theme::materialize_indexed_colors(&mut output, selected)
                .map_err(invalid)?;
            if original.fingerprint() != output.fingerprint() {
                return Err(ExportError::invalid(
                    "TABLE_PALETTE_CONFLICT: the selected workbook palette changes retained native table colors",
                ));
            }
        }
    }
    Ok(())
}
fn element(name: &str) -> Element {
    Element::new(xml::MAIN_NAMESPACE, name)
}
fn valued(name: &str, key: &str, value: impl Into<String>) -> Element {
    let mut node = element(name);
    node.set_attr(key, value);
    node
}
fn rgb(value: &str) -> Result<String, ExportError> {
    let ([r, g, b], alpha) = office_io_common::chart_color::rgba(value).map_err(invalid)?;
    Ok(format!(
        "{:02X}{r:02X}{g:02X}{b:02X}",
        (alpha * 255.0).round() as u8
    ))
}
fn color(name: &str, value: &str) -> Result<Element, ExportError> {
    Ok(if value.eq_ignore_ascii_case("none") {
        valued(name, "auto", "1")
    } else {
        valued(name, "rgb", rgb(value)?)
    })
}
fn differential(style: &Value, registry: &mut StyleRegistry) -> Result<Element, ExportError> {
    let style = style
        .as_object()
        .ok_or_else(|| invalid("theme section must be a style object"))?;
    let mut dxf = element("dxf");
    if let Some(source) = style.get("font").filter(|value| !value.is_null()) {
        let source = source
            .as_object()
            .ok_or_else(|| invalid("font must be an object"))?;
        let mut font = element("font");
        if let Some(name) = source.get("family").and_then(Value::as_str) {
            font.push(valued("name", "val", name));
        }
        if let Some(size) = source.get("size") {
            let size = size
                .as_f64()
                .filter(|size| *size > 0.0 && *size <= 409.0)
                .ok_or_else(|| invalid("font size is outside Office limits"))?;
            font.push(valued("sz", "val", super::format_number(size)));
        }
        for (key, name) in [
            ("bold", "b"),
            ("italic", "i"),
            ("underline", "u"),
            ("strike", "strike"),
        ] {
            if let Some(flag) = source.get(key) {
                let flag = flag
                    .as_bool()
                    .ok_or_else(|| invalid("font flag must be boolean"))?;
                font.push(valued(
                    name,
                    "val",
                    if name == "u" {
                        if flag { "single" } else { "none" }
                    } else if flag {
                        "1"
                    } else {
                        "0"
                    },
                ));
            }
        }
        if let Some(value) = source.get("color") {
            font.push(if value.is_null() {
                valued("color", "auto", "1")
            } else {
                color(
                    "color",
                    value
                        .as_str()
                        .ok_or_else(|| invalid("font color must be a string or null"))?,
                )?
            });
        }
        dxf.push(font);
    }
    if let Some(pattern) = style.get("numberFormat").and_then(Value::as_str) {
        let id = if let Some(id) = registry.num_fmt_ids.get(pattern) {
            *id
        } else {
            let id = 164 + registry.num_fmts.len() as u32;
            registry.num_fmts.push(pattern.into());
            registry.num_fmt_ids.insert(pattern.into(), id);
            id
        };
        let mut format = valued("numFmt", "numFmtId", id.to_string());
        format.set_attr("formatCode", pattern);
        dxf.push(format);
    }
    if let Some(value) = style.get("fill") {
        let value = if value.is_null() {
            "none"
        } else {
            value
                .as_str()
                .ok_or_else(|| invalid("fill must be a string or null"))?
        };
        let mut fill = element("fill");
        let mut pattern = valued(
            "patternFill",
            "patternType",
            if value == "none" { "none" } else { "solid" },
        );
        if value != "none" {
            pattern.push(color("fgColor", value)?);
        }
        fill.push(pattern);
        dxf.push(fill);
    }
    let mut alignment = element("alignment");
    for (key, native) in [("horizontal", "horizontal"), ("vertical", "vertical")] {
        if let Some(value) = style.get(key).and_then(Value::as_str) {
            alignment.set_attr(native, if value == "middle" { "center" } else { value });
        }
    }
    for (key, native) in [("wrap", "wrapText"), ("shrinkToFit", "shrinkToFit")] {
        if let Some(value) = style.get(key) {
            alignment.set_attr(
                native,
                if value
                    .as_bool()
                    .ok_or_else(|| invalid("alignment flag must be boolean"))?
                {
                    "1"
                } else {
                    "0"
                },
            );
        }
    }
    if let Some(value) = style.get("wrapStrategy") {
        let value = value
            .as_str()
            .filter(|value| matches!(*value, "wrap" | "clip" | "overflow"))
            .ok_or_else(|| invalid("invalid wrap strategy"))?;
        alignment.set_attr("wrapText", if value == "wrap" { "1" } else { "0" });
    }
    if let Some(value) = style.get("indent") {
        let indent = value
            .as_u64()
            .filter(|value| *value <= 250)
            .ok_or_else(|| invalid("indent exceeds native limits"))?;
        alignment.set_attr("indent", indent.to_string());
    }
    if let Some(value) = style.get("rotation") {
        let rotation = value
            .as_i64()
            .filter(|value| (-90..=90).contains(value))
            .ok_or_else(|| invalid("invalid rotation"))?;
        alignment.set_attr(
            "textRotation",
            if rotation < 0 {
                90 - rotation
            } else {
                rotation
            }
            .to_string(),
        );
    }
    if style.get("rotationVertical").and_then(Value::as_bool) == Some(true) {
        alignment.set_attr("textRotation", "255");
    }
    if !alignment.attrs.is_empty() {
        dxf.push(alignment);
    }
    if let Some(value) = style.get("border").filter(|value| !value.is_null()) {
        let source = value
            .as_object()
            .ok_or_else(|| invalid("border must be an object"))?;
        let mut border = element("border");
        for name in ["left", "right", "top", "bottom"] {
            let Some(value) = source.get(name) else {
                continue;
            };
            let mut edge = element(name);
            if let Some(value) = value.as_object() {
                if let Some(style) = value.get("style").and_then(Value::as_str) {
                    edge.set_attr("style", style);
                }
                if let Some(value) = value.get("color").and_then(Value::as_str) {
                    edge.push(color("color", value)?);
                }
            } else if !value.is_null() {
                return Err(invalid("border edge must be an object or null"));
            }
            border.push(edge);
        }
        let up = source.get("diagonalUp").filter(|value| !value.is_null());
        let down = source.get("diagonalDown").filter(|value| !value.is_null());
        if let (Some(up), Some(down)) = (up, down) {
            if up != down {
                return Err(invalid("two native diagonal directions must share one pen"));
            }
        }
        if let Some(value) = down.or(up) {
            let value = value
                .as_object()
                .ok_or_else(|| invalid("diagonal pen must be an object"))?;
            border.set_attr("diagonalUp", if up.is_some() { "1" } else { "0" });
            border.set_attr("diagonalDown", if down.is_some() { "1" } else { "0" });
            let mut edge = element("diagonal");
            if let Some(style) = value.get("style").and_then(Value::as_str) {
                edge.set_attr("style", style);
            }
            if let Some(value) = value.get("color").and_then(Value::as_str) {
                edge.push(color("color", value)?);
            }
            border.push(edge);
        }
        dxf.push(border);
    } else if style.get("border").is_some_and(Value::is_null) {
        let mut border = element("border");
        border.set_attr("diagonalUp", "0");
        border.set_attr("diagonalDown", "0");
        for name in ["left", "right", "top", "bottom", "diagonal"] {
            border.push(element(name));
        }
        dxf.push(border);
    }
    dxf.validate_fragment().map_err(invalid)?;
    Ok(dxf)
}

fn compose(sections: impl IntoIterator<Item = Value>) -> Map<String, Value> {
    let mut result = Map::new();
    for section in sections {
        let Some(section) = section.as_object() else {
            continue;
        };
        for (key, value) in section {
            if matches!(key.as_str(), "font" | "border" | "metadata") {
                if let Some(source) = value.as_object() {
                    let mut group = result
                        .get(key)
                        .and_then(Value::as_object)
                        .cloned()
                        .unwrap_or_default();
                    group.extend(source.clone());
                    result.insert(key.clone(), Value::Object(group));
                    continue;
                }
            }
            result.insert(key.clone(), value.clone());
        }
        if let Some(strategy) = section.get("wrapStrategy").and_then(Value::as_str) {
            result.insert("wrap".into(), json!(strategy == "wrap"));
        } else if let Some(wrap) = section.get("wrap").and_then(Value::as_bool) {
            result.insert(
                "wrapStrategy".into(),
                json!(if wrap { "wrap" } else { "overflow" }),
            );
        }
    }
    result
}

pub(super) fn projection_fingerprint(
    info: &Element,
    theme: &ThemeState,
    registry: &StyleRegistry,
) -> Result<String, ExportError> {
    let source = registry
        .table_styles
        .get(&theme.native_name)
        .ok_or_else(|| invalid("native table style was not registered"))?;
    let source = xml::parse(source).map_err(invalid)?;
    let dxfs = registry
        .conditional_styles
        .iter()
        .map(|source| xml::parse(source))
        .collect::<Result<Vec<_>, _>>()
        .map_err(invalid)?;
    office_io_common::table_theme::fingerprint(info, &source, &dxfs).map_err(invalid)
}

fn register_native(
    name: &str,
    source: &NativeStyleSource,
    registry: &mut StyleRegistry,
) -> Result<(), ExportError> {
    let (mut style, dxfs) = source.read().map_err(invalid)?;
    super::table::normalize_namespaces(&mut style);
    let current_name = registry
        .table_styles
        .keys()
        .find(|current| current.to_lowercase() == name.to_lowercase())
        .cloned();
    style.set_attr("name", current_name.as_deref().unwrap_or(name));
    let mut remap = Vec::with_capacity(dxfs.len());
    for mut dxf in dxfs {
        super::table::normalize_namespaces(&mut dxf);
        remap.push(registry.register_conditional_style_xml(&dxf));
    }
    for part in &mut style.children {
        if !office_io_common::sheet_table_source::spreadsheet(part, "tableStyleElement") {
            continue;
        }
        if let Some(id) = part.attrs.get("dxfId") {
            let index = id
                .parse::<usize>()
                .ok()
                .and_then(|id| remap.get(id))
                .ok_or_else(|| invalid("missing source differential format"))?;
            part.set_attr("dxfId", index.to_string());
        }
    }
    let rendered = style.render();
    if current_name
        .as_ref()
        .and_then(|name| registry.table_styles.get(name))
        .is_some_and(|existing| existing != &rendered)
    {
        return Err(invalid(
            "conflicting native custom table styles have the same name",
        ));
    }
    registry
        .table_styles
        .insert(current_name.unwrap_or_else(|| name.into()), rendered);
    Ok(())
}

fn register_definition(
    definition: &Map<String, Value>,
    native_name: &str,
    registry: &mut StyleRegistry,
) -> Result<(), ExportError> {
    let mut native = element("tableStyle");
    native.set_attr("name", native_name);
    native.set_attr("table", "1");
    native.set_attr("pivot", "0");
    for (section, kind) in [
        ("wholeStyle", "wholeTable"),
        ("headerRowStyle", "headerRow"),
        ("lastRowStyle", "totalRow"),
        ("headerColumnStyle", "firstColumn"),
        ("lastColumnStyle", "lastColumn"),
        ("firstRowStyle", "firstRowStripe"),
        ("secondRowStyle", "secondRowStripe"),
        ("secondColumnStyle", "firstColumnStripe"),
        ("firstColumnStyle", "secondColumnStripe"),
    ] {
        let style = definition.get(section).or_else(|| match section {
            "firstColumnStyle" => definition.get("firstRowStyle"),
            "secondColumnStyle" => definition.get("secondRowStyle"),
            _ => None,
        });
        let Some(style) = style.filter(|value| !value.is_null()) else {
            continue;
        };
        let dxf = differential(style, registry)?;
        let index = registry.register_conditional_style_xml(&dxf);
        let mut part = valued("tableStyleElement", "type", kind);
        part.set_attr("dxfId", index.to_string());
        if kind.ends_with("Stripe") {
            part.set_attr("size", "1");
        }
        native.push(part);
    }
    for (kind, column, row) in [
        ("firstHeaderCell", "headerColumnStyle", "headerRowStyle"),
        ("lastHeaderCell", "lastColumnStyle", "headerRowStyle"),
        ("firstTotalCell", "headerColumnStyle", "lastRowStyle"),
        ("lastTotalCell", "lastColumnStyle", "lastRowStyle"),
    ] {
        let composed = compose([
            definition.get(column).cloned().unwrap_or(Value::Null),
            definition.get(row).cloned().unwrap_or(Value::Null),
        ]);
        if composed.is_empty() {
            continue;
        }
        let dxf = differential(&Value::Object(composed), registry)?;
        let index = registry.register_conditional_style_xml(&dxf);
        let mut part = valued("tableStyleElement", "type", kind);
        part.set_attr("dxfId", index.to_string());
        native.push(part);
    }
    native.set_attr("count", native.children.len().to_string());
    native.validate_fragment().map_err(invalid)?;
    registry
        .table_styles
        .insert(native_name.into(), native.render());
    Ok(())
}

/// The authored theme remains unchanged. Per-table emphasis keeps its outer
/// border and supplies bold only if the theme has not explicitly chosen it.
fn table_option_definition(
    definition: &Map<String, Value>,
    first: Option<bool>,
    last: Option<bool>,
) -> Map<String, Value> {
    let mut result = definition.clone();
    for (section, enabled) in [("headerColumnStyle", first), ("lastColumnStyle", last)] {
        let Some(enabled) = enabled else {
            continue;
        };
        let source = definition.get(section).and_then(Value::as_object);
        let mut style = if enabled {
            source.cloned().unwrap_or_default()
        } else {
            Map::new()
        };
        if enabled {
            let mut font = Map::from_iter([("bold".into(), json!(true))]);
            if let Some(existing) = source
                .and_then(|style| style.get("font"))
                .and_then(Value::as_object)
            {
                font.extend(existing.clone());
            }
            style.insert("font".into(), Value::Object(font));
        } else if let Some(border) = source
            .and_then(|style| style.get("border"))
            .filter(|value| !value.is_null())
        {
            style.insert("border".into(), border.clone());
        }
        if style.is_empty() {
            result.remove(section);
        } else {
            result.insert(section.into(), Value::Object(style));
        }
    }
    result
}

pub(super) fn append_catalog(
    workbook: &WorkbookInput,
    mut styles: String,
) -> Result<String, ExportError> {
    if workbook.table_theme_catalog.is_empty() {
        return Ok(styles);
    }
    office_io_common::table_theme::validate_catalog(&workbook.table_theme_catalog)
        .map_err(invalid)?;
    let mut snapshot = Element::new(office_io_common::table_theme::CATALOG_NAMESPACE, "catalog");
    snapshot.set_attr("version", "1");
    snapshot.set_text(
        office_io_common::xml_json::text(&workbook.table_theme_catalog)
            .map_err(|error| invalid(error.to_string()))?,
    );
    let mut extension = valued(
        "ext",
        "uri",
        office_io_common::table_theme::CATALOG_EXTENSION_URI,
    );
    extension.push(snapshot);
    let mut extensions = element("extLst");
    extensions.push(extension);
    let position = styles
        .rfind("</styleSheet>")
        .ok_or_else(|| invalid("missing generated styles root"))?;
    let extension = extensions.render();
    if styles
        .len()
        .checked_add(extension.len())
        .is_none_or(|bytes| bytes > xml::XML_FRAGMENT_BYTE_LIMIT)
    {
        return Err(ExportError::invalid(
            "TABLE_THEME_CATALOG_LIMIT: current styles and escaped catalog exceed the readable XML byte budget",
        ));
    }
    styles.insert_str(position, &extension);
    Ok(styles)
}

pub(super) fn prepare(
    workbook: &mut WorkbookInput,
    registry: &mut StyleRegistry,
) -> Result<(), ExportError> {
    let default_style = workbook.default_style.clone().unwrap_or_else(|| json!({}));
    let mut reserved = workbook
        .tables
        .iter()
        .filter(|table| table.native_style_source.is_some())
        .map(|table| table.style_name.to_lowercase())
        .chain(
            workbook
                .native_table_themes
                .keys()
                .map(|name| name.to_lowercase()),
        )
        .collect::<std::collections::BTreeSet<_>>();
    if workbook.native_table_themes.len() > office_io_common::table_theme::CATALOG_MAXIMUM_ENTRIES
        || workbook.range_themes.len() > office_io_common::table_theme::CATALOG_MAXIMUM_ENTRIES
    {
        return Err(invalid("theme resource count exceeds catalog budget"));
    }
    let mut native_bytes = 0usize;
    let mut native_names = std::collections::BTreeSet::new();
    for (name, source) in &workbook.native_table_themes {
        if name.trim().is_empty()
            || name.chars().count() > 255
            || name.chars().any(char::is_control)
            || !native_names.insert(name.to_lowercase())
        {
            return Err(invalid(
                "invalid or duplicate retained native style identity",
            ));
        }
        for text in std::iter::once(&source.style_xml)
            .chain(source.differential_formats_xml.iter())
            .chain(source.theme_xml.iter())
        {
            native_bytes = native_bytes
                .checked_add(text.len())
                .filter(|bytes| *bytes <= 64 * 1024 * 1024)
                .ok_or_else(|| invalid("retained native styles exceed 64 MiB"))?;
        }
        register_native(name, source, registry)?;
    }
    workbook.table_theme_catalog.clear();
    let catalog_names = workbook
        .range_theme_order
        .clone()
        .unwrap_or_else(|| workbook.range_themes.keys().cloned().collect());
    if catalog_names.len() != workbook.range_themes.len()
        || catalog_names
            .iter()
            .collect::<std::collections::BTreeSet<_>>()
            .len()
            != catalog_names.len()
        || catalog_names
            .iter()
            .any(|name| !workbook.range_themes.contains_key(name))
    {
        return Err(invalid(
            "catalog order does not match authored theme identities",
        ));
    }
    for (index, name) in catalog_names.iter().enumerate() {
        let raw = &workbook.range_themes[name];
        let definition = raw
            .as_object()
            .filter(|definition| {
                definition.get("name").and_then(Value::as_str) == Some(name.as_str())
            })
            .ok_or_else(|| invalid("catalog key and authored theme identity differ"))?
            .clone();
        let mut native_name = name.clone();
        let base = format!("OfficeStudioCatalog{}", index + 1);
        let mut suffix = 1usize;
        if reserved.contains(&native_name.to_lowercase()) || native_builtin(&native_name) {
            native_name = base.clone();
        }
        while reserved.contains(&native_name.to_lowercase())
            || registry
                .table_styles
                .keys()
                .any(|name| name.to_lowercase() == native_name.to_lowercase())
        {
            native_name = format!("{base}_{suffix}");
            suffix += 1;
        }
        let proof = ThemeCatalogEntry {
            name: name.clone(),
            definition,
            native_name,
            fingerprint: "pending".into(),
        };
        proof.validate().map_err(invalid)?;
        register_definition(&proof.definition, &proof.native_name, registry)?;
        reserved.insert(proof.native_name.to_lowercase());
        workbook.table_theme_catalog.push(proof);
    }
    if !workbook.table_theme_catalog.is_empty() {
        let dxfs = registry
            .conditional_styles
            .iter()
            .map(|source| xml::parse(source))
            .collect::<Result<Vec<_>, _>>()
            .map_err(invalid)?;
        for proof in &mut workbook.table_theme_catalog {
            let style = xml::parse(&registry.table_styles[&proof.native_name]).map_err(invalid)?;
            proof.fingerprint = office_io_common::table_theme::catalog_fingerprint(&style, &dxfs)
                .map_err(invalid)?;
        }
    }
    office_io_common::table_theme::validate_catalog(&workbook.table_theme_catalog)
        .map_err(invalid)?;
    for table in &mut workbook.tables {
        let catalog = workbook
            .table_theme_catalog
            .iter()
            .find(|entry| entry.name == table.style_name);
        let bound_catalog = if let Some(name) = &table.style_catalog_name {
            let entry = catalog
                .filter(|entry| {
                    name == &entry.name
                        && table.native_style_source.is_none()
                        && table
                            .style_definition
                            .as_ref()
                            .is_none_or(|definition| definition == &entry.definition)
                })
                .ok_or_else(|| {
                    invalid("derived catalog binding has no matching authored definition")
                })?;
            Some(entry)
        } else if table.style_definition.is_none() && table.native_style_source.is_none() {
            catalog
        } else {
            None
        };
        let definition = if table.native_style_source.is_some() {
            table.style_definition.clone()
        } else {
            table
                .style_definition
                .clone()
                .or_else(|| {
                    workbook
                        .range_themes
                        .get(&table.style_name)
                        .and_then(Value::as_object)
                        .cloned()
                })
                .or(office_io_common::table_theme::preset(&table.style_name).map_err(invalid)?)
        };
        let Some(mut definition) = definition else {
            if let Some(source) = &table.native_style_source {
                register_native(&table.style_name, source, registry)?;
            } else if !native_builtin(&table.style_name) {
                return Err(invalid(
                    "custom table style has no retained definition or native resources",
                ));
            }
            continue;
        };
        definition.insert("name".into(), json!(table.style_name));
        let native_definition =
            table_option_definition(&definition, table.show_first_column, table.show_last_column);
        let native_name =
            if let Some(entry) = bound_catalog.filter(|_| native_definition == definition) {
                entry.native_name.clone()
            } else {
                let base = format!(
                    "OfficeStudioTable{}",
                    table
                        .office_table_id
                        .ok_or_else(|| invalid("missing prepared table identity"))?
                );
                let mut name = base.clone();
                let mut suffix = 1usize;
                while reserved.contains(&name.to_lowercase())
                    || registry
                        .table_styles
                        .keys()
                        .any(|current| current.to_lowercase() == name.to_lowercase())
                {
                    name = format!("{base}_{suffix}");
                    suffix += 1;
                }
                register_definition(&native_definition, &name, registry)?;
                reserved.insert(name.to_lowercase());
                name
            };
        let flags = [
            ("showFirstColumn", table.show_first_column),
            ("showLastColumn", table.show_last_column),
            ("showRowStripes", table.show_row_stripes),
            ("showColumnStripes", table.show_column_stripes),
        ]
        .into_iter()
        .map(|(key, value)| (key.into(), json!(value)))
        .collect();
        let theme = ThemeState {
            name: table.style_name.clone(),
            definition: definition.clone(),
            native_name,
            fingerprint: String::new(),
            catalog_name: bound_catalog.map(|entry| entry.name.clone()),
            flags,
            cell_styles: Vec::new(),
        };
        theme.validate().map_err(invalid)?;
        table.theme_projection = Some(theme);
        // Native totalRow does not apply to a last data row. Materialize that
        // one row, including sparse blanks, while native bands cover the body.
        if !table.show_totals_row {
            let Some((r1, c1, row, c2)) = super::table::bounds(&table.range) else {
                return Err(invalid("invalid theme range"));
            };
            let sheet = workbook
                .sheets
                .iter_mut()
                .find(|sheet| sheet.id == table.sheet_id)
                .ok_or_else(|| invalid("missing theme worksheet"))?;
            let keys = sheet
                .cells
                .iter()
                .filter_map(|(key, value)| {
                    super::cell_from_entry(key, value).and_then(|cell| {
                        (cell.row == Some(row)).then_some((cell.col?, key.clone()))
                    })
                })
                .collect::<std::collections::BTreeMap<_, _>>();
            for col in c1..=c2 {
                let offset = row - r1 + u32::from(!table.show_header_row);
                let column = col - c1;
                let parts = [
                    "wholeStyle",
                    if offset % 2 == 1 {
                        "firstRowStyle"
                    } else {
                        "secondRowStyle"
                    },
                    if column % 2 == 1 {
                        "firstColumnStyle"
                    } else {
                        "secondColumnStyle"
                    },
                    if col == c1 { "headerColumnStyle" } else { "" },
                    if col == c2 { "lastColumnStyle" } else { "" },
                    if row == r1 && table.show_header_row {
                        "headerRowStyle"
                    } else {
                        ""
                    },
                    "lastRowStyle",
                ];
                let patch = compose(
                    parts
                        .iter()
                        .enumerate()
                        .filter(|(index, _)| {
                            !(*index == 1 && table.show_row_stripes == Some(false)
                                || *index == 2 && table.show_column_stripes != Some(true))
                        })
                        .map(|(_, key)| {
                            native_definition
                                .get(*key)
                                .or_else(|| match *key {
                                    "firstColumnStyle" => native_definition.get("firstRowStyle"),
                                    "secondColumnStyle" => native_definition.get("secondRowStyle"),
                                    _ => None,
                                })
                                .cloned()
                                .unwrap_or(Value::Null)
                        }),
                );
                let key = keys
                    .get(&col)
                    .cloned()
                    .unwrap_or_else(|| format!("{row}:{col}"));
                let cell = sheet.cells.entry(key).or_insert_with(|| json!({"row":row,"col":col,"value":null,"style":default_style,"authoredStyle":{}}));
                let original_style = cell.get("style").cloned().unwrap_or(Value::Null);
                let current =
                    Value::Object(compose([default_style.clone(), original_style.clone()]));
                let direct = cell.get("authoredStyle").cloned();
                let source = direct
                    .as_ref()
                    .or(Some(&original_style))
                    .and_then(Value::as_object)
                    .cloned()
                    .unwrap_or_default();
                cell["style"] = Value::Object(if let Some(direct) = direct {
                    compose([current, Value::Object(patch), direct])
                } else {
                    compose([default_style.clone(), Value::Object(patch), original_style])
                });
                let projected = super::cell_from_entry(&format!("{row}:{col}"), cell)
                    .ok_or_else(|| invalid("could not prepare last-row style"))?;
                let index = registry.register(projected.style.as_ref());
                table.theme_projection.as_mut().unwrap().cell_styles.push(
                    office_io_common::table_theme::CellStyleProof {
                        row,
                        column: col,
                        fingerprint: String::new(),
                        direct_style: source,
                        native_index: index,
                    },
                );
            }
        }
    }
    if workbook.tables.iter().any(|table| {
        table
            .theme_projection
            .as_ref()
            .is_some_and(|theme| !theme.cell_styles.is_empty())
    }) {
        let root = xml::parse(&super::style_xml(registry)).map_err(invalid)?;
        for table in &mut workbook.tables {
            if let Some(theme) = &mut table.theme_projection {
                for proof in &mut theme.cell_styles {
                    proof.fingerprint = office_io_common::table_theme::cell_style_fingerprint(
                        &root,
                        proof.native_index,
                    )
                    .map_err(invalid)?;
                }
            }
        }
    }
    Ok(())
}

fn native_builtin(name: &str) -> bool {
    let name = name.to_ascii_lowercase();
    [
        ("tablestylelight", 21),
        ("tablestylemedium", 28),
        ("tablestyledark", 11),
    ]
    .iter()
    .any(|(prefix, max)| {
        name.strip_prefix(*prefix)
            .and_then(|value| value.parse::<u32>().ok())
            .is_some_and(|index| index >= 1 && index <= *max)
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn differential_clears_fill_and_font_color_and_honors_wrap_strategy() {
        let mut registry = StyleRegistry::new();
        let dxf = differential(
            &json!({"fill":null,"font":{"color":null},"border":null,"wrapStrategy":"wrap"}),
            &mut registry,
        )
        .unwrap();
        assert_eq!(
            dxf.child("fill")
                .unwrap()
                .child("patternFill")
                .unwrap()
                .attrs["patternType"],
            "none"
        );
        assert_eq!(
            dxf.child("font").unwrap().child("color").unwrap().attrs["auto"],
            "1"
        );
        assert_eq!(dxf.child("alignment").unwrap().attrs["wrapText"], "1");
        assert_eq!(dxf.child("border").unwrap().children.len(), 5);
        let composed = compose([json!({"wrapStrategy":"wrap"}), json!({"wrap":false})]);
        assert_eq!(composed["wrapStrategy"], "overflow");
        assert_eq!(
            differential(&Value::Object(composed), &mut registry)
                .unwrap()
                .child("alignment")
                .unwrap()
                .attrs["wrapText"],
            "0"
        );
    }
    #[test]
    fn diagonal_directions_share_one_native_pen_and_different_pens_are_not_silently_merged() {
        let mut registry = StyleRegistry::new();
        let pen = json!({"style":"thin","color":"rgb(95,101,116)"});
        let dxf = differential(
            &json!({"border":{"diagonalUp":pen,"diagonalDown":pen}}),
            &mut registry,
        )
        .unwrap();
        let border = dxf.child("border").unwrap();
        assert_eq!(
            border
                .children
                .iter()
                .filter(|child| child.name == "diagonal")
                .count(),
            1
        );
        assert_eq!(border.attrs["diagonalUp"], "1");
        assert_eq!(border.attrs["diagonalDown"], "1");
        assert!(
            differential(
                &json!({"border":{"diagonalUp":pen,"diagonalDown":{"style":"thick"}}}),
                &mut registry
            )
            .is_err()
        );
    }
    #[test]
    fn table_emphasis_preserves_outer_borders_author_definitions_and_explicit_nonbold_fonts() {
        let definition = json!({"name":"Shared","headerColumnStyle":{"fill":"#123456","font":{"bold":false},"border":{"left":{"style":"thin"}}}}).as_object().unwrap().clone();
        let enabled = table_option_definition(&definition, Some(true), Some(true));
        assert_eq!(enabled["headerColumnStyle"]["font"]["bold"], false);
        assert_eq!(enabled["lastColumnStyle"]["font"]["bold"], true);
        let disabled = table_option_definition(&definition, Some(false), Some(false));
        assert!(disabled["headerColumnStyle"].get("fill").is_none());
        assert!(disabled["headerColumnStyle"].get("font").is_none());
        assert!(disabled["headerColumnStyle"]["border"].is_object());
        assert!(disabled.get("lastColumnStyle").is_none());
        assert_eq!(definition["headerColumnStyle"]["fill"], "#123456");
        assert!(definition.get("lastColumnStyle").is_none());
    }
    #[test]
    fn native_column_bands_fall_back_only_for_missing_sections_and_preserve_explicit_null() {
        for (column, count) in [(None, 2usize), (Some(Value::Null), 1usize)] {
            let mut definition = json!({"name":"Stripes","firstRowStyle":{"fill":"#123456"},"secondRowStyle":{"fill":"#654321"}}).as_object().unwrap().clone();
            if let Some(column) = column {
                definition.insert("firstColumnStyle".into(), column);
            }
            let mut registry = StyleRegistry::new();
            register_definition(&definition, "NativeStripes", &mut registry).unwrap();
            let style = xml::parse(&registry.table_styles["NativeStripes"]).unwrap();
            assert_eq!(
                style
                    .children
                    .iter()
                    .filter(|node| node.attrs["type"].ends_with("ColumnStripe"))
                    .count(),
                count
            );
        }
    }
}
