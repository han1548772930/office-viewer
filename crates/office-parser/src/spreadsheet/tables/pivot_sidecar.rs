use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::io::Read;

use crate::model::{AnchorCellPayload, ChartDrawingPayload, ChartPayload};
use office_io_common::pivot_report_author;
use quick_xml::events::Event;
use quick_xml::{Reader, XmlVersion};
use serde_json::{Value, json};
use zip::ZipArchive;

const BLANK_PIVOT_ITEM: &str = "-$-blk-$-";
const PREVIOUS_PIVOT_ITEM: usize = 1_048_828;
const NEXT_PIVOT_ITEM: usize = 1_048_829;
const DATA_FIELD_EXTENSION: &str = "{E15A36E0-9728-4E99-A89B-3F7291B0FE68}";
const RETAINED_DATA_FIELD_EXTENSION: &str = "urn:office-viewer:pivot-value-display:1";
const HIDDEN_FIELDS_EXTENSION: &str = "urn:office-viewer:pivot-hidden-fields:1";

#[derive(Debug, Default)]
pub(crate) struct PivotSidecar {
    pub(crate) pivot_tables: Vec<Value>,
    pub(crate) chart_pivot_ids: HashMap<(String, usize), String>,
    pub(crate) native_charts: HashMap<String, Vec<ChartPayload>>,
    pub(crate) warnings: Vec<String>,
}

#[derive(Debug, Default)]
struct Node {
    name: String,
    attrs: HashMap<String, String>,
    text: String,
    children: Vec<Node>,
}

impl PivotSidecar {
    pub(crate) fn read(bytes: &[u8]) -> Self {
        match read_sidecar(bytes) {
            Ok(value) => value,
            Err(error) => Self {
                warnings: vec![error],
                ..Self::default()
            },
        }
    }
}

fn read_sidecar(bytes: &[u8]) -> Result<PivotSidecar, String> {
    let mut archive = ZipArchive::new(std::io::Cursor::new(bytes))
        .map_err(|_| "Invalid XLSX ZIP while reading pivot parts".to_owned())?;
    let parts = crate::xlsx_parts::workbook_parts(&mut archive)?;
    let workbook = office_io_common::conditional_format_xml::parse(
        &crate::xlsx_parts::required_xml_part(&mut archive, &parts.workbook_path)?,
    )?;
    let date1904 = workbook
        .children
        .iter()
        .find(|node| {
            node.name == "workbookPr"
                && matches!(
                    node.namespace.as_str(),
                    office_io_common::conditional_format_xml::MAIN_NAMESPACE
                        | office_io_common::conditional_format_xml::STRICT_MAIN_NAMESPACE
                )
        })
        .and_then(|properties| properties.attribute_ns("", "date1904"))
        .is_some_and(|value| value == "1" || value == "true");
    let theme_xml = crate::xlsx_color_resources::read_color_resources(&mut archive)?.theme_xml;
    let types = crate::sheet_shapes::content_types(&mut archive)?;
    let mut sidecar = PivotSidecar::default();
    let mut table_names = HashMap::<String, String>::new();
    let mut pending_chart_links = Vec::<(String, usize, String)>::new();
    for sheet in parts.sheets.into_iter().chain(parts.chart_sheets) {
        let sheet_name = sheet.name;
        let sheet_path = sheet.path.as_str();
        let Some(sheet_xml) = parse_part(&mut archive, sheet_path)? else {
            continue;
        };
        let sheet_rel_map = crate::sheet_shapes::relations(&mut archive, sheet_path)?
            .into_iter()
            .filter(|rel| !rel.external)
            .filter_map(|rel| {
                crate::xlsx_parts::resolve_target(sheet_path, &rel.target)
                    .map(|path| (rel.id, (rel.kind, path)))
            })
            .collect::<BTreeMap<_, _>>();
        if let Some(drawing_path) =
            crate::sheet_chart_source::drawing_path(&mut archive, sheet_path)?
        {
            let drawing_xml = office_io_common::conditional_format_xml::parse(
                &crate::xlsx_parts::required_xml_part(&mut archive, &drawing_path)?,
            )?;
            let drawing_relations = crate::sheet_shapes::relations(&mut archive, &drawing_path)?;
            for (index, reference) in crate::sheet_chart_source::chart_references(&drawing_xml)?
                .into_iter()
                .enumerate()
            {
                let chart_path = crate::sheet_chart_source::chart_part_path(
                    &drawing_path,
                    &drawing_relations,
                    reference.relationship_id,
                    &types,
                )?;
                let Some(chart_source) = read_chart_part(&mut archive, &chart_path)? else {
                    return Err(format!(
                        "CHART_NATIVE_SOURCE_INVALID: actual chart part {chart_path} is missing"
                    ));
                };
                let native = crate::sheet_chart_source::theme_override_xml(
                    &mut archive,
                    &chart_path,
                    &types,
                )
                .and_then(|override_xml| {
                    crate::native_chart::read_with_theme_xml(
                        index,
                        &chart_source,
                        theme_xml.as_deref(),
                        override_xml.as_deref(),
                    )
                });
                let (mut payload, pivot_name) = match native {
                    Ok(native) => (native.payload, native.pivot_source_name),
                    Err(reason) => {
                        sidecar
                            .warnings
                            .push(format!("Chart {chart_path}: {reason}"));
                        (unsupported_chart(index, chart_source, reason), None)
                    }
                };
                let drawing = chart_anchor_payload(index, reference.anchor, reference.frame);
                payload.from = drawing.from_cell.clone().unwrap_or_default();
                payload.to = drawing.to_cell.clone().unwrap_or_default();
                payload.drawing = Some(drawing);
                for reason in &payload.unsupported_reasons {
                    sidecar
                        .warnings
                        .push(format!("Chart {chart_path}: {reason}"));
                }
                sidecar
                    .native_charts
                    .entry(sheet_name.clone())
                    .or_default()
                    .push(payload);
                if let Some(source_name) = pivot_name {
                    let table_name = source_name
                        .rsplit('!')
                        .next()
                        .unwrap_or_default()
                        .trim_start_matches('\'')
                        .trim_end_matches('\'')
                        .to_owned();
                    pending_chart_links.push((sheet_name.clone(), index, table_name));
                }
            }
        }
        let explicit = sheet_xml
            .descendants("pivotTablePart")
            .into_iter()
            .filter_map(|part| part.attrs.get("id"))
            .filter_map(|id| sheet_rel_map.get(id));
        // Excel also writes pivot tables solely as worksheet-owned relationships.
        let implicit = sheet_rel_map.values();
        let mut visited_pivots = BTreeSet::new();
        let attached_pivots = explicit
            .chain(implicit)
            .filter(|(kind, path)| kind == "pivotTable" && visited_pivots.insert(path));
        for (_, table_path) in attached_pivots {
            let Some(table_source) = read_part_source(&mut archive, table_path)? else {
                continue;
            };
            let table_xml = parse_xml(&table_source)?;
            let cache_rel = crate::sheet_shapes::relations(&mut archive, table_path)?
                .into_iter()
                .find(|rel| rel.kind == "pivotCacheDefinition" && !rel.external)
                .and_then(|rel| crate::xlsx_parts::resolve_target(table_path, &rel.target));
            let Some(cache_path) = cache_rel else {
                sidecar.warnings.push(format!(
                    "Pivot table part {table_path} has no pivot cache definition relation"
                ));
                continue;
            };
            let Some(cache_xml) = parse_part(&mut archive, &cache_path)? else {
                continue;
            };
            let source = cache_xml.descendants("worksheetSource").into_iter().next();
            let source_range = source
                .and_then(|node| node.attrs.get("ref"))
                .and_then(|value| parse_range(value));
            let source_sheet = source.and_then(|node| node.attrs.get("sheet")).cloned();
            let Some(source_range) = source_range else {
                sidecar.warnings.push(format!(
                    "Pivot cache {cache_path} has no valid worksheet source range"
                ));
                continue;
            };
            let location = table_xml.descendants("location").into_iter().next();
            let Some(native_target_range) = location
                .and_then(|node| node.attrs.get("ref"))
                .and_then(|value| parse_range(value))
            else {
                sidecar.warnings.push(format!(
                    "Pivot table {table_path} has no valid output range"
                ));
                continue;
            };
            let fields = canonical_fields(
                &table_xml,
                &cache_xml,
                source_range[1],
                date1904,
                table_path,
                &mut sidecar.warnings,
            );
            let id = format!("pivot-{}", sidecar.pivot_tables.len() + 1);
            let name = table_xml
                .attrs
                .get("name")
                .cloned()
                .unwrap_or_else(|| id.clone());
            table_names.insert(name.clone(), id.clone());
            let (value_position, value_index) = read_values_position(&table_xml);
            let explicit_layout = table_xml.attrs.contains_key("outline")
                || table_xml.attrs.contains_key("compactData");
            let repeat_labels = repeated_axis_labels(&table_xml, "axisRow")
                || (!explicit_layout
                    && table_xml
                        .attrs
                        .get("compact")
                        .is_some_and(|value| value == "0"));
            let layout = if bool_attr(&table_xml, "compact", true) {
                "compact"
            } else if bool_attr(&table_xml, "outline", false) {
                "outline"
            } else {
                "tabular"
            };
            let (page_wrap, page_rows, page_columns) = pivot_page_layout(&table_xml, location);
            let target_range = pivot_output_range(native_target_range, page_rows, page_columns)
                .unwrap_or_else(|| {
                    sidecar.warnings.push(format!(
                        "Pivot table {table_path}: page fields exceed the retained worksheet bounds"
                    ));
                    native_target_range
                });
            let mut options = json!({
                "layout": layout,
                "repeatRowLabels": repeat_labels,
                "repeatColLabels": repeated_axis_labels(&table_xml, "axisCol"),
                "pageOverThenDown": bool_attr(&table_xml, "pageOverThenDown", false),
                "allowMultipleFilters": bool_attr(&table_xml, "multipleFieldFilters", false),
                "showRowGrandTotal": bool_attr(&table_xml, "rowGrandTotals", true),
                "showColGrandTotal": bool_attr(&table_xml, "colGrandTotals", true),
                "showRowSubtotals": subtotals_enabled(&table_xml, "axisRow"),
                "showColSubtotals": subtotals_enabled(&table_xml, "axisCol"),
                "valuePosition": value_position,
            });
            if let Some(wrap) = page_wrap {
                options["pageWrap"] = json!(wrap);
            }
            let row_positions: BTreeSet<bool> = table_xml
                .descendants("pivotField")
                .into_iter()
                .filter(|field| {
                    field
                        .attrs
                        .get("axis")
                        .is_some_and(|value| value == "axisRow")
                })
                .map(|field| bool_attr(field, "subtotalTop", true))
                .collect();
            if row_positions.len() > 1 {
                sidecar.warnings.push(format!("Pivot table {table_path}: mixed per-field subtotal positions are retained in native source and need layout review"));
            } else if let Some(top) = row_positions.first() {
                options["rowSubtotalPosition"] = json!(if *top { "top" } else { "bottom" });
            }
            if let Some(index) = value_index {
                options["valueIndex"] = json!(index);
            }
            let mut report = json!({
                "id": id,
                "name": name,
                "pivotCacheId": format!("office-pivot-cache:{cache_path}"),
                "source": {"unitId":"", "subUnitId": source_sheet.as_deref().unwrap_or(""), "sheetName": source_sheet, "range": {"startRow":source_range[0],"startCol":source_range[1],"endRow":source_range[2],"endCol":source_range[3]}},
                "anchor": {"unitId":"", "subUnitId":sheet_name, "row":target_range[0], "col":target_range[1]},
                "outputRange":{"startRow":target_range[0],"startCol":target_range[1],"endRow":target_range[2],"endCol":target_range[3]},
                "fields": fields,
                "options": options,
                "revision": 0
            });
            // Native location identifies the body independently of the filter region.
            let page_offset = if page_rows > 0 { page_rows + 1 } else { 0 };
            if table_xml.descendants("pageField").is_empty()
                || page_rows > 0 && target_range != native_target_range
            {
                let header_rows = location
                    .and_then(|node| node.attrs.get("firstDataRow"))
                    .and_then(|value| value.parse::<u32>().ok())
                    .and_then(|rows| rows.checked_add(page_offset))
                    .filter(|rows| {
                        *rows > page_offset && *rows <= target_range[2] - target_range[0] + 1
                    });
                if let Some(rows) = header_rows {
                    report["axisOutput"] =
                        json!({"rowAxis":[], "columnAxis":[], "headerRows":rows});
                }
            }
            if data_field_extension(&table_xml, pivot_report_author::EXTENSION, "pivotReport")
                .is_some()
            {
                match pivot_report_author::read(
                    &table_source,
                    source_sheet.as_deref().unwrap_or(""),
                    source_range,
                ) {
                    Ok(Some(author)) => report["author"] = author,
                    Ok(None) => {}
                    Err(error) => sidecar
                        .warnings
                        .push(format!("Pivot table {table_path}: {error}")),
                }
            }
            sidecar.pivot_tables.push(report);
        }
    }
    for (sheet_name, index, table_name) in pending_chart_links {
        if let Some(id) = table_names.get(&table_name) {
            sidecar
                .chart_pivot_ids
                .insert((sheet_name, index), id.clone());
        }
    }
    Ok(sidecar)
}

fn read_chart_part(
    archive: &mut ZipArchive<std::io::Cursor<&[u8]>>,
    path: &str,
) -> Result<Option<String>, String> {
    let file = match archive.by_name(path) {
        Ok(file) => file,
        Err(zip::result::ZipError::FileNotFound) => return Ok(None),
        Err(error) => return Err(error.to_string()),
    };
    let limit = office_io_common::chart_xml::MAX_XML_BYTES;
    if file.size() > limit as u64 {
        return Err(format!(
            "CHART_XML_RESOURCE_LIMIT: {path} exceeds its native chart part budget"
        ));
    }
    let mut bytes = Vec::new();
    file.take(limit as u64 + 1)
        .read_to_end(&mut bytes)
        .map_err(|error| error.to_string())?;
    Ok(Some(
        office_io_common::document_custom_xml::decode_xml_text(&bytes, limit)?.0,
    ))
}

fn unsupported_chart(index: usize, source: String, reason: String) -> ChartPayload {
    ChartPayload {
        office_chart_source: None,
        drawing_geometry: None,
        index,
        kind: "office".into(),
        title: None,
        subtitle: None,
        series: Vec::new(),
        legend: false,
        legend_position: None,
        legend_font: None,
        options: None,
        authored: None,
        unsupported_reasons: vec![reason],
        office_source: Some(source),
        data_labels: false,
        x_axis_title: None,
        y_axis_title: None,
        x_axis: None,
        y_axis: None,
        from: AnchorCellPayload::default(),
        to: AnchorCellPayload::default(),
        drawing: None,
        pivot_table_id: None,
    }
}

fn chart_anchor_payload(
    index: usize,
    anchor: &office_io_common::conditional_format_xml::Element,
    frame: &office_io_common::conditional_format_xml::Element,
) -> ChartDrawingPayload {
    use office_io_common::{conditional_format_xml::Element, sheet_shape::native};
    fn child<'a>(parent: &'a Element, name: &str) -> Option<&'a Element> {
        parent
            .children
            .iter()
            .find(|node| native::drawing(node, name) || native::main(node, name))
    }
    let integer = |parent: &Element, name: &str| {
        child(parent, name).and_then(|node| node.text.trim().parse::<i64>().ok())
    };
    let cell = |name: &str| {
        child(anchor, name).and_then(|node| {
            Some(AnchorCellPayload {
                row: u32::try_from(integer(node, "row")?)
                    .ok()
                    .filter(|row| *row < 1_048_576)?,
                col: u16::try_from(integer(node, "col")?)
                    .ok()
                    .filter(|col| *col < 16_384)?,
            })
        })
    };
    let offset = |name: &str| {
        child(anchor, name).map(|node| {
            [
                integer(node, "colOff").unwrap_or(0),
                integer(node, "rowOff").unwrap_or(0),
            ]
        })
    };
    let absolute = child(anchor, "pos");
    let size = child(anchor, "ext")
        .or_else(|| child(frame, "xfrm").and_then(|transform| child(transform, "ext")));
    let names = child(frame, "nvGraphicFramePr").and_then(|properties| child(properties, "cNvPr"));
    ChartDrawingPayload {
        object_index: index,
        from_cell: cell("from"),
        to_cell: cell("to"),
        from_offset_emu: absolute
            .map(|position| {
                [
                    position
                        .attribute_ns("", "x")
                        .and_then(|value| value.parse().ok())
                        .unwrap_or(0),
                    position
                        .attribute_ns("", "y")
                        .and_then(|value| value.parse().ok())
                        .unwrap_or(0),
                ]
            })
            .or_else(|| offset("from")),
        to_offset_emu: offset("to"),
        absolute_size_emu: size.and_then(|size| {
            Some([
                size.attribute_ns("", "cx")?.parse().ok()?,
                size.attribute_ns("", "cy")?.parse().ok()?,
            ])
        }),
        name: names
            .and_then(|node| node.attribute_ns("", "name"))
            .map(str::to_owned),
        alt_text: names
            .and_then(|node| node.attribute_ns("", "descr"))
            .map(str::to_owned),
        behavior: match anchor.name.as_str() {
            "absoluteAnchor" => "absolute",
            "oneCellAnchor" => "moveonly",
            "twoCellAnchor" => match anchor.attribute_ns("", "editAs") {
                Some("absolute") => "absolute",
                Some("oneCell") => "moveonly",
                _ => "moveandsize",
            },
            _ => "moveandsize",
        }
        .into(),
        ..Default::default()
    }
}

#[derive(Clone, Copy)]
struct PivotPlacement<'a> {
    area: &'static str,
    position: usize,
    item: &'a Node,
}

fn canonical_fields(
    table: &Node,
    cache: &Node,
    source_start_col: u32,
    date1904: bool,
    table_path: &str,
    warnings: &mut Vec<String>,
) -> Vec<Value> {
    let cache_fields = cache.descendants("cacheField");
    let areas = [
        ("rowFields", "row"),
        ("colFields", "column"),
        ("pageFields", "filter"),
        ("dataFields", "value"),
    ];
    let mut placements = vec![Vec::<PivotPlacement<'_>>::new(); cache_fields.len()];
    for (container_name, area) in areas {
        let Some(container) = table.descendants(container_name).into_iter().next() else {
            continue;
        };
        for (position, (field, item)) in container
            .children
            .iter()
            .filter(|node| {
                node.name == "field" || node.name == "pageField" || node.name == "dataField"
            })
            .filter_map(|item| {
                let field = item
                    .attrs
                    .get("x")
                    .or_else(|| item.attrs.get("fld"))?
                    .parse::<usize>()
                    .ok()?;
                (field < cache_fields.len()).then_some((field, item))
            })
            .enumerate()
        {
            placements[field].push(PivotPlacement {
                area,
                position,
                item,
            });
        }
    }
    let mut retained_groups = HashMap::new();
    let mut fields = Vec::new();
    for (index, (cache_field, placements_at_index)) in
        cache_fields.iter().zip(&placements).enumerate()
    {
        let name = cache_field
            .attrs
            .get("name")
            .cloned()
            .unwrap_or_else(|| format!("Column {}", index + 1));
        let field_positions = placements_at_index
            .iter()
            .map(Some)
            .chain(placements_at_index.is_empty().then_some(None));
        for (occurrence, placement) in field_positions.enumerate() {
            let area = placement.map_or("unused", |value| value.area);
            let position = placement.map_or(0, |value| value.position);
            let id = if occurrence == 0 {
                index.to_string()
            } else {
                format!("{index}:{area}:{position}")
            };
            let mut result = json!({
                "id": id, "sourceFieldId": index.to_string(), "sourceColumn": source_start_col + index as u32,
                "name": name, "area": area, "position": position,
            });
            if let Some(placement) = placement.filter(|placement| placement.area == "value") {
                let attrs = &placement.item.attrs;
                if let Some(caption) = attrs.get("name") {
                    result["displayName"] = json!(caption);
                }
                result["aggregation"] = json!(normalize_aggregation(
                    attrs.get("subtotal").map(String::as_str)
                ));
                match read_show_data_as(placement.item, &cache_fields, &placements, date1904) {
                    Ok(Some(PivotDisplaySource { rule, grouping })) => {
                        result["showDataAs"] = rule;
                        if let Some((column, source)) = grouping {
                            retained_groups.insert(column, source);
                        }
                    }
                    Ok(None) => {}
                    Err(error) => warnings.push(format!(
                        "Pivot table {table_path} value field {index}: {error}"
                    )),
                }
            }
            fields.push(result);
        }
    }
    for field in &mut fields {
        if !matches!(field["area"].as_str(), Some("row" | "column")) {
            continue;
        }
        let column = field["id"].as_str().and_then(|id| id.parse::<usize>().ok());
        let Some(grouping) = column.and_then(|column| retained_groups.remove(&column)) else {
            continue;
        };
        for name in ["numberGroup", "dateGroupType", "manualGroups"] {
            if let Some(source) = grouping.get(name).filter(|source| !source.is_null()) {
                field[name] = source.clone();
            }
        }
    }
    if let Some(extension) = data_field_extension(table, HIDDEN_FIELDS_EXTENSION, "hiddenFields") {
        match serde_json::from_str::<Vec<Value>>(&extension.text) {
            Ok(hidden) => {
                for mut field in hidden {
                    let Some(column) = field["sourceColumn"]
                        .as_u64()
                        .and_then(|value| u32::try_from(value).ok())
                    else {
                        continue;
                    };
                    let Some(offset) = column
                        .checked_sub(source_start_col)
                        .map(|value| value as usize)
                    else {
                        continue;
                    };
                    let Some(source) = cache_fields.get(offset) else {
                        continue;
                    };
                    let position = field["position"].as_u64().unwrap_or(0);
                    let default_id = format!("hidden:{offset}:{position}");
                    let id = field["id"]
                        .as_str()
                        .filter(|id| !id.is_empty() && !fields.iter().any(|item| item["id"] == *id))
                        .unwrap_or(&default_id);
                    if fields.iter().any(|item| item["id"] == id) {
                        continue;
                    }
                    field["id"] = json!(id);
                    field["area"] = json!("hidden");
                    field["sourceFieldId"] = json!(offset.to_string());
                    if let Some(name) = source.attrs.get("name") {
                        field["name"] = json!(name);
                    }
                    fields.push(field);
                }
            }
            Err(error) => warnings.push(format!("Pivot table {table_path} hidden fields: {error}")),
        }
    }
    fields
}

fn data_field_extension<'a>(field: &'a Node, uri: &str, name: &str) -> Option<&'a Node> {
    field
        .children
        .iter()
        .find(|node| node.name == "extLst")?
        .children
        .iter()
        .find(|node| {
            node.name == "ext"
                && node
                    .attrs
                    .get("uri")
                    .is_some_and(|value| value.eq_ignore_ascii_case(uri))
        })?
        .children
        .iter()
        .find(|node| node.name == name)
}

fn pivot_axis_column(placements: &[Vec<PivotPlacement<'_>>], index: usize) -> bool {
    placements
        .get(index)
        .and_then(|fields| fields.first())
        .is_some_and(|field| matches!(field.area, "row" | "column"))
}

struct PivotDisplaySource {
    rule: Value,
    grouping: Option<(usize, Value)>,
}

fn read_show_data_as(
    field: &Node,
    cache_fields: &[&Node],
    placements: &[Vec<PivotPlacement<'_>>],
    date1904: bool,
) -> Result<Option<PivotDisplaySource>, String> {
    let extended = data_field_extension(field, DATA_FIELD_EXTENSION, "dataField")
        .and_then(|node| node.attrs.get("pivotShowAs"));
    let native = extended.or_else(|| field.attrs.get("showDataAs"));
    let Some(native) = native else {
        let Some(retained) =
            data_field_extension(field, RETAINED_DATA_FIELD_EXTENSION, "pivotValueDisplay")
        else {
            return Ok(None);
        };
        if retained.text.len() > 1_048_576 {
            return Err("Show Values As author source exceeds its size bound".into());
        }
        let source: Value = serde_json::from_str(&retained.text)
            .map_err(|error| format!("invalid Show Values As author source: {error}"))?;
        if source["valueColumn"].as_u64() != Some(pivot_index_attr(field, "fld")? as u64) {
            return Err(
                "Show Values As author value field no longer matches the native field".into(),
            );
        }
        let mut rule = source
            .get("rule")
            .filter(|value| value.is_object())
            .cloned()
            .ok_or_else(|| "Show Values As author rule is missing".to_owned())?;
        let column = source
            .get("baseColumn")
            .and_then(Value::as_u64)
            .and_then(|value| usize::try_from(value).ok());
        if let Some(column) = column {
            let current_name = cache_fields
                .get(column)
                .and_then(|field| field.attrs.get("name"))
                .map(String::as_str);
            if !pivot_axis_column(placements, column)
                || source["baseCacheName"].as_str() != current_name
            {
                return Err("Show Values As author base no longer addresses an axis field".into());
            }
            rule["baseFieldId"] = json!(column.to_string());
        }
        return Ok(Some(PivotDisplaySource {
            rule,
            grouping: column.map(|column| (column, source)),
        }));
    };

    let (mode, needs_base, needs_item) = match (extended.is_some(), native.as_str()) {
        (false, "normal") => return Ok(None),
        (false, "difference") => ("differenceFrom", true, true),
        (false, "percent") => ("percentOf", true, true),
        (false, "percentDiff") => ("percentDifferenceFrom", true, true),
        (false, "runTotal") => ("runningTotal", true, false),
        (false, "percentOfRow") => ("percentOfRowTotal", false, false),
        (false, "percentOfCol") => ("percentOfColumnTotal", false, false),
        (false, "percentOfTotal") => ("percentOfGrandTotal", false, false),
        (false, "index") => ("index", false, false),
        (true, "percentOfParentRow") => ("percentOfParentRowTotal", false, false),
        (true, "percentOfParentCol") => ("percentOfParentColumnTotal", false, false),
        (true, "percentOfParent") => ("percentOfParent", true, false),
        (true, "percentOfRunningTotal") => ("percentRunningTotal", true, false),
        (true, "rankAscending") => ("rankAscending", true, false),
        (true, "rankDescending") => ("rankDescending", true, false),
        _ => return Err(format!("unsupported Show Values As mode {native}")),
    };
    let mut rule = json!({"type": mode, "baseFieldId": "", "baseItem": ""});
    if needs_base {
        let column = pivot_index_attr(field, "baseField")?;
        if !pivot_axis_column(placements, column) {
            return Err("invalid Show Values As base field".into());
        }
        rule["baseFieldId"] = json!(column.to_string());
        if needs_item {
            let item = pivot_index_attr(field, "baseItem")?;
            match item {
                PREVIOUS_PIVOT_ITEM if mode != "percentOf" => {
                    rule["baseItemType"] = json!("previous")
                }
                NEXT_PIVOT_ITEM if mode != "percentOf" => rule["baseItemType"] = json!("next"),
                _ => {
                    let cache_field = cache_fields
                        .get(column)
                        .ok_or_else(|| "missing Show Values As cache field".to_owned())?;
                    let members = cache_field
                        .children
                        .iter()
                        .find(|node| node.name == "sharedItems")
                        .ok_or_else(|| "missing Show Values As cache members".to_owned())?;
                    let value = members
                        .children
                        .get(item)
                        .and_then(|item| cache_item_value(item, date1904))
                        .ok_or_else(|| "invalid Show Values As base item".to_owned())?;
                    let key = cache_item_key(&value);
                    if members.children.iter().any(|item| {
                        cache_item_value(item, date1904)
                            .is_some_and(|peer| peer != value && cache_item_key(&peer) == key)
                    }) {
                        rule["baseItemValue"] = value;
                    }
                    rule["baseItem"] = json!(key);
                }
            }
        }
    }
    Ok(Some(PivotDisplaySource {
        rule,
        grouping: None,
    }))
}

fn pivot_index_attr(field: &Node, name: &str) -> Result<usize, String> {
    field.attrs.get(name).map_or(Ok(0), |value| {
        value
            .parse()
            .map_err(|_| format!("invalid Show Values As {name}"))
    })
}

fn cache_item_value(item: &Node, date1904: bool) -> Option<Value> {
    if item.name == "m" {
        return Some(Value::Null);
    }
    let value = item.attrs.get("v")?;
    match item.name.as_str() {
        "s" | "e" => Some(Value::String(value.clone())),
        "b" if value == "1" || value.eq_ignore_ascii_case("true") => Some(Value::Bool(true)),
        "b" if value == "0" || value.eq_ignore_ascii_case("false") => Some(Value::Bool(false)),
        "n" => serde_json::Number::from_f64(value.parse().ok()?).map(Value::Number),
        "d" => serde_json::Number::from_f64(
            office_io_common::excel_date::chart_date(&Value::String(value.clone()), date1904)?
                .serial,
        )
        .map(Value::Number),
        _ => None,
    }
}

fn cache_item_key(value: &Value) -> String {
    match value {
        Value::Null => BLANK_PIVOT_ITEM.to_owned(),
        Value::String(value) if value.is_empty() => BLANK_PIVOT_ITEM.to_owned(),
        Value::String(value) => value.clone(),
        Value::Number(value) => match value.as_f64() {
            Some(0.0) => "0".to_owned(),
            Some(number) if number.abs() >= 1e21 => format!("{number:e}").replace('e', "e+"),
            Some(number) if number.abs() < 1e-6 => format!("{number:e}"),
            Some(number) => number.to_string(),
            None => value.to_string(),
        },
        value => value.to_string(),
    }
}

fn read_values_position(table: &Node) -> (&'static str, Option<usize>) {
    for (name, area) in [("rowFields", "row"), ("colFields", "column")] {
        if let Some(index) = table
            .children
            .iter()
            .find(|node| node.name == name)
            .and_then(|fields| {
                fields
                    .children
                    .iter()
                    .filter(|node| node.name == "field")
                    .position(|field| field.attrs.get("x").is_some_and(|value| value == "-2"))
            })
        {
            return (area, Some(index));
        }
    }
    let area = if bool_attr(table, "dataOnRows", false) {
        "row"
    } else {
        "column"
    };
    (
        area,
        table
            .attrs
            .get("dataPosition")
            .and_then(|value| value.parse().ok()),
    )
}

fn normalize_aggregation(value: Option<&str>) -> &'static str {
    match value {
        Some("count") => "count",
        Some("countNums") => "countNums",
        Some("average") => "average",
        Some("min") => "min",
        Some("max") => "max",
        Some("product") => "product",
        Some("stdDev") => "stdDev",
        Some("stdDevp") => "stdDevp",
        Some("var") => "var",
        Some("varp") => "varp",
        _ => "sum",
    }
}
fn subtotals_enabled(table: &Node, axis: &str) -> bool {
    table
        .descendants("pivotField")
        .into_iter()
        .filter(|field| field.attrs.get("axis").is_some_and(|value| value == axis))
        .all(|field| {
            !field
                .attrs
                .get("defaultSubtotal")
                .is_some_and(|value| value == "0")
        })
}

fn repeated_axis_labels(table: &Node, axis: &str) -> bool {
    table
        .descendants("pivotField")
        .into_iter()
        .filter(|field| field.attrs.get("axis").is_some_and(|value| value == axis))
        .any(|field| {
            bool_attr(field, "fillDownLabels", false)
                || field
                    .descendants("pivotField")
                    .into_iter()
                    .any(|extension| bool_attr(extension, "fillDownLabels", false))
        })
}

/// The native table location excludes the page-filter region.
fn pivot_page_layout(table: &Node, location: Option<&Node>) -> (Option<u32>, u32, u32) {
    let count = u32::try_from(table.descendants("pageField").len()).unwrap_or(u32::MAX);
    let over = bool_attr(table, "pageOverThenDown", false);
    let native_count = |key: &str| {
        location
            .and_then(|node| node.attrs.get(key))
            .and_then(|value| value.parse::<u32>().ok())
            .filter(|value| *value > 0 && *value <= count)
    };
    let wrap = table
        .attrs
        .get("pageWrap")
        .and_then(|value| value.parse::<u32>().ok())
        .filter(|value| *value > 0 && *value <= 1_048_576)
        .or_else(|| native_count(if over { "colPageCount" } else { "rowPageCount" }))
        .or_else(|| (count > 0).then_some(count));
    if count == 0 {
        return (wrap, 0, 0);
    }
    // Explicit zero counts describe an unmaterialized filter region, including
    // legacy office-viewer snapshots. Missing counts use native single-column defaults.
    if location.is_some_and(|node| {
        ["rowPageCount", "colPageCount"]
            .iter()
            .all(|key| node.attrs.get(*key).is_some_and(|value| value == "0"))
    }) {
        return (wrap, 0, 0);
    }
    let effective_wrap = wrap.unwrap_or(count);
    let rows = native_count("rowPageCount").unwrap_or_else(|| {
        if over {
            count.div_ceil(effective_wrap)
        } else {
            count.min(effective_wrap)
        }
    });
    let columns = native_count("colPageCount").unwrap_or_else(|| {
        if over {
            count.min(effective_wrap)
        } else {
            count.div_ceil(effective_wrap)
        }
    });
    (wrap, rows, columns)
}

fn pivot_output_range(native: [u32; 4], page_rows: u32, page_columns: u32) -> Option<[u32; 4]> {
    if native[2] < native[0]
        || native[3] < native[1]
        || native[2] >= 1_048_576
        || native[3] >= 16_384
    {
        return None;
    }
    if page_rows == 0 {
        return Some(native);
    }
    let start_row = native[0].checked_sub(page_rows.checked_add(1)?)?;
    let page_end_col = native[1].checked_add(page_columns.checked_mul(3)?.checked_sub(2)?)?;
    if page_end_col >= 16_384 || native[2] >= 1_048_576 {
        return None;
    }
    Some([start_row, native[1], native[2], native[3].max(page_end_col)])
}
fn bool_attr(node: &Node, key: &str, default: bool) -> bool {
    node.attrs.get(key).map_or(default, |value| {
        value == "1" || value.eq_ignore_ascii_case("true")
    })
}

fn parse_range(value: &str) -> Option<[u32; 4]> {
    let (start, end) = value.split_once(':').unwrap_or((value, value));
    let (start_row, start_col) = parse_cell(start)?;
    let (end_row, end_col) = parse_cell(end)?;
    if end_row < start_row || end_col < start_col {
        return None;
    }
    Some([start_row, start_col, end_row, end_col])
}

fn parse_cell(value: &str) -> Option<(u32, u32)> {
    let value = value.trim_matches('\'');
    let value = value.strip_prefix('$').unwrap_or(value);
    let split = value.find(|character: char| character.is_ascii_digit())?;
    let (letters, digits) = value.split_at(split);
    let letters = letters.strip_suffix('$').unwrap_or(letters);
    let col = letters
        .bytes()
        .try_fold(0u32, |acc, byte| {
            let letter = byte
                .to_ascii_uppercase()
                .checked_sub(b'A')
                .filter(|letter| *letter < 26)?;
            acc.checked_mul(26)?.checked_add(u32::from(letter) + 1)
        })?
        .checked_sub(1)?;
    let row = digits.parse::<u32>().ok()?.checked_sub(1)?;
    (row < 1_048_576 && col < 16_384).then_some((row, col))
}

fn parse_part(
    archive: &mut ZipArchive<std::io::Cursor<&[u8]>>,
    path: &str,
) -> Result<Option<Node>, String> {
    read_part_source(archive, path)?
        .as_deref()
        .map(parse_xml)
        .transpose()
}

fn read_part_source(
    archive: &mut ZipArchive<std::io::Cursor<&[u8]>>,
    path: &str,
) -> Result<Option<String>, String> {
    let Ok(mut file) = archive.by_name(path) else {
        return Ok(None);
    };
    let mut source = String::new();
    file.read_to_string(&mut source)
        .map_err(|error| error.to_string())?;
    Ok(Some(source))
}

fn parse_xml(source: &str) -> Result<Node, String> {
    let mut reader = Reader::from_str(source);
    reader.config_mut().trim_text(false);
    let mut stack = vec![Node::default()];
    loop {
        match reader.read_event() {
            Ok(Event::Start(element)) => {
                let node = node_from(&element)?;
                stack.push(node);
            }
            Ok(Event::Empty(element)) => {
                let node = node_from(&element)?;
                stack.last_mut().unwrap().children.push(node);
            }
            Ok(Event::Text(text)) => {
                let decoded = text.as_ref();
                if let Some(node) = stack.last_mut() {
                    node.text.push_str(&decoded);
                }
            }
            Ok(Event::CData(text)) => {
                let decoded = text.as_ref();
                if let Some(node) = stack.last_mut() {
                    node.text.push_str(&decoded);
                }
            }
            Ok(Event::GeneralRef(reference)) => {
                let decoded = reference.as_ref();
                let resolved = reference
                    .resolve_char_ref()
                    .map_err(|error| error.to_string())?
                    .map(|value| value.to_string())
                    .or_else(|| quick_xml::escape::resolve_xml_entity(&decoded).map(str::to_owned))
                    .ok_or_else(|| format!("unknown Office XML entity &{decoded};"))?;
                if let Some(node) = stack.last_mut() {
                    node.text.push_str(&resolved);
                }
            }
            Ok(Event::End(_)) => {
                if stack.len() > 1 {
                    let node = stack.pop().unwrap();
                    stack.last_mut().unwrap().children.push(node);
                }
            }
            Ok(Event::Eof) => break,
            Err(error) => return Err(error.to_string()),
            _ => {}
        }
    }
    Ok(stack
        .pop()
        .and_then(|node| node.children.into_iter().next())
        .unwrap_or_default())
}

fn node_from(element: &quick_xml::events::BytesStart<'_>) -> Result<Node, String> {
    let name = local_name(element.name().as_ref().as_bytes());
    let attrs = element
        .attributes()
        .with_checks(false)
        .filter_map(Result::ok)
        .map(|attribute| {
            let key = local_name(attribute.key.as_ref().as_bytes());
            let value = attribute
                .normalized_value_with(
                    XmlVersion::Implicit1_0,
                    1,
                    quick_xml::escape::resolve_xml_entity,
                )
                .ok()?
                .into_owned();
            Some((key, value))
        })
        .flatten()
        .collect();
    Ok(Node {
        name,
        attrs,
        ..Node::default()
    })
}

fn local_name(value: &[u8]) -> String {
    String::from_utf8_lossy(value.rsplit(|byte| *byte == b':').next().unwrap_or(value)).into_owned()
}
impl Node {
    fn descendants(&self, name: &str) -> Vec<&Node> {
        let mut result = Vec::new();
        if self.name == name {
            result.push(self);
        }
        for child in &self.children {
            result.extend(child.descendants(name));
        }
        result
    }
}

#[cfg(test)]
mod tests {
    use serde_json::{Value, json};

    use super::{
        PivotSidecar, canonical_fields, parse_cell, parse_part, parse_range, parse_xml,
        pivot_output_range, pivot_page_layout, repeated_axis_labels,
    };

    #[test]
    fn native_references_accept_absolute_cells_and_refuse_malformed_or_reversed_bounds() {
        for reference in ["B9", "$B$9", "$B9", "B$9", "b9"] {
            assert_eq!(
                parse_cell(reference),
                Some((8, 1)),
                "absolute and relative native cells have the same coordinates"
            );
        }
        assert_eq!(
            parse_cell("$XFD$1048576"),
            Some((1_048_575, 16_383)),
            "the final worksheet cell remains valid"
        );
        assert_eq!(
            parse_range("$B$9:$C$16"),
            Some([8, 1, 15, 2]),
            "absolute native ranges retain their extent"
        );
        assert_eq!(
            parse_range("B9"),
            Some([8, 1, 8, 1]),
            "a single cell is a bounded range"
        );
        for reference in [
            "",
            "A",
            "1",
            "A0",
            "XFE1",
            "A1048577",
            "A4294967296",
            "ZZZZZZZZZZZZ1",
            "B$$9",
            "$$B9",
            "B9$",
            "B9:C16",
            "B-9",
            "B 9",
            " B9",
            "B9 ",
            "B9extra",
            "B9:AA1:BB2",
        ] {
            assert!(
                parse_cell(reference).is_none(),
                "malformed cell reference must be refused: {reference}"
            );
        }
        for reference in [
            "C16:B9",
            "B16:C9",
            "C9:B16",
            "A0:B2",
            "A1:XFE2",
            "A1:B1048577",
            "A1:B2:C3",
        ] {
            assert!(
                parse_range(reference).is_none(),
                "invalid or reversed native ranges cannot be reordered silently: {reference}"
            );
        }
    }

    #[test]
    fn native_page_defaults_are_one_column_of_fields_and_explicit_wraps_are_preserved() {
        let pages =
            "<pageFields><pageField/><pageField/><pageField/><pageField/><pageField/></pageFields>";
        for (attributes, expected) in [
            ("", (Some(5), 5, 1)),
            ("pageWrap=\"0\"", (Some(5), 5, 1)),
            ("pageWrap=\"2\"", (Some(2), 2, 3)),
            ("pageWrap=\"2\" pageOverThenDown=\"1\"", (Some(2), 3, 2)),
        ] {
            let table = parse_xml(&format!("<pivotTableDefinition {attributes}><location ref=\"B9:C16\"/>{pages}</pivotTableDefinition>"))
                .expect("native page fixture XML parses");
            assert_eq!(
                pivot_page_layout(&table, table.descendants("location").into_iter().next()),
                expected,
                "native missing/zero wrap must use the native default rather than the workbench default"
            );
        }
        let table = parse_xml(&format!("<pivotTableDefinition pageWrap=\"2\"><location rowPageCount=\"0\" colPageCount=\"0\"/>{pages}</pivotTableDefinition>"))
            .expect("legacy zero-count location parses");
        assert_eq!(
            pivot_page_layout(&table, table.descendants("location").into_iter().next()),
            (Some(2), 0, 0),
            "explicit legacy zero counts cannot fabricate a filter region"
        );
    }

    #[test]
    fn native_page_regions_restore_the_full_output_and_refuse_bounds_overflow() {
        assert_eq!(
            pivot_output_range([11, 1, 15, 2], 2, 3),
            Some([8, 1, 15, 8]),
            "filter rows and columns extend the native table location"
        );
        assert_eq!(
            pivot_output_range([12, 1, 15, 2], 3, 2),
            Some([8, 1, 15, 5]),
            "over-then-down placement restores the same anchor"
        );
        assert_eq!(
            pivot_output_range([8, 1, 11, 2], 0, 0),
            Some([8, 1, 11, 2]),
            "an unmaterialized legacy filter region leaves its native body unchanged"
        );
        assert!(
            pivot_output_range([2, 1, 5, 2], 3, 2).is_none(),
            "page rows cannot underflow the worksheet"
        );
        assert!(
            pivot_output_range([5, 16_383, 8, 16_383], 1, 2).is_none(),
            "page columns cannot overflow the worksheet"
        );
    }

    #[test]
    fn native_repeat_labels_use_only_the_requested_axis_and_read_nested_x14() {
        let table = parse_xml(r#"<pivotTableDefinition><pivotFields>
            <pivotField axis="axisRow"><extLst><ext><x14:pivotField xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" fillDownLabels="1"/></ext></extLst></pivotField>
            <pivotField axis="axisCol" fillDownLabels="0"/>
        </pivotFields></pivotTableDefinition>"#).expect("native x14 label extension parses");
        assert!(
            repeated_axis_labels(&table, "axisRow"),
            "row repeat labels are read from their x14 extension"
        );
        assert!(
            !repeated_axis_labels(&table, "axisCol"),
            "row repeat labels cannot enable the column axis"
        );
    }

    #[test]
    fn native_page_filter_layout_round_trips_through_the_real_xlsx_writer() {
        for over in [false, true] {
            let page_rows = if over { 3 } else { 2 };
            let header_rows = page_rows + 2;
            let body_start = 8 + page_rows + 1;
            let end_row = body_start + 3;
            let end_column = if over { 5 } else { 8 };
            let mut fields = vec![
                json!({"id":"region","sourceColumn":0,"name":"Region","area":"row","position":0}),
                json!({"id":"amount","sourceColumn":6,"name":"Amount","area":"value","position":0}),
            ];
            let mut source_cells = serde_json::Map::new();
            for (column, name) in [
                "Region", "Page 0", "Page 1", "Page 2", "Page 3", "Page 4", "Amount",
            ]
            .iter()
            .enumerate()
            {
                let letter = char::from(b'A' + column as u8);
                source_cells.insert(format!("{letter}1"), json!({"value":name}));
                source_cells.insert(
                    format!("{letter}2"),
                    json!({"value":if column == 6 { json!(10) } else { json!("North") }}),
                );
                source_cells.insert(
                    format!("{letter}3"),
                    json!({"value":if column == 6 { json!(20) } else { json!("South") }}),
                );
            }
            let mut output_cells = serde_json::Map::new();
            for index in 0..5 {
                fields.push(json!({"id":format!("page-{index}"),"sourceColumn":index + 1,"name":format!("Page {index}"),"area":"filter","position":index}));
                let row = if over { index / 2 } else { index % 2 };
                let column = if over { index % 2 } else { index / 2 };
                let letter = char::from(b'B' + column as u8 * 3);
                output_cells.insert(
                    format!("{letter}{}", 9 + row),
                    json!({"value":format!("Page {index}")}),
                );
            }
            output_cells.insert(format!("B{}", body_start + 1), json!({"value":"Region"}));
            output_cells.insert(format!("C{}", body_start + 1), json!({"value":"Amount"}));
            output_cells.insert(format!("B{}", body_start + 2), json!({"value":"North"}));
            output_cells.insert(format!("C{}", body_start + 2), json!({"value":10}));
            output_cells.insert(format!("B{}", body_start + 3), json!({"value":"South"}));
            output_cells.insert(format!("C{}", body_start + 3), json!({"value":20}));
            output_cells.insert(
                format!("B{}", body_start + 4),
                json!({"value":"Grand total"}),
            );
            output_cells.insert(format!("C{}", body_start + 4), json!({"value":30}));
            let workbook = json!({"kind":"workbook","name":"Native pages","sheets":[
                {"id":"data","name":"Data","cells":source_cells}, {"id":"report","name":"Report","cells":output_cells}],
                "pivotTables":[{"id":"page-report","source":{"subUnitId":"data","sheetName":"Data",
                    "range":{"startRow":0,"startCol":0,"endRow":2,"endCol":6}},
                    "anchor":{"subUnitId":"report","row":8,"col":1},
                    "outputRange":{"startRow":8,"startCol":1,"endRow":end_row,"endCol":end_column},
                    "fields":fields,"options":{"pageWrap":2,"pageOverThenDown":over,"layout":"outline",
                        "rowSubtotalPosition":"bottom","repeatRowLabels":true,"repeatColLabels":false},
                    "axisOutput":{"headerRows":header_rows,"rowAxis":[],"columnAxis":[{"index":1}]}}]});
            let (bytes, warnings) = office_writer::export_xlsx_bytes(&workbook.to_string())
                .expect("native writer exports the materialized page-filter matrix");
            assert!(
                warnings.is_empty(),
                "materialized page output needs no compatibility warning: {warnings:?}"
            );
            let parsed = PivotSidecar::read(&bytes);
            assert!(
                parsed.warnings.is_empty(),
                "native layout reopens without geometry diagnostics: {:?}",
                parsed.warnings
            );
            let report = &parsed.pivot_tables[0];
            assert_eq!(
                report["anchor"]["row"],
                json!(8),
                "native body location restores the filter-region anchor"
            );
            assert_eq!(
                report["outputRange"]["endCol"],
                json!(end_column),
                "filter columns are retained beyond the body width"
            );
            assert_eq!(
                report["outputRange"]["endRow"],
                json!(end_row),
                "native body data rows remain unchanged"
            );
            assert_eq!(
                report["axisOutput"]["headerRows"],
                json!(header_rows),
                "reopen retains the actual data-row offset"
            );
            assert_eq!(
                report["options"]["pageWrap"],
                json!(2),
                "explicit wrapping survives native IO"
            );
            assert_eq!(
                report["options"]["pageOverThenDown"],
                json!(over),
                "native layout direction survives IO"
            );
            assert_eq!(
                report["options"]["rowSubtotalPosition"],
                json!("bottom"),
                "native outline subtotal position survives IO"
            );
            assert_eq!(
                report["options"]["repeatRowLabels"],
                json!(true),
                "native row repeat labels survive IO"
            );
            assert_eq!(
                report["options"]["repeatColLabels"],
                json!(false),
                "row repetition cannot change the column option"
            );
        }
    }

    #[test]
    fn native_owned_pivot_chart_links_the_private_report_and_preserves_its_hidden_field() {
        let fields = json!([
            {"id":"region","name":"Region","sourceColumn":0,"area":"row","position":0},
            {"id":"segment","name":"Segment","sourceColumn":2,"area":"hidden","position":0,"selectedItems":["B"]},
            {"id":"total","name":"Amount","sourceColumn":1,"area":"value","position":0,"aggregation":"sum"}
        ]);
        let source = json!({"subUnitId":"data","sheetName":"Data","range":{"startRow":0,"startCol":0,"endRow":2,"endCol":2}});
        let workbook = json!({
            "kind":"workbook","name":"Owned",
            "sheets":[
                {"id":"data","name":"Data","cells":{
                    "A1":{"value":"Region"},"B1":{"value":"Amount"},"C1":{"value":"Segment"},
                    "A2":{"value":"East"},"B2":{"value":12},"C2":{"value":"A"},
                    "A3":{"value":"West"},"B3":{"value":40},"C3":{"value":"B"}
                }},
                {"id":"owned","name":"__ov_pivot_1","visible":false,"metadata":{"hiddenState":"veryHidden"},"cells":{
                    "A1":{"value":"office-studio:owned-pivot:v1:1"},
                    "A3":{"value":"Region"},"B3":{"value":"Amount"},
                    "A4":{"value":"West"},"B4":{"value":40},
                    "D1":{"value":"Region"},"E1":{"value":"Amount"},
                    "D2":{"value":"West"},"E2":{"value":40}
                }}
            ],
            "pivotTables":[{
                "id":"backing","source":source,
                "anchor":{"subUnitId":"owned","row":2,"col":0},
                "outputRange":{"startRow":2,"startCol":0,"endRow":3,"endCol":1},
                "fields":fields
            }],
            "charts":[{
                "id":"owned-chart","sheetId":"data","type":"bar","pivotTableId":"backing",
                "source":{"sheetId":"owned","range":{"startRow":0,"startCol":3,"endRow":1,"endCol":4},"orientation":"columns"},
                "position":{"x":16,"y":24},"size":{"width":420,"height":280},"categoryField":0,"valueFields":[1],
                "officeOwnedPivot":{"helperSheetName":"__ov_pivot_1","key":"1"},
                "ownedPivot":{"id":"author-report","source":source,"anchor":{"subUnitId":"data","row":0,"col":0},"fields":fields}
            }]
        });
        let (bytes, warnings) = office_writer::export_xlsx_bytes(&workbook.to_string())
            .expect("writer emits the prepared independent PivotChart");
        assert!(
            warnings.is_empty(),
            "all prepared relationships are valid: {warnings:?}"
        );
        let mut archive =
            zip::ZipArchive::new(std::io::Cursor::new(bytes.as_slice())).expect("valid XLSX ZIP");
        let workbook_xml = parse_part(&mut archive, "xl/workbook.xml")
            .expect("valid workbook XML")
            .expect("workbook part");
        assert!(workbook_xml.descendants("sheet").iter().any(|sheet| {
            sheet
                .attrs
                .get("name")
                .is_some_and(|name| name == "__ov_pivot_1")
                && sheet
                    .attrs
                    .get("state")
                    .is_some_and(|state| state == "veryHidden")
        }));
        let chart_xml = parse_part(&mut archive, "xl/charts/chart1.xml")
            .expect("valid chart XML")
            .expect("chart part");
        assert!(
            chart_xml
                .descendants("name")
                .iter()
                .any(|name| name.text.ends_with("__ov_pivot_1!PivotTable1"))
        );
        assert!(
            chart_xml
                .descendants("f")
                .iter()
                .any(|formula| formula.text.ends_with("$E$2:$E$2"))
        );
        let parsed = PivotSidecar::read(&bytes);
        let native_chart = &parsed.native_charts["Data"][0];
        let authored = native_chart
            .authored
            .as_ref()
            .expect("matching authored chart signature");
        assert_eq!(authored["ownedPivot"]["report"]["id"], "author-report");
        assert_eq!(
            parsed.chart_pivot_ids[&("Data".to_owned(), 0)].as_str(),
            parsed.pivot_tables[0]["id"]
                .as_str()
                .expect("native report ID")
        );
        assert!(
            parsed.pivot_tables[0]["fields"]
                .as_array()
                .expect("pivot fields")
                .iter()
                .any(|field| field["area"] == "hidden" && field["selectedItems"] == json!(["B"]))
        );

        let mut mismatch = workbook;
        mismatch["sheets"][1]["cells"]["A1"]["value"] = json!("user content");
        assert!(
            office_writer::export_xlsx_bytes(&mismatch.to_string()).is_err(),
            "a mismatched manifest cannot claim an unrelated worksheet"
        );
    }

    #[test]
    fn native_report_layout_and_label_repetition_roundtrip_independently() {
        let mut workbook = json!({
            "kind":"workbook","name":"Layout",
            "sheets":[
                {"id":"data","name":"Data","cells":{
                    "A1":{"value":"Region"},"B1":{"value":"Product"},"C1":{"value":"Amount"},
                    "A2":{"value":"North"},"B2":{"value":"Pear"},"C2":{"value":4}
                }},
                {"id":"report-sheet","name":"Report","cells":{}}
            ],
            "pivotTables":[{
                "id":"report",
                "source":{"subUnitId":"data","sheetName":"Data","range":{"startRow":0,"startCol":0,"endRow":1,"endCol":2}},
                "anchor":{"subUnitId":"report-sheet","row":0,"col":0},
                "outputRange":{"startRow":0,"startCol":0,"endRow":3,"endCol":2},
                "fields":[
                    {"id":"region","name":"Region","sourceColumn":0,"area":"row","position":0},
                    {"id":"product","name":"Product","sourceColumn":1,"area":"row","position":1},
                    {"id":"amount","name":"Amount","sourceColumn":2,"area":"value","position":0,"aggregation":"sum"}
                ]
            }]
        });
        for (layout, repeated) in [("compact", false), ("outline", false), ("tabular", true)] {
            workbook["pivotTables"][0]["options"] =
                json!({"layout":layout,"repeatRowLabels":repeated});
            let (bytes, _) = office_writer::export_xlsx_bytes(&workbook.to_string())
                .expect("writer preserves a valid nested pivot layout");
            let parsed = PivotSidecar::read(&bytes);
            let options = &parsed.pivot_tables[0]["options"];
            assert_eq!(options["layout"], layout, "report retains the named layout");
            assert_eq!(
                options["repeatRowLabels"], repeated,
                "repeat labels remain independent of report layout"
            );
        }
    }

    #[test]
    fn native_data_field_roundtrip_preserves_numbered_and_retained_peer_members() {
        let workbook = json!({
            "kind": "workbook", "name": "Pivot",
            "sheets": [
                {"id": "data", "name": "Data", "cells": {
                    "A1": {"value": "Member"}, "B1": {"value": "Amount"},
                    "A2": {"value": 1}, "B2": {"value": 10},
                    "A3": {"value": "1"}, "B3": {"value": 20},
                    "B4": {"value": 30}
                }},
                {"id": "output", "name": "Output", "cells": {}}
            ],
            "pivotTables": [{
                "id": "report", "source": {"subUnitId": "data", "sheetName": "Data",
                    "range": {"startRow": 0, "endRow": 3, "startCol": 0, "endCol": 1}},
                "anchor": {"subUnitId": "output", "row": 0, "col": 0},
                "outputRange": {"startRow": 0, "endRow": 5, "startCol": 0, "endCol": 5},
                "options": {"valuePosition": "row", "valueIndex": 0},
                "fields": [
                    {"id": "member", "sourceColumn": 0, "name": "Member", "area": "row", "position": 0},
                    {"id": "relative", "sourceColumn": 1, "name": "Previous", "area": "value", "position": 0, "aggregation": "average", "showDataAs": {"type": "differenceFrom", "baseFieldId": "member", "baseItem": "", "baseItemType": "previous"}},
                    {"id": "rank", "sourceColumn": 1, "name": "Rank", "area": "value", "position": 1, "aggregation": "countNums", "showDataAs": {"type": "rankDescending", "baseFieldId": "member", "baseItem": ""}},
                    {"id": "union", "sourceColumn": 1, "name": "Union", "area": "value", "position": 2, "aggregation": "average", "showDataAs": {"type": "percentOf", "baseFieldId": "member", "baseItem": "1"}},
                    {"id": "exact", "sourceColumn": 1, "name": "Exact", "area": "value", "position": 3, "aggregation": "sum", "showDataAs": {"type": "percentOf", "baseFieldId": "member", "baseItem": "1", "baseItemValue": 1}},
                    {"id": "blank", "sourceColumn": 1, "name": "Blank", "area": "value", "position": 4, "aggregation": "sum", "showDataAs": {"type": "percentOf", "baseFieldId": "member", "baseItem": "-$-blk-$-"}}
                ]
            }]
        });
        let (bytes, warnings) = office_writer::export_xlsx_bytes(&workbook.to_string())
            .expect("writer emits a native PivotTable with the five value instances");
        assert_eq!(
            warnings
                .iter()
                .filter(|item| item.code == "PIVOT_SHOW_DATA_AS_AUTHOR_SOURCE")
                .count(),
            1
        );
        let reopened = PivotSidecar::read(&bytes);
        assert!(
            reopened.warnings.is_empty(),
            "native readers should accept each written mode: {:?}",
            reopened.warnings
        );
        assert_eq!(reopened.pivot_tables[0]["options"]["valuePosition"], "row");
        assert_eq!(reopened.pivot_tables[0]["options"]["valueIndex"], 0);
        let fields = reopened.pivot_tables[0]["fields"]
            .as_array()
            .expect("native report returns fields");
        assert_eq!(fields.len(), 6);
        let field = |name: &str| {
            fields
                .iter()
                .find(|item| item["displayName"] == name)
                .expect("value instance is retained by caption")
        };
        assert_eq!(
            field("Previous")["showDataAs"],
            json!({"type":"differenceFrom","baseFieldId":"0","baseItem":"","baseItemType":"previous"})
        );
        assert_eq!(
            field("Rank")["showDataAs"],
            json!({"type":"rankDescending","baseFieldId":"0","baseItem":""})
        );
        assert_eq!(field("Rank")["aggregation"], "countNums");
        assert_eq!(
            field("Union")["showDataAs"],
            json!({"type":"percentOf","baseFieldId":"0","baseItem":"1"})
        );
        assert_eq!(
            field("Exact")["showDataAs"]["baseItemValue"].as_f64(),
            Some(1.0)
        );
        assert_eq!(field("Blank")["showDataAs"]["baseItem"], "-$-blk-$-");
    }

    #[test]
    fn explicit_native_mode_takes_precedence_over_an_author_extension() {
        let table = parse_xml(r#"<pivotTableDefinition><rowFields><field x="0"/></rowFields><dataFields>
          <dataField name="Total" fld="1" showDataAs="percentOfRow"><extLst>
            <ext uri="urn:office-viewer:pivot-value-display:1"><pivotValueDisplay>
            {"valueColumn":1,"rule":{"type":"percentOfParentGrandTotal","baseFieldId":"","baseItem":""}}
            </pivotValueDisplay></ext>
          </extLst></dataField></dataFields></pivotTableDefinition>"#).expect("data field extension XML parses");
        let cache = parse_xml(r#"<pivotCacheDefinition><cacheFields><cacheField name="Member"/><cacheField name="Amount"/></cacheFields></pivotCacheDefinition>"#)
            .expect("source cache field XML parses");
        let mut warnings = Vec::new();
        let fields = canonical_fields(&table, &cache, 4, false, "pivot.xml", &mut warnings);
        assert_eq!(
            fields[1]["showDataAs"],
            json!({"type":"percentOfRowTotal","baseFieldId":"","baseItem":""})
        );
        assert!(
            warnings.is_empty(),
            "supported native values can supersede the author extension: {warnings:?}"
        );
    }

    #[test]
    fn native_serial_date_uses_workbook_epoch_for_the_base_key() {
        let table = parse_xml(r#"<pivotTableDefinition><rowFields><field x="0"/></rowFields><dataFields><dataField name="Percent" fld="1" showDataAs="percent" baseField="0" baseItem="0"/></dataFields></pivotTableDefinition>"#)
            .expect("native date reference field parses");
        let cache = parse_xml(r#"<pivotCacheDefinition><cacheFields><cacheField name="Date"><sharedItems><d v="1904-01-02T00:00:00"/></sharedItems></cacheField><cacheField name="Amount"/></cacheFields></pivotCacheDefinition>"#)
            .expect("date cache XML parses");
        for (date1904, key) in [(false, "1463"), (true, "1")] {
            let mut warnings = Vec::new();
            let fields =
                canonical_fields(&table, &cache, 0, date1904, "date-pivot.xml", &mut warnings);
            assert_eq!(fields[1]["showDataAs"]["baseItem"], key);
            assert_eq!(fields[1]["showDataAs"]["baseItemValue"], Value::Null);
            assert!(
                warnings.is_empty(),
                "both workbook epochs support native date items: {warnings:?}"
            );
        }
    }
}
