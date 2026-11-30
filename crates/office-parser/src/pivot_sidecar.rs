use std::collections::HashMap;
use std::io::Read;

use office_io_common::pivot_report_author;
use quick_xml::events::Event;
use quick_xml::{Reader, XmlVersion};
use serde_json::{Value, json};
use zip::ZipArchive;
use crate::model::{AnchorCellPayload, ChartDrawingPayload, ChartPayload};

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

#[derive(Debug)]
struct Relationship {
    id: String,
    kind: String,
    target: String,
    external: bool,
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
    let workbook = parse_part(&mut archive, "xl/workbook.xml")?
        .ok_or_else(|| "Missing XLSX workbook part while reading pivots".to_owned())?;
    let date1904 = workbook
        .children
        .iter()
        .find(|node| node.name == "workbookPr")
        .is_some_and(|properties| bool_attr(properties, "date1904", false));
    let workbook_rels = parse_part(&mut archive, "xl/_rels/workbook.xml.rels")?.unwrap_or_default();
    let relation_map = relationships(&workbook_rels)
        .into_iter()
        .filter(|rel| !rel.external)
        .filter_map(|rel| {
            resolve("xl/workbook.xml", &rel.target).map(|path| (rel.id, (rel.kind, path)))
        })
        .collect::<HashMap<_, _>>();
    let mut sidecar = PivotSidecar::default();
    let mut table_names = HashMap::<String, String>::new();
    let mut pending_chart_links = Vec::<(String, usize, String)>::new();
    let theme = relation_map.values().find(|(kind, _)| kind == "theme").map(|(_, path)| path.clone());
    let mut theme = theme.as_deref().map(|path| parse_part(&mut archive, path)).transpose()?.flatten()
        .map(|theme| theme.descendants("clrScheme").into_iter().flat_map(|scheme| scheme.children.iter()).filter_map(|color| {
            let value = color.children.iter().find_map(|node| node.attrs.get("val").filter(|value| value.len() == 6).or_else(|| node.attrs.get("lastClr")))?;
            Some((color.name.clone(), value.clone()))
        }).collect::<HashMap<_, _>>()).unwrap_or_default();
    for (alias, key) in [("tx1", "dk1"), ("bg1", "lt1"), ("tx2", "dk2"), ("bg2", "lt2")] {
        if let Some(value) = theme.get(key).cloned() { theme.insert(alias.into(), value); }
    }
    let sheets = workbook
        .descendants("sheet")
        .into_iter()
        .filter_map(|node| {
            Some((
                node.attrs.get("name")?.clone(),
                node.attrs.get("id")?.clone(),
            ))
        })
        .collect::<Vec<_>>();
    for (sheet_name, rel_id) in sheets {
        let Some((kind, sheet_path)) = relation_map.get(&rel_id) else {
            continue;
        };
        if kind != "worksheet" {
            continue;
        }
        let Some(sheet_xml) = parse_part(&mut archive, sheet_path)? else {
            continue;
        };
        let sheet_rels_path = relationship_part_path(sheet_path);
        let sheet_rels = parse_part(&mut archive, &sheet_rels_path)?.unwrap_or_default();
        let sheet_rel_map = relationships(&sheet_rels)
            .into_iter()
            .filter(|rel| !rel.external)
            .filter_map(|rel| {
                resolve(sheet_path, &rel.target).map(|path| (rel.id, (rel.kind, path)))
            })
            .collect::<HashMap<_, _>>();
        if let Some((_, drawing_path)) = sheet_rel_map.values().find(|(kind, _)| kind == "drawing")
        {
            if let Some(drawing_xml) = parse_part(&mut archive, drawing_path)? {
                let drawing_rels = parse_part(&mut archive, &relationship_part_path(drawing_path))?
                    .unwrap_or_default();
                let drawing_rel_map = relationships(&drawing_rels)
                    .into_iter()
                    .filter(|rel| !rel.external)
                    .filter_map(|rel| resolve(drawing_path, &rel.target).map(|path| (rel.id, path)))
                    .collect::<HashMap<_, _>>();
                for (index, (anchor, chart_link)) in drawing_xml.children.iter().flat_map(|anchor| anchor.descendants("chart").into_iter().map(move |link| (anchor, link))).enumerate()
                {
                    let Some(rel_id) = chart_link.attrs.get("id") else {
                        continue;
                    };
                    let Some(chart_path) = drawing_rel_map.get(rel_id) else {
                        continue;
                    };
                    let Some(chart_source) = read_chart_part(&mut archive, chart_path)? else {
                        continue;
                    };
                    let (mut payload, pivot_name) = match crate::native_chart::read(index, &chart_source, &theme) {
                        Ok(native) => (native.payload, native.pivot_source_name),
                        Err(reason) => {
                            sidecar.warnings.push(format!("Chart {chart_path}: {reason}"));
                            (unsupported_chart(index, chart_source, reason), None)
                        }
                    };
                    let drawing = chart_anchor_payload(index, anchor);
                    payload.from = drawing.from_cell.clone().unwrap_or_default();
                    payload.to = drawing.to_cell.clone().unwrap_or_default();
                    payload.drawing = Some(drawing);
                    for reason in &payload.unsupported_reasons { sidecar.warnings.push(format!("Chart {chart_path}: {reason}")); }
                    sidecar.native_charts.entry(sheet_name.clone()).or_default().push(payload);
                    if let Some(source_name) = pivot_name {
                        let table_name = source_name.rsplit('!').next().unwrap_or_default()
                            .trim_start_matches('\'').trim_end_matches('\'').to_owned();
                        pending_chart_links.push((sheet_name.clone(), index, table_name));
                    }
                }
            }
        }
        for part in sheet_xml.descendants("pivotTablePart") {
            let Some(rid) = part.attrs.get("id") else {
                continue;
            };
            let Some((part_kind, table_path)) = sheet_rel_map.get(rid) else {
                continue;
            };
            if part_kind != "pivotTable" {
                continue;
            }
            let Some(table_source) = read_part_source(&mut archive, table_path)? else {
                continue;
            };
            let table_xml = parse_xml(&table_source)?;
            let table_rels_path = relationship_part_path(table_path);
            let table_rels = parse_part(&mut archive, &table_rels_path)?.unwrap_or_default();
            let cache_rel = relationships(&table_rels)
                .into_iter()
                .find(|rel| rel.kind == "pivotCacheDefinition" && !rel.external)
                .and_then(|rel| resolve(table_path, &rel.target));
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
            let Some(target_range) = table_xml
                .descendants("location")
                .into_iter()
                .next()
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
            table_names.insert(name, id.clone());
            let (value_position, value_index) = read_values_position(&table_xml);
            let explicit_layout = table_xml.attrs.contains_key("outline")
                || table_xml.attrs.contains_key("compactData");
            let repeat_labels = table_xml
                .descendants("pivotField")
                .iter()
                .any(|field| bool_attr(field, "fillDownLabels", false))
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
            let mut options = json!({
                "layout": layout,
                "repeatRowLabels": repeat_labels,
                "allowMultipleFilters": bool_attr(&table_xml, "multipleFieldFilters", false),
                "showRowGrandTotal": bool_attr(&table_xml, "rowGrandTotals", true),
                "showColGrandTotal": bool_attr(&table_xml, "colGrandTotals", true),
                "showRowSubtotals": subtotals_enabled(&table_xml, "axisRow"),
                "showColSubtotals": subtotals_enabled(&table_xml, "axisCol"),
                "valuePosition": value_position,
            });
            if let Some(index) = value_index {
                options["valueIndex"] = json!(index);
            }
            let mut report = json!({
                "id": id,
                "pivotCacheId": format!("office-pivot-cache:{cache_path}"),
                "source": {"unitId":"", "subUnitId": source_sheet.as_deref().unwrap_or(""), "sheetName": source_sheet, "range": {"startRow":source_range[0],"startCol":source_range[1],"endRow":source_range[2],"endCol":source_range[3]}},
                "anchor": {"unitId":"", "subUnitId":sheet_name, "row":target_range[0], "col":target_range[1]},
                "outputRange":{"startRow":target_range[0],"startCol":target_range[1],"endRow":target_range[2],"endCol":target_range[3]},
                "fields": fields,
                "options": options,
                "revision": 0
            });
            if data_field_extension(&table_xml, pivot_report_author::EXTENSION, "pivotReport").is_some() {
                match pivot_report_author::read(&table_source, source_sheet.as_deref().unwrap_or(""), source_range) {
                    Ok(Some(author)) => report["author"] = author,
                    Ok(None) => {}
                    Err(error) => sidecar.warnings.push(format!("Pivot table {table_path}: {error}")),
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

fn read_chart_part(archive: &mut ZipArchive<std::io::Cursor<&[u8]>>, path: &str) -> Result<Option<String>, String> {
    let Ok(mut file) = archive.by_name(path) else { return Ok(None); };
    if file.size() > office_io_common::chart_xml::MAX_XML_BYTES as u64 { return Err(format!("CHART_XML_RESOURCE_LIMIT: {path} exceeds its native chart part budget")); }
    let mut source = String::new();
    file.read_to_string(&mut source).map_err(|error| error.to_string())?;
    Ok(Some(source))
}

fn unsupported_chart(index: usize, source: String, reason: String) -> ChartPayload {
    ChartPayload { office_chart_source: None, drawing_geometry: None, index, kind: "office".into(), title: None, subtitle: None, series: Vec::new(), legend: false, legend_position: None,
        legend_font: None, options: None, authored: None, unsupported_reasons: vec![reason], office_source: Some(source), data_labels: false,
        x_axis_title: None, y_axis_title: None, x_axis: None, y_axis: None, from: AnchorCellPayload::default(), to: AnchorCellPayload::default(), drawing: None, pivot_table_id: None }
}

fn chart_anchor_payload(index: usize, anchor: &Node) -> ChartDrawingPayload {
    let integer = |parent: &Node, name: &str| parent.children.iter().find(|node| node.name == name).and_then(|node| node.text.trim().parse::<i64>().ok());
    let cell = |name: &str| anchor.children.iter().find(|node| node.name == name).and_then(|node| Some(AnchorCellPayload { row: u32::try_from(integer(node, "row")?).ok()?, col: u16::try_from(integer(node, "col")?).ok()? }));
    let offset = |name: &str| anchor.children.iter().find(|node| node.name == name).map(|node| [integer(node, "colOff").unwrap_or(0), integer(node, "rowOff").unwrap_or(0)]);
    let absolute = anchor.children.iter().find(|node| node.name == "pos");
    let size = anchor.children.iter().find(|node| node.name == "ext").or_else(|| anchor.descendants("graphicFrame").into_iter().flat_map(|frame| frame.descendants("ext")).find(|node| node.attrs.get("cx").is_some_and(|value| value != "0")));
    let names = anchor.descendants("cNvPr").into_iter().next();
    ChartDrawingPayload { object_index: index, from_cell: cell("from"), to_cell: cell("to"),
        from_offset_emu: absolute.map(|position| [position.attrs.get("x").and_then(|value| value.parse().ok()).unwrap_or(0), position.attrs.get("y").and_then(|value| value.parse().ok()).unwrap_or(0)]).or_else(|| offset("from")),
        to_offset_emu: offset("to"), absolute_size_emu: size.and_then(|size| Some([size.attrs.get("cx")?.parse().ok()?, size.attrs.get("cy")?.parse().ok()?])),
        name: names.and_then(|node| node.attrs.get("name")).cloned(), alt_text: names.and_then(|node| node.attrs.get("descr")).cloned(),
        behavior: match anchor.name.as_str() {
            "absoluteAnchor" => "absolute", "oneCellAnchor" => "moveonly",
            "twoCellAnchor" => match anchor.attrs.get("editAs").map(String::as_str) { Some("absolute") => "absolute", Some("oneCell") => "moveonly", _ => "moveandsize" },
            _ => "moveandsize",
        }.into(), ..Default::default() }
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
        .all(|field| !field.attrs.get("defaultSubtotal").is_some_and(|value| value == "0"))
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
    Some([start_row, start_col, end_row, end_col])
}

fn parse_cell(value: &str) -> Option<(u32, u32)> {
    let value = value.trim_matches('\'');
    let split = value.find(|character: char| character.is_ascii_digit())?;
    let (letters, digits) = value.split_at(split);
    let col = letters
        .bytes()
        .try_fold(0u32, |acc, byte| {
            acc.checked_mul(26)?
                .checked_add(u32::from(byte.to_ascii_uppercase() - b'A' + 1))
        })?
        .checked_sub(1)?;
    Some((digits.parse::<u32>().ok()?.checked_sub(1)?, col))
}

fn parse_part(
    archive: &mut ZipArchive<std::io::Cursor<&[u8]>>,
    path: &str,
) -> Result<Option<Node>, String> {
    read_part_source(archive, path)?.as_deref().map(parse_xml).transpose()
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
                let resolved = reference.resolve_char_ref().map_err(|error| error.to_string())?.map(|value| value.to_string())
                    .or_else(|| quick_xml::escape::resolve_xml_entity(&decoded).map(str::to_owned)).ok_or_else(|| format!("unknown Office XML entity &{decoded};"))?;
                if let Some(node) = stack.last_mut() { node.text.push_str(&resolved); }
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

fn node_from(
    element: &quick_xml::events::BytesStart<'_>,
) -> Result<Node, String> {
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

    use super::{PivotSidecar, canonical_fields, parse_part, parse_xml};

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

fn relationships(root: &Node) -> Vec<Relationship> {
    root.descendants("Relationship")
        .into_iter()
        .filter_map(|node| {
            Some(Relationship {
                id: node.attrs.get("Id")?.clone(),
                kind: node.attrs.get("Type")?.rsplit('/').next()?.to_owned(),
                target: node.attrs.get("Target")?.clone(),
                external: node
                    .attrs
                    .get("TargetMode")
                    .is_some_and(|value| value == "External"),
            })
        })
        .collect()
}
fn relationship_part_path(source: &str) -> String {
    let (folder, file) = source.rsplit_once('/').unwrap_or(("", source));
    format!("{folder}/_rels/{file}.rels")
}
fn resolve(source: &str, target: &str) -> Option<String> {
    if target.starts_with('/') {
        return Some(target.trim_start_matches('/').to_owned());
    }
    let source_dir = source.rsplit_once('/').map_or("", |(folder, _)| folder);
    let combined = format!("{source_dir}/{target}");
    let mut components = Vec::<String>::new();
    for component in combined.split('/') {
        match component {
            "" | "." => {}
            ".." => {
                components.pop()?;
            }
            value => components.push(value.to_owned()),
        }
    }
    Some(components.join("/"))
}
