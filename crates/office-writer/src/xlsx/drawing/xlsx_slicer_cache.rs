use super::{
    CACHE_EXT, Element, MAIN, Package, Value, WorkbookInput, X14, X15, extension, invalid, node,
    part, revisions, update,
};
use crate::ExportError;
use office_io_common::{excel_date, pivot_report_author};

pub(super) fn date_text(serial: f64, date1904: bool) -> Result<String, ExportError> {
    if !excel_date::valid_date_serial(serial, date1904) {
        return Err(invalid("date serial is outside the workbook calendar"));
    }
    let day = serial.floor() as i64;
    let (year, month, date) = if !date1904 && day == 60 {
        (1900, 2, 29)
    } else {
        // Invert the Gregorian 400-year cycle; Excel's fictitious leap day is separate.
        let unix_day = day
            - if date1904 {
                24107
            } else if day < 60 {
                25568
            } else {
                25569
            };
        let shifted = unix_day + 719468;
        let era = shifted.div_euclid(146097);
        let doe = shifted - era * 146097;
        let yoe = (doe - doe / 1460 + doe / 36524 - doe / 146096) / 365;
        let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
        let mp = (5 * doy + 2) / 153;
        let month = mp + if mp < 10 { 3 } else { -9 };
        (
            yoe + era * 400 + i64::from(month <= 2),
            month,
            doy - (153 * mp + 2) / 5 + 1,
        )
    };
    let milliseconds = ((serial.fract() * 86_400_000.0).round() as u64).min(86_399_999);
    let seconds = milliseconds / 1000;
    let fraction = if milliseconds % 1000 == 0 {
        String::new()
    } else {
        format!(".{:03}", milliseconds % 1000)
    };
    Ok(format!(
        "{year:04}-{month:02}-{date:02}T{:02}:{:02}:{:02}{fraction}",
        seconds / 3600,
        seconds / 60 % 60,
        seconds % 60
    ))
}

fn serial(item: &Element, date1904: bool) -> Option<f64> {
    let value = item.attrs.get("v")?;
    if item.name == "d" || item.name == "s" {
        excel_date::chart_date(&Value::String(value.clone()), date1904).map(|d| d.serial)
    } else if item.name == "n" {
        value.parse().ok()
    } else {
        None
    }
}

fn bool_member(item: &Element) -> Option<bool> {
    if item.name != "b" { return None; }
    match item.attrs.get("v")?.as_str() {
        "1" | "true" => Some(true),
        "0" | "false" => Some(false),
        _ => None,
    }
}

pub(super) fn selected(cache: &Value, item: &Element, date1904: bool) -> bool {
    let selection = &cache["recordSelection"];
    let mode = selection["mode"].as_str().unwrap_or("all");
    if mode == "all" {
        return true;
    }
    let found = selection["values"].as_array().is_some_and(|values| {
        values.iter().any(|value| match value["type"].as_str() {
            Some("blank") => item.name == "m",
            Some("date") => item.name == "d" && value["value"].as_f64().is_some_and(|date| {
                serial(item, date1904) == Some(date)
            }),
            Some("number") => {
                item.name == "n"
                    && item.attrs.get("v").and_then(|v| v.parse::<f64>().ok())
                        == value["value"].as_f64()
            }
            Some("boolean") => value["value"].as_bool().is_some_and(|flag| bool_member(item) == Some(flag)),
            Some(kind) => {
                item.name == if kind == "error" { "e" } else { "s" }
                    && item.attrs.get("v").map(String::as_str) == value["value"].as_str()
            }
            None => match value {
                Value::Null => item.name == "m",
                Value::String(value) => item.name == "s" && item.attrs.get("v") == Some(value),
                Value::Number(value) => {
                    item.name == "n"
                        && item.attrs.get("v").and_then(|v| v.parse::<f64>().ok()) == value.as_f64()
                }
                Value::Bool(value) => bool_member(item) == Some(*value),
                _ => false,
            },
        })
    });
    if mode == "exclude" { !found } else { found }
}

fn options(value: &Value, node: &mut Element) {
    for key in ["sortOrder", "crossFilter"] {
        if let Some(value) = value["options"][key].as_str() {
            node.set_attr(key, value);
        }
    }
    if let Some(value) = value["options"]["customListSort"].as_bool() {
        node.set_attr("customListSort", u8::from(value).to_string());
    }
}

// A flat cache has zero OLAP levels. The x15 extension itself carries
// the flag. Omit it for false and for unauthored options.
fn write_flat_filter(cache: &Value, root: &mut Element) {
    if cache["options"]["hideItemsWithNoData"] == true {
        extension(root, "{470722E0-AACD-4C17-9CDC-17EF765DBC7E}",
            node(X15, "slicerCacheHideItemsWithNoData", &[("count", "0")]));
    }
}

pub(super) fn write(
    workbook: &WorkbookInput,
    cache: &Value,
    cache_indices: &[usize],
    sheet_ids: &[u32],
    package: &mut Package,
    root: &mut Element,
) -> Result<(), ExportError> {
    let source = &cache["source"];
    if source["kind"] == "table" {
        let table = workbook
            .tables
            .iter()
            .find(|t| source["tableId"] == t.id)
            .ok_or_else(|| invalid("source table is missing"))?;
        let column = table
            .columns
            .iter()
            .find(|c| source["columnId"] == c.id)
            .ok_or_else(|| invalid("source table column is missing"))?;
        root.set_attr("sourceName", &column.name);
        let mut native = node(
            X15,
            "tableSlicerCache",
            &[
                (
                    "tableId",
                    &table
                        .office_table_id
                        .ok_or_else(|| invalid("native table ID is missing"))?
                        .to_string(),
                ),
                (
                    "column",
                    &column
                        .office_column_id
                        .ok_or_else(|| invalid("native column ID is missing"))?
                        .to_string(),
                ),
            ],
        );
        options(cache, &mut native);
        extension(root, "{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}", native);
        write_flat_filter(cache, root);
        return Ok(());
    }
    let canonical = workbook
        .pivot_caches
        .iter()
        .find(|c| c["id"] == source["pivotCacheId"])
        .ok_or_else(|| invalid("canonical pivot cache is missing"))?;
    let field = canonical["fields"]
        .as_array()
        .and_then(|fields| fields.iter().find(|f| f["id"] == source["sourceFieldId"]))
        .ok_or_else(|| invalid("source cache field is missing"))?;
    let column = field["sourceColumn"]
        .as_u64()
        .ok_or_else(|| invalid("source column is missing"))?;
    let reports = cache["connections"]["pivotTables"]
        .as_array()
        .ok_or_else(|| invalid("connected reports are missing"))?;
    let pivots = workbook.pivot_tables.as_deref().unwrap_or(&[]);
    let report_indices: Vec<_> = reports
        .iter()
        .map(|reference| {
            pivots
                .iter()
                .position(|p| {
                    reference["pivotTableId"] == p.id
                        && reference["subUnitId"] == p.anchor.sub_unit_id
                })
                .ok_or_else(|| invalid("connected report is missing"))
        })
        .collect::<Result<_, _>>()?;
    let first = *report_indices
        .first()
        .ok_or_else(|| invalid("pivot cache has no connected report"))?;
    let native_cache_index = cache_indices[first];
    if report_indices
        .iter()
        .any(|index| cache_indices[*index] != native_cache_index)
    {
        return Err(invalid("connected reports use different native caches"));
    }
    let start_column = pivots[first]
        .source
        .range
        .bounds()
        .ok_or_else(|| invalid("source range is missing"))?
        .1;
    let field_index = column
        .checked_sub(u64::from(start_column))
        .ok_or_else(|| invalid("field is outside source"))? as usize;
    let native_id = (native_cache_index + 1).to_string();
    let path = format!("xl/pivotCache/pivotCacheDefinition{native_id}.xml");
    let native = part(package, &path)?;
    let native_field = native
        .child("cacheFields")
        .and_then(|fields| fields.children.get(field_index))
        .ok_or_else(|| invalid("native cache field is missing"))?;
    let source_name = native_field
        .attrs
        .get("name")
        .ok_or_else(|| invalid("native source name is missing"))?;
    root.set_attr("sourceName", source_name);
    let mut connected = Element::new(root.namespace.as_str(), "pivotTables");
    for index in &report_indices {
        let report = part(
            package,
            &format!("xl/pivotTables/pivotTable{}.xml", index + 1),
        )?;
        let name = report
            .attrs
            .get("name")
            .ok_or_else(|| invalid("native report name is missing"))?;
        let sheet_index = workbook
            .sheets
            .iter()
            .position(|s| s.id == pivots[*index].anchor.sub_unit_id)
            .ok_or_else(|| invalid("report sheet is missing"))?;
        connected.push(node(
            root.namespace.as_str(),
            "pivotTable",
            &[
                ("name", name),
                (
                    "tabId",
                    &revisions::output_sheet_id(sheet_ids, sheet_index).to_string(),
                ),
            ],
        ));
    }
    root.push(connected);
    let items = native_field
        .child("sharedItems")
        .ok_or_else(|| invalid("native cache members are missing"))?;
    let timeline = cache["type"] == "timeline";
    if timeline {
        timeline_state(cache, items, &native_id, field_index, workbook.date1904, root)?;
    } else {
        let mut data = Element::new(X14, "data");
        let mut tabular = node(X14, "tabular", &[("pivotCacheId", &native_id)]);
        options(cache, &mut tabular);
        let mut states = node(
            X14,
            "items",
            &[("count", &items.children.len().to_string())],
        );
        for (index, item) in items.children.iter().enumerate() {
            states.push(node(
                X14,
                "i",
                &[
                    ("x", &index.to_string()),
                    (
                        "s",
                        if selected(cache, item, workbook.date1904) {
                            "1"
                        } else {
                            "0"
                        },
                    ),
                ],
            ));
        }
        tabular.push(states);
        data.push(tabular);
        root.push(data);
        write_flat_filter(cache, root);
    }
    update(package, &path, |root| {
        root.set_attr("refreshOnLoad", "0");
        root.set_attr("createdVersion", "6");
        root.set_attr("refreshedVersion", "6");
        root.set_attr("minRefreshableVersion", "3");
        extension(
            root,
            CACHE_EXT,
            node(X14, "pivotCacheDefinition", &[("pivotCacheId", &native_id)]),
        );
        if timeline {
            let shared = root
                .child_mut("cacheFields")
                .and_then(|f| f.children.get_mut(field_index))
                .and_then(|f| f.child_mut("sharedItems"))
                .ok_or_else(|| invalid("date cache members are missing"))?;
            shared.set_attr("containsDate", "1");
            shared.set_attr("containsNonDate", "0");
            shared.set_attr("containsString", "0");
            shared.set_attr("containsNumber", "0");
            shared.set_attr("containsInteger", "0");
            shared.set_attr("containsMixedTypes", "0");
            shared.set_attr(
                "containsSemiMixedTypes",
                if shared.children.iter().any(|item| item.name == "m") {
                    "1"
                } else {
                    "0"
                },
            );
            shared.remove_attr("minValue");
            shared.remove_attr("maxValue");
            for item in &mut shared.children {
                if item.name == "m" {
                    continue;
                }
                let serial = serial(item, workbook.date1904)
                    .ok_or_else(|| invalid("timeline cache contains a non-date member"))?;
                *item = node(MAIN, "d", &[("v", &date_text(serial, workbook.date1904)?)]);
            }
        }
        Ok(())
    })?;
    for index in report_indices {
        update(
            package,
            &format!("xl/pivotTables/pivotTable{}.xml", index + 1),
            |root| {
                let author = take_author_configuration(root)?;
                root.set_attr("createdVersion", "6");
                root.set_attr("updatedVersion", "6");
                root.set_attr("minRefreshableVersion", "3");
                let native_field = root
                    .child_mut("pivotFields")
                    .and_then(|fields| fields.children.get_mut(field_index))
                    .ok_or_else(|| invalid("report field is missing"))?;
                if !timeline {
                    if let Some(members) = native_field.child_mut("items") {
                        for item in &mut members.children {
                            if let Some(source) = item
                                .attrs
                                .get("x")
                                .and_then(|x| x.parse::<usize>().ok())
                                .and_then(|index| items.children.get(index))
                            {
                                if selected(cache, source, workbook.date1904) {
                                    item.remove_attr("h");
                                } else {
                                    item.set_attr("h", "1");
                                }
                            }
                        }
                    }
                    native_field.set_attr("multipleItemSelectionAllowed", "1");
                } else {
                    append_date_filter(cache, field_index, source_name, root)?;
                }
                if let Some((sheet, range, configuration)) = author {
                    let payload =
                        pivot_report_author::write(&root.render(), &sheet, range, configuration)
                            .map_err(invalid)?;
                    let mut node = Element::new(pivot_report_author::EXTENSION, "pivotReport");
                    node.set_text(payload);
                    extension(root, pivot_report_author::EXTENSION, node);
                }
                Ok(())
            },
        )?;
    }
    Ok(())
}

fn take_author_configuration(
    root: &mut Element,
) -> Result<Option<(String, [u32; 4], Value)>, ExportError> {
    let Some(author) = root
        .descendants("pivotReport")
        .into_iter()
        .find(|node| node.namespace == pivot_report_author::EXTENSION)
    else {
        return Ok(None);
    };
    let payload: Value =
        serde_json::from_str(&author.text).map_err(|error| invalid(error.to_string()))?;
    let sheet = payload["sourceSheet"]
        .as_str()
        .ok_or_else(|| invalid("author source sheet is missing"))?
        .to_owned();
    let range: [u32; 4] = serde_json::from_value(payload["sourceRange"].clone())
        .map_err(|error| invalid(error.to_string()))?;
    let configuration = pivot_report_author::read(&root.render(), &sheet, range)
        .map_err(invalid)?
        .ok_or_else(|| invalid("author configuration is missing"))?;
    // Element tracks mixed content by child index. Removing only from children
    // lets the next cache reuse a stale index and emit the author payload twice.
    for list in root
        .children
        .iter_mut()
        .filter(|node| node.is_main("extLst"))
    {
        list.replace_children(
            |node| {
                node.is_main("ext")
                    && node.attrs.get("uri").map(String::as_str)
                        == Some(pivot_report_author::EXTENSION)
            },
            Vec::new(),
        );
    }
    root.replace_children(
        |node| node.is_main("extLst") && node.children.is_empty(),
        Vec::new(),
    );
    Ok(Some((sheet, range, configuration)))
}

fn date_filter(cache: &Value) -> Result<Option<(&str, f64, f64, bool, bool)>, ExportError> {
    if cache.get("timelineDateRange").is_some() && cache.get("timelineDateCondition").is_some() {
        return Err(invalid("timeline has both a range and a condition"));
    }
    if let Some(range) = cache.get("timelineDateRange") {
        let start = range["startDate"]
            .as_f64()
            .ok_or_else(|| invalid("timeline start is missing"))?;
        let end = range["endDate"]
            .as_f64()
            .filter(|end| *end > start)
            .ok_or_else(|| invalid("timeline end is invalid"))?;
        let whole = range["useWholeDay"]
            .as_bool()
            .unwrap_or(false);
        return Ok(Some((
            "dateBetween",
            if whole { start.floor() } else { start },
            if whole { end.ceil() - 1.0 } else { end },
            whole,
            !whole,
        )));
    }
    if let Some(condition) = cache.get("timelineDateCondition") {
        let values = &condition["expected"];
        let first = values
            .as_f64()
            .or_else(|| values[0].as_f64())
            .ok_or_else(|| invalid("date operand is missing"))?;
        let second = values[1].as_f64().unwrap_or(first);
        let kind = match condition["operator"].as_str() {
            Some("between") => "dateBetween",
            Some("notBetween") => "dateNotBetween",
            Some("equal") => "dateEqual",
            Some("notEqual") => "dateNotEqual",
            Some("newerThan") => "dateNewerThan",
            Some("newerThanOrEqual") => "dateNewerThanOrEqual",
            Some("olderThan") => "dateOlderThan",
            Some("olderThanOrEqual") => "dateOlderThanOrEqual",
            _ => return Err(invalid("unknown timeline date operator")),
        };
        let pair = matches!(kind, "dateBetween" | "dateNotBetween");
        if pair && (!values.as_array().is_some_and(|items| items.len() == 2)
            || values[1].as_f64().is_none() || second < first)
            || !pair && !values.is_number()
        {
            return Err(invalid("invalid timeline condition operands"));
        }
        let whole = condition["useWholeDay"].as_bool().unwrap_or(false);
        return Ok(Some((kind, first, second, whole, false)));
    }
    Ok(None)
}

fn timeline_state(
    cache: &Value,
    items: &Element,
    cache_id: &str,
    field: usize,
    date1904: bool,
    root: &mut Element,
) -> Result<(), ExportError> {
    let rule = date_filter(cache)?;
    let mut state = node(
        X15,
        "state",
        &[
            ("minimalRefreshVersion", "6"),
            ("lastRefreshVersion", "6"),
            ("pivotCacheId", cache_id),
            ("filterType", rule.map_or("unknown", |rule| rule.0)),
        ],
    );
    if let Some((_, start, end, _, _)) = rule {
        state.push(node(
            X15,
            "selection",
            &[
                ("startDate", &date_text(start, date1904)?),
                ("endDate", &date_text(end, date1904)?),
            ],
        ));
    }
    let dates: Vec<_> = items
        .children
        .iter()
        .filter_map(|item| serial(item, date1904))
        .collect();
    if let (Some(start), Some(end)) = (
        dates.iter().copied().reduce(f64::min),
        dates.iter().copied().reduce(f64::max),
    ) {
        state.push(node(
            X15,
            "bounds",
            &[
                ("startDate", &date_text(start.floor(), date1904)?),
                ("endDate", &date_text(end.floor(), date1904)?),
            ],
        ));
    }
    root.push(state);
    if let Some((kind, start, end, whole, exclusive)) = rule {
        // Retain the exact comparison alongside calendar selection. In particular
        // dateBetween alone does not distinguish '< end' from '<= end'.
        let mut filter = node(X15, "pivotFilter", &[
            ("fld", &field.to_string()), ("useWholeDay", if whole { "1" } else { "0" }),
        ]);
        filter.push(date_auto_filter(kind, start, end, exclusive));
        root.push(filter);
    }
    Ok(())
}

fn append_date_filter(
    cache: &Value,
    field: usize,
    name: &str,
    root: &mut Element,
) -> Result<(), ExportError> {
    let Some((kind, start, end, whole, exclusive)) = date_filter(cache)? else {
        return Ok(());
    };
    if root.child("filters").is_none() {
        root.insert_before(|child| child.name == "extLst", node(MAIN, "filters", &[]));
    }
    let filters = root.child_mut("filters").expect("filters were created");
    let mut filter = node(
        MAIN,
        "filter",
        &[
            ("fld", &field.to_string()),
            ("type", kind),
            ("id", &(filters.children.len() + 1).to_string()),
            ("name", name),
        ],
    );
    filter.push(date_auto_filter(kind, start, end, exclusive));
    extension(
        &mut filter,
        "{0605FD5F-26C8-4aeb-8148-2DB25E43C511}",
        node(
            X15,
            "pivotFilter",
            &[("useWholeDay", if whole { "1" } else { "0" })],
        ),
    );
    filters.push(filter);
    filters.set_attr("count", filters.children.len().to_string());
    Ok(())
}

fn date_auto_filter(kind: &str, start: f64, end: f64, exclusive: bool) -> Element {
    let mut auto = node(MAIN, "autoFilter", &[("ref", "A1")]);
    let mut column = node(MAIN, "filterColumn", &[("colId", "0")]);
    let between = kind == "dateBetween" || kind == "dateNotBetween";
    let mut custom = node(
        MAIN,
        "customFilters",
        &[("and", if kind == "dateNotBetween" { "0" } else { "1" })],
    );
    let operator = match kind {
        "dateBetween" | "dateNewerThanOrEqual" => "greaterThanOrEqual",
        "dateNotBetween" | "dateOlderThan" => "lessThan",
        "dateEqual" => "equal",
        "dateNotEqual" => "notEqual",
        "dateNewerThan" => "greaterThan",
        _ => "lessThanOrEqual",
    };
    custom.push(node(
        MAIN,
        "customFilter",
        &[("operator", operator), ("val", &start.to_string())],
    ));
    if between {
        custom.push(node(
            MAIN,
            "customFilter",
            &[
                (
                    "operator",
                    if kind == "dateNotBetween" {
                        "greaterThan"
                    } else if exclusive {
                        "lessThan"
                    } else {
                        "lessThanOrEqual"
                    },
                ),
                ("val", &end.to_string()),
            ],
        ));
    }
    column.push(custom);
    auto.push(column);
    auto
}
