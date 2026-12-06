//! Native chart-sheet hosts share drawings and resources with grid worksheets.

use office_io_common::conditional_format_xml::{self as native_xml, Element};
use serde::Deserialize;
use serde_json::Value;

use super::{MAIN_NS, REL_NS, SheetInput, WorkbookInput};
use crate::ExportError;

const REL_CHARTSHEET: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet";

pub(super) fn descriptor(sheet: &SheetInput) -> Option<&Value> {
    sheet.metadata.as_ref()?.get("officeChartSheet")
}

pub(super) fn is_chart_sheet(sheet: &SheetInput) -> bool {
    descriptor(sheet).is_some()
}

pub(super) fn primary_chart_id(sheet: &SheetInput) -> Option<&str> {
    descriptor(sheet)?.get("primaryChartId")?.as_str()
}

pub(super) fn part_path(sheet: &SheetInput, index: usize) -> String {
    format!("xl/{}", relationship_target(sheet, index))
}

pub(super) fn relationship_target(sheet: &SheetInput, index: usize) -> String {
    let directory = if is_chart_sheet(sheet) {
        "chartsheets"
    } else {
        "worksheets"
    };
    format!("{directory}/sheet{}.xml", index + 1)
}

pub(super) fn relationship_kind(sheet: &SheetInput) -> &'static str {
    if is_chart_sheet(sheet) {
        REL_CHARTSHEET
    } else {
        super::REL_WORKSHEET
    }
}

pub(super) fn content_type(sheet: &SheetInput) -> &'static str {
    if is_chart_sheet(sheet) {
        "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml"
    } else {
        "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
    }
}

pub(super) fn validate(workbook: &WorkbookInput) -> Result<(), ExportError> {
    let charts = workbook.charts.as_deref().unwrap_or_default();
    for sheet in &workbook.sheets {
        let Some(source) = descriptor(sheet) else {
            continue;
        };
        let invalid = |message: &str| {
            ExportError::invalid(format!("CHART_SHEET_INVALID: {}: {message}", sheet.name,))
        };
        if source.get("version").and_then(Value::as_u64) != Some(1)
            || primary_chart_id(sheet).is_none_or(|id| id.trim().is_empty())
            || source
                .get("zoomToFit")
                .is_some_and(|value| !value.is_boolean())
        {
            return Err(invalid("invalid native chart-sheet descriptor"));
        }
        let primary = primary_chart_id(sheet).expect("validated chart-sheet identity");
        if charts
            .iter()
            .filter(|chart| chart.id == primary && chart.sheet_id == sheet.id)
            .count()
            != 1
        {
            return Err(invalid(
                "primary chart must identify one chart on this sheet",
            ));
        }
        if !sheet.cells.is_empty()
            || !sheet.cell_notes.is_empty()
            || !sheet.cell_threads.is_empty()
            || !sheet.merged_ranges.is_empty()
            || sheet.auto_filter.is_some()
            || !sheet.data_validations.is_empty()
            || !sheet.conditional_formats.is_empty()
            || sheet.outline.is_some()
            || workbook
                .tables
                .iter()
                .any(|table| table.sheet_id == sheet.id)
            || workbook
                .pivot_tables
                .as_deref()
                .unwrap_or_default()
                .iter()
                .any(|pivot| {
                    pivot.anchor.sub_unit_id == sheet.id
                        || pivot.source.sub_unit_id == sheet.id
                        || pivot.source.sheet_name == sheet.name
                })
        {
            return Err(invalid(
                "grid cells, tables, pivots and grid rules require a worksheet host",
            ));
        }
        if charts.iter().any(|chart| {
            let pivot = chart
                .pivot_table_id
                .as_deref()
                .filter(|_| {
                    chart.office_owned_pivot.is_none() && chart.office_pivot_projection.is_none()
                })
                .and_then(|id| {
                    workbook
                        .pivot_tables
                        .as_deref()
                        .unwrap_or_default()
                        .iter()
                        .find(|pivot| pivot.id == id)
                });
            pivot
                .map(|pivot| pivot.anchor.sub_unit_id.as_str())
                .or(chart.source.sheet_id.as_deref())
                .unwrap_or(&chart.sheet_id)
                == sheet.id
        }) {
            return Err(invalid("chart data must reference a grid worksheet"));
        }
        if sheet.shapes.iter().any(|shape| {
            shape
                .metadata
                .as_ref()
                .is_some_and(|metadata| metadata.get("officeNativeEmbeddedSource").is_some())
        }) {
            return Err(ExportError::unsupported(format!(
                "CHART_SHEET_OLE_UNRESOLVED: {}: native OLE objects require a worksheet host",
                sheet.name,
            )));
        }
        let grouped_primary = sheet
            .drawing_state
            .as_ref()
            .and_then(|state| state.get("groups"))
            .and_then(Value::as_array)
            .is_some_and(|groups| {
                groups.iter().any(|group| {
                    group
                        .get("members")
                        .and_then(Value::as_array)
                        .is_some_and(|children| {
                            children.iter().any(|child| {
                                child.get("id").and_then(Value::as_str) == Some(primary)
                                    && child.get("kind").and_then(Value::as_str) == Some("chart")
                            })
                        })
                })
            });
        if grouped_primary {
            return Err(invalid("the page's primary chart cannot be grouped"));
        }
    }
    Ok(())
}

pub(super) fn prepare_drawing_order(workbook: &mut WorkbookInput) {
    for sheet in &mut workbook.sheets {
        let Some(primary) = primary_chart_id(sheet).map(str::to_owned) else {
            continue;
        };
        let Some(order) = sheet
            .drawing_state
            .as_mut()
            .and_then(|state| state.get_mut("rootOrder"))
            .and_then(Value::as_array_mut)
        else {
            continue;
        };
        order.retain(|entry| {
            entry.get("kind").and_then(Value::as_str) != Some("chart")
                || entry.get("id").and_then(Value::as_str) != Some(primary.as_str())
        });
        order.insert(0, serde_json::json!({ "kind": "chart", "id": primary }));
    }
}

/// Charts print as one graphic page. Grid-specific author settings remain in
/// the print source, while the native projection uses chartsheet page setup.
pub(super) fn project_print(
    source: &mut office_io_common::sheet_print::NativePrint,
    name: &str,
    warnings: &mut Vec<crate::ExportWarning>,
) -> Result<(), ExportError> {
    let mut projected = false;
    for key in ["printOptions", "pageSetUpPr", "rowBreaks", "colBreaks"] {
        if let Some(node) = source.node(key).map_err(ExportError::invalid)? {
            projected |= !node.children.is_empty()
                || node
                    .attrs
                    .iter()
                    .any(|(name, value)| name != "xmlns" && value != "0" && value != "false");
        }
        source.nodes.remove(key);
    }
    if let Some(mut setup) = source.node("pageSetup").map_err(ExportError::invalid)? {
        for key in [
            "scale",
            "fitToWidth",
            "fitToHeight",
            "pageOrder",
            "cellComments",
            "errors",
        ] {
            if let Some(value) = setup.attribute_ns("", key) {
                projected |= !matches!(
                    (key, value),
                    ("scale", "100")
                        | ("pageOrder", "downThenOver")
                        | ("cellComments", "none")
                        | ("errors", "displayed")
                );
            }
            setup.remove_attr(key);
        }
        source.nodes.insert("pageSetup".into(), setup.render());
    }
    for key in [
        office_io_common::sheet_print::PRINT_AREA,
        office_io_common::sheet_print::PRINT_TITLES,
    ] {
        projected |= source.defined_names.remove(key).is_some();
    }
    if projected {
        warnings.push(crate::ExportWarning::new("CHART_SHEET_PRINT_SINGLE_PAGE", format!(
            "{name}: native chart sheets print a graphic page; grid pagination remains in the editable print source",
        )));
    }
    source.validate().map_err(ExportError::invalid)
}

pub(super) fn chartsheet_xml(
    sheet: &SheetInput,
    workbook: &WorkbookInput,
    index: usize,
    drawing_rel_id: Option<&str>,
    package: &mut crate::opc::Package,
    windows: &[office_io_common::workbook_views::SheetWindow<'_>],
) -> Result<String, ExportError> {
    let id = drawing_rel_id.ok_or_else(|| {
        ExportError::invalid("CHART_SHEET_INVALID: a native chart sheet requires a drawing")
    })?;
    let properties = super::print::sheet_properties(
        sheet,
        retained_node(sheet, "nativeProperties", "sheetPr")?
            .map(|node| node.render())
            .unwrap_or_default(),
    )?;
    let zoom = (sheet.zoom.unwrap_or(1.0) * 100.0)
        .round()
        .clamp(10.0, 400.0);
    let fit = sheet
        .zoom_to_fit
        .or_else(|| descriptor(sheet)?.get("zoomToFit")?.as_bool())
        .unwrap_or(true);
    let selected = workbook.active_sheet_id.as_deref() == Some(sheet.id.as_str());
    let mut views = retained_node(sheet, "nativeViews", "sheetViews")?
        .unwrap_or_else(|| Element::new(MAIN_NS, "sheetViews"));
    let mut view = views
        .children
        .iter()
        .find(|view| {
            view.is_main("sheetView") && view.attribute_ns("", "workbookViewId") == Some("0")
        })
        .cloned()
        .unwrap_or_else(|| Element::new(MAIN_NS, "sheetView"));
    view.set_attr("workbookViewId", "0");
    view.set_attr("zoomScale", zoom.to_string());
    view.set_attr("zoomToFit", u8::from(fit).to_string());
    view.set_attr("tabSelected", u8::from(selected).to_string());
    let mut window_views = vec![view];
    window_views.extend(
        office_io_common::workbook_views::secondary_sheet_views(
            windows,
            Some(&views.render()),
            &sheet.id,
            true,
        )
        .map_err(ExportError::invalid_snapshot)?,
    );
    views.replace_children(|node| node.is_main("sheetView"), window_views);
    let protection = retained_node(sheet, "nativeProtection", "sheetProtection")?
        .map(|node| node.render())
        .unwrap_or_default();
    let content = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\
         <chartsheet xmlns=\"{MAIN_NS}\" xmlns:r=\"{REL_NS}\">{properties}\
         {}{protection}{}\
         <drawing r:id=\"{}\"/>{}</chartsheet>",
        views.render(),
        super::print::worksheet_xml(sheet),
        crate::xml::escape(id),
        super::print::worksheet_legacy_xml(sheet),
    );
    let generated = native_xml::parse(&content).map_err(ExportError::invalid)?;
    let Some(source) = descriptor(sheet).and_then(|source| source.get("nativeExtras")) else {
        return Ok(content);
    };
    let source: NativeExtras = serde_json::from_value(source.clone())
        .map_err(|error| ExportError::invalid(format!("CHART_SHEET_SOURCE_INVALID: {error}")))?;
    let mut extras = native_xml::parse(&source.xml).map_err(ExportError::invalid)?;
    if source.version != 1
        || !extras.is_main("chartsheet")
        || extras.namespace.is_empty()
        || extras.children.iter().any(|node| {
            [
                "sheetPr",
                "sheetViews",
                "sheetProtection",
                "pageMargins",
                "pageSetup",
                "headerFooter",
                "drawing",
                "legacyDrawingHF",
                "drawingHF",
                "picture",
                "sheetData",
                "mergeCells",
                "autoFilter",
                "dataValidations",
                "conditionalFormatting",
                "tableParts",
                "pivotTableParts",
            ]
            .iter()
            .any(|name| node.is_main(name))
        })
    {
        return Err(ExportError::invalid(
            "CHART_SHEET_SOURCE_INVALID: extras cannot replace editable host fields",
        ));
    }
    let references = office_io_common::document_drawing_package::references(&extras);
    if references.iter().any(|id| {
        !source
            .package
            .relationships
            .iter()
            .any(|relation| &relation.id == id)
    }) {
        return Err(ExportError::invalid(
            "CHART_SHEET_SOURCE_INVALID: retained node has an unbound resource",
        ));
    }
    office_io_common::sheet_print::normalize_namespace(&mut extras);
    package.materialize_drawing_dependencies(
        &part_path(sheet, index),
        &mut extras,
        &source.package,
        &format!("xl/chartsheets/source{}", index + 1),
        &format!("rIdChartSheet{}", index + 1),
    )?;
    for node in generated.children {
        extras.push(node);
    }
    extras.order_children(&[
        "sheetPr",
        "sheetViews",
        "sheetProtection",
        "customSheetViews",
        "pageMargins",
        "pageSetup",
        "headerFooter",
        "drawing",
        "legacyDrawing",
        "legacyDrawingHF",
        "drawingHF",
        "picture",
        "webPublishItems",
        "extLst",
    ]);
    Ok(format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>{}",
        extras.render()
    ))
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct NativeExtras {
    version: u32,
    xml: String,
    package: office_io_common::document_drawing_package::Package,
}

pub(super) fn insert_background(content: String, picture: &str) -> Result<String, ExportError> {
    let mut root = native_xml::parse(&content).map_err(ExportError::invalid)?;
    // The shared image writer returns an owner-relative fragment whose r:id
    // inherits the sheet relationship namespace. Parse it in that same scope.
    let fragment =
        format!("<chartsheet xmlns=\"{MAIN_NS}\" xmlns:r=\"{REL_NS}\">{picture}</chartsheet>");
    let picture = native_xml::parse(&fragment)
        .map_err(ExportError::invalid)?
        .children
        .into_iter()
        .next()
        .ok_or_else(|| {
            ExportError::invalid("CHART_SHEET_INVALID: background picture is missing")
        })?;
    root.insert_before(
        |node| node.is_main("webPublishItems") || node.is_main("extLst"),
        picture,
    );
    Ok(format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>{}",
        root.render()
    ))
}

fn retained_node(
    sheet: &SheetInput,
    key: &str,
    name: &str,
) -> Result<Option<Element>, ExportError> {
    let Some(value) = descriptor(sheet).and_then(|source| source.get(key)) else {
        return Ok(None);
    };
    let text = value.as_str().ok_or_else(|| {
        ExportError::invalid(
            "CHART_SHEET_INVALID: retained native chart-sheet nodes must be XML strings",
        )
    })?;
    let mut node = native_xml::parse(text).map_err(ExportError::invalid)?;
    if !node.is_main(name) || node.namespace.is_empty() {
        return Err(ExportError::invalid(
            "CHART_SHEET_INVALID: retained native node has an invalid root",
        ));
    }
    office_io_common::sheet_print::normalize_namespace(&mut node);
    Ok(Some(node))
}
