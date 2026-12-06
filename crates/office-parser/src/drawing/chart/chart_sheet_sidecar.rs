//! Restore real chart-sheet hosts before attaching drawings and print resources.

use std::collections::BTreeMap;
use std::io::Cursor;

use office_io_common::conditional_format_xml::{self as xml, Element};
use serde_json::json;
use zip::ZipArchive;

use crate::model::{ChartSheetPayload, SheetPayload};
use crate::{sheet_chart_source, xlsx_parts};

fn invalid(message: &str) -> String {
    format!("CHART_SHEET_INVALID: {message}")
}

fn child<'a>(root: &'a Element, name: &str) -> Result<Option<&'a Element>, String> {
    let mut nodes = root.children.iter().filter(|node| node.is_main(name));
    let node = nodes.next();
    if nodes.next().is_some() {
        return Err(invalid("duplicate chart-sheet property"));
    }
    Ok(node)
}

fn boolean(value: Option<&str>, default: bool) -> Result<bool, String> {
    match value {
        None => Ok(default),
        Some("1" | "true") => Ok(true),
        Some("0" | "false") => Ok(false),
        _ => Err(invalid("invalid native boolean")),
    }
}

pub(crate) fn restore(
    bytes: &[u8],
    sheets: &mut Vec<SheetPayload>,
) -> Result<Option<usize>, String> {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).map_err(|error| error.to_string())?;
    let parts = xlsx_parts::workbook_parts(&mut archive)?;
    if parts.chart_sheets.is_empty() {
        return Ok(None);
    }
    let types = crate::sheet_shapes::content_types(&mut archive)?;
    for part in &parts.chart_sheets {
        let content_type = types
            .1
            .get(&part.path.to_ascii_lowercase())
            .or_else(|| types.0.get("xml"))
            .map(String::as_str);
        if content_type
            != Some("application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml")
        {
            return Err(invalid(
                "chart-sheet relationship has an invalid content type",
            ));
        }
        let root = xml::parse(&xlsx_parts::required_xml_part(&mut archive, &part.path)?)?;
        if !root.is_main("chartsheet") || root.namespace.is_empty() {
            return Err(invalid("invalid native chartsheet root"));
        }
        if root.children.iter().any(|node| {
            [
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
        }) {
            return Err(invalid(
                "a chart-sheet host cannot contain worksheet grid data",
            ));
        }
        let owner = sheet_chart_source::drawing_path(&mut archive, &part.path)?
            .ok_or_else(|| invalid("native chart sheet has no drawing"))?;
        let drawing = xml::parse(&xlsx_parts::required_xml_part(&mut archive, &owner)?)?;
        if sheet_chart_source::chart_references(&drawing)?.is_empty() {
            return Err(invalid("native chart sheet has no primary chart"));
        }
        let index = match sheets.iter().position(|sheet| sheet.name == part.name) {
            Some(index) => index,
            None => {
                sheets.push(SheetPayload {
                    name: part.name.clone(),
                    axis_unit: "cssPixel".into(),
                    source_axis_dimensions: json!({}),
                    style_fidelity: "full".into(),
                    ..Default::default()
                });
                sheets.len() - 1
            }
        };
        let sheet = &mut sheets[index];
        if !sheet.cells.is_empty() {
            return Err(invalid("a chart-sheet host contains grid data"));
        }
        sheet.is_worksheet = false;
        sheet.visible = part.visible.to_ascii_lowercase();
        sheet.gridlines = Some(false);
        let properties = child(&root, "sheetPr")?;
        if let Some(color) = properties
            .map(|properties| child(properties, "tabColor"))
            .transpose()?
            .flatten()
        {
            sheet.native_tab_color = Some(json!(color.attrs));
            sheet.tab_color = color.attribute_ns("", "rgb").and_then(|argb| {
                office_io_common::sparkline_io::argb(argb)
                    .map(|(rgb, _)| format!("#{:02X}{:02X}{:02X}", rgb[0], rgb[1], rgb[2]))
            });
        }
        let views = child(&root, "sheetViews")?;
        let protection = child(&root, "sheetProtection")?;
        let protected_content = boolean(
            protection.and_then(|node| node.attribute_ns("", "content")),
            false,
        )?;
        let protected_objects = boolean(
            protection.and_then(|node| node.attribute_ns("", "objects")),
            false,
        )?;
        let protected = protected_content || protected_objects;
        // Reuse the native drawing dependency owner for custom views, legacy
        // VML, web-publish settings and extensions. This keeps opaque bytes and
        // typed relationships together instead of retaining detached XML IDs.
        let mut extras = root.clone();
        extras.replace_children(
            |node| {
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
                ]
                .iter()
                .any(|name| node.is_main(name))
            },
            Vec::new(),
        );
        let package = crate::sheet_shapes::dependencies(&mut archive, &part.path, &extras, &types)?;
        let view = views.and_then(|views| {
            views.children.iter().find(|view| {
                view.is_main("sheetView") && view.attribute_ns("", "workbookViewId") == Some("0")
            })
        });
        sheet.zoom = view
            .and_then(|view| view.attribute_ns("", "zoomScale"))
            .map(|value| {
                value
                    .parse::<u16>()
                    .ok()
                    .filter(|zoom| (10..=400).contains(zoom))
                    .ok_or_else(|| invalid("invalid native chart-sheet zoom"))
            })
            .transpose()?;
        sheet.chart_sheet = Some(ChartSheetPayload {
            primary_chart_index: 0,
            zoom_to_fit: boolean(
                view.and_then(|view| view.attribute_ns("", "zoomToFit")),
                false,
            )?,
            native_properties: properties.map(Element::render),
            native_protection: protection.map(Element::render),
            native_views: views.map(Element::render),
            native_protected: protected,
            native_extras: Some(
                json!({ "version": 1, "xml": extras.render(), "package": package }),
            ),
        });
    }
    let mut by_name = std::mem::take(sheets)
        .into_iter()
        .map(|sheet| (sheet.name.clone(), sheet))
        .collect::<BTreeMap<_, _>>();
    let mut ordered = parts
        .sheets
        .iter()
        .chain(&parts.chart_sheets)
        .collect::<Vec<_>>();
    ordered.sort_by_key(|part| part.workbook_index);
    for part in ordered {
        if let Some(sheet) = by_name.remove(&part.name) {
            sheets.push(sheet);
        }
    }
    sheets.extend(by_name.into_values());
    let workbook = xml::parse(&xlsx_parts::required_xml_part(
        &mut archive,
        &parts.workbook_path,
    )?)?;
    let active = child(&workbook, "bookViews")?
        .and_then(|views| {
            views
                .children
                .iter()
                .find(|view| view.is_main("workbookView"))
        })
        .and_then(|view| view.attribute_ns("", "activeTab"))
        .map(|index| {
            index
                .parse::<usize>()
                .map_err(|_| invalid("invalid active chart-sheet index"))
        })
        .transpose()?
        .unwrap_or(0);
    let active_name = parts
        .sheets
        .iter()
        .chain(&parts.chart_sheets)
        .find(|part| part.workbook_index == active)
        .map(|part| &part.name);
    Ok(active_name.and_then(|name| sheets.iter().position(|sheet| &sheet.name == name)))
}
