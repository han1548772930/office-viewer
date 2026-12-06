//! Stream native worksheet protection without allocating the cell data tree.
use std::io::{BufReader, Cursor, Read};

use office_io_common::conditional_format_xml::{self as xml, XmlSelectionLimits};
use office_io_common::sheet_editable_ranges;
use office_io_common::sheet_native_protection::SheetProtection;
use office_io_common::workbook_native_protection::WorkbookProtection;
use zip::ZipArchive;

use crate::model::SheetPayload;
use crate::xlsx_parts;

pub(crate) fn workbook(bytes: &[u8]) -> Result<Option<WorkbookProtection>, String> {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).map_err(|error| error.to_string())?;
    let path = xlsx_parts::workbook_parts(&mut archive)?.workbook_path;
    let text = xlsx_parts::required_xml_part(&mut archive, &path)?;
    let selected =
        xml::extract(
            Cursor::new(text),
            XmlSelectionLimits {
                fragment_bytes: 64 * 1024,
                fragment_elements: 64,
                total_bytes: 64 * 1024,
                total_elements: 64,
                ..Default::default()
            },
            |path, node| {
                Ok(path.len() == 2
                    && path[0].is_main("workbook")
                    && node.is_main("workbookProtection"))
            },
        )?;
    if selected.fragments.len() > 1 {
        return Err("WORKBOOK_PROTECTION_INVALID: duplicate protection element".into());
    }
    selected
        .fragments
        .first()
        .map(|node| WorkbookProtection::from_xml(&node.render()))
        .transpose()
}

pub(crate) fn workbook_views(
    bytes: &[u8],
    sheets: &[SheetPayload],
) -> Result<Option<office_io_common::workbook_views::WorkbookViews>, String> {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).map_err(|error| error.to_string())?;
    let path = xlsx_parts::workbook_parts(&mut archive)?.workbook_path;
    let text = xlsx_parts::required_xml_part(&mut archive, &path)?;
    let selected = xml::extract(
        Cursor::new(text),
        XmlSelectionLimits {
            fragment_bytes: 256 * 1024,
            fragment_elements: 4096,
            total_bytes: 256 * 1024,
            total_elements: 4096,
            ..Default::default()
        },
        |path, node| {
            Ok(path.len() == 2 && path[0].is_main("workbook") && node.is_main("bookViews"))
        },
    )?;
    if selected.fragments.len() > 1 {
        return Err("WORKBOOK_VIEWS_INVALID: duplicate bookViews element".into());
    }
    selected
        .fragments
        .first()
        .map(|node| {
            office_io_common::workbook_views::WorkbookViews::from_xml(
                node.render(),
                sheets.iter().map(|sheet| sheet.name.clone()).collect(),
            )
        })
        .transpose()
}

pub(crate) fn restore(bytes: &[u8], sheets: &mut [SheetPayload]) -> Result<(), String> {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).map_err(|error| error.to_string())?;
    for part in xlsx_parts::worksheet_parts(&mut archive)? {
        let Some(sheet) = sheets.iter_mut().find(|sheet| sheet.name == part.name) else {
            continue;
        };
        let entry = archive
            .by_name(&part.path)
            .map_err(|error| error.to_string())?;
        if entry.size() > 512 * 1024 * 1024 {
            return Err("SHEET_PROTECTION_LIMIT: worksheet part exceeds budget".into());
        }
        let selected = xml::extract(
            BufReader::new(entry.take(512 * 1024 * 1024 + 1)),
            XmlSelectionLimits {
                fragment_bytes: 4 * 1024 * 1024,
                fragment_elements: 72 * 1024,
                total_bytes: 4 * 1024 * 1024 + 320 * 1024,
                total_elements: 72 * 1024 + 4160,
                ..Default::default()
            },
            |path, node| {
                Ok((path.len() == 2
                    && path[0].is_main("worksheet")
                    && (node.is_main("sheetProtection")
                        || node.is_main("protectedRanges")
                        || node.is_main("sheetViews")))
                    || (path.len() == 3
                        && path[0].is_main("worksheet")
                        && path[1].is_main("extLst")
                        && node.is_main("ext")
                        && node.attribute_ns("", "uri").is_some_and(|uri| {
                            uri.eq_ignore_ascii_case(sheet_editable_ranges::EXTENSION_URI)
                        })))
            },
        )?;
        let (mut protection, mut ranges, mut extension, mut views) = (None, None, None, None);
        for node in &selected.fragments {
            let slot = if node.is_main("sheetProtection") {
                &mut protection
            } else if node.is_main("protectedRanges") {
                &mut ranges
            } else if node.is_main("sheetViews") {
                &mut views
            } else {
                &mut extension
            };
            if slot.replace(node).is_some() {
                return Err("SHEET_PROTECTION_INVALID: duplicate protection element".into());
            }
        }
        if let Some(node) = protection {
            sheet.native_protection = Some(SheetProtection::from_xml(&node.render())?);
        }
        sheet.native_editable_ranges = sheet_editable_ranges::read(ranges, extension)?;
        if let Some(views) = views {
            retain_secondary_views(sheet, views)?;
        }
    }
    Ok(())
}

fn retain_secondary_views(sheet: &mut SheetPayload, views: &xml::Element) -> Result<(), String> {
    let mut indices = std::collections::BTreeSet::new();
    for view in views
        .children
        .iter()
        .filter(|node| node.is_main("sheetView"))
    {
        let index = view
            .attribute_ns("", "workbookViewId")
            .unwrap_or("0")
            .parse::<u32>()
            .map_err(|_| "WORKSHEET_VIEWS_INVALID: invalid workbook view index")?;
        if index > 255 || !indices.insert(index) {
            return Err("WORKSHEET_VIEWS_INVALID: duplicate or out-of-range view".into());
        }
    }
    if !indices.iter().any(|index| *index != 0) {
        return Ok(());
    }
    if views.rendered_size() > 256 * 1024 {
        return Err("WORKSHEET_VIEWS_LIMIT: retained views exceed the source budget".into());
    }
    sheet.source_axis_dimensions["nativeSheetViews"] = serde_json::Value::String(views.render());
    Ok(())
}
