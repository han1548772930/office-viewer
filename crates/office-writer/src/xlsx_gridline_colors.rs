//! Resolve the native worksheet colorId against the workbook's indexed palette.

use office_io_common::conditional_format_color::DEFAULT_INDEXED_RGB;
use office_io_common::{chart_color, sparkline_io};

use super::WorkbookInput;
use crate::{ExportError, ExportWarning, opc::Package};

pub(super) const PENDING_VIEW: &str =
    "<sheetViews><sheetView workbookViewId=\"0\" defaultGridColor=\"0\" colorId=\"00\"";

pub(super) fn project(
    workbook: &WorkbookInput,
    package: &mut Package,
    styles: &str,
    mut palette: Option<Vec<String>>,
    warnings: &mut Vec<ExportWarning>,
) -> Result<Option<Vec<String>>, ExportError> {
    let overrides = workbook
        .sheets
        .iter()
        .enumerate()
        .filter(|(_, sheet)| !super::chart_sheets::is_chart_sheet(sheet))
        .filter_map(|(index, sheet)| {
            sheet
                .gridlines_color
                .as_deref()
                .map(|color| (index, &sheet.name, color))
        });
    let mut overrides = overrides.peekable();
    if overrides.peek().is_none() {
        return Ok(palette);
    }

    let mut reserved = [false; DEFAULT_INDEXED_RGB.len()];
    // 0..8 are the standard basic colors. Keep them even if unused in this file.
    reserved[..8].fill(true);
    reserve_indexed_references(styles, &mut reserved);
    for (_, content_type, xml) in package.xml_parts() {
        if content_type.contains("spreadsheetml") {
            let xml = std::str::from_utf8(xml)
                .map_err(|error| ExportError::invalid(error.to_string()))?;
            reserve_indexed_references(xml, &mut reserved);
        }
    }

    for (index, name, color) in overrides {
        let (rgb, alpha) = chart_color::rgba(color).map_err(|_| {
            ExportError::invalid(format!("WORKSHEET_GRIDLINE_COLOR_INVALID: {name}: {color}"))
        })?;
        // Excel draws gridlines using an opaque palette index. Blend supported
        // RGBA input on the standard white worksheet and report the projection.
        let rgb = if alpha < 1.0 {
            warnings.push(ExportWarning::new(
                "WORKSHEET_GRIDLINE_ALPHA_PROJECTED",
                format!("{name}: Excel gridline color has no alpha; projected on white."),
            ));
            rgb.map(|channel| (255.0 + (f64::from(channel) - 255.0) * alpha).round() as u8)
        } else {
            rgb
        };
        let id = assign_index(&mut palette, &mut reserved, rgb).ok_or_else(|| {
            ExportError::invalid(format!("WORKSHEET_GRIDLINE_PALETTE_FULL: {name}"))
        })?;
        let replacement = format!(
            "<sheetViews><sheetView workbookViewId=\"0\" defaultGridColor=\"0\" colorId=\"{id:02}\""
        );
        let path = format!("xl/worksheets/sheet{}.xml", index + 1);
        package.replace_xml_marker(&path, PENDING_VIEW, &replacement)?;
    }
    Ok(palette)
}

fn indexed_rgb(palette: Option<&[String]>, index: usize) -> Option<[u8; 3]> {
    let argb = palette
        .and_then(|entries| entries.get(index))
        .map_or(DEFAULT_INDEXED_RGB[index], String::as_str);
    sparkline_io::argb(argb).map(|(rgb, _)| rgb)
}

fn assign_index(
    palette: &mut Option<Vec<String>>,
    reserved: &mut [bool; DEFAULT_INDEXED_RGB.len()],
    rgb: [u8; 3],
) -> Option<usize> {
    if let Some(index) =
        (0..reserved.len()).find(|&index| indexed_rgb(palette.as_deref(), index) == Some(rgb))
    {
        reserved[index] = true;
        return Some(index);
    }
    let index = reserved.iter().rposition(|used| !used)?;
    reserved[index] = true;
    let palette = palette.get_or_insert_with(Vec::new);
    if palette.len() <= index {
        for fallback in &DEFAULT_INDEXED_RGB[palette.len()..=index] {
            palette.push(format!("FF{fallback}"));
        }
    }
    let [r, g, b] = rgb;
    palette[index] = format!("FF{r:02X}{g:02X}{b:02X}");
    Some(index)
}

fn reserve_indexed_references(xml: &str, reserved: &mut [bool; DEFAULT_INDEXED_RGB.len()]) {
    // Writer-generated/canonicalized SpreadsheetML emits unqualified indexed
    // attributes with space separation and quoted numeric values. Search text
    // without deserializing the (potentially very large) worksheet again.
    for (start, _) in xml.match_indices(" indexed=") {
        let Some(quoted) = xml.get(start + " indexed=".len()..) else {
            continue;
        };
        let Some(quote) = quoted.chars().next().filter(|ch| matches!(ch, '\'' | '"')) else {
            continue;
        };
        let Some((value, _)) = quoted[1..].split_once(quote) else {
            continue;
        };
        if let Some(slot) = value
            .parse::<usize>()
            .ok()
            .and_then(|index| reserved.get_mut(index))
        {
            *slot = true;
        }
    }
}
