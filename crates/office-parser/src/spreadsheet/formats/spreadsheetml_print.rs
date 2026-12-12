//! Adapt legacy PageSetup and Print from ONLYOFFICE x2t 17bd0351dd86,
//! Worksheets/SheetData.cpp. The Office 2003 XML reference specifies the
//! additional scoped print names, layout fields and page-break coordinates.

use std::collections::BTreeSet;

use office_io_common::conditional_format_xml::{Element, MAIN_NAMESPACE};
use office_io_common::sheet_print::{self, NativePrint};
use serde_json::{Value, json};

use crate::model::WorkbookPayload;
use crate::sheet_print_sidecar;

use super::{Budget, COLUMNS, ROWS, SS, X, entries, flag, formula, names, option};

fn excel_child<'source>(node: &'source Element, name: &str) -> Option<&'source Element> {
    node.children.iter().find(|node| node.is(X, name))
}

fn excel_attr<'source>(node: &'source Element, name: &str) -> Option<&'source str> {
    node.attribute_ns(X, name)
        .or_else(|| node.attribute_ns("", name))
}

pub(super) fn defined_name(name: &str) -> Option<&'static str> {
    if name.eq_ignore_ascii_case("Print_Area") || name.eq_ignore_ascii_case(sheet_print::PRINT_AREA)
    {
        Some(sheet_print::PRINT_AREA)
    } else if name.eq_ignore_ascii_case("Print_Titles")
        || name.eq_ignore_ascii_case(sheet_print::PRINT_TITLES)
    {
        Some(sheet_print::PRINT_TITLES)
    } else {
        None
    }
}

fn store(native: &mut NativePrint, node: Element) {
    if !node.attrs.is_empty() || !node.children.is_empty() {
        native.nodes.insert(node.name.clone(), node.render());
    }
}

fn uint(raw: &str, max: u32) -> Option<u32> {
    raw.trim().parse().ok().filter(|&value| value <= max)
}

fn page_setup(native: &mut NativePrint, options: &Element) {
    let mut properties = Element::new(MAIN_NAMESPACE, "pageSetUpPr");
    let mut setup = Element::new(MAIN_NAMESPACE, "pageSetup");
    let mut print_options = Element::new(MAIN_NAMESPACE, "printOptions");
    if option(options, "FitToPage").is_some_and(flag) {
        properties.set_attr("fitToPage", "1");
    }
    if let Some(page) = excel_child(options, "PageSetup") {
        if let Some(layout) = excel_child(page, "Layout") {
            if let Some(orientation) = excel_attr(layout, "Orientation") {
                match orientation {
                    "Landscape" => setup.set_attr("orientation", "landscape"),
                    "Portrait" => setup.set_attr("orientation", "portrait"),
                    _ => {}
                }
            }
            for (old, new) in [
                ("CenterHorizontal", "horizontalCentered"),
                ("CenterVertical", "verticalCentered"),
            ] {
                if let Some(value) = excel_attr(layout, old) {
                    print_options.set_attr(new, if flag(value) { "1" } else { "0" });
                }
            }
            if let Some(page) = excel_attr(layout, "StartPageNumber")
                .and_then(|value| uint(value, 65_535))
                .filter(|&page| page > 0)
            {
                setup.set_attr("useFirstPageNumber", "1");
                setup.set_attr("firstPageNumber", page.to_string());
            }
        }
        let mut margins = Element::new(MAIN_NAMESPACE, "pageMargins");
        if let Some(source) = excel_child(page, "PageMargins") {
            for (old, new) in [
                ("Top", "top"),
                ("Right", "right"),
                ("Bottom", "bottom"),
                ("Left", "left"),
            ] {
                margin(&mut margins, new, excel_attr(source, old));
            }
        }
        let mut header = Element::new(MAIN_NAMESPACE, "headerFooter");
        for (name, position, node) in [
            ("Header", "header", "oddHeader"),
            ("Footer", "footer", "oddFooter"),
        ] {
            if let Some(source) = excel_child(page, name) {
                margin(&mut margins, position, excel_attr(source, "Margin"));
                if let Some(text) = excel_attr(source, "Data") {
                    let mut child = Element::new(MAIN_NAMESPACE, node);
                    child.set_text(text);
                    header.push(child);
                }
            }
        }
        if !margins.attrs.is_empty() {
            for (key, value) in [
                ("top", "0.75"),
                ("right", "0.7"),
                ("bottom", "0.75"),
                ("left", "0.7"),
                ("header", "0.5"),
                ("footer", "0.5"),
            ] {
                if margins.attribute_ns("", key).is_none() {
                    margins.set_attr(key, value);
                }
            }
        }
        store(native, margins);
        store(native, header);
    }
    if let Some(print) = excel_child(options, "Print") {
        for (old, new, min, max) in [
            ("FitWidth", "fitToWidth", 0, 32_767),
            ("FitHeight", "fitToHeight", 0, 32_767),
            ("Scale", "scale", 10, 400),
            ("PaperSizeIndex", "paperSize", 1, 65_535),
            ("HorizontalResolution", "horizontalDpi", 1, u32::MAX),
            ("VerticalResolution", "verticalDpi", 1, u32::MAX),
            ("NumberOfCopies", "copies", 1, u32::MAX),
        ] {
            if let Some(value) = option(print, old)
                .and_then(|value| uint(value, max))
                .filter(|&value| value >= min)
            {
                setup.set_attr(new, value.to_string());
            }
        }
        for (old, new) in [
            ("BlackAndWhite", "blackAndWhite"),
            ("DraftQuality", "draft"),
        ] {
            if option(print, old).is_some_and(flag) {
                setup.set_attr(new, "1");
            }
        }
        for (old, new) in [("Gridlines", "gridLines"), ("RowColHeadings", "headings")] {
            if option(print, old).is_some_and(flag) {
                print_options.set_attr(new, "1");
            }
        }
        if let Some(value) = option(print, "LeftToRight") {
            setup.set_attr(
                "pageOrder",
                if flag(value) {
                    "overThenDown"
                } else {
                    "downThenOver"
                },
            );
        }
        if let Some(value) = match option(print, "CommentsLayout") {
            Some("InPlace") => Some("asDisplayed"),
            Some("SheetEnd") => Some("atEnd"),
            Some("PrintNone") => Some("none"),
            _ => None,
        } {
            setup.set_attr("cellComments", value);
        }
        if let Some(value) = match option(print, "PrintErrors") {
            Some("NA") => Some("NA"),
            Some("Dash") => Some("dash"),
            Some("Blank") => Some("blank"),
            _ => None,
        } {
            setup.set_attr("errors", value);
        }
    }
    if !properties.attrs.is_empty() && setup.attrs.is_empty() {
        setup.set_attr("fitToWidth", "1");
    }
    store(native, properties);
    store(native, setup);
    store(native, print_options);
}

fn margin(margins: &mut Element, key: &str, raw: Option<&str>) {
    if let Some(value) = raw
        .and_then(|value| value.trim().parse::<f64>().ok())
        .filter(|value| value.is_finite() && *value >= 0.0)
    {
        // Both legacy and modern print parts store physical inches.
        margins.set_attr(key, value.to_string());
    }
}

fn breaks(native: &mut NativePrint, source: &Element) {
    for (group, item, axis, start, end, max_id, max_span, target) in [
        (
            "RowBreaks",
            "RowBreak",
            "Row",
            "ColStart",
            "ColEnd",
            ROWS - 1,
            COLUMNS - 1,
            "rowBreaks",
        ),
        (
            "ColBreaks",
            "ColBreak",
            "Column",
            "RowStart",
            "RowEnd",
            COLUMNS - 1,
            ROWS - 1,
            "colBreaks",
        ),
    ] {
        let Some(container) = excel_child(source, group) else {
            continue;
        };
        let mut node = Element::new(MAIN_NAMESPACE, target);
        for entry in entries(container, X, item) {
            let Some(id) = option(entry, axis)
                .and_then(|value| uint(value, max_id))
                .filter(|&value| value > 0)
            else {
                continue;
            };
            let first = option(entry, start)
                .and_then(|value| uint(value, max_span))
                .unwrap_or(0);
            let last = option(entry, end)
                .and_then(|value| uint(value, max_span))
                .unwrap_or(max_span);
            if first > last {
                continue;
            }
            let mut item = Element::new(MAIN_NAMESPACE, "brk");
            item.set_attr("id", id.to_string());
            item.set_attr("min", first.to_string());
            item.set_attr("max", last.to_string());
            item.set_attr("man", "1");
            node.push(item);
        }
        if !node.children.is_empty() {
            let count = node.children.len().to_string();
            node.set_attr("count", &count);
            node.set_attr("manualBreakCount", count);
            store(native, node);
        }
    }
}

fn source(sheet: &Element) -> NativePrint {
    let mut native = NativePrint::empty();
    if let Some(options) = excel_child(sheet, "WorksheetOptions") {
        page_setup(&mut native, options);
    }
    if let Some(page_breaks) = excel_child(sheet, "PageBreaks") {
        breaks(&mut native, page_breaks);
    }
    for (name, target) in names(sheet) {
        if let Some(reserved) = defined_name(name) {
            native
                .defined_names
                .entry(reserved.into())
                .or_insert_with(|| {
                    formula::to_a1(target, 0, 0)
                        .trim_start_matches('=')
                        .to_owned()
                });
        }
    }
    native
}

pub(super) fn project(
    root: &Element,
    book: &mut WorkbookPayload,
    budget: &mut Budget,
    warnings: &mut BTreeSet<&'static str>,
) -> Result<(), String> {
    let mut settings = sheet_print::normalize(json!({"version": 1, "sheets": {}}))?;
    let mut projections = Vec::new();
    for (index, (node, sheet)) in entries(root, SS, "Worksheet").zip(&book.sheets).enumerate() {
        let native = source(node);
        if native.nodes.is_empty() && native.defined_names.is_empty() {
            continue;
        }
        let source_bytes = native.nodes.values().map(String::len).sum::<usize>()
            + native
                .defined_names
                .values()
                .map(String::len)
                .sum::<usize>();
        budget.charge(source_bytes.saturating_mul(16).saturating_add(8192))?;
        native.validate()?;
        let (settings_for_sheet, unresolved) = sheet_print_sidecar::infer(&native, &sheet.name)?;
        if sheet_print::normalize_layout(&sheet_print::merge(
            &settings["layout"],
            settings_for_sheet.get("layout"),
        ))
        .is_err()
        {
            warnings.insert("SpreadsheetML printing settings with an invalid page layout were retained in the original XML");
            continue;
        }
        let id = format!("spreadsheetml-print-{}", index + 1);
        settings["sheets"][&id] = settings_for_sheet;
        let baseline = sheet_print_sidecar::effective(&settings, &id);
        if !unresolved.is_empty() {
            warnings.insert("Some SpreadsheetML printing options are only represented in the retained native print settings");
        }
        projections.push(json!({
            "id": id, "officeSheetId": index + 1, "sheetName": sheet.name,
            "native": native, "baseline": baseline, "unresolved": unresolved,
        }));
    }
    if projections.is_empty() {
        return Ok(());
    }
    let output = json!({
        "version": 1, "settings": sheet_print::normalize(settings)?,
        "sheets": projections, "retainedAuthors": Vec::<Value>::new(),
    });
    sheet_print::budget(&output, sheet_print::MAX_SETTINGS_BYTES * 2 + 1024 * 1024)?;
    book.print_settings = Some(output);
    Ok(())
}

#[cfg(test)]
mod tests {
    use std::io::{Cursor, Read};

    use serde_json::json;

    #[test]
    fn legacy_print_workbook_reopens_with_native_settings_and_scoped_names() {
        let source = r#"<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"
             xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet" xmlns:x="urn:schemas-microsoft-com:office:excel">
          <Worksheet ss:Name="Print Me">
            <Names>
              <NamedRange ss:Name="Print_Area" ss:RefersTo="='Print Me'!R2C2:R10C4" />
              <NamedRange ss:Name="Print_Titles" ss:RefersTo="='Print Me'!R1:R2,'Print Me'!C1:C3" />
              <NamedRange ss:Name="Retained" ss:RefersTo="='Print Me'!R2C2" />
            </Names>
            <Table><Row><Cell><Data ss:Type="Number">10</Data></Cell></Row></Table>
            <x:WorksheetOptions>
              <x:PageSetup>
                <x:Layout x:Orientation="Landscape" x:CenterHorizontal="1" x:StartPageNumber="5" />
                <x:Header x:Margin="0.25" x:Data="&amp;LPrint Me&amp;CPage &amp;P" />
                <x:Footer x:Margin="0.35" x:Data="&amp;R&amp;N" />
                <x:PageMargins x:Top="0.5" x:Bottom="0.5" x:Left="0.25" x:Right="0.75" />
              </x:PageSetup>
              <x:FitToPage />
              <x:Print><x:FitWidth>1</x:FitWidth><x:FitHeight>0</x:FitHeight><x:PaperSizeIndex>5</x:PaperSizeIndex>
                <x:PrintErrors>Dash</x:PrintErrors><x:BlackAndWhite/><x:DraftQuality/>
                <x:LeftToRight/><x:HorizontalResolution>600</x:HorizontalResolution><x:Gridlines/><x:RowColHeadings/></x:Print>
            </x:WorksheetOptions>
            <x:PageBreaks>
              <x:RowBreaks><x:RowBreak><x:Row>8</x:Row><x:ColStart>1</x:ColStart><x:ColEnd>5</x:ColEnd></x:RowBreak></x:RowBreaks>
              <x:ColBreaks><x:ColBreak><x:Column>2</x:Column></x:ColBreak></x:ColBreaks>
            </x:PageBreaks>
          </Worksheet>
        </Workbook>"#;
        let imported = crate::parser::parse_excel_bytes(source.as_bytes(), "legacy-print.xml")
            .expect("legacy workbook with print settings opens");
        let imported = serde_json::to_value(imported).expect("serialize the workbook DTO");
        let document = &imported["payload"]["data"];
        let projection = &document["printSettings"];
        let entry = &projection["sheets"][0];
        let id = entry["id"].as_str().expect("derived print sheet key");
        let settings = &projection["settings"]["sheets"][id];
        assert_eq!(settings["layout"]["paperSize"], "Legal");
        assert_eq!(settings["layout"]["direction"], "Landscape");
        assert_eq!(settings["layout"]["scale"], "FitWidth");
        assert_eq!(settings["layout"]["pageOrder"], "overThenDown");
        assert_eq!(
            settings["layout"]["marginCustom"]["left"].as_f64(),
            Some(24.0)
        );
        assert_eq!(settings["render"]["hAlign"], "Middle");
        assert_eq!(settings["render"]["gridlines"], true);
        assert_eq!(settings["render"]["rowColumnHeadings"], true);
        assert_eq!(
            settings["render"]["headerFooterSetting"]["topCenter"],
            "Page @Page"
        );
        assert_eq!(
            settings["render"]["headerFooterSetting"]["bottomRight"],
            "@TotalPage"
        );
        assert_eq!(settings["blackAndWhite"], true);
        assert_eq!(settings["draft"], true);
        assert_eq!(settings["printErrors"], "dash", "preserve legacy error substitution");
        assert_eq!(settings["firstPageNumber"].as_f64(), Some(5.0));
        assert_eq!(
            settings["printAreas"],
            json!([{"startRow":1,"startCol":1,"endRow":9,"endCol":3}])
        );
        assert_eq!(settings["repeatRows"], json!({"start":0,"end":1}));
        assert_eq!(settings["repeatColumns"], json!({"start":0,"end":2}));
        assert_eq!(settings["rowBreaks"], json!([8]));
        assert_eq!(settings["columnBreaks"], json!([2]));
        assert_eq!(
            entry["unresolved"],
            json!(["SHEET_PRINT_NATIVE_PARTIAL_BREAK"])
        );
        assert_eq!(
            document["localDefinedNames"][0]["name"], "Retained",
            "reserved print names belong only to the print adapter"
        );

        let snapshot = json!({
            "kind": "workbook", "name": "Legacy", "printSettings": projection["settings"],
            "sheets": [{
                "id": id, "name": "Print Me", "cells": {"A1":{"value":10}},
                "metadata": { "printOfficeSource": entry },
            }]
        });
        let (xlsx, _) = office_writer::export_xlsx_bytes(&snapshot.to_string())
            .expect("save as native XLSX print settings");
        let mut archive = zip::ZipArchive::new(Cursor::new(&xlsx)).expect("XLSX package");
        let mut xml = String::new();
        archive
            .by_name("xl/worksheets/sheet1.xml")
            .expect("worksheet")
            .read_to_string(&mut xml)
            .expect("read worksheet XML");
        assert!(
            xml.contains(r#"horizontalDpi="600""#)
                && xml.contains(r#"<brk id="8" man="1" max="5" min="1"/>"#)
                && xml.contains("<oddHeader>&amp;LPrint Me&amp;CPage &amp;P</oddHeader>"),
            "unmodified partial break, printer DPI and header fields remain native: {xml}"
        );
        let reopened =
            crate::parser::parse_excel_bytes(&xlsx, "converted.xlsx").expect("reopen native XLSX");
        let reopened = serde_json::to_value(reopened).expect("serialize converted workbook");
        let result = &reopened["payload"]["data"]["printSettings"];
        assert_eq!(result["settings"]["sheets"][id], *settings);
        assert_eq!(
            result["sheets"][0]["native"]["definedNames"],
            entry["native"]["definedNames"]
        );
    }
}
