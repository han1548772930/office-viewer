//! Excel 2003 XML workbook projection, adapted from ONLYOFFICE XlsxFlat and
//! Worksheets/SheetData (Ascensio System SIA; source and AGPL notices in
//! third_party/onlyoffice-xml-data). Generic XML data remains a separate path.

use std::cmp::Reverse;
use std::collections::{BTreeMap, BTreeSet, BinaryHeap};

use office_io_common::conditional_format_xml::{self as xml, Content, Element};
use office_io_common::excel_date;
use office_io_common::sheet_cell_notes::{self as notes, CellNote};
use office_io_common::sheet_native_protection::SheetProtection;
use office_io_common::workbook_native_protection::WorkbookProtection;
use serde_json::{Value, json};

use crate::model::{
    AxisSpanPayload, CellPayload, DefinedNamePayload, DimensionPayload, FontPayload,
    FreezePanePayload, LocalDefinedNamePayload, NativeCellFormulaPayload, RangePayload,
    RichTextRunPayload, SheetPayload, WorkbookPayload, WorkbookPropertiesPayload,
};

#[path = "spreadsheetml_formula.rs"]
mod formula;
#[path = "spreadsheetml_pivot.rs"]
mod pivot;
#[path = "spreadsheetml_print.rs"]
mod print;
#[path = "spreadsheetml_query.rs"]
mod query;
#[path = "spreadsheetml_rules.rs"]
mod rules;
#[path = "spreadsheetml_style.rs"]
mod style;

pub(super) use office_io_common::sheet_xml_data::SPREADSHEETML_NAMESPACE as SS;
const X: &str = "urn:schemas-microsoft-com:office:excel";
const O: &str = "urn:schemas-microsoft-com:office:office";
const HTML: &str = "http://www.w3.org/TR/REC-html40";
const ROWS: u32 = 1_048_576;
const COLUMNS: u32 = 16_384;

pub(super) fn attr<'a>(node: &'a Element, name: &str) -> Option<&'a str> {
    node.attribute_ns(SS, name)
        .or_else(|| node.attribute_ns("", name))
}

fn entries<'a>(
    node: &'a Element,
    namespace: &'a str,
    name: &'a str,
) -> impl Iterator<Item = &'a Element> {
    node.children
        .iter()
        .filter(move |item| item.is(namespace, name))
}

pub(super) fn child<'a>(node: &'a Element, name: &str) -> Option<&'a Element> {
    node.children.iter().find(|item| item.is(SS, name))
}

pub(super) fn flag(value: &str) -> bool {
    matches!(
        value.trim().to_ascii_lowercase().as_str(),
        "" | "1" | "true"
    )
}

fn option<'a>(node: &'a Element, name: &str) -> Option<&'a str> {
    node.children
        .iter()
        .find(|item| item.is(X, name))
        .map(|item| item.text.trim())
}

fn quantity(value: Option<&str>, fallback: u32, max: u32) -> Result<u32, String> {
    value.map_or(Ok(fallback), |raw| {
        raw.parse::<u32>()
            .ok()
            .filter(|v| *v <= max)
            .ok_or_else(|| "SpreadsheetML axis position or extent is outside the grid".into())
    })
}

fn position(value: Option<&str>, origin: u32, next: u32, max: u32) -> Result<u32, String> {
    let coordinate = if value.is_some() {
        quantity(value, 0, max)?
            .checked_sub(1)
            .and_then(|relative| origin.checked_add(relative))
    } else {
        Some(next)
    };
    coordinate
        .filter(|v| *v >= next && *v < max)
        .ok_or_else(|| "SpreadsheetML axis indices are not ordered or outside the grid".into())
}

fn points(value: Option<&str>) -> Option<f64> {
    value?
        .parse::<f64>()
        .ok()
        .filter(|value| value.is_finite() && (0.0..=750_000.0).contains(value))
        .map(|value| value * (96.0 / 72.0))
}

fn span<T>(start: u32, end: u32, value: T) -> AxisSpanPayload<T> {
    AxisSpanPayload { start, end, value }
}

struct Budget(usize);

impl Budget {
    fn charge(&mut self, amount: usize) -> Result<(), String> {
        self.0 = self
            .0
            .checked_sub(amount)
            .ok_or("XML_DATA_MEMORY_LIMIT: SpreadsheetML projection exceeds the task budget")?;
        Ok(())
    }
}

#[derive(Default)]
struct Merges {
    by_column: BTreeMap<u32, (u32, u32)>,
    ends: BinaryHeap<Reverse<(u32, u32)>>,
}

impl Merges {
    fn begin_row(&mut self, row: u32) {
        while let Some(&Reverse((end, col))) = self.ends.peek() {
            if end >= row {
                break;
            }
            self.ends.pop();
            self.by_column.remove(&col);
        }
    }

    fn insert(&mut self, col: u32, end: u32, row_end: u32) -> Result<(), String> {
        if self
            .by_column
            .range(..=end)
            .next_back()
            .is_some_and(|(_, (other_end, _))| *other_end >= col)
        {
            return Err("Overlapping SpreadsheetML merged cells".into());
        }
        self.by_column.insert(col, (end, row_end));
        self.ends.push(Reverse((row_end, col)));
        Ok(())
    }
}

fn views(sheet: &mut SheetPayload, options: Option<&Element>) -> Result<(), String> {
    let Some(options) = options else {
        return Ok(());
    };
    sheet.visible = match option(options, "Visible") {
        Some("SheetHidden") => "hidden",
        Some("SheetVeryHidden") => "veryHidden",
        _ => "visible",
    }
    .into();
    sheet.gridlines = Some(!option(options, "DoNotDisplayGridlines").is_some_and(flag));
    sheet.show_headers = Some(!option(options, "DoNotDisplayHeadings").is_some_and(flag));
    sheet.zoom = option(options, "Zoom")
        .and_then(|value| value.parse::<u16>().ok())
        .filter(|zoom| (10..=400).contains(zoom));
    if option(options, "FreezePanes").is_some_and(flag) {
        let rows = quantity(option(options, "SplitHorizontal"), 0, ROWS - 1)?;
        let cols = quantity(option(options, "SplitVertical"), 0, COLUMNS - 1)?;
        if rows > 0 || cols > 0 {
            let first_row = quantity(option(options, "TopRowVisible"), 0, ROWS - 1 - rows)?;
            let first_column =
                quantity(option(options, "LeftColumnVisible"), 0, COLUMNS - 1 - cols)?;
            sheet.freeze_panes = Some(FreezePanePayload {
                rows,
                columns: cols as u16,
                first_row: (rows > 0 && first_row > 0).then_some(first_row),
                first_column: (cols > 0 && first_column > 0).then_some(first_column as u16),
            });
        }
    }
    let mut protection = Element::new(xml::MAIN_NAMESPACE, "sheetProtection");
    for (legacy, current) in [
        ("ProtectContents", "sheet"),
        ("ProtectObjects", "objects"),
        ("ProtectScenarios", "scenarios"),
    ] {
        if let Some(value) = option(options, legacy) {
            protection.set_attr(current, if flag(value) { "1" } else { "0" });
        }
    }
    match option(options, "EnableSelection") {
        Some("NoSelection") => {
            protection.set_attr("selectLockedCells", "1");
            protection.set_attr("selectUnlockedCells", "1");
        }
        Some("UnlockedCells") => protection.set_attr("selectLockedCells", "1"),
        _ => {}
    }
    if !protection.attrs.is_empty() {
        sheet.native_protection = Some(SheetProtection::from_xml(&protection.render())?);
    }
    Ok(())
}

fn collect_rich(
    node: &Element,
    inherited: &FontPayload,
    runs: &mut Vec<RichTextRunPayload>,
    text: &mut String,
    budget: &mut Budget,
) -> Result<(), String> {
    let html = node.namespace == HTML;
    let mut font = inherited.clone();
    if html {
        if node.name.eq_ignore_ascii_case("b") {
            font.bold = true;
        }
        if node.name.eq_ignore_ascii_case("i") {
            font.italic = true;
        }
        if node.name.eq_ignore_ascii_case("u") {
            font.underline = true;
        }
        if node.name.eq_ignore_ascii_case("s") || node.name.eq_ignore_ascii_case("strike") {
            font.strikethrough = true;
        }
        if node.name.eq_ignore_ascii_case("sup") {
            font.script = Some("superscript".into());
        }
        if node.name.eq_ignore_ascii_case("sub") {
            font.script = Some("subscript".into());
        }
        if node.name.eq_ignore_ascii_case("font") {
            if let Some(face) = node.attribute_ns("", "Face") {
                font.name = Some(face.into());
            }
            if let Some(size) = node
                .attribute_ns("", "Size")
                .and_then(|v| v.parse::<u16>().ok())
                .filter(|v| *v > 0)
            {
                font.size_pt = Some(size);
            }
            if let Some(color) = node
                .attribute_ns("", "Color")
                .filter(|v| style::css_color(v))
            {
                font.color = Some(color.into());
            }
        }
    }
    let append = |value: &str,
                  runs: &mut Vec<RichTextRunPayload>,
                  text: &mut String,
                  budget: &mut Budget| {
        if !value.is_empty() {
            budget.charge(
                512 + font.name.as_ref().map_or(0, |name| name.len() * 6) + value.len() * 6,
            )?;
            text.push_str(value);
            runs.push(RichTextRunPayload {
                text: value.into(),
                font: font.clone(),
                hyperlink: None,
                hyperlink_id: None,
                hyperlink_tooltip: None,
            });
        }
        Ok::<(), String>(())
    };
    if html && node.name.eq_ignore_ascii_case("br") {
        append("\n", runs, text, budget)?;
    }
    for part in &node.content {
        match part {
            Content::Text(value) => append(value, runs, text, budget)?,
            Content::Child(index) => {
                if let Some(child) = node.children.get(*index) {
                    collect_rich(child, &font, runs, text, budget)?;
                }
            }
            _ => {}
        }
    }
    Ok(())
}

fn data_value(
    data: &Element,
    date1904: bool,
    cell: &mut CellPayload,
    budget: &mut Budget,
) -> Result<(), String> {
    let text = data.text.trim();
    let invalid = || {
        format!(
            "Invalid SpreadsheetML value at R{}C{}",
            cell.row + 1,
            cell.col + 1
        )
    };
    let (kind, value, display) = match attr(data, "Type").unwrap_or("String") {
        "String" => {
            let content = if data.children.is_empty() {
                data.text.clone()
            } else {
                let mut text = String::new();
                collect_rich(
                    data,
                    &FontPayload::default(),
                    &mut cell.rich_text,
                    &mut text,
                    budget,
                )?;
                text
            };
            ("text", json!(content), content)
        }
        "Number" => {
            let number = text
                .parse::<f64>()
                .ok()
                .filter(|v| v.is_finite())
                .ok_or_else(invalid)?;
            ("number", json!(number), text.into())
        }
        "Boolean" => match text.to_ascii_lowercase().as_str() {
            "0" | "false" => ("boolean", json!(false), "FALSE".into()),
            "1" | "true" => ("boolean", json!(true), "TRUE".into()),
            _ => return Err(invalid()),
        },
        "Error" => ("error", json!(text), text.into()),
        "DateTime" => {
            let serial = excel_date::condition_date_serial(text, date1904).ok_or_else(invalid)?;
            ("number", json!(serial), text.into())
        }
        _ => return Err(invalid()),
    };
    cell.value = value;
    cell.display = display;
    cell.data_type = kind.into();
    Ok(())
}

fn native_array(
    refers_to: &str,
    authored: &str,
    row: u32,
    col: u32,
) -> Option<NativeCellFormulaPayload> {
    let reference = formula::to_a1(refers_to.trim_start_matches('='), row, col).replace('$', "");
    let (start, end) = reference
        .split_once(':')
        .unwrap_or((&reference, &reference));
    let (first_row, first_col) = crate::parser::parse_cell_address(start)?;
    let (last_row, last_col) = crate::parser::parse_cell_address(end)?;
    if first_row != row
        || u32::from(first_col) != col
        || last_row < first_row
        || last_col < first_col
        || last_row >= ROWS
        || u32::from(last_col) >= COLUMNS
    {
        return None;
    }
    Some(NativeCellFormulaPayload {
        formula_type: "array".into(),
        reference,
        formula: authored.into(),
        attributes: BTreeMap::new(),
        cell_metadata_index: None,
        dynamic_array: None,
    })
}

fn read_note(node: &Element, row: u32, col: u16, budget: &mut Budget) -> Result<CellNote, String> {
    use std::fmt::Write;

    let author = attr(node, "Author").unwrap_or("");
    budget.charge(author.len().saturating_mul(6).saturating_add(512))?;
    let mut note = CellNote {
        row,
        col,
        author: author.into(),
        visible: attr(node, "ShowAlways")
            .or_else(|| node.attribute_ns(X, "ShowAlways"))
            .is_some_and(flag),
        ..Default::default()
    };
    let Some(data) = node
        .children
        .iter()
        .find(|child| child.name == "Data" && matches!(child.namespace.as_str(), SS | HTML))
    else {
        return Ok(note);
    };
    let mut runs = Vec::new();
    collect_rich(
        data,
        &FontPayload::default(),
        &mut runs,
        &mut note.text,
        budget,
    )?;
    if !data.children.is_empty() && !runs.is_empty() {
        let mut source = String::from("<text>");
        for run in runs {
            let font = run.font;
            source.push_str("<r><rPr>");
            if let Some(name) = font.name {
                let _ = write!(source, "<rFont val=\"{}\"/>", xml::escape(&name));
            }
            if font.bold {
                source.push_str("<b/>");
            }
            if font.italic {
                source.push_str("<i/>");
            }
            if font.strikethrough {
                source.push_str("<strike/>");
            }
            if let Some(color) = font
                .color
                .as_deref()
                .and_then(|text| text.strip_prefix('#'))
                .filter(|text| text.len() == 6)
            {
                let _ = write!(source, "<color rgb=\"FF{color}\"/>");
            }
            if let Some(size) = font.size_pt {
                let _ = write!(source, "<sz val=\"{size}\"/>");
            }
            if font.underline {
                source.push_str("<u/>");
            }
            if let Some(script) = font.script {
                let _ = write!(source, "<vertAlign val=\"{script}\"/>");
            }
            let _ = write!(
                source,
                "</rPr><t xml:space=\"preserve\">{}</t></r>",
                notes::encode_text(&run.text)
            );
        }
        source.push_str("</text>");
        budget.charge(source.len().saturating_mul(2))?;
        note.native_text = Some(source);
    }
    Ok(note)
}

fn read_cell(
    node: &Element,
    row: u32,
    col: u32,
    date1904: bool,
    source_style: Option<&Value>,
    inherited_format: Option<&str>,
    warnings: &mut BTreeSet<&'static str>,
    budget: &mut Budget,
) -> Result<CellPayload, String> {
    let authored_style = Some(source_style.cloned().unwrap_or_else(|| json!({})));
    let mut cell = CellPayload {
        row,
        col: col as u16,
        authored_style,
        data_type: "empty".into(),
        hyperlink: attr(node, "HRef").map(str::to_owned),
        hyperlink_tooltip: node.attribute_ns(X, "HRefScreenTip").map(str::to_owned),
        ..Default::default()
    };
    if let Some(data) = child(node, "Data") {
        data_value(data, date1904, &mut cell, budget)?;
        if attr(data, "Type") == Some("DateTime")
            && source_style
                .and_then(|value| value.get("numberFormat"))
                .and_then(Value::as_str)
                .or(inherited_format)
                .is_none_or(|format| format == "General")
        {
            let fallback = if data.text.contains('T') {
                "yyyy-mm-dd hh:mm:ss"
            } else {
                "yyyy-mm-dd"
            };
            let style = cell.authored_style.get_or_insert_with(|| json!({}));
            style["numberFormat"] = json!(fallback);
        }
    }
    if let Some(authored) = attr(node, "Formula").filter(|src| !src.trim().is_empty()) {
        let converted = formula::to_a1(authored, row, col);
        budget.charge(converted.len().saturating_mul(4))?;
        if let Some(range) = attr(node, "ArrayRange") {
            cell.native_formula = native_array(range, &converted, row, col);
            if cell.native_formula.is_none() {
                warnings.insert("SpreadsheetML array reference could not be mapped; original source was retained");
            }
        }
        if cell.data_type != "empty" {
            cell.cached_data_type = Some(std::mem::take(&mut cell.data_type));
        }
        cell.data_type = "formula".into();
        cell.formula = Some(converted);
    }
    Ok(cell)
}

fn read_sheet(
    node: &Element,
    name: &str,
    date1904: bool,
    styles: &BTreeMap<String, Value>,
    budget: &mut Budget,
    warnings: &mut BTreeSet<&'static str>,
) -> Result<SheetPayload, String> {
    budget.charge(4096)?;
    let mut sheet = SheetPayload {
        name: name.into(),
        visible: "visible".into(),
        is_worksheet: true,
        gridlines: Some(true),
        show_headers: Some(true),
        axis_unit: "cssPixel".into(),
        style_fidelity: "projected".into(),
        right_to_left: attr(node, "RightToLeft")
            .or_else(|| node.attribute_ns(X, "RightToLeft"))
            .is_some_and(flag),
        ..Default::default()
    };
    views(&mut sheet, entries(node, X, "WorksheetOptions").next())?;
    sheet.legacy_query_tables = query::project(node, budget, warnings)?;
    let mut tables = entries(node, SS, "Table");
    let Some(table) = tables.next() else {
        rules::project(node, &mut sheet, date1904, budget, warnings)?;
        return Ok(sheet);
    };
    if tables.next().is_some() {
        return Err("Multiple SpreadsheetML table elements in one worksheet".into());
    }
    let first_row = position(attr(table, "TopCell"), 0, 0, ROWS)?;
    let first_col = position(attr(table, "LeftCell"), 0, 0, COLUMNS)?;
    let mut rows = first_row + quantity(attr(table, "ExpandedRowCount"), 0, ROWS - first_row)?;
    let mut cols =
        first_col + quantity(attr(table, "ExpandedColumnCount"), 0, COLUMNS - first_col)?;
    sheet.default_row_height = points(attr(table, "DefaultRowHeight"));
    sheet.default_column_width = points(attr(table, "DefaultColumnWidth"));
    let table_style = style::lookup(table, styles)?;
    if let Some(format) = table_style {
        budget.charge(style::cost(format))?;
    }
    let mut row_styles = Vec::new();
    let mut col_styles: Vec<AxisSpanPayload<&Value>> = Vec::new();
    let mut next_col = first_col;
    for node in entries(table, SS, "Column") {
        let col = position(attr(node, "Index"), first_col, next_col, COLUMNS)?;
        let end = col + quantity(attr(node, "Span"), 0, COLUMNS - 1 - col)?;
        budget.charge(1024)?;
        next_col = end + 1;
        cols = cols.max(next_col);
        if let Some(width) = points(attr(node, "Width")) {
            sheet.column_width_spans.push(span(col, end, width));
        }
        if attr(node, "Hidden").is_some_and(flag) {
            sheet.column_hidden_spans.push(span(col, end, true));
        }
        if let Some(format) = style::lookup(node, styles)? {
            budget.charge(style::cost(format))?;
            col_styles.push(span(col, end, format));
        }
    }
    let mut next_row = first_row;
    let mut merges = Merges::default();
    for node in entries(table, SS, "Row") {
        let row = position(attr(node, "Index"), first_row, next_row, ROWS)?;
        let end = row + quantity(attr(node, "Span"), 0, ROWS - 1 - row)?;
        budget.charge(1024)?;
        next_row = end + 1;
        rows = rows.max(next_row);
        merges.begin_row(row);
        if let Some(height) = points(attr(node, "Height")) {
            sheet.row_height_spans.push(span(row, end, height));
        }
        if let Some(auto) = attr(node, "AutoFitHeight") {
            sheet.row_auto_height_spans.push(span(row, end, flag(auto)));
        } else if attr(node, "Height").is_some() {
            sheet.row_auto_height_spans.push(span(row, end, false));
        }
        if attr(node, "Hidden").is_some_and(flag) {
            sheet.row_hidden_spans.push(span(row, end, true));
        }
        let row_style = style::lookup(node, styles)?;
        if let Some(format) = row_style {
            budget.charge(style::cost(format))?;
            row_styles.push(span(row, end, format));
        }
        let mut next_cell = first_col;
        for node in entries(node, SS, "Cell") {
            budget.charge(2048)?;
            let col = position(attr(node, "Index"), first_col, next_cell, COLUMNS)?;
            let last_col = col + quantity(attr(node, "MergeAcross"), 0, COLUMNS - 1 - col)?;
            let last_row = row + quantity(attr(node, "MergeDown"), 0, ROWS - 1 - row)?;
            if last_col != col || last_row != row {
                merges.insert(col, last_col, last_row)?;
                sheet.merged_ranges.push(RangePayload {
                    first_row: row,
                    first_col: col as u16,
                    last_row,
                    last_col: last_col as u16,
                });
            }
            next_cell = last_col + 1;
            cols = cols.max(next_cell);
            rows = rows.max(last_row + 1);
            let col_index = col_styles.partition_point(|item| item.start <= col);
            let col_style = col_index
                .checked_sub(1)
                .and_then(|at| col_styles.get(at))
                .filter(|item| item.end >= col)
                .map(|item| item.value);
            let number_format = [row_style, col_style, table_style, styles.get("Default")]
                .into_iter()
                .flatten()
                .find_map(|value| value.get("numberFormat").and_then(Value::as_str));
            let cell_style = style::lookup(node, styles)?;
            if let Some(format) = cell_style {
                budget.charge(style::cost(format))?;
            }
            sheet.cells.push(read_cell(
                node,
                row,
                col,
                date1904,
                cell_style,
                number_format,
                warnings,
                budget,
            )?);
            if let Some(comment) = child(node, "Comment") {
                if sheet.cell_notes.len() >= notes::MAX_NOTE_COUNT {
                    return Err("SpreadsheetML note count exceeds the worksheet limit".into());
                }
                sheet
                    .cell_notes
                    .push(read_note(comment, row, col as u16, budget)?);
            }
        }
    }
    sheet.source_axis_dimensions = json!({"spreadsheetMl": {"rowStyles": row_styles, "columnStyles": col_styles,
        "defaultStyle": table_style, "tableOrigin": {"row":first_row, "column":first_col} }});
    sheet.row_count = Some(rows.max(1));
    sheet.column_count = Some(cols.max(1));
    sheet.dimensions = Some(DimensionPayload {
        first_row,
        first_col: first_col as u16,
        last_row: rows.max(first_row + 1) - 1,
        last_col: (cols.max(first_col + 1) - 1) as u16,
    });
    rules::project(node, &mut sheet, date1904, budget, warnings)?;
    Ok(sheet)
}

fn names(node: &Element) -> impl Iterator<Item = (&str, &str)> {
    child(node, "Names")
        .into_iter()
        .flat_map(|names| entries(names, SS, "NamedRange"))
        .filter_map(|name| Some((attr(name, "Name")?, attr(name, "RefersTo")?)))
}

pub(super) fn read(
    root: &Element,
    source: &str,
    file_name: &str,
    output_budget: usize,
) -> Result<(WorkbookPayload, Vec<String>), String> {
    if !root.is(SS, "Workbook") {
        return Err("SpreadsheetML must have a Workbook root".into());
    }
    let mut budget = Budget(output_budget);
    budget.charge(source.len().saturating_mul(4).saturating_add(4096))?;
    let settings = entries(root, X, "ExcelWorkbook").next();
    let date1904 = settings
        .and_then(|entry| option(entry, "Date1904"))
        .is_some_and(flag);
    let styles = style::read(root, &mut budget)?;
    let mut book = WorkbookPayload {
        date1904,
        default_style: styles.get("Default").cloned(),
        ..Default::default()
    };
    let mut warnings = BTreeSet::new();
    if let Some(settings) = settings {
        let mut protection = Element::new(xml::MAIN_NAMESPACE, "workbookProtection");
        for (legacy, current) in [
            ("ProtectStructure", "lockStructure"),
            ("ProtectWindows", "lockWindows"),
        ] {
            if let Some(value) = option(settings, legacy) {
                protection.set_attr(current, if flag(value) { "1" } else { "0" });
            }
        }
        if !protection.attrs.is_empty() {
            let native = WorkbookProtection::from_xml(&protection.render())?;
            book.structure_protected = native.flags.get("structure").copied().unwrap_or(false);
            book.native_protection = Some(native);
        }
    }
    if let Some(properties) = entries(root, O, "DocumentProperties").next() {
        let property = |name| {
            entries(properties, O, name)
                .next()
                .map(|node| node.text.clone())
        };
        book.properties = WorkbookPropertiesPayload {
            title: property("Title"),
            subject: property("Subject"),
            creator: property("Author"),
            keywords: property("Keywords"),
            description: property("Description"),
            last_modified_by: property("LastAuthor"),
            company: property("Company"),
            created: property("Created"),
        };
    }
    let mut titles = BTreeSet::new();
    let mut selected = None;
    for sheet in entries(root, SS, "Worksheet") {
        let name = attr(sheet, "Name")
            .filter(|name| !name.trim().is_empty())
            .ok_or("SpreadsheetML worksheet has no name")?;
        if !titles.insert(name.to_lowercase()) {
            return Err("Duplicate SpreadsheetML worksheet name".into());
        }
        let item = read_sheet(sheet, name, date1904, &styles, &mut budget, &mut warnings)?;
        if item.visible == "visible"
            && entries(sheet, X, "WorksheetOptions")
                .next()
                .and_then(|options| option(options, "Selected"))
                .is_some_and(flag)
        {
            selected.get_or_insert(book.sheets.len());
        }
        for (label, target) in names(sheet) {
            if print::defined_name(label).is_some() {
                continue;
            }
            budget.charge(1024)?;
            book.local_defined_names.push(LocalDefinedNamePayload {
                sheet: name.into(),
                name: label.into(),
                refers_to: formula::to_a1(target, 0, 0),
                hidden: None,
                comment: None,
            });
        }
        book.sheets.push(item);
    }
    if book.sheets.is_empty() {
        return Err("SpreadsheetML workbook has no worksheets".into());
    }
    book.active_sheet = settings
        .and_then(|settings| option(settings, "ActiveSheet"))
        .and_then(|value| value.parse::<usize>().ok())
        .filter(|&index| {
            book.sheets
                .get(index)
                .is_some_and(|item| item.visible == "visible")
        })
        .or(selected)
        .or_else(|| {
            book.sheets
                .iter()
                .position(|item| item.visible == "visible")
        });
    for (label, target) in names(root) {
        budget.charge(1024)?;
        book.defined_names.push(DefinedNamePayload {
            name: label.into(),
            refers_to: formula::to_a1(target, 0, 0),
            hidden: None,
            comment: None,
        });
    }
    pivot::project(root, &mut book, file_name, &mut budget, &mut warnings)?;
    print::project(root, &mut book, &mut budget, &mut warnings)?;
    book.spreadsheet_ml_source = Some(source.into());
    Ok((book, warnings.into_iter().map(str::to_owned).collect()))
}

#[cfg(test)]
mod tests {
    use serde_json::json;

    const WORKBOOK: &str = include_str!("../../../tests/fixtures/spreadsheetml-2003.xml");

    #[test]
    fn sparse_multisheet_sources_retain_data_styles_and_calculation_inputs() {
        let parsed = crate::parser::parse_office_bytes(WORKBOOK.as_bytes(), "ledger.xml")
            .expect("XML workbook must use the typed workbook path");
        assert!(
            parsed
                .diagnostics
                .capabilities
                .iter()
                .any(|key| key == "spreadsheetMl2003"),
            "workbook XML is distinct from rectangle import"
        );
        let value = serde_json::to_value(parsed).expect("serialize workbook");
        let book = &value["payload"]["data"];
        let sheet = &book["sheets"][0];
        let cells = sheet["cells"].as_array().expect("sparse cells array");
        assert_eq!(cells.len(), 6);
        assert_eq!(cells[0]["value"], "prebold\npost");
        assert_eq!(cells[0]["richText"][1]["font"]["bold"], true);
        assert_eq!(cells[0]["hyperlink"], "#Ledger!D2");
        assert_eq!(cells[1]["col"], 3);
        assert_eq!(cells[1]["value"], true);
        assert_eq!(cells[2]["formula"], "=C4*2");
        assert_eq!(cells[2]["cachedDataType"], "number");
        assert_eq!(
            cells[3]["authoredStyle"]["font"],
            json!({"bold":true,"underline":true,"strike":true,"color":"#405060"})
        );
        assert_eq!(cells[3]["authoredStyle"]["horizontal"], "center");
        assert_eq!(cells[4]["value"], "#N/A");
        assert_eq!(cells[5]["value"], 1.5);
        assert_eq!(
            sheet["mergedRanges"][0],
            json!({"firstRow":1,"lastRow":1,"firstCol":1,"lastCol":2})
        );
        assert_eq!(
            sheet["rowHeightSpans"][0],
            json!({"start":3,"end":4,"value":24.0})
        );
        assert_eq!(sheet["columnWidthSpans"][0]["value"], 96.0);
        assert_eq!(sheet["rowHiddenSpans"][0]["end"], 4);
        assert_eq!(sheet["freezePanes"], json!({"rows":2,"columns":1}));
        assert_eq!(sheet["gridlines"], false);
        assert_eq!(book["date1904"], true);
        assert_eq!(book["definedNames"][0]["refersTo"], "=Ledger!$C$4");
        assert_eq!(book["localDefinedNames"][0]["refersTo"], "=Ledger!$B$2");
        assert_eq!(book["sheets"][1]["visible"], "veryHidden");
        assert_eq!(
            book["sheets"][1]["cells"][0]["formula"],
            serde_json::Value::Null
        );
        assert_eq!(book["spreadsheetMlSource"], WORKBOOK);
    }

    #[test]
    fn validates_indices_style_cycles_and_intersecting_merges_atomically() {
        let workbook = |body| {
            format!(
                r#"<Workbook xmlns="{super_ns}" xmlns:ss="{super_ns}">{body}</Workbook>"#,
                super_ns = super::SS
            )
        };
        for raw in [
            r#"<Worksheet ss:Name="One"><Table><Row ss:Index="1048577"/></Table></Worksheet>"#,
            r#"<Styles><Style ss:ID="loop" ss:Parent="loop"/></Styles><Worksheet ss:Name="One"/>"#,
            r#"<Worksheet ss:Name="One"><Table><Row><Cell ss:MergeAcross="1" ss:MergeDown="1"/></Row><Row><Cell ss:Index="2" ss:MergeAcross="1"/></Row></Table></Worksheet>"#,
        ] {
            assert!(
                crate::parser::parse_office_bytes(workbook(raw).as_bytes(), "invalid.xml").is_err(),
                "invalid source must fail without a partial workbook: {raw}"
            );
        }
    }

    #[test]
    fn utf16_xls_extension_uses_workbook_adapter_and_shared_budget() {
        let bytes: Vec<u8> = WORKBOOK.encode_utf16().flat_map(u16::to_le_bytes).collect();
        assert_eq!(crate::parser::detect_format("export.xls", &bytes), "xml");
        assert!(
            crate::parser::parse_excel_bytes(&bytes, "export.xls").is_ok(),
            "UTF-16 without BOM retains worksheet semantics"
        );
        assert!(
            crate::xml_data::parse_with_budget(&bytes, "export.xls", 800_000, 4096).is_err(),
            "low output budget must reject before a workbook is returned"
        );
    }

    #[test]
    fn projects_validation_rules_conditional_styles_and_rank_filters_into_xlsx() {
        let parsed = crate::parser::parse_excel_bytes(WORKBOOK.as_bytes(), "ledger.xml")
            .expect("legacy workbook must open with worksheet rules");
        let data = serde_json::to_value(parsed).expect("serialized workbook");
        let imported = &data["payload"]["data"]["sheets"][0];
        assert_eq!(
            imported["dataValidations"][0]["formulaAnchor"],
            json!({"row":7,"col":3})
        );
        assert_eq!(imported["dataValidations"][0]["formula1"], "C8");
        assert_eq!(imported["dataValidations"][0]["formula2"], "200");
        assert_eq!(
            imported["dataValidations"][0]["ranges"]
                .as_array()
                .map(Vec::len),
            Some(2)
        );
        assert_eq!(
            imported["dataValidations"][1]["formula1"],
            "=Hidden!$A$1:$A$2"
        );
        assert_eq!(imported["dataValidations"][1]["showDropDown"], false);
        assert_eq!(
            imported["conditionalFormats"][0]["style"],
            json!({"bold":true,"underline":true,"fontColor":"#FF0000"})
        );
        assert_eq!(
            imported["autoFilter"]["columns"]["1"]["operator"],
            "between"
        );
        assert_eq!(
            imported["autoFilter"]["columns"]["2"]["filterInfo"]["compareType"],
            "bottomPercent"
        );
        let axis = &imported["sourceAxisDimensions"]["spreadsheetMl"];
        let (bytes, _) = office_writer::export_xlsx_bytes(&json!({
            "kind":"workbook", "name":"edited", "date1904":true, "metadata":{"spreadsheetMlSource":WORKBOOK},
            "sheets":[{"id":"legacy", "name":"Ledger", "rowStyleSpans":axis["rowStyles"], "columnStyleSpans":axis["columnStyles"],
                "dataValidations":imported["dataValidations"],"conditionalFormats":imported["conditionalFormats"],"autoFilter":imported["autoFilter"],
                "cells":{"A1":{"value":"new workbook value"},"B2":{"value":23},"C2":{"value":12}}},
                {"id":"list","name":"Hidden","cells":{"A1":{"value":"yes"},"A2":{"value":"no"}}}]
        }).to_string()).expect("write projected XLSX");
        let reopened = crate::parser::parse_excel_bytes(&bytes, "edited.xlsx")
            .expect("reopen the native XLSX");
        let value = serde_json::to_value(reopened).expect("serialized XLSX");
        let workbook = &value["payload"]["data"];
        let current = &workbook["sheets"][0];
        assert_eq!(
            workbook["spreadsheetMlSource"], WORKBOOK,
            "retained source does not replace the edited sheet"
        );
        assert_eq!(current["cells"][0]["value"], "new workbook value");
        assert_eq!(
            current["sourceAxisDimensions"]["nativeAxisStyles"]["rowStyles"][0]["start"],
            3
        );
        assert_eq!(
            current["sourceAxisDimensions"]["nativeAxisStyles"]["columnStyles"][0]["value"]["font"]
                ["bold"],
            true
        );
        assert_eq!(current["conditionalFormats"][0]["operator"], "greaterThan");
        assert_eq!(
            current["autoFilter"]["columns"]["2"]["filterInfo"]["expectedValue"].as_f64(),
            Some(42.0)
        );
        assert_eq!(current["dataValidations"][0]["formula2"], "200");
    }
}
