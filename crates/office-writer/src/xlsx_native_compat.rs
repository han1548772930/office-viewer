//! Native Excel view and filter ownership projection.

use super::{SheetInput, StyleRegistry, WorkbookInput, auto_filter, cell_ref, range_bounds};
use crate::{ExportError, ExportWarning};

pub(super) fn frozen_pane_xml(
    rows: u32, columns: u32, first_row: u32, first_column: u32,
) -> String {
    if rows == 0 && columns == 0 {
        return "<selection activeCell=\"A1\" sqref=\"A1\"/>".to_owned();
    }
    let pane = match (rows > 0, columns > 0) {
        (true, true) => "bottomRight",
        (true, false) => "bottomLeft",
        _ => "topRight",
    };
    let mut split = String::new();
    if columns > 0 {
        split.push_str(&format!(" xSplit=\"{columns}\""));
    }
    if rows > 0 {
        split.push_str(&format!(" ySplit=\"{rows}\""));
    }
    let first = cell_ref(first_row + rows, first_column + columns);
    format!(
        "<pane{split} topLeftCell=\"{first}\" activePane=\"{pane}\" state=\"frozen\"/>\
         <selection pane=\"{pane}\" activeCell=\"{first}\" sqref=\"{first}\"/>"
    )
}

pub(super) fn worksheet_filter_xml(
    sheet: &SheetInput,
    workbook: &WorkbookInput,
    sheet_id: &str,
    registry: &mut StyleRegistry,
    warnings: &mut Vec<ExportWarning>,
) -> Result<String, ExportError> {
    if let Some(filter) = &sheet.auto_filter {
        let scope = range_bounds(&filter.range);
        let owner = workbook.tables.iter().find(|table| {
            table.sheet_id == sheet_id
                && table.show_header_row
                && !matches!(table.auto_filter, Some(None))
                && range_bounds(&table.range).is_some_and(|(top, left, bottom, right)| {
                    scope == Some((top, left, bottom - u32::from(table.show_totals_row), right))
                })
        });
        if let Some(table) = owner {
            let table_filter = table.auto_filter.as_ref().and_then(Option::as_ref);
            let same = table_filter.is_some_and(|other| {
                auto_filter::filter_snapshot_value(filter).ok()
                    == auto_filter::filter_snapshot_value(other).ok()
            });
            if !filter.columns.is_empty() && !same {
                warnings.push(ExportWarning::new(
                    "WORKSHEET_FILTER_USES_TABLE_SCOPE",
                    "Excel cannot apply both worksheet and table filters to the same range. \
                     The table owns the native filter; the worksheet criteria and row visibility \
                     remain in the project snapshot extension.",
                ));
            }
            return Ok(String::new());
        }
    }
    auto_filter::write_xml(sheet, registry, warnings)
}

#[cfg(test)]
mod tests {
    use std::io::{Cursor, Read};

    use serde_json::json;

    use crate::export_xlsx_bytes;

    #[test]
    fn single_axis_freezes_select_a_real_scrollable_pane() {
        for (rows, columns, pane, first) in [
            (1, 0, "bottomLeft", "A2"),
            (0, 2, "topRight", "C1"),
            (1, 2, "bottomRight", "C2"),
        ] {
            let xml = super::frozen_pane_xml(rows, columns, 0, 0);
            assert!(
                xml.contains(&format!("activePane=\"{pane}\"")),
                "pane must exist"
            );
            assert!(
                xml.contains(&format!("activeCell=\"{first}\" sqref=\"{first}\"")),
                "selection must lie in the active unfrozen pane"
            );
            assert!(
                !xml.contains("Split=\"0\""),
                "absent splits must stay absent"
            );
        }
    }

    #[test]
    fn duplicate_sheet_and_table_filters_have_one_native_owner_and_a_retained_snapshot() {
        let range = json!({"startRow":0,"startCol":0,"endRow":2,"endCol":1});
        let filter = json!({"range":range,"columns":{},"filteredRows":[]});
        let model = json!({"kind":"workbook","sheets":[{"id":"data","name":"Data",
            "frozenRows":1,"autoFilter":filter,"cells":{"0:0":{"value":"Item"},
            "0:1":{"value":"Qty"},"1:0":{"value":"A"},"1:1":{"value":5}}}],
            "tables":[{"id":"items","name":"Items","sheetId":"data","range":range,
            "columns":[{"id":"item","name":"Item"},{"id":"qty","name":"Qty"}],
            "autoFilter":filter}]});
        let (bytes, _) =
            export_xlsx_bytes(&model.to_string()).expect("valid overlapping filter model");
        let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).expect("valid XLSX package");
        let mut sheet = String::new();
        archive
            .by_name("xl/worksheets/sheet1.xml")
            .expect("worksheet")
            .read_to_string(&mut sheet)
            .expect("worksheet text");
        let mut table = String::new();
        archive
            .by_name("xl/tables/table1.xml")
            .expect("table")
            .read_to_string(&mut table)
            .expect("table text");
        assert!(
            !sheet.contains("<autoFilter"),
            "duplicate native filters make Excel reject the file"
        );
        assert!(
            table.contains("<autoFilter ref=\"A1:B3\""),
            "table keeps native filtering"
        );
        assert!(
            sheet.contains("&quot;autoFilter&quot;:{"),
            "project sheet filter must remain recoverable"
        );
    }
}
