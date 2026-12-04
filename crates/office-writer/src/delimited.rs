//! CSV/TSV output uses current cell values from one worksheet, not a renamed ZIP.
use crate::{ExportError, ExportWarning};
use office_io_common::delimited::{
    MAX_BYTES, MAX_COLUMNS, MAX_FIELDS, MAX_ROWS, append_field, number,
};
use serde::Deserialize;
use serde_json::Value;
use std::collections::BTreeMap;

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct Workbook {
    kind: String,
    #[serde(default)]
    active_sheet_id: Option<String>,
    sheets: Vec<Sheet>,
}
#[derive(Deserialize)]
struct Sheet {
    id: String,
    cells: BTreeMap<String, Cell>,
    #[serde(default)]
    metadata: Value,
}
#[derive(Deserialize)]
struct Cell {
    row: usize,
    col: usize,
    #[serde(default)]
    value: Value,
    #[serde(default)]
    display: String,
    #[serde(default)]
    formula: Option<String>,
}

pub fn write(
    data: &str,
    separator: char,
    sheet_id: Option<&str>,
) -> Result<(Vec<u8>, Vec<ExportWarning>), ExportError> {
    if data.len() > MAX_BYTES {
        return Err(ExportError::invalid(
            "Delimited snapshot exceeds the byte budget",
        ));
    }
    let workbook: Workbook =
        serde_json::from_str(data).map_err(|error| ExportError::invalid(error.to_string()))?;
    if workbook.kind != "workbook" || workbook.sheets.is_empty() {
        return Err(ExportError::invalid(
            "CSV/TSV requires a workbook with a worksheet",
        ));
    }
    let selected = sheet_id.or(workbook.active_sheet_id.as_deref());
    let sheet = if let Some(id) = selected {
        workbook
            .sheets
            .iter()
            .find(|sheet| sheet.id == id)
            .ok_or_else(|| ExportError::invalid("CSV/TSV worksheet does not exist"))?
    } else {
        &workbook.sheets[0]
    };
    let mut cells = BTreeMap::new();
    let (mut rows, mut columns, mut formulas) = (1usize, 1usize, false);
    for (key, cell) in &sheet.cells {
        if cell.row >= MAX_ROWS || cell.col >= MAX_COLUMNS {
            return Err(ExportError::invalid(
                "CSV/TSV cell exceeds Office dimensions",
            ));
        }
        let mut name = String::new();
        let mut column = cell.col + 1;
        while column > 0 {
            column -= 1;
            name.insert(0, (b'A' + (column % 26) as u8) as char);
            column /= 26;
        }
        name.push_str(&(cell.row + 1).to_string());
        if key != &name || cells.insert((cell.row, cell.col), cell).is_some() {
            return Err(ExportError::invalid(
                "CSV/TSV cell identity is inconsistent",
            ));
        }
        // Pure formatting outside the used contents does not allocate empty CSV rows.
        if !cell.value.is_null() || !cell.display.is_empty() || cell.formula.is_some() {
            rows = rows.max(cell.row + 1);
            columns = columns.max(cell.col + 1);
        }
        formulas |= cell.formula.is_some();
    }
    // Imported trailing empty records remain observable without treating the
    // editor's default million-row grid size as the text file's used extent.
    if let Some(source) = sheet
        .metadata
        .pointer("/source/sourceAxisDimensions/delimited")
    {
        if source.get("version").and_then(Value::as_u64) == Some(1) {
            if let Some(value) = source
                .get("rows")
                .and_then(Value::as_u64)
                .filter(|value| *value > 0 && *value <= MAX_ROWS as u64)
            {
                rows = rows.max(value as usize);
            }
            if let Some(value) = source
                .get("columns")
                .and_then(Value::as_u64)
                .filter(|value| *value > 0 && *value <= MAX_COLUMNS as u64)
            {
                columns = columns.max(value as usize);
            }
        }
    }
    if rows.saturating_mul(columns) > MAX_FIELDS {
        return Err(ExportError::invalid(
            "CSV/TSV used extent exceeds the field budget",
        ));
    }
    let mut output = String::from("\u{feff}");
    for row in 0..rows {
        for col in 0..columns {
            if col > 0 {
                output.push(separator);
            }
            if let Some(cell) = cells.get(&(row, col)) {
                let text = match &cell.value {
                    Value::String(value) => {
                        if cell.formula.is_some() && !cell.display.is_empty() {
                            cell.display.clone()
                        } else {
                            value.clone()
                        }
                    }
                    Value::Bool(value) => {
                        if *value {
                            "TRUE".into()
                        } else {
                            "FALSE".into()
                        }
                    }
                    Value::Number(value) => {
                        if cell.display.is_empty() {
                            value.to_string()
                        } else {
                            cell.display.clone()
                        }
                    }
                    Value::Null => cell.display.clone(),
                    _ => {
                        return Err(ExportError::invalid(
                            "CSV/TSV cells must contain scalar values",
                        ));
                    }
                };
                let force_quote = row == 0 && col == 0 && text.starts_with("sep=")
                    || cell.value.is_string()
                        && (text.is_empty()
                            || number(&text).is_some()
                            || text.eq_ignore_ascii_case("true")
                            || text.eq_ignore_ascii_case("false"));
                append_field(&mut output, &text, separator, force_quote, MAX_BYTES)
                    .map_err(ExportError::invalid)?;
            }
            if output.len() > MAX_BYTES {
                return Err(ExportError::invalid(
                    "CSV/TSV output exceeds the byte budget",
                ));
            }
        }
        if output.len().saturating_add(2) > MAX_BYTES {
            return Err(ExportError::invalid(
                "CSV/TSV output exceeds the byte budget",
            ));
        }
        output.push_str("\r\n");
    }
    let mut warnings = vec![ExportWarning::new(
        "DELIMITED_FORMAT",
        "CSV/TSV preserves current values from the selected worksheet; styling, objects and other worksheets require XLSX.",
    )];
    if formulas {
        warnings.push(ExportWarning::new(
            "DELIMITED_FORMULA_VALUES",
            "Formula cells were exported as their current calculated values.",
        ));
    }
    Ok((output.into_bytes(), warnings))
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;
    #[test]
    fn first_cell_separator_text_is_quoted_so_reopen_does_not_consume_it() {
        for value in ["sep=;", "sep=😀", "sep=|", "sep=;notes"] {
            let input = json!({"kind":"workbook","sheets":[{"id":"a","cells":{
                "A1":{"row":0,"col":0,"value":value}, "A2":{"row":1,"col":0,"value":"kept"}
            }}]});
            let (bytes, _) =
                write(&input.to_string(), ',', None).expect("literal author text must export");
            let mut values = Vec::new();
            let extent = office_io_common::delimited::read(&bytes, ',', |_, _, text, quoted| {
                values.push((text, quoted));
                Ok(())
            })
            .expect("exported author text must reopen");
            assert_eq!(extent.rows, 2);
            assert_eq!(values[0], (value.to_owned(), true));
            assert_eq!(values[1].0, "kept");
        }
    }
    #[test]
    fn exports_selected_sheet_as_real_delimited_text() {
        let input = json!({"kind":"workbook","activeSheetId":"first","sheets":[{"id":"first","cells":{}},{"id":"second","cells":{
            "A1":{"row":0,"col":0,"value":"42"}, "B1":{"row":0,"col":1,"value":"a,b\n\"c\""},
            "C1":{"row":0,"col":2,"value":false}, "A2":{"row":1,"col":0,"value":7,"formula":"=3+4","display":"7"}
        }}]});
        let (bytes, warnings) = write(&input.to_string(), ',', Some("second")).unwrap();
        let mut values = Vec::new();
        let extent = office_io_common::delimited::read(&bytes, ',', |r, c, v, q| {
            values.push((r, c, v, q));
            Ok(())
        })
        .unwrap();
        assert_eq!(extent.rows, 2);
        assert_eq!(extent.columns, 3);
        assert_eq!(values[0], (0, 0, "42".into(), true));
        assert_eq!(values[1].2, "a,b\n\"c\"");
        assert_eq!(values[2].2, "FALSE");
        assert_eq!(values[3].2, "7");
        assert_eq!(warnings.len(), 2);
        assert!(write(&input.to_string(), '\t', Some("missing")).is_err());
    }
    #[test]
    fn rejects_cell_identity_and_keeps_empty_source_extent() {
        let mut input = json!({"kind":"workbook","sheets":[{"id":"a","cells":{},"metadata":{"source":{"sourceAxisDimensions":{"delimited":{"version":1,"rows":3,"columns":2}}}}}]});
        let (bytes, _) = write(&input.to_string(), '\t', None).unwrap();
        assert_eq!(
            office_io_common::delimited::read(&bytes, '\t', |_, _, _, _| Ok(()))
                .unwrap()
                .fields,
            6
        );
        input["sheets"][0]["cells"] = json!({"A1":{"row":1,"col":0,"value":1}});
        assert!(write(&input.to_string(), ',', None).is_err());
    }
}
