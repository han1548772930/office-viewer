use crate::model::{CellPayload, DimensionPayload, DocumentModel, ParseEnvelope, ParseFailure, ParserDiagnostics, SCHEMA_VERSION, SheetPayload, WorkbookPayload};
use serde_json::{Value, json};

pub fn parse(bytes: &[u8], file_name: &str, format: String) -> Result<ParseEnvelope, ParseFailure> {
    let separator = if format == "tsv" { '\t' } else { ',' };
    let mut cells = Vec::new();
    let extent = office_io_common::delimited::read(bytes, separator, |row, col, text, quoted| {
        if text.is_empty() && !quoted { return Ok(()); }
        let (value, data_type) = if quoted { (Value::String(text.clone()), "string") }
        else if text.eq_ignore_ascii_case("true") || text.eq_ignore_ascii_case("false") { (Value::Bool(text.eq_ignore_ascii_case("true")), "boolean") }
        else if let Some(number) = office_io_common::delimited::number(&text) { (json!(number), "number") }
        else { (Value::String(text.clone()), "string") };
        cells.push(CellPayload { row: row as u32, col: col as u16, value, data_type: data_type.into(), display: text, ..Default::default() });
        Ok(())
    }).map_err(ParseFailure::office_file)?;
    let name = file_name.rsplit(['/', '\\']).next().unwrap_or(file_name).rsplit_once('.').map(|(name,_)| name).unwrap_or(file_name);
    let payload = WorkbookPayload { active_sheet: Some(0), sheets: vec![SheetPayload {
        name: if name.is_empty() { "Sheet1".into() } else { name.into() }, is_worksheet: true, visible: "visible".into(),
        cells, dimensions: Some(DimensionPayload { first_row: 0, first_col: 0, last_row: extent.rows.saturating_sub(1) as u32, last_col: extent.columns.saturating_sub(1) as u16 }),
        row_count: Some(extent.rows as u32), column_count: Some(extent.columns as u32), axis_unit: "cssPixel".into(),
        source_axis_dimensions: json!({"delimited":{"version":1,"format":format,"rows":extent.rows,"columns":extent.columns}}),
        style_fidelity: "notApplicable".into(), gridlines: Some(true), show_headers: Some(true), ..Default::default()
    }], ..Default::default() };
    let mut diagnostics = ParserDiagnostics::spreadsheet(&payload, Vec::new());
    diagnostics.capabilities = vec!["typedCells".into(), "delimitedText".into()];
    Ok(ParseEnvelope { schema_version: SCHEMA_VERSION, parser_version: env!("CARGO_PKG_VERSION").into(), format,
        file_name: file_name.into(), size: bytes.len(), model: "spreadsheet".into(), payload: DocumentModel::Spreadsheet(payload), diagnostics })
}

#[cfg(test)]
mod tests {
    use crate::parser::parse_office_bytes;
    use serde_json::json;
    #[test]
    fn public_parser_keeps_typed_values_and_literal_formula_text() {
        let result = serde_json::to_value(parse_office_bytes(b"001,42,true,\"42\",=A1+1,\"\"\r\n,,,\r\n", "data.csv").unwrap()).unwrap();
        let cells = result["payload"]["data"]["sheets"][0]["cells"].as_array().unwrap();
        assert_eq!(cells[0]["value"], json!("001")); assert_eq!(cells[1]["value"],json!(42.0));
        assert_eq!(cells[2]["value"],json!(true)); assert_eq!(cells[3]["value"],json!("42"));
        assert_eq!(cells[4]["formula"],json!(null)); assert_eq!(cells[5]["value"],json!(""));
        assert_eq!(result["payload"]["data"]["sheets"][0]["rowCount"],json!(2));
        assert_eq!(result["payload"]["data"]["sheets"][0]["columnCount"],json!(6));
        assert_eq!(result["diagnostics"]["capabilities"],json!(["typedCells","delimitedText"]));
    }
}
