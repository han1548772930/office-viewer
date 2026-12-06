//! Typed XML cells follow ONLYOFFICE CellFormatController's numeric/date stages.
//! Reuses the project's lossless numeric and Office calendar engines. Ambiguous
//! locale dates remain text; currency tokens are in the attributed sibling file.

use office_io_common::{delimited, excel_date};
use serde_json::{Value, json};

use crate::model::CellPayload;
use crate::xml_data_currency;

pub(super) fn cell(row: usize, col: usize, text: &str) -> CellPayload {
    let mut cell = CellPayload {
        row: row as u32,
        col: col as u16,
        value: Value::String(text.into()),
        display: text.into(),
        data_type: "string".into(),
        ..Default::default()
    };
    if row == 0 {
        return cell;
    }
    if text.eq_ignore_ascii_case("true") || text.eq_ignore_ascii_case("false") {
        cell.value = Value::Bool(text.eq_ignore_ascii_case("true"));
        cell.data_type = "boolean".into();
    } else if let Some(number) = delimited::number(text) {
        cell.value = json!(number);
        cell.data_type = "number".into();
    } else if let Some((number, format)) = formatted_number(text) {
        set_number(&mut cell, number, format);
    } else if let Some(date) = excel_date::chart_date(&cell.value, false)
        && let Some(layout) = date.iso
        // OOXML cell dates are civil values. An explicit zone is retained as
        // text until a timezone policy is provided instead of silently shifting.
        && layout.zone == excel_date::DateZone::None
    {
        let mut format = String::from("yyyy-mm-dd");
        if layout.time {
            format.push_str(" hh:mm");
        }
        if layout.seconds {
            format.push_str(":ss");
        }
        if layout.fractional_digits > 0 {
            format.push('.');
            format.push_str(&"0".repeat(layout.fractional_digits));
        }
        set_number(&mut cell, date.serial, format);
        cell.metadata = Some(json!({"xmlDataDate1900": true}));
    }
    cell
}

fn set_number(cell: &mut CellPayload, number: f64, format: String) {
    cell.value = json!(number);
    cell.data_type = "number".into();
    cell.authored_style = Some(json!({"numberFormat": format}));
}

fn formatted_number(text: &str) -> Option<(f64, String)> {
    let text = text.trim();
    if let Some(body) = text.strip_suffix('%') {
        return Some((decimal(body.trim())? / 100.0, "0.0%".into()));
    }
    // Longest match keeps US$/NT$/R$ distinct from $. The core's currency list
    // is reused for both Office-observable prefix and postfix forms.
    let mut matches = xml_data_currency::SYMBOLS.iter().filter_map(|symbol| {
        let (body, prefix) = if let Some(body) = text.strip_prefix(*symbol) {
            (body, true)
        } else {
            (text.strip_suffix(*symbol)?, false)
        };
        let number = decimal(body.trim())?;
        let format = if prefix {
            format!("\"{symbol}\"#,##0.00")
        } else {
            format!("#,##0.00\" {symbol}\"")
        };
        Some((symbol.len(), number, format))
    });
    let (_, number, format) = matches.by_ref().max_by_key(|item| item.0)?;
    Some((number, format))
}

// Fixed dot-decimal / comma-grouped interpretation. Do not guess whether a
// locale's 1,234 is a decimal when no locale was supplied by the parser protocol.
fn decimal(text: &str) -> Option<f64> {
    let (text, negative) = if text.starts_with('(') && text.ends_with(')') {
        (&text[1..text.len() - 1], true)
    } else {
        (text, false)
    };
    if negative && text.starts_with(['-', '+']) {
        return None;
    }
    let normalized;
    let input = if text.contains(',') {
        let unsigned = text.strip_prefix(['-', '+']).unwrap_or(text);
        let integer = unsigned.split('.').next()?;
        if unsigned[integer.len()..].contains(',') {
            return None;
        }
        let mut groups = integer.split(',');
        let first = groups.next()?;
        if first.is_empty() || first.len() > 3 || !first.bytes().all(|b| b.is_ascii_digit()) {
            return None;
        }
        if groups.any(|part| part.len() != 3 || !part.bytes().all(|b| b.is_ascii_digit())) {
            return None;
        }
        normalized = text.replace(',', "");
        normalized.as_str()
    } else {
        text
    };
    let number = delimited::number(input)?;
    Some(if negative { -number } else { number })
}
