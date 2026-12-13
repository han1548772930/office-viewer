//! Workbook-scoped table columns and literal INDIRECT addresses have no
//! implicit dependency on the worksheet carrying a historical formula.
//! Keep the scanner in step with workbook-revision-formula.ts.

use crate::formula_references::{self, ReferenceKind};

fn table_part(text: &str) -> bool {
    let text = text.trim();
    !text.is_empty()
        && (!text.starts_with('#')
            || matches!(
                text.to_ascii_lowercase().as_str(),
                "#all" | "#headers" | "#data" | "#totals"
            ))
}

/// Return a byte count only for a named table's complete column/selector
/// expression. A row selector would capture the row at the new location.
pub(super) fn table_selector(input: &str) -> Option<usize> {
    let mut depth = 0;
    let mut start = 0;
    let mut parts = 0;
    let mut columns = 0;
    let mut interval = false;
    let compound = input.starts_with("[[");
    let mut chars = input.char_indices().peekable();
    while let Some((index, ch)) = chars.next() {
        if ch == '\''
            && chars
                .peek()
                .is_some_and(|(_, c)| matches!(c, '[' | ']' | '@' | '#' | '\''))
        {
            chars.next();
            continue;
        }
        match ch {
            '[' if index == 0 || compound && depth == 1 => {
                depth += 1;
                start = index + 1;
            }
            ']' if depth > 0 => {
                if !compound || depth == 2 {
                    let part = input[start..index].trim();
                    if !table_part(part) {
                        return None;
                    }
                    parts += 1;
                    columns += usize::from(!part.starts_with('#'));
                }
                depth -= 1;
                if depth == 0 {
                    return (parts > 0 && (columns <= 1 || columns == 2 && interval))
                        .then_some(index + 1);
                }
            }
            '[' | ']' | '@' | '"' | '!' => return None,
            ':' if compound && depth == 1 => interval = true,
            ',' if compound && depth == 1 => {}
            _ if compound && depth == 1 && !ch.is_whitespace() => return None,
            _ => {}
        }
    }
    None
}

/// Accept only a closed, qualified A1 literal. INDIRECT strings retain the
/// exact authored spelling when the worksheet itself is renamed or moved.
pub(super) fn literal_indirect(body: &str, allow_range: bool) -> bool {
    let Some(text) = body.trim_start().strip_prefix('"') else {
        return false;
    };
    let Some((address, rest)) = text.split_once('"') else {
        return false;
    };
    let rest = rest.trim_start();
    let end = if let Some(mode) = rest.strip_prefix([',', ';']) {
        let mode = mode.trim_start();
        if !mode
            .get(..4)
            .is_some_and(|token| token.eq_ignore_ascii_case("TRUE"))
        {
            return false;
        }
        mode[4..].trim_start()
    } else {
        rest
    };
    if !end.starts_with(')') || address.contains(['[', ']']) {
        return false;
    }
    let points = formula_references::references(address);
    let Some(first) = points.first() else {
        return false;
    };
    if first.start != 0 || first.prefix.is_empty() || first.prefix.contains(':') {
        return false;
    }
    match points.as_slice() {
        [point] => point.end == address.len() && point.kind == ReferenceKind::Cell,
        [first, last] if allow_range => {
            first.kind == last.kind
                && last.end == address.len()
                && last.prefix.is_empty()
                && address[first.end..last.start].trim() == ":"
        }
        _ => false,
    }
}
