//! Relocate source formulas whose entire reference geometry exists in the chart grid.

use std::collections::HashMap;

use office_io_common::formula_references::{self, Reference, ReferenceKind};

use super::super::sheet_name;
use super::Binding;

type Source<'a> = (&'a str, u32, u16);
type Target = (usize, usize);

pub(super) struct Projection<'a> {
    workbook: &'a rxls::Workbook,
    bindings: &'a [Binding],
    positions: Option<HashMap<Source<'a>, Option<Target>>>,
    dependencies: usize,
}

impl<'a> Projection<'a> {
    pub(super) fn new(bindings: &'a [Binding], workbook: &'a rxls::Workbook) -> Self {
        Self {
            workbook,
            bindings,
            positions: None,
            dependencies: super::super::MAX_CELLS,
        }
    }

    fn positions(&mut self) -> &HashMap<Source<'a>, Option<Target>> {
        self.positions.get_or_insert_with(|| {
            let mut positions = HashMap::new();
            for binding in self.bindings {
                for step in 0..binding.count {
                    let source = (
                        binding.source_sheet_name.as_str(),
                        binding.source_start_row + step as u32 * binding.source_row_step,
                        binding.source_start_col + step as u16 * binding.source_col_step,
                    );
                    let target = (binding.target_start_row + step, binding.field_index);
                    positions
                        .entry(source)
                        .and_modify(|current| {
                            if *current != Some(target) {
                                *current = None;
                            }
                        })
                        .or_insert(Some(target));
                }
            }
            positions
        })
    }

    pub(super) fn project(
        &mut self,
        sheet: &'a rxls::Sheet,
        row: u32,
        col: u16,
        target_row: usize,
    ) -> Option<(String, &'static str)> {
        let rxls::Cell::Formula { formula, cached } = sheet.cell(row, col)? else {
            return None;
        };
        let cached_type = match cached.as_ref() {
            rxls::Cell::Text(_) => "string",
            rxls::Cell::Number(_) | rxls::Cell::Date(_) if target_row != 0 => "number",
            rxls::Cell::Bool(_) if target_row != 0 => "boolean",
            rxls::Cell::Error(_) if target_row != 0 => "error",
            _ => return None,
        };
        let authored = formula.trim().strip_prefix('=').unwrap_or(formula.trim());
        if authored.is_empty()
            || authored.len() >= 32_768
            || authored.contains(['[', ']', '#', '@'])
        {
            return None;
        }
        let references = formula_references::references(authored);
        let mut cursor = 0;
        let mut rest = String::with_capacity(authored.len());
        for reference in &references {
            rest.push_str(&authored[cursor..reference.start]);
            rest.push(' ');
            cursor = reference.end;
        }
        rest.push_str(&authored[cursor..]);
        if formula_references::identifiers(&rest)
            .iter()
            .any(|name| !name.eq_ignore_ascii_case("TRUE") && !name.eq_ignore_ascii_case("FALSE"))
            || rest.contains('!')
        {
            return None;
        }
        let uppercase = rest.to_ascii_uppercase();
        if [
            "ADDRESS",
            "CELL",
            "COLUMN",
            "FORMULATEXT",
            "INDIRECT",
            "OFFSET",
            "ROW",
            "SHEET",
            "SHEETS",
        ]
        .iter()
        .any(|&name| {
            uppercase.match_indices(name).any(|(start, _)| {
                !uppercase[..start].ends_with(|c: char| c.is_alphanumeric() || c == '_')
                    && uppercase[start + name.len()..]
                        .trim_start()
                        .starts_with('(')
            })
        }) {
            return None;
        }
        let workbook = self.workbook;
        let mut output = String::with_capacity(authored.len() + 1);
        output.push('=');
        let mut references = references.iter().peekable();
        cursor = 0;
        while let Some(first) = references.next() {
            let qualifier = owner(workbook, first, &sheet.name)?;
            let first_source = (qualifier, first.row, u16::try_from(first.col).ok()?);
            let first_target = self.positions().get(&first_source).copied().flatten()?;
            output.push_str(&authored[cursor..first.start]);
            if first.kind != ReferenceKind::Cell {
                return None;
            }
            output.push_str(&address(first_target, first));
            cursor = first.end;
            if let Some(second) =
                references.next_if(|next| authored[cursor..next.start].trim() == ":")
            {
                if second.kind != ReferenceKind::Cell
                    || owner(workbook, second, qualifier)? != qualifier
                    || second.row < first.row
                    || second.col < first.col
                {
                    return None;
                }
                let cells = ((second.row - first.row + 1) as usize)
                    .checked_mul((second.col - first.col + 1) as usize)?;
                self.dependencies = self.dependencies.checked_sub(cells)?;
                let positions = self.positions();
                for row in first.row..=second.row {
                    for col in first.col..=second.col {
                        let target = (
                            first_target.0 + (row - first.row) as usize,
                            first_target.1 + (col - first.col) as usize,
                        );
                        if positions.get(&(qualifier, row, col as u16)) != Some(&Some(target)) {
                            return None;
                        }
                    }
                }
                let end = (
                    first_target.0 + (second.row - first.row) as usize,
                    first_target.1 + (second.col - first.col) as usize,
                );
                output.push_str(&authored[cursor..second.start]);
                output.push_str(&address(end, second));
                cursor = second.end;
            }
        }
        output.push_str(&authored[cursor..]);
        (output.encode_utf16().count() <= 32_768).then_some((output, cached_type))
    }
}

fn owner<'a>(
    workbook: &'a rxls::Workbook,
    reference: &Reference,
    default: &'a str,
) -> Option<&'a str> {
    if reference.prefix.is_empty() {
        return Some(default);
    }
    let name = sheet_name(reference.prefix.strip_suffix('!')?)?;
    let mut sheets = workbook
        .sheets
        .iter()
        .filter(|sheet| super::super::same_name(&sheet.name, &name));
    let sheet = sheets.next()?;
    sheets.next().is_none().then_some(sheet.name.as_str())
}

fn address((row, column): Target, reference: &Reference) -> String {
    let mut letters = Vec::new();
    let mut index = column + 1;
    while index > 0 {
        index -= 1;
        letters.push(char::from(b'A' + (index % 26) as u8));
        index /= 26;
    }
    let column = letters.into_iter().rev().collect::<String>();
    let col_lock = if reference.absolute_col { "$" } else { "" };
    let row_lock = if reference.absolute_row { "$" } else { "" };
    format!("{col_lock}{column}{row_lock}{}", row + 1)
}
