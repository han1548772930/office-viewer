//! Native callable spellings checked against ONLYOFFICE core's
//! MsBinaryFile/XlsFile/Format/Logic/Biff_structures/FutureFunctionParser.cpp
//! at 17bd0351dd86be42e98382086938e18969a4e7ab. Only authored cell formulas
//! are projected here; the calculation model and retained caches are unchanged.

use std::collections::BTreeMap;

use super::{MAX_FORMULA, bracket_end, callable_head, identifier, identifier_end, quoted_end};
use crate::{ExportError, xlsx::WorkbookInput};

const MAX_BINDING_DEPTH: usize = 64;
type Bindings = BTreeMap<String, Option<String>>;

fn prefix(name: &str) -> Option<&'static str> {
    Some(match name {
        "FILTER" | "SORT" => "_xlfn._xlws.",
        "BYCOL" | "BYROW" | "CHOOSECOLS" | "CHOOSEROWS" | "CONCAT" | "DROP" | "EXPAND"
        | "HSTACK" | "LAMBDA" | "LET" | "MAKEARRAY" | "MAP" | "MAXIFS" | "MINIFS" | "RANDARRAY"
        | "SEQUENCE" | "SORTBY" | "SWITCH" | "TAKE" | "TEXTAFTER" | "TEXTBEFORE" | "TEXTJOIN"
        | "TEXTSPLIT" | "TOCOL" | "TOROW" | "UNIQUE" | "VSTACK" | "WRAPCOLS" | "WRAPROWS"
        | "XLOOKUP" | "XOR" => "_xlfn.",
        _ => return None,
    })
}

fn binder_id(text: &str) -> String {
    let name = text.trim().to_ascii_uppercase();
    name.strip_prefix("_XLPM.").unwrap_or(&name).to_owned()
}

fn arguments(source: &str, start: usize) -> Option<(Vec<&str>, usize)> {
    let mut cursor = start;
    let mut first = start;
    let mut depth = 0usize;
    let mut braces = 0usize;
    let mut args = Vec::new();
    while cursor < source.len() {
        let character = source[cursor..].chars().next()?;
        match character {
            '\'' | '"' => {
                cursor = quoted_end(source, cursor, character as u8);
                continue;
            }
            '[' => {
                cursor = bracket_end(source, cursor);
                continue;
            }
            '(' => depth += 1,
            ')' if depth == 0 && braces == 0 => {
                args.push(&source[first..cursor]);
                return Some((args, cursor));
            }
            ')' => depth = depth.checked_sub(1)?,
            '{' => braces += 1,
            '}' => braces = braces.checked_sub(1)?,
            ',' if depth == 0 && braces == 0 => {
                args.push(&source[first..cursor]);
                first = cursor + 1;
            }
            _ => {}
        }
        cursor += character.len_utf8();
    }
    None
}

fn project(
    source: &str,
    bindings: &Bindings,
    depth: usize,
    out: &mut String,
) -> Result<(), ExportError> {
    if depth > MAX_BINDING_DEPTH {
        return Err(ExportError::invalid(
            "native LET/LAMBDA nesting exceeds the formula budget",
        ));
    }
    let mut cursor = 0;
    while cursor < source.len() {
        let ch = source[cursor..]
            .chars()
            .next()
            .expect("formula token boundary");
        let earlier = source[..cursor].chars().next_back();
        let protected = match ch {
            '"' | '\'' => Some(quoted_end(source, cursor, ch as u8)),
            '[' => Some(bracket_end(source, cursor)),
            _ => None,
        };
        if let Some(end) = protected {
            out.push_str(&source[cursor..end]);
            cursor = end;
            continue;
        }
        let Some(head) = callable_head(source, cursor).filter(|_| !earlier.is_some_and(identifier))
        else {
            out.push(ch);
            cursor += ch.len_utf8();
            continue;
        };
        let tail = source[head.end..].trim_start_matches(|ch: char| ch.is_ascii_whitespace());
        let explicit = head.qualified || earlier == Some('!') || tail.starts_with('[');
        let word = head.name.to_ascii_uppercase();
        let intrinsic_name = word.strip_prefix("_XLFN.").unwrap_or(&word);
        let intrinsic_name = intrinsic_name
            .strip_prefix("_XLWS.")
            .unwrap_or(intrinsic_name);
        let local = (!explicit)
            .then(|| bindings.get(&binder_id(head.name)))
            .flatten();
        let callable = !explicit && local.is_none() && tail.starts_with('(');
        if let Some(Some(replacement)) = local {
            out.push_str(replacement);
        } else {
            if callable
                && word == intrinsic_name
                && let Some(namespace) = prefix(intrinsic_name)
            {
                out.push_str(namespace);
            }
            out.push_str(&source[cursor..head.end]);
        }
        cursor = head.end;
        if !callable || !matches!(intrinsic_name, "LET" | "LAMBDA") {
            continue;
        }
        let open = source.len() - tail.len();
        let Some((args, close)) = arguments(source, open + 1) else {
            continue;
        };
        out.push_str(&source[cursor..=open]);
        // A single lexical scope covers each argument in turn. LET evaluates
        // the value before adding its declared name to subsequent arguments.
        let mut child = bindings.clone();
        for (index, arg) in args.iter().enumerate() {
            if index > 0 {
                out.push(',');
            }
            let declaration =
                index + 1 < args.len() && (intrinsic_name == "LAMBDA" || index % 2 == 0);
            let trimmed = arg.trim();
            if declaration && identifier_end(trimmed, 0) == Some(trimmed.len()) {
                if intrinsic_name == "LAMBDA" {
                    let lead = arg.len() - arg.trim_start().len();
                    let parameter = if trimmed.to_ascii_lowercase().starts_with("_xlpm.") {
                        trimmed.to_owned()
                    } else {
                        format!("_xlpm.{trimmed}")
                    };
                    out.push_str(&arg[..lead]);
                    out.push_str(&parameter);
                    out.push_str(&arg[lead + trimmed.len()..]);
                    child.insert(binder_id(trimmed), Some(parameter));
                } else {
                    out.push_str(arg);
                }
            } else {
                project(arg, &child, depth + 1, out)?;
            }
            if intrinsic_name == "LET" && index % 2 == 1 && index + 1 < args.len() {
                let name = args[index - 1].trim();
                if identifier_end(name, 0) == Some(name.len()) {
                    child.insert(binder_id(name), None);
                }
            }
        }
        out.push(')');
        cursor = close + 1;
    }
    Ok(())
}

fn native_formula(expression: &str) -> Result<Option<String>, ExportError> {
    if !expression.contains('(') || expression.len() > MAX_FORMULA {
        return Ok(None);
    }
    let mut projected = String::with_capacity(expression.len());
    project(expression, &Bindings::new(), 0, &mut projected)?;
    if projected.len() > MAX_FORMULA {
        return Err(ExportError::invalid(
            "native function projection exceeds the formula budget",
        ));
    }
    Ok((projected != expression).then_some(projected))
}

/// Apply only to the export candidate, before metadata fingerprints are taken.
pub(in crate::xlsx) fn prepare(book: &mut WorkbookInput) -> Result<(), ExportError> {
    for sheet in &mut book.sheets {
        for record in sheet.cells.values_mut() {
            let Some(original) = record.get("formula").and_then(serde_json::Value::as_str) else {
                continue;
            };
            // Calendar views already own their source formula and lexical
            // binding. Keep that author contract; only emit native cell names here.
            if record
                .get("metadata")
                .and_then(|value| value.get("chartDependencyFormulaSource"))
                .is_some()
            {
                continue;
            }
            if let Some(projected) = native_formula(original)? {
                super::super::calculated_columns::set_formula(record, projected)?;
            }
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::native_formula;

    #[test]
    fn formula_only_prefixes_intrinsics_not_quoted_or_qualified_names() {
        let source = r#"=SORT(FILTER(Table1[SEQUENCE(1)],A1:A2))+N("UNIQUE(1)")+'Other'!SEQUENCE(1)+_xlfn.UNIQUE(A1:A2)"#;
        let native = native_formula(source)
            .expect("native projection")
            .expect("add prefixes");
        assert_eq!(
            native,
            r#"=_xlfn._xlws.SORT(_xlfn._xlws.FILTER(Table1[SEQUENCE(1)],A1:A2))+N("UNIQUE(1)")+'Other'!SEQUENCE(1)+_xlfn.UNIQUE(A1:A2)"#
        );
        assert!(
            native_formula(&native)
                .expect("repeated projection")
                .is_none(),
            "saving does not duplicate a prefix"
        );
    }

    #[test]
    fn lambda_parameter_and_let_shadow_leave_user_callable_spelling_intact() {
        let source = "=LET(SEQUENCE,LAMBDA(value,value+1),SEQUENCE(1)+MAP(A1:A2,LAMBDA(x,x+1)))";
        let native = native_formula(source)
            .expect("native projection")
            .expect("add prefixes");
        assert_eq!(
            native,
            "=_xlfn.LET(SEQUENCE,_xlfn.LAMBDA(_xlpm.value,_xlpm.value+1),SEQUENCE(1)+_xlfn.MAP(A1:A2,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)))"
        );
        assert!(
            native_formula(&native)
                .expect("repeated projection")
                .is_none(),
            "native lambda bindings are stable"
        );
    }
}
