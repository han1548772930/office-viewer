//! Native callable spellings checked against ONLYOFFICE core's
//! MsBinaryFile/XlsFile/Format/Logic/Biff_structures/FutureFunctionParser.cpp
//! at 17bd0351dd86be42e98382086938e18969a4e7ab. Project authored formulas for Excel output.
//! The calculation model is unchanged.

use std::collections::BTreeMap;

use super::{
    MAX_FORMULA, bracket_end, callable_head, identifier, identifier_end, native_local_name,
    quoted_end,
};
use crate::{ExportError, xlsx::WorkbookInput};

const MAX_BINDING_DEPTH: usize = 64;
type Bindings = BTreeMap<String, String>;

fn prefix(name: &str) -> Option<&'static str> {
    Some(match name {
        "FILTER" | "SORT" => "_xlfn._xlws.",
        "ANCHORARRAY" | "BYCOL" | "BYROW" | "CHOOSECOLS" | "CHOOSEROWS" | "CONCAT" | "DROP" | "EXPAND"
        | "HSTACK" | "LAMBDA" | "LET" | "MAKEARRAY" | "MAP" | "MAXIFS" | "MINIFS" | "RANDARRAY"
        | "SEQUENCE" | "SORTBY" | "SWITCH" | "TAKE" | "TEXTAFTER" | "TEXTBEFORE" | "TEXTJOIN"
        | "TEXTSPLIT" | "TOCOL" | "TOROW" | "UNIQUE" | "VSTACK" | "WRAPCOLS" | "WRAPROWS"
        | "XLOOKUP" | "XOR" => "_xlfn.",
        _ => return None,
    })
}

fn binder_id(text: &str) -> String {
    // An already native parameter and an unqualified workbook name may
    // coexist in a reopened expression. Keep their lookup keys separate.
    text.trim().to_uppercase()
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
            '\'' if callable_head(source, cursor).is_some() => None,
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
        // Direct cell spans have already been handled. Preserve lexical
        // substitution inside a named anchor, including native _xlpm names.
        let named_anchor = source.as_bytes().get(head.end) == Some(&b'#')
            && !source[..cursor].trim_end().ends_with([':', '!', '$', ']', '#'])
            && !source[head.end + 1..].starts_with(['#', '!'])
            && !source[head.end + 1..].chars().next().is_some_and(identifier);
        if named_anchor {
            out.push_str("_xlfn.ANCHORARRAY(");
        }
        if let Some(replacement) = local {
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
        if named_anchor {
            out.push(')');
            cursor += 1;
        }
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
                let lead = arg.len() - arg.trim_start().len();
                let parameter = native_local_name(trimmed);
                out.push_str(&arg[..lead]);
                out.push_str(&parameter);
                out.push_str(&arg[lead + trimmed.len()..]);
                if intrinsic_name == "LAMBDA" {
                    child.insert(binder_id(trimmed), parameter);
                }
            } else {
                project(arg, &child, depth + 1, out)?;
            }
            if intrinsic_name == "LET" && index % 2 == 1 && index + 1 < args.len() {
                let name = args[index - 1].trim();
                if identifier_end(name, 0) == Some(name.len()) {
                    child.insert(binder_id(name), native_local_name(name));
                }
            }
        }
        out.push(')');
        cursor = close + 1;
    }
    Ok(())
}

/// Cell spill syntax is an OOXML function in the package. Reuse the same
/// address spans as the calendar and copy projections, including qualifiers.
fn native_spill_references(expression: &str) -> Option<String> {
    use office_io_common::formula_references::{ReferenceKind, references};

    if !expression.contains('#') {
        return None;
    }
    let mut output = String::new();
    let mut cursor = 0;
    for reference in references(expression) {
        if reference.kind != ReferenceKind::Cell
            || expression.as_bytes().get(reference.end) != Some(&b'#')
            || expression[..reference.start].trim_end().ends_with([':', '!', '$'])
            || expression[reference.end + 1..].starts_with(['#', '!'])
            || expression[reference.end + 1..].chars().next().is_some_and(identifier)
        {
            continue;
        }
        output.push_str(&expression[cursor..reference.start]);
        output.push_str("_xlfn.ANCHORARRAY(");
        output.push_str(&expression[reference.start..reference.end]);
        output.push(')');
        cursor = reference.end + 1;
    }
    if cursor == 0 {
        return None;
    }
    output.push_str(&expression[cursor..]);
    Some(output)
}

/// Project postfix references on a parenthesized operand after lexical
/// rewriting. Keep byte positions in the projected string. A call immediately
/// following another call includes its callee, as in LAMBDA(x,x)(A1)#.
fn project_spill_expressions(source: &str) -> Result<Option<String>, ExportError> {
    if !source.contains(")#") {
        return Ok(None);
    }
    let mut cursor = 0;
    let mut head: Option<(usize, usize)> = None;
    let mut opens = Vec::new();
    let mut wrappers = Vec::new();
    while cursor < source.len() {
        let ch = source[cursor..].chars().next().expect("token boundary");
        if ch == '"' || ch == '[' {
            cursor = if ch == '[' { bracket_end(source, cursor) } else { quoted_end(source, cursor, b'"') };
            head = None;
            continue;
        }
        if let Some(call) = callable_head(source, cursor) {
            head = Some((cursor, call.end));
            cursor = call.end;
            continue;
        }
        if ch == '\'' {
            cursor = quoted_end(source, cursor, b'\'');
            head = None;
            continue;
        }
        if ch == '(' {
            let start = head.take().filter(|(_, end)| source[*end..cursor].trim().is_empty())
                .map_or(cursor, |(start, _)| start);
            opens.push(start);
        } else if ch == ')' {
            let Some(start) = opens.pop() else { return Ok(None) };
            head = Some((start, cursor + 1));
            if source.as_bytes().get(cursor + 1) == Some(&b'#')
                && !source[..start].trim_end().ends_with([':', '!', '$', ']', '#'])
                && !source[cursor + 2..].starts_with(['#', '!'])
                && !source[cursor + 2..].chars().next().is_some_and(identifier)
            {
                wrappers.push((start, cursor + 1));
            }
        } else if !ch.is_ascii_whitespace() {
            head = None;
        }
        cursor += ch.len_utf8();
    }
    if !opens.is_empty() || wrappers.is_empty() {
        return Ok(None);
    }
    const PREFIX: &str = "_xlfn.ANCHORARRAY(";
    let length = source.len() + wrappers.len() * PREFIX.len();
    if length > MAX_FORMULA {
        return Err(ExportError::invalid("native spill expressions exceed the formula budget"));
    }
    let mut events = Vec::with_capacity(wrappers.len() * 2);
    for (open, close) in wrappers {
        events.push((open, false));
        events.push((close, true));
    }
    events.sort_unstable();
    let mut output = String::with_capacity(length);
    cursor = 0;
    for (at, close) in events {
        output.push_str(&source[cursor..at]);
        output.push_str(if close { ")" } else { PREFIX });
        cursor = if close { at + 1 } else { at };
    }
    output.push_str(&source[cursor..]);
    Ok(Some(output))
}

pub(in crate::xlsx) fn native_formula(expression: &str) -> Result<Option<String>, ExportError> {
    if (!expression.contains('(') && !expression.contains('#')) || expression.len() > MAX_FORMULA {
        return Ok(None);
    }
    let mut projected = String::with_capacity(expression.len());
    let spill = native_spill_references(expression);
    project(spill.as_deref().unwrap_or(expression), &Bindings::new(), 0, &mut projected)?;
    if projected.len() > MAX_FORMULA {
        return Err(ExportError::invalid(
            "native function projection exceeds the formula budget",
        ));
    }
    if let Some(result) = project_spill_expressions(&projected)? {
        return Ok(Some(result));
    }
    Ok((projected != expression).then_some(projected))
}

/// Apply only to the export candidate, before metadata fingerprints are taken.
pub(in crate::xlsx) fn prepare(book: &mut WorkbookInput) -> Result<(), ExportError> {
    // The OOXML cache owns separate, sheet-scoped formulas. Keep its slots,
    // qualifiers and optional leading equals signs exactly as supplied.
    if let Some(catalog) = &mut book.external_links {
        for link in &mut catalog.links {
            for name in &mut link.defined_names {
                if let Some(original) = &name.refers_to
                    && let Some(projected) = native_formula(original)?
                {
                    name.refers_to = Some(projected);
                }
            }
        }
    }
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
    fn spill_addresses_keep_quoted_qualifiers_and_protected_tokens() {
        let source = r#"=SUM('O''Brien'!$A$1#,B2#)+N("C3#")+Table1[Key D4#]+#REF!"#;
        let native = native_formula(source).unwrap().unwrap();
        assert_eq!(native, r#"=SUM(_xlfn.ANCHORARRAY('O''Brien'!$A$1),_xlfn.ANCHORARRAY(B2))+N("C3#")+Table1[Key D4#]+#REF!"#);
        assert!(native_formula(&native).unwrap().is_none());
        assert_eq!(native_formula("=A1#").unwrap().as_deref(), Some("=_xlfn.ANCHORARRAY(A1)"));
        assert!(native_formula("=A1:B2#").unwrap().is_none());
    }

    #[test]
    fn named_spills_follow_lexical_substitution_and_sheet_qualification() {
        let formula = r#"=LET(ptr,A1,SUM(ptr#,'O''Brien'!ptr#,Data!源#,源#)+N("ptr#"))"#;
        let native = native_formula(formula).unwrap().unwrap();
        assert_eq!(native, concat!("=_xlfn.LET(_xlpm.ptr,A1,SUM(_xlfn.ANCHORARRAY(_xlpm.ptr),",
            "_xlfn.ANCHORARRAY('O''Brien'!ptr),_xlfn.ANCHORARRAY(Data!源),",
            r#"_xlfn.ANCHORARRAY(源))+N("ptr#"))"#));
        assert!(native_formula(&native).unwrap().is_none());
        for protected in ["=A1:B2#", "=A1:EndName#", "=Table[Name#]", "=[1]Name#", "=#N/A", "=Name##"] {
            assert!(native_formula(protected).unwrap().is_none(), "{protected}");
        }
    }

    #[test]
    fn parenthesized_spills_keep_the_complete_operand_and_ignore_protected_text() {
        for (source, expected) in [
            ("=SUM((A1)#)", "=SUM(_xlfn.ANCHORARRAY((A1)))"),
            ("=INDEX(A1:A2,1)#", "=_xlfn.ANCHORARRAY(INDEX(A1:A2,1))"),
            ("=LET(ptr,A1,(ptr)#)", "=_xlfn.LET(_xlpm.ptr,A1,_xlfn.ANCHORARRAY((_xlpm.ptr)))"),
            ("=LAMBDA(x,x)(A1)#", "=_xlfn.ANCHORARRAY(_xlfn.LAMBDA(_xlpm.x,_xlpm.x)(A1))"),
            ("=INDEX((A1)#,1)#", "=_xlfn.ANCHORARRAY(INDEX(_xlfn.ANCHORARRAY((A1)),1))"),
            ("='O''Brien'!Pick(A1)#", "=_xlfn.ANCHORARRAY('O''Brien'!Pick(A1))"),
        ] {
            assert_eq!(native_formula(source).unwrap().as_deref(), Some(expected));
            assert!(native_formula(expected).unwrap().is_none());
        }
        for text in [r#"=N("(A1)#")"#, "='(A1)#'!A1", "=Table1[Key (A1)#]", "=(A1)##", "=A1:INDEX(B1,1)#"] {
            assert!(native_formula(text).unwrap().is_none());
        }
    }

    #[test]
    fn native_parameter_does_not_capture_a_workbook_name_on_resave() {
        let source = "=_xlfn.LET(_xlpm.Rate,7,_xlpm.Rate+Rate)";
        assert!(native_formula(source).unwrap().is_none());
        assert_eq!(native_formula("=LET(税率,1,税率+A1#)").unwrap().as_deref(),
            Some("=_xlfn.LET(_xlpm.税率,1,_xlpm.税率+_xlfn.ANCHORARRAY(A1))"));
    }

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
            "=_xlfn.LET(_xlpm.SEQUENCE,_xlfn.LAMBDA(_xlpm.value,_xlpm.value+1),_xlpm.SEQUENCE(1)+_xlfn.MAP(A1:A2,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)))"
        );
        assert!(
            native_formula(&native)
                .expect("repeated projection")
                .is_none(),
            "native lambda bindings are stable"
        );
    }
}
