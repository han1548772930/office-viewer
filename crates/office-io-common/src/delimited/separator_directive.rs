/*
 * (c) Copyright Ascensio System SIA 2010-2023
 *
 * This program is a free software product. You can redistribute it and/or
 * modify it under the terms of the GNU Affero General Public License (AGPL)
 * version 3 as published by the Free Software Foundation. In accordance with
 * Section 7(a) of the GNU AGPL its Section 15 shall be amended to the effect
 * that Ascensio System SIA expressly excludes the warranty of non-infringement
 * of any third-party rights.
 *
 * This program is distributed WITHOUT ANY WARRANTY; without even the implied
 * warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. For
 * details, see the GNU AGPL at: http://www.gnu.org/licenses/agpl-3.0.html
 *
 * The interactive user interfaces in modified source and object code versions
 * of the Program must display Appropriate Legal Notices, as required under
 * Section 5 of the GNU AGPL version 3.
 *
 * All the Product's GUI elements, including illustrations and icon sets, as
 * well as technical writing content are licensed under the terms of the
 * Creative Commons Attribution-ShareAlike 4.0 International. See the License
 * terms at http://creativecommons.org/licenses/by-sa/4.0/legalcode
 */

//! Rust adaptation of ONLYOFFICE CSVReader::Impl::Read's `sep=` branch.
//! Source: cryptpad/onlyoffice-x2t-wasm@17bd0351dd86be42e98382086938e18969a4e7ab,
//! core/OOXML/Binary/Sheets/Reader/CSVReader.cpp:284-305.
//! Modified 2026-12-04: borrow decoded text, use a Unicode scalar instead of
//! platform wchar_t pairs, and require a complete directive line before consuming
//! it. No filesystem, SDK workbook, global locale or mutable source copy remains.

pub(super) fn read(text: &str) -> Option<(char, &str)> {
    let rest = text.strip_prefix("sep=")?;
    let separator = rest.chars().next()?;
    if matches!(separator, '"' | '\r' | '\n' | '\0') {
        return None;
    }
    let tail = &rest[separator.len_utf8()..];
    let body = if let Some(after) = tail.strip_prefix("\r\n") {
        after
    } else if let Some(after) = tail.strip_prefix('\r').or_else(|| tail.strip_prefix('\n')) {
        after
    } else if tail.is_empty() {
        tail
    } else {
        // A normal first field such as "sep=;notes" must retain all author text.
        return None;
    };
    Some((separator, body))
}

#[cfg(test)]
mod tests {
    use super::read;

    #[test]
    fn directive_borrows_the_body_and_handles_a_unicode_scalar() {
        for (source, separator, body) in [
            ("sep=;\r\na;b", ';', "a;b"),
            ("sep=\t\na\tb", '\t', "a\tb"),
            ("sep=😀\ra😀b", '😀', "a😀b"),
            ("sep=|", '|', ""),
            ("sep=;\n\na;b", ';', "\na;b"),
        ] {
            let parsed = read(source).expect("a complete first line defines the CSV separator");
            assert_eq!(parsed, (separator, body));
            assert_eq!(
                parsed.1.as_ptr(),
                source[source.len() - body.len()..].as_ptr()
            );
        }
    }

    #[test]
    fn normal_text_and_invalid_directives_are_not_removed() {
        for source in [
            "sep=",
            "sep=;;\na;b",
            "sep=;notes\na;b",
            " sep=;\na;b",
            "SEP=;\na;b",
            "sep=\0\na;b",
            "sep=\nvalue",
            "sep=\"\na;b",
        ] {
            assert!(
                read(source).is_none(),
                "ordinary or invalid first line must remain data: {source:?}"
            );
        }
    }
}
