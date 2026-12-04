//! Worksheet notes and their native spreadsheet text projection.
//!
//! The XLSX author table, zero-based Note shape coordinates and rich-text
//! structure follow ONLYOFFICE XlsxComments.cpp and SheetData.cpp (Ascensio
//! System SIA © 2010–2023; see third_party/onlyoffice-xml-data).

use serde::{Deserialize, Serialize};

use crate::conditional_format_xml::{self as xml, Content, Element};

/// The upper bound applies to both source parsing and authored note records.
pub const MAX_NOTE_COUNT: usize = 100_000;
/// Workbook-wide input/output accounting for note parts or DTO text.
pub const MAX_NOTE_BYTES: usize = 64 * 1024 * 1024;

/// An Office cell note, not a modern or server-side discussion thread.
#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct CellNote {
    pub row: u32,
    pub col: u16,
    pub author: String,
    pub text: String,
    #[serde(default)]
    pub visible: bool,
    /// Original VML rectangle: two cell/offset pairs in native units.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub anchor: Option<[u32; 8]>,
    /// Unchanged native rich text. It is eligible for reuse only if it still
    /// projects to the authoritative `text` of this note.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub native_text: Option<String>,
}

/// Bounds for a worksheet note cell coordinate (zero-based).
pub fn valid_cell(row: u32, col: u16) -> bool {
    row < 1_048_576 && col < 16_384
}

/// Reject anchors outside the grid and rectangles with reversed edges.
pub fn valid_anchor(anchor: &[u32; 8]) -> bool {
    anchor[0] < 16_384 && anchor[4] < 16_384 && anchor[2] < 1_048_576 && anchor[6] < 1_048_576
        && [anchor[0], anchor[1]] < [anchor[4], anchor[5]]
        && [anchor[2], anchor[3]] < [anchor[6], anchor[7]]
}

fn escape_unit(bytes: &[u8]) -> Option<u16> {
    let [b'_', b'x', a, b, c, d, b'_', ..] = bytes else { return None; };
    let mut number = 0u16;
    for digit in [a, b, c, d] { number = number * 16 + char::from(*digit).to_digit(16)? as u16; }
    Some(number)
}

/// Decode SpreadsheetML escaped UTF-16 units in a note body or author name.
pub fn decode_text(source: &str) -> String {
    if !source.contains("_x") { return source.into(); }
    let mut units = Vec::with_capacity(source.len());
    let mut rest = source;
    while let Some(index) = rest.find("_x") {
        units.extend(rest[..index].encode_utf16());
        rest = &rest[index..];
        if let Some(unit) = escape_unit(rest.as_bytes()) { units.push(unit); rest = &rest[7..]; }
        else { units.push(b'_' as u16); rest = &rest[1..]; }
    }
    units.extend(rest.encode_utf16());
    String::from_utf16_lossy(&units)
}

/// Encode literal escape-looking text, XML-only control values and line breaks.
pub fn encode_text(source: &str) -> String {
    use std::fmt::Write;
    let mut encoded = String::with_capacity(source.len());
    for (index, ch) in source.char_indices() {
        match ch {
            '_' if escape_unit(&source.as_bytes()[index..]).is_some() => encoded.push_str("_x005F_"),
            '\r' => encoded.push_str("&#13;"),
            '&' => encoded.push_str("&amp;"), '<' => encoded.push_str("&lt;"), '>' => encoded.push_str("&gt;"),
            '"' => encoded.push_str("&quot;"), '\'' => encoded.push_str("&apos;"),
            '\0'..='\u{8}' | '\u{B}'..='\u{C}' | '\u{E}'..='\u{1F}' | '\u{FFFE}' | '\u{FFFF}' => {
                let _ = write!(encoded, "_x{:04X}_", ch as u32);
            }
            _ => encoded.push(ch),
        }
    }
    encoded
}

/// Project only actual note characters, not phonetic guides or run properties.
pub fn project_note_text(node: &Element) -> String {
    let mut text = String::new();
    for child in &node.children {
        if child.is_main("t") { text.push_str(&decode_text(&child.text)); }
        else if child.is_main("r") && let Some(part) = child.child("t") { text.push_str(&decode_text(&part.text)); }
    }
    text
}

fn renderable_native_text(node: &Element) -> bool {
    matches!(node.namespace.as_str(), xml::MAIN_NAMESPACE | xml::STRICT_MAIN_NAMESPACE | "")
        && node.attribute_namespaces.values().all(|namespace| matches!(namespace.as_str(), ""
            | "http://www.w3.org/XML/1998/namespace" | "http://www.w3.org/2000/xmlns/"))
        && !node.content.iter().any(|part| matches!(part, Content::Instruction(_)))
        && node.children.iter().all(renderable_native_text)
}

/// Reuse safe, matching native rich runs; otherwise write the current plain text.
pub fn note_text_xml(note: &CellNote) -> String {
    if let Some(node) = note.native_text.as_deref().filter(|source| source.len() < 1024 * 1024)
        .and_then(|source| xml::parse(source).ok())
        && node.is_main("text") && renderable_native_text(&node) && project_note_text(&node) == note.text
    { return node.render(); }
    format!("<text><t xml:space=\"preserve\">{}</t></text>", encode_text(&note.text))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn note_text_escapes_literals_controls_and_surrogates() {
        let text = " _x0041_ \r\n\0é🗒& ";
        let xml = format!("<text><t>{}</t></text>", encode_text(text));
        assert_eq!(project_note_text(&crate::conditional_format_xml::parse(&xml).expect("encoded note XML")), text);
        assert_eq!(decode_text("_xD83D__xDD12_"), "🔒");
    }

    #[test]
    fn current_editor_text_wins_over_stale_rich_runs() {
        let source = "<text><r><rPr><b/></rPr><t>bold</t></r><rPh sb=\"0\" eb=\"1\"><t>pronunciation</t></rPh></text>";
        let note = CellNote { text: "bold".into(), native_text: Some(source.into()), ..Default::default() };
        assert!(note_text_xml(&note).contains("<b/>"), "an unchanged note retains its runs");
        let note = CellNote { text: "edited".into(), ..note };
        assert!(!note_text_xml(&note).contains("bold"), "obsolete runs cannot overwrite editor text");
    }
}
