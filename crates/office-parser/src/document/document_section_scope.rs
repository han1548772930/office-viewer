//! Bind detached section fragments to the scope of their original Word story.
use std::collections::{BTreeMap, BTreeSet};

use office_io_common::{
    chart_xml::MAX_XML_BYTES,
    document_content_controls::{STRICT_WORD_NAMESPACE, WORD_NAMESPACE},
};
use quick_xml::{Reader, XmlVersion, events::Event};

use crate::{document_format_sidecar::parse_xml, document_native_xml::complete_fragment};

#[derive(Clone, Copy, PartialEq, Eq)]
enum Entry {
    Document,
    Body,
    BodyControl,
    BodyContent,
    Paragraph,
    Properties,
    Section,
    Other,
}

fn entry(parent: Option<Entry>, name: &str, scope: &BTreeMap<String, String>) -> Entry {
    let (prefix, local) = name.split_once(':').unwrap_or(("", name));
    if !matches!(
        scope.get(prefix).map(String::as_str),
        Some(WORD_NAMESPACE | STRICT_WORD_NAMESPACE)
    ) {
        return Entry::Other;
    }
    match (parent, local) {
        (None, "document") => Entry::Document,
        (Some(Entry::Document), "body") => Entry::Body,
        // Follow current block-level owners only. A control in a table,
        // deletion or historical property branch cannot introduce a section.
        (Some(Entry::Body | Entry::BodyContent), "sdt") => Entry::BodyControl,
        (Some(Entry::BodyControl), "sdtContent") => Entry::BodyContent,
        (Some(Entry::Body | Entry::BodyContent), "customXml" | "ins" | "moveTo") => Entry::BodyContent,
        (Some(Entry::Body | Entry::BodyContent), "p") => Entry::Paragraph,
        (Some(Entry::Paragraph), "pPr") => Entry::Properties,
        (Some(Entry::Body | Entry::Properties), "sectPr") => Entry::Section,
        _ => Entry::Other,
    }
}

struct Frame {
    kind: Entry,
    start: usize,
    previous: Vec<(String, Option<String>)>,
}

/// Exact sequences retain per-occurrence scope. When normalization inserts,
/// moves or removes breaks, reuse only fragments with an unambiguous binding.
pub(super) fn from_body<'a>(
    xml: &str,
    expected: impl Iterator<Item = &'a str>,
) -> Result<Option<Vec<Option<String>>>, String> {
    let expected: Vec<_> = expected.map(str::trim).filter(|raw| !raw.is_empty()).collect();
    if expected.is_empty() { return Ok(None); }
    let mut wanted = BTreeMap::<&str, usize>::new();
    for raw in &expected { *wanted.entry(*raw).or_default() += 1; }
    let mut exact = true;
    let mut count = 0;
    let mut candidates = BTreeMap::<&str, Vec<String>>::new();
    let mut excess = BTreeSet::new();
    let mut reader = Reader::from_str(xml);
    let mut stack = Vec::<Frame>::new();
    let mut bindings = BTreeMap::new();
    let mut remaining = MAX_XML_BYTES;
    loop {
        let start = reader.buffer_position() as usize;
        let event = reader.read_event().map_err(|err| err.to_string())?;
        let empty = matches!(event, Event::Empty(_));
        let frame = match event {
            Event::Start(tag) | Event::Empty(tag) => {
                if stack.len() >= 128 {
                    return Err("DOCX_SECTION_LAYOUT: nesting limit exceeded".into());
                }
                let mut previous = Vec::new();
                for attr in tag.attributes() {
                    let attr = attr.map_err(|err| err.to_string())?;
                    let key = attr.key.into_inner();
                    let prefix = if key == "xmlns" {
                        ""
                    } else if let Some(name) = key.strip_prefix("xmlns:") {
                        name
                    } else {
                        continue;
                    };
                    let uri = attr
                        .normalized_value_with(
                            XmlVersion::Implicit1_0,
                            1,
                            quick_xml::escape::resolve_xml_entity,
                        )
                        .map_err(|err| err.to_string())?;
                    previous.push((
                        prefix.to_owned(),
                        bindings.insert(prefix.to_owned(), uri.into_owned()),
                    ));
                }
                let kind = entry(
                    stack.last().map(|parent| parent.kind),
                    tag.name().into_inner(),
                    &bindings,
                );
                let frame = Frame {
                    kind,
                    start,
                    previous,
                };
                if !empty {
                    stack.push(frame);
                    continue;
                }
                frame
            }
            Event::End(_) => stack
                .pop()
                .ok_or("DOCX_SECTION_LAYOUT: unmatched closing element")?,
            Event::DocType(_) => return Err("DOCX_SECTION_LAYOUT: unexpected document type".into()),
            Event::Eof if stack.is_empty() => break,
            Event::Eof => return Err("DOCX_SECTION_LAYOUT: truncated document".into()),
            _ => continue,
        };
        if frame.kind == Entry::Section {
            let raw = &xml[frame.start..reader.buffer_position() as usize];
            exact &= expected.get(count).copied() == Some(raw);
            count += 1;
            if let Some(limit) = wanted.get(raw) {
                let group = candidates.entry(raw).or_default();
                if group.len() < *limit {
                    let retained = retain(raw, &bindings, remaining)?;
                    remaining -= retained.len();
                    group.push(retained);
                } else {
                    excess.insert(raw);
                }
            }
        }
        for (prefix, value) in frame.previous.into_iter().rev() {
            if let Some(uri) = value {
                bindings.insert(prefix, uri);
            } else {
                bindings.remove(&prefix);
            }
        }
    }
    exact &= count == expected.len();
    for (raw, group) in &mut candidates {
        if !exact && (excess.contains(*raw) || wanted.get(*raw) != Some(&group.len())
            || group.windows(2).any(|pair| pair[0] != pair[1])) {
            // A repeated byte sequence may inherit different namespace URIs.
            // Do not transfer an arbitrary occurrence to another section.
            group.clear();
        } else {
            group.reverse();
        }
    }
    let scoped: Vec<_> = expected.into_iter().map(|raw| candidates.get_mut(raw).and_then(Vec::pop)).collect();
    Ok(scoped.iter().any(Option::is_some).then_some(scoped))
}

/// Collect candidate prefixes in one pass, including those in QName values
/// and markup-compatibility lists. Never match a suffix of a longer name.
pub(super) fn retain(
    xml: &str,
    inherited: &BTreeMap<String, String>,
    limit: usize,
) -> Result<String, String> {
    if xml.trim().is_empty() {
        return Ok(String::new());
    }
    let root = parse_xml(xml)?;
    let mut keys = BTreeSet::new();
    keys.insert("");
    for token in xml.split(|ch: char| {
        ch.is_ascii() && !ch.is_ascii_alphanumeric() && !matches!(ch, '_' | '-' | '.')
    }) {
        if inherited.contains_key(token) {
            keys.insert(token);
        }
    }
    let mut bindings = BTreeMap::new();
    let error = "DOCX_SECTION_LAYOUT: section namespace budget exceeded";
    let mut remaining = limit.checked_sub(xml.len()).ok_or(error)?;
    for key in keys {
        if root.namespaces.contains_key(key) {
            continue;
        }
        if let Some(uri) = inherited.get(key) {
            remaining = remaining
                .checked_sub(key.len() + uri.len() + 9)
                .ok_or(error)?;
            bindings.insert(key.to_owned(), uri.clone());
        }
    }
    let retained = complete_fragment(xml, &root, &bindings)?;
    if retained.len() > limit {
        return Err(error.into());
    }
    Ok(retained)
}

#[test]
fn section_aliases_follow_the_parent_and_restore_after_each_break() {
    let first = r#"<w:sectPr><d:titlePg/><w:sectPrChange><w:sectPr/></w:sectPrChange></w:sectPr>"#;
    let last = r#"<w:sectPr><d:titlePg/></w:sectPr>"#;
    let xml = format!(
        r#"<w:document xmlns:w="{WORD_NAMESPACE}" xmlns:d="urn:foreign"><w:body>
        <w:p xmlns:d="{STRICT_WORD_NAMESPACE}"><w:pPr>{first}</w:pPr></w:p>
        <w:tbl><w:tr><w:tc><w:p><w:pPr>{last}</w:pPr></w:p></w:tc></w:tr></w:tbl>{last}
        </w:body></w:document>"#
    );
    let sections = from_body(&xml, [first, last].into_iter()).unwrap().unwrap();
    assert!(super::section_title_page(sections[0].as_deref()).unwrap());
    assert!(!super::section_title_page(sections[1].as_deref()).unwrap());
    let moved = from_body(&xml, [last, first].into_iter()).unwrap().unwrap();
    assert_eq!(moved, [sections[1].clone(), sections[0].clone()]);
    assert_eq!(from_body(&xml, [first].into_iter()).unwrap().unwrap(), [sections[0].clone()]);
    let inserted = from_body(&xml, [first, last, last].into_iter()).unwrap().unwrap();
    assert_eq!(inserted, [sections[0].clone(), None, None]);
    assert!(
        retain(
            first,
            &BTreeMap::from([("d".into(), STRICT_WORD_NAMESPACE.into())]),
            first.len()
        )
        .is_err()
    );
}

#[test]
fn current_grid_inherits_rebound_control_scope_and_restores_the_body_prefix() {
    let raw = r#"<w:sectPr><g:docGrid g:type="linesAndChars"/></w:sectPr>"#;
    let xml = format!(r#"<w:document xmlns:w="{WORD_NAMESPACE}" xmlns:g="urn:foreign"><w:body>
        <w:del><w:p><w:pPr>{raw}</w:pPr></w:p></w:del>
        <w:sdt><w:sdtContent xmlns:g="{STRICT_WORD_NAMESPACE}"><w:customXml><w:ins>
          <w:p><w:pPr>{raw}</w:pPr></w:p>
        </w:ins></w:customXml></w:sdtContent></w:sdt>{raw}</w:body></w:document>"#);
    let sections = from_body(&xml, [raw, raw].into_iter()).unwrap().unwrap();
    let grid = |index: usize| super::section_geometry::read(sections[index].as_deref(), &BTreeMap::new())
        .unwrap().unwrap().grid_type;
    assert_eq!(grid(0), Some(2));
    assert_eq!(grid(1), None);
}

#[test]
fn generated_break_only_disables_ambiguous_repeated_bindings() {
    let shared = r#"<w:sectPr><d:titlePg/></w:sectPr>"#;
    let last = r#"<w:sectPr><a:docGrid a:type="lines"/></w:sectPr>"#;
    let xml = format!(r#"<w:document xmlns:w="{WORD_NAMESPACE}"><w:body xmlns:a="{STRICT_WORD_NAMESPACE}">
       <w:p xmlns:d="{WORD_NAMESPACE}"><w:pPr>{shared}</w:pPr></w:p>
       <w:p xmlns:d="urn:foreign"><w:pPr>{shared}</w:pPr></w:p>{last}
       </w:body></w:document>"#);
    let mixed = from_body(&xml, [shared, "<w:sectPr/>", shared, last].into_iter()).unwrap().unwrap();
    assert!(mixed[..3].iter().all(Option::is_none));
    assert_eq!(super::section_geometry::read(mixed[3].as_deref(), &BTreeMap::new()).unwrap().unwrap().grid_type, Some(1));
    assert!(from_body(&xml, [shared].into_iter()).unwrap().is_none());
    let same = xml.replace("urn:foreign", WORD_NAMESPACE);
    let stable = from_body(&same, [shared, shared].into_iter()).unwrap().unwrap();
    assert!(stable.iter().all(|raw| super::section_title_page(raw.as_deref()).unwrap()));
}
