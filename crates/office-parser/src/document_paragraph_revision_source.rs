//! Prove that a Word paragraph mark and its complete content are one change.

use std::collections::BTreeMap;
use std::collections::HashSet;

use quick_xml::Reader;
use quick_xml::XmlVersion;
use quick_xml::events::Event;
use serde_json::Value;
use serde_json::json;

use crate::document_format_sidecar::Element;

fn is_mark(node: &Element) -> bool {
    matches!(node.qualified_name.as_str(), "w:ins" | "w:del")
}

fn change_source_author(node: &Element, xml: &str) -> Option<Option<String>> {
    let mut reader = Reader::from_str(&xml[node.start..node.end]);
    let Ok(Event::Start(tag) | Event::Empty(tag)) = reader.read_event() else {
        return None;
    };
    let mut author_id = None;
    for attribute in tag.attributes() {
        let attribute = attribute.ok()?;
        match attribute.key.as_ref().as_bytes() {
            b"oouserid" => {
                let id = attribute
                    .normalized_value_with(
                        XmlVersion::Implicit1_0,
                        1,
                        quick_xml::escape::resolve_xml_entity,
                    )
                    .ok()?;
                if id.trim().is_empty() || id.len() > 1024 || id.chars().any(char::is_control) {
                    return None;
                }
                author_id = Some(id.into_owned());
            }
            b"w:id" | b"w:author" | b"w:date" | b"xmlns" => {}
            key if key.starts_with(b"xmlns:") => {}
            _ => return None,
        }
    }
    node.text.trim().is_empty().then_some(author_id)
}

/// Duke gives the revisions their owner and checked UTF-16 coordinates. Check
/// direct XML coverage too: text equality alone cannot prove the absence of
/// a field, drawing or nested edit that was suppressed from the visible text.
pub(super) fn evidence(
    root: &Element,
    mark: &Element,
    xml: &str,
    namespaces: &BTreeMap<String, String>,
) -> Option<Value> {
    let mut marks = mark.children.iter().filter(|child| is_mark(child));
    let change = marks.next()?;
    if marks.next().is_some() || !change.children.is_empty() {
        return None;
    }
    let source_author = change_source_author(change, xml)?;
    let tag = change.qualified_name.as_str();
    let mark_id = change.attribute("id")?;
    let body = root
        .children
        .iter()
        .filter(|child| child.qualified_name != "w:pPr")
        .collect::<Vec<_>>();
    if body.len() == 1 && body[0].qualified_name == tag {
        let wrapper = body[0];
        let archived = tag == "w:del";
        if change_source_author(wrapper, xml)? != source_author {
            return None;
        }
        let scope = super::scope(wrapper, namespaces);
        let text_id = wrapper.attribute("id")?;
        let mut ids = HashSet::from([mark_id, text_id]);
        if ids.len() != 2 {
            return None;
        }
        let mut runs = Vec::new();
        let mut nested = Vec::new();
        let mut offset = 0;
        let mut quoted = 0;
        for child in &wrapper.children {
            if child.qualified_name == "w:r" {
                let value = source_run(
                    child,
                    if archived { "w:delText" } else { "w:t" },
                    false,
                    xml,
                    &scope,
                )?;
                let text = value["text"].as_str()?;
                if !text.is_empty() {
                    let units = text.encode_utf16().count();
                    offset += units;
                    quoted += units;
                    runs.push(value);
                }
                continue;
            }
            // ONLYOFFICE x2t 17bd0351, Logic/Annotations.cpp CIns/CDel, reads
            // child CIns/CDel with their own authors. Duke counts every
            // hidden run in its text quote and reports its live offset as zero.
            if !is_mark(child) {
                return None;
            }
            let child_author = change_source_author(child, xml)?;
            let id = child.attribute("id")?;
            if !ids.insert(id) {
                return None;
            }
            let deleted = child.qualified_name == "w:del";
            let child_scope = super::scope(child, &scope);
            let mut content = child
                .children
                .iter()
                .map(|run| {
                    source_run(
                        run,
                        if deleted { "w:delText" } else { "w:t" },
                        archived && !deleted,
                        xml,
                        &child_scope,
                    )
                })
                .collect::<Option<Vec<_>>>()?;
            content.retain(|run| run["text"].as_str().is_some_and(|text| !text.is_empty()));
            let text = content
                .iter()
                .filter_map(|run| run["text"].as_str())
                .collect::<String>();
            if text.is_empty() {
                return None;
            }
            let units = text.encode_utf16().count();
            let end = offset + if deleted { 0 } else { units };
            let mut proof = json!({"sourceId": id, "kind": if deleted { "deletion" } else { "insertion" },
                "author": child.attribute("author"), "date": child.attribute("date"), "text": text,
                "start": offset, "end": end, "runs": content,
                "sourceAuthorId": child_author});
            if archived {
                proof["quotedStart"] = json!(quoted);
                quoted += units;
            }
            nested.push(proof);
            if archived || !deleted {
                runs.extend(content);
            }
            offset = end;
        }
        if runs.is_empty() && nested.is_empty() {
            return None;
        }
        let mut proof = json!({"markSourceId": mark_id, "textSourceId": text_id, "runs": runs,
            "sourceAuthorId": source_author});
        if !nested.is_empty() {
            proof["nested"] = json!(nested);
        }
        Some(proof)
    } else if body
        .iter()
        .all(|run| run_text(run, "w:t", false).is_some_and(|text| text.is_empty()))
    {
        Some(json!({"markSourceId": mark_id, "sourceAuthorId": source_author}))
    } else {
        None
    }
}

fn source_run(
    run: &Element,
    text_tag: &str,
    allow_hidden_insert: bool,
    xml: &str,
    namespaces: &BTreeMap<String, String>,
) -> Option<Value> {
    let text = run_text(run, text_tag, allow_hidden_insert)?;
    let scope = super::scope(run, namespaces);
    Some(
        json!({"text": text, "sourceFormat": super::property(run.child("rPr"), "rPr", xml, None, &scope)}),
    )
}

fn run_text(run: &Element, text_tag: &str, allow_hidden_insert: bool) -> Option<String> {
    if run.qualified_name != "w:r" || !run.text.trim().is_empty() {
        return None;
    }
    let mut text = String::new();
    for child in &run.children {
        match child.qualified_name.as_str() {
            "w:rPr" => {
                if child.children.iter().any(|prop| {
                    matches!(
                        prop.qualified_name.as_str(),
                        "w:rPrChange" | "w:ins" | "w:del"
                    )
                }) {
                    return None;
                }
            }
            tag if (tag == text_tag || allow_hidden_insert && tag == "w:delText")
                && child.children.is_empty() =>
            {
                text.push_str(&child.text)
            }
            "w:tab" if child.children.is_empty() => text.push('\t'),
            "w:br" if child.children.is_empty() && child.attributes.is_empty() => text.push('\n'),
            "w:noBreakHyphen" if child.children.is_empty() => text.push('\u{2011}'),
            "w:softHyphen" if child.children.is_empty() => text.push('\u{00ad}'),
            _ => return None,
        }
    }
    Some(text)
}

/// The revision DTO owns the actual marker. It must not survive as a copy in
/// the retained pPr/rPr once the user accepts or rejects the native change.
pub(super) fn strip_marks(
    properties: &Element,
    mark: &Element,
    xml: &str,
    paragraph_format: &mut Value,
    mark_format: &mut Value,
) {
    let markers = mark
        .children
        .iter()
        .filter(|child| is_mark(child))
        .collect::<Vec<_>>();
    if markers.is_empty() {
        return;
    }
    if markers.len() == mark.children.len() && mark.attributes.is_empty() {
        paragraph_format["propertiesXml"] = json!(format!(
            "{}{}",
            &xml[properties.start..mark.start],
            &xml[mark.end..properties.end]
        ));
        mark_format["propertiesXml"] = json!("<w:rPr/>");
    } else {
        let clean = |node: &Element| {
            let mut out = String::new();
            let mut from = node.start;
            for marker in &markers {
                out.push_str(&xml[from..marker.start]);
                from = marker.end;
            }
            out.push_str(&xml[from..node.end]);
            out
        };
        paragraph_format["propertiesXml"] = json!(clean(properties));
        mark_format["propertiesXml"] = json!(clean(mark));
    }
}

#[cfg(test)]
mod tests {
    use std::collections::BTreeMap;

    use serde_json::Value;

    use crate::document_format_sidecar;

    fn proof(body: &str, deleted: bool) -> Option<Value> {
        let tag = if deleted { "del" } else { "ins" };
        let xml = format!(
            "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:pPr><w:rPr><w:{tag} w:id=\"1\" w:author=\"First\"/></w:rPr></w:pPr><w:{tag} w:id=\"2\" w:author=\"First\">{body}</w:{tag}></w:p>"
        );
        let root = document_format_sidecar::parse_xml(&xml).expect("fixture XML");
        let mark = root
            .child("pPr")
            .and_then(|node| node.child("rPr"))
            .expect("paragraph mark");
        super::evidence(&root, mark, &xml, &BTreeMap::new())
    }

    #[test]
    fn nested_text_proof_tracks_visible_utf16_and_keeps_removed_run_properties() {
        let value = proof("<w:r><w:t>A🙂</w:t></w:r><w:del w:id=\"3\" w:author=\"Second\"><w:r><w:rPr><w:lang w:val=\"ja-JP\"/></w:rPr><w:delText>Old</w:delText></w:r></w:del><w:ins w:id=\"4\" w:author=\"Third\"><w:r><w:t>new</w:t></w:r></w:ins>", false).expect("one nested text layer");
        assert_eq!(value["nested"][0]["start"], 3);
        assert_eq!(value["nested"][0]["end"], 3);
        assert_eq!(value["nested"][1]["start"], 3);
        assert_eq!(value["nested"][1]["end"], 6);
        assert_eq!(
            value["runs"].as_array().expect("visible source runs").len(),
            2
        );
        assert!(
            value["nested"][0]["runs"][0]["sourceFormat"]["propertiesXml"]
                .as_str()
                .is_some_and(|xml| xml.contains("ja-JP")),
            "unknown properties stay with the removed text"
        );
    }

    #[test]
    fn deleted_paragraph_keeps_quoted_and_archived_utf16_ranges_separate() {
        let value = proof(
            concat!(
                r#"<w:r><w:delText>A&#x1f642;</w:delText></w:r>"#,
                r#"<w:del w:id="3" w:author="Second" oouserid="owner&amp;2"><w:r><w:rPr><w:b/></w:rPr><w:delText>Old</w:delText></w:r></w:del>"#,
                r#"<w:ins w:id="4" w:author="Third"><w:r><w:t>x</w:t></w:r></w:ins>"#,
                r#"<w:r><w:delText>C</w:delText></w:r>"#,
            ),
            true,
        )
        .expect("one supported archived revision layer");
        let runs = value["runs"].as_array().expect("quoted runs");
        assert_eq!(
            runs.iter()
                .map(|run| run["text"].as_str().expect("run text"))
                .collect::<String>(),
            "A\u{1f642}OldxC"
        );
        let children = value["nested"].as_array().expect("independent changes");
        assert_eq!(children[0]["quotedStart"], 3);
        assert_eq!(children[0]["start"], 3);
        assert_eq!(children[0]["end"], 3);
        assert_eq!(children[0]["sourceAuthorId"], "owner&2");
        assert_eq!(children[1]["quotedStart"], 6);
        assert_eq!(children[1]["start"], 3);
        assert_eq!(children[1]["end"], 4);
    }

    #[test]
    fn unsupported_nested_owners_are_retained_without_whole_paragraph_promotion() {
        for body in [
            "<w:del w:id=\"3\"><w:ins w:id=\"4\"><w:r><w:t>A</w:t></w:r></w:ins></w:del>",
            "<w:ins w:id=\"3\"><w:r><w:drawing/></w:r></w:ins>",
            "<w:ins w:id=\"3\"><w:r><w:rPr><w:rPrChange w:id=\"4\"/></w:rPr><w:t>A</w:t></w:r></w:ins>",
            "<w:ins w:id=\"2\"><w:r><w:t>A</w:t></w:r></w:ins>",
        ] {
            assert!(
                proof(body, false).is_none(),
                "unrepresented nested content cannot be promoted: {body}"
            );
        }
        assert!(
            proof(
                r#"<w:del w:id="3"><w:ins w:id="4"><w:r><w:t>A</w:t></w:r></w:ins></w:del>"#,
                true
            )
            .is_none(),
            "a deeper deleted-paragraph tree remains unresolved"
        );
    }
}
