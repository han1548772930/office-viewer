//! Apply regenerated native directory paragraph styles without replaying their old cache.

use std::collections::BTreeMap;

use serde_json::Value;

use super::super::source_xml;
use super::{Content, Element, SourceStyles, WORD_NAMESPACE, get, parse_xml, story};

const PARAGRAPH_ORDER: &[&str] = &[
    "pStyle",
    "keepNext",
    "keepLines",
    "pageBreakBefore",
    "framePr",
    "widowControl",
    "numPr",
    "suppressLineNumbers",
    "pBdr",
    "shd",
    "tabs",
    "suppressAutoHyphens",
    "kinsoku",
    "wordWrap",
    "overflowPunct",
    "topLinePunct",
    "autoSpaceDE",
    "autoSpaceDN",
    "bidi",
    "adjustRightInd",
    "snapToGrid",
    "spacing",
    "ind",
    "contextualSpacing",
    "mirrorIndents",
    "suppressOverlap",
    "jc",
    "textDirection",
    "textAlignment",
    "textboxTightWrap",
    "outlineLvl",
    "divId",
    "cnfStyle",
    "rPr",
    "sectPr",
    "pPrChange",
];

fn invalid(message: &str) -> String {
    format!("DOCX_TOC_PARAGRAPH_FORMAT_INVALID: {message}")
}

fn name(value: &str) -> String {
    value
        .chars()
        .filter(|character| !character.is_whitespace())
        .collect::<String>()
        .to_lowercase()
}

fn order_properties(root: &mut Element) {
    let mut known: Vec<Element> = root
        .children()
        .filter(|node| {
            node.namespace == WORD_NAMESPACE && PARAGRAPH_ORDER.contains(&node.local.as_str())
        })
        .cloned()
        .collect();
    known.sort_by_key(|node| {
        PARAGRAPH_ORDER
            .iter()
            .position(|local| *local == node.local)
            .unwrap_or(usize::MAX)
    });
    let mut ordered = known.into_iter();
    for content in &mut root.content {
        if matches!(content, Content::Element(node) if node.namespace == WORD_NAMESPACE && PARAGRAPH_ORDER.contains(&node.local.as_str()))
        {
            if let Some(node) = ordered.next() {
                *content = Content::Element(node);
            }
        }
    }
}

fn native_tabs(original: &Element, block: &Value) -> Result<Option<Element>, String> {
    if original
        .children()
        .filter(|node| node.is_word("tabs"))
        .count()
        > 1
    {
        return Err(invalid(
            "the old directory paragraph has duplicate tab containers",
        ));
    }
    let metadata = get(block, "metadata");
    let style = get(get(get(metadata, "source"), "details"), "style");
    let Some(raw) = style.get("tabStops") else {
        return Ok(None);
    };
    let stops = raw
        .as_array()
        .ok_or_else(|| invalid("resolved native tab stops must be an array"))?;
    if stops.len() > 16_384 {
        return Err(invalid("resolved native tab stops exceed the budget"));
    }
    let mut tabs = original
        .child("tabs")
        .cloned()
        .unwrap_or_else(|| Element::word("tabs"));
    let mut previous = BTreeMap::new();
    for stop in tabs.children().filter(|node| node.is_word("tab")) {
        let position = stop
            .attribute("pos")
            .and_then(|value| value.parse::<i64>().ok())
            .ok_or_else(|| invalid("an old native tab has no integer position"))?;
        if previous.insert(position, stop.clone()).is_some() {
            return Err(invalid("old native tab positions are duplicated"));
        }
    }
    tabs.content
        .retain(|node| !matches!(node, Content::Element(node) if node.is_word("tab")));
    let mut resolved = BTreeMap::new();
    for stop in stops {
        let position = get(stop, "positionTwips")
            .as_i64()
            .filter(|position| i32::try_from(*position).is_ok())
            .ok_or_else(|| invalid("a resolved native tab has no supported integer position"))?;
        let clear = match stop.get("clear") {
            None => false,
            Some(Value::Bool(value)) => *value,
            _ => return Err(invalid("a tab clear flag must be boolean")),
        };
        let alignment = match get(stop, "alignment").as_str() {
            _ if clear => "clear",
            None | Some("left") => "left",
            Some(value @ ("right" | "center" | "decimal" | "bar" | "clear")) => value,
            _ => return Err(invalid("a native directory tab alignment is unsupported")),
        };
        let leader = match get(stop, "leader").as_str() {
            None => "none",
            Some(value @ ("none" | "dot" | "hyphen" | "underscore" | "heavy" | "middleDot")) => value,
            _ => return Err(invalid("a native directory tab leader is unsupported")),
        };
        let mut node = previous
            .remove(&position)
            .unwrap_or_else(|| Element::word("tab"));
        node.set_word_attribute("pos", position.to_string());
        node.set_word_attribute("val", alignment);
        node.set_word_attribute("leader", leader);
        if resolved.insert(position, node).is_some() {
            return Err(invalid("resolved native tab positions are duplicated"));
        }
    }
    tabs.content
        .extend(resolved.into_values().map(Content::Element));
    Ok((!tabs.content.is_empty()).then_some(tabs))
}

impl SourceStyles {
    fn ensure_generated_toc_style(&mut self, id: &str, expected: &str) -> Result<(), String> {
        let root = parse_xml(&self.generated, true)?;
        if let Some(style) = root
            .children()
            .find(|node| node.is_word("style") && node.attribute("styleId") == Some(id))
        {
            let actual = style
                .child("name")
                .and_then(|node| node.attribute("val"))
                .unwrap_or(id);
            if style.attribute("type") != Some("paragraph") || name(actual) != expected {
                return Err(invalid(
                    "the fallback directory style collides with another generated style",
                ));
            }
            return Ok(());
        }
        if self.used_ids.contains(&id.to_ascii_lowercase()) {
            return Err(invalid("the fallback directory style ID is already owned"));
        }
        let mut style = Element::word("style");
        style.set_word_attribute("type", "paragraph");
        style.set_word_attribute("styleId", id);
        let mut label = Element::word("name");
        label.set_word_attribute("val", expected);
        style.content.push(Content::Element(label));
        let rendered = style.render(None);
        if !self.generated.contains("</w:styles>") {
            return Err(invalid("the generated style resource has no closing root"));
        }
        self.generated =
            self.generated
                .replacen("</w:styles>", &format!("{rendered}</w:styles>"), 1);
        self.used_ids.insert(id.to_ascii_lowercase());
        Ok(())
    }

    /// Only the current paragraph takes this path. A tracked previous pPr uses
    /// its original independent style and tab stops.
    pub(in super::super) fn native_toc_paragraph_properties(
        &mut self,
        generated: &str,
        block: &Value,
    ) -> Result<Option<String>, String> {
        let metadata = get(block, "metadata");
        let toc = get(metadata, "documentToc");
        let context = get(toc, "numberingTabContext");
        if get(context, "resolvedParagraphFormatting").as_bool() != Some(true) {
            return Ok(None);
        }
        let level = get(toc, "level")
            .as_u64()
            .filter(|level| (1..=9).contains(level))
            .ok_or_else(|| invalid("the directory level is invalid"))?;
        let id = get(context, "paragraphStyleId")
            .as_str()
            .filter(|id| {
                !id.trim().is_empty() && id.len() <= 256 && !id.chars().any(char::is_control)
            })
            .ok_or_else(|| invalid("the resolved directory style ID is invalid"))?;
        if get(toc, "role").as_str() != Some("entry")
            || get(block, "type").as_str() != Some("paragraph")
            || get(context, "resetEntryParagraphFormatting").as_bool() != Some(true)
            || get(get(toc, "native"), "fieldId")
                .as_str()
                .is_none_or(|id| id.trim().is_empty())
        {
            return Err(invalid(
                "resolved directory formatting has no current native entry owner",
            ));
        }
        if let Some(error) = &self.source_error {
            return Err(error.clone());
        }
        let expected = format!("toc{level}");
        let retained = self
            .source
            .as_ref()
            .and_then(|source| source.styles.get(id));
        let has_retained = retained.is_some();
        if let Some(style) = retained {
            let actual = style
                .child("name")
                .and_then(|node| node.attribute("val"))
                .unwrap_or(id);
            if style.attribute("type") != Some("paragraph")
                || name(actual) != expected && name(id) != expected
            {
                return Err(invalid(
                    "the resolved directory style does not match its level",
                ));
            }
        } else if id != format!("TOC{level}") {
            return Err(invalid(
                "the resolved directory style resource was not retained",
            ));
        }
        let original = story::read_properties(story::metadata_source_format(block), "pPr")?
            .unwrap_or_else(|| Element::word("pPr"));
        let tabs = native_tabs(&original, block)?;
        let mut seed = Element::word("pPr");
        seed.attributes = original.attributes.clone();
        seed.content = original.content.into_iter().filter(|node| matches!(node, Content::Element(node) if node.namespace != WORD_NAMESPACE || node.is_word("sectPr"))).collect();
        let mut result = if has_retained {
            self.resolved_story_paragraph(&seed, Some(id))?
        } else {
            self.ensure_generated_toc_style(id, &expected)?;
            let mut reference = Element::word("pStyle");
            reference.set_word_attribute("val", id);
            seed.content.insert(0, Content::Element(reference));
            seed
        };
        let current = story::generated_properties(generated, "pPr")?;
        story::overlay_properties(
            &mut result,
            &current,
            &[
                "jc",
                "bidi",
                "ind",
                "spacing",
                "contextualSpacing",
                "wordWrap",
                "snapToGrid",
                "numPr",
            ],
        );
        result
            .content
            .retain(|node| !matches!(node, Content::Element(node) if node.is_word("tabs")));
        if let Some(tabs) = tabs {
            result.content.push(Content::Element(tabs));
        }
        story::apply_pagination(&mut result, get(block, "style"), metadata)?;
        order_properties(&mut result);
        source_xml::validate_namespace_bindings(
            &result,
            &BTreeMap::from([("w".into(), WORD_NAMESPACE.into())]),
        )?;
        Ok(Some(result.render(None)))
    }
}
