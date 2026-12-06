//! Standard complex IF/PAGE/PAGEREF fields keep drawings outside a complete
//! bound/repeating control or note. PAGEREF names its actual source boundary;
//! it is never replaced with a guessed printed page number.
use super::super::WriteContext;
use super::{PageAnchor, invalid, page_flow};
use crate::{ExportError, opc::Package};
use office_io_common::{
    conditional_format_xml::{self as native, Element},
    document_watermark::{Source, WORD_NS},
    document_watermark_page_flow::{self as flow, PageFlow, Replacement},
};
use std::collections::{BTreeMap, BTreeSet};

#[derive(Clone)]
pub(super) struct Boundary {
    pub rule_id: String,
    pub section_id: String,
    pub page_number: u32,
    pub width: f64,
    pub height: f64,
    pub source_page_number: u32,
    pub page_number_delta: i64,
    pub bookmark_id: u32,
    pub bookmark_name: String,
    pub watermark_offset_x: f64,
    pub watermark_offset_y: f64,
}
#[derive(Default)]
pub(super) struct Plan {
    boundaries: BTreeMap<(String, u32), Boundary>,
    allocated: bool,
}
impl Plan {
    pub fn allocate(
        &mut self,
        anchors: &[PageAnchor],
        context: &mut WriteContext<'_>,
    ) -> Result<(), ExportError> {
        if self.allocated {
            return Err(invalid(
                "conditional header source identities were allocated twice",
            ));
        }
        self.allocated = true;
        for anchor in anchors
            .iter()
            .filter(|anchor| anchor.carrier.as_deref() == Some("headerPageField"))
        {
            anchor
                .header_story
                .as_deref()
                .filter(|story| ["header", "firstPageHeader", "evenPageHeader"].contains(story))
                .ok_or_else(|| invalid("conditional header requires its current story"))?;
            let page_number = anchor
                .page_number
                .filter(|number| (1..=2_147_483_647).contains(number))
                .ok_or_else(|| invalid("conditional header requires its current page cache"))?;
            let (source_page_number, page_number_delta) =
                if let Some(source) = &anchor.note_reference_source {
                    source.validate_geometry(anchor)?;
                    (source.source_page_number, source.page_number_delta)
                } else if let Some(source) = &anchor.note_decoration_source {
                    source.validate_geometry(anchor)?;
                    (source.source_page_number, source.page_number_delta)
                } else {
                    (page_number, 0)
                };
            let (bookmark_id, bookmark_name) = loop {
                let id = context.sequences.next_bookmark;
                context.sequences.next_bookmark = id
                    .checked_add(1)
                    .ok_or_else(|| invalid("conditional source bookmark capacity"))?;
                let name = format!("_OfficeWatermarkPage_{id:08x}");
                if !context.bookmarks.names.contains_native_name(&name) {
                    break (id, name);
                }
            };
            let boundary = Boundary {
                rule_id: anchor.rule_id.clone(),
                section_id: anchor.section_id.clone(),
                page_number,
                width: anchor.width,
                height: anchor.height,
                bookmark_id,
                bookmark_name,
                source_page_number,
                page_number_delta,
                watermark_offset_x: anchor.watermark_offset_x.unwrap_or(0.0),
                watermark_offset_y: anchor.watermark_offset_y.unwrap_or(0.0),
            };
            if self
                .boundaries
                .insert((anchor.rule_id.clone(), anchor.page_index), boundary)
                .is_some()
            {
                return Err(invalid("duplicate conditional source boundary"));
            }
        }
        Ok(())
    }
    pub fn has_sources(&self) -> bool {
        !self.boundaries.is_empty()
    }
    pub fn marker(&self, anchor: &PageAnchor) -> Result<&Boundary, ExportError> {
        if !self.allocated {
            return Err(invalid(
                "conditional header source allocation must precede header writing",
            ));
        }
        self.boundaries
            .get(&(anchor.rule_id.clone(), anchor.page_index))
            .ok_or_else(|| invalid("conditional source bookmark vanished"))
    }
    /// Register all allowed variants in the target section, so a source moving
    /// between odd/even/first pages still has the same native field carrier.
    pub fn for_header(&self, section: &str) -> Vec<Boundary> {
        self.boundaries
            .values()
            .filter(|boundary| boundary.section_id == section)
            .cloned()
            .collect()
    }
}
pub(super) fn source_marker(boundary: &Boundary) -> String {
    format!(
        "<w:bookmarkStart w:id=\"{}\" w:name=\"{}\"/><w:bookmarkEnd w:id=\"{}\"/>",
        boundary.bookmark_id, boundary.bookmark_name, boundary.bookmark_id
    )
}
fn character(kind: &str, dirty: bool, locked: bool) -> String {
    let flags = if kind == "begin" {
        format!(
            " w:dirty=\"{}\" w:fldLock=\"{}\"",
            u8::from(dirty),
            u8::from(locked)
        )
    } else {
        String::new()
    };
    format!("<w:r><w:fldChar w:fldCharType=\"{kind}\"{flags}/></w:r>")
}
fn instruction(text: &str) -> String {
    format!(
        "<w:r><w:instrText xml:space=\"preserve\">{}</w:instrText></w:r>",
        super::super::xml_text(text)
    )
}
fn operand(instruction_text: &str, cache: u32) -> String {
    // An inner field inside the outer instruction emits instrText for its
    // cached operand, matching ECMA-376 §17.16.2's nested IF example.
    format!(
        "{}{}{}{}{}",
        character("begin", true, false),
        instruction(instruction_text),
        character("separate", false, false),
        instruction(&cache.to_string()),
        character("end", false, false)
    )
}
pub(super) fn field(
    boundary: &Boundary,
    argument_drawing: &str,
    result_drawing: &str,
    media_signature: &str,
) -> String {
    // INCLUDEPICTURE's complete embedded result is locked. Its IRI identifies
    // the retained picture; no external image fetch is required to update IF.
    // Do not emit \d, which would discard the stored graphics (§17.16.5.27).
    let picture = format!(
        "{}{}{}<w:r>{argument_drawing}</w:r>{}",
        character("begin", false, true),
        instruction(&format!(
            " INCLUDEPICTURE \"urn:office-studio:watermark-picture:{media_signature}\" "
        )),
        character("separate", false, false),
        character("end", false, false)
    );
    let reference = operand(
        &format!(" PAGEREF {} \\* Arabic ", boundary.bookmark_name),
        boundary.source_page_number,
    );
    let page_reference = if boundary.page_number_delta == 0 {
        reference
    } else {
        let operator = if boundary.page_number_delta > 0 {
            "+"
        } else {
            "-"
        };
        format!(
            "{}{}{}{}{}{}{}",
            character("begin", true, false),
            instruction(" = "),
            reference,
            instruction(&format!(
                " {operator} {} ",
                boundary.page_number_delta.unsigned_abs()
            )),
            character("separate", false, false),
            instruction(&boundary.page_number.to_string()),
            character("end", false, false)
        )
    };
    format!(
        "{}{}{}{}{}{}{}{}{}<w:r>{result_drawing}</w:r>{}",
        character("begin", true, false),
        instruction(" IF "),
        operand(" PAGE \\* Arabic ", boundary.page_number),
        instruction(" = "),
        page_reference,
        instruction(" \""),
        picture,
        instruction("\" \"\" "),
        character("separate", false, false),
        character("end", false, false)
    )
}
fn paragraph_path(
    node: &Element,
    path: &mut Vec<u32>,
    depth: usize,
) -> Result<Option<Vec<u32>>, ExportError> {
    if depth > 64 {
        return Err(invalid("conditional header paragraph nesting"));
    }
    if node.is(WORD_NS, "p") {
        return Ok(Some(path.clone()));
    }
    for (index, child) in node.children.iter().enumerate() {
        path.push(index as u32);
        let found = paragraph_path(child, path, depth + 1)?;
        path.pop();
        if found.is_some() {
            return Ok(found);
        }
    }
    Ok(None)
}
fn minimum_empty_carrier(paragraph: &mut Element) -> bool {
    if !paragraph.text.trim().is_empty()
        || !paragraph.children.iter().all(|node| {
            node.is(WORD_NS, "pPr")
                || node.is(WORD_NS, "r")
                    && node.text.trim().is_empty()
                    && node.children.iter().all(|child| {
                        child.is(WORD_NS, "rPr")
                            || child.is(WORD_NS, "t")
                                && child.text.is_empty()
                                && child.children.is_empty()
                    })
        })
    {
        return false;
    }
    let mut properties = paragraph
        .children
        .iter()
        .find(|node| node.is(WORD_NS, "pPr"))
        .cloned()
        .unwrap_or_else(|| page_flow::element("pPr"));
    for name in ["keepNext", "keepLines", "widowControl", "snapToGrid"] {
        page_flow::replace_property(&mut properties, name, page_flow::value(name, "0"));
    }
    let mut spacing = page_flow::element("spacing");
    for (name, val) in [
        ("before", "0"),
        ("after", "0"),
        ("line", "1"),
        ("lineRule", "exact"),
    ] {
        spacing.set_attr_ns(WORD_NS, &format!("w:{name}"), val);
    }
    page_flow::replace_property(&mut properties, "spacing", spacing);
    let mut mark = properties
        .children
        .iter()
        .find(|node| node.is(WORD_NS, "rPr"))
        .cloned()
        .unwrap_or_else(|| page_flow::element("rPr"));
    for name in ["sz", "szCs"] {
        page_flow::replace_property(&mut mark, name, page_flow::value(name, "2"));
    }
    page_flow::replace_property(&mut properties, "rPr", mark);
    page_flow::order_properties(&mut properties);
    paragraph.replace_children(|node| node.is(WORD_NS, "pPr"), Vec::new());
    paragraph.insert_before(|_| true, properties);
    true
}
pub(super) fn append(
    package: &mut Package,
    path: &str,
    fragments: &[String],
    drawing_ids: Vec<String>,
    source: &mut Source,
) -> Result<(), ExportError> {
    if fragments.is_empty() {
        return Ok(());
    }
    if drawing_ids.iter().collect::<BTreeSet<_>>().len() != drawing_ids.len() {
        return Err(invalid("conditional header drawing identities"));
    }
    package.rewrite_xml(path, |xml| {
        let mut root = native::parse(xml).map_err(ExportError::invalid)?;
        if !root.is(WORD_NS, "hdr") {
            return Err(invalid("conditional field owner must be a header"));
        }
        let original_signature = flow::signature(&root);
        let paragraph_path = paragraph_path(&root, &mut Vec::new(), 0)?
            .ok_or_else(|| invalid("conditional header has no paragraph"))?;
        let original_xml = flow::fragment(&root, &paragraph_path).map_err(ExportError::invalid)?;
        let content = native::parse(&format!(
            "<w:p xmlns:w=\"{WORD_NS}\">{}</w:p>",
            fragments.join("")
        ))
        .map_err(ExportError::invalid)?;
        let empty_story = paragraph_path.len() == 1 && root.children.len() == 1;
        let paragraph =
            flow::owner_mut(&mut root, &paragraph_path).map_err(ExportError::invalid)?;
        // An otherwise empty story supplies only the floating IF artwork.
        // Its inherited text line must not displace the measured table body;
        // the verified inverse keeps the complete original paragraph above.
        if empty_story {
            minimum_empty_carrier(paragraph);
        }
        for child in content.children {
            paragraph.push(child);
        }
        source.page_flows.push(PageFlow {
            part_name: path.into(),
            original_signature,
            projected_signature: flow::signature(&root),
            replacements: vec![Replacement {
                path: paragraph_path,
                projected_count: 1,
                original_xml: Some(original_xml),
            }],
            derived_links: Vec::new(),
            derived_drawing_ids: drawing_ids.clone(),
        });
        Ok(root.render())
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn minimum_empty_carrier_preserves_nonempty_text_and_native_objects() {
        for content in [
            "<w:r><w:t>Author</w:t></w:r>",
            "<w:r><w:t> </w:t></w:r>",
            "<w:r><w:br/></w:r>",
            "<w:r><w:tab/></w:r>",
            "<w:sdt><w:sdtContent/></w:sdt>",
            "<w:bookmarkStart w:id=\"1\" w:name=\"Author\"/>",
        ] {
            let mut paragraph =
                native::parse(&format!("<w:p xmlns:w=\"{WORD_NS}\">{content}</w:p>")).unwrap();
            let before = paragraph.render();
            assert!(!minimum_empty_carrier(&mut paragraph));
            assert_eq!(paragraph.render(), before);
        }
    }

    #[test]
    fn minimum_empty_carrier_retains_native_style_and_unknown_properties() {
        let mut paragraph = native::parse(&format!("<w:p xmlns:w=\"{WORD_NS}\" xmlns:author=\"urn:author\" author:source=\"retained\"><w:pPr><w:pStyle w:val=\"Header\"/><w:spacing w:line=\"300\" w:lineRule=\"auto\"/><author:property/></w:pPr><w:r><w:rPr><w:rFonts w:ascii=\"Georgia\"/><w:sz w:val=\"18\"/></w:rPr><w:t/></w:r></w:p>")).unwrap();
        assert!(minimum_empty_carrier(&mut paragraph));
        let properties = paragraph
            .children
            .iter()
            .find(|node| node.is(WORD_NS, "pPr"))
            .unwrap();
        let spacing = properties
            .children
            .iter()
            .find(|node| node.is(WORD_NS, "spacing"))
            .unwrap();
        assert_eq!(spacing.attribute_ns(WORD_NS, "line"), Some("1"));
        assert_eq!(spacing.attribute_ns(WORD_NS, "lineRule"), Some("exact"));
        assert!(
            properties
                .children
                .iter()
                .any(|node| node.is("urn:author", "property"))
        );
        assert_eq!(
            paragraph.attribute_ns("urn:author", "source"),
            Some("retained")
        );
        assert!(paragraph.render().contains("Georgia"));
        assert!(paragraph.render().contains("w:val=\"18\""));
    }
}

pub(super) fn owner(anchor: &PageAnchor) -> Result<&'static str, ExportError> {
    match anchor.owner.as_str() {
        "document" => Ok("word/document.xml"),
        "footnotes" => Ok("word/footnotes.xml"),
        "endnotes" => Ok("word/endnotes.xml"),
        _ => Err(invalid("conditional source story owner")),
    }
}
