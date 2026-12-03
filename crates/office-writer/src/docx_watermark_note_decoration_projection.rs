//! Native special stories cannot themselves overflow. Retain their complete
//! source and project each real invocation into its consuming normal note.
use super::super::{NoteKind, WriteContext, get, note_writer, slice_utf16, text_fields};
use super::{PageAnchor, invalid, table_member_blocks};
use crate::ExportError;
use office_io_common::{
    conditional_format_xml::{self as native, Element},
    document_watermark::WORD_NS,
    document_watermark_page_flow::{self as flow, Replacement},
};
use serde::Deserialize;
use serde_json::Value;
use std::collections::{BTreeMap, BTreeSet};

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub(super) struct Projection {
    note_kind: String,
    note_id: String,
    decoration: String,
    fragments: Vec<Fragment>,
}
#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct Fragment {
    page_index: u32,
    page_number: u32,
    line_top: f64,
    height: f64,
    block_id: String,
    offset: usize,
}
#[derive(Default)]
pub(super) struct Plan {
    invocations: BTreeMap<i64, Vec<i64>>,
}
impl Plan {
    pub fn register(
        &mut self,
        projections: Vec<Projection>,
        model: &Value,
        context: &WriteContext<'_>,
        anchors: &[PageAnchor],
    ) -> Result<(), ExportError> {
        if projections.len() > 4096 {
            return Err(invalid("note decoration invocation budget"));
        }
        if !projections.is_empty()
            && !projections.iter().any(|projection| {
                projection.fragments.len() > 1
                    && anchors.iter().any(|anchor| {
                        projection
                            .fragments
                            .iter()
                            .any(|fragment| anchor.page_index == fragment.page_index)
                    })
            })
        {
            return Err(invalid(
                "note decoration overflow has no requested physical page",
            ));
        }
        let settings = get(get(model, "noteSettings"), "footnote");
        let blocks = get(get(settings, "separator"), "blocks").as_array();
        let mut destinations = BTreeSet::new();
        for projection in projections {
            let blocks =
                blocks.ok_or_else(|| invalid("note decoration author blocks disappeared"))?;
            if projection.note_kind != "footnote"
                || projection.decoration != "separator"
                || projection.note_id.is_empty()
                || projection.note_id.len() > 4096
                || projection.fragments.is_empty()
                || projection.fragments.len() > 4096
            {
                return Err(invalid("note decoration projection identity/fragments"));
            }
            let note = get(model, "footnotes")
                .as_object()
                .and_then(|notes| notes.get(&projection.note_id))
                .or_else(|| {
                    get(model, "footnotes").as_array().and_then(|notes| {
                        notes.iter().find(|note| {
                            get(note, "id").as_str() == Some(projection.note_id.as_str())
                        })
                    })
                })
                .ok_or_else(|| invalid("note decoration projection normal note vanished"))?;
            if get(note, "id").as_str() != Some(projection.note_id.as_str()) {
                return Err(invalid("note decoration projection normal note identity"));
            }
            let id = *context
                .note_ids
                .get(&(NoteKind::Footnote, projection.note_id.clone()))
                .ok_or_else(|| invalid("note decoration projection native note allocation"))?;
            if !destinations.insert(id) {
                return Err(invalid("duplicate note decoration destination"));
            }
            let mut members = BTreeSet::new();
            table_member_blocks(blocks, &mut members, 0)?;
            let paragraphs = text_fields::story_paragraphs(blocks)?
                .into_iter()
                .map(|paragraph| (paragraph.id.clone(), paragraph))
                .collect::<BTreeMap<_, _>>();
            let mut previous = None;
            for fragment in &projection.fragments {
                if fragment.page_index >= 40_000
                    || !(1..=2_147_483_647).contains(&fragment.page_number)
                    || !fragment.line_top.is_finite()
                    || !(0.0..=1e6).contains(&fragment.line_top)
                    || !fragment.height.is_finite()
                    || !(0.0..=1e6).contains(&fragment.height)
                    || previous.is_some_and(|page| fragment.page_index <= page)
                    || !members.contains(fragment.block_id.as_str())
                    || paragraphs.get(&fragment.block_id).map_or(
                        fragment.offset != 0,
                        |paragraph| {
                            slice_utf16(&paragraph.text, fragment.offset, fragment.offset).is_none()
                        },
                    )
                {
                    return Err(invalid("note decoration projection source/page/geometry"));
                }
                previous = Some(fragment.page_index);
            }
            let source =
                note_writer::active_decoration_id(settings, NoteKind::Footnote, "separator")?;
            self.invocations.entry(source).or_default().push(id);
        }
        Ok(())
    }
    pub fn has_pending(&self) -> bool {
        !self.invocations.is_empty()
    }
    pub fn project(
        &self,
        part: &str,
        root: &mut Element,
        original: &Element,
        replacements: &mut Vec<Replacement>,
        parent: &mut super::page_flow::Plan,
    ) -> Result<(), ExportError> {
        if part != "word/footnotes.xml" || self.invocations.is_empty() {
            return Ok(());
        }
        let mut replaced = BTreeSet::new();
        for (source, notes) in &self.invocations {
            let source_index = unique_note(root, *source, Some("separator"))?;
            let mut prefix = super::page_flow::element("footnote");
            for child in 0..root.children[source_index].children.len() {
                prefix.push(
                    native::parse(
                        &flow::fragment(root, &[source_index as u32, child as u32])
                            .map_err(ExportError::invalid)?,
                    )
                    .map_err(ExportError::invalid)?,
                );
            }
            for (invocation, note) in notes.iter().enumerate() {
                let index = unique_note(root, *note, None)?;
                let mut occurrence = prefix.clone();
                if invocation > 0 {
                    parent.remap_repeated_identities(&mut occurrence)?;
                }
                let note = &mut root.children[index];
                flow::splice(note, 0, 0, occurrence.children).map_err(ExportError::invalid)?;
                replaced.insert(index as u32);
            }
            let note = &mut root.children[source_index];
            let count = note.children.len();
            flow::splice(note, 0, count, vec![empty_story_carrier()])
                .map_err(ExportError::invalid)?;
            replaced.insert(source_index as u32);
        }
        // Empty special stories have zero extent in the author layout. A
        // hidden paragraph mark prevents Word's inherited continuation-notice
        // line from reserving 24pt. No author glyph or object is hidden.
        for (index, note) in root.children.iter_mut().enumerate() {
            if note.is(WORD_NS, "footnote")
                && note.attribute_ns(WORD_NS, "type").is_some()
                && empty_author_story(note)
            {
                let count = note.children.len();
                flow::splice(note, 0, count, vec![empty_story_carrier()])
                    .map_err(ExportError::invalid)?;
                replaced.insert(index as u32);
            }
        }
        replacements.retain(|patch| {
            patch
                .path
                .first()
                .is_none_or(|index| !replaced.contains(index))
        });
        for index in replaced {
            replacements.push(Replacement {
                path: vec![index],
                projected_count: 1,
                original_xml: Some(
                    flow::fragment(original, &[index]).map_err(ExportError::invalid)?,
                ),
            });
        }
        Ok(())
    }
}
fn unique_note(root: &Element, id: i64, note_type: Option<&str>) -> Result<usize, ExportError> {
    let matches = root
        .children
        .iter()
        .enumerate()
        .filter(|(_, node)| {
            node.is(WORD_NS, "footnote")
                && node
                    .attribute_ns(WORD_NS, "id")
                    .and_then(|id| id.parse::<i64>().ok())
                    == Some(id)
                && node.attribute_ns(WORD_NS, "type") == note_type
        })
        .map(|(index, _)| index)
        .collect::<Vec<_>>();
    match matches.as_slice() {
        [index] => Ok(*index),
        _ => Err(invalid("note decoration projection native owner identity")),
    }
}
fn empty_author_story(node: &Element) -> bool {
    if ["pPr", "rPr"].iter().any(|name| node.is(WORD_NS, name)) {
        return true;
    }
    if node.is(WORD_NS, "t") {
        return node.text.is_empty() && node.children.is_empty();
    }
    if !["footnote", "p", "r"]
        .iter()
        .any(|name| node.is(WORD_NS, name))
        || !node.text.trim().is_empty()
    {
        return false;
    }
    node.children.iter().all(empty_author_story)
}
fn empty_story_carrier() -> Element {
    let mut paragraph = super::page_flow::element("p");
    let mut properties = super::page_flow::element("pPr");
    let mut spacing = super::page_flow::element("spacing");
    for (name, value) in [
        ("before", "0"),
        ("after", "0"),
        ("line", "1"),
        ("lineRule", "exact"),
    ] {
        spacing.set_attr_ns(WORD_NS, &format!("w:{name}"), value);
    }
    properties.push(spacing);
    let mut mark = super::page_flow::element("rPr");
    mark.push(super::page_flow::element("vanish"));
    mark.push(super::page_flow::value("sz", "2"));
    mark.push(super::page_flow::value("szCs", "2"));
    properties.push(mark);
    paragraph.push(properties);
    paragraph
}
