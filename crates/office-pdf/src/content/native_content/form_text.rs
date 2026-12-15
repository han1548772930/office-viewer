//! Resolve nested text to its outermost paint, preserving repeated Form instances.
use std::collections::BTreeMap;

use lopdf::content::Operation;
use lopdf::{Document, ObjectId};

use super::{NativeFonts, PdfContentObjectKind, PdfError};

pub(in crate::content) struct Record {
    pub(in crate::content) id: String,
    pub(in crate::content) text: String,
    pub(in crate::content) join_previous: bool,
    pub(in crate::content) starts_paint: bool,
}

#[derive(Default)]
struct TextFlow {
    previous: Option<(f64, f64, f64, f64)>,
}

impl TextFlow {
    fn push(
        &mut self,
        target: &super::NativeTarget,
        frame: [f64; 4],
        rotation: i32,
        unit: f64,
    ) -> bool {
        let object = &target.object;
        let [left, bottom, right, top] = super::physical_text_box(object.bounds, frame, rotation);
        let angle = (f64::from(rotation) - object.angle).to_radians();
        let (sin, cos) = angle.sin_cos();
        // Project the centre, not the corners of the unrotated editor bounds.
        let x = (left + right) * 0.5;
        let y = (bottom + top) * 0.5;
        let along = x * cos + y * sin;
        let across = y * cos - x * sin + (top - bottom) * 0.5;
        let half = (right - left) * 0.5;
        let previous = self.previous.take();
        self.previous = Some((along + half, across, object.font_size, angle));
        previous.is_some_and(|(end, baseline, size, prior)| {
            let gap = (along - half - end) * unit;
            (angle - prior).cos() > 1.0 - 1e-12
                && (across - baseline).abs() * unit < size * 0.1
                && gap >= -size * 0.1
                && gap <= size * 0.2
        })
    }
}

/// Retain the native paint order across font changes and Form instances.
pub(in crate::content) fn page_records(
    document: &Document,
    page: ObjectId,
    working_bytes: usize,
) -> Result<Vec<Record>, PdfError> {
    let mut fonts = NativeFonts::new(working_bytes);
    let frame = crate::document::page_tree::visible_page_box(document, page)?;
    let geometry = crate::document::page_tree::page_geometry(document, page)?;
    let unit = geometry.width / (frame[2] - frame[0]);
    let mut flow = TextFlow::default();
    let mut records = Vec::new();
    for target in super::read_page(document, page, None, working_bytes, &mut fonts)? {
        if target.object.kind != PdfContentObjectKind::Text || target.sources.is_empty() {
            flow.previous = None;
            continue;
        }
        records.push(Record {
            join_previous: flow.push(&target, frame, geometry.rotation, unit),
            id: target.object.id,
            text: target.object.text,
            starts_paint: true,
        });
    }
    Ok(records)
}

pub(in crate::content) fn instances<'a>(
    document: &Document,
    page: ObjectId,
    mut scanned: impl Iterator<Item = &'a Operation>,
    working_bytes: usize,
) -> Result<BTreeMap<usize, Vec<Record>>, PdfError> {
    let mut fonts = NativeFonts::new(working_bytes);
    let mut remaining = working_bytes / 8;
    let mut paints = BTreeMap::<_, Vec<Record>>::new();
    let frame = crate::document::page_tree::visible_page_box(document, page)?;
    let geometry = crate::document::page_tree::page_geometry(document, page)?;
    let unit = geometry.width / (frame[2] - frame[0]);
    let mut flow = TextFlow::default();
    for target in super::read_page(document, page, None, working_bytes, &mut fonts)? {
        if target.object.kind != PdfContentObjectKind::Text {
            flow.previous = None;
            continue;
        }
        let Some(source) = target.sources.first() else {
            flow.previous = None;
            continue;
        };
        if source.path.operations.len() < 2 {
            flow.previous = None;
            continue;
        }
        let mut path = source.path.clone();
        path.operations.truncate(1);
        let join_previous = flow.push(&target, frame, geometry.rotation, unit);
        let id = target.object.id;
        let text = target.object.text;
        remaining = remaining
            .checked_sub(id.len() + text.len() + path.root.len() + 192)
            .ok_or(PdfError::Limit)?;
        let records = paints.entry(path).or_default();
        records.push(Record {
            id,
            text,
            join_previous,
            starts_paint: records.is_empty(),
        });
    }
    let mut result = BTreeMap::<usize, Vec<Record>>::new();
    let mut adjacent = None;
    if paints.is_empty() {
        return Ok(result);
    }
    let mut position = 0;
    let mut limit = super::MAX_PAGE_BYTES.min(working_bytes / 4);
    for root in super::roots(document, page)? {
        let content = super::decode(root.stream, &mut limit)?;
        let ids = super::operation_ids(root.stream, content.operations.len())?;
        for (op, identity) in content.operations.iter().zip(ids) {
            if scanned
                .next()
                .is_none_or(|candidate| !super::same_operation(candidate, op))
            {
                return Err(PdfError::Invalid("PDF Form paint order changed"));
            }
            if op.operator == "Do"
                && let Some(identity) = identity
                && let Some(records) = paints.remove(&root.path.child(identity))
            {
                // Preserve paint order even when the graphics state is saved,
                // translated and restored around each invocation.
                let first = adjacent
                    .filter(|_| records[0].join_previous)
                    .unwrap_or(position);
                result.entry(first).or_default().extend(records);
                adjacent = Some(first);
            } else if !matches!(op.operator.as_str(), "q" | "Q" | "cm") {
                adjacent = None;
            }
            position += 1;
        }
    }
    if !paints.is_empty() || scanned.next().is_some() {
        return Err(PdfError::Invalid("Missing PDF Form paint"));
    }
    Ok(result)
}

#[cfg(test)]
mod tests {
    use crate::content::text_edit;
    use crate::document::page_tree;
    use serde_json::{self, json};

    #[test]
    fn rotated_run_joins_only_on_the_same_writing_axis() {
        const SOURCE: &[u8] = include_bytes!(
            "../../../../../tests/fixtures/pdf-native-import-editing/native-import.pdf"
        );
        let document = page_tree::load_pdf(SOURCE, 64 * 1024 * 1024).expect("source document");
        let page = document.get_pages()[&1];
        let mut fonts = super::NativeFonts::new(64 * 1024 * 1024);
        let mut target =
            super::super::read_page(&document, page, None, 64 * 1024 * 1024, &mut fonts)
                .expect("read target")
                .remove(0);
        let mut flow = super::TextFlow::default();
        let frame = [0., 0., 100., 100.];
        target.object.angle = 90.0;
        target.object.bounds = [0.2, 0.25, 0.4, 0.35];
        assert!(!flow.push(&target, frame, 0, 1.), "start of a text run");
        target.object.bounds = [0.2, 0.45, 0.4, 0.55];
        assert!(
            flow.push(&target, frame, 0, 1.),
            "adjacent on the rotated baseline"
        );
        target.object.angle = 270.;
        assert!(
            !flow.push(&target, frame, 0, 1.),
            "opposite directions are distinct runs"
        );
    }

    #[test]
    fn ordinal_in_reused_form_only_updates_the_matching_live_instance() {
        const SOURCE: &[u8] = include_bytes!(
            "../../../../../tests/fixtures/pdf-native-import-editing/native-import.pdf"
        );
        const MEMORY: usize = 64 * 1024 * 1024;
        let doc = page_tree::load_pdf(SOURCE, MEMORY).unwrap();
        let page = page_tree::source_pages(&doc, page_tree::page_root(&doc).unwrap()).unwrap()[0];
        let mut fonts = super::NativeFonts::new(MEMORY);
        let records: Vec<_> = super::super::read_page(&doc, page, None, MEMORY, &mut fonts)
            .unwrap()
            .into_iter()
            .filter(|target| target.object.text == "Shared form text")
            .map(|target| target.object.id)
            .collect();
        assert_eq!(records.len(), 2);
        for (locked, stale) in [(false, false), (true, false), (false, true)] {
            let source = if stale {
                "Different"
            } else {
                "Shared form text"
            };
            let request: text_edit::PageTextEditRequest = serde_json::from_value(json!({
                "sourceIndex": 0,
                "edits": [{"query":"Shared form text","replacement":"Updated",
                    "matchCase":true,"wholeWord":false,"occurrence":1,
                    "joinAdjacentShows":true,"joinFontChanges":true}],
                "objects":[
                    {"id":"first","text":"Shared form text","sourceObjectId":records[0]},
                    {"id":"second","text":source,"sourceObjectId":records[1]}
                ],
                "protectedSourceIds": if locked { vec![&records[1]] } else { vec![] }
            }))
            .unwrap();
            let output = serde_json::to_value(
                text_edit::validate_text_edits(Some(SOURCE), &[request], MEMORY).unwrap(),
            )
            .unwrap();
            assert_eq!(output[0]["count"], 0);
            if locked || stale {
                assert_eq!(output[0]["objects"], json!([]));
            } else {
                assert_eq!(output[0]["objects"][0]["id"], "second");
                assert_eq!(output[0]["objects"][0]["text"], "Updated");
                assert_eq!(output[0]["objects"].as_array().unwrap().len(), 1);
            }
        }
    }
}
