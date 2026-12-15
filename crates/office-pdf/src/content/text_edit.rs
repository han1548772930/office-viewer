//! Native edits of PDF text-showing operators. The source glyph encoding is
//! preserved and every modified string must be representable in that font.

use std::collections::{BTreeMap, BTreeSet};
use std::ops::Range;

use lopdf::content::{Content, Operation};
use lopdf::{Dictionary, Document, Encoding, Object, ObjectId, Stream};
use regex::{self, Regex, RegexBuilder};
use serde::{Deserialize, Serialize};

use crate::content::content_objects::{self, PdfNativeContentObject};
use crate::content::native_content::{self, SourceStreamIdentity, form_text};
use crate::document::page_tree::PdfError;

const MAX_PAGE_BYTES: usize = 8 * 1024 * 1024;
const MAX_EDIT_BYTES: usize = 64 * 1024;
const MAX_PAGE_EDITS: usize = 128;
const MAX_REPLACEMENTS: usize = 16_000;
const MAX_PAGE_REPLACEMENT_TARGETS: usize = 65_536;

/// Find and replace within the native text-showing operators of a page.
/// Occurrences are counted in the PDF content stream's order, starting at zero.
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfTextEdit {
    pub query: String,
    pub replacement: String,
    pub match_case: bool,
    pub whole_word: bool,
    #[serde(default)]
    pub occurrence: Option<usize>,
    #[serde(default)]
    pub expected_count: Option<usize>,
    /// Match only original text outside the page's managed object layer.
    #[serde(default)]
    pub unmanaged_source_only: bool,
    /// New edits can match a continuous source text run. Older
    /// snapshots count each showing operator separately and must replay as is.
    #[serde(default)]
    pub join_adjacent_shows: bool,
    /// Preserve the old run boundaries when replaying earlier snapshots.
    #[serde(default)]
    pub join_font_changes: bool,
    /// Permit non-positioning style changes and same-direction vertical fonts.
    #[serde(default)]
    pub join_text_styles: bool,
    /// Join geometrically continuous, adjacent Form paints for an ordinal edit.
    #[serde(default)]
    pub join_form_paints: bool,
}

impl PdfTextEdit {
    pub fn new(query: String, replacement: String, match_case: bool, whole_word: bool) -> Self {
        Self {
            query,
            replacement,
            match_case,
            whole_word,
            occurrence: None,
            expected_count: None,
            unmanaged_source_only: false,
            join_adjacent_shows: false,
            join_font_changes: false,
            join_text_styles: false,
            join_form_paints: false,
        }
    }

    fn pattern(&self) -> Result<Regex, PdfError> {
        if self.query.is_empty()
            || self.query.len() > 1024
            || self.replacement.len() > MAX_EDIT_BYTES
            || self.replacement.contains(['\r', '\n', '\0'])
            || self.unmanaged_source_only && self.occurrence.is_some()
            || self.join_adjacent_shows && !self.unmanaged_source_only && self.occurrence.is_none()
            || self.join_font_changes && !self.join_adjacent_shows
            || self.join_text_styles && !self.join_font_changes
            || self.join_form_paints && (!self.join_text_styles || self.occurrence.is_none())
            || self
                .occurrence
                .is_some_and(|index| index >= MAX_REPLACEMENTS)
        {
            return Err(PdfError::Invalid("Invalid native PDF text replacement"));
        }
        let escaped = regex::escape(&self.query);
        let literal = if self.whole_word {
            format!(r"\b{escaped}\b")
        } else {
            escaped
        };
        RegexBuilder::new(&literal)
            .case_insensitive(!self.match_case)
            .size_limit(512 * 1024)
            .dfa_size_limit(512 * 1024)
            .build()
            .map_err(|_| PdfError::Invalid("Invalid PDF text replacement expression"))
    }
}

struct Segment {
    index: usize,
    operation: usize,
    operation_start: usize,
    text: String,
    range: Range<usize>,
    edits: Vec<(Range<usize>, bool)>,
}

struct ModeledTextMatch<'object, 'result> {
    first: usize,
    protected: &'result BTreeSet<usize>,
    targets: &'result BTreeMap<usize, (&'object ObjectText, Option<usize>)>,
    replacements: &'result mut Vec<ObjectTextReplacement>,
}

impl ModeledTextMatch<'_, '_> {
    /// True means the match belongs to the object layer or is protected. Only
    /// a wholly unmanaged match may fall through to source glyph rewriting.
    fn route(
        &mut self,
        segments: &[Segment],
        hit: regex::Match<'_>,
        replacement: &str,
    ) -> Result<bool, PdfError> {
        let mut authors: Vec<(&ObjectText, Range<usize>)> = Vec::new();
        let mut visited = BTreeSet::new();
        let mut raw = false;
        for segment in segments {
            if segment.range.start >= hit.end() {
                break;
            }
            if segment.range.is_empty() {
                continue;
            }
            let index = self.first + segment.operation;
            if self.protected.contains(&index) {
                return Ok(true);
            }
            let Some(&(object, offset)) = self.targets.get(&index) else {
                raw = true;
                continue;
            };
            let Some(offset) = offset else {
                return Ok(true);
            };
            let start = hit.start().max(segment.range.start);
            let position = offset + (start - segment.operation_start);
            let end = segment.range.end.min(hit.end());
            let tail = position + (end - start);
            if object.text.get(position..tail)
                != hit.as_str().get(start - hit.start()..end - hit.start())
            {
                return Err(PdfError::Invalid("PDF source text mapping changed"));
            }
            if let Some((owner, range)) = authors.last_mut()
                && std::ptr::eq(*owner, object)
            {
                if range.end != position {
                    return Ok(true);
                }
                range.end = tail;
            } else {
                // A transition must be a suffix followed by a prefix. Never
                // erase synthetic whitespace or revisit a previous record.
                if !visited.insert(&object.id)
                    || authors.last().is_some_and(|(previous, range)| {
                        position != 0 || range.end != previous.text.len()
                    })
                {
                    return Ok(true);
                }
                if authors.len() >= MAX_PAGE_REPLACEMENT_TARGETS {
                    return Err(PdfError::Limit);
                }
                authors.push((object, position..tail));
            }
        }
        if authors.is_empty() {
            return Ok(false);
        }
        if raw {
            return Ok(true);
        }
        append_object_edits(self.replacements, authors, replacement)?;
        Ok(true)
    }
}

fn append_object_edits(
    replacements: &mut Vec<ObjectTextReplacement>,
    authors: Vec<(&ObjectText, Range<usize>)>,
    replacement: &str,
) -> Result<(), PdfError> {
    let mut remaining = 2 * 1024 * 1024usize;
    for (ordinal, (object, range)) in authors.into_iter().enumerate() {
        let record = &object.text;
        let inserted = if ordinal == 0 { replacement } else { "" };
        let length = record.len() - range.len() + inserted.len();
        if length > MAX_EDIT_BYTES {
            return Err(PdfError::Limit);
        }
        remaining = remaining
            .checked_sub(
                length
                    + inserted.len()
                    + object.id.len()
                    + std::mem::size_of::<ObjectTextEdit>()
                    + std::mem::size_of::<ObjectTextReplacement>(),
            )
            .ok_or(PdfError::Limit)?;
        let start = record[..range.start].encode_utf16().count();
        let end = start + record[range.clone()].encode_utf16().count();
        let mut text = record.clone();
        text.replace_range(range, inserted);
        replacements.push(ObjectTextReplacement {
            id: object.id.clone(),
            text,
            count: 1,
            edits: vec![ObjectTextEdit {
                start,
                end,
                text: inserted.to_owned(),
                join_id: None,
            }],
        });
    }
    Ok(())
}

fn replace_strings<'a, 'b: 'a>(
    operands: &mut Vec<Object>,
    encoding_at: impl Fn(usize) -> &'a Encoding<'b>,
    pattern: &Regex,
    edit: &PdfTextEdit,
    seen: &mut usize,
    growth_budget: &mut usize,
    mut modeled: Option<ModeledTextMatch<'_, '_>>,
) -> Result<usize, PdfError> {
    let mut text = String::new();
    let mut segments = Vec::new();
    let (mut operation, mut operation_start) = (0, 0);
    for (index, operand) in operands.iter().enumerate() {
        if matches!(operand, Object::Null) {
            operation += 1;
            operation_start = text.len();
        } else if let Object::String(bytes, _) = operand {
            let decoded = Document::decode_text(encoding_at(operation), bytes)?;
            let start = text.len();
            if start.saturating_add(decoded.len()) > MAX_PAGE_BYTES {
                return Err(PdfError::Limit);
            }
            text.push_str(&decoded);
            segments.push(Segment {
                index,
                operation,
                operation_start,
                text: decoded,
                range: start..text.len(),
                edits: Vec::new(),
            });
        }
    }
    let mut remove_adjustment = vec![false; operands.len()];
    let mut replacements: usize = 0;
    for hit in pattern.find_iter(&text) {
        let occurrence = *seen;
        *seen = seen.checked_add(1).ok_or(PdfError::Limit)?;
        if *seen > MAX_REPLACEMENTS {
            return Err(PdfError::Limit);
        }
        if edit
            .occurrence
            .is_some_and(|selected| selected != occurrence)
        {
            continue;
        }
        if hit.as_str() == edit.replacement {
            continue;
        }
        let first = segments.partition_point(|segment| segment.range.end <= hit.start());
        if let Some(modeled) = &mut modeled
            && modeled.route(&segments[first..], hit, &edit.replacement)?
        {
            return Ok(0);
        }
        let mut previous = None;
        for segment in &mut segments[first..] {
            if segment.range.start >= hit.end() {
                break;
            }
            let start = hit.start().max(segment.range.start) - segment.range.start;
            let end = hit.end().min(segment.range.end) - segment.range.start;
            if start >= end {
                continue;
            }
            segment.edits.push((start..end, previous.is_none()));
            if let Some(previous_index) = previous {
                // Kerning between strings entirely inside this match belongs
                // to the replaced glyph run. Keep spacing outside the match.
                for index in previous_index + 1..segment.index {
                    if matches!(operands[index], Object::Integer(_) | Object::Real(_)) {
                        remove_adjustment[index] = true;
                    }
                }
            }
            previous = Some(segment.index);
        }
        replacements += 1;
    }
    if replacements == 0 {
        return Ok(0);
    }
    let growth = replacements
        .saturating_mul(edit.replacement.len())
        .saturating_mul(4);
    *growth_budget = growth_budget.checked_sub(growth).ok_or(PdfError::Limit)?;
    let mut encoded_total: usize = 0;
    for segment in segments {
        let Object::String(bytes, _) = &mut operands[segment.index] else {
            return Err(PdfError::Invalid("Invalid PDF text operand"));
        };
        if segment.edits.is_empty() {
            continue;
        }
        let encoding = encoding_at(segment.operation);
        if Document::encode_text(encoding, &segment.text) != *bytes {
            return Err(PdfError::Invalid(
                "PDF font does not preserve the original glyph codes",
            ));
        }
        let mut edited = segment.text;
        let inserted = segment.edits.iter().filter(|(_, first)| *first).count();
        if edited
            .len()
            .saturating_add(inserted.saturating_mul(edit.replacement.len()))
            > MAX_PAGE_BYTES
        {
            return Err(PdfError::Limit);
        }
        for (range, first) in segment.edits.into_iter().rev() {
            edited.replace_range(range, if first { &edit.replacement } else { "" });
        }
        let encoded = Document::encode_text(encoding, &edited);
        // Subset and custom-encoded fonts may lack the replacement glyphs.
        // Never silently drop them or substitute a different character.
        if Document::decode_text(encoding, &encoded)? != edited {
            return Err(PdfError::Invalid(
                "Replacement text is not available in the PDF font",
            ));
        }
        encoded_total = encoded_total.saturating_add(encoded.len());
        if encoded_total > MAX_PAGE_BYTES {
            return Err(PdfError::Limit);
        }
        *bytes = encoded;
    }
    let mut index = 0;
    operands.retain(|_| {
        let keep = !remove_adjustment[index];
        index += 1;
        keep
    });
    Ok(replacements)
}

fn writing_direction(font: &Dictionary, styles: bool) -> Option<bool> {
    match font.get(b"Subtype").and_then(Object::as_name) {
        Ok(b"Type1" | b"TrueType" | b"MMType1") => Some(false),
        Ok(b"Type0") => match font.get(b"Encoding").and_then(Object::as_name) {
            Ok(b"Identity-H") => Some(false),
            Ok(b"Identity-V") if styles => Some(true),
            _ => None,
        },
        _ => None,
    }
}

fn text_style(op: &Operation) -> bool {
    let n = match op.operator.as_str() {
        "g" | "G" | "Tc" | "Tw" => 1,
        "rg" | "RG" => 3,
        "k" | "K" => 4,
        _ => return false,
    };
    op.operands.len() == n
        && op
            .operands
            .iter()
            .all(|v| v.as_float_f64().is_ok_and(f64::is_finite))
}

/// Font selections keep their original slot and never enter the text operands.
/// Null is a local delimiter only. It survives kerning removal and is consumed
/// before writing the individual source operands back to their original slots.
fn replace_run(
    run: &mut [Operation],
    first_font: &[u8],
    encodings: &BTreeMap<Vec<u8>, Encoding<'_>>,
    pattern: &Regex,
    edit: &PdfTextEdit,
    seen: &mut usize,
    growth_budget: &mut usize,
    limit: usize,
    modeled: Option<ModeledTextMatch<'_, '_>>,
) -> Result<usize, PdfError> {
    let mut slots = run.len();
    for op in run.iter() {
        let length = match (op.operator.as_str(), op.operands.as_slice()) {
            ("Tj", [Object::String(_, _)]) => 1,
            ("Tf", [Object::Name(_), Object::Integer(_) | Object::Real(_)]) => 0,
            _ if edit.join_text_styles && text_style(op) => 0,
            ("TJ", [Object::Array(items)])
                if items.iter().all(|item| {
                    matches!(
                        item,
                        Object::String(_, _) | Object::Integer(_) | Object::Real(_)
                    )
                }) =>
            {
                items.len()
            }
            _ => return Err(PdfError::Invalid("Invalid adjacent PDF text operators")),
        };
        slots = slots.checked_add(length).ok_or(PdfError::Limit)?;
    }
    if slots
        .saturating_mul(std::mem::size_of::<Object>())
        .saturating_add(run.len().saturating_mul(std::mem::size_of::<usize>()))
        > limit
    {
        return Err(PdfError::Limit);
    }
    let mut items = Vec::with_capacity(slots);
    let mut active = encodings
        .get(first_font)
        .ok_or(PdfError::Invalid("Missing PDF run font"))?;
    let mut fonts = Vec::with_capacity(run.len());
    for op in run.iter_mut() {
        if op.operator == "Tf" {
            active = encodings
                .get(op.operands[0].as_name()?)
                .ok_or(PdfError::Invalid("Missing PDF run font"))?;
        } else if text_style(op) {
            // Keep the style's operand list in the source slot.
        } else if let [Object::Array(array)] = op.operands.as_mut_slice() {
            items.append(array);
        } else {
            items.append(&mut op.operands);
        }
        items.push(Object::Null);
        fonts.push(active);
    }
    let count = replace_strings(
        &mut items,
        |index| fonts[index],
        pattern,
        edit,
        seen,
        growth_budget,
        modeled,
    )?;
    let mut items = items.into_iter();
    for op in run {
        if op.operator == "Tf" || text_style(op) {
            if !matches!(items.next(), Some(Object::Null)) {
                return Err(PdfError::Invalid("Missing PDF font boundary"));
            }
            continue;
        }
        let target = if op.operator == "TJ" {
            let [Object::Array(array)] = op.operands.as_mut_slice() else {
                return Err(PdfError::Invalid("Missing PDF text array"));
            };
            array
        } else {
            &mut op.operands
        };
        loop {
            match items.next() {
                Some(Object::Null) => break,
                Some(item) => target.push(item),
                None => return Err(PdfError::Invalid("Missing PDF text run boundary")),
            }
        }
    }
    Ok(count)
}

fn replace_operation(
    operation: &mut Operation,
    encoding: &Encoding<'_>,
    pattern: &Regex,
    edit: &PdfTextEdit,
    seen: &mut usize,
    growth_budget: &mut usize,
    modeled: Option<ModeledTextMatch<'_, '_>>,
) -> Result<usize, PdfError> {
    if operation.operator == "TJ" {
        if let [Object::Array(items)] = operation.operands.as_mut_slice() {
            if items.iter().any(|item| matches!(item, Object::Null)) {
                return Err(PdfError::Invalid("Invalid PDF text array"));
            }
            return replace_strings(
                items,
                |_| encoding,
                pattern,
                edit,
                seen,
                growth_budget,
                modeled,
            );
        }
    } else {
        let index = if operation.operator == "\"" { 2 } else { 0 };
        if let Some(operand @ Object::String(_, _)) = operation.operands.get_mut(index) {
            let mut items = vec![std::mem::replace(operand, Object::Null)];
            let count = replace_strings(
                &mut items,
                |_| encoding,
                pattern,
                edit,
                seen,
                growth_budget,
                modeled,
            )?;
            *operand = items
                .pop()
                .ok_or(PdfError::Invalid("Missing PDF text operand"))?;
            return Ok(count);
        }
    }
    Err(PdfError::Invalid("Invalid PDF text-showing operation"))
}

/// Applies a sequence to one retained page, in content-stream order. The
/// changed stream is page-local, so shared content of other pages stays intact.
pub(crate) fn apply_text_edits(
    document: &mut Document,
    page: ObjectId,
    edits: &[PdfTextEdit],
    working_bytes: usize,
) -> Result<Vec<usize>, PdfError> {
    apply_source_text_edits(document, page, edits, &[], working_bytes)
}

pub(crate) fn apply_source_text_edits(
    document: &mut Document,
    page: ObjectId,
    edits: &[PdfTextEdit],
    managed_source_ids: &[String],
    working_bytes: usize,
) -> Result<Vec<usize>, PdfError> {
    let (counts, content) = prepare_text_edits(
        document,
        page,
        edits,
        working_bytes,
        None,
        managed_source_ids,
        true,
    )?;
    match content {
        Some(PreparedContent::OriginalStreams(updates)) => {
            let mut contents =
                content_objects::content_list(document, document.get_dictionary(page)?)?
                    .into_iter()
                    .cloned()
                    .collect::<Vec<_>>();
            for update in updates {
                let stream = update.source.rewrite(document, update.bytes)?;
                let id = document.try_add_object(stream)?;
                contents[update.source.index] = Object::Reference(id);
            }
            document.get_dictionary_mut(page)?.set("Contents", contents);
        }
        Some(PreparedContent::Combined { overlay, segments }) => {
            let mut streams = Vec::with_capacity(3);
            for (index, bytes) in segments.into_iter().enumerate() {
                if index == 1
                    && let Some(overlay) = overlay
                {
                    streams.push(Object::Reference(overlay));
                }
                if !bytes.is_empty() {
                    let stream = document.try_add_object(Stream::new(Dictionary::new(), bytes))?;
                    streams.push(Object::Reference(stream));
                }
            }
            document.get_dictionary_mut(page)?.set("Contents", streams);
        }
        None => {}
    }
    Ok(counts)
}

struct PreparedStream {
    source: SourceStreamIdentity,
    bytes: Vec<u8>,
}

enum PreparedContent {
    OriginalStreams(Vec<PreparedStream>),
    Combined {
        overlay: Option<ObjectId>,
        segments: Vec<Vec<u8>>,
    },
}

struct ContentStreamSlice {
    object_id: ObjectId,
    group: usize,
    bytes: Range<usize>,
}

struct SourceOperations {
    source: SourceStreamIdentity,
    group: usize,
    operations: Range<usize>,
    scan_positions: Range<usize>,
}

struct NativeContentGroups {
    overlay: Option<ObjectId>,
    groups: Vec<Content>,
    streams: Option<Vec<SourceOperations>>,
}

fn match_stream_operations(
    document: &Document,
    page: ObjectId,
    slices: &[ContentStreamSlice],
    buffers: &[Vec<u8>],
    groups: &[Content],
) -> Option<Vec<SourceOperations>> {
    let identities = native_content::match_source_streams(
        document,
        page,
        slices.iter().map(|slice| slice.object_id),
    )
    .ok()
    .flatten()?;
    let mut offsets = vec![0; groups.len()];
    for group in 1..groups.len() {
        offsets[group] = offsets[group - 1] + groups[group - 1].operations.len();
    }
    let mut consumed = vec![0; groups.len()];
    let mut result = Vec::with_capacity(slices.len());
    for (slice, source) in slices.iter().zip(identities) {
        let original = Content::decode(&buffers[slice.group][slice.bytes.clone()]).ok()?;
        let start = consumed[slice.group];
        let end = start + original.operations.len();
        let combined = groups[slice.group].operations.get(start..end)?;
        if !combined
            .iter()
            .zip(&original.operations)
            .all(|(left, right)| native_content::same_operation(left, right))
        {
            return None;
        }
        let offset = offsets[slice.group];
        result.push(SourceOperations {
            source,
            group: slice.group,
            operations: start..end,
            scan_positions: offset + start..offset + end,
        });
        consumed[slice.group] = end;
    }
    groups
        .iter()
        .zip(consumed)
        .all(|(group, count)| group.operations.len() == count)
        .then_some(result)
}

fn native_content_groups(
    document: &Document,
    page: ObjectId,
    limit: usize,
    preserve_streams: bool,
) -> Result<NativeContentGroups, PdfError> {
    let overlay = content_objects::owned_streams(document, page)?;
    let mut buffers = vec![Vec::new()];
    let mut slices = Vec::new();
    let mut remaining = limit;
    for id in document.get_page_contents(page) {
        if Some(id) == overlay {
            if buffers.len() != 1 {
                return Err(PdfError::Invalid("Repeated PDF author content layer"));
            }
            buffers.push(Vec::new());
            continue;
        }
        let stream = document.get_object(id)?.as_stream()?;
        let bytes = stream.decompressed_content_with_limit(remaining)?;
        remaining = remaining
            .checked_sub(bytes.len().saturating_add(1))
            .ok_or(PdfError::Limit)?;
        let group = buffers.len() - 1;
        let buffer = buffers
            .last_mut()
            .ok_or(PdfError::Invalid("Missing PDF content group"))?;
        let start = buffer.len();
        buffer.extend_from_slice(&bytes);
        if preserve_streams {
            slices.push(ContentStreamSlice {
                object_id: id,
                group,
                bytes: start..buffer.len(),
            });
        }
        buffer.push(b'\n');
    }
    if overlay.is_some() && buffers.len() != 2 {
        return Err(PdfError::Invalid("Missing PDF author content layer"));
    }
    let groups: Vec<Content> = buffers
        .iter()
        .map(|bytes| Content::decode(bytes))
        .collect::<Result<_, _>>()?;
    // When operations span stream boundaries, keep the accepted combined
    // reader and writer rather than splitting an operator or its operands.
    let streams = if preserve_streams {
        match_stream_operations(document, page, &slices, &buffers, &groups)
    } else {
        None
    };
    Ok(NativeContentGroups {
        overlay,
        groups,
        streams,
    })
}

pub(crate) fn check_edit_budget(edits: &[PdfTextEdit]) -> Result<(), PdfError> {
    if edits.len() > MAX_PAGE_EDITS
        || edits
            .iter()
            .map(|edit| edit.query.len().saturating_add(edit.replacement.len()))
            .sum::<usize>()
            > MAX_EDIT_BYTES
    {
        return Err(PdfError::Limit);
    }
    Ok(())
}

fn prepare_text_edits(
    document: &Document,
    page: ObjectId,
    edits: &[PdfTextEdit],
    working_bytes: usize,
    mut modeled: Option<&mut ModeledOccurrence<'_>>,
    managed_source_ids: &[String],
    preserve_streams: bool,
) -> Result<(Vec<usize>, Option<PreparedContent>), PdfError> {
    if edits.is_empty() {
        return Ok((Vec::new(), None));
    }
    check_edit_budget(edits)?;
    let limit = MAX_PAGE_BYTES.min(working_bytes / 16);
    let NativeContentGroups {
        overlay,
        mut groups,
        streams,
    } = native_content_groups(document, page, limit, preserve_streams)?;
    let operations: usize = groups.iter().map(|group| group.operations.len()).sum();
    if operations > limit / 16 {
        return Err(PdfError::Limit);
    }
    let mut target_by_operation: BTreeMap<usize, (&ObjectText, Option<usize>)> = BTreeMap::new();
    if let Some(scope) = modeled.as_ref().filter(|scope| !scope.targets.is_empty()) {
        let offsets = native_content::grouped_text_offsets(
            document,
            page,
            &scope.targets,
            |target| target.text.as_str(),
            working_bytes,
        )?;
        let ids = offsets
            .iter()
            .map(|(id, entry)| (id.as_str(), entry))
            .collect();
        if !offsets.is_empty() {
            let matched = native_content::top_level_replacement_targets(
                document,
                page,
                groups.iter().flat_map(|group| &group.operations),
                &ids,
                working_bytes,
            )?
            .ok_or(PdfError::Invalid(
                "Cannot identify grouped PDF text operations",
            ))?;
            target_by_operation.extend(matched.into_iter().map(|(index, entry)| (index, *entry)));
        }
    }
    let mut protected = BTreeSet::new();
    if let Some(scope) = modeled.as_ref().filter(|scope| !scope.protected.is_empty()) {
        let sources = native_content::managed_top_level_text_ids(
            document,
            page,
            scope.protected,
            working_bytes,
        )?;
        let ids = sources.iter().map(|id| (id.as_str(), &())).collect();
        protected = native_content::top_level_replacement_targets(
            document,
            page,
            groups.iter().flat_map(|group| &group.operations),
            &ids,
            working_bytes,
        )?
        .ok_or(PdfError::Invalid(
            "Cannot identify protected PDF text operations",
        ))?
        .into_keys()
        .collect();
    }
    let mut managed_operations = BTreeMap::new();
    if edits.iter().any(|edit| edit.unmanaged_source_only) {
        let managed_ids = native_content::managed_top_level_text_ids(
            document,
            page,
            managed_source_ids,
            working_bytes,
        )?;
        if !managed_ids.is_empty() {
            let ids = managed_ids.iter().map(|id| (id.as_str(), &())).collect();
            managed_operations = native_content::top_level_replacement_targets(
                document,
                page,
                groups.iter().flat_map(|group| &group.operations),
                &ids,
                working_bytes,
            )?
            .ok_or(PdfError::Invalid(
                "Cannot identify the PDF source text operations",
            ))?;
        }
    }
    let form_records = if edits
        .iter()
        .any(|edit| edit.join_font_changes && edit.occurrence.is_some())
        && groups
            .iter()
            .flat_map(|group| &group.operations)
            .any(|op| op.operator == "Do")
    {
        form_text::instances(
            document,
            page,
            groups.iter().flat_map(|group| &group.operations),
            working_bytes,
        )?
    } else {
        BTreeMap::new()
    };
    let fonts = document.get_page_fonts(page)?;
    let mut encodings = BTreeMap::new();
    let mut growth_budget = limit.saturating_sub(operations.saturating_mul(16));
    let mut counts = Vec::with_capacity(edits.len());
    let mut changed = BTreeSet::new();
    for (edit_index, edit) in edits.iter().enumerate() {
        let pattern = edit.pattern()?;
        encodings.clear();
        let mut font = None;
        let mut stack = Vec::new();
        let mut seen = 0;
        let mut replaced: usize = 0;
        let mut offset = 0;
        for group in &mut groups {
            let mut cursor = 0;
            while cursor < group.operations.len() {
                let start = cursor;
                let index = offset + start;
                cursor += 1;
                if edit.join_adjacent_shows
                    && !(edit.unmanaged_source_only && managed_operations.contains_key(&index))
                    && matches!(group.operations[start].operator.as_str(), "Tj" | "TJ")
                {
                    while cursor < group.operations.len()
                        && !(edit.unmanaged_source_only
                            && managed_operations.contains_key(&(offset + cursor)))
                        && matches!(group.operations[cursor].operator.as_str(), "Tj" | "TJ")
                    {
                        cursor += 1;
                    }
                }
                let run = &group.operations[start..cursor];
                let mut final_font = None;
                match run[0].operator.as_str() {
                    "Do" if edit.join_font_changes && edit.occurrence.is_some() => {
                        // Even a protected paint consumes its ordinal. Only an exact live
                        // object may receive an edit; a shared Form is never rewritten here.
                        if let Some(records) = form_records.get(&index) {
                            let live = modeled
                                .as_deref_mut()
                                .filter(|_| edit_index + 1 == edits.len());
                            match_form_text(records, edit, &pattern, &mut seen, live)?;
                        }
                    }
                    "q" => {
                        if stack.len() >= 256 {
                            return Err(PdfError::Limit);
                        }
                        stack.push(font.clone());
                    }
                    "Q" => font = stack.pop().flatten(),
                    "Tf" => {
                        font = Some(
                            run[0]
                                .operands
                                .first()
                                .ok_or(PdfError::Invalid("Missing PDF font operand"))?
                                .as_name()?
                                .to_vec(),
                        );
                    }
                    "Tj" | "TJ" | "'" | "\"" => {
                        if edit.unmanaged_source_only && managed_operations.contains_key(&index) {
                            continue;
                        }
                        let Some(font) = font.as_ref() else { continue };
                        if !encodings.contains_key(font) {
                            let Some(dictionary) = fonts.get(font) else {
                                continue;
                            };
                            if encodings.len() >= 16 {
                                encodings.clear();
                            }
                            let Ok(encoding) =
                                dictionary.get_font_encoding_with_limit(document, limit / 8)
                            else {
                                continue;
                            };
                            encodings.insert(font.clone(), encoding);
                        }
                        if edit.join_font_changes
                            && matches!(run[0].operator.as_str(), "Tj" | "TJ")
                            && let Some(direction) = fonts
                                .get(font)
                                .and_then(|dict| writing_direction(dict, edit.join_text_styles))
                        {
                            while let Some(op) = group.operations.get(cursor) {
                                if edit.join_text_styles && text_style(op) {
                                    let mut end = cursor + 1;
                                    while end < group.operations.len()
                                        && text_style(&group.operations[end])
                                    {
                                        end += 1;
                                    }
                                    if end >= group.operations.len()
                                        || !matches!(
                                            group.operations[end].operator.as_str(),
                                            "Tj" | "TJ" | "Tf"
                                        )
                                        || edit.unmanaged_source_only
                                            && managed_operations.contains_key(&(offset + end))
                                    {
                                        break;
                                    }
                                    cursor = end;
                                    while cursor < group.operations.len()
                                        && matches!(
                                            group.operations[cursor].operator.as_str(),
                                            "Tj" | "TJ"
                                        )
                                        && !(edit.unmanaged_source_only
                                            && managed_operations.contains_key(&(offset + cursor)))
                                    {
                                        cursor += 1;
                                    }
                                    continue;
                                }
                                if op.operator != "Tf" {
                                    break;
                                }
                                let [Object::Name(name), size] = op.operands.as_slice() else {
                                    break;
                                };
                                if !size
                                    .as_float_f64()
                                    .is_ok_and(|value| value.is_finite() && value > 0.)
                                {
                                    break;
                                }
                                let Some(dict) = fonts.get(name).filter(|dict| {
                                    writing_direction(dict, edit.join_text_styles)
                                        == Some(direction)
                                }) else {
                                    break;
                                };
                                let mut end = cursor + 1;
                                while edit.join_text_styles
                                    && end < group.operations.len()
                                    && text_style(&group.operations[end])
                                {
                                    end += 1;
                                }
                                let first_show = end;
                                while end < group.operations.len()
                                    && matches!(
                                        group.operations[end].operator.as_str(),
                                        "Tj" | "TJ"
                                    )
                                    && !(edit.unmanaged_source_only
                                        && managed_operations.contains_key(&(offset + end)))
                                {
                                    end += 1;
                                }
                                if end == first_show {
                                    break;
                                }
                                if !encodings.contains_key(name) {
                                    if encodings.len() >= 16 {
                                        break;
                                    }
                                    let Ok(next) =
                                        dict.get_font_encoding_with_limit(document, limit / 8)
                                    else {
                                        break;
                                    };
                                    encodings.insert(name.clone(), next);
                                }
                                final_font = Some(name.clone());
                                cursor = end;
                            }
                        }
                        let run = &mut group.operations[start..cursor];
                        if let Some(encoding) = encodings.get(font) {
                            // Only the pending ordinal has a live object mapping. Persisted
                            // source edits replay using their own original matching rules.
                            let scope = modeled
                                .as_mut()
                                .filter(|_| edit_index + 1 == edits.len())
                                .map(|scope| ModeledTextMatch {
                                    first: index,
                                    targets: &target_by_operation,
                                    protected: &protected,
                                    replacements: &mut scope.replacements,
                                });
                            let count = if cursor > start + 1 {
                                replace_run(
                                    run,
                                    font,
                                    &encodings,
                                    &pattern,
                                    edit,
                                    &mut seen,
                                    &mut growth_budget,
                                    limit,
                                    scope,
                                )?
                            } else {
                                replace_operation(
                                    &mut run[0],
                                    encoding,
                                    &pattern,
                                    edit,
                                    &mut seen,
                                    &mut growth_budget,
                                    scope,
                                )?
                            };
                            if count != 0 && streams.is_some() {
                                changed.extend(index..offset + cursor);
                            }
                            replaced = replaced.saturating_add(count);
                        }
                    }
                    _ => {}
                }
                if final_font.is_some() {
                    font = final_font;
                }
            }
            offset += group.operations.len();
        }
        if edit
            .expected_count
            .is_some_and(|expected| expected != replaced)
        {
            return Err(PdfError::Invalid(
                "PDF text replacement no longer matches its source",
            ));
        }
        counts.push(replaced);
    }
    if counts.iter().any(|count| *count != 0) {
        if let Some(streams) = streams {
            let mut updates = Vec::new();
            let mut remaining_output = limit;
            for stream in streams {
                if changed.range(stream.scan_positions).next().is_none() {
                    continue;
                }
                let bytes = Content {
                    operations: &groups[stream.group].operations[stream.operations],
                }
                .encode()?;
                remaining_output = remaining_output
                    .checked_sub(bytes.len() + 2)
                    .ok_or(PdfError::Limit)?;
                updates.push(PreparedStream {
                    source: stream.source,
                    bytes,
                });
            }
            return Ok((counts, Some(PreparedContent::OriginalStreams(updates))));
        }
        let segments = groups
            .iter()
            .map(Content::encode)
            .collect::<Result<Vec<_>, _>>()?;
        if segments.iter().map(Vec::len).sum::<usize>() > limit {
            return Err(PdfError::Limit);
        }
        return Ok((
            counts,
            Some(PreparedContent::Combined { overlay, segments }),
        ));
    }
    Ok((counts, None))
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub(crate) struct PageTextEditRequest {
    pub source_index: Option<usize>,
    pub edits: Vec<PdfTextEdit>,
    #[serde(default)]
    pub text_edits_before_objects: usize,
    /// Refresh imported objects from the source after its legacy prefix.
    #[serde(default)]
    pub include_source_content_objects: bool,
    #[serde(default)]
    pub objects: Vec<ObjectText>,
    /// Ordinary native targets already represented by the object records.
    #[serde(default)]
    pub source_content_object_ids: Vec<String>,
    /// Count protected matches in source order, but do not edit their operands.
    #[serde(default)]
    pub protected_source_ids: Vec<String>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub(crate) struct ObjectText {
    id: String,
    text: String,
    #[serde(default)]
    source_object_id: Option<String>,
}

struct ModeledOccurrence<'object> {
    protected: &'object [String],
    targets: BTreeMap<&'object str, &'object ObjectText>,
    replacements: Vec<ObjectTextReplacement>,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct ObjectTextReplacement {
    id: String,
    text: String,
    count: usize,
    edits: Vec<ObjectTextEdit>,
}

/// UTF-16 ranges in the original record; adjacent matches remain separate so
/// text between matches retains its author formatting in the domain model.
#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct ObjectTextEdit {
    start: usize,
    end: usize,
    text: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    join_id: Option<usize>,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct PageTextEditResult {
    count: usize,
    objects: Vec<ObjectTextReplacement>,
    #[serde(skip_serializing_if = "Option::is_none")]
    source_content_objects: Option<Vec<PdfNativeContentObject>>,
}

fn match_form_text(
    records: &[form_text::Record],
    edit: &PdfTextEdit,
    pattern: &Regex,
    seen: &mut usize,
    mut live: Option<&mut ModeledOccurrence<'_>>,
) -> Result<(), PdfError> {
    let mut start = 0;
    while start < records.len() {
        let mut end = start + 1;
        let mut text = records[start].text.clone();
        while edit.join_text_styles
            && end < records.len()
            && records[end].join_previous
            && (!records[end].starts_paint || edit.join_form_paints)
            && text.len() + records[end].text.len() <= MAX_EDIT_BYTES
        {
            text.push_str(&records[end].text);
            end += 1;
        }
        for hit in pattern.find_iter(&text) {
            let ordinal = *seen;
            *seen += 1;
            if *seen > MAX_REPLACEMENTS {
                return Err(PdfError::Limit);
            }
            if edit.occurrence != Some(ordinal) || hit.as_str() == edit.replacement {
                continue;
            }
            let Some(scope) = live.as_deref_mut() else {
                continue;
            };
            let mut authors = Vec::new();
            let mut base = 0;
            for record in &records[start..end] {
                let next = base + record.text.len();
                let left = base.max(hit.start());
                let right = next.min(hit.end());
                if left < right {
                    let Some(&object) = scope.targets.get(record.id.as_str()) else {
                        return Ok(());
                    };
                    if scope.protected.contains(&record.id) || object.text != record.text {
                        return Ok(());
                    }
                    authors.push((object, left - base..right - base));
                }
                base = next;
            }
            append_object_edits(&mut scope.replacements, authors, &edit.replacement)?;
        }
        start = end;
    }
    Ok(())
}

struct SourceInspectionPage {
    object_id: ObjectId,
    source_index: usize,
    result_index: usize,
}

fn replace_object_text(
    object: &ObjectText,
    edit: &PdfTextEdit,
    pattern: &Regex,
    remaining: &mut usize,
) -> Result<Option<ObjectTextReplacement>, PdfError> {
    if object.id.trim().is_empty() || object.id.len() > 256 || object.text.len() > MAX_EDIT_BYTES {
        return Err(PdfError::Invalid("Invalid PDF text object"));
    }
    *remaining = remaining
        .checked_sub(object.id.len().saturating_add(object.text.len()))
        .ok_or(PdfError::Limit)?;
    // An explicitly selected ordinal addresses the original text-show stream.
    if edit.occurrence.is_some() {
        return Ok(None);
    }
    let mut text = String::new();
    let mut count = 0;
    let mut start = 0;
    let mut utf16 = 0;
    let mut edits = Vec::new();
    for hit in pattern.find_iter(&object.text) {
        if hit.as_str() == edit.replacement {
            continue;
        }
        count += 1;
        let required = text
            .len()
            .saturating_add(hit.start() - start)
            .saturating_add(edit.replacement.len());
        if required > MAX_EDIT_BYTES || count > MAX_REPLACEMENTS {
            return Err(PdfError::Limit);
        }
        let range_start = utf16 + object.text[start..hit.start()].encode_utf16().count();
        utf16 = range_start + hit.as_str().encode_utf16().count();
        *remaining = remaining
            .checked_sub(
                std::mem::size_of::<ObjectTextEdit>().saturating_add(edit.replacement.len()),
            )
            .ok_or(PdfError::Limit)?;
        edits.push(ObjectTextEdit {
            start: range_start,
            end: utf16,
            text: edit.replacement.clone(),
            join_id: None,
        });
        text.push_str(&object.text[start..hit.start()]);
        text.push_str(&edit.replacement);
        start = hit.end();
    }
    if count == 0 {
        return Ok(None);
    }
    text.push_str(&object.text[start..]);
    if text.len() > MAX_EDIT_BYTES {
        return Err(PdfError::Limit);
    }
    *remaining = remaining.checked_sub(text.len()).ok_or(PdfError::Limit)?;
    Ok(Some(ObjectTextReplacement {
        id: object.id.clone(),
        text,
        count,
        edits,
    }))
}

// Match a continuous run once. Each object keeps offsets in its own original
// UTF-16 string, even when the same object ends one match and starts another.
fn replace_text_run(
    run: &[&ObjectText],
    pattern: &Regex,
    replacement: &str,
    next_join: &mut usize,
    remaining: &mut usize,
    output: &mut Vec<ObjectTextReplacement>,
) -> Result<(), PdfError> {
    let text: String = run.iter().map(|target| target.text.as_str()).collect();
    let mut edits = vec![Vec::new(); run.len()];
    let mut first = 0;
    let mut base = 0;
    let mut count = 0;
    for hit in pattern.find_iter(&text) {
        if hit.as_str() == replacement {
            continue;
        }
        count += 1;
        if count > MAX_REPLACEMENTS {
            return Err(PdfError::Limit);
        }
        while base + run[first].text.len() <= hit.start() {
            base += run[first].text.len();
            first += 1;
        }
        let join_id = if hit.end() > base + run[first].text.len() {
            *next_join += 1;
            Some(*next_join)
        } else {
            None
        };
        let mut offset = base;
        for index in first..run.len() {
            let end = offset + run[index].text.len();
            let inserted = if index == first { replacement } else { "" };
            *remaining = remaining
                .checked_sub(inserted.len() + std::mem::size_of::<ObjectTextEdit>())
                .ok_or(PdfError::Limit)?;
            edits[index].push((
                hit.start().saturating_sub(offset)..hit.end().min(end) - offset,
                inserted,
                join_id,
            ));
            if end >= hit.end() {
                break;
            }
            offset = end;
        }
    }
    for (object, ranges) in run.iter().zip(edits) {
        if ranges.is_empty() {
            continue;
        }
        let mut text = String::new();
        let mut changes = Vec::with_capacity(ranges.len());
        let mut previous = 0;
        let mut utf16 = 0;
        for (range, inserted, join_id) in ranges {
            let gap = &object.text[previous..range.start];
            let start = utf16 + gap.encode_utf16().count();
            utf16 = start + object.text[range.clone()].encode_utf16().count();
            previous = range.end;
            text.push_str(gap);
            text.push_str(inserted);
            changes.push(ObjectTextEdit {
                start,
                end: utf16,
                text: inserted.to_owned(),
                join_id,
            });
        }
        text.push_str(&object.text[previous..]);
        if text.len() > MAX_EDIT_BYTES {
            return Err(PdfError::Limit);
        }
        *remaining = remaining.checked_sub(text.len()).ok_or(PdfError::Limit)?;
        output.push(ObjectTextReplacement {
            id: object.id.clone(),
            text,
            count: changes.len(),
            edits: changes,
        });
    }
    Ok(())
}

fn replace_page_runs<'a>(
    records: &[form_text::Record],
    page: &'a PageTextEditRequest,
    pattern: &Regex,
    replacement: &str,
    remaining: &mut usize,
    output: &mut Vec<ObjectTextReplacement>,
) -> Result<BTreeSet<&'a str>, PdfError> {
    let mut targets = BTreeMap::new();
    for (index, object) in page.objects.iter().enumerate() {
        if let Some(id) = object.source_object_id.as_deref()
            && (!id.starts_with("native-text-")
                || id.len() > 256
                || targets.insert(id, (index, object)).is_some())
        {
            return Err(PdfError::Invalid("Invalid PDF source text object"));
        }
    }
    let mut handled = BTreeSet::new();
    let mut next_join = 0;
    let mut run: Vec<&ObjectText> = Vec::new();
    let mut bytes = 0;
    let mut flush = |run: &mut Vec<&'a ObjectText>| -> Result<(), PdfError> {
        if run.len() > 1 {
            replace_text_run(run, pattern, replacement, &mut next_join, remaining, output)?;
            handled.extend(run.iter().map(|&target| target.id.as_str()));
        }
        run.clear();
        Ok(())
    };
    let mut expected = None;
    for record in records {
        let target = targets
            .get(record.id.as_str())
            .copied()
            .filter(|(_, object)| !object.text.is_empty() && object.text == record.text);
        if !record.join_previous
            || target.is_none_or(|(index, _)| expected != Some(index))
            || bytes + record.text.len() > MAX_EDIT_BYTES
        {
            flush(&mut run)?;
            bytes = 0;
        }
        expected = target.map(|(index, _)| index + 1);
        if let Some((_, target)) = target {
            bytes += target.text.len();
            run.push(target);
        }
    }
    flush(&mut run)?;
    Ok(handled)
}

pub(crate) fn validate_text_edits(
    source: Option<&[u8]>,
    pages: &[PageTextEditRequest],
    working_bytes: usize,
) -> Result<Vec<PageTextEditResult>, PdfError> {
    use crate::document::page_tree;
    if pages.is_empty() || pages.len() > 4000 {
        return Err(PdfError::Invalid("Invalid PDF replacement page selection"));
    }
    let mut document = source
        .map(|bytes| page_tree::load_pdf(bytes, working_bytes))
        .transpose()?;
    let ids = if let Some(document) = &document {
        if page_tree::has_signatures(document) {
            return Err(PdfError::Signed);
        }
        page_tree::source_pages(document, page_tree::page_root(document)?)?
    } else {
        Vec::new()
    };
    let mut seen = std::collections::BTreeSet::new();
    let mut remaining: usize = 2 * 1024 * 1024;
    let mut result = Vec::with_capacity(pages.len());
    let mut inspected = Vec::new();
    for page in pages {
        check_edit_budget(&page.edits)?;
        if page.edits.is_empty()
            || page.objects.len() > MAX_PAGE_REPLACEMENT_TARGETS
            || page.text_edits_before_objects > page.edits.len()
            || page.include_source_content_objects
                && (page.text_edits_before_objects == 0 || page.source_index.is_none())
        {
            return Err(PdfError::Invalid("Invalid PDF replacement page"));
        }
        let (before, after) = page.edits.split_at(page.text_edits_before_objects);
        if before.iter().any(|edit| edit.unmanaged_source_only) {
            return Err(PdfError::Invalid("Invalid PDF source text edit prefix"));
        }
        for edit in &page.edits {
            remaining = remaining
                .checked_sub(edit.query.len().saturating_add(edit.replacement.len()))
                .ok_or(PdfError::Limit)?;
        }
        let last = page
            .edits
            .last()
            .ok_or(PdfError::Invalid("Missing PDF replacement expression"))?;
        if !page.protected_source_ids.is_empty()
            && (page.source_index.is_none()
                || last.occurrence.is_none()
                || last.expected_count.is_some()
                || after.is_empty()
                || !content_objects::valid_source_object_ids(&page.protected_source_ids))
        {
            return Err(PdfError::Invalid("Invalid protected PDF text targets"));
        }
        let mut modeled = ModeledOccurrence {
            protected: &page.protected_source_ids,
            targets: BTreeMap::new(),
            replacements: Vec::new(),
        };
        if after.len() == 1 && last.occurrence.is_some() && last.expected_count.is_none() {
            for object in &page.objects {
                if let Some(id) = object.source_object_id.as_deref()
                    && (!id.starts_with("native-text-")
                        || id.len() > 256
                        || modeled.targets.insert(id, object).is_some())
                {
                    return Err(PdfError::Invalid("Invalid PDF source text object"));
                }
            }
        }
        let mut records = Vec::new();
        let count = match page.source_index {
            Some(index) => {
                if !seen.insert(index) {
                    return Err(PdfError::Invalid("Repeated PDF replacement page"));
                }
                let id = *ids
                    .get(index)
                    .ok_or(PdfError::Invalid("Unknown PDF replacement page"))?;
                let document = document
                    .as_mut()
                    .ok_or(PdfError::Invalid("Missing PDF replacement source"))?;
                let prefix_counts = apply_text_edits(document, id, before, working_bytes)?;
                if last.unmanaged_source_only
                    && last.join_text_styles
                    && last.expected_count.is_none()
                    && page
                        .objects
                        .iter()
                        .filter(|object| object.source_object_id.is_some())
                        .take(2)
                        .count()
                        == 2
                {
                    records = form_text::page_records(document, id, working_bytes)?;
                }
                if page.include_source_content_objects {
                    inspected.push(SourceInspectionPage {
                        object_id: id,
                        source_index: index,
                        result_index: result.len(),
                    });
                }
                let counts = if after.is_empty() {
                    prefix_counts
                } else {
                    // Whole-page replacement counts the managed text in the object layer.
                    if last.occurrence.is_none()
                        && !last.unmanaged_source_only
                        && !after.iter().any(|edit| edit.unmanaged_source_only)
                        && !page.include_source_content_objects
                    {
                        content_objects::exclude_native_text_sources(
                            document,
                            id,
                            &page.source_content_object_ids,
                            working_bytes,
                        )?;
                    }
                    let modeled = (!modeled.targets.is_empty() || !modeled.protected.is_empty())
                        .then_some(&mut modeled);
                    prepare_text_edits(
                        document,
                        id,
                        after,
                        working_bytes,
                        modeled,
                        &page.source_content_object_ids,
                        false,
                    )?
                    .0
                };
                *counts
                    .last()
                    .ok_or(PdfError::Invalid("Missing PDF replacement result"))?
            }
            None => {
                if page.edits.len() != 1 || !before.is_empty() {
                    return Err(PdfError::Invalid(
                        "Invalid native text edits for a blank PDF page",
                    ));
                }
                0
            }
        };
        let pattern = last.pattern()?;
        let mut objects = Vec::new();
        let handled = replace_page_runs(
            &records,
            page,
            &pattern,
            &last.replacement,
            &mut remaining,
            &mut objects,
        )?;
        let mut ids = std::collections::BTreeSet::new();
        for object in &page.objects {
            if !ids.insert(&object.id) {
                return Err(PdfError::Invalid("Duplicate PDF text object"));
            }
            if handled.contains(object.id.as_str()) {
                if object.id.trim().is_empty()
                    || object.id.len() > 256
                    || object.text.len() > MAX_EDIT_BYTES
                {
                    return Err(PdfError::Invalid("Invalid PDF text object"));
                }
                remaining = remaining
                    .checked_sub(object.id.len() + object.text.len())
                    .ok_or(PdfError::Limit)?;
                continue;
            }
            if let Some(replacement) = replace_object_text(object, last, &pattern, &mut remaining)?
            {
                objects.push(replacement);
            }
        }
        for replacement in modeled.replacements {
            remaining = remaining
                .checked_sub(
                    replacement.text.len()
                        + replacement.edits[0].text.len()
                        + std::mem::size_of::<ObjectTextEdit>(),
                )
                .ok_or(PdfError::Limit)?;
            objects.push(replacement);
        }
        result.push(PageTextEditResult {
            count,
            objects,
            source_content_objects: page.include_source_content_objects.then(Vec::new),
        });
    }
    if let Some(document) = document.as_ref().filter(|_| !inspected.is_empty()) {
        let page_ids: Vec<_> = inspected.iter().map(|page| page.object_id).collect();
        let (inventory, _) =
            content_objects::read_editable_content_objects(document, &page_ids, working_bytes)?;
        for mut object in inventory {
            let page = &inspected[object.source_index];
            object.source_index = page.source_index;
            result[page.result_index]
                .source_content_objects
                .get_or_insert_with(Vec::new)
                .push(object);
        }
    }
    Ok(result)
}

#[cfg(test)]
mod tests {
    use lopdf::{Document, Object, ObjectId, Stream, dictionary};

    use super::{PdfTextEdit, apply_text_edits};

    const MEMORY: usize = 32 * 1024 * 1024;

    #[test]
    fn bulk_hits_can_share_a_middle_object_without_sharing_utf16_offsets() {
        let mut page: super::PageTextEditRequest = serde_json::from_value(serde_json::json!({
            "sourceIndex":0, "edits":[], "objects":[
                {"id":"one","text":"😀ab","sourceObjectId":"native-text-1"},
                {"id":"two","text":"cdabcdab","sourceObjectId":"native-text-2"},
                {"id":"three","text":"cd!","sourceObjectId":"native-text-3"}
            ]
        }))
        .expect("three consecutive native runs");
        let records: Vec<_> = page
            .objects
            .iter()
            .enumerate()
            .map(|(index, object)| super::form_text::Record {
                id: object
                    .source_object_id
                    .clone()
                    .expect("bound native target"),
                text: object.text.clone(),
                join_previous: index > 0,
                starts_paint: true,
            })
            .collect();
        let edit = PdfTextEdit::new("abcd".into(), "X".into(), true, false);
        let pattern = edit.pattern().expect("literal query");
        let mut output = Vec::new();
        let mut remaining = MEMORY;
        let handled =
            super::replace_page_runs(&records, &page, &pattern, "X", &mut remaining, &mut output)
                .expect("match two split occurrences and one interior occurrence");
        assert_eq!(
            handled.len(),
            3,
            "no second replacement pass over participating objects"
        );
        let json = serde_json::to_value(output).expect("serialize native result");
        assert_eq!(
            json[0]["text"], "😀X",
            "first replacement follows the surrogate pair"
        );
        assert_eq!(json[0]["edits"][0]["start"], 2, "offsets are UTF-16");
        assert_eq!(
            json[1]["text"], "XX",
            "the middle fragment also begins the last hit"
        );
        assert_eq!(
            json[1]["edits"],
            serde_json::json!([
                {"start":0,"end":2,"text":"","joinId":1},
                {"start":2,"end":6,"text":"X"},
                {"start":6,"end":8,"text":"X","joinId":2}
            ]),
            "each joined edit is distinguishable from a complete match"
        );
        assert_eq!(json[2]["text"], "!", "last suffix preserved");
        page.objects.swap(0, 2);
        let mut reordered = Vec::new();
        let handled = super::replace_page_runs(
            &records,
            &page,
            &pattern,
            "X",
            &mut remaining,
            &mut reordered,
        )
        .expect("reordered targets fall back to individual replacement");
        assert!(
            handled.is_empty() && reordered.is_empty(),
            "never join across changed paint order"
        );
        page.objects.swap(0, 2);
        page.objects[1].source_object_id = None;
        let mut output = Vec::new();
        let handled =
            super::replace_page_runs(&records, &page, &pattern, "X", &mut remaining, &mut output)
                .expect("a removed or locked target breaks the run");
        assert!(
            handled.is_empty() && output.is_empty(),
            "no split hit can jump a missing owner"
        );
    }

    #[test]
    fn adjacent_form_records_keep_utf16_offsets_and_require_all_owners() {
        let records = [
            super::form_text::Record {
                id: "a".into(),
                text: "😀ab".into(),
                join_previous: false,
                starts_paint: true,
            },
            super::form_text::Record {
                id: "b".into(),
                text: "cd尾".into(),
                join_previous: true,
                starts_paint: true,
            },
        ];
        let mut edit = PdfTextEdit::new("abcd".into(), "替".into(), true, false);
        edit.occurrence = Some(0);
        edit.join_adjacent_shows = true;
        edit.join_font_changes = true;
        edit.join_text_styles = true;
        let mut legacy_seen = 0;
        super::match_form_text(
            &records,
            &edit,
            &edit.pattern().expect("query"),
            &mut legacy_seen,
            None,
        )
        .expect("legacy ordinal search");
        assert_eq!(
            legacy_seen, 0,
            "earlier snapshots kept separate Form paints"
        );
        edit.join_form_paints = true;
        for (locked, stale) in [(false, false), (true, false), (false, true)] {
            let a = super::ObjectText {
                id: "one".into(),
                text: "😀ab".into(),
                source_object_id: None,
            };
            let b = super::ObjectText {
                id: "two".into(),
                text: if stale { "旧" } else { "cd尾" }.into(),
                source_object_id: None,
            };
            let protected = if locked {
                vec!["b".to_string()]
            } else {
                Vec::new()
            };
            let mut live = super::ModeledOccurrence {
                protected: &protected,
                targets: [("a", &a), ("b", &b)].into_iter().collect(),
                replacements: Vec::new(),
            };
            let mut seen = 0;
            super::match_form_text(
                &records,
                &edit,
                &edit.pattern().expect("query"),
                &mut seen,
                Some(&mut live),
            )
            .expect("form search");
            assert_eq!(seen, 1, "even a protected match consumes one ordinal");
            if locked || stale {
                assert!(live.replacements.is_empty(), "no partial updates");
            } else {
                assert_eq!(live.replacements[0].edits[0].start, 2, "UTF-16 offset");
                assert_eq!(live.replacements[0].text, "😀替", "preserve prefix");
                assert_eq!(live.replacements[1].text, "尾", "preserve suffix");
            }
        }
    }

    #[test]
    fn joined_ordinal_keeps_two_owners_and_rejects_a_protected_tail() {
        let first = super::ObjectText {
            id: "first".to_owned(),
            text: "😀ab".to_owned(),
            source_object_id: None,
        };
        let last = super::ObjectText {
            id: "last".to_owned(),
            text: "cd后".to_owned(),
            source_object_id: None,
        };
        let targets =
            std::collections::BTreeMap::from([(7, (&first, Some(0))), (8, (&last, Some(0)))]);
        let segments =
            [(&first, 0, 0), (&last, 1, first.text.len())].map(|(object, index, start)| {
                super::Segment {
                    index,
                    operation: index,
                    operation_start: start,
                    text: object.text.clone(),
                    range: start..start + object.text.len(),
                    edits: Vec::new(),
                }
            });
        let pattern = regex::Regex::new("abcd").expect("valid test regex");
        let hit = pattern.find("😀abcd后").expect("word spans both operators");
        for locked in [false, true] {
            let protected = if locked {
                std::collections::BTreeSet::from([8])
            } else {
                Default::default()
            };
            let mut replacements = Vec::new();
            let mut scope = super::ModeledTextMatch {
                first: 7,
                protected: &protected,
                targets: &targets,
                replacements: &mut replacements,
            };
            assert!(
                scope.route(&segments, hit, "字").expect("route ordinal"),
                "managed matches never fall through"
            );
            if locked {
                assert!(
                    replacements.is_empty(),
                    "a locked tail protects both owners"
                );
            } else {
                assert_eq!(replacements.len(), 2, "edit both owners in one transaction");
                assert_eq!(
                    replacements[0].text, "😀字",
                    "replacement belongs to the first object"
                );
                assert_eq!(
                    replacements[0].edits[0].start, 2,
                    "the emoji occupies two UTF-16 units"
                );
                assert_eq!(
                    replacements[1].text, "后",
                    "keep the tail's formatting owner"
                );
            }
        }
    }

    #[test]
    fn authored_replacements_report_original_utf16_ranges_for_separate_matches() {
        let source = super::ObjectText {
            id: "record".into(),
            text: "😀a middle a".into(),
            source_object_id: None,
        };
        let edit = PdfTextEdit::new("a".into(), "Z".into(), true, false);
        let mut budget = MEMORY;
        let result = super::replace_object_text(
            &source,
            &edit,
            &edit.pattern().expect("pattern"),
            &mut budget,
        )
        .expect("replace author text")
        .expect("two changed matches");
        assert_eq!(result.text, "😀Z middle Z");
        assert_eq!(result.count, 2);
        let ranges: Vec<_> = result
            .edits
            .iter()
            .map(|edit| (edit.start, edit.end, edit.text.as_str()))
            .collect();
        assert_eq!(
            ranges,
            [(2, 3, "Z"), (11, 12, "Z")],
            "ranges address the original UTF-16 record and preserve the middle run"
        );
        assert_eq!(
            source.text, "😀a middle a",
            "validation cannot mutate the input record"
        );
    }

    #[test]
    fn authored_replacement_range_payload_is_charged_to_the_shared_budget() {
        let source = super::ObjectText {
            id: "record".into(),
            text: "a a a".into(),
            source_object_id: None,
        };
        let edit = PdfTextEdit::new("a".into(), "LONG".into(), true, false);
        let mut budget = source.id.len() + source.text.len() + 16;
        assert!(
            super::replace_object_text(
                &source,
                &edit,
                &edit.pattern().expect("pattern"),
                &mut budget
            )
            .is_err(),
            "range payloads cannot bypass the replacement memory budget"
        );
    }

    fn fixture() -> (Document, ObjectId, ObjectId) {
        let mut document = Document::with_version("1.7");
        let root = document.add_object(dictionary! { "Type" => "Pages" });
        let font = document.add_object(dictionary! {
            "Type" => "Font", "Subtype" => "Type1", "BaseFont" => "Helvetica",
            "Encoding" => "WinAnsiEncoding"
        });
        let stream = document.add_object(Stream::new(
            dictionary! {},
            b"BT /F1 12 Tf 20 100 Td [(Hel) -20 (lo) 5 ( World)] TJ T* (HELLO) Tj (hello) ' ET"
                .to_vec(),
        ));
        let page = dictionary! {
            "Type" => "Page", "Parent" => root, "MediaBox" => vec![0.into(), 0.into(), 200.into(), 200.into()],
            "Resources" => dictionary! { "Font" => dictionary! { "F1" => font } },
            "Contents" => stream
        };
        let first = document.add_object(page.clone());
        let second = document.add_object(page);
        let tree = document.get_dictionary_mut(root).expect("page tree");
        tree.set(
            "Kids",
            vec![Object::Reference(first), Object::Reference(second)],
        );
        tree.set("Count", 2);
        let catalog = document.add_object(dictionary! { "Type" => "Catalog", "Pages" => root });
        document.trailer.set("Root", catalog);
        (document, first, second)
    }

    #[test]
    fn style_boundaries_are_versioned_and_do_not_join_across_positions() {
        let (mut doc, page, _) = fixture();
        let data = b"BT /F1 10 Tf (ab) Tj 1 0 0 rg 2 Tc (cd) Tj (ab) Tj 0 5 Td (cd) Tj ET";
        let id = doc.add_object(Stream::new(dictionary! {}, data.to_vec()));
        doc.get_dictionary_mut(page)
            .expect("page")
            .set("Contents", id);
        let mut edit = PdfTextEdit::new("abcd".into(), "updated".into(), true, false);
        edit.join_adjacent_shows = true;
        edit.join_font_changes = true;
        edit.unmanaged_source_only = true;
        let old = apply_text_edits(&mut doc, page, &[edit.clone()], MEMORY).expect("old edit");
        assert_eq!(old, [0], "old snapshots stop at colors");
        edit.join_text_styles = true;
        let new = apply_text_edits(&mut doc, page, &[edit], MEMORY).expect("styled edit");
        assert_eq!(new, [1], "a position change starts a new run");
        let data = doc
            .get_page_content_with_limit(page, MEMORY)
            .expect("reopen");
        let ops = lopdf::content::Content::decode(&data)
            .expect("operators")
            .operations;
        assert_eq!(ops[3].operator, "rg", "keep color operator");
        assert_eq!(ops[4].operands, vec![Object::Integer(2)], "keep spacing");
    }

    #[test]
    fn font_changes_keep_original_slots_when_reopened() {
        let (mut document, page, other) = fixture();
        let original = document.get_page_contents(other);
        let second = document.add_object(dictionary! {
            "Type" => "Font", "Subtype" => "Type1", "BaseFont" => "Courier",
            "Encoding" => "WinAnsiEncoding"
        });
        let id = document.add_object(Stream::new(dictionary! {},
            b"BT /F1 12 Tf (Hel) Tj /F2 10 Tf [(lo) 5 ( world)] TJ T* (Hel) Tj T* /F1 12 Tf (lo) Tj ET".to_vec()));
        let node = document.get_dictionary_mut(page).expect("first page");
        node.set("Contents", id);
        node.get_mut(b"Resources")
            .and_then(Object::as_dict_mut)
            .and_then(|resources| resources.get_mut(b"Font"))
            .and_then(Object::as_dict_mut)
            .expect("font dictionary")
            .set("F2", second);
        let mut edit = PdfTextEdit::new("Hello".into(), "Good".into(), true, true);
        edit.join_adjacent_shows = true;
        edit.unmanaged_source_only = true;
        let legacy =
            apply_text_edits(&mut document, page, &[edit.clone()], MEMORY).expect("legacy edit");
        assert_eq!(legacy, [0], "old edits must stop at font changes");
        edit.join_font_changes = true;
        edit.expected_count = Some(1);
        let count = apply_text_edits(&mut document, page, &[edit], MEMORY).expect("new edit");
        assert_eq!(count, [1], "do not join across line advances");
        let mut bytes = Vec::new();
        document.save_to(&mut bytes).expect("save");
        let reopened = Document::load_mem(&bytes).expect("reopen");
        assert_eq!(
            reopened.get_page_contents(other),
            original,
            "leave the other page untouched"
        );
        let body = reopened
            .get_page_content_with_limit(page, MEMORY)
            .expect("page stream");
        let content = lopdf::content::Content::decode(&body).expect("decode operators");
        let ops = content.operations;
        assert_eq!(
            ops[2].operands[0].as_str().expect("first text"),
            b"Good",
            "first font owns replacement"
        );
        assert_eq!(
            ops[3].operands[0].as_name().expect("font"),
            b"F2",
            "retain Tf"
        );
        let tail = ops[4].operands[0].as_array().expect("TJ");
        assert_eq!(
            tail[0].as_str().expect("prefix"),
            b"",
            "remove consumed prefix"
        );
        assert_eq!(
            tail[1].as_i64().expect("kerning"),
            5,
            "leave spacing after match"
        );
        assert_eq!(
            tail[2].as_str().expect("suffix"),
            b" world",
            "retain remaining text"
        );
    }

    #[test]
    fn joined_ordinal_replays_only_the_second_split_word() {
        let (mut document, page, _) = fixture();
        let stream = document.add_object(Stream::new(
            dictionary! {},
            b"BT /F1 12 Tf 40 400 Td (Hel) Tj [(lo He)] TJ (llo) Tj ET".to_vec(),
        ));
        document
            .get_dictionary_mut(page)
            .unwrap()
            .set("Contents", stream);
        let mut edit = PdfTextEdit::new("Hello".into(), "World".into(), true, true);
        edit.occurrence = Some(1);
        edit.expected_count = Some(1);
        edit.join_adjacent_shows = true;
        assert_eq!(
            apply_text_edits(&mut document, page, &[edit], MEMORY).unwrap(),
            [1]
        );
        let source = document
            .get_page_content_with_limit(page, 16 * 1024 * 1024)
            .unwrap();
        let content = lopdf::content::Content::decode(&source).unwrap();
        assert_eq!(content.operations[3].operands[0].as_str().unwrap(), b"Hel");
        let array = content.operations[4].operands[0].as_array().unwrap();
        assert_eq!(array[0].as_str().unwrap(), b"lo World");
        assert_eq!(content.operations[5].operands[0].as_str().unwrap(), b"");
    }

    #[test]
    fn joined_show_edits_reopen_across_streams_but_not_line_advances() {
        let (mut document, first, second) = fixture();
        let original = document
            .get_page_content_with_limit(second, 16 * 1024 * 1024)
            .unwrap();
        let streams = [
            b"BT /F1 12 Tf 20 100 Td (Hel) Tj".as_slice(),
            b"[-25 (lo) 12 ( world)] TJ T* (Hel) Tj T* (lo) Tj ET".as_slice(),
        ]
        .map(|bytes| {
            Object::Reference(document.add_object(Stream::new(dictionary! {}, bytes.to_vec())))
        });
        document
            .get_dictionary_mut(first)
            .unwrap()
            .set("Contents", streams.to_vec());
        let mut edit = PdfTextEdit::new("Hello".into(), "Good".into(), true, true);
        edit.unmanaged_source_only = true;
        let legacy = apply_text_edits(&mut document, first, &[edit.clone()], MEMORY).unwrap();
        assert_eq!(legacy, [0]);
        edit.join_adjacent_shows = true;
        edit.expected_count = Some(1);
        assert_eq!(
            apply_text_edits(&mut document, first, &[edit], MEMORY).unwrap(),
            [1]
        );
        let mut bytes = Vec::new();
        document.save_to(&mut bytes).unwrap();
        let saved = Document::load_mem(&bytes).unwrap();
        assert_eq!(
            saved
                .get_page_content_with_limit(second, 16 * 1024 * 1024)
                .unwrap(),
            original
        );
        assert_eq!(saved.get_page_contents(first).len(), 2);
        let content = lopdf::content::Content::decode(
            &saved
                .get_page_content_with_limit(first, 16 * 1024 * 1024)
                .unwrap(),
        )
        .unwrap();
        let shows: Vec<_> = content
            .operations
            .iter()
            .filter(|op| op.operator == "Tj" || op.operator == "TJ")
            .collect();
        assert_eq!(shows.len(), 4);
        assert_eq!(shows[0].operands[0].as_str().unwrap(), b"Good");
        let parts = shows[1].operands[0].as_array().unwrap();
        assert_eq!(parts.len(), 3);
        assert_eq!(parts[0].as_str().unwrap(), b"");
        assert_eq!(parts[1].as_i64().unwrap(), 12);
        assert_eq!(parts[2].as_str().unwrap(), b" world");
        assert_eq!(shows[2].operands[0].as_str().unwrap(), b"Hel");
        assert_eq!(shows[3].operands[0].as_str().unwrap(), b"lo");
    }

    #[test]
    fn replaces_split_strings_in_order_without_changing_a_shared_page_stream() {
        let (mut document, first, second) = fixture();
        let original = document
            .get_page_content_with_limit(second, 16 * 1024 * 1024)
            .unwrap();
        let mut edit = PdfTextEdit::new("hello".into(), "Good".into(), false, true);
        edit.occurrence = Some(0);
        edit.expected_count = Some(1);
        let counts = apply_text_edits(&mut document, first, &[edit], MEMORY)
            .expect("replace the first match across a TJ array");
        assert_eq!(counts, [1], "only the requested occurrence is replaced");
        assert_eq!(
            document
                .get_page_content_with_limit(second, 16 * 1024 * 1024)
                .unwrap(),
            original,
            "shared page content stays untouched"
        );
        let text = document.extract_text(&[1]).expect("read back edited text");
        assert!(
            text.contains("Good World") && text.contains("HELLO") && text.contains("hello"),
            "edited page retains unselected text: {text:?}"
        );
    }

    #[test]
    fn rejects_unrepresentable_glyphs_and_stale_counts_before_setting_contents() {
        let (mut document, first, _) = fixture();
        let original = document
            .get_page_content_with_limit(first, 16 * 1024 * 1024)
            .unwrap();
        let unsupported = PdfTextEdit::new("Hello".into(), "\u{4e2d}".into(), true, false);
        assert!(
            apply_text_edits(&mut document, first, &[unsupported], MEMORY).is_err(),
            "a standard Western font cannot encode the requested CJK character"
        );
        let mut stale = PdfTextEdit::new("Hello".into(), "Hi".into(), true, false);
        stale.expected_count = Some(9);
        assert!(
            apply_text_edits(&mut document, first, &[stale], MEMORY).is_err(),
            "reject stale source match count"
        );
        assert_eq!(
            document
                .get_page_content_with_limit(first, 16 * 1024 * 1024)
                .unwrap(),
            original,
            "failed edits leave the source content intact"
        );
    }
}
