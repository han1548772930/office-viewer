//! Native DrawingML page decorations use the same prepared transparent tiles as
//! the editor/print scene. Author source, media and freshness are separate.
use super::{
    CONTENT_NAMESPACES, PageGeometry, REL_IMAGE, WriteContext, get, source_xml, xml, xml_attribute,
};
use crate::{ExportError, opc::Package};
use office_io_common::{
    chart_xml,
    document_watermark::{
        self as contract, Author, Layer, Projection, Scope, Source, StoryAssociation,
    },
    sheet_watermark::{WatermarkTile, author_fingerprint, media_fingerprint},
};
use serde::Deserialize;
use serde_json::Value;
use std::collections::BTreeMap;

#[path = "docx_watermark_conditional_header.rs"]
mod conditional_header;
#[path = "docx_watermark_endnote_sections.rs"]
mod endnote_sections;
#[path = "docx_watermark_note_break_projection.rs"]
mod note_break_projection;
#[path = "docx_watermark_note_decoration_flow.rs"]
mod note_decoration_flow;
#[path = "docx_watermark_note_decoration_projection.rs"]
mod note_decoration_projection;
#[path = "docx_watermark_note_reference_source.rs"]
mod note_reference_source;
#[path = "docx_watermark_office_defaults.rs"]
mod office_defaults;
#[path = "docx_watermark_package_proof.rs"]
mod package_proof;
#[path = "docx_watermark_page_flow.rs"]
mod page_flow;

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct PreparedTile {
    rule_id: String,
    tile: WatermarkTile,
}
#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct PageAnchor {
    rule_id: String,
    page_index: u32,
    section_id: String,
    width: f64,
    height: f64,
    block_id: String,
    offset: usize,
    owner: String,
    #[serde(default)]
    block_kind: Option<String>,
    #[serde(default)]
    break_source: Option<page_flow::BreakSource>,
    #[serde(default)]
    structure_source: Option<StructureSource>,
    #[serde(default)]
    note_decoration_source: Option<note_decoration_flow::Source>,
    #[serde(default)]
    note_reference_source: Option<note_reference_source::Source>,
    #[serde(default)]
    line_top: Option<f64>,
    #[serde(default)]
    table_continuation: Option<page_flow::TableContinuation>,
    #[serde(default)]
    carrier: Option<String>,
    #[serde(default)]
    header_story: Option<String>,
    #[serde(default)]
    page_number: Option<u32>,
    #[serde(default)]
    watermark_offset_x: Option<f64>,
    #[serde(default)]
    watermark_offset_y: Option<f64>,
}
#[derive(Clone, Debug, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct StructureSource {
    kind: String,
    row: u32,
    #[serde(default)]
    column_id: Option<String>,
    consumed_height: f64,
    row_height: f64,
    content_complete: bool,
}
#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct UnprojectedPage {
    rule_id: String,
    page_index: u32,
    reason: String,
}
#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct HeaderScope {
    rule_id: String,
    section_id: String,
    story: String,
    page_indices: Vec<u32>,
    width: f64,
    height: f64,
}
#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct BlankPage {
    rule_id: String,
    page_index: u32,
    section_id: String,
    width: f64,
    height: f64,
    page_number: u32,
    following_page_number: u32,
    #[serde(default)]
    watermark_offset_x: Option<f64>,
    #[serde(default)]
    watermark_offset_y: Option<f64>,
}
#[derive(Default, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct PageAnchors {
    anchors: Vec<PageAnchor>,
    unprojected_pages: Vec<UnprojectedPage>,
    #[serde(default)]
    header_scopes: Vec<HeaderScope>,
    #[serde(default)]
    blank_pages: Vec<BlankPage>,
    #[serde(default)]
    break_adjustments: Vec<BreakAdjustment>,
    #[serde(default)]
    flow_cuts: Vec<PageFlowCut>,
    #[serde(default)]
    note_decoration_projections: Vec<note_decoration_projection::Projection>,
    #[serde(default)]
    note_break_projections: Vec<note_break_projection::Projection>,
}
#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct PageFlowCut {
    block_id: String,
    page_index: u32,
    owner: String,
    block_kind: String,
    line_top: f64,
    #[serde(default)]
    table_continuation: Option<page_flow::TableContinuation>,
    #[serde(default)]
    structure_source: Option<StructureSource>,
}
#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct BreakAdjustment {
    block_id: String,
    owner: String,
    #[serde(default)]
    preceding_section_id: Option<String>,
    #[serde(default)]
    following_section_id: Option<String>,
    #[serde(default)]
    retain_trailing_page: bool,
}
pub(super) struct PhysicalEvent {
    pub owner: String,
    pub offset: usize,
    pub xml: String,
}
/// Existing image blocks already own native paragraphs. Borrow that paragraph
/// without introducing visible text or a second page-flow authority.
pub(super) fn object_events(
    context: &mut WriteContext<'_>,
    block: &Value,
) -> Result<String, ExportError> {
    let Some(id) = get(block, "id").as_str() else {
        return Ok(String::new());
    };
    let mut xml = String::new();
    for event in context.physical_watermarks.remove(id).unwrap_or_default() {
        if event.owner != context.relationship_owner || event.offset != 0 {
            return Err(invalid("physical object paragraph owner/boundary"));
        }
        xml.push_str(&event.xml);
    }
    Ok(xml)
}
pub(super) fn break_events(
    context: &mut WriteContext<'_>,
    block: &Value,
    original: String,
) -> Result<String, ExportError> {
    let Some(id) = get(block, "id").as_str() else {
        return Ok(original);
    };
    let events = context.physical_watermarks.remove(id).unwrap_or_default();
    if events.is_empty() {
        return Ok(original);
    }
    let mut xml = String::new();
    for event in events {
        if event.owner != context.relationship_owner || event.offset != 0 {
            return Err(invalid("physical break paragraph owner/boundary"));
        }
        xml.push_str(&event.xml);
    }
    page_flow::attach_break_events(&original, &xml)
}
fn object_paragraphs<'a>(
    blocks: &'a [Value],
    output: &mut BTreeMap<&'a str, &'a str>,
    depth: usize,
) -> Result<(), ExportError> {
    if depth > 64 {
        return Err(invalid("physical object paragraph nesting"));
    }
    for block in blocks {
        match get(block, "type").as_str() {
            Some("image" | "divider" | "pageBreak" | "columnBreak" | "sectionBreak") => {
                let id = get(block, "id")
                    .as_str()
                    .ok_or_else(|| invalid("physical object paragraph identity"))?;
                if output
                    .insert(id, get(block, "type").as_str().unwrap_or_default())
                    .is_some()
                {
                    return Err(invalid("physical object paragraph identity repeated"));
                }
            }
            Some("table") => {
                for group in
                    super::table_writer::content_groups(get(get(block, "metadata"), "table"))?
                {
                    object_paragraphs(group.blocks, output, depth + 1)?;
                }
            }
            _ => {}
        }
    }
    Ok(())
}
fn table_models<'a>(
    blocks: &'a [Value],
    output: &mut BTreeMap<&'a str, &'a Value>,
    depth: usize,
) -> Result<(), ExportError> {
    if depth > 32 {
        return Err(invalid("physical table model nesting"));
    }
    for block in blocks {
        if get(block, "type").as_str() != Some("table") {
            continue;
        }
        let id = get(block, "id")
            .as_str()
            .ok_or_else(|| invalid("physical table model identity"))?;
        let table = get(get(block, "metadata"), "table");
        if output.insert(id, table).is_some() {
            return Err(invalid("physical table model identity repeated"));
        }
        for group in super::table_writer::content_groups(table)? {
            table_models(group.blocks, output, depth + 1)?;
        }
    }
    Ok(())
}
fn table_member_blocks<'a>(
    blocks: &'a [Value],
    output: &mut std::collections::BTreeSet<&'a str>,
    depth: usize,
) -> Result<(), ExportError> {
    if depth > 32 {
        return Err(invalid("physical table source membership nesting"));
    }
    for block in blocks {
        let id = get(block, "id")
            .as_str()
            .ok_or_else(|| invalid("physical table source member identity"))?;
        output.insert(id);
        if get(block, "type").as_str() == Some("table") {
            for group in super::table_writer::content_groups(get(get(block, "metadata"), "table"))?
            {
                table_member_blocks(group.blocks, output, depth + 1)?;
            }
        }
    }
    Ok(())
}
/// Source membership follows the validated table model. Completed cursors may
/// retain earlier rows; spanning owners may include later physical-cell source
/// containers. A foreign story/table or a future unrelated row is never valid.
fn table_cursor_members(
    table: &Value,
    current_row: usize,
) -> Result<std::collections::BTreeSet<&str>, ExportError> {
    let rows = get(table, "rows")
        .as_array()
        .ok_or_else(|| invalid("physical table source rows"))?;
    let row_ids = rows
        .iter()
        .enumerate()
        .filter_map(|(index, row)| get(row, "id").as_str().map(|id| (id, index)))
        .collect::<BTreeMap<_, _>>();
    let mut result = std::collections::BTreeSet::new();
    for (origin, row) in rows.iter().enumerate().take(current_row + 1) {
        for cell in get(row, "cells")
            .as_array()
            .ok_or_else(|| invalid("physical table source cells"))?
        {
            table_member_blocks(super::cell_blocks(cell), &mut result, 0)?;
            let span = get(cell, "rowSpan").as_u64().unwrap_or(1);
            let active = span > (current_row - origin) as u64;
            for source in get(get(cell, "style"), "nativeContinuationContent")
                .as_object()
                .into_iter()
                .flat_map(|content| content.values())
            {
                let source_row = get(source, "rowId").as_str().and_then(|id| row_ids.get(id));
                if active || source_row.is_some_and(|index| *index <= current_row) {
                    let blocks = get(source, "blocks")
                        .as_array()
                        .ok_or_else(|| invalid("physical continuation source blocks"))?;
                    table_member_blocks(blocks, &mut result, 0)?;
                }
            }
        }
    }
    Ok(result)
}
fn validate_table_cursor(
    cursor: &page_flow::TableContinuation,
    tables: &BTreeMap<&str, &Value>,
    paragraphs: &BTreeMap<String, super::text_fields::Paragraph<'_>>,
    objects: &BTreeMap<&str, &str>,
    depth: usize,
) -> Result<(), ExportError> {
    if depth > 32 {
        return Err(invalid("physical nested table cursor"));
    }
    let table = tables
        .get(cursor.table_id.as_str())
        .ok_or_else(|| invalid("physical table cursor model disappeared"))?;
    let row = get(table, "rows")
        .as_array()
        .and_then(|rows| rows.get(cursor.row as usize))
        .ok_or_else(|| invalid("physical table row disappeared"))?;
    let row_id = get(row, "id")
        .as_str()
        .map(str::to_owned)
        .unwrap_or_else(|| format!("{}-row-{}", cursor.table_id, cursor.row));
    if row_id != cursor.row_id {
        return Err(invalid(
            "physical table row identity differs from prepared source cursor",
        ));
    }
    let members = table_cursor_members(table, cursor.row as usize)?;
    for id in &cursor.complete {
        if !members.contains(id.as_str())
            || !paragraphs.contains_key(id)
                && !objects.contains_key(id.as_str())
                && !tables.contains_key(id.as_str())
        {
            return Err(invalid(
                "completed physical table source disappeared or belongs to a different source owner",
            ));
        }
    }
    for cut in &cursor.paragraphs {
        if !members.contains(cut.block_id.as_str())
            || !paragraphs.get(&cut.block_id).is_some_and(|paragraph| {
                super::slice_utf16(&paragraph.text, cut.offset, cut.offset).is_some()
            })
        {
            return Err(invalid(
                "physical table paragraph cursor has an invalid UTF-16 source boundary",
            ));
        }
    }
    for nested in &cursor.tables {
        if !members.contains(nested.table_id.as_str()) {
            return Err(invalid(
                "nested physical table cursor belongs to another source owner",
            ));
        }
        validate_table_cursor(nested, tables, paragraphs, objects, depth + 1)?;
    }
    Ok(())
}
fn table_cursor_has_progress(cursor: &page_flow::TableContinuation) -> bool {
    cursor.row > 0
        || cursor.consumed_height.is_some_and(|height| height > 0.0)
        || !cursor.complete.is_empty()
        || cursor.paragraphs.iter().any(|cut| cut.offset > 0)
        || cursor.tables.iter().any(table_cursor_has_progress)
}
fn structure_continuation(
    model: &Value,
    table: &Value,
    id: &str,
    source: &StructureSource,
) -> Result<page_flow::TableContinuation, ExportError> {
    if !source.content_complete
        || !source.consumed_height.is_finite()
        || source.consumed_height < 0.0
        || !source.row_height.is_finite()
        || source.row_height < source.consumed_height
        || source.row_height > 1e9
    {
        return Err(invalid("physical structure source cursor"));
    }
    let (row, _) = super::structures::watermark_row_source(
        model,
        table,
        id,
        &source.kind,
        source.row as usize,
        source.column_id.as_deref(),
    )?;
    let complete = if source.consumed_height > 0.0 {
        get(row, "cells")
            .as_array()
            .into_iter()
            .flatten()
            .flat_map(|cell| super::cell_blocks(cell))
            .map(|block| {
                get(block, "id")
                    .as_str()
                    .map(str::to_owned)
                    .ok_or_else(|| invalid("physical structure row member ID"))
            })
            .collect::<Result<Vec<_>, _>>()?
    } else {
        Vec::new()
    };
    Ok(page_flow::TableContinuation {
        table_id: id.into(),
        row: source.row,
        row_id: get(row, "id")
            .as_str()
            .ok_or_else(|| invalid("physical structure row ID"))?
            .into(),
        consumed_height: Some(source.consumed_height),
        source_height: Some(source.row_height),
        repeat_header: false,
        complete,
        paragraphs: Vec::new(),
        tables: Vec::new(),
    })
}
struct MediaTile {
    tile: WatermarkTile,
    bytes: Option<Vec<u8>>,
    media_part: Option<String>,
    media_signature: String,
    png_width: u32,
    png_height: u32,
}
pub(super) struct Plan {
    source: Option<Source>,
    tiles: BTreeMap<String, MediaTile>,
    next_drawing: u32,
    next_media: u32,
    page_anchors: PageAnchors,
    note_break_projections: Vec<note_break_projection::Projection>,
    page_flow: page_flow::Plan,
    conditional_headers: conditional_header::Plan,
    section_indices: BTreeMap<String, u32>,
}
fn invalid(message: &str) -> ExportError {
    ExportError::invalid(format!("DOCX_WATERMARK_INVALID: {message}"))
}
fn empty_note_page_flow_source() -> Source {
    Source {
        version: 1,
        author: Author {
            version: 1,
            rules: Vec::new(),
        },
        section_indices: BTreeMap::new(),
        projections: Vec::new(),
        story_associations: Vec::new(),
        physical_layout_sources: BTreeMap::new(),
        page_flows: Vec::new(),
        page_flow_dependencies: BTreeMap::new(),
        unprojected_rules: Vec::new(),
    }
}
impl Plan {
    pub fn new(
        model: &Value,
        sections: &[super::section_geometry::Section],
    ) -> Result<Self, ExportError> {
        let raw = get(model, "watermark");
        let note_break_projections = if get(model, "officeDocumentNoteBreakProjections").is_null() {
            Vec::new()
        } else {
            serde_json::from_value::<Vec<note_break_projection::Projection>>(
                get(model, "officeDocumentNoteBreakProjections").clone(),
            )
            .map_err(|error| invalid(&format!("native note break preparation: {error}")))?
        };
        if note_break_projections.len() > 4096 {
            return Err(invalid("native note break preparation budget"));
        }
        let mut plan = Self {
            source: None,
            tiles: BTreeMap::new(),
            next_drawing: 1_610_612_736,
            next_media: 1,
            page_anchors: PageAnchors::default(),
            note_break_projections,
            page_flow: page_flow::Plan::default(),
            conditional_headers: conditional_header::Plan::default(),
            section_indices: BTreeMap::new(),
        };
        if raw.is_null() {
            if !get(model, "officeDocumentWatermarkTiles").is_null()
                || !get(model, "officeDocumentWatermarkPageAnchors").is_null()
            {
                return Err(invalid("prepared tiles/anchors have no author"));
            }
            if !plan.note_break_projections.is_empty() {
                plan.source = Some(empty_note_page_flow_source());
            }
            return Ok(plan);
        }
        let author: Author =
            serde_json::from_value(raw.clone()).map_err(|error| invalid(&error.to_string()))?;
        author.validate().map_err(ExportError::invalid)?;
        if author.rules.is_empty() {
            if !plan.note_break_projections.is_empty() {
                plan.source = Some(empty_note_page_flow_source());
            }
            return Ok(plan);
        }
        let indices = sections
            .iter()
            .enumerate()
            .map(|(index, section)| (section.id.as_str(), index as u32))
            .collect::<BTreeMap<_, _>>();
        plan.section_indices = indices
            .iter()
            .map(|(id, index)| ((*id).to_owned(), *index))
            .collect();
        let mut section_indices = BTreeMap::new();
        for rule in &author.rules {
            if let Scope::Section { section_id } = &rule.scope {
                let index = indices
                    .get(section_id.as_str())
                    .ok_or_else(|| invalid("author scope refers to an unknown section"))?;
                section_indices.insert(rule.id.clone(), *index);
            }
        }
        let supplied: Vec<PreparedTile> = serde_json::from_value(
            get(model, "officeDocumentWatermarkTiles").clone(),
        )
        .map_err(|_| invalid("prepared Canvas tiles are required for authored watermarks"))?;
        let rules = author
            .rules
            .iter()
            .map(|rule| (rule.id.as_str(), rule))
            .collect::<BTreeMap<_, _>>();
        let mut resident = 0usize;
        for prepared in supplied {
            let rule = rules
                .get(prepared.rule_id.as_str())
                .ok_or_else(|| invalid("prepared tile has no matching author rule"))?;
            if plan.tiles.contains_key(&prepared.rule_id)
                || prepared.tile.author_fingerprint
                    != author_fingerprint(&rule.watermark).map_err(ExportError::invalid)?
            {
                return Err(invalid("duplicate or stale prepared tile"));
            }
            let png = prepared.tile.png().map_err(ExportError::invalid)?;
            resident = resident
                .checked_add(png.bytes.len())
                .filter(|bytes| *bytes <= 64 * 1024 * 1024)
                .ok_or_else(|| invalid("prepared PNG media exceeds 64 MiB"))?;
            plan.tiles.insert(
                prepared.rule_id,
                MediaTile {
                    tile: prepared.tile,
                    media_signature: media_fingerprint(&png.bytes),
                    bytes: Some(png.bytes),
                    media_part: None,
                    png_width: png.width,
                    png_height: png.height,
                },
            );
        }
        if plan.tiles.len() != author.rules.len() {
            return Err(invalid("some authored objects have no prepared tile"));
        }
        if author
            .rules
            .iter()
            .any(|rule| matches!(rule.scope, Scope::Pages { .. }) || rule.placement.is_some())
            || !get(model, "officeDocumentWatermarkPageAnchors").is_null()
        {
            plan.page_anchors =
                serde_json::from_value(get(model, "officeDocumentWatermarkPageAnchors").clone())
                    .map_err(|_| {
                        invalid("physical-page scope needs current layout anchor preparation")
                    })?;
        }
        let header_pages = plan
            .page_anchors
            .header_scopes
            .iter()
            .try_fold(0usize, |count, scope| {
                count.checked_add(scope.page_indices.len())
            })
            .ok_or_else(|| invalid("physical header page budget"))?;
        if plan.page_anchors.header_scopes.len() > 4096
            || plan.page_anchors.break_adjustments.len() > 4096
            || plan.page_anchors.flow_cuts.len() > 4096
            || plan.page_anchors.note_break_projections.len() > 4096
            || plan.page_anchors.anchors.len()
                + plan.page_anchors.unprojected_pages.len()
                + plan.page_anchors.blank_pages.len()
                + header_pages
                > 4096
        {
            return Err(invalid("physical page anchor budget"));
        }
        if !plan.note_break_projections.is_empty()
            && !plan.page_anchors.note_break_projections.is_empty()
        {
            return Err(invalid("native note breaks have two preparation owners"));
        }
        let mut seen_pages = std::collections::BTreeSet::new();
        for (id, page) in plan
            .page_anchors
            .anchors
            .iter()
            .map(|anchor| (&anchor.rule_id, anchor.page_index))
            .chain(
                plan.page_anchors
                    .unprojected_pages
                    .iter()
                    .map(|page| (&page.rule_id, page.page_index)),
            )
            .chain(plan.page_anchors.header_scopes.iter().flat_map(|scope| {
                scope
                    .page_indices
                    .iter()
                    .map(move |page| (&scope.rule_id, *page))
            }))
        {
            let rule = rules
                .get(id.as_str())
                .ok_or_else(|| invalid("physical page anchor has no author rule"))?;
            let in_scope = match &rule.scope {
                Scope::Pages {
                    start_page,
                    end_page,
                } => page + 1 >= *start_page && page + 1 <= *end_page,
                Scope::Document | Scope::Section { .. } => rule.placement.is_some(),
            };
            if page >= 40_000 || !in_scope || !seen_pages.insert((id, page)) {
                return Err(invalid("duplicate/out-of-scope physical page anchor"));
            }
        }
        for page in &plan.page_anchors.blank_pages {
            let rule = rules
                .get(page.rule_id.as_str())
                .ok_or_else(|| invalid("blank page author"))?;
            validate_offsets(
                page.watermark_offset_x,
                page.watermark_offset_y,
                rule.placement.is_some(),
            )?;
            if rule.placement.is_some() && page.watermark_offset_x.is_none() {
                return Err(invalid("blank page native placement was not resolved"));
            }
            let matches = match &rule.scope {
                Scope::Document => true,
                Scope::Section { section_id } => section_id == &page.section_id,
                Scope::Pages {
                    start_page,
                    end_page,
                } => page.page_index + 1 >= *start_page && page.page_index + 1 <= *end_page,
            };
            if page.page_index >= 40_000
                || !matches
                || rule.header_stories.is_some()
                || indices
                    .get(page.section_id.as_str())
                    .is_none_or(|index| *index == 0)
                || !seen_pages.insert((&page.rule_id, page.page_index))
                || !(1..=2_147_483_647).contains(&page.page_number)
                || !(1..=2_147_483_647).contains(&page.following_page_number)
            {
                return Err(invalid("blank page section/number/scope"));
            }
        }
        let mut header_ids = std::collections::BTreeSet::new();
        for scope in &plan.page_anchors.header_scopes {
            let rule = rules
                .get(scope.rule_id.as_str())
                .ok_or_else(|| invalid("physical header scope author"))?;
            if !indices.contains_key(scope.section_id.as_str())
                || scope.page_indices.is_empty()
                || rule.placement.is_some()
                || !["header", "firstPageHeader", "evenPageHeader"].contains(&scope.story.as_str())
                || rule
                    .header_stories
                    .as_ref()
                    .is_some_and(|stories| !stories.contains(&scope.story))
                || !header_ids.insert((&scope.rule_id, &scope.section_id, &scope.story))
                || !scope.width.is_finite()
                || !scope.height.is_finite()
                || scope.width < 1.0
                || scope.height < 1.0
                || scope.width > 1e6
                || scope.height > 1e6
            {
                return Err(invalid("physical header scope section/story/geometry"));
            }
        }
        if plan
            .page_anchors
            .anchors
            .iter()
            .any(|anchor| !indices.contains_key(anchor.section_id.as_str()))
        {
            return Err(invalid("physical page anchor refers to an unknown section"));
        }
        for anchor in &plan.page_anchors.anchors {
            let rule = rules
                .get(anchor.rule_id.as_str())
                .ok_or_else(|| invalid("physical placement author"))?;
            let matches = match &rule.scope {
                Scope::Document => true,
                Scope::Section { section_id } => section_id == &anchor.section_id,
                Scope::Pages {
                    start_page,
                    end_page,
                } => anchor.page_index + 1 >= *start_page && anchor.page_index + 1 <= *end_page,
            };
            if !matches
                || rule.placement.is_some()
                    && (anchor.carrier.as_deref() != Some("headerPageField")
                        || anchor.watermark_offset_x.is_none()
                        || anchor.watermark_offset_y.is_none())
            {
                return Err(invalid("physical placement scope/carrier"));
            }
            validate_offsets(
                anchor.watermark_offset_x,
                anchor.watermark_offset_y,
                rule.placement.is_some(),
            )?;
            if anchor
                .carrier
                .as_deref()
                .is_some_and(|carrier| carrier != "headerPageField")
                || anchor.carrier.is_none()
                    && (anchor.header_story.is_some() || anchor.page_number.is_some())
            {
                return Err(invalid("physical page conditional carrier contract"));
            }
            if anchor.carrier.is_some() {
                let story = anchor
                    .header_story
                    .as_deref()
                    .filter(|story| ["header", "firstPageHeader", "evenPageHeader"].contains(story))
                    .ok_or_else(|| invalid("conditional source header story"))?;
                if anchor
                    .page_number
                    .is_none_or(|number| !(1..=2_147_483_647).contains(&number))
                    || rules.get(anchor.rule_id.as_str()).is_some_and(|rule| {
                        rule.header_stories.as_ref().is_some_and(|stories| {
                            !stories.iter().any(|candidate| candidate == story)
                        })
                    })
                {
                    return Err(invalid("conditional source page cache/story scope"));
                }
            }
        }
        let unprojected_rules = plan
            .page_anchors
            .unprojected_pages
            .iter()
            .map(|page| page.rule_id.clone())
            .collect::<std::collections::BTreeSet<_>>()
            .into_iter()
            .collect();
        if plan.page_anchors.unprojected_pages.iter().any(|page| {
            rules
                .get(page.rule_id.as_str())
                .is_some_and(|rule| rule.placement.is_some())
        }) {
            return Err(invalid(
                "native placement needs every requested physical source page; partial output is not published",
            ));
        }
        plan.source = Some(Source {
            version: 1,
            author,
            section_indices,
            projections: Vec::new(),
            story_associations: Vec::new(),
            physical_layout_sources: BTreeMap::new(),
            page_flows: Vec::new(),
            page_flow_dependencies: BTreeMap::new(),
            unprojected_rules,
        });
        Ok(plan)
    }
    /// Prepare native full-width endnote sections before any story is written.
    pub fn prepare_endnote_sections(
        &mut self,
        model: &Value,
        geometry: &super::section_geometry::Plan,
    ) -> Result<(), ExportError> {
        self.page_flow.endnote_sections(model, geometry)?;
        if self.page_flow.has_pending() && self.source.is_none() {
            self.source = Some(empty_note_page_flow_source());
        }
        Ok(())
    }
    /// Invoke after public bookmark allocation and before writing any header.
    /// One allocator owns both public and disposable native bookmark IDs.
    pub fn prepare_header_sources(
        &mut self,
        context: &mut WriteContext<'_>,
    ) -> Result<(), ExportError> {
        self.conditional_headers
            .allocate(&self.page_anchors.anchors, context)?;
        for anchor in self
            .page_anchors
            .anchors
            .iter()
            .filter(|anchor| anchor.carrier.is_some())
        {
            let boundary = self.conditional_headers.marker(anchor)?;
            self.page_flow.source_bookmark(
                conditional_header::owner(anchor)?,
                boundary.bookmark_id,
                &boundary.bookmark_name,
            )?;
        }
        Ok(())
    }
    pub fn has_conditional_headers(&self) -> bool {
        self.conditional_headers.has_sources()
            || self
                .page_anchors
                .anchors
                .iter()
                .any(|anchor| anchor.carrier.is_some())
    }
    pub fn prepare_physical(
        &mut self,
        context: &mut WriteContext<'_>,
        groups: &[&[Value]],
        model: &Value,
    ) -> Result<std::collections::HashMap<String, Vec<PhysicalEvent>>, ExportError> {
        let mut events = std::collections::HashMap::<String, Vec<PhysicalEvent>>::new();
        let anchors = std::mem::take(&mut self.page_anchors.anchors);
        let note_breaks = if self.note_break_projections.is_empty() {
            std::mem::take(&mut self.page_anchors.note_break_projections)
        } else {
            std::mem::take(&mut self.note_break_projections)
        };
        for (block, event) in self
            .page_flow
            .note_break_projections(note_breaks, model, context)?
        {
            events.entry(block).or_default().push(event);
        }
        if self.source.is_none() {
            return Ok(events);
        }
        self.page_flow.note_decoration_projections(
            std::mem::take(&mut self.page_anchors.note_decoration_projections),
            model,
            context,
            &anchors,
        )?;
        let paragraphs = groups
            .iter()
            .map(|blocks| super::text_fields::story_paragraphs(blocks))
            .collect::<Result<Vec<_>, _>>()?
            .into_iter()
            .flatten()
            .map(|paragraph| (paragraph.id.clone(), paragraph))
            .collect::<BTreeMap<_, _>>();
        let mut objects = BTreeMap::new();
        for blocks in groups {
            object_paragraphs(blocks, &mut objects, 0)?;
        }
        let mut tables = BTreeMap::new();
        for blocks in groups {
            table_models(blocks, &mut tables, 0)?;
        }
        let flow_sources = anchors
            .iter()
            .filter(|anchor| matches!(anchor.block_kind.as_deref(), Some("table" | "structure")))
            .map(|anchor| {
                (
                    anchor.owner.clone(),
                    anchor.block_id.clone(),
                    anchor.block_kind.clone().unwrap_or_default(),
                )
            })
            .collect::<std::collections::BTreeSet<_>>();
        let mut flow_positions = std::collections::BTreeSet::new();
        for cut in std::mem::take(&mut self.page_anchors.flow_cuts) {
            if cut.page_index == 0
                || cut.page_index >= 40_000
                || !cut.line_top.is_finite()
                || !(0.0..=1e6).contains(&cut.line_top)
                || !flow_sources.contains(&(
                    cut.owner.clone(),
                    cut.block_id.clone(),
                    cut.block_kind.clone(),
                ))
                || !flow_positions.insert((cut.owner.clone(), cut.block_id.clone(), cut.page_index))
            {
                return Err(invalid("complete physical flow cut source/page/geometry"));
            }
            let owner = match cut.owner.as_str() {
                "document" => "word/document.xml",
                "footnotes" => "word/footnotes.xml",
                "endnotes" => "word/endnotes.xml",
                _ => return Err(invalid("complete physical flow cut owner")),
            };
            let cursor = match cut.block_kind.as_str() {
                "table" if cut.structure_source.is_none() => {
                    cut.table_continuation.ok_or_else(|| {
                        invalid("complete physical table cut needs its source cursor")
                    })?
                }
                "structure" if cut.table_continuation.is_none() => {
                    let table = tables
                        .get(cut.block_id.as_str())
                        .ok_or_else(|| invalid("complete physical structure table vanished"))?;
                    structure_continuation(
                        model,
                        table,
                        &cut.block_id,
                        &cut.structure_source.ok_or_else(|| {
                            invalid("complete physical structure cut needs its source row")
                        })?,
                    )?
                }
                _ => return Err(invalid("complete physical flow cut native kind")),
            };
            if cursor.table_id != cut.block_id || !table_cursor_has_progress(&cursor) {
                return Err(invalid(
                    "complete physical flow cut has no actual source progress",
                ));
            }
            cursor.validate(0, &mut 0)?;
            validate_table_cursor(&cursor, &tables, &paragraphs, &objects, 0)?;
            for placement in
                self.page_flow
                    .table_page_carrier(owner, cut.page_index, cursor, None, "")?
            {
                if !tables.contains_key(placement.block_id.as_str())
                    && !paragraphs.contains_key(&placement.block_id)
                    && !objects.contains_key(placement.block_id.as_str())
                {
                    return Err(invalid(
                        "complete physical flow cut placement source disappeared",
                    ));
                }
                events
                    .entry(placement.block_id)
                    .or_default()
                    .push(PhysicalEvent {
                        owner: owner.into(),
                        offset: placement.offset,
                        xml: placement.xml,
                    });
            }
        }
        let mut continuation_boundaries = std::collections::BTreeSet::new();
        let mut adjusted = std::collections::BTreeSet::new();
        for adjustment in std::mem::take(&mut self.page_anchors.break_adjustments) {
            let owner = match adjustment.owner.as_str() {
                "document" => "word/document.xml",
                "footnotes" => "word/footnotes.xml",
                "endnotes" => "word/endnotes.xml",
                _ => return Err(invalid("reused native break owner")),
            };
            let adjacent = |section: &str, preceding: bool| {
                groups.iter().any(|blocks| {
                    blocks.windows(2).any(|pair| {
                        let (left, right) = if preceding {
                            (&pair[0], &pair[1])
                        } else {
                            (&pair[1], &pair[0])
                        };
                        get(left, "id").as_str() == Some(section)
                            && get(left, "type").as_str() == Some("sectionBreak")
                            && get(right, "id").as_str() == Some(adjustment.block_id.as_str())
                            && get(right, "type").as_str() == Some("pageBreak")
                            && (preceding
                                || matches!(
                                    get(get(left, "sectionBreak"), "type").as_str(),
                                    None | Some("unspecified" | "nextPage")
                                ))
                    })
                })
            };
            if objects
                .get(adjustment.block_id.as_str())
                .is_none_or(|kind| *kind != "pageBreak")
                || adjustment.preceding_section_id.is_none()
                    && adjustment.following_section_id.is_none()
                    && !adjustment.retain_trailing_page
                || adjustment
                    .preceding_section_id
                    .as_ref()
                    .is_some_and(|id| !adjacent(id, true))
                || adjustment
                    .following_section_id
                    .as_ref()
                    .is_some_and(|id| !adjacent(id, false))
                || adjustment.retain_trailing_page
                    && !groups.iter().any(|blocks| {
                        blocks.last().is_some_and(|block| {
                            get(block, "id").as_str() == Some(adjustment.block_id.as_str())
                                && get(block, "type").as_str() == Some("pageBreak")
                        })
                    })
                || !adjusted.insert((owner.to_owned(), adjustment.block_id.clone()))
            {
                return Err(invalid("reused native page/section boundary source"));
            }
            self.page_flow.empty_part(owner);
            let xml = if adjustment.preceding_section_id.is_some()
                || adjustment.following_section_id.is_some()
            {
                page_flow::break_normalization()
            } else {
                String::new()
            };
            let xml = if adjustment.retain_trailing_page {
                format!(
                    "{xml}{}",
                    page_flow::break_placement(
                        &page_flow::BreakSource {
                            kind: "pageBreak".into(),
                            side: "after".into(),
                            transition: "page".into(),
                        },
                        ""
                    )?
                )
            } else {
                xml
            };
            events
                .entry(adjustment.block_id)
                .or_default()
                .push(PhysicalEvent {
                    owner: owner.into(),
                    offset: 0,
                    xml,
                });
        }
        for mut anchor in anchors {
            if anchor.section_id.is_empty()
                || !anchor.width.is_finite()
                || !anchor.height.is_finite()
                || !(1.0..=1e6).contains(&anchor.width)
                || !(1.0..=1e6).contains(&anchor.height)
            {
                return Err(invalid("physical page anchor geometry"));
            }
            if let Some(source) = &anchor.note_decoration_source {
                source.validate_model(&anchor, model)?;
            }
            if let Some(source) = &anchor.note_reference_source {
                source.validate_model(&anchor, model)?;
            }
            let source_page_index = anchor
                .note_decoration_source
                .as_ref()
                .map_or(anchor.page_index, |source| source.source_page_index);
            if anchor.block_kind.as_deref() == Some("structure") {
                let source = anchor.structure_source.take().ok_or_else(|| {
                    invalid("physical structure requires its measured source row")
                })?;
                if anchor.offset != 0
                    || anchor.break_source.is_some()
                    || anchor.table_continuation.is_some()
                    || anchor.carrier.as_deref() != Some("headerPageField")
                    || !source.content_complete
                    || !source.consumed_height.is_finite()
                    || source.consumed_height < 0.0
                    || !source.row_height.is_finite()
                    || source.row_height < source.consumed_height
                    || source.row_height > 1e9
                {
                    return Err(invalid(
                        "physical structure source cursor/conditional carrier",
                    ));
                }
                let table = tables
                    .get(anchor.block_id.as_str())
                    .ok_or_else(|| invalid("physical structure native table disappeared"))?;
                let (_, first) = super::structures::watermark_row_source(
                    model,
                    table,
                    &anchor.block_id,
                    &source.kind,
                    source.row as usize,
                    source.column_id.as_deref(),
                )?;
                if source.row == 0 && source.consumed_height == 0.0 {
                    anchor.block_id = get(first, "id")
                        .as_str()
                        .ok_or_else(|| invalid("physical structure input paragraph ID"))?
                        .into();
                    anchor.block_kind = Some("text".into());
                } else {
                    anchor.table_continuation = Some(structure_continuation(
                        model,
                        table,
                        &anchor.block_id,
                        &source,
                    )?);
                    anchor.block_kind = Some("table".into());
                }
            } else if anchor.structure_source.is_some() {
                return Err(invalid(
                    "structure cursor has a different native anchor kind",
                ));
            }
            if anchor.block_kind.as_deref() == Some("break") {
                let kind = objects
                    .get(anchor.block_id.as_str())
                    .ok_or_else(|| invalid("physical break source disappeared"))?;
                let source = anchor
                    .break_source
                    .as_ref()
                    .ok_or_else(|| invalid("physical break needs its published source side"))?;
                source.validate(kind)?;
                if anchor.offset != 0
                    || anchor.table_continuation.is_some()
                    || anchor.carrier.as_deref() != Some("headerPageField")
                    || anchor
                        .line_top
                        .is_none_or(|top| !top.is_finite() || !(0.0..=1e6).contains(&top))
                {
                    return Err(invalid("physical break source geometry/carrier"));
                }
                let owner = conditional_header::owner(&anchor)?;
                self.page_flow.empty_part(owner);
                let xml =
                    conditional_header::source_marker(self.conditional_headers.marker(&anchor)?);
                events
                    .entry(anchor.block_id.clone())
                    .or_default()
                    .push(PhysicalEvent {
                        owner: owner.into(),
                        offset: 0,
                        xml: page_flow::break_placement(source, &xml)?,
                    });
                continue;
            } else if anchor.break_source.is_some() {
                return Err(invalid("break source has a different native anchor kind"));
            }
            let valid = match anchor.block_kind.as_deref() {
                None | Some("text") => paragraphs.get(&anchor.block_id).is_some_and(|paragraph| {
                    super::slice_utf16(&paragraph.text, anchor.offset, anchor.offset).is_some()
                }),
                Some("image" | "divider") => objects
                    .get(anchor.block_id.as_str())
                    .is_some_and(|kind| Some(*kind) == anchor.block_kind.as_deref()),
                Some("table") => {
                    tables.contains_key(anchor.block_id.as_str())
                        && anchor.table_continuation.as_ref().is_some_and(|cursor| {
                            cursor.table_id == anchor.block_id && table_cursor_has_progress(cursor)
                        })
                }
                _ => false,
            };
            if !valid {
                return Err(invalid(
                    "physical page anchor paragraph no longer exists or has a different native kind",
                ));
            }
            if anchor.offset > 0 && !matches!(anchor.block_kind.as_deref(), None | Some("text")) {
                return Err(invalid("physical object paragraph offset"));
            }
            let owner = match anchor.owner.as_str() {
                "document" => "word/document.xml",
                "footnotes" => "word/footnotes.xml",
                "endnotes" => "word/endnotes.xml",
                _ => return Err(invalid("physical page anchor owner")),
            };
            if anchor.section_id.is_empty()
                || !anchor.width.is_finite()
                || !anchor.height.is_finite()
                || anchor.width < 1.0
                || anchor.height < 1.0
                || anchor.width > 1e6
                || anchor.height > 1e6
            {
                return Err(invalid("physical page anchor geometry"));
            }
            if anchor.block_kind.as_deref() == Some("table") {
                let cursor = anchor
                    .table_continuation
                    .as_ref()
                    .ok_or_else(|| invalid("physical table boundary needs its source cursor"))?;
                cursor.validate(0, &mut 0)?;
                validate_table_cursor(cursor, &tables, &paragraphs, &objects, 0)?;
                if source_page_index == 0
                    || anchor
                        .line_top
                        .is_none_or(|top| !top.is_finite() || !(0.0..=1e6).contains(&top))
                {
                    return Err(invalid(
                        "physical table boundary needs a measured continuation page",
                    ));
                }
                let (carrier, drawing_id) = if anchor.carrier.is_some() {
                    (
                        conditional_header::source_marker(
                            self.conditional_headers.marker(&anchor)?,
                        ),
                        None,
                    )
                } else {
                    let (drawing, id) = self.physical_drawing(
                        context,
                        owner,
                        &anchor.rule_id,
                        anchor.width,
                        anchor.height,
                    )?;
                    self.page_flow.source_line(owner, id, anchor.line_top)?;
                    (
                        format!("<w:r {CONTENT_NAMESPACES}>{drawing}</w:r>"),
                        Some(id),
                    )
                };
                for placement in self.page_flow.table_page_carrier(
                    owner,
                    source_page_index,
                    cursor.clone(),
                    drawing_id,
                    &carrier,
                )? {
                    if tables.contains_key(placement.block_id.as_str())
                        || paragraphs.contains_key(&placement.block_id)
                        || objects.contains_key(placement.block_id.as_str())
                    {
                        events
                            .entry(placement.block_id)
                            .or_default()
                            .push(PhysicalEvent {
                                owner: owner.into(),
                                offset: placement.offset,
                                xml: placement.xml,
                            });
                    }
                }
                continue;
            }
            if anchor.carrier.is_some() {
                let boundary = self.conditional_headers.marker(&anchor)?;
                events
                    .entry(anchor.block_id.clone())
                    .or_default()
                    .push(PhysicalEvent {
                        owner: owner.into(),
                        offset: anchor.offset,
                        xml: conditional_header::source_marker(boundary),
                    });
                continue;
            }
            let (drawing, drawing_id) = self.physical_drawing(
                context,
                owner,
                &anchor.rule_id,
                anchor.width,
                anchor.height,
            )?;
            self.page_flow
                .source_line(owner, drawing_id, anchor.line_top)?;
            if let Some(cursor) = anchor.table_continuation {
                validate_table_cursor(&cursor, &tables, &paragraphs, &objects, 0)?;
                for placement in self.page_flow.table_continuation(
                    owner,
                    anchor.page_index,
                    cursor,
                    drawing_id,
                )? {
                    if paragraphs.contains_key(&placement.block_id)
                        || objects.contains_key(placement.block_id.as_str())
                    {
                        events
                            .entry(placement.block_id)
                            .or_default()
                            .push(PhysicalEvent {
                                owner: owner.into(),
                                offset: placement.offset,
                                xml: placement.xml,
                            });
                    }
                }
            } else if anchor.offset > 0
                && continuation_boundaries.insert((
                    owner.to_owned(),
                    anchor.block_id.clone(),
                    anchor.offset,
                ))
            {
                self.page_flow.continuation(owner, drawing_id);
            }
            events
                .entry(anchor.block_id)
                .or_default()
                .push(PhysicalEvent {
                    owner: owner.into(),
                    offset: anchor.offset,
                    xml: format!("<w:r {CONTENT_NAMESPACES}>{drawing}</w:r>"),
                });
        }
        for page in std::mem::take(&mut self.page_anchors.blank_pages) {
            let index = *self
                .section_indices
                .get(&page.section_id)
                .ok_or_else(|| invalid("blank page section vanished"))?;
            let (drawing, drawing_id) = self.native_drawing(
                context.package,
                "word/document.xml",
                &page.rule_id,
                page.width,
                page.height,
                (
                    page.watermark_offset_x.unwrap_or(0.0),
                    page.watermark_offset_y.unwrap_or(0.0),
                ),
            )?;
            self.page_flow.blank_page(
                &mut context.package,
                index,
                page.page_index,
                page.page_number,
                page.following_page_number,
                page.width,
                page.height,
                drawing_id,
                format!("<w:r {CONTENT_NAMESPACES}>{drawing}</w:r>"),
            )?;
        }
        for page in &self.page_anchors.unprojected_pages {
            if !["parityBlank", "continuationOnly", "noNativeTextAnchor"]
                .contains(&page.reason.as_str())
            {
                return Err(invalid("unprojected physical page reason"));
            }
            context.warn("DOCX_WATERMARK_PHYSICAL_PAGE_UNPROJECTED", format!("Watermark {} on physical page {} has no faithful native paragraph anchor ({}); authored source remains retained.", page.rule_id, page.page_index + 1, page.reason));
        }
        Ok(events)
    }
    fn physical_drawing(
        &mut self,
        context: &mut WriteContext<'_>,
        owner: &str,
        id: &str,
        width: f64,
        height: f64,
    ) -> Result<(String, u32), ExportError> {
        self.native_drawing(context.package, owner, id, width, height, (0.0, 0.0))
    }
    fn native_drawing(
        &mut self,
        package: &mut Package,
        owner: &str,
        id: &str,
        width: f64,
        height: f64,
        offsets: (f64, f64),
    ) -> Result<(String, u32), ExportError> {
        if !width.is_finite()
            || !height.is_finite()
            || !(1.0..=1e6).contains(&width)
            || !(1.0..=1e6).contains(&height)
        {
            return Err(invalid("physical page geometry"));
        }
        let source = self
            .source
            .as_mut()
            .ok_or_else(|| invalid("physical page author vanished"))?;
        let (order, rule) = source
            .author
            .rules
            .iter()
            .enumerate()
            .find(|(_, rule)| rule.id == id)
            .ok_or_else(|| invalid("physical page rule vanished"))?;
        let tile = self
            .tiles
            .get_mut(id)
            .ok_or_else(|| invalid("physical page tile vanished"))?;
        let media_part = if let Some(part) = &tile.media_part {
            part.clone()
        } else {
            let path = loop {
                let path = format!("word/media/officeDocumentWatermark{}.png", self.next_media);
                self.next_media = self
                    .next_media
                    .checked_add(1)
                    .ok_or_else(|| invalid("media identity overflow"))?;
                if !package.contains_part(&path) {
                    break path;
                }
            };
            package.add_binary(
                &path,
                "image/png",
                tile.bytes.take().ok_or_else(|| {
                    invalid("prepared physical PNG ownership was already released")
                })?,
            )?;
            tile.media_part = Some(path.clone());
            path
        };
        let mut relation_index = 1u32;
        let relationship = loop {
            let id = format!("rIdOfficeWatermark{relation_index}");
            if !package.contains_relationship(Some(owner), &id) {
                break id;
            }
            relation_index = relation_index
                .checked_add(1)
                .ok_or_else(|| invalid("physical relationship identity overflow"))?;
        };
        package.add_relationship(
            Some(owner),
            &relationship,
            REL_IMAGE,
            media_part
                .strip_prefix("word/")
                .ok_or_else(|| invalid("physical media owner"))?,
            false,
        )?;
        let drawing_id = self.next_drawing;
        self.next_drawing = self
            .next_drawing
            .checked_add(1)
            .ok_or_else(|| invalid("physical drawing identity overflow"))?;
        let page = PageGeometry {
            width: (width * 15.0).round() as u32,
            height: (height * 15.0).round() as u32,
            top: 0,
            bottom: 0,
            left: 0,
            right: 0,
        };
        let drawing = drawing_xml(
            &tile.tile,
            tile.png_width,
            tile.png_height,
            page,
            drawing_id,
            &relationship,
            rule.layer,
            order,
            offsets,
        )?;
        if source.projections.len() >= 4096 {
            return Err(invalid("native projections exceed 4096 objects"));
        }
        source.projections.push(Projection {
            rule_id: rule.id.clone(),
            part_name: owner.into(),
            drawing_id: drawing_id.to_string(),
            relationship_id: relationship,
            native_signature: contract::native_signature(
                &chart_xml::parse(&drawing).map_err(ExportError::invalid)?,
            ),
            media_signature: tile.media_signature.clone(),
        });
        Ok((drawing, drawing_id))
    }
    pub fn materialize_headers(&self) -> bool {
        self.has_conditional_headers()
            || !self.page_anchors.header_scopes.is_empty()
            || self.source.as_ref().is_some_and(|source| {
                source
                    .author
                    .rules
                    .iter()
                    .any(|rule| !matches!(rule.scope, Scope::Pages { .. }))
            })
    }
    pub fn append_header(
        &mut self,
        package: &mut Package,
        path: &str,
        section: &str,
        section_index: u32,
        story: &str,
        linked: bool,
        page: PageGeometry,
    ) -> Result<(), ExportError> {
        if !self.materialize_headers() {
            return Ok(());
        }
        let source = self
            .source
            .as_mut()
            .ok_or_else(|| invalid("author source is missing"))?;
        let mut fragments = Vec::new();
        for (order, rule) in source.author.rules.iter().enumerate() {
            if rule.placement.is_some() {
                continue;
            }
            let physical = self.page_anchors.header_scopes.iter().find(|scope| {
                scope.rule_id == rule.id && scope.section_id == section && scope.story == story
            });
            let matches = match &rule.scope {
                Scope::Document => true,
                Scope::Section { section_id } => section_id == section,
                Scope::Pages { .. } => physical.is_some(),
            };
            if !matches
                || rule
                    .header_stories
                    .as_ref()
                    .is_some_and(|stories| !stories.iter().any(|candidate| candidate == story))
            {
                continue;
            }
            if source.projections.len() >= 4096 {
                return Err(invalid("native projections exceed 4096 objects"));
            }
            let tile = self
                .tiles
                .get_mut(&rule.id)
                .ok_or_else(|| invalid("prepared tile vanished"))?;
            let media_part = if let Some(part) = &tile.media_part {
                part.clone()
            } else {
                let path = loop {
                    let path = format!("word/media/officeDocumentWatermark{}.png", self.next_media);
                    self.next_media = self
                        .next_media
                        .checked_add(1)
                        .ok_or_else(|| invalid("media identity overflow"))?;
                    if !package.contains_part(&path) {
                        break path;
                    }
                };
                package.add_binary(
                    &path,
                    "image/png",
                    tile.bytes
                        .take()
                        .ok_or_else(|| invalid("prepared PNG ownership was already released"))?,
                )?;
                tile.media_part = Some(path.clone());
                path
            };
            let mut relation_index = 1u32;
            let relationship = loop {
                let id = format!("rIdOfficeWatermark{relation_index}");
                if !package.contains_relationship(Some(path), &id) {
                    break id;
                }
                relation_index = relation_index
                    .checked_add(1)
                    .ok_or_else(|| invalid("relationship identity overflow"))?;
            };
            package.add_relationship(
                Some(path),
                &relationship,
                REL_IMAGE,
                media_part
                    .strip_prefix("word/")
                    .ok_or_else(|| invalid("media part owner"))?,
                false,
            )?;
            let drawing_id = self.next_drawing;
            self.next_drawing = self
                .next_drawing
                .checked_add(1)
                .ok_or_else(|| invalid("drawing identity overflow"))?;
            let native_page = physical.map_or(page, |scope| PageGeometry {
                width: (scope.width * 15.0).round() as u32,
                height: (scope.height * 15.0).round() as u32,
                top: 0,
                bottom: 0,
                left: 0,
                right: 0,
            });
            let drawing = drawing_xml(
                &tile.tile,
                tile.png_width,
                tile.png_height,
                native_page,
                drawing_id,
                &relationship,
                rule.layer,
                order,
                (0.0, 0.0),
            )?;
            let native = chart_xml::parse(&drawing).map_err(ExportError::invalid)?;
            source.projections.push(Projection {
                rule_id: rule.id.clone(),
                part_name: path.into(),
                drawing_id: drawing_id.to_string(),
                relationship_id: relationship,
                native_signature: contract::native_signature(&native),
                media_signature: tile.media_signature.clone(),
            });
            fragments.push(format!("<w:r {CONTENT_NAMESPACES}>{drawing}</w:r>"));
        }
        let mut content_signature = String::new();
        package.rewrite_xml(path, |xml| {
            content_signature =
                contract::native_signature(&chart_xml::parse(xml).map_err(ExportError::invalid)?);
            let mut root = source_xml::parse_xml(xml, true).map_err(ExportError::invalid)?;
            if !root.is_word("hdr") {
                return Err(invalid("native projection owner is not a header"));
            }
            let paragraph = first_paragraph(&mut root)
                .ok_or_else(|| invalid("native header has no paragraph anchor"))?;
            for fragment in &fragments {
                paragraph.content.push(source_xml::Content::Element(
                    source_xml::parse_xml(fragment, true).map_err(ExportError::invalid)?,
                ));
            }
            paragraph.empty = false;
            Ok(format!("{}{}", xml::DECL, root.render(None)))
        })?;
        source.story_associations.push(StoryAssociation {
            part_name: path.into(),
            section_index,
            story: story.into(),
            linked_to_previous: linked,
            content_signature,
        });
        let boundaries = self.conditional_headers.for_header(section);
        let mut conditional_fragments = Vec::new();
        let mut conditional_drawings = Vec::new();
        for boundary in boundaries {
            let rule = self
                .source
                .as_ref()
                .and_then(|source| {
                    source
                        .author
                        .rules
                        .iter()
                        .find(|rule| rule.id == boundary.rule_id)
                })
                .ok_or_else(|| invalid("conditional source author vanished"))?;
            if rule
                .header_stories
                .as_ref()
                .is_some_and(|stories| !stories.iter().any(|candidate| candidate == story))
            {
                continue;
            }
            let offsets = (boundary.watermark_offset_x, boundary.watermark_offset_y);
            let (argument, argument_id) = self.native_drawing(
                package,
                path,
                &boundary.rule_id,
                boundary.width,
                boundary.height,
                offsets,
            )?;
            let (result, result_id) = self.native_drawing(
                package,
                path,
                &boundary.rule_id,
                boundary.width,
                boundary.height,
                offsets,
            )?;
            let media_signature = &self
                .tiles
                .get(&boundary.rule_id)
                .ok_or_else(|| invalid("conditional source tile vanished"))?
                .media_signature;
            conditional_fragments.push(conditional_header::field(
                &boundary,
                &argument,
                &result,
                media_signature,
            ));
            conditional_drawings.extend([argument_id.to_string(), result_id.to_string()]);
        }
        conditional_header::append(
            package,
            path,
            &conditional_fragments,
            conditional_drawings,
            self.source
                .as_mut()
                .ok_or_else(|| invalid("conditional source author vanished"))?,
        )?;
        Ok(())
    }
    pub fn write_source(&mut self, context: &mut WriteContext<'_>) -> Result<(), ExportError> {
        if let Some(source) = &mut self.source {
            self.page_flow
                .prepare_native_carriers(&mut context.package, source)?;
            if source
                .author
                .rules
                .iter()
                .any(|rule| matches!(rule.scope, Scope::Pages { .. }) || rule.placement.is_some())
                || self.page_flow.has_pending()
            {
                for path in [
                    "word/document.xml",
                    "word/footnotes.xml",
                    "word/endnotes.xml",
                    "word/settings.xml",
                ] {
                    if !context.package.contains_part(path) {
                        continue;
                    }
                    context.package.rewrite_xml(path, |xml| {
                        let prepared = self.page_flow.original_layout_xml(path, xml)?;
                        source.physical_layout_sources.insert(
                            path.into(),
                            contract::layout_source_signature(
                                &chart_xml::parse(&prepared).map_err(ExportError::invalid)?,
                                &source.projections,
                            ),
                        );
                        Ok(xml.into())
                    })?;
                }
            }
            self.page_flow.project(
                &mut context.package,
                source,
                &mut context.next_story_control,
            )?;
        }
        let Some(source) = &self.source else {
            return Ok(());
        };
        for id in &source.unprojected_rules {
            context.warn("DOCX_WATERMARK_PHYSICAL_SCOPE_UNPROJECTED", format!("Watermark {id} retains its authored physical-page scope; some requested pages have no compatible native text anchor and no PAGE-field approximation was emitted."));
        }
        let xml = source.to_xml().map_err(ExportError::invalid)?;
        context
            .package
            .add_xml(contract::PART_NAME, "application/xml", xml)?;
        context.relationship(
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml",
            "../customXml/officeDocumentWatermark.xml",
            false,
        )?;
        Ok(())
    }
    pub fn finish_page_flow(&mut self, context: &mut WriteContext<'_>) -> Result<(), ExportError> {
        let Some(source) = &mut self.source else {
            return Ok(());
        };
        package_proof::prepare(&mut context.package)?;
        self.page_flow.finish(&mut context.package, source)?;
        if !source.page_flows.is_empty() || !source.page_flow_dependencies.is_empty() {
            let xml = source.to_xml().map_err(ExportError::invalid)?;
            context
                .package
                .rewrite_xml(contract::PART_NAME, |_| Ok(xml))?;
        }
        let completion = package_proof::finish(&mut context.package, source)?;
        if let package_proof::Finish::ExceedsBudget { detail } = completion {
            context.warn(
                office_io_common::document_watermark_package_proof::LIMIT_CODE,
                format!(
                    "{detail}; complete native content and author source remain exported. \
                    Office package-renaming recovery has no auxiliary proof for this file."
                ),
            );
        }
        Ok(())
    }
}
/// Use the same native font, theme and compatibility defaults for every DOCX.
pub(super) fn prepare_office_defaults(package: &mut Package) -> Result<(), ExportError> {
    office_defaults::prepare(package)
}
fn first_paragraph(node: &mut source_xml::Element) -> Option<&mut source_xml::Element> {
    if node.is_word("p") {
        return Some(node);
    }
    for child in &mut node.content {
        if let source_xml::Content::Element(child) = child {
            if let Some(paragraph) = first_paragraph(child) {
                return Some(paragraph);
            }
        }
    }
    None
}
fn coordinate(value: f64) -> Result<i64, ExportError> {
    let value = value * 9525.0;
    if !value.is_finite() || value.abs() > 272_730_423_169.0 {
        return Err(invalid("native drawing coordinate exceeds OOXML range"));
    }
    Ok(value.round() as i64)
}
fn validate_offsets(x: Option<f64>, y: Option<f64>, placement: bool) -> Result<(), ExportError> {
    if x.is_some() != y.is_some()
        || !placement && (x.is_some() || y.is_some())
        || [x, y]
            .iter()
            .flatten()
            .any(|value| !value.is_finite() || value.abs() > 100_000.0)
    {
        return Err(invalid("physical placement translation"));
    }
    Ok(())
}
fn drawing_xml(
    tile: &WatermarkTile,
    png_width: u32,
    png_height: u32,
    page: PageGeometry,
    id: u32,
    relationship: &str,
    layer: Layer,
    order: usize,
    offsets: (f64, f64),
) -> Result<String, ExportError> {
    let (x, y, width, height) = if tile.repeat {
        (
            0,
            0,
            i64::from(page.width) * 635,
            i64::from(page.height) * 635,
        )
    } else {
        (
            coordinate(tile.offset_x + offsets.0)?,
            coordinate(tile.offset_y + offsets.1)?,
            coordinate(tile.width)?,
            coordinate(tile.height)?,
        )
    };
    let fill = if tile.repeat {
        let sx = (tile.width / f64::from(png_width) * 100_000.0).round();
        let sy = (tile.height / f64::from(png_height) * 100_000.0).round();
        if !(1.0..=2_147_483_647.0).contains(&sx) || !(1.0..=2_147_483_647.0).contains(&sy) {
            return Err(invalid("native tile scaling exceeds OOXML range"));
        }
        format!(
            "<a:tile tx=\"{}\" ty=\"{}\" sx=\"{sx:.0}\" sy=\"{sy:.0}\" flip=\"none\" algn=\"tl\"/>",
            coordinate(tile.offset_x + offsets.0)?,
            coordinate(tile.offset_y + offsets.1)?
        )
    } else {
        "<a:stretch><a:fillRect/></a:stretch>".into()
    };
    let behind = if matches!(layer, Layer::BehindText) {
        1
    } else {
        0
    };
    let z = 268_435_456 + order;
    Ok(format!(
        "<w:drawing {CONTENT_NAMESPACES}><wp:anchor distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" simplePos=\"0\" relativeHeight=\"{z}\" behindDoc=\"{behind}\" locked=\"0\" layoutInCell=\"0\" allowOverlap=\"1\"><wp:simplePos x=\"0\" y=\"0\"/><wp:positionH relativeFrom=\"page\"><wp:posOffset>{x}</wp:posOffset></wp:positionH><wp:positionV relativeFrom=\"page\"><wp:posOffset>{y}</wp:posOffset></wp:positionV><wp:extent cx=\"{width}\" cy=\"{height}\"/><wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/><wp:wrapNone/><wp:docPr id=\"{id}\" name=\"Office Studio Author Watermark {id}\"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect=\"1\"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:pic><pic:nvPicPr><pic:cNvPr id=\"{id}\" name=\"Watermark tile\"/><pic:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></pic:cNvPicPr></pic:nvPicPr><pic:blipFill dpi=\"96\"><a:blip r:embed=\"{}\"/>{fill}</pic:blipFill><pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{width}\" cy=\"{height}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing>",
        xml_attribute(relationship)
    ))
}
