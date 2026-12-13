//! Durable part of editable paragraph, list, and table page objects.
use std::collections::BTreeSet;

use serde::{Deserialize, Serialize};

use crate::content::content_objects::PdfContentAlignment;
use crate::content::text_style::{self, PdfTextBaseline};
use crate::document::page_tree::PdfError;

const MAX_BLOCKS: usize = 1_024;
const MAX_CELLS: usize = 10_000;
const MAX_TEXT_BYTES: usize = 65_536;
const MAX_TEXT_RUNS: usize = 4_096;
const MAX_POINTS: f64 = 14_400.0;
pub(super) const MAX_BODY_BYTES: usize = 2 * 1024 * 1024;

/// Authored line spacing. An absent mode preserves existing physical-point line heights.
#[derive(Debug, Clone, Copy, Deserialize, Serialize, PartialEq, Eq)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub enum PdfParagraphLineHeightMode {
    Multiple,
    Exact,
}

/// Optional paragraph layout overrides, with signed physical-point distances.
#[derive(Debug, Default, Clone, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfParagraphStyle {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub align: Option<PdfContentAlignment>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub line_height_mode: Option<PdfParagraphLineHeightMode>,
    /// A font-size multiplier in multiple mode, otherwise physical PDF points.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub line_height: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub indent: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub first_line_indent: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub right_indent: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub spacing_before: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub spacing_after: Option<f64>,
}

/// Text style inherited from the containing page element when omitted.
#[derive(Debug, Default, Clone, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfBlockTextStyle {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub font_family: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub font_size: Option<f64>,
    /// PDF percentage; missing values inherit the page object's text state.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub horizontal_scale: Option<f64>,
    /// Physical points, including negative spacing.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub char_spacing: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub fill: Option<[f64; 3]>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub bold: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub italic: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub underline: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub strikeout: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub baseline: Option<PdfTextBaseline>,
    /// Explicit null clears inherited highlighting; absence retains inheritance.
    #[serde(
        default,
        deserialize_with = "text_style::deserialize_present_option",
        skip_serializing_if = "Option::is_none"
    )]
    pub text_background_color: Option<Option<[f64; 3]>>,
}

/// One UTF-16 half-open range whose style inherits directly from its page object.
#[derive(Debug, Clone, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfTextRun {
    pub start: usize,
    pub end: usize,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub text_style: Option<PdfBlockTextStyle>,
}

/// One stable paragraph or list item in reading order.
#[derive(Debug, Clone, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfParagraphBlock {
    pub id: String,
    pub text: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub style: Option<PdfParagraphStyle>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub text_style: Option<PdfBlockTextStyle>,
    /// Present ranges continuously cover the full text without splitting a surrogate pair.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub text_runs: Option<Vec<PdfTextRun>>,
    #[serde(
        default,
        deserialize_with = "text_style::deserialize_present_option",
        skip_serializing_if = "Option::is_none"
    )]
    pub list: Option<Option<PdfTextListStyle>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub level: Option<usize>,
    /// Ordinary, unnumbered paragraph within a list; absent in legacy snapshots.
    #[serde(default, skip_serializing_if = "is_false")]
    pub paragraph: bool,
}

fn is_false(value: &bool) -> bool {
    !value
}

/// Determines whether a list derives a bullet or ordinal label.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub enum PdfListKind {
    Unordered,
    Ordered,
}

/// List membership of one paragraph or table cell, independent of its page object kind.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfTextListStyle {
    pub kind: PdfListKind,
    pub preset: PdfListPreset,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub level: Option<usize>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub start_number: Option<usize>,
}

/// Stable marker preset persisted with the editor's numbered/bulleted lists.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub enum PdfListPreset {
    UnorderedDisc,
    UnorderedCircle,
    UnorderedSquare,
    UnorderedDiamond,
    UnorderedCheck,
    UnorderedArrow,
    OrderedDecimalDot,
    OrderedDecimalParen,
    OrderedMultilevel,
    OrderedAlpha,
    OrderedNumberAlpha,
    OrderedDecimalZero,
}

impl PdfListPreset {
    pub(crate) fn ordered(self) -> bool {
        matches!(
            self,
            Self::OrderedDecimalDot
                | Self::OrderedDecimalParen
                | Self::OrderedMultilevel
                | Self::OrderedAlpha
                | Self::OrderedNumberAlpha
                | Self::OrderedDecimalZero
        )
    }
}

/// Inclusive grid coordinates of a merged cell rectangle.
#[derive(Debug, Clone, Copy, Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfTableRange {
    pub top: usize,
    pub left: usize,
    pub bottom: usize,
    pub right: usize,
}

/// Cell padding along the four physical edges, in PDF points.
#[derive(Debug, Clone, Copy, Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfTableCellPadding {
    pub top: f64,
    pub right: f64,
    pub bottom: f64,
    pub left: f64,
}

/// Border color and width in PDF points.
#[derive(Debug, Clone, Copy, Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfTableCellStroke {
    pub color: [f64; 3],
    pub width: f64,
}

/// Optional per-edge style overrides for a PDF table cell.
#[derive(Debug, Default, Clone, Copy, Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfTableCellBorders {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub top: Option<PdfTableCellStroke>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub right: Option<PdfTableCellStroke>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub bottom: Option<PdfTableCellStroke>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub left: Option<PdfTableCellStroke>,
}

/// Vertical alignment for the cell's text story.
#[derive(Debug, Default, Clone, Copy, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub enum PdfTableVerticalAlign {
    #[default]
    Top,
    Middle,
    Bottom,
}

/// One cell's local appearance, layered over the table theme.
#[derive(Debug, Default, Clone, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfTableCellStyle {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub font_family: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub font_size: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub horizontal_scale: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub char_spacing: Option<f64>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub bold: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub italic: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub underline: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub strikeout: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub baseline: Option<PdfTextBaseline>,
    #[serde(
        default,
        deserialize_with = "text_style::deserialize_present_option",
        skip_serializing_if = "Option::is_none"
    )]
    pub text_background_color: Option<Option<[f64; 3]>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub fill: Option<[f64; 3]>,
    /// Suppress inherited and palette fills without painting opaque white.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub no_fill: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub font_color: Option<[f64; 3]>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub horizontal_alignment: Option<PdfContentAlignment>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub vertical_align: Option<PdfTableVerticalAlign>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub padding: Option<PdfTableCellPadding>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub borders: Option<PdfTableCellBorders>,
}

/// Durable cell content and its stable identity. Covered cells remain editable after split.
#[derive(Debug, Clone, Deserialize, Serialize)]
#[serde(deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfTableCell {
    pub id: String,
    pub text: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub style: Option<PdfTableCellStyle>,
    #[serde(
        default,
        deserialize_with = "text_style::deserialize_present_option",
        skip_serializing_if = "Option::is_none"
    )]
    pub list: Option<Option<PdfTextListStyle>>,
}

/// Table style identity, retaining the four legacy palette names.
#[derive(Debug, Default, Clone, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub enum PdfTableThemeId {
    #[default]
    Plain,
    Light,
    Medium,
    Dark,
    /// Univer presets and author-defined themes retain their exact durable identity.
    #[serde(untagged)]
    Named(String),
}

impl PdfTableThemeId {
    /// Returns the unchanged serialized style identity.
    pub fn as_str(&self) -> &str {
        match self {
            Self::Plain => "plain",
            Self::Light => "light",
            Self::Medium => "medium",
            Self::Dark => "dark",
            Self::Named(id) => id,
        }
    }
}

/// Table regions optionally styled by the selected palette.
#[derive(Debug, Default, Clone, Copy, Deserialize, Serialize)]
#[serde(from = "PdfTableThemeOptionsDto", into = "PdfTableThemeOptionsDto")]
#[non_exhaustive]
pub struct PdfTableThemeOptions {
    pub first_row: bool,
    pub first_col: bool,
    pub last_row: bool,
    pub last_col: bool,
    pub band_row: bool,
    pub band_col: bool,
    /// Tracks authored false values without filling absent switches during native save.
    pub(crate) present_fields: u8,
}

#[derive(Default, Deserialize, Serialize)]
#[serde(default, rename_all = "camelCase", deny_unknown_fields)]
struct PdfTableThemeOptionsDto {
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "table_theme_switch"
    )]
    first_row: Option<bool>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "table_theme_switch"
    )]
    first_col: Option<bool>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "table_theme_switch"
    )]
    last_row: Option<bool>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "table_theme_switch"
    )]
    last_col: Option<bool>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "table_theme_switch"
    )]
    band_row: Option<bool>,
    #[serde(
        skip_serializing_if = "Option::is_none",
        deserialize_with = "table_theme_switch"
    )]
    band_col: Option<bool>,
}

fn table_theme_switch<'de, D: serde::Deserializer<'de>>(
    deserializer: D,
) -> Result<Option<bool>, D::Error> {
    bool::deserialize(deserializer).map(Some)
}

impl From<PdfTableThemeOptionsDto> for PdfTableThemeOptions {
    fn from(dto: PdfTableThemeOptionsDto) -> Self {
        let switches = [
            dto.first_row,
            dto.first_col,
            dto.last_row,
            dto.last_col,
            dto.band_row,
            dto.band_col,
        ];
        Self {
            first_row: dto.first_row.unwrap_or(false),
            first_col: dto.first_col.unwrap_or(false),
            last_row: dto.last_row.unwrap_or(false),
            last_col: dto.last_col.unwrap_or(false),
            band_row: dto.band_row.unwrap_or(false),
            band_col: dto.band_col.unwrap_or(false),
            present_fields: switches
                .into_iter()
                .enumerate()
                .fold(0, |bits, (index, value)| {
                    bits | u8::from(value.is_some()) << index
                }),
        }
    }
}

impl From<PdfTableThemeOptions> for PdfTableThemeOptionsDto {
    fn from(options: PdfTableThemeOptions) -> Self {
        let present = |index, value| {
            (value || (options.present_fields & (1u8 << index)) != 0u8).then_some(value)
        };
        Self {
            first_row: present(0, options.first_row),
            first_col: present(1, options.first_col),
            last_row: present(2, options.last_row),
            last_col: present(3, options.last_col),
            band_row: present(4, options.band_row),
            band_col: present(5, options.band_col),
        }
    }
}

/// Palette and named regions of one editable table.
#[derive(Debug, Default, Clone, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfTableTheme {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub style_id: Option<PdfTableThemeId>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub options: Option<PdfTableThemeOptions>,
    /// Authored region styles survive plugin disposal, native save, and reopen.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub snapshot: Option<PdfTableThemeSnapshot>,
}

/// Detached conditional table theme; all lengths and strokes use PDF points.
#[derive(Debug, Default, Clone, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfTableThemeSnapshot {
    pub id: String,
    pub name: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub whole_table: Option<PdfTableCellStyle>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub band_row: Option<PdfTableCellStyle>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub band_col: Option<PdfTableCellStyle>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub first_col: Option<PdfTableCellStyle>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub last_col: Option<PdfTableCellStyle>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub first_row: Option<PdfTableCellStyle>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub last_row: Option<PdfTableCellStyle>,
}

/// Authored element content kept independent from its derived PDF appearance.
#[derive(Debug, Clone, Deserialize, Serialize)]
#[serde(
    tag = "kind",
    rename_all = "camelCase",
    rename_all_fields = "camelCase",
    deny_unknown_fields
)]
#[non_exhaustive]
pub enum PdfStructuredContent {
    Paragraph {
        blocks: Vec<PdfParagraphBlock>,
    },
    List {
        list_kind: PdfListKind,
        preset: PdfListPreset,
        start_number: usize,
        items: Vec<PdfParagraphBlock>,
    },
    Table {
        row_count: usize,
        column_count: usize,
        row_sizes: Vec<f64>,
        column_sizes: Vec<f64>,
        cells: Vec<PdfTableCell>,
        merges: Vec<PdfTableRange>,
        #[serde(skip_serializing_if = "Option::is_none")]
        default_cell_style: Option<PdfTableCellStyle>,
        #[serde(skip_serializing_if = "Option::is_none")]
        theme: Option<PdfTableTheme>,
    },
}

fn rgb(color: [f64; 3]) -> bool {
    color.iter().all(|channel| (0.0..=1.0).contains(channel))
}

fn record<'a>(
    id: &'a str,
    text: &str,
    ids: &mut BTreeSet<&'a str>,
    remaining: &mut usize,
) -> Result<(), PdfError> {
    *remaining = remaining
        .checked_sub(id.len() + text.len())
        .ok_or(PdfError::Limit)?;
    if id.len() > 256
        || id.trim().is_empty()
        || !ids.insert(id)
        || text.len() > MAX_TEXT_BYTES
        || text
            .chars()
            .any(|character| character.is_control() && !matches!(character, '\t' | '\r' | '\n'))
    {
        return Err(PdfError::Invalid("Invalid structured PDF text record"));
    }
    Ok(())
}

fn block_style(block: &PdfParagraphBlock, remaining: &mut usize) -> Result<(), PdfError> {
    if let Some(Some(list)) = &block.list {
        text_list(list)?;
    }
    if let Some(style) = &block.style {
        let distances = [
            style.indent,
            style.first_line_indent,
            style.right_indent,
            style.spacing_before,
            style.spacing_after,
        ];
        let valid_line_height = style.line_height.is_none_or(|height| {
            if style.line_height_mode == Some(PdfParagraphLineHeightMode::Multiple) {
                height.is_finite() && height > 0.0 && height <= 4.0
            } else {
                (0.001..=MAX_POINTS).contains(&height)
            }
        });
        if !valid_line_height
            || distances
                .into_iter()
                .flatten()
                .any(|n| !(-MAX_POINTS..=MAX_POINTS).contains(&n))
        {
            return Err(PdfError::Invalid("Invalid PDF paragraph layout"));
        }
    }
    if let Some(style) = &block.text_style {
        text_style(style)?;
    }
    if let Some(runs) = &block.text_runs {
        if runs.len() > MAX_TEXT_RUNS {
            return Err(PdfError::Limit);
        }
        let mut boundaries = vec![false; block.text.encode_utf16().count() + 1];
        boundaries[0] = true;
        let mut length = 0;
        for character in block.text.chars() {
            length += character.len_utf16();
            boundaries[length] = true;
        }
        let mut end = 0;
        for run in runs {
            if run.start != end
                || run.end <= run.start
                || !boundaries.get(run.end).copied().unwrap_or(false)
            {
                return Err(PdfError::Invalid("Invalid PDF text run range"));
            }
            if let Some(style) = &run.text_style {
                text_style(style)?;
            }
            let bytes = std::mem::size_of::<PdfTextRun>()
                + run
                    .text_style
                    .as_ref()
                    .and_then(|style| style.font_family.as_ref())
                    .map_or(0, String::len);
            *remaining = remaining.checked_sub(bytes).ok_or(PdfError::Limit)?;
            end = run.end;
        }
        if end != length {
            return Err(PdfError::Invalid(
                "PDF text runs must cover the complete text",
            ));
        }
    }
    Ok(())
}

fn text_style(style: &PdfBlockTextStyle) -> Result<(), PdfError> {
    text_font(style.font_family.as_deref(), style.font_size)?;
    if !style.horizontal_scale.is_none_or(f64::is_finite)
        || !style.char_spacing.is_none_or(f64::is_finite)
        || !style.fill.is_none_or(rgb)
        || !style.text_background_color.flatten().is_none_or(rgb)
    {
        return Err(PdfError::Invalid("Invalid PDF paragraph text style"));
    }
    Ok(())
}

fn text_list(style: &PdfTextListStyle) -> Result<(), PdfError> {
    if style.preset.ordered() != (style.kind == PdfListKind::Ordered)
        || style.level.is_some_and(|level| level > 8)
        || style.start_number.is_some_and(|start| {
            !(1..=1_000_000).contains(&start) || style.kind == PdfListKind::Unordered && start != 1
        })
    {
        return Err(PdfError::Invalid("Invalid PDF paragraph list style"));
    }
    Ok(())
}

fn text_font(family: Option<&str>, size: Option<f64>) -> Result<(), PdfError> {
    if size.is_some_and(|n| !(1.0..=288.0).contains(&n))
        || family.is_some_and(|font| font.len() > 1024 || font.trim().is_empty())
    {
        return Err(PdfError::Invalid("Invalid PDF text font"));
    }
    Ok(())
}

fn cell_style(style: &PdfTableCellStyle) -> Result<(), PdfError> {
    text_font(style.font_family.as_deref(), style.font_size)?;
    if !style.horizontal_scale.is_none_or(f64::is_finite)
        || !style.char_spacing.is_none_or(f64::is_finite)
        || style.no_fill == Some(true) && style.fill.is_some()
        || !style.fill.is_none_or(rgb)
        || !style.font_color.is_none_or(rgb)
        || !style.text_background_color.flatten().is_none_or(rgb)
        || style.padding.is_some_and(|p| {
            [p.top, p.right, p.bottom, p.left]
                .iter()
                .any(|n| !(0.0..=MAX_POINTS).contains(n))
        })
        || style.borders.is_some_and(|b| {
            [b.top, b.right, b.bottom, b.left]
                .into_iter()
                .flatten()
                .any(|stroke| !rgb(stroke.color) || !(0.0..=72.0).contains(&stroke.width))
        })
    {
        return Err(PdfError::Invalid("Invalid PDF table cell style"));
    }
    Ok(())
}

fn table_theme(theme: &PdfTableTheme, remaining: &mut usize) -> Result<(), PdfError> {
    if theme
        .style_id
        .as_ref()
        .is_some_and(|id| id.as_str().trim().is_empty() || id.as_str().len() > 256)
    {
        return Err(PdfError::Invalid("Invalid PDF table theme identity"));
    }
    let Some(snapshot) = &theme.snapshot else {
        return Ok(());
    };
    if snapshot.id.trim().is_empty()
        || snapshot.id.len() > 256
        || snapshot.name.len() > 1024
        || theme
            .style_id
            .as_ref()
            .is_some_and(|id| id.as_str() != snapshot.id)
    {
        return Err(PdfError::Invalid("Invalid PDF table theme snapshot"));
    }
    *remaining = remaining
        .checked_sub(snapshot.id.len() + snapshot.name.len())
        .ok_or(PdfError::Limit)?;
    let regions = [
        &snapshot.whole_table,
        &snapshot.band_row,
        &snapshot.band_col,
        &snapshot.first_col,
        &snapshot.last_col,
        &snapshot.first_row,
        &snapshot.last_row,
    ];
    for style in regions.into_iter().flatten() {
        cell_style(style)?;
        if let Some(family) = &style.font_family {
            *remaining = remaining.checked_sub(family.len()).ok_or(PdfError::Limit)?;
        }
    }
    Ok(())
}

impl PdfStructuredContent {
    pub(super) fn validate(&self, remaining: &mut usize) -> Result<(), PdfError> {
        let mut ids = BTreeSet::new();
        let blocks = match self {
            Self::Paragraph { blocks } => {
                if blocks
                    .iter()
                    .any(|block| block.level.is_some() || block.paragraph)
                {
                    return Err(PdfError::Invalid("List nesting requires a PDF list"));
                }
                blocks
            }
            Self::List {
                list_kind,
                preset,
                start_number,
                items,
            } => {
                let ordered = *list_kind == PdfListKind::Ordered;
                if ordered != preset.ordered()
                    || !(1..=1_000_000).contains(start_number)
                    || !ordered && *start_number != 1
                {
                    return Err(PdfError::Invalid("Invalid PDF list numbering"));
                }
                let mut allowed_level = 0;
                for item in items {
                    let level = item
                        .level
                        .ok_or(PdfError::Invalid("Missing PDF list nesting level"))?;
                    if item.paragraph && level != 0 {
                        return Err(PdfError::Invalid(
                            "An ordinary PDF paragraph must have level zero",
                        ));
                    }
                    if level > allowed_level || level > 8 {
                        return Err(PdfError::Invalid(
                            "A PDF list item requires a preceding parent",
                        ));
                    }
                    allowed_level = if item.paragraph { 0 } else { level + 1 };
                }
                items
            }
            Self::Table {
                row_count,
                column_count,
                row_sizes,
                column_sizes,
                cells,
                merges,
                default_cell_style,
                theme,
            } => {
                let Some(count) = row_count
                    .checked_mul(*column_count)
                    .filter(|count| (1..=MAX_CELLS).contains(count))
                else {
                    return Err(PdfError::Invalid("Invalid PDF table dimensions"));
                };
                if cells.len() != count
                    || row_sizes.len() != *row_count
                    || column_sizes.len() != *column_count
                    || row_sizes
                        .iter()
                        .chain(column_sizes)
                        .any(|value| !(0.001..=MAX_POINTS).contains(value))
                    || merges.len() > count / 2
                {
                    return Err(PdfError::Invalid("Invalid PDF table geometry"));
                }
                let mut owned = vec![false; count];
                for span in merges {
                    if span.top > span.bottom
                        || span.left > span.right
                        || span.bottom >= *row_count
                        || span.right >= *column_count
                        || span.top == span.bottom && span.left == span.right
                    {
                        return Err(PdfError::Invalid("Invalid PDF table merge"));
                    }
                    for row in span.top..=span.bottom {
                        for column in span.left..=span.right {
                            if std::mem::replace(&mut owned[row * column_count + column], true) {
                                return Err(PdfError::Invalid("Overlapping PDF table merges"));
                            }
                        }
                    }
                }
                for cell in cells {
                    record(&cell.id, &cell.text, &mut ids, remaining)?;
                    if let Some(Some(list)) = &cell.list {
                        text_list(list)?;
                    }
                    if let Some(style) = &cell.style {
                        cell_style(style)?;
                    }
                }
                if let Some(style) = default_cell_style {
                    cell_style(style)?;
                }
                if let Some(theme) = theme {
                    table_theme(theme, remaining)?;
                }
                return Ok(());
            }
        };
        if blocks.len() > MAX_BLOCKS {
            return Err(PdfError::Limit);
        }
        for block in blocks {
            record(&block.id, &block.text, &mut ids, remaining)?;
            block_style(block, remaining)?;
        }
        Ok(())
    }
}

#[cfg(test)]
mod table_theme_tests {
    use super::{PdfStructuredContent, PdfTableThemeId, PdfTableThemeOptions};
    use serde_json::{Value, json};

    fn table(theme: Value) -> PdfStructuredContent {
        serde_json::from_value(json!({ "kind":"table", "rowCount":1, "columnCount":1,
            "rowSizes":[1], "columnSizes":[1], "cells":[{"id":"cell","text":"Kept"}],
            "merges":[], "theme":theme }))
        .expect("editable table DTO")
    }

    #[test]
    fn table_style_id_serializes_legacy_and_named_variants_as_the_original_string() {
        for id in [
            "plain",
            "light",
            "medium",
            "dark",
            "univerPrimaryPlainGrid",
            "author.palette",
        ] {
            let value: PdfTableThemeId =
                serde_json::from_value(json!(id)).expect("string theme identity");
            assert_eq!(value.as_str(), id);
            assert_eq!(
                serde_json::to_value(&value).expect("serialize identity"),
                json!(id)
            );
            assert_eq!(
                matches!(value, PdfTableThemeId::Named(_)),
                !["plain", "light", "medium", "dark"].contains(&id)
            );
        }
        for invalid in [json!(null), json!(4), json!([]), json!({"named":"custom"})] {
            assert!(serde_json::from_value::<PdfTableThemeId>(invalid).is_err());
        }
    }

    #[test]
    fn theme_switches_keep_absence_and_explicit_false_through_native_serialization() {
        for raw in [
            json!({}),
            json!({"bandRow":true}),
            json!({"firstRow":true,"bandRow":false,"lastCol":false}),
        ] {
            let options: PdfTableThemeOptions =
                serde_json::from_value(raw.clone()).expect("authored switches");
            assert_eq!(
                serde_json::to_value(options).expect("native switch snapshot"),
                raw
            );
        }
        for invalid in [
            json!({"bandRow":null}),
            json!({"firstRow":1}),
            json!({"bandCol":"true"}),
            json!({"unknown":false}),
        ] {
            assert!(serde_json::from_value::<PdfTableThemeOptions>(invalid).is_err());
        }
    }

    #[test]
    fn custom_theme_regions_validate_identity_style_and_the_shared_budget() {
        let theme = json!({"styleId":"author.palette", "options":{"firstRow":true,"bandRow":false},
            "snapshot":{"id":"author.palette","name":"Author palette",
                "wholeTable":{"fill":[0.2,0.3,0.4],"fontFamily":"Courier","bold":false},
                "firstRow":{"fontColor":[1.0,1.0,1.0],"borders":{"bottom":{"color":[1.0,0.0,0.0],"width":2.0}}}}});
        let body = table(theme.clone());
        body.validate(&mut 2_097_152).expect("valid custom theme");
        assert_eq!(
            serde_json::to_value(&body).expect("native metadata")["theme"],
            theme
        );
        assert!(
            body.validate(&mut 4).is_err(),
            "custom names and styles consume the shared metadata budget"
        );
        for invalid in [
            json!({"styleId":" ","snapshot":{"id":" ","name":"Invalid"}}),
            json!({"styleId":"other","snapshot":{"id":"author.palette","name":"Mismatch"}}),
            json!({"snapshot":{"id":"author.palette","name":"Invalid color","firstRow":{"fill":[1.1,0,0]}}}),
            json!({"snapshot":{"id":"author.palette","name":"Invalid width","wholeTable":{"borders":{"top":{"color":[0,0,0],"width":73}}}}}),
        ] {
            assert!(table(invalid).validate(&mut 2_097_152).is_err());
        }
        assert!(
            serde_json::from_value::<PdfStructuredContent>(
                json!({"kind":"table","rowCount":1,"columnCount":1,
            "rowSizes":[1],"columnSizes":[1],"cells":[{"id":"cell","text":"Kept"}],"merges":[],
            "theme":{"snapshot":{"id":"author","name":"Author","unknown":{}}}})
            )
            .is_err()
        );
    }
}

#[cfg(test)]
mod paragraph_tests {
    use super::PdfStructuredContent;
    use serde_json::{Value, json};

    fn list(items: Value) -> PdfStructuredContent {
        serde_json::from_value(json!({
            "kind": "list", "listKind": "ordered", "preset": "orderedMultilevel",
            "startNumber": 7, "items": items
        }))
        .expect("valid list control DTO")
    }

    #[test]
    fn durable_text_runs_validate_utf16_coverage_and_preserve_explicit_false() {
        let item = json!({"id":"mixed","text":"A😀B","level":0,"textStyle":{"bold":true},
            "textRuns":[{"start":0,"end":3,"textStyle":{"bold":false,"fontFamily":"Courier","fontSize":24.0}},
                {"start":3,"end":4}]});
        let body = list(json!([item.clone()]));
        body.validate(&mut 2_097_152)
            .expect("complete UTF-16 ranges");
        assert_eq!(
            serde_json::to_value(&body).expect("serialize runs")["items"][0],
            item
        );
        assert!(
            body.validate(&mut 64).is_err(),
            "run metadata participates in the shared budget"
        );
        for invalid in [
            json!([]),
            json!([{"start":1,"end":4}]),
            json!([{"start":0,"end":3}]),
            json!([{"start":0,"end":2},{"start":2,"end":4}]),
            json!([{"start":0,"end":3},{"start":2,"end":4}]),
            json!([{"start":0,"end":4,"textStyle":{"fontSize":289}}]),
        ] {
            let mut invalid_item = item.clone();
            invalid_item["textRuns"] = invalid;
            assert!(
                list(json!([invalid_item]))
                    .validate(&mut 2_097_152)
                    .is_err()
            );
        }
        let runs: Vec<Value> = (0..=super::MAX_TEXT_RUNS)
            .map(|index| json!({"start":index,"end":index+1}))
            .collect();
        assert!(
            list(json!([{"id":"over","text":"x".repeat(runs.len()),"level":0,"textRuns":runs}]))
                .validate(&mut 2_097_152)
                .is_err(),
            "input run count is bounded even before coalescing"
        );
    }

    #[test]
    fn legacy_list_snapshots_omit_the_default_paragraph_marker() {
        let legacy = json!([{ "id": "a", "text": "A", "level": 0 }]);
        let body = list(legacy.clone());
        body.validate(&mut 2_097_152)
            .expect("legacy snapshot remains valid");
        let serialized = serde_json::to_value(body).expect("serialize legacy list");
        assert_eq!(
            serialized["items"], legacy,
            "existing snapshots stay canonical"
        );
        let explicit_false = list(json!([
            { "id": "a", "text": "A", "level": 0, "paragraph": false }
        ]));
        assert_eq!(
            serde_json::to_value(explicit_false).expect("serialize false marker")["items"],
            legacy,
            "false markers are omitted from native snapshots"
        );
    }

    #[test]
    fn ordinary_paragraphs_preserve_state_and_do_not_own_nested_items() {
        let items = json!([
            { "id": "a", "text": "A", "level": 0 },
            { "id": "p", "text": "Plain", "level": 0, "paragraph": true },
            { "id": "b", "text": "B", "level": 0 },
            { "id": "child", "text": "Child", "level": 1 }
        ]);
        let body = list(items.clone());
        body.validate(&mut 2_097_152)
            .expect("mixed list and ordinary paragraphs");
        assert_eq!(
            serde_json::to_value(body).expect("serialize ordinary paragraph")["items"],
            items,
            "ordinary paragraph identity survives native control serialization"
        );
        for invalid in [
            json!([
                { "id": "a", "text": "A", "level": 0 },
                { "id": "p", "text": "Plain", "level": 1, "paragraph": true }
            ]),
            json!([
                { "id": "p", "text": "Plain", "level": 0, "paragraph": true },
                { "id": "orphan", "text": "Orphan", "level": 1 }
            ]),
        ] {
            assert!(
                list(invalid).validate(&mut 2_097_152).is_err(),
                "ordinary paragraphs cannot be nested or parent list items"
            );
        }
    }

    fn cell_style_body(style: Value) -> Value {
        json!({ "kind":"table", "rowCount":1, "columnCount":1,
            "rowSizes":[1], "columnSizes":[1], "merges":[],
            "cells":[{"id":"cell","text":"Styled", "style":style}]
        })
    }

    #[test]
    fn local_cell_typography_keeps_false_overrides_and_rejects_invalid_fonts() {
        let style = json!({ "fontFamily":"Courier", "fontSize":24.0, "bold":false,
            "italic":false, "underline":true, "strikeout":true,
            "fontColor":[0.2,0.3,0.4], "fill":[0.9,0.8,0.7]
        });
        let body: PdfStructuredContent = serde_json::from_value(cell_style_body(style.clone()))
            .expect("valid local typography DTO");
        body.validate(&mut 2_097_152)
            .expect("local font and style bounds");
        assert_eq!(
            serde_json::to_value(body).expect("serialize local cell font")["cells"][0]["style"],
            style,
            "false typography overrides and independent colors survive serialization"
        );
        for invalid in [
            json!({"fontFamily":""}),
            json!({"fontFamily":" "}),
            json!({"fontFamily":"字".repeat(342)}),
            json!({"fontSize":0}),
            json!({"fontSize":289}),
        ] {
            let body: PdfStructuredContent = serde_json::from_value(cell_style_body(invalid))
                .expect("well-typed but invalid font values");
            assert!(
                body.validate(&mut 2_097_152).is_err(),
                "invalid local cell font must fail before the writer"
            );
        }
        for invalid in [
            json!({"bold":"true"}),
            json!({"italic":1}),
            json!({"underline":[]}),
            json!({"strikeout":{}}),
        ] {
            assert!(
                serde_json::from_value::<PdfStructuredContent>(cell_style_body(invalid)).is_err(),
                "typography flags require booleans"
            );
        }
        let legacy: PdfStructuredContent = serde_json::from_value(cell_style_body(json!({
            "verticalAlign":"middle"
        })))
        .expect("legacy cell style");
        assert_eq!(
            serde_json::to_value(legacy).expect("legacy typography remains absent")["cells"][0]["style"],
            json!({"verticalAlign":"middle"}),
            "old snapshots do not gain explicit font overrides"
        );
    }
}
