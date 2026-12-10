//! Native text and vector layout for PDF paragraph, list, and table elements.
use std::collections::BTreeMap;
use std::fmt::Write;

use lopdf::{Dictionary, Document, ObjectId};
use serde::Serialize;
use unicode_bidi::{BidiInfo, Level};

use crate::content::content_objects::{
    self, FontStyle, ObjectPlacement, PdfContentAlignment, PdfContentDirection,
    PdfContentObjectKind, PdfContentObjectSpec, TextLine,
};
use crate::content::structured_content::{
    PdfBlockTextStyle, PdfListPreset, PdfParagraphBlock, PdfParagraphStyle, PdfStructuredContent,
    PdfTableCell, PdfTableCellPadding, PdfTableCellStroke, PdfTableRange, PdfTableTheme,
    PdfTableThemeId, PdfTableVerticalAlign,
};
use crate::content::table_theme::{self, CellStyle};
use crate::document::page_tree::PdfError;
use crate::forms::form;

const MAX_LAYOUT_LINES: usize = 65_536;
const MAX_LAYOUT_FONTS: usize = 256;
const MAX_RECORD_FRAGMENTS: usize = 16_384;
const MAX_LAYOUT_FRAGMENTS: usize = 65_536;
const MAX_RICH_GLYPHS: usize = 65_536;
const MAX_LAYOUT_CARETS: usize = 65_537;
const MAX_OUTPUT_BYTES: usize = 16 * 1024 * 1024;

#[derive(Default)]
struct LayoutBudget {
    rich_lines: usize,
    fragments: usize,
    glyphs: usize,
    carets: usize,
    bytes: usize,
}

impl LayoutBudget {
    fn reserve(&mut self, bytes: usize) -> Result<(), PdfError> {
        // Account for retained logical payloads, not allocator capacity or process RSS.
        self.bytes = self
            .bytes
            .checked_add(bytes)
            .filter(|value| *value <= MAX_OUTPUT_BYTES)
            .ok_or(PdfError::Limit)?;
        Ok(())
    }
}

#[derive(Clone, Copy)]
struct Rect {
    x: f64,
    y: f64,
    width: f64,
    height: f64,
}

impl Rect {
    fn inset(self, [top, right, bottom, left]: [f64; 4]) -> Self {
        Self {
            x: self.x + left,
            y: self.y + bottom,
            width: self.width - left - right,
            height: self.height - top - bottom,
        }
    }

    fn clip(self, output: &mut String) {
        let Self {
            x,
            y,
            width,
            height,
        } = self;
        writeln!(output, "q {x:.6} {y:.6} {width:.6} {height:.6} re W n")
            .expect("writing a String cannot fail");
    }
}

#[derive(Clone, Copy, PartialEq)]
struct TextStyle<'spec> {
    font: FontStyle<'spec>,
    size: f64,
    color: [f64; 3],
    underline: bool,
    strikeout: bool,
}

#[derive(Clone, Copy)]
struct VerticalFrame {
    rect: Rect,
    alignment: PdfContentAlignment,
    column_step: f64,
    first_indent: f64,
}

impl VerticalFrame {
    fn columns(self, text: &str, wrap: bool, size: f64) -> Vec<TextLine> {
        if self.rect.width <= 0.0 || self.rect.height <= 0.0 {
            return Vec::new();
        }
        let glyph_step = size * 1.2;
        let rows = (self.rect.height / glyph_step).floor().max(1.0) as usize;
        let first_rows = if self.first_indent == 0.0 {
            rows
        } else {
            ((self.rect.height - self.first_indent) / glyph_step)
                .floor()
                .max(0.0) as usize
        };
        let maximum = (self.rect.width / self.column_step).ceil().max(1.0) as usize;
        content_objects::vertical_columns(text, wrap, first_rows, rows, maximum)
    }
}

struct TextCommand<'spec> {
    style: TextStyle<'spec>,
    position: [f64; 2],
    encoding_index: usize,
    original: Option<String>,
    width: f64,
    word_spacing: f64,
    clip: Rect,
}

enum Command<'spec> {
    Text(TextCommand<'spec>),
    Graphics(String),
}

struct RecordLayout {
    id: String,
    bounds: Rect,
    text_bounds: Option<Rect>,
    text_color: Option<[f64; 3]>,
    fill: Option<[f64; 3]>,
    text_runs: Option<Vec<RunLayout>>,
    text_carets: Option<Vec<PdfContentTextCaretLayout>>,
}

struct RunLayout {
    start: usize,
    end: usize,
    text: String,
    bounds: Rect,
    font_name: String,
    font_size: f64,
    bold: bool,
    italic: bool,
    underline: bool,
    strikeout: bool,
    text_color: [f64; 3],
    glyphs: Vec<GlyphLayout>,
}

struct GlyphLayout {
    start: usize,
    end: usize,
    line: usize,
    display_text: String,
    origin: [f64; 2],
    bounds: Rect,
    leading: [f64; 4],
    trailing: [f64; 4],
}

struct RichGlyph<'spec> {
    start: usize,
    end: usize,
    byte_start: usize,
    byte_end: usize,
    source: &'spec str,
    character: char,
    display: &'spec str,
    style: TextStyle<'spec>,
}

struct RichLine {
    start: usize,
    end: usize,
    final_line: bool,
}

impl RichGlyph<'_> {
    fn advance(&self, vertical: bool) -> f64 {
        if self.display.is_empty() {
            0.0
        } else if vertical {
            self.style.size * 1.2 * if self.character == '\t' { 4.0 } else { 1.0 }
        } else {
            form::approximate_width(self.display) * self.style.size
        }
    }
}

fn intersection(first: Rect, second: Rect) -> Option<Rect> {
    let x = first.x.max(second.x);
    let y = first.y.max(second.y);
    let width = (first.x + first.width).min(second.x + second.width) - x;
    let height = (first.y + first.height).min(second.y + second.height) - y;
    (width > 0.0 && height > 0.0).then_some(Rect {
        x,
        y,
        width,
        height,
    })
}

fn rich_lines(
    glyphs: &[RichGlyph<'_>],
    wrap: bool,
    extent: f64,
    first_indent: f64,
    vertical: bool,
) -> Result<Vec<RichLine>, PdfError> {
    let mut lines = Vec::new();
    let mut start = 0;
    let mut index = 0;
    let mut measured = 0.0;
    let mut break_after = None;
    while index < glyphs.len() {
        if lines.len() > MAX_RICH_GLYPHS {
            return Err(PdfError::Limit);
        }
        let glyph = &glyphs[index];
        if glyph.character == '\n' {
            lines.push(RichLine {
                start,
                end: index,
                final_line: true,
            });
            index += 1;
            start = index;
            measured = 0.0;
            break_after = None;
            continue;
        }
        let available = extent - if lines.is_empty() { first_indent } else { 0.0 };
        let advance = glyph.advance(vertical);
        if wrap && index > start && measured + advance > available {
            let end = break_after.filter(|end| *end > start).unwrap_or(index);
            lines.push(RichLine {
                start,
                end,
                final_line: false,
            });
            start = end;
            index = end;
            measured = 0.0;
            break_after = None;
            continue;
        }
        measured += advance;
        index += 1;
        if vertical || glyph.character.is_whitespace() {
            break_after = Some(index);
        }
    }
    if lines.len() > MAX_RICH_GLYPHS {
        return Err(PdfError::Limit);
    }
    lines.push(RichLine {
        start,
        end: glyphs.len(),
        final_line: true,
    });
    Ok(lines)
}

struct Layout<'spec> {
    spec: &'spec PdfContentObjectSpec,
    unit: f64,
    commands: Vec<Command<'spec>>,
    texts_by_font: BTreeMap<FontStyle<'spec>, Vec<String>>,
    lines: usize,
    budget: LayoutBudget,
    records: Vec<RecordLayout>,
}

impl<'spec> Layout<'spec> {
    fn font(&self, style: Option<&'spec PdfBlockTextStyle>) -> TextStyle<'spec> {
        let font = FontStyle {
            name: style
                .and_then(|style| style.font_family.as_deref())
                .unwrap_or(&self.spec.font_name),
            bold: style.and_then(|style| style.bold).unwrap_or(self.spec.bold),
            italic: style
                .and_then(|style| style.italic)
                .unwrap_or(self.spec.italic),
        };
        TextStyle {
            font,
            size: style
                .and_then(|style| style.font_size)
                .unwrap_or(self.spec.font_size)
                / self.unit,
            color: style
                .and_then(|style| style.fill)
                .unwrap_or(self.spec.text_color),
            underline: style
                .and_then(|style| style.underline)
                .unwrap_or(self.spec.underline),
            strikeout: style
                .and_then(|style| style.strikeout)
                .unwrap_or(self.spec.strikeout),
        }
    }

    fn text(
        &mut self,
        line: String,
        style: TextStyle<'spec>,
        position: [f64; 2],
        word_spacing: f64,
        clip: Rect,
    ) -> Result<(), PdfError> {
        let visual = content_objects::visual_line(&line, self.spec.direction);
        let original = (line != visual).then_some(line);
        self.visual_text(visual, original, style, position, word_spacing, clip)
    }

    fn visual_text(
        &mut self,
        visual: String,
        original: Option<String>,
        style: TextStyle<'spec>,
        position: [f64; 2],
        word_spacing: f64,
        clip: Rect,
    ) -> Result<(), PdfError> {
        if visual.is_empty() {
            return Ok(());
        }
        if self.lines == MAX_LAYOUT_LINES
            || !self.texts_by_font.contains_key(&style.font)
                && self.texts_by_font.len() == MAX_LAYOUT_FONTS
        {
            return Err(PdfError::Limit);
        }
        self.budget.reserve(
            std::mem::size_of::<TextCommand<'_>>()
                + std::mem::size_of::<String>()
                + visual.len()
                + original.as_ref().map_or(0, String::len),
        )?;
        let width = form::approximate_width(&visual) * style.size
            + visual.chars().filter(|ch| *ch == ' ').count() as f64 * word_spacing;
        let strings = self.texts_by_font.entry(style.font).or_default();
        let encoding_index = strings.len();
        strings.push(visual);
        self.commands.push(Command::Text(TextCommand {
            style,
            position,
            encoding_index,
            original,
            width,
            word_spacing,
            clip,
        }));
        self.lines += 1;
        Ok(())
    }

    fn rich_glyphs(
        &self,
        block: &'spec PdfParagraphBlock,
    ) -> Result<Vec<RichGlyph<'spec>>, PdfError> {
        if block.text.len() > MAX_RICH_GLYPHS {
            return Err(PdfError::Limit);
        }
        let runs = block.text_runs.as_deref().unwrap_or(&[]);
        let mut glyphs = Vec::new();
        let mut characters = block.text.char_indices().peekable();
        let mut offset = 0;
        let mut run_index = 0;
        while let Some((byte, mut character)) = characters.next() {
            while run_index + 1 < runs.len() && runs[run_index].end <= offset {
                run_index += 1;
            }
            let start = offset;
            offset += character.len_utf16();
            let mut end_byte = byte + character.len_utf8();
            if character == '\r' {
                if characters.peek().is_some_and(|(_, next)| *next == '\n') {
                    characters.next();
                    offset += 1;
                    end_byte += 1;
                }
                character = '\n';
            }
            if matches!(character, '\u{2028}' | '\u{2029}') {
                character = '\n';
            }
            let source = &block.text[byte..end_byte];
            let display = match character {
                '\t' => "    ",
                '\n'
                | '\u{200e}'
                | '\u{200f}'
                | '\u{202a}'..='\u{202e}'
                | '\u{2066}'..='\u{2069}' => "",
                _ => source,
            };
            glyphs.push(RichGlyph {
                start,
                end: offset,
                byte_start: byte,
                byte_end: end_byte,
                source,
                character,
                display,
                style: self.font(if block.text_runs.is_some() {
                    runs.get(run_index).and_then(|run| run.text_style.as_ref())
                } else {
                    block.text_style.as_ref()
                }),
            });
        }
        Ok(glyphs)
    }

    fn push_run(
        &mut self,
        fragments: &mut Vec<RunLayout>,
        start: usize,
        end: usize,
        text: &str,
        style: TextStyle<'spec>,
        bounds: Rect,
        clip: Rect,
        glyphs: Vec<GlyphLayout>,
        merge_previous: bool,
    ) -> Result<(), PdfError> {
        let Some(bounds) = intersection(bounds, clip) else {
            return Ok(());
        };
        if merge_previous
            && fragments.last().is_some_and(|previous| {
                previous.end == start
                    && previous.font_name == style.font.name
                    && previous.font_size == style.size * self.unit
                    && previous.bold == style.font.bold
                    && previous.italic == style.font.italic
                    && previous.underline == style.underline
                    && previous.strikeout == style.strikeout
                    && previous.text_color == style.color
            })
        {
            self.budget.reserve(text.len())?;
            let previous = fragments
                .last_mut()
                .expect("the adjacent fragment was checked");
            let x = previous.bounds.x.min(bounds.x);
            let y = previous.bounds.y.min(bounds.y);
            previous.bounds = Rect {
                x,
                y,
                width: (previous.bounds.x + previous.bounds.width).max(bounds.x + bounds.width) - x,
                height: (previous.bounds.y + previous.bounds.height).max(bounds.y + bounds.height)
                    - y,
            };
            previous.end = end;
            previous.text.push_str(text);
            previous.glyphs.extend(glyphs);
            return Ok(());
        }
        if fragments.len() == MAX_RECORD_FRAGMENTS || self.budget.fragments == MAX_LAYOUT_FRAGMENTS
        {
            return Err(PdfError::Limit);
        }
        self.budget
            .reserve(std::mem::size_of::<RunLayout>() + text.len() + style.font.name.len())?;
        self.budget.fragments += 1;
        fragments.push(RunLayout {
            start,
            end,
            text: text.to_owned(),
            bounds,
            font_name: style.font.name.to_owned(),
            font_size: style.size * self.unit,
            bold: style.font.bold,
            italic: style.font.italic,
            underline: style.underline,
            strikeout: style.strikeout,
            text_color: style.color,
            glyphs,
        });
        Ok(())
    }

    fn glyph_layout(
        &mut self,
        glyph: &RichGlyph<'_>,
        line: usize,
        origin: [f64; 2],
        rect: Rect,
        leading: [f64; 4],
        trailing: [f64; 4],
        clip: Rect,
    ) -> Result<Option<GlyphLayout>, PdfError> {
        let Some(bounds) = intersection(rect, clip) else {
            return Ok(None);
        };
        if self.budget.glyphs == MAX_RICH_GLYPHS {
            return Err(PdfError::Limit);
        }
        self.budget
            .reserve(std::mem::size_of::<GlyphLayout>() + glyph.display.len())?;
        self.budget.glyphs += 1;
        Ok(Some(GlyphLayout {
            start: glyph.start,
            end: glyph.end,
            line,
            display_text: glyph.display.to_owned(),
            origin,
            bounds,
            leading,
            trailing,
        }))
    }

    fn push_caret(
        &mut self,
        carets: &mut Vec<PdfContentTextCaretLayout>,
        offset: usize,
        line: usize,
        bounds: [f64; 4],
    ) -> Result<(), PdfError> {
        if carets
            .last()
            .is_some_and(|last| last.offset == offset && last.line == line && last.bounds == bounds)
        {
            return Ok(());
        }
        if self.budget.carets == MAX_LAYOUT_CARETS {
            return Err(PdfError::Limit);
        }
        self.budget
            .reserve(std::mem::size_of::<PdfContentTextCaretLayout>())?;
        self.budget.carets += 1;
        carets.push(PdfContentTextCaretLayout {
            offset,
            line,
            bounds,
        });
        Ok(())
    }

    fn rich_block(
        &mut self,
        block: &'spec PdfParagraphBlock,
        frame: Rect,
        first_indent: f64,
        alignment: PdfContentAlignment,
        explicit_step: Option<f64>,
        vertical: bool,
    ) -> Result<f64, PdfError> {
        if frame.width <= 0.0 || frame.height <= 0.0 {
            return Ok(0.0);
        }
        let glyphs = self.rich_glyphs(block)?;
        let fallback = self.font(match &block.text_runs {
            Some(runs) if !runs.is_empty() => runs.last().and_then(|run| run.text_style.as_ref()),
            _ => block.text_style.as_ref(),
        });
        let lines = rich_lines(
            &glyphs,
            self.spec.wrap,
            if vertical { frame.height } else { frame.width },
            first_indent,
            vertical,
        )?;
        let sizes: Vec<f64> = lines
            .iter()
            .map(|line| {
                glyphs[line.start..line.end]
                    .iter()
                    .map(|glyph| glyph.style.size)
                    .reduce(f64::max)
                    .or_else(|| glyphs.get(line.start).map(|glyph| glyph.style.size))
                    .unwrap_or(fallback.size)
            })
            .collect();
        let steps: Vec<f64> = sizes
            .iter()
            .map(|size| explicit_step.unwrap_or(size * 1.2))
            .collect();
        let used = steps.iter().sum::<f64>();
        let bounds = if vertical {
            let width = used.min(frame.width);
            Rect {
                x: frame.x + frame.width - width,
                width,
                ..frame
            }
        } else {
            let height = used.min(frame.height);
            Rect {
                y: frame.y + frame.height - height,
                height,
                ..frame
            }
        };
        let mut fragments = Vec::new();
        let mut carets = Vec::new();
        let mut progression = 0.0;
        for (line_index, line) in lines.iter().enumerate() {
            if progression >= if vertical { frame.width } else { frame.height } {
                break;
            }
            let line_glyphs = &glyphs[line.start..line.end];
            let indent = if line_index == 0 { first_indent } else { 0.0 };
            let measured = line_glyphs
                .iter()
                .map(|glyph| glyph.advance(vertical))
                .sum::<f64>();
            let available = (if vertical { frame.height } else { frame.width }) - indent;
            let remaining = available - measured;
            let aligned_remaining = if vertical || self.spec.kind == PdfContentObjectKind::Text {
                remaining.max(0.0)
            } else {
                remaining
            };
            let offset = match alignment {
                PdfContentAlignment::Center => aligned_remaining / 2.0,
                PdfContentAlignment::Right => aligned_remaining,
                _ => 0.0,
            };
            let spaces = line_glyphs
                .iter()
                .map(|glyph| glyph.display.chars().filter(|ch| *ch == ' ').count())
                .sum::<usize>();
            let spacing =
                if alignment == PdfContentAlignment::Justify && !line.final_line && spaces > 0 {
                    remaining.max(0.0) / spaces as f64
                } else {
                    0.0
                };
            if self.budget.rich_lines == MAX_LAYOUT_LINES {
                return Err(PdfError::Limit);
            }
            self.budget.rich_lines += 1;
            if line_glyphs.is_empty() {
                let offset = glyphs.get(line.start).map_or_else(
                    || glyphs.last().map_or(0, |glyph| glyph.end),
                    |glyph| glyph.start,
                );
                let size = sizes[line_index];
                let bounds = if vertical {
                    let center = frame.x + frame.width - progression - steps[line_index] / 2.0;
                    let top = frame.y + frame.height
                        - indent
                        - match alignment {
                            PdfContentAlignment::Center => available.max(0.0) / 2.0,
                            PdfContentAlignment::Right => available.max(0.0),
                            _ => 0.0,
                        };
                    [center - size / 2.0, top, center + size / 2.0, top]
                } else {
                    let x = frame.x
                        + indent
                        + match alignment {
                            PdfContentAlignment::Center => available.max(0.0) / 2.0,
                            PdfContentAlignment::Right => available.max(0.0),
                            _ => 0.0,
                        };
                    let top = frame.y + frame.height - progression;
                    [x, top, x, top - size * 1.2]
                };
                self.push_caret(&mut carets, offset, line_index, bounds)?;
                progression += steps[line_index];
                continue;
            }
            let logical = line_glyphs
                .first()
                .zip(line_glyphs.last())
                .map_or("", |(first, last)| {
                    &block.text[first.byte_start..last.byte_end]
                });
            self.budget.reserve(
                logical.encode_utf16().count() * 4 + 64 + 2 * std::mem::size_of::<Command<'_>>(),
            )?;
            let mut marked = String::new();
            content_objects::actual_text(&mut marked, logical);
            self.commands.push(Command::Graphics(marked));
            if vertical {
                let column_start = fragments.len();
                let center = frame.x + frame.width - progression - steps[line_index] / 2.0;
                let mut top = frame.y + frame.height - indent - offset;
                for glyph in line_glyphs {
                    let width = form::approximate_width(glyph.display) * glyph.style.size;
                    let advance = glyph.advance(true)
                        + glyph.display.chars().filter(|ch| *ch == ' ').count() as f64 * spacing;
                    if !glyph.display.is_empty() {
                        let x = center - width / 2.0;
                        let glyph_layout = self.glyph_layout(
                            glyph,
                            line_index,
                            [x, top - glyph.style.size],
                            Rect {
                                x,
                                y: top - advance,
                                width,
                                height: advance,
                            },
                            [
                                center - glyph.style.size / 2.0,
                                top,
                                center + glyph.style.size / 2.0,
                                top,
                            ],
                            [
                                center - glyph.style.size / 2.0,
                                top - advance,
                                center + glyph.style.size / 2.0,
                                top - advance,
                            ],
                            bounds,
                        )?;
                        self.visual_text(
                            glyph.display.to_owned(),
                            None,
                            glyph.style,
                            [x, top - glyph.style.size],
                            0.0,
                            bounds,
                        )?;
                        let merge_previous = fragments.len() > column_start;
                        self.push_run(
                            &mut fragments,
                            glyph.start,
                            glyph.end,
                            glyph.source,
                            glyph.style,
                            Rect {
                                x,
                                y: top - advance,
                                width,
                                height: advance,
                            },
                            bounds,
                            glyph_layout.into_iter().collect(),
                            merge_previous,
                        )?;
                    } else {
                        let line = [
                            center - glyph.style.size / 2.0,
                            top,
                            center + glyph.style.size / 2.0,
                            top,
                        ];
                        self.push_caret(&mut carets, glyph.start, line_index, line)?;
                        self.push_caret(&mut carets, glyph.end, line_index, line)?;
                    }
                    top -= advance;
                }
            } else {
                let bidi_text = line_glyphs
                    .iter()
                    .map(|glyph| {
                        if glyph.character == '\t' {
                            ' '
                        } else {
                            glyph.character
                        }
                    })
                    .collect::<String>();
                let level = if self.spec.direction == PdfContentDirection::Rtl {
                    Level::rtl()
                } else {
                    Level::ltr()
                };
                let info = BidiInfo::new(&bidi_text, Some(level));
                let levels = info
                    .paragraphs
                    .first()
                    .map(|paragraph| {
                        info.reordered_levels_per_char(paragraph, paragraph.range.clone())
                    })
                    .unwrap_or_default();
                let order = BidiInfo::reorder_visual(&levels);
                let mut x = frame.x + indent + offset;
                let baseline = frame.y + frame.height - progression - sizes[line_index] * 0.85;
                let mut cursor = 0;
                while cursor < order.len() {
                    let first = &line_glyphs[order[cursor]];
                    if first.display.is_empty() {
                        let line = [
                            x,
                            baseline + first.style.size * 0.85,
                            x,
                            baseline - first.style.size * 0.35,
                        ];
                        self.push_caret(&mut carets, first.start, line_index, line)?;
                        self.push_caret(&mut carets, first.end, line_index, line)?;
                        cursor += 1;
                        continue;
                    }
                    let group_start = cursor;
                    let mut display = first.display.to_owned();
                    let mut start = first.start;
                    let mut end = first.end;
                    let mut byte_start = first.byte_start;
                    let mut byte_end = first.byte_end;
                    let mut descending = None;
                    cursor += 1;
                    while cursor < order.len() {
                        let next = &line_glyphs[order[cursor]];
                        if next.display.is_empty() || next.style != first.style {
                            break;
                        }
                        let backward = next.end == start;
                        if (next.start != end && !backward)
                            || descending.is_some_and(|direction| direction != backward)
                        {
                            break;
                        }
                        descending = Some(backward);
                        display.push_str(next.display);
                        start = start.min(next.start);
                        end = end.max(next.end);
                        byte_start = byte_start.min(next.byte_start);
                        byte_end = byte_end.max(next.byte_end);
                        cursor += 1;
                    }
                    let width = form::approximate_width(&display) * first.style.size
                        + display.chars().filter(|ch| *ch == ' ').count() as f64 * spacing;
                    let mut glyph_layouts = Vec::new();
                    let mut glyph_x = x;
                    for &index in &order[group_start..cursor] {
                        let glyph = &line_glyphs[index];
                        let advance = glyph.advance(false)
                            + glyph.display.chars().filter(|ch| *ch == ' ').count() as f64
                                * spacing;
                        let top = baseline + glyph.style.size * 0.85;
                        let bottom = baseline - glyph.style.size * 0.35;
                        let left = [glyph_x, top, glyph_x, bottom];
                        let right = [glyph_x + advance, top, glyph_x + advance, bottom];
                        let (leading, trailing) = if levels[index].is_rtl() {
                            (right, left)
                        } else {
                            (left, right)
                        };
                        if let Some(layout) = self.glyph_layout(
                            glyph,
                            line_index,
                            [glyph_x, baseline],
                            Rect {
                                x: glyph_x,
                                y: bottom,
                                width: advance,
                                height: glyph.style.size * 1.2,
                            },
                            leading,
                            trailing,
                            bounds,
                        )? {
                            glyph_layouts.push(layout);
                        }
                        glyph_x += advance;
                    }
                    self.visual_text(display, None, first.style, [x, baseline], spacing, bounds)?;
                    self.push_run(
                        &mut fragments,
                        start,
                        end,
                        &block.text[byte_start..byte_end],
                        first.style,
                        Rect {
                            x,
                            y: baseline - first.style.size * 0.35,
                            width,
                            height: first.style.size * 1.2,
                        },
                        bounds,
                        glyph_layouts,
                        false,
                    )?;
                    x += width;
                }
            }
            self.commands.push(Command::Graphics("EMC\n".into()));
            progression += steps[line_index];
        }
        self.records.push(RecordLayout {
            id: block.id.clone(),
            bounds,
            text_bounds: None,
            text_color: None,
            fill: None,
            text_runs: Some(fragments),
            text_carets: Some(carets),
        });
        Ok(used)
    }

    fn lines(
        &mut self,
        lines: Vec<TextLine>,
        style: TextStyle<'spec>,
        frame: Rect,
        line_height: f64,
        first_indent: f64,
        align: PdfContentAlignment,
        top_offset: f64,
    ) -> Result<(), PdfError> {
        let mut y = frame.y + frame.height - top_offset - style.size * 0.85;
        for (index, line) in lines.into_iter().enumerate() {
            if y + style.size * 0.25 < frame.y {
                break;
            }
            let indent = if index == 0 { first_indent } else { 0.0 };
            let width = frame.width - indent;
            let measured = form::approximate_width(&line.logical) * style.size;
            // Text boxes never reach this path (they always use rich_block, which clamps
            // overflow for textAnchor). Paragraphs/lists keep the rich path's unclamped offset.
            let x = frame.x
                + indent
                + match align {
                    PdfContentAlignment::Center => (width - measured) / 2.0,
                    PdfContentAlignment::Right => width - measured,
                    _ => 0.0,
                };
            let spaces = line
                .logical
                .chars()
                .filter(|character| *character == ' ')
                .count();
            let spacing =
                if align == PdfContentAlignment::Justify && !line.final_line && spaces != 0 {
                    ((width - measured) / spaces as f64).max(0.0)
                } else {
                    0.0
                };
            self.text(line.logical, style, [x, y], spacing, frame)?;
            y -= line_height;
        }
        Ok(())
    }

    fn vertical_lines(
        &mut self,
        columns: &[TextLine],
        style: TextStyle<'spec>,
        frame: VerticalFrame,
        right_offset: f64,
    ) -> Result<(), PdfError> {
        let glyph_step = style.size * 1.2;
        let rect = frame.rect;
        for (index, column) in columns.iter().enumerate() {
            if column.logical.is_empty() {
                continue;
            }
            let x = rect.x + rect.width - right_offset - (index as f64 + 0.5) * frame.column_step;
            let indent = if index == 0 { frame.first_indent } else { 0.0 };
            let height = column.logical.chars().count() as f64 * glyph_step;
            let remaining = (rect.height - indent - height).max(0.0);
            let offset = match frame.alignment {
                PdfContentAlignment::Center => remaining / 2.0,
                PdfContentAlignment::Right => remaining,
                _ => 0.0,
            };
            let spaces = column
                .logical
                .chars()
                .filter(|character| *character == ' ')
                .count();
            let justify = if frame.alignment == PdfContentAlignment::Justify
                && !column.final_line
                && spaces != 0
            {
                remaining / spaces as f64
            } else {
                0.0
            };
            let mut y = rect.y + rect.height - indent - offset - style.size;
            let mut marked = String::new();
            content_objects::actual_text(&mut marked, &column.logical);
            self.commands.push(Command::Graphics(marked));
            for character in column.logical.chars() {
                let glyph = character.to_string();
                let glyph_width = form::approximate_width(&glyph) * style.size;
                self.text(glyph, style, [x - glyph_width / 2.0, y], 0.0, rect)?;
                y -= glyph_step + if character == ' ' { justify } else { 0.0 };
            }
            self.commands.push(Command::Graphics("EMC\n".into()));
        }
        Ok(())
    }

    fn blocks(
        &mut self,
        blocks: &'spec [PdfParagraphBlock],
        frame: Rect,
        list: Option<(PdfListPreset, usize)>,
    ) -> Result<(), PdfError> {
        if self.spec.direction == PdfContentDirection::Vertical {
            return self.vertical_blocks(blocks, frame, list);
        }
        let mut bottom = frame.y + frame.height;
        let mut counters = [0; 9];
        if let Some((_, start)) = list {
            counters[0] = start - 1;
        }
        for block in blocks {
            if bottom <= frame.y {
                break;
            }
            let style = self.font(match &block.text_runs {
                Some(runs) if !runs.is_empty() => runs[0].text_style.as_ref(),
                _ => block.text_style.as_ref(),
            });
            let defaults = PdfParagraphStyle::default();
            let paragraph = block.style.as_ref().unwrap_or(&defaults);
            let level = block.level.unwrap_or(0);
            let mut indent = paragraph.indent.unwrap_or(0.0) / self.unit;
            let first_indent = paragraph.first_line_indent.unwrap_or(0.0) / self.unit;
            let right = paragraph.right_indent.unwrap_or(0.0) / self.unit;
            let line_height = paragraph
                .line_height
                .map_or(style.size * 1.2, |height| height / self.unit);
            bottom -= paragraph.spacing_before.unwrap_or(0.0) / self.unit;
            if block.paragraph {
                counters[1..].fill(0);
            } else if let Some((preset, _)) = list {
                indent += f64::from(level as u8) * 18.0 / self.unit;
                let x = frame.x + indent;
                let y = bottom - style.size * 0.85;
                if let Some(mark) = next_marker(preset, &mut counters, level) {
                    indent += (form::approximate_width(&mark) + 0.6) * style.size;
                    self.text(mark, style, [x, y], 0.0, frame)?;
                } else {
                    self.commands
                        .push(Command::Graphics(vector_marker(preset, x, y, style)));
                    indent += style.size * 1.2;
                }
            }
            let content = Rect {
                x: frame.x + indent,
                width: frame.width - indent - right,
                height: bottom - frame.y,
                ..frame
            };
            if content.width > 0.0 && content.height > 0.0 {
                if block.text_runs.is_some() || self.spec.kind == PdfContentObjectKind::Text {
                    bottom -= self.rich_block(
                        block,
                        content,
                        first_indent,
                        paragraph.align.unwrap_or(self.spec.alignment),
                        paragraph.line_height.map(|height| height / self.unit),
                        false,
                    )?;
                    bottom -= paragraph.spacing_after.unwrap_or(0.0) / self.unit;
                    continue;
                }
                let lines = content_objects::text_lines_with_indent(
                    &block.text,
                    self.spec.wrap,
                    content.width,
                    style.size,
                    first_indent,
                );
                let used = lines.len() as f64 * line_height;
                let height = used.max(line_height).min(content.height);
                self.records.push(RecordLayout {
                    id: block.id.clone(),
                    bounds: Rect {
                        y: content.y + content.height - height,
                        height,
                        ..content
                    },
                    text_bounds: None,
                    text_color: None,
                    fill: None,
                    text_runs: None,
                    text_carets: None,
                });
                self.lines(
                    lines,
                    style,
                    content,
                    line_height,
                    first_indent,
                    paragraph.align.unwrap_or(self.spec.alignment),
                    0.0,
                )?;
                bottom -= used;
            } else {
                bottom -= line_height;
            }
            bottom -= paragraph.spacing_after.unwrap_or(0.0) / self.unit;
        }
        Ok(())
    }

    fn vertical_blocks(
        &mut self,
        blocks: &'spec [PdfParagraphBlock],
        frame: Rect,
        list: Option<(PdfListPreset, usize)>,
    ) -> Result<(), PdfError> {
        let mut width = frame.width;
        let mut counters = [0; 9];
        if let Some((_, start)) = list {
            counters[0] = start - 1;
        }
        for block in blocks {
            let style = self.font(match &block.text_runs {
                Some(runs) if !runs.is_empty() => runs[0].text_style.as_ref(),
                _ => block.text_style.as_ref(),
            });
            let defaults = PdfParagraphStyle::default();
            let paragraph = block.style.as_ref().unwrap_or(&defaults);
            width -= paragraph.spacing_before.unwrap_or(0.0) / self.unit;
            if width <= 0.0 {
                break;
            }
            let level = block.level.unwrap_or(0);
            let mut top = paragraph.indent.unwrap_or(0.0) / self.unit;
            let bottom = paragraph.right_indent.unwrap_or(0.0) / self.unit;
            let column_step = paragraph
                .line_height
                .map_or(style.size * 1.2, |step| step / self.unit);
            if block.paragraph {
                counters[1..].fill(0);
            } else if let Some((preset, _)) = list {
                top += level as f64 * 18.0 / self.unit;
                let prefix = Rect {
                    width,
                    height: frame.height - top,
                    ..frame
                };
                if let Some(mark) = next_marker(preset, &mut counters, level) {
                    let marker = VerticalFrame {
                        rect: prefix,
                        column_step,
                        alignment: PdfContentAlignment::Left,
                        first_indent: 0.0,
                    };
                    let columns = marker.columns(&mark, false, style.size);
                    self.vertical_lines(&columns, style, marker, 0.0)?;
                    top += (mark.chars().count() as f64 + 0.5) * style.size * 1.2;
                } else {
                    let x = frame.x + width - column_step / 2.0 - style.size * 0.3;
                    let y = frame.y + prefix.height - style.size;
                    self.commands
                        .push(Command::Graphics(vector_marker(preset, x, y, style)));
                    top += style.size * 1.4;
                }
            }
            let vertical = VerticalFrame {
                rect: Rect {
                    y: frame.y + bottom,
                    height: frame.height - top - bottom,
                    width,
                    ..frame
                },
                column_step,
                first_indent: paragraph.first_line_indent.unwrap_or(0.0) / self.unit,
                alignment: paragraph.align.unwrap_or(self.spec.alignment),
            };
            let columns = vertical.columns(&block.text, self.spec.wrap, style.size);
            if block.text_runs.is_some() || self.spec.kind == PdfContentObjectKind::Text {
                width -= self.rich_block(
                    block,
                    vertical.rect,
                    vertical.first_indent,
                    vertical.alignment,
                    paragraph.line_height.map(|height| height / self.unit),
                    true,
                )? + paragraph.spacing_after.unwrap_or(0.0) / self.unit;
                continue;
            }
            let used = (columns.len().max(1) as f64 * column_step).min(vertical.rect.width);
            self.records.push(RecordLayout {
                id: block.id.clone(),
                bounds: Rect {
                    x: vertical.rect.x + vertical.rect.width - used,
                    width: used,
                    ..vertical.rect
                },
                text_bounds: None,
                text_color: None,
                fill: None,
                text_runs: None,
                text_carets: None,
            });
            self.vertical_lines(&columns, style, vertical, 0.0)?;
            width -= columns.len().max(1) as f64 * column_step
                + paragraph.spacing_after.unwrap_or(0.0) / self.unit;
        }
        Ok(())
    }

    fn cell_text(
        &mut self,
        cell: &'spec PdfTableCell,
        rect: Rect,
        fill: [f64; 3],
        ink: [f64; 3],
        local: CellStyle<'spec>,
    ) -> Result<(), PdfError> {
        let mut style = self.font(None);
        style.font.name = local.font_family.unwrap_or(style.font.name);
        style.font.bold = local.bold.unwrap_or(style.font.bold);
        style.font.italic = local.italic.unwrap_or(style.font.italic);
        style.size = local.font_size.map_or(style.size, |size| size / self.unit);
        style.underline = local.underline.unwrap_or(style.underline);
        style.strikeout = local.strikeout.unwrap_or(style.strikeout);
        style.color = local.font_color.unwrap_or(ink);
        let mut record = RecordLayout {
            id: cell.id.clone(),
            bounds: rect,
            text_bounds: None,
            text_color: Some(style.color),
            text_runs: None,
            text_carets: None,
            fill: Some(fill),
        };
        let padding = local.padding
            .unwrap_or(PdfTableCellPadding {
                top: 3.0,
                right: 3.0,
                bottom: 3.0,
                left: 3.0,
            });
        let content = rect.inset([
            padding.top / self.unit,
            padding.right / self.unit,
            padding.bottom / self.unit,
            padding.left / self.unit,
        ]);
        if content.width <= 0.0 || content.height <= 0.0 {
            self.records.push(record);
            return Ok(());
        }
        let alignment = local.horizontal_alignment
            .unwrap_or(self.spec.alignment);
        let vertical_align = local.vertical_align.unwrap_or_default();
        let line_height = style.size * 1.2;
        if self.spec.direction == PdfContentDirection::Vertical {
            let frame = VerticalFrame {
                rect: content,
                alignment,
                column_step: line_height,
                first_indent: 0.0,
            };
            let columns = frame.columns(&cell.text, self.spec.wrap, style.size);
            let used = (columns.len().max(1) as f64 * line_height).min(content.width);
            let offset = block_offset(
                vertical_align,
                rect.width,
                content.width,
                used,
                padding.right / self.unit,
            );
            record.text_bounds = Some(Rect {
                x: content.x + content.width - offset - used,
                width: used,
                ..content
            });
            self.records.push(record);
            return self.vertical_lines(&columns, style, frame, offset);
        }
        let lines = content_objects::text_lines_with_indent(
            &cell.text,
            self.spec.wrap,
            content.width,
            style.size,
            0.0,
        );
        let used = (lines.len().max(1) as f64 * line_height).min(content.height);
        let offset = block_offset(
            vertical_align,
            rect.height,
            content.height,
            used,
            padding.top / self.unit,
        );
        record.text_bounds = Some(Rect {
            y: content.y + content.height - offset - used,
            height: used,
            ..content
        });
        self.records.push(record);
        self.lines(lines, style, content, line_height, 0.0, alignment, offset)
    }
}

fn block_offset(
    alignment: PdfTableVerticalAlign,
    extent: f64,
    content_extent: f64,
    used: f64,
    start_padding: f64,
) -> f64 {
    let remaining = (content_extent - used).max(0.0);
    match alignment {
        PdfTableVerticalAlign::Top => 0.0,
        // Match document cell alignment: center in the whole cell, then respect its margins.
        PdfTableVerticalAlign::Middle => {
            ((extent - used) / 2.0 - start_padding).clamp(0.0, remaining)
        }
        PdfTableVerticalAlign::Bottom => remaining,
    }
}

fn next_marker(preset: PdfListPreset, counters: &mut [usize; 9], level: usize) -> Option<String> {
    counters[level] += 1;
    counters[level + 1..].fill(0);
    preset
        .ordered()
        .then(|| ordinal_label(preset, &counters[..=level]))
}

fn alpha(mut ordinal: usize) -> String {
    let mut output = Vec::new();
    while ordinal != 0 {
        ordinal -= 1;
        output.push(char::from(b'a' + (ordinal % 26) as u8));
        ordinal /= 26;
    }
    output.into_iter().rev().collect()
}

fn ordinal_label(preset: PdfListPreset, counters: &[usize]) -> String {
    let value = *counters.last().unwrap_or(&1);
    match preset {
        PdfListPreset::OrderedDecimalParen => format!("{value})"),
        PdfListPreset::OrderedMultilevel => format!(
            "{}.",
            counters
                .iter()
                .map(ToString::to_string)
                .collect::<Vec<_>>()
                .join(".")
        ),
        PdfListPreset::OrderedAlpha => format!("{}.", alpha(value)),
        PdfListPreset::OrderedNumberAlpha if counters.len() % 2 == 0 => {
            format!("{}.", alpha(value))
        }
        PdfListPreset::OrderedDecimalZero => format!("{value:02}."),
        _ => format!("{value}."),
    }
}

fn vector_marker(preset: PdfListPreset, x: f64, y: f64, style: TextStyle<'_>) -> String {
    let mut output = String::from("q\n");
    content_objects::paint_color(&mut output, style.color, false);
    content_objects::paint_color(&mut output, style.color, true);
    let radius = style.size * 0.15;
    let cx = x + radius * 2.0;
    let cy = y + style.size * 0.3;
    let left = cx - radius;
    let right = cx + radius;
    let top = cy + radius;
    let bottom = cy - radius;
    match preset {
        PdfListPreset::UnorderedSquare => writeln!(output, "{left:.6} {bottom:.6} {:.6} {:.6} re f", radius * 2.0, radius * 2.0),
        PdfListPreset::UnorderedDiamond => writeln!(output, "{left:.6} {cy:.6} m {cx:.6} {top:.6} l {right:.6} {cy:.6} l {cx:.6} {bottom:.6} l h f"),
        PdfListPreset::UnorderedCheck => writeln!(output, "{:.6} w {left:.6} {cy:.6} m {cx:.6} {bottom:.6} l {right:.6} {top:.6} l S", radius / 2.0),
        PdfListPreset::UnorderedArrow => writeln!(output, "{:.6} w {left:.6} {cy:.6} m {right:.6} {cy:.6} l {cx:.6} {top:.6} m {right:.6} {cy:.6} l {cx:.6} {bottom:.6} l S", radius / 2.0),
        _ => {
            let k = radius * 0.552_284_75;
            let command = if preset == PdfListPreset::UnorderedCircle { "S" } else { "f" };
            writeln!(output, "{:.6} w {right:.6} {cy:.6} m {right:.6} {:.6} {:.6} {top:.6} {cx:.6} {top:.6} c \
                {:.6} {top:.6} {left:.6} {:.6} {left:.6} {cy:.6} c {left:.6} {:.6} {:.6} {bottom:.6} {cx:.6} {bottom:.6} c \
                {:.6} {bottom:.6} {right:.6} {:.6} {right:.6} {cy:.6} c h {command}",
                radius / 2.0, cy + k, cx + k, cx - k, cy + k, cy - k, cx - k, cx + k, cy - k)
        }
    }.expect("writing a String cannot fail");
    output.push_str("Q\n");
    output
}

fn table_palette(
    theme: Option<&PdfTableTheme>,
    row: usize,
    col: usize,
    [rows, cols]: [usize; 2],
    inherited_ink: [f64; 3],
) -> ([f64; 3], [f64; 3]) {
    // An unaccented table keeps the object's text color. Colored presets supply
    // contrast colors; an explicit local font_color wins in cell_text.
    let options = theme.and_then(|theme| theme.options).unwrap_or_default();
    let edge = options.first_row && row == 0
        || options.first_col && col == 0
        || options.last_row && row + 1 == rows
        || options.last_col && col + 1 == cols;
    let stripe = options.band_row && row % 2 == 1 || options.band_col && col % 2 == 1;
    match (
        theme.and_then(|theme| theme.style_id.as_ref()).unwrap_or(&PdfTableThemeId::Plain),
        edge,
        stripe,
    ) {
        (PdfTableThemeId::Dark, true, _) => ([0.11, 0.2, 0.38], [1.0; 3]),
        (PdfTableThemeId::Medium, true, _) => ([0.17, 0.38, 0.72], [1.0; 3]),
        (PdfTableThemeId::Light, true, _) => ([0.75, 0.83, 0.95], [0.04, 0.12, 0.24]),
        (PdfTableThemeId::Dark, _, true) => ([0.24, 0.31, 0.44], [1.0; 3]),
        (PdfTableThemeId::Dark, _, _) => ([0.19, 0.25, 0.35], [1.0; 3]),
        (PdfTableThemeId::Medium, _, true) => ([0.83, 0.90, 0.98], [0.04, 0.12, 0.24]),
        (PdfTableThemeId::Medium, _, _) => ([0.92, 0.95, 0.99], [0.04, 0.12, 0.24]),
        (PdfTableThemeId::Light, _, true) => ([0.92, 0.95, 0.99], [0.04, 0.12, 0.24]),
        (PdfTableThemeId::Light, _, _) => ([0.97, 0.98, 1.0], [0.04, 0.12, 0.24]),
        (PdfTableThemeId::Plain, true, _) | (PdfTableThemeId::Plain, _, true) => {
            ([0.95; 3], inherited_ink)
        }
        _ => ([1.0; 3], inherited_ink),
    }
}

fn cell_background(output: &mut String, rect: Rect, fill: [f64; 3]) {
    let Rect {
        x,
        y,
        width,
        height,
    } = rect;
    content_objects::paint_color(output, fill, false);
    writeln!(output, "{x:.6} {y:.6} {width:.6} {height:.6} re f")
        .expect("writing a String cannot fail");
}

#[derive(Clone, Copy)]
enum Edge {
    Top,
    Right,
    Bottom,
    Left,
}

fn edge_style(cell: &CellStyle<'_>, edge: Edge) -> Option<PdfTableCellStroke> {
    let borders = cell.borders?;
    match edge {
        Edge::Top => borders.top,
        Edge::Right => borders.right,
        Edge::Bottom => borders.bottom,
        Edge::Left => borders.left,
    }
}

fn cell_boundary(
    output: &mut String,
    [x1, y1, x2, y2]: [f64; 4],
    unit: f64,
    cells: &[CellStyle<'_>],
    first: Option<(usize, Edge)>,
    second: Option<(usize, Edge)>,
    themed: bool,
) {
    if first.is_some() && first.map(|(index, _)| index) == second.map(|(index, _)| index) {
        return;
    }
    let before = first.and_then(|(index, edge)| edge_style(&cells[index], edge));
    let after = second.and_then(|(index, edge)| edge_style(&cells[index], edge));
    let stroke = match (before, after) {
        (Some(before), Some(after)) => {
            if after.width > before.width {
                after
            } else {
                before
            }
        }
        (Some(stroke), None) | (None, Some(stroke)) => stroke,
        (None, None) => PdfTableCellStroke {
            color: [0.69, 0.73, 0.80],
            width: if themed { 0.0 } else { 0.6 },
        },
    };
    if stroke.width == 0.0 {
        return;
    }
    content_objects::paint_color(output, stroke.color, true);
    writeln!(
        output,
        "{:.6} w {x1:.6} {y1:.6} m {x2:.6} {y2:.6} l S",
        stroke.width / unit
    )
    .expect("writing a String cannot fail");
}

fn table_boundaries(
    output: &mut String,
    cells: &[CellStyle<'_>],
    anchors: &[usize],
    rows: &[f64],
    columns: &[f64],
    unit: f64,
    themed: bool,
) {
    let row_count = rows.len() - 1;
    let column_count = columns.len() - 1;
    for (row, &y) in rows.iter().enumerate() {
        for (column, x) in columns.windows(2).enumerate() {
            let above = row
                .checked_sub(1)
                .map(|previous| (anchors[previous * column_count + column], Edge::Bottom));
            let below =
                (row < row_count).then(|| (anchors[row * column_count + column], Edge::Top));
            cell_boundary(output, [x[0], y, x[1], y], unit, cells, above, below, themed);
        }
    }
    for (column, &x) in columns.iter().enumerate() {
        for (row, y) in rows.windows(2).enumerate() {
            let left = column
                .checked_sub(1)
                .map(|previous| (anchors[row * column_count + previous], Edge::Right));
            let right =
                (column < column_count).then(|| (anchors[row * column_count + column], Edge::Left));
            cell_boundary(output, [x, y[0], x, y[1]], unit, cells, left, right, themed);
        }
    }
}

fn page_axis(sizes: &[f64], extent: f64) -> Vec<f64> {
    let total: f64 = sizes.iter().sum();
    let mut offsets = Vec::with_capacity(sizes.len() + 1);
    offsets.push(0.0);
    let mut current = 0.0;
    for size in sizes {
        current += size;
        offsets.push(current / total * extent);
    }
    offsets
}

fn table<'spec>(
    layout: &mut Layout<'spec>,
    body: &'spec PdfStructuredContent,
    frame: Rect,
) -> Result<(), PdfError> {
    let PdfStructuredContent::Table {
        row_count,
        column_count,
        row_sizes,
        column_sizes,
        cells,
        merges,
        default_cell_style,
        theme,
    } = body
    else {
        return Err(PdfError::Invalid("Expected a PDF table object"));
    };
    let rows: Vec<_> = page_axis(row_sizes, frame.height)
        .into_iter()
        .map(|offset| frame.y + frame.height - offset)
        .collect();
    let cols: Vec<_> = page_axis(column_sizes, frame.width)
        .into_iter()
        .map(|offset| frame.x + offset)
        .collect();
    let mut merge_indices = vec![None; cells.len()];
    for (index, range) in merges.iter().enumerate() {
        for row in range.top..=range.bottom {
            for column in range.left..=range.right {
                merge_indices[row * column_count + column] = Some(index);
            }
        }
    }
    let mut graphics = String::new();
    let mut texts = Vec::new();
    let mut anchors = Vec::with_capacity(cells.len());
    let custom = theme.as_ref().and_then(|theme| theme.snapshot.as_ref());
    let builtin = if custom.is_none() {
        theme.as_ref().and_then(|theme| theme.style_id.as_ref()).and_then(|id| table_theme::preset(id.as_str()))
    } else { None };
    let themed = custom.is_some() || builtin.is_some();
    let options = theme.as_ref().and_then(|theme| theme.options).unwrap_or_default();
    let cell_styles: Vec<_> = cells.iter().enumerate().map(|(index, cell)| table_theme::resolve(
        builtin.as_ref(), custom, options, [index / column_count, index % column_count], [*row_count, *column_count],
        default_cell_style.as_ref(), cell.style.as_ref(),
    )).collect();
    for (index, cell) in cells.iter().enumerate() {
        let row = index / column_count;
        let column = index % column_count;
        let range = merge_indices[index].map_or(
            PdfTableRange {
                top: row,
                left: column,
                bottom: row,
                right: column,
            },
            |merge| merges[merge],
        );
        anchors.push(range.top * column_count + range.left);
        if row != range.top || column != range.left {
            continue;
        }
        let rect = Rect {
            x: cols[column],
            y: rows[range.bottom + 1],
            width: cols[range.right + 1] - cols[column],
            height: rows[row] - rows[range.bottom + 1],
        };
        let (fill, ink) = table_palette(
            theme.as_ref(),
            row,
            column,
            [*row_count, *column_count],
            layout.spec.text_color,
        );
        let fill = cell_styles[index].fill.unwrap_or(fill);
        cell_background(&mut graphics, rect, fill);
        texts.push((cell, rect, fill, ink, cell_styles[index]));
    }
    table_boundaries(&mut graphics, &cell_styles, &anchors, &rows, &cols, layout.unit, themed);
    layout.commands.push(Command::Graphics(graphics));
    for (cell, rect, fill, ink, style) in texts {
        layout.cell_text(cell, rect, fill, ink, style)?;
    }
    Ok(())
}

/// One visible scalar's placement from the native writer, before object/page rotation.
#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct PdfContentTextGlyphLayout {
    /// Inclusive original UTF-16 offset.
    pub start: usize,
    /// Exclusive original UTF-16 offset; never splits a surrogate pair.
    pub end: usize,
    /// Zero-based line, or right-to-left column for vertical text, within this record.
    pub line: usize,
    /// Original scalar, or four spaces for a tab.
    pub display_text: String,
    /// Normalized baseline origin; may extend beyond the visible bounds.
    pub origin: [f64; 2],
    /// Clipped visible rectangle in normalized authored coordinates.
    pub bounds: [f64; 4],
    /// Normalized caret segment before the scalar in logical source order.
    pub leading: [f64; 4],
    /// Normalized caret segment after the scalar in logical source order.
    pub trailing: [f64; 4],
}

/// Empty-line or invisible-character caret placement from the native writer.
#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct PdfContentTextCaretLayout {
    /// Original UTF-16 boundary; an empty record has offset zero.
    pub offset: usize,
    /// Zero-based native line or column in this record.
    pub line: usize,
    /// Normalized caret segment, not a positive-area rectangle.
    pub bounds: [f64; 4],
}

/// A visible fragment of one durable UTF-16 text run, using the native writer's geometry.
#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct PdfContentTextRunLayout {
    /// Inclusive source UTF-16 offset.
    pub start: usize,
    /// Exclusive source UTF-16 offset.
    pub end: usize,
    /// Unmodified source substring, including original tabs.
    pub text: String,
    /// Visible normalized rectangle in the unrotated authored object frame.
    pub bounds: [f64; 4],
    /// Resolved family used by the native font plan.
    pub font_name: String,
    /// Resolved physical size in points.
    pub font_size: f64,
    /// Resolved font weight.
    pub bold: bool,
    /// Resolved italic style.
    pub italic: bool,
    /// Whether this fragment is underlined.
    pub underline: bool,
    /// Whether this fragment is struck through.
    pub strikeout: bool,
    /// Resolved RGB ink.
    pub text_color: [f64; 3],
    /// Per-scalar geometry from the same commands as native PDF writing.
    pub glyphs: Vec<PdfContentTextGlyphLayout>,
}

/// An editable record's rectangle in the unrotated, authored object frame.
#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct PdfContentRecordLayout {
    pub id: String,
    /// Complete hit region, normalized to the object's unrotated authored frame.
    pub bounds: [f64; 4],
    /// Text input region in the same normalized authored frame, including cell padding and
    /// block alignment. Omitted when the padding leaves no drawable text area.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub text_bounds: Option<[f64; 4]>,
    /// Final text color after applying the table theme and local cell overrides.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub text_color: Option<[f64; 3]>,
    /// Final cell background after applying the table theme and local overrides.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub fill: Option<[f64; 3]>,
    /// Visible fragments, present only for records with explicit durable runs.
    /// Bidirectional fragments are emitted in visual order; source intervals never overlap.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub text_runs: Option<Vec<PdfContentTextRunLayout>>,
    /// Supplemental native caret segments for empty lines and invisible controls.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub text_carets: Option<Vec<PdfContentTextCaretLayout>>,
}

fn normalized_segment([x1, y1, x2, y2]: [f64; 4], width: f64, height: f64) -> [f64; 4] {
    [
        x1 / width,
        (height - y1) / height,
        x2 / width,
        (height - y2) / height,
    ]
}

fn normalized_bounds(rect: Rect, width: f64, height: f64) -> Option<[f64; 4]> {
    let bounds = [
        (rect.x / width).clamp(0.0, 1.0),
        ((height - rect.y - rect.height) / height).clamp(0.0, 1.0),
        ((rect.x + rect.width) / width).clamp(0.0, 1.0),
        ((height - rect.y) / height).clamp(0.0, 1.0),
    ];
    (bounds[0] < bounds[2] && bounds[1] < bounds[3]).then_some(bounds)
}

/// Uses the native writer's layout for Canvas input and hit testing.
/// `width` and `height` are physical points in the object's authored orientation.
pub fn layout_content_records(
    spec: &PdfContentObjectSpec,
    width: f64,
    height: f64,
) -> Result<Vec<PdfContentRecordLayout>, PdfError> {
    if ![width, height]
        .iter()
        .all(|size| size.is_finite() && *size > 0.0 && *size <= 14_400.0)
    {
        return Err(PdfError::Invalid("Invalid PDF content layout dimensions"));
    }
    let mut budget = 2 * 1024 * 1024;
    content_objects::validate(spec, &mut budget)?;
    let Some(body) = &spec.body else {
        return Ok(Vec::new());
    };
    let mut layout = Layout {
        spec,
        unit: 1.0,
        commands: Vec::new(),
        texts_by_font: BTreeMap::new(),
        lines: 0,
        budget: LayoutBudget::default(),
        records: Vec::new(),
    };
    let frame = Rect {
        x: 0.0,
        y: 0.0,
        width,
        height,
    };
    layout_body(&mut layout, body, frame)?;
    Ok(layout
        .records
        .into_iter()
        .filter_map(|record| {
            normalized_bounds(record.bounds, width, height).map(|bounds| PdfContentRecordLayout {
                id: record.id,
                bounds,
                text_bounds: record
                    .text_bounds
                    .and_then(|rect| normalized_bounds(rect, width, height)),
                text_color: record.text_color,
                fill: record.fill,
                text_runs: record.text_runs.map(|runs| {
                    runs.into_iter()
                        .filter_map(|run| {
                            normalized_bounds(run.bounds, width, height).map(|bounds| {
                                PdfContentTextRunLayout {
                                    start: run.start,
                                    end: run.end,
                                    text: run.text,
                                    bounds,
                                    font_name: run.font_name,
                                    font_size: run.font_size,
                                    bold: run.bold,
                                    italic: run.italic,
                                    underline: run.underline,
                                    strikeout: run.strikeout,
                                    text_color: run.text_color,
                                    glyphs: run
                                        .glyphs
                                        .into_iter()
                                        .filter_map(|glyph| {
                                            normalized_bounds(glyph.bounds, width, height).map(
                                                |bounds| PdfContentTextGlyphLayout {
                                                    start: glyph.start,
                                                    end: glyph.end,
                                                    line: glyph.line,
                                                    display_text: glyph.display_text,
                                                    origin: [
                                                        glyph.origin[0] / width,
                                                        (height - glyph.origin[1]) / height,
                                                    ],
                                                    bounds,
                                                    leading: normalized_segment(
                                                        glyph.leading,
                                                        width,
                                                        height,
                                                    ),
                                                    trailing: normalized_segment(
                                                        glyph.trailing,
                                                        width,
                                                        height,
                                                    ),
                                                },
                                            )
                                        })
                                        .collect(),
                                }
                            })
                        })
                        .collect()
                }),
                text_carets: record.text_carets.map(|carets| {
                    carets
                        .into_iter()
                        .map(|caret| PdfContentTextCaretLayout {
                            bounds: normalized_segment(caret.bounds, width, height),
                            ..caret
                        })
                        .collect()
                }),
            })
        })
        .collect())
}

fn layout_body<'spec>(
    layout: &mut Layout<'spec>,
    body: &'spec PdfStructuredContent,
    frame: Rect,
) -> Result<(), PdfError> {
    let padding = (3.0 / layout.unit).min(frame.width.min(frame.height) / 4.0);
    match body {
        PdfStructuredContent::Paragraph { blocks } => {
            layout.blocks(blocks, frame.inset([padding; 4]), None)
        }
        PdfStructuredContent::List {
            items,
            preset,
            start_number,
            ..
        } => layout.blocks(
            items,
            frame.inset([padding; 4]),
            Some((*preset, *start_number)),
        ),
        PdfStructuredContent::Table { .. } => table(layout, body, frame),
    }
}

pub(super) fn paint(
    document: &Document,
    page: ObjectId,
    spec: &PdfContentObjectSpec,
    placement: &ObjectPlacement,
    body: &PdfStructuredContent,
    output: &mut String,
    copy_budget: &mut usize,
) -> Result<Dictionary, PdfError> {
    let mut layout = Layout {
        spec,
        unit: placement.user_unit,
        commands: Vec::new(),
        texts_by_font: BTreeMap::new(),
        lines: 0,
        budget: LayoutBudget::default(),
        records: Vec::new(),
    };
    let frame = Rect {
        x: 0.0,
        y: 0.0,
        width: placement.width,
        height: placement.height,
    };
    layout_body(&mut layout, body, frame)?;
    let mut plans = BTreeMap::new();
    for (index, (style, texts)) in layout.texts_by_font.into_iter().enumerate() {
        plans.insert(
            style,
            (
                format!("OF{index}"),
                content_objects::choose_font(document, page, style, &texts, copy_budget)?,
            ),
        );
    }
    for command in layout.commands {
        match command {
            Command::Graphics(value) => output.push_str(&value),
            Command::Text(line) => {
                let Some((key, font)) = plans.get(&line.style.font) else {
                    return Err(PdfError::Invalid("Missing PDF structured font"));
                };
                line.clip.clip(output);
                content_objects::paint_color(output, line.style.color, false);
                content_objects::paint_color(output, line.style.color, true);
                if let Some(original) = &line.original {
                    content_objects::actual_text(output, original);
                }
                let [x, y] = line.position;
                content_objects::show_text(
                    output,
                    &font.encoded[line.encoding_index],
                    x,
                    y,
                    line.style.size,
                    font,
                    key,
                    line.word_spacing,
                );
                if line.original.is_some() {
                    output.push_str("EMC\n");
                }
                content_objects::decorate_text(
                    output,
                    [x, y],
                    line.style.size,
                    line.width,
                    spec.direction,
                    line.style.underline,
                    line.style.strikeout,
                );
                output.push_str("Q\n");
            }
        }
        if output.len() > MAX_OUTPUT_BYTES {
            return Err(PdfError::Limit);
        }
    }
    let mut fonts = Dictionary::new();
    for (_, (key, plan)) in plans {
        plan.install(&key, &mut fonts);
    }
    Ok(fonts)
}

/// Adapt a legacy compact text box to the same layout used for run-backed boxes.
/// The temporary owned story costs one text copy, charged before allocation.
pub(super) fn paint_text_box(
    document: &Document,
    page: ObjectId,
    spec: &PdfContentObjectSpec,
    placement: &ObjectPlacement,
    output: &mut String,
    copy_budget: &mut usize,
) -> Result<Dictionary, PdfError> {
    *copy_budget = copy_budget
        .checked_sub(spec.text.len() + "text".len())
        .ok_or(PdfError::Limit)?;
    let body = PdfStructuredContent::Paragraph {
        blocks: vec![PdfParagraphBlock {
            id: "text".into(),
            text: spec.text.clone(),
            style: None,
            text_style: None,
            text_runs: None,
            level: None,
            paragraph: false,
        }],
    };
    paint(document, page, spec, placement, &body, output, copy_budget)
}

#[cfg(test)]
mod record_tests {
    use super::layout_content_records;
    use super::{Command, Layout, LayoutBudget, Rect};
    use crate::content::content_objects::PdfContentObjectSpec;
    use serde_json::{Value, json};
    use std::collections::BTreeMap;

    fn object(body: Value, direction: &str) -> PdfContentObjectSpec {
        serde_json::from_value(json!({
            "id": "record-fixture", "kind": body["kind"], "bounds": [0.1, 0.1, 0.8, 0.8],
            "angle": 0.0, "fill": null, "stroke": null, "lineWidth": 1.0, "text": "",
            "fontName": "Helvetica", "fontSize": 12.0, "bold": false, "italic": false,
            "textColor": [0.0, 0.0, 0.0], "alignment": "left", "wrap": true,
            "direction": direction, "body": body
        }))
        .expect("valid native record geometry fixture")
    }

    #[test]
    fn native_scalar_geometry_preserves_utf16_tabs_rtl_edges_and_wrapped_line_identity() {
        let text = "A😀\tאב\n\nZ";
        let utf16: Vec<u16> = text.encode_utf16().collect();
        for direction in ["ltr", "rtl", "vertical"] {
            let spec = object(
                json!({"kind":"paragraph","blocks":[{
                    "id":"mixed","text":text,"textRuns":[
                        {"start":0,"end":1,"textStyle":{"fontSize":12}},
                        {"start":1,"end":4,"textStyle":{"fontSize":24}},
                        {"start":4,"end":9,"textStyle":{"fontSize":18}}
                    ]
                }]}),
                direction,
            );
            let records =
                layout_content_records(&spec, 360.0, 360.0).expect("native scalar geometry");
            let record = &records[0];
            let runs = record.text_runs.as_ref().expect("explicit runs");
            let glyphs: Vec<_> = runs.iter().flat_map(|run| &run.glyphs).collect();
            assert_eq!(
                glyphs.len(),
                6,
                "hard line separators have caret-only geometry"
            );
            for glyph in &glyphs {
                let original = String::from_utf16(&utf16[glyph.start..glyph.end])
                    .expect("whole source scalar");
                assert_eq!(
                    glyph.display_text,
                    if original == "\t" { "    " } else { &original }
                );
                assert!(
                    glyph.bounds[0] < glyph.bounds[2] && glyph.bounds[1] < glyph.bounds[3],
                    "visible glyph rectangles have area"
                );
                assert!(
                    glyph
                        .origin
                        .iter()
                        .chain(&glyph.leading)
                        .chain(&glyph.trailing)
                        .all(|value| value.is_finite()),
                    "native coordinates stay finite"
                );
                if direction == "vertical" {
                    assert_eq!(glyph.leading[1], glyph.leading[3]);
                    assert!(
                        glyph.leading[1] < glyph.trailing[1],
                        "vertical logical advance runs down the column"
                    );
                } else {
                    assert_eq!(glyph.leading[0], glyph.leading[2]);
                    if original == "א" || original == "ב" {
                        assert!(
                            glyph.leading[0] > glyph.trailing[0],
                            "RTL source leading edge is the visual right edge"
                        );
                    }
                }
            }
            let emoji = glyphs
                .iter()
                .find(|glyph| glyph.display_text == "😀")
                .expect("emoji glyph");
            assert_eq!(
                (emoji.start, emoji.end),
                (1, 3),
                "caret offsets never split the surrogate pair"
            );
            assert_eq!(
                glyphs
                    .iter()
                    .find(|glyph| glyph.display_text == "Z")
                    .expect("last glyph")
                    .line,
                2
            );
            assert!(
                record
                    .text_carets
                    .as_ref()
                    .expect("empty line carets")
                    .iter()
                    .any(|caret| caret.offset == 7 && caret.line == 1),
                "the intermediate blank line retains its UTF-16 boundary"
            );
        }
    }

    #[test]
    fn empty_records_and_bidi_controls_have_native_carets_without_empty_glyphs() {
        for direction in ["ltr", "vertical"] {
            let spec = object(
                json!({"kind":"paragraph","blocks":[
                    {"id":"empty","text":"","textRuns":[]},
                    {"id":"controls","text":"A\u{200e}B","textRuns":[{"start":0,"end":3}]}
                ]}),
                direction,
            );
            let records =
                layout_content_records(&spec, 240.0, 240.0).expect("native caret-only geometry");
            let empty = &records[0];
            assert!(
                empty
                    .text_runs
                    .as_ref()
                    .expect("empty explicit runs")
                    .is_empty()
            );
            let carets = empty.text_carets.as_ref().expect("empty record caret");
            assert_eq!(carets.len(), 1);
            assert_eq!((carets[0].offset, carets[0].line), (0, 0));
            let controls = &records[1];
            assert_eq!(
                controls
                    .text_runs
                    .as_ref()
                    .expect("visible fragments")
                    .iter()
                    .map(|run| run.glyphs.len())
                    .sum::<usize>(),
                2
            );
            let carets = controls
                .text_carets
                .as_ref()
                .expect("invisible source boundaries");
            assert!(
                carets.iter().any(|caret| caret.offset == 1)
                    && carets.iter().any(|caret| caret.offset == 2),
                "both source boundaries of the bidi control remain addressable"
            );
        }
    }

    #[test]
    fn native_caret_budget_rejects_before_retaining_another_segment() {
        let spec = object(json!({"kind":"paragraph","blocks":[]}), "ltr");
        let mut layout = Layout {
            spec: &spec,
            unit: 1.0,
            commands: Vec::new(),
            texts_by_font: BTreeMap::new(),
            lines: 0,
            budget: LayoutBudget {
                carets: super::MAX_LAYOUT_CARETS,
                ..LayoutBudget::default()
            },
            records: Vec::new(),
        };
        let mut carets = Vec::new();
        assert!(
            layout
                .push_caret(&mut carets, 0, 0, [0.0, 1.0, 0.0, 0.0])
                .is_err(),
            "caret count is enforced before allocation"
        );
        assert!(carets.is_empty(), "failed caret publication is atomic");
        assert_eq!(
            layout.budget.bytes, 0,
            "failed count reservation does not charge retained bytes"
        );
    }

    #[test]
    fn fragment_budgets_reject_before_an_extra_record_or_global_fragment_is_published() {
        let spec = object(json!({"kind":"paragraph","blocks":[]}), "ltr");
        let mut layout = Layout {
            spec: &spec,
            unit: 1.0,
            commands: Vec::new(),
            texts_by_font: BTreeMap::new(),
            lines: 0,
            budget: LayoutBudget::default(),
            records: Vec::new(),
        };
        let style = layout.font(None);
        let bounds = Rect {
            x: 0.0,
            y: 0.0,
            width: 1.0,
            height: 1.0,
        };
        for _ in 0..4 {
            let mut fragments = Vec::new();
            for index in 0..super::MAX_RECORD_FRAGMENTS {
                layout
                    .push_run(
                        &mut fragments,
                        index,
                        index + 1,
                        "x",
                        style,
                        bounds,
                        bounds,
                        Vec::new(),
                        false,
                    )
                    .expect("fragment within both protocol caps");
            }
            let bytes = layout.budget.bytes;
            assert!(
                layout
                    .push_run(
                        &mut fragments,
                        16_384,
                        16_385,
                        "x",
                        style,
                        bounds,
                        bounds,
                        Vec::new(),
                        false
                    )
                    .is_err()
            );
            assert_eq!(fragments.len(), super::MAX_RECORD_FRAGMENTS);
            assert_eq!(
                layout.budget.bytes, bytes,
                "record cap rejects before allocating another fragment"
            );
        }
        assert_eq!(layout.budget.fragments, super::MAX_LAYOUT_FRAGMENTS);
        let mut fifth_record = Vec::new();
        assert!(
            layout
                .push_run(
                    &mut fifth_record,
                    0,
                    1,
                    "x",
                    style,
                    bounds,
                    bounds,
                    Vec::new(),
                    false
                )
                .is_err()
        );
        assert!(fifth_record.is_empty());
    }

    #[test]
    fn dense_mixed_layout_stops_at_the_record_fragment_protocol_limit() {
        let text = "A\n".repeat(super::MAX_RECORD_FRAGMENTS + 1);
        let spec = object(
            json!({"kind":"paragraph","blocks":[{
                "id":"dense","text":text,"style":{"lineHeight":0.001},
                "textRuns":[{"start":0,"end":text.len(),"textStyle":{"fontSize":1}}]
            }]}),
            "ltr",
        );
        assert!(
            layout_content_records(&spec, 240.0, 240.0).is_err(),
            "the complete layout fails instead of publishing an oversized fragment array"
        );
    }

    #[test]
    fn empty_lines_use_their_run_size_and_inherited_tail_uses_object_defaults() {
        for direction in ["ltr", "vertical"] {
            let spec = object(
                json!({"kind":"paragraph","blocks":[{
                    "id":"blank","text":"\n\nA\n","textStyle":{"fontSize":9},
                    "textRuns":[{"start":0,"end":1,"textStyle":{"fontSize":24}},
                        {"start":1,"end":2,"textStyle":{"fontSize":18}}, {"start":2,"end":4}]
                }]}),
                direction,
            );
            let records = layout_content_records(&spec, 240.0, 240.0).expect("empty rich lines");
            let record = &records[0];
            let axis = usize::from(direction != "vertical");
            assert!(
                ((record.bounds[axis + 2] - record.bounds[axis]) * 240.0
                    - (24.0 + 18.0 + 12.0 + 12.0) * 1.2)
                    .abs()
                    < 1e-8
            );
            let runs = record.text_runs.as_ref().expect("visible run");
            assert_eq!(runs.len(), 1);
            assert_eq!((runs[0].start, runs[0].end), (2, 3));
            assert_eq!(
                runs[0].font_size, 12.0,
                "unstyled run ignores the stale record size"
            );
        }
    }

    #[test]
    fn bidi_fragments_coalesce_visual_glyphs_but_publish_the_original_logical_slice() {
        let text = "אבג\u{2028}ABC\u{2029}דהו";
        let spec = object(
            json!({"kind":"paragraph","blocks":[{"id":"bidi","text":text,
            "textStyle":{"bold":true},"textRuns":[{"start":0,"end":text.encode_utf16().count(),"textStyle":{"bold":false}}]}]}),
            "rtl",
        );
        let records = layout_content_records(&spec, 240.0, 240.0)
            .expect("all Unicode paragraphs are laid out");
        let runs = records[0]
            .text_runs
            .as_ref()
            .expect("logical source fragments");
        assert_eq!(
            runs.iter().map(|run| run.text.as_str()).collect::<Vec<_>>(),
            vec!["אבג", "ABC", "דהו"]
        );
        assert_eq!(
            runs.iter()
                .map(|run| (run.start, run.end))
                .collect::<Vec<_>>(),
            vec![(0, 3), (4, 7), (8, 11)]
        );
        assert!(runs.iter().all(|run| !run.bold));
    }

    #[test]
    fn newline_font_and_string_budgets_are_bounded_before_output_is_built() {
        let text = "\n".repeat(super::MAX_RICH_GLYPHS);
        let spec = object(
            json!({"kind":"paragraph","blocks":[{"id":"lines","text":text,
            "textRuns":[{"start":0,"end":super::MAX_RICH_GLYPHS}]}]}),
            "ltr",
        );
        let records = layout_content_records(&spec, 240.0, 240.0)
            .expect("hidden newlines stay bounded and preserve content");
        assert!(
            records[0]
                .text_runs
                .as_ref()
                .expect("explicit blank runs")
                .is_empty()
        );
        let text = "A".repeat(super::MAX_LAYOUT_FONTS + 1);
        let runs: Vec<Value> = (0..text.len())
            .map(|index| {
                json!({"start":index,"end":index+1,
            "textStyle":{"fontFamily":format!("Font{index}"),"fontSize":1}})
            })
            .collect();
        let spec = object(
            json!({"kind":"paragraph","blocks":[{"id":"fonts","text":text,"textRuns":runs}]}),
            "ltr",
        );
        assert!(
            layout_content_records(&spec, 14_400.0, 240.0).is_err(),
            "the 257th font plan fails before painting"
        );
        let mut budget = LayoutBudget::default();
        budget
            .reserve(super::MAX_OUTPUT_BYTES)
            .expect("bounded accumulated payload");
        assert!(budget.reserve(1).is_err());
    }

    #[test]
    fn mixed_runs_drive_native_fonts_colors_decorations_and_visible_source_fragments() {
        let text = "AB אב\tC😀";
        for direction in ["ltr", "rtl", "vertical"] {
            let mut spec = object(
                json!({"kind":"paragraph","blocks":[{
                    "id":"mixed","text":text,"textStyle":{"fontSize":9,"bold":false},
                    "textRuns":[
                        {"start":0,"end":3,"textStyle":{"fontFamily":"Courier","fontSize":24,"bold":false,"italic":false,"underline":true}},
                        {"start":3,"end":6},
                        {"start":6,"end":9,"textStyle":{"fontFamily":"Times-Roman","fontSize":18,"strikeout":true,"fill":[0.2,0.3,0.4]}}
                    ]
                }]}),
                direction,
            );
            spec.bold = true;
            spec.italic = true;
            let mut layout = Layout {
                spec: &spec,
                unit: 1.0,
                commands: Vec::new(),
                texts_by_font: BTreeMap::new(),
                lines: 0,
                budget: LayoutBudget::default(),
                records: Vec::new(),
            };
            super::layout_body(
                &mut layout,
                spec.body.as_ref().expect("body"),
                Rect {
                    x: 0.0,
                    y: 0.0,
                    width: 360.0,
                    height: 360.0,
                },
            )
            .expect("native mixed layout");
            let mut fonts = BTreeMap::new();
            for command in &layout.commands {
                if let Command::Text(command) = command {
                    fonts.insert(command.style.font.name, command.style);
                }
            }
            let courier = fonts["Courier"];
            assert_eq!(courier.size, 24.0);
            assert!(!courier.font.bold && !courier.font.italic && courier.underline);
            let inherited = fonts["Helvetica"];
            assert_eq!(
                inherited.size, 12.0,
                "an unstyled run inherits the object, not the old paragraph style"
            );
            assert!(inherited.font.bold && inherited.font.italic);
            assert_eq!(fonts["Times-Roman"].color, [0.2, 0.3, 0.4]);
            assert!(fonts["Times-Roman"].strikeout);
            assert!(layout.commands.iter().any(|command| matches!(command, Command::Graphics(value) if value.contains("/ActualText"))));

            let records =
                layout_content_records(&spec, 360.0, 360.0).expect("shared native geometry");
            let record = &records[0];
            let runs = record
                .text_runs
                .as_ref()
                .expect("explicit runs have fragments");
            assert!(!runs.is_empty());
            let utf16 = text.encode_utf16().collect::<Vec<_>>();
            let mut intervals = Vec::new();
            for run in runs {
                assert_eq!(
                    run.text,
                    String::from_utf16(&utf16[run.start..run.end]).expect("whole scalars")
                );
                assert!(
                    run.bounds[0] >= record.bounds[0]
                        && run.bounds[1] >= record.bounds[1]
                        && run.bounds[2] <= record.bounds[2]
                        && run.bounds[3] <= record.bounds[3]
                );
                intervals.push((run.start, run.end));
                if run.start >= 6 {
                    assert!(run.strikeout);
                    assert_eq!(run.font_size, 18.0);
                } else if run.start >= 3 {
                    assert_eq!(run.font_name, "Helvetica");
                    assert!(run.bold);
                } else {
                    assert_eq!(run.font_name, "Courier");
                    assert!(!run.bold && run.underline);
                }
            }
            intervals.sort_unstable();
            assert!(
                intervals.windows(2).all(|pair| pair[0].1 <= pair[1].0),
                "visual ordering never duplicates source intervals"
            );
            assert_eq!(intervals.first().expect("first").0, 0);
            assert_eq!(intervals.last().expect("last").1, 9);
        }
    }

    #[test]
    fn mixed_run_wrap_and_clipping_preserve_original_utf16_offsets_through_crlf_and_tabs() {
        let text = "ab cd\r\n😀 ef\tgh";
        let length = text.encode_utf16().count();
        for direction in ["ltr", "vertical"] {
            let spec = object(
                json!({"kind":"paragraph","blocks":[{
                "id":"wrapped","text":text,"style":{"firstLineIndent":5,"spacingAfter":4},
                "textRuns":[{"start":0,"end":2,"textStyle":{"fontSize":24}},
                    {"start":2,"end":length,"textStyle":{"fontSize":12,"bold":true}}]
            }, {"id":"legacy","text":"Tail"}]}),
                direction,
            );
            let records = layout_content_records(&spec, 90.0, 120.0).expect("wrapped run geometry");
            let runs = records[0].text_runs.as_ref().expect("wrapped fragments");
            let utf16 = text.encode_utf16().collect::<Vec<_>>();
            for run in runs {
                assert_eq!(
                    run.text,
                    String::from_utf16(&utf16[run.start..run.end])
                        .expect("valid UTF16 source slice")
                );
                assert!(
                    !run.text.contains('\r') && !run.text.contains('\n'),
                    "newlines advance layout without a visible duplicate"
                );
            }
            assert!(
                runs.iter().any(|run| run.start >= 7),
                "text after CRLF retains source offsets"
            );
            assert!(
                records
                    .iter()
                    .filter(|record| record.id == "legacy")
                    .all(|record| record.text_runs.is_none())
            );
        }
    }

    #[test]
    fn paragraph_records_follow_native_spacing_and_keep_empty_input_targets() {
        let spec = object(
            json!({ "kind": "paragraph", "blocks": [
            { "id": "first", "text": "A", "style": { "spacingAfter": 5.0 } },
            { "id": "empty", "text": "" },
            { "id": "third", "text": "B", "textStyle": { "fontSize": 24.0 } }
        ] }),
            "ltr",
        );
        let records = layout_content_records(&spec, 200.0, 120.0).expect("native record layout");
        assert_eq!(records.len(), 3, "empty paragraphs remain editable");
        assert_eq!(records[1].id, "empty", "stable record identity");
        let gap = (records[1].bounds[1] - records[0].bounds[3]) * 120.0;
        assert!(
            (gap - 5.0).abs() < 1e-8,
            "native paragraph spacing must locate the input"
        );
        assert!(
            (records[2].bounds[3] - records[2].bounds[1])
                > (records[0].bounds[3] - records[0].bounds[1]),
            "font overrides affect record layout"
        );
        assert!(
            layout_content_records(&spec, f64::NAN, 120.0).is_err(),
            "reject invalid dimensions"
        );
    }

    #[test]
    fn merged_table_record_uses_all_tracks_and_omits_covered_identity() {
        let spec = object(
            json!({ "kind": "table", "rowCount": 2, "columnCount": 2,
                "rowSizes": [2.0, 1.0], "columnSizes": [1.0, 3.0],
                "cells": [{"id":"a","text":""}, {"id":"hidden","text":"Retained"},
                    {"id":"c","text":""}, {"id":"d","text":""}],
                "merges": [{"top":0,"left":0,"bottom":0,"right":1}]
            }),
            "ltr",
        );
        let records = layout_content_records(&spec, 240.0, 120.0).expect("table record layout");
        assert_eq!(
            records
                .iter()
                .map(|record| record.id.as_str())
                .collect::<Vec<_>>(),
            vec!["a", "c", "d"],
            "covered content stays stored but is not a separate input target"
        );
        assert_eq!(
            records[0].bounds,
            [0.0, 0.0, 1.0, 2.0 / 3.0],
            "merged width and weighted rows"
        );
        assert_eq!(
            records[1].bounds[2], 0.25,
            "weighted columns match the writer"
        );
    }

    #[test]
    fn vertical_records_follow_the_writers_right_to_left_columns() {
        let spec = object(
            json!({ "kind": "list", "listKind": "unordered", "preset": "unorderedDisc",
                "startNumber": 1, "items": [{"id":"a","text":"甲","level":0}, {"id":"b","text":"乙","level":0}]
            }),
            "vertical",
        );
        let records = layout_content_records(&spec, 180.0, 120.0).expect("vertical native records");
        assert_eq!(records.len(), 2, "both list records have geometry");
        assert!(
            records[1].bounds[2] <= records[0].bounds[0] + 1e-8,
            "next column moves left"
        );
        assert!(
            records[0].bounds[1] > 3.0 / 120.0,
            "list marker is outside text input"
        );
    }

    #[test]
    fn exited_list_paragraphs_have_no_marker_and_do_not_consume_an_ordinal() {
        for direction in ["ltr", "vertical"] {
            let spec = object(
                json!({ "kind": "list", "listKind": "ordered",
                    "preset": "orderedDecimalDot", "startNumber": 7, "items": [
                        {"id":"first","text":"A","level":0},
                        {"id":"plain","text":"Plain","level":0,"paragraph":true},
                        {"id":"last","text":"B","level":0}
                    ]
                }),
                direction,
            );
            let mut layout = Layout {
                spec: &spec,
                unit: 1.0,
                commands: Vec::new(),
                texts_by_font: BTreeMap::new(),
                lines: 0,
                budget: LayoutBudget::default(),
                records: Vec::new(),
            };
            super::layout_body(
                &mut layout,
                spec.body.as_ref().expect("list body"),
                Rect {
                    x: 0.0,
                    y: 0.0,
                    width: 240.0,
                    height: 240.0,
                },
            )
            .expect("native layout including ordinary paragraph");
            let mut displayed = String::new();
            for command in &layout.commands {
                if let Command::Text(line) = command {
                    displayed
                        .push_str(&layout.texts_by_font[&line.style.font][line.encoding_index]);
                }
            }
            assert_eq!(
                displayed, "7.APlain8.B",
                "plain paragraphs do not draw or increment a marker in {direction} layout"
            );
            let records = super::layout_content_records(&spec, 240.0, 240.0)
                .expect("record hit targets use the native writer layout");
            assert_eq!(records.len(), 3, "all mixed records remain editable");
            let axis = usize::from(direction == "vertical");
            assert!(
                (records[1].bounds[axis] - 3.0 / 240.0).abs() < 1e-8,
                "ordinary paragraph starts at the content edge"
            );
            assert!(
                records[0].bounds[axis] > records[1].bounds[axis],
                "only list items reserve marker space"
            );
        }
    }

    #[test]
    fn table_input_bounds_follow_native_padding_and_block_alignment_in_both_directions() {
        for direction in ["ltr", "vertical"] {
            for alignment in ["top", "middle", "bottom"] {
                for text in ["A", ""] {
                    let spec = object(
                        json!({ "kind":"table", "rowCount":1, "columnCount":1,
                            "rowSizes":[1], "columnSizes":[1], "merges":[], "cells":[{
                                "id":"cell", "text":text, "style":{
                                    "verticalAlign":alignment,
                                    "padding":{"top":12,"right":18,"bottom":6,"left":4}
                                }
                            }]
                        }),
                        direction,
                    );
                    let records = super::layout_content_records(&spec, 200.0, 100.0)
                        .expect("aligned table record");
                    let record = &records[0];
                    assert_eq!(record.bounds, [0.0, 0.0, 1.0, 1.0], "full-cell hit area");
                    let input = record.text_bounds.expect("empty cells keep an input line");
                    let expected = if direction == "ltr" {
                        let top = match alignment {
                            "top" => 12.0,
                            "middle" => 42.8,
                            _ => 79.6,
                        };
                        [
                            4.0 / 200.0,
                            top / 100.0,
                            182.0 / 200.0,
                            (top + 14.4) / 100.0,
                        ]
                    } else {
                        let left = match alignment {
                            "top" => 167.6,
                            "middle" => 92.8,
                            _ => 4.0,
                        };
                        [
                            left / 200.0,
                            12.0 / 100.0,
                            (left + 14.4) / 200.0,
                            94.0 / 100.0,
                        ]
                    };
                    for (actual, expected) in input.into_iter().zip(expected) {
                        assert!(
                            (actual - expected).abs() < 1e-8,
                            "{direction} {alignment} text={text:?}: {input:?}"
                        );
                    }
                    if !text.is_empty() {
                        let mut layout = Layout {
                            spec: &spec,
                            unit: 1.0,
                            commands: Vec::new(),
                            texts_by_font: BTreeMap::new(),
                            lines: 0,
                            budget: LayoutBudget::default(),
                            records: Vec::new(),
                        };
                        super::layout_body(
                            &mut layout,
                            spec.body.as_ref().expect("table body"),
                            Rect {
                                x: 0.0,
                                y: 0.0,
                                width: 200.0,
                                height: 100.0,
                            },
                        )
                        .expect("writer commands from the same table");
                        let first_text = layout
                            .commands
                            .iter()
                            .find_map(|command| match command {
                                Command::Text(line) => Some(line),
                                Command::Graphics(_) => None,
                            })
                            .expect("nonempty cell has native glyph commands");
                        if direction == "ltr" {
                            let baseline = 100.0 * (1.0 - input[1]) - 12.0 * 0.85;
                            assert!(
                                (first_text.position[1] - baseline).abs() < 1e-8,
                                "native horizontal glyph baseline is inside its reported input line"
                            );
                        } else {
                            let column_center = 200.0 * (input[0] + input[2]) / 2.0;
                            assert!(
                                (first_text.position[0] + first_text.width / 2.0 - column_center)
                                    .abs()
                                    < 1e-8,
                                "native vertical glyph center is inside its reported input column"
                            );
                        }
                    }
                }
            }
        }
    }

    #[test]
    fn merged_table_input_uses_resolved_theme_colors_and_preserves_local_overrides() {
        let spec = object(
            json!({ "kind":"table", "rowCount":2, "columnCount":2,
                "rowSizes":[1,1], "columnSizes":[1,1],
                "merges":[{"top":0,"left":0,"bottom":0,"right":1}],
                "theme":{"styleId":"dark","options":{"firstRow":true,"bandRow":true}},
                "cells":[
                    {"id":"heading","text":"Header"},
                    {"id":"covered","text":"Hidden"},
                    {"id":"stripe","text":"Stripe"},
                    {"id":"local","text":"Local","style":{"fill":[0.2,0.3,0.4],"fontColor":[0.9,0.8,0.7]}}
                ]
            }),
            "ltr",
        );
        let records = super::layout_content_records(&spec, 200.0, 100.0)
            .expect("theme colors and merged geometry");
        assert_eq!(
            records.len(),
            3,
            "covered cells are not duplicate editing targets"
        );
        assert_eq!(
            records[0].bounds,
            [0.0, 0.0, 1.0, 0.5],
            "merged cell hit region"
        );
        assert_eq!(
            records[0].fill,
            Some([0.11, 0.2, 0.38]),
            "dark header background"
        );
        assert_eq!(
            records[0].text_color,
            Some([1.0; 3]),
            "dark header contrast"
        );
        assert_eq!(
            records[1].fill,
            Some([0.24, 0.31, 0.44]),
            "alternating row background"
        );
        assert_eq!(records[2].fill, Some([0.2, 0.3, 0.4]), "local fill wins");
        assert_eq!(
            records[2].text_color,
            Some([0.9, 0.8, 0.7]),
            "local text color wins"
        );
        assert!(
            records.iter().all(|record| record.text_bounds.is_some()),
            "all visible merged and themed cells have native text bounds"
        );
    }

    #[test]
    fn excessive_cell_padding_preserves_hit_area_without_publishing_zero_size_input() {
        let spec = object(
            json!({ "kind":"table", "rowCount":1, "columnCount":1,
                "rowSizes":[1], "columnSizes":[1], "merges":[], "cells":[{
                    "id":"hidden","text":"Retained", "style":{
                        "padding":{"top":100,"right":100,"bottom":100,"left":100}
                    }
                }]
            }),
            "ltr",
        );
        let records = super::layout_content_records(&spec, 100.0, 100.0)
            .expect("non-drawable text retains cell geometry");
        assert_eq!(
            records.len(),
            1,
            "the cell remains available for properties"
        );
        assert!(
            records[0].text_bounds.is_none(),
            "no zero-area native text input"
        );
        assert_eq!(
            records[0].text_color,
            Some([0.0; 3]),
            "resolved appearance is present"
        );
    }

    #[test]
    fn plain_and_restored_table_themes_inherit_ink_without_losing_local_styles() {
        for direction in ["ltr", "vertical"] {
            for theme in [
                json!(null),
                json!({"styleId":"plain","options":{"firstRow":true,"bandRow":true}}),
                json!({"styleId":"light","options":{"firstRow":true,"bandRow":true}}),
                json!({"styleId":"medium","options":{"firstRow":true,"bandRow":true}}),
                json!({"styleId":"dark","options":{"firstRow":true,"bandRow":true}}),
            ] {
                let mut spec = object(
                    json!({"kind":"table","rowCount":2,"columnCount":2,
                    "rowSizes":[1,1],"columnSizes":[1,1],
                    "merges":[{"top":0,"left":0,"bottom":0,"right":1}],"theme":theme,
                    "cells":[
                        {"id":"heading","text":"Heading"},
                        {"id":"hidden","text":"Hidden","style":{"fontFamily":"Courier","fontSize":24,"bold":false}},
                        {"id":"body","text":"Body"},
                        {"id":"local","text":"Local","style":{"fontColor":[0.8,0.2,0.3],"fill":[0.9,0.8,0.7],"italic":false}}
                    ]}),
                    direction,
                );
                spec.text_color = [0.2, 0.4, 0.6];
                let records = super::layout_content_records(&spec, 240.0, 160.0)
                    .expect("merged themed layout");
                let style_id = theme["styleId"].as_str();
                let ink = match style_id {
                    Some("light") => [0.04, 0.12, 0.24],
                    Some("medium" | "dark") => [1.0; 3],
                    _ => spec.text_color,
                };
                assert_eq!(records.len(), 3, "covered cells remain hidden");
                assert_eq!(records[0].text_color, Some(ink));
                assert_eq!(records[2].text_color, Some([0.8, 0.2, 0.3]));
                assert_eq!(records[2].fill, Some([0.9, 0.8, 0.7]));
                if let Some(super::PdfStructuredContent::Table { theme, merges, .. }) =
                    spec.body.as_mut()
                {
                    *theme = None;
                    merges.clear();
                }
                let restored = super::layout_content_records(&spec, 240.0, 160.0)
                    .expect("restored theme and split cells");
                assert_eq!(restored.len(), 4);
                for record in &restored[..3] {
                    assert_eq!(record.text_color, Some(spec.text_color));
                    assert_eq!(record.fill, Some([1.0; 3]));
                }
                assert_eq!(restored[3].text_color, Some([0.8, 0.2, 0.3]));
                assert_eq!(restored[3].fill, Some([0.9, 0.8, 0.7]));
                let saved = serde_json::to_value(&spec.body).expect("durable cell styles");
                assert_eq!(saved["cells"][1]["style"]["fontFamily"], "Courier");
                assert_eq!(saved["cells"][1]["style"]["bold"], false);
                assert!(saved.get("theme").is_none());
            }
        }
    }

    #[test]
    fn each_table_theme_region_changes_only_its_selected_cells() {
        for style_id in ["plain", "light", "medium", "dark"] {
            let base: super::PdfTableTheme =
                serde_json::from_value(json!({"styleId":style_id})).expect("existing table theme");
            for (region, row, column) in [
                ("firstRow", 0, 2),
                ("firstCol", 2, 0),
                ("lastRow", 4, 2),
                ("lastCol", 2, 4),
                ("bandRow", 1, 2),
                ("bandCol", 2, 1),
            ] {
                let mut themed = json!({"styleId":style_id,"options":{}});
                themed["options"][region] = json!(true);
                let themed = serde_json::from_value(themed).expect("one selected region");
                let baseline = super::table_palette(Some(&base), row, column, [5, 5], [0.2; 3]);
                assert_ne!(
                    super::table_palette(Some(&themed), row, column, [5, 5], [0.2; 3]),
                    baseline
                );
                assert_eq!(
                    super::table_palette(Some(&themed), 2, 2, [5, 5], [0.2; 3]),
                    super::table_palette(Some(&base), 2, 2, [5, 5], [0.2; 3]),
                    "an unselected interior cell keeps its base appearance"
                );
            }
        }
    }

    #[test]
    fn cell_typography_drives_native_glyphs_decorations_and_input_line_size() {
        for direction in ["ltr", "vertical"] {
            let mut spec = object(
                json!({ "kind":"table", "rowCount":1, "columnCount":2,
                    "rowSizes":[1], "columnSizes":[1,1], "merges":[],
                    "cells":[
                        {"id":"local","text":"AB","style":{
                            "fontFamily":"Courier", "fontSize":24, "bold":false, "italic":false,
                            "underline":true,"strikeout":true,"fontColor":[0.2,0.3,0.4]
                        }},
                        {"id":"inherited","text":"AB"}
                    ]
                }),
                direction,
            );
            spec.bold = true;
            spec.italic = true;
            let mut layout = Layout {
                spec: &spec,
                unit: 1.0,
                commands: Vec::new(),
                texts_by_font: BTreeMap::new(),
                lines: 0,
                budget: LayoutBudget::default(),
                records: Vec::new(),
            };
            super::layout_body(
                &mut layout,
                spec.body.as_ref().expect("table body"),
                Rect {
                    x: 0.0,
                    y: 0.0,
                    width: 240.0,
                    height: 100.0,
                },
            )
            .expect("native local cell typography");
            let mut local_count = 0;
            let mut inherited_count = 0;
            for command in &layout.commands {
                let Command::Text(line) = command else {
                    continue;
                };
                if line.style.font.name == "Courier" {
                    local_count += 1;
                    assert_eq!(
                        line.style.size, 24.0,
                        "local size reaches native glyph commands"
                    );
                    assert!(
                        !line.style.font.bold && !line.style.font.italic,
                        "false overrides replace inherited true"
                    );
                    assert!(
                        line.style.underline && line.style.strikeout,
                        "writer paints both local decorations"
                    );
                    assert_eq!(
                        line.style.color,
                        [0.2, 0.3, 0.4],
                        "font color remains independent"
                    );
                } else {
                    inherited_count += 1;
                    assert_eq!(
                        line.style.font.name, "Helvetica",
                        "other cells inherit the object family"
                    );
                    assert_eq!(line.style.size, 12.0, "other cells inherit the object size");
                    assert!(
                        line.style.font.bold && line.style.font.italic,
                        "other cells retain object flags"
                    );
                    assert!(
                        !line.style.underline && !line.style.strikeout,
                        "decorations stay local"
                    );
                }
            }
            assert!(
                local_count > 0 && inherited_count > 0,
                "both cells produce native text commands"
            );
            let records = super::layout_content_records(&spec, 240.0, 100.0)
                .expect("input geometry derives from native typography");
            let local = records[0].text_bounds.expect("local input");
            let inherited = records[1].text_bounds.expect("inherited input");
            let axis = if direction == "vertical" { 0 } else { 1 };
            assert!(
                ((local[axis + 2] - local[axis]) - 2.0 * (inherited[axis + 2] - inherited[axis]))
                    .abs()
                    < 1e-8,
                "doubling font size doubles one native input line or column"
            );
        }
    }
}
