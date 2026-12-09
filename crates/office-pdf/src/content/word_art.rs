//! Editable WordArt uses the shared DrawingML envelope and native PDF glyphs.

use std::collections::BTreeMap;
use std::fmt::Write;
use std::ops::Range;
use std::sync::OnceLock;

use lopdf::{Dictionary, Document, Object, ObjectId, dictionary};
use serde::{Deserialize, Serialize};

use crate::content::content_objects::{
    self, FontPlan, ObjectPlacement, PdfContentAlignment, PdfContentDirection, PdfContentObjectSpec,
};
use crate::document::page_tree::PdfError;
use crate::forms::form;

pub(super) const MAX_STYLE_BYTES: usize = 4_096;
const MAX_OPERATORS_BYTES: usize = 16 * 1024 * 1024;
const WARP_DATA: &str =
    include_str!("../../../../packages/office-studio/src/features/pdf/pdf-word-art-geometry.json");

/// DrawingML envelope selected for an authored PDF WordArt object.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub enum PdfWordArtPreset {
    TextNoShape,
    TextArchUp,
    TextArchDown,
    TextWave1,
    TextChevron,
    TextChevronInverted,
    TextSlantUp,
    TextSlantDown,
}

/// Linear fill from the parent object's text color to the specified end color.
#[derive(Debug, Clone, Copy, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfWordArtGradient {
    pub end_color: [f64; 3],
    pub angle: f64,
}

/// Stroke along the real glyph outlines, measured in PDF points.
#[derive(Debug, Clone, Copy, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfWordArtOutline {
    pub color: [f64; 3],
    pub width: f64,
}

/// Offset vector text shadow. A positive angle turns clockwise in author view.
#[derive(Debug, Clone, Copy, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfWordArtShadow {
    pub color: [f64; 3],
    pub opacity: f64,
    pub distance: f64,
    pub angle: f64,
}

/// Soft outer glow approximated by translucent vector outline passes.
#[derive(Debug, Clone, Copy, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfWordArtGlow {
    pub color: [f64; 3],
    pub opacity: f64,
    pub radius: f64,
}

/// Durable appearance of a WordArt Text object. Its text and base font are
/// still owned by the ordinary authored PDF text model.
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(default, rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfWordArtStyle {
    pub preset: PdfWordArtPreset,
    pub strength: f64,
    pub opacity: f64,
    pub gradient: Option<PdfWordArtGradient>,
    pub outline: Option<PdfWordArtOutline>,
    pub shadow: Option<PdfWordArtShadow>,
    pub glow: Option<PdfWordArtGlow>,
}

impl Default for PdfWordArtStyle {
    fn default() -> Self {
        Self {
            preset: PdfWordArtPreset::TextArchUp,
            strength: 0.8,
            opacity: 1.0,
            gradient: None,
            outline: None,
            shadow: None,
            glow: None,
        }
    }
}

impl PdfWordArtStyle {
    pub(super) fn validate(&self) -> Result<(), PdfError> {
        let rgb = |color: [f64; 3]| color.iter().all(|value| (0.0..=1.0).contains(value));
        let alpha = |opacity: f64| (0.0..=1.0).contains(&opacity);
        if !alpha(self.strength)
            || !alpha(self.opacity)
            || self
                .gradient
                .is_some_and(|gradient| !rgb(gradient.end_color) || !gradient.angle.is_finite())
            || self
                .outline
                .is_some_and(|line| !rgb(line.color) || !(0.0..=72.0).contains(&line.width))
            || self.shadow.is_some_and(|shadow| {
                !rgb(shadow.color)
                    || !alpha(shadow.opacity)
                    || !(0.0..=144.0).contains(&shadow.distance)
                    || !shadow.angle.is_finite()
            })
            || self.glow.is_some_and(|glow| {
                !rgb(glow.color) || !alpha(glow.opacity) || !(0.0..=72.0).contains(&glow.radius)
            })
        {
            return Err(PdfError::Invalid("Invalid PDF WordArt appearance"));
        }
        Ok(())
    }
}

#[derive(Deserialize)]
struct WarpPresets {
    samples: BTreeMap<PdfWordArtPreset, Vec<[f64; 4]>>,
}

struct Envelope<'preset> {
    rails: &'preset [[f64; 4]],
    strength: f64,
    width: f64,
    height: f64,
}

impl Envelope<'_> {
    fn point(&self, x: f64, y: f64) -> [f64; 2] {
        let u = x / self.width;
        let v = y / self.height;
        let offset = u.clamp(0.0, 1.0) * (self.rails.len() - 1) as f64;
        let index = (offset.floor() as usize).min(self.rails.len() - 2);
        let t = offset - index as f64;
        let start = self.rails[index];
        let end = self.rails[index + 1];
        let [tx, ty, bx, by] =
            std::array::from_fn(|axis| start[axis] + (end[axis] - start[axis]) * t);
        let target_x = tx + (bx - tx) * v;
        let target_y = ty + (by - ty) * v;
        [
            (u + (target_x - u) * self.strength) * self.width,
            (1.0 - (v + (target_y - v) * self.strength)) * self.height,
        ]
    }

    fn glyph(&self, x: f64, y: f64, advance: f64, size: f64) -> [f64; 6] {
        // Approximate the local non-affine envelope by its differential at
        // each glyph center. The original font encoding remains authoritative.
        let center = x + advance * 0.5;
        let sample = (advance * 0.25).max(size * 0.1);
        let left = (center - sample).clamp(0.0, self.width);
        let right = (center + sample).clamp(0.0, self.width);
        let vertical = size * 0.2;
        let p = self.point(center, y);
        let [lx, ly] = self.point(left, y);
        let [rx, ry] = self.point(right, y);
        let [ux, uy] = self.point(center, y - vertical);
        let [dx, dy] = self.point(center, y + vertical);
        let [a, b] = if right > left {
            [(rx - lx) / (right - left), (ry - ly) / (right - left)]
        } else {
            [1.0, 0.0]
        };
        let [c, d] = [(ux - dx) / (2.0 * vertical), (uy - dy) / (2.0 * vertical)];
        [
            a,
            b,
            c,
            d,
            p[0] - a * advance * 0.5,
            p[1] - b * advance * 0.5,
        ]
    }
}

struct GlyphRun {
    logical: String,
    range: Range<usize>,
}

struct Layout {
    size: f64,
    characters: Vec<String>,
    matrices: Vec<[f64; 6]>,
    runs: Vec<GlyphRun>,
}

impl Layout {
    fn push_glyph(&mut self, character: String, matrix: [f64; 6]) -> Result<(), PdfError> {
        if !matrix
            .iter()
            .all(|entry| entry.is_finite() && entry.abs() <= 1e12)
        {
            return Err(PdfError::Invalid("Invalid PDF WordArt text transform"));
        }
        self.characters.push(character);
        self.matrices.push(matrix);
        Ok(())
    }

    fn finish_run(&mut self, start: usize, logical: String) {
        let end = self.characters.len();
        if start < end {
            self.runs.push(GlyphRun {
                logical,
                range: start..end,
            });
        }
    }
}

fn align(alignment: PdfContentAlignment, spare: f64) -> f64 {
    match alignment {
        PdfContentAlignment::Center => spare / 2.0,
        PdfContentAlignment::Right => spare,
        _ => 0.0,
    }
}

fn layout(
    spec: &PdfContentObjectSpec,
    geometry: Envelope<'_>,
    unit: f64,
) -> Result<Layout, PdfError> {
    let [width, height] = [geometry.width, geometry.height];
    let vertical = spec.direction == PdfContentDirection::Vertical;
    let mut size = (spec.font_size / unit).min(if vertical { width } else { height } * 0.72);
    let pad = (size * 0.24).min(width.min(height) * 0.12);
    let [available_width, available_height] = [width - pad * 2.0, height - pad * 2.0];
    if !vertical && !spec.wrap {
        let largest = spec
            .text
            .lines()
            .map(form::approximate_width)
            .fold(0.0, f64::max);
        if largest > 0.0 {
            size = size.min(available_width / largest);
        }
    }
    let step = size * 1.2;
    let mut result = Layout {
        size,
        characters: Vec::new(),
        matrices: Vec::new(),
        runs: Vec::new(),
    };
    if vertical {
        let rows = (available_height / step).floor().max(1.0) as usize;
        let maximum = (available_width / step).floor().max(1.0) as usize;
        let columns = content_objects::vertical_columns(&spec.text, spec.wrap, rows, rows, maximum);
        let centered = (available_width - columns.len() as f64 * step).max(0.0) * 0.5;
        for (column, entry) in columns.into_iter().enumerate() {
            let center = width - pad - centered - (column as f64 + 0.5) * step;
            let remaining =
                (available_height - entry.logical.chars().count() as f64 * step).max(0.0);
            let top = pad + align(spec.alignment, remaining);
            let start = result.characters.len();
            for (row, glyph) in entry.logical.chars().enumerate() {
                let glyph = glyph.to_string();
                let advance = form::approximate_width(&glyph) * size;
                let y = top + size + row as f64 * step;
                result.push_glyph(
                    glyph,
                    geometry.glyph(center - advance * 0.5, y, advance, size),
                )?;
            }
            result.finish_run(start, entry.logical);
        }
    } else {
        let mut lines = content_objects::text_lines_with_indent(
            &spec.text,
            spec.wrap,
            available_width,
            size,
            0.0,
        );
        lines.truncate((available_height / step).floor().max(1.0) as usize);
        let top = pad + (available_height - lines.len() as f64 * step).max(0.0) * 0.5;
        for (row, entry) in lines.into_iter().enumerate() {
            let visual = content_objects::visual_line(&entry.logical, spec.direction);
            let spare = (available_width - form::approximate_width(&visual) * size).max(0.0);
            let spaces = visual.chars().filter(|&character| character == ' ').count();
            let justify =
                spec.alignment == PdfContentAlignment::Justify && !entry.final_line && spaces > 0;
            let mut x = pad + align(spec.alignment, spare);
            let y = top + size + row as f64 * step;
            let start = result.characters.len();
            let mut visible = String::new();
            for character in visual.chars() {
                let glyph = character.to_string();
                let advance = form::approximate_width(&glyph) * size;
                if x >= width {
                    break;
                }
                result.push_glyph(glyph, geometry.glyph(x, y, advance, size))?;
                visible.push(character);
                x += advance
                    + if justify && character == ' ' {
                        spare / spaces as f64
                    } else {
                        0.0
                    };
            }
            let logical = if visible == visual {
                entry.logical
            } else {
                visible
            };
            result.finish_run(start, logical);
        }
    }
    Ok(result)
}

fn transparency(output: &mut String, states: &mut Dictionary, name: &str, value: f64) {
    if value < 1.0 {
        states.set(
            name,
            dictionary! { "Type" => "ExtGState", "CA" => value, "ca" => value },
        );
        writeln!(output, "/{name} gs").expect("writing a String cannot fail");
    }
}

fn begin_pass(output: &mut String, layout: &Layout, mode: u8) {
    let size = layout.size;
    writeln!(output, "BT /OF0 {size:.6} Tf {mode} Tr").expect("writing a String cannot fail");
}

fn glyphs(
    output: &mut String,
    layout: &Layout,
    font: &FontPlan,
    range: Range<usize>,
) -> Result<(), PdfError> {
    let shear = if font.synthetic_italic { 0.2 } else { 0.0 };
    for index in range {
        let [a, b, c, d, x, y] = layout.matrices[index];
        let (c, d) = (c + a * shear, d + b * shear);
        write!(output, "{a:.7} {b:.7} {c:.7} {d:.7} {x:.7} {y:.7} Tm <")
            .expect("writing a String cannot fail");
        for byte in &font.encoded[index] {
            write!(output, "{byte:02X}").expect("writing a String cannot fail");
        }
        output.push_str("> Tj\n");
        if output.len() > MAX_OPERATORS_BYTES {
            return Err(PdfError::Limit);
        }
    }
    Ok(())
}

fn vector_effects(
    output: &mut String,
    states: &mut Dictionary,
    style: &PdfWordArtStyle,
    placement: &ObjectPlacement,
    layout: &Layout,
    font: &FontPlan,
) -> Result<(), PdfError> {
    let unit = placement.user_unit;
    if let Some(shadow) = style.shadow.filter(|effect| effect.opacity > 0.0) {
        let (sine, cosine) = shadow.angle.rem_euclid(360.0).to_radians().sin_cos();
        let [x, y] = [
            shadow.distance * cosine / unit,
            -shadow.distance * sine / unit,
        ];
        output.push_str("q /Artifact << /Type /Layout /ActualText <FEFF> >> BDC\n");
        transparency(output, states, "WAShadow", shadow.opacity);
        content_objects::paint_color(output, shadow.color, false);
        writeln!(output, "1 0 0 1 {x:.6} {y:.6} cm").expect("writing a String cannot fail");
        begin_pass(output, layout, 0);
        glyphs(output, layout, font, 0..layout.characters.len())?;
        output.push_str("ET\nEMC Q\n");
    }
    if let Some(glow) = style
        .glow
        .filter(|effect| effect.opacity > 0.0 && effect.radius > 0.0)
    {
        for (name, width, weight) in [
            ("WAGlowOuter", 2.0, 0.22),
            ("WAGlowMiddle", 1.25, 0.34),
            ("WAGlowInner", 0.55, 0.5),
        ] {
            output.push_str("q /Artifact << /Type /Layout /ActualText <FEFF> >> BDC\n");
            transparency(output, states, name, glow.opacity * weight);
            content_objects::paint_color(output, glow.color, true);
            writeln!(output, "{:.6} w 1 j 1 J", glow.radius * width / unit)
                .expect("writing a String cannot fail");
            begin_pass(output, layout, 1);
            glyphs(output, layout, font, 0..layout.characters.len())?;
            output.push_str("ET\nEMC Q\n");
        }
    }
    Ok(())
}

fn gradient_pattern(
    gradient: PdfWordArtGradient,
    color: [f64; 3],
    width: f64,
    height: f64,
) -> Dictionary {
    let (sine, cosine) = gradient.angle.rem_euclid(360.0).to_radians().sin_cos();
    let radius = (width * cosine.abs() + height * sine.abs()) * 0.5;
    let [dx, dy] = [radius * cosine, -radius * sine];
    let [x, y] = [width * 0.5, height * 0.5];
    let numbers = |values: &[f64]| values.iter().copied().map(Object::Real).collect::<Vec<_>>();
    dictionary! {
        "Type" => "Pattern", "PatternType" => 2,
        "Shading" => dictionary! {
            "ShadingType" => 2, "ColorSpace" => "DeviceRGB",
            "Coords" => numbers(&[x - dx, y - dy, x + dx, y + dy]),
            "Extend" => vec![Object::Boolean(true), Object::Boolean(true)],
            "Function" => dictionary! { "FunctionType" => 2, "Domain" => vec![Object::Integer(0), Object::Integer(1)],
                "C0" => numbers(&color), "C1" => numbers(&gradient.end_color), "N" => 1 },
        },
    }
}

pub(super) fn paint(
    document: &Document,
    page: ObjectId,
    spec: &PdfContentObjectSpec,
    placement: &ObjectPlacement,
    style: &PdfWordArtStyle,
    output: &mut String,
    budget: &mut usize,
) -> Result<Dictionary, PdfError> {
    static WARP: OnceLock<WarpPresets> = OnceLock::new();
    let geometry =
        WARP.get_or_init(|| serde_json::from_str(WARP_DATA).expect("built-in PDF warp geometry"));
    let rails = geometry
        .samples
        .get(&style.preset)
        .filter(|rails| rails.len() >= 2)
        .ok_or(PdfError::Invalid("Unknown PDF WordArt envelope"))?;
    let [width, height] = [placement.width, placement.height];
    let layout = layout(
        spec,
        Envelope {
            rails,
            strength: style.strength,
            width,
            height,
        },
        placement.user_unit,
    )?;
    if layout.characters.is_empty() {
        return Ok(Dictionary::new());
    }
    let font =
        content_objects::choose_font(document, page, spec.into(), &layout.characters, budget)?;
    let mut states = Dictionary::new();
    let mut resources = Dictionary::new();
    writeln!(output, "q 0 0 {width:.6} {height:.6} re W n").expect("writing a String cannot fail");
    vector_effects(output, &mut states, style, placement, &layout, &font)?;
    transparency(output, &mut states, "WAInk", style.opacity);
    content_objects::paint_color(output, spec.text_color, false);
    if let Some(gradient) = style.gradient {
        resources.set(
            "Pattern",
            dictionary! { "WAFill" => gradient_pattern(gradient, spec.text_color, width, height) },
        );
        output.push_str("/Pattern cs /WAFill scn\n");
    }
    let outline = style.outline.filter(|outline| outline.width > 0.0);
    let mode = if let Some(line) = outline {
        content_objects::paint_color(output, line.color, true);
        writeln!(output, "{:.6} w 1 j 1 J", line.width / placement.user_unit)
            .expect("writing a String cannot fail");
        2
    } else if font.synthetic_bold {
        content_objects::paint_color(output, spec.text_color, true);
        writeln!(output, "{:.6} w", layout.size * 0.025).expect("writing a String cannot fail");
        2
    } else {
        0
    };
    begin_pass(output, &layout, mode);
    for run in &layout.runs {
        content_objects::actual_text(output, &run.logical);
        glyphs(output, &layout, &font, run.range.clone())?;
        output.push_str("EMC\n");
    }
    output.push_str("ET Q\n");
    if !states.is_empty() {
        resources.set("ExtGState", states);
    }
    resources.set("Font", dictionary! { "OF0" => font.font });
    Ok(resources)
}

#[cfg(test)]
mod tests {
    use lopdf::content::Content;
    use lopdf::{Document, Object};

    use crate::content::content_objects::PdfContentObjectSpec;
    use crate::content::search::PdfSearchPage;
    use crate::content::text_layer;
    use crate::document::document_info;
    use crate::document::page_tree::{self, PdfPageSpec};

    const WORKING: usize = 32 * 1024 * 1024;
    const OUTPUT: usize = 1024 * 1024;

    #[test]
    fn authored_word_art_roundtrips_effects_and_keeps_one_logical_native_text() {
        let object: PdfContentObjectSpec = serde_json::from_value(serde_json::json!({
            "id": "art", "kind": "text", "bounds": [0.1, 0.18, 0.86, 0.48], "angle": 19,
            "lineWidth": 1, "text": "Bend", "fontName": "Helvetica", "fontSize": 34,
            "bold": true, "italic": false, "textColor": [0.1, 0.19, 0.7],
            "alignment": "center", "wrap": true, "direction": "ltr",
            "wordArt": {
                "preset": "textWave1", "strength": 0.86, "opacity": 0.91,
                "gradient": { "endColor": [0.84, 0.23, 0.57], "angle": 45 },
                "outline": { "color": [0, 0, 0], "width": 1.2 },
                "shadow": { "color": [0.3, 0.2, 0.3], "opacity": 0.5, "distance": 3, "angle": 45 },
                "glow": { "color": [1, 0.3, 0.78], "radius": 3, "opacity": 0.65 }
            }
        }))
        .expect("WordArt authoring model");
        let style = serde_json::to_value(&object.word_art).expect("capture authored presentation");
        let mut page = PdfPageSpec::new(None, 400.0, 600.0, 0);
        page.content_objects = Some(vec![object]);
        let saved = page_tree::write_pdf(None, &[page], WORKING, OUTPUT)
            .expect("serialize real WordArt PDF operators");
        let inspection =
            document_info::inspect_pdf_document(&saved, WORKING).expect("reopen authored PDF");
        let restored = &inspection.content_objects[0].object;
        assert_eq!(restored.id, "art");
        assert_eq!(restored.text, "Bend");
        assert_eq!(
            serde_json::to_value(&restored.word_art).expect("reopen WordArt presentation"),
            style
        );

        let doc = Document::load_mem(&saved).expect("read rendered PDF resources");
        let (form_stream, resources) = doc
            .objects
            .values()
            .filter_map(|value| value.as_stream().ok())
            .find_map(|stream| {
                let resources = stream
                    .dict
                    .get(b"Resources")
                    .and_then(Object::as_dict)
                    .ok()?;
                resources.has(b"Pattern").then_some((stream, resources))
            })
            .expect("the authored Form owns a native gradient resource");
        let state = resources
            .get(b"ExtGState")
            .and_then(Object::as_dict)
            .expect("native effect transparency");
        assert!(
            state.has(b"WAShadow") && state.has(b"WAGlowOuter") && state.has(b"WAInk"),
            "the shadow, glow, and main ink use independent native alpha values"
        );
        let plain = form_stream.get_plain_content().expect("native Form stream");
        let operators = Content::decode(&plain)
            .expect("parse portable PDF instructions")
            .operations;
        assert!(
            operators.iter().any(|entry| entry.operator == "scn"),
            "fill uses a native linear shading pattern"
        );
        assert!(
            operators
                .iter()
                .any(|entry| entry.operator == "Tr" && entry.operands[0] == Object::Integer(2)),
            "glyph outlines use text stroke mode"
        );
        assert!(
            operators
                .iter()
                .filter(|entry| entry.operator == "Tm")
                .any(|entry| entry.operands[1]
                    .as_float_f64()
                    .is_ok_and(|value| value.abs() > 0.001)),
            "font matrices follow a curved envelope"
        );

        let text = text_layer::read_pdf_text(
            saved,
            PdfSearchPage {
                source_index: 0,
                rotation: 0,
            },
            WORKING,
            OUTPUT,
        )
        .expect("extract logical text from the rendered art");
        let text = text
            .iter()
            .map(|span| span.text.as_str())
            .collect::<Vec<_>>()
            .join("");
        assert_eq!(
            text.matches("Bend").count(),
            1,
            "decorative passes do not duplicate logical artwork text"
        );
    }
}
