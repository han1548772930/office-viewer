use std::collections::{BTreeMap, BTreeSet, VecDeque};
use std::fmt::Write;
use std::mem;

use lopdf::{self, Dictionary, Document, Object, ObjectId, Stream, dictionary};
use serde::{Deserialize, Serialize};

use crate::document::page_tree::{self, PdfError, PdfPageSpec};
use crate::navigation::link_write;
use crate::PdfDividerStrokeStyle;

use super::mentions::{self, PdfAnnotationMention};
use super::{image_stamp, stamp, stamp_transform};
use crate::content::content_images::{ImageAssets, NativeImage};

const MAX_PAGE_ANNOTATIONS: usize = 1_024;
const MAX_ANNOTATIONS: usize = 16_000;
const MAX_ANNOTATION_SLOTS: usize = 131_072;
const MAX_QUADS: usize = 1_024;
const MAX_STROKES: usize = 256;
const MAX_POINTS: usize = 16_384;
const MAX_TOTAL_POINTS: usize = 131_072;
const MAX_CONTENT_BYTES: usize = 65_536;
const MAX_AUTHOR_BYTES: usize = 1_024;
const MAX_ID_BYTES: usize = 256;
const MAX_TOTAL_TEXT_BYTES: usize = 2 * 1024 * 1024;
const MAX_COPY_BYTES: usize = 8 * 1024 * 1024;
const MAX_AP_BYTES: usize = 12 * 1024 * 1024;
const MAX_LINE_WIDTH: f64 = 72.0;
// The editor's two CSS pixels at 100% become a fixed physical distance in a PDF AP.
const WAVE_AMPLITUDE_PT: f64 = 2.0 * 72.0 / 96.0;

type Point = [f64; 2];
type Quad = [Point; 4];

/// Supported standard PDF markup and note annotation subtypes.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub enum PdfAnnotationKind {
    Highlight,
    Underline,
    Strikeout,
    Squiggly,
    Ink,
    Text,
    Stamp,
}

impl PdfAnnotationKind {
    fn from_subtype(subtype: &[u8]) -> Option<Self> {
        match subtype {
            b"Highlight" => Some(Self::Highlight),
            b"Underline" => Some(Self::Underline),
            b"StrikeOut" => Some(Self::Strikeout),
            b"Squiggly" => Some(Self::Squiggly),
            b"Ink" => Some(Self::Ink),
            b"Text" => Some(Self::Text),
            b"Stamp" => Some(Self::Stamp),
            _ => None,
        }
    }

    fn subtype(self) -> &'static str {
        match self {
            Self::Highlight => "Highlight",
            Self::Underline => "Underline",
            Self::Strikeout => "StrikeOut",
            Self::Squiggly => "Squiggly",
            Self::Ink => "Ink",
            Self::Text => "Text",
            Self::Stamp => "Stamp",
        }
    }

    fn is_text_markup(self) -> bool {
        matches!(
            self,
            Self::Highlight | Self::Underline | Self::Strikeout | Self::Squiggly
        )
    }
}

/// Status recorded by a native review reply to a markup annotation.
#[derive(Debug, Clone, Copy, Deserialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub enum PdfAnnotationReviewState {
    Completed,
    None,
}

impl PdfAnnotationReviewState {
    fn name(self) -> &'static str {
        match self {
            Self::Completed => "Completed",
            Self::None => "None",
        }
    }
}

/// Optional stroke independent of the markup fill. All lengths are physical points.
#[derive(Clone, Debug, Deserialize, Serialize, PartialEq)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct PdfAnnotationPaint {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub color: Option<[f64; 3]>,
    pub inherit_opacity: bool,
    pub style: PdfDividerStrokeStyle,
}

impl PdfAnnotationPaint {
    fn validate(&self, kind: PdfAnnotationKind) -> Result<(), PdfError> {
        if !(kind.is_text_markup() || kind == PdfAnnotationKind::Ink)
            || self.color.is_some_and(|rgb| !rgb.iter().all(|component| (0.0..=1.0).contains(component)))
        {
            return Err(PdfError::Invalid("Invalid PDF annotation stroke"));
        }
        self.style.validate()
    }

    fn read(document: &Document, owner: &Dictionary, kind: PdfAnnotationKind) -> Option<Self> {
        let dict = owner.get_deref(b"OfficeViewerAnnotationStroke", document).ok()?.as_dict().ok()?;
        let color = match array(document, dict, b"Color") {
            Some([r, g, b]) => Some([number(document, r)?, number(document, g)?, number(document, b)?]),
            None => None,
            _ => return None,
        };
        let paint = Self {
            color,
            inherit_opacity: dict.get(b"InheritOpacity").ok()?.as_bool().ok()?,
            style: PdfDividerStrokeStyle::read(document, dict).ok()??,
        };
        paint.validate(kind).ok()?;
        Some(paint)
    }

    // ISO 32000-1, Tables 164 and 166. An explicit BS takes precedence over Border,
    // even when it specifies a solid line. Do not infer an outline on filled highlights.
    fn native_dash(document: &Document, owner: &Dictionary, frame: PageFrame, kind: PdfAnnotationKind) -> Option<Self> {
        if !matches!(kind, PdfAnnotationKind::Ink | PdfAnnotationKind::Underline
            | PdfAnnotationKind::Strikeout | PdfAnnotationKind::Squiggly) {
            return None;
        }
        let lengths = if owner.has(b"BS") {
            let border = owner.get_deref(b"BS", document).ok()?.as_dict().ok()?;
            if border.get_deref(b"S", document).ok()?.as_name().ok()? != b"D" {
                return None;
            }
            array(document, border, b"D")?
        } else {
            let legacy = array(document, owner, b"Border")?.get(3)?;
            document.dereference(legacy).ok()?.1.as_array().ok()?.as_slice()
        };
        if lengths.is_empty() || lengths.len() > 32 {
            return None;
        }
        let dash = lengths.iter().map(|entry| Some(number(document, entry)? * frame.user_unit))
            .collect::<Option<Vec<_>>>()?;
        let paint = Self {
            color: None,
            inherit_opacity: true,
            style: PdfDividerStrokeStyle { dash, ..Default::default() },
        };
        paint.validate(kind).ok()?;
        Some(paint)
    }

    fn write(&self, owner: &mut Dictionary, frame: PageFrame, width: f64) {
        let mut data = dictionary! { "DividerStyle" => self.style.metadata(), "InheritOpacity" => self.inherit_opacity };
        if let Some(rgb) = self.color {
            data.set("Color", rgb.into_iter().map(Object::Real).collect::<Vec<_>>());
        }
        owner.set("OfficeViewerAnnotationStroke", data);
        if !self.style.dash.is_empty() {
            let dash = self.style.dash.iter().map(|n| Object::Real(n / frame.user_unit)).collect::<Vec<_>>();
            owner.set("BS", dictionary! { "Type" => "Border", "W" => width, "S" => "D", "D" => dash });
        }
    }
}

/// Original editing frame in displayed-page fractions. The PDF's standard point
/// arrays remain the source of the appearance, even without this metadata.
#[derive(Clone, Copy, Debug, Deserialize, Serialize, PartialEq)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct PdfAnnotationFrame {
    pub bounds: [f64; 4],
    pub angle: f64,
    pub flip_x: bool,
    pub flip_y: bool,
}

impl PdfAnnotationFrame {
    fn valid(self, kind: PdfAnnotationKind) -> bool {
        (kind.is_text_markup() || matches!(kind, PdfAnnotationKind::Ink | PdfAnnotationKind::Stamp | PdfAnnotationKind::Text))
            && valid_bounds(self.bounds)
            && self.angle.abs() < 360.0
    }

    fn read(document: &Document, dict: &Dictionary, frame: PageFrame, kind: PdfAnnotationKind) -> Option<Self> {
        let metadata = dict.get_deref(b"OfficeViewerAnnotationFrame", document).ok()?.as_dict().ok()?;
        let raw = page_tree::box_coordinates(document, metadata.get(b"Box").ok()?).ok()?;
        let rotation = scalar(document, metadata, b"Rotation")?;
        if ![0.0, 90.0, 180.0, 270.0].contains(&rotation) {
            return None;
        }
        let mut value = Self {
            bounds: frame.screen_bounds(raw)?,
            angle: scalar(document, metadata, b"Angle")?,
            flip_x: metadata.get(b"FlipX").ok()?.as_bool().ok()?,
            flip_y: metadata.get(b"FlipY").ok()?.as_bool().ok()?,
        };
        if (frame.rotation - rotation as i32) % 180 != 0 {
            mem::swap(&mut value.flip_x, &mut value.flip_y);
        }
        value.valid(kind).then_some(value)
    }

    fn write(self, dict: &mut Dictionary, frame: PageFrame) {
        let [l, t, r, b] = self.bounds;
        let raw = point_bounds(frame.user([l, t]), frame.user([r, b]));
        dict.set("OfficeViewerAnnotationFrame", dictionary! {
            "Box" => raw.into_iter().map(Object::Real).collect::<Vec<_>>(),
            "Angle" => self.angle,
            "Rotation" => frame.rotation,
            "FlipX" => self.flip_x,
            "FlipY" => self.flip_y,
        });
    }
}

/// Native annotation geometry in the displayed, cropped page frame.
/// Quad vertices retain the text's writing axis in TL/TR/BL/BR order.
#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct PdfNativeAnnotation {
    #[serde(skip_serializing_if = "Option::is_none")]
    pub stamp_transformable: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub note_transformable: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub paint: Option<PdfAnnotationPaint>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub frame: Option<PdfAnnotationFrame>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub visible: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub locked: Option<bool>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub read_only: Option<bool>,
    pub id: String,
    pub source_index: usize,
    pub ordinal: usize,
    pub parent_ordinal: Option<usize>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub resolved: Option<bool>,
    pub rotation: i32,
    pub kind: PdfAnnotationKind,
    pub color: [f64; 3],
    pub opacity: f64,
    pub line_width: f64,
    pub bounds: [f64; 4],
    pub quads: Vec<[[f64; 2]; 4]>,
    pub strokes: Vec<Vec<[f64; 2]>>,
    pub content: String,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub mentions: Vec<PdfAnnotationMention>,
    pub author: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub stamp_name: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub stamp_date: Option<String>,
}

/// An authored annotation or update. Coordinates are normalized to the
/// requested page rotation, with the origin at the upper left.
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfAnnotationSpec {
    #[serde(default)]
    pub paint: Option<PdfAnnotationPaint>,
    #[serde(default)]
    pub frame: Option<PdfAnnotationFrame>,
    #[serde(default)]
    pub visible: Option<bool>,
    #[serde(default)]
    pub locked: Option<bool>,
    #[serde(default)]
    pub state_only: bool,
    pub id: String,
    pub kind: PdfAnnotationKind,
    pub color: [f64; 3],
    pub opacity: f64,
    /// Stroke width in physical PDF points (including the page UserUnit).
    pub line_width: f64,
    pub bounds: [f64; 4],
    pub quads: Vec<[[f64; 2]; 4]>,
    pub strokes: Vec<Vec<[f64; 2]>>,
    #[serde(default)]
    pub mentions: Vec<PdfAnnotationMention>,
    pub content: String,
    pub author: String,
    /// Preset ID for new stamps or the original PDF stamp name on an imported update.
    #[serde(default)]
    pub stamp_name: Option<String>,
    /// Source asset for a newly authored raster stamp. Reopened stamps use their native AP.
    #[serde(default)]
    pub stamp_image_asset_id: Option<String>,
    /// Calendar date placed in a dated preset's appearance, expressed as YYYY-MM-DD.
    #[serde(default)]
    pub stamp_date: Option<String>,
    #[serde(default)]
    pub replace_ordinal: Option<usize>,
    #[serde(default)]
    pub parent_id: Option<String>,
    /// Creates a hidden text reply in PDF's Review state model.
    #[serde(default)]
    pub review_state: Option<PdfAnnotationReviewState>,
}

#[derive(Clone, Copy)]
pub(crate) struct PageFrame {
    bounds: [f64; 4],
    rotation: i32,
    user_unit: f64,
}

impl PageFrame {
    pub(crate) fn new(document: &Document, page: ObjectId) -> Result<Self, PdfError> {
        let geometry = page_tree::page_geometry(document, page)?;
        let bounds = page_tree::visible_page_box(document, page)?;
        let user_unit = geometry.width / (bounds[2] - bounds[0]);
        if !user_unit.is_finite() || user_unit <= 0.0 {
            return Err(PdfError::Invalid("Invalid PDF annotation page scale"));
        }
        Ok(Self {
            bounds,
            rotation: geometry.rotation,
            user_unit,
        })
    }

    fn screen(self, [x, y]: Point) -> Point {
        let [left, bottom, right, top] = self.bounds;
        let x = (x - left) / (right - left);
        let y = (y - bottom) / (top - bottom);
        match self.rotation {
            90 => [y, x],
            180 => [1.0 - x, y],
            270 => [1.0 - y, 1.0 - x],
            _ => [x, 1.0 - y],
        }
    }

    fn user(self, [x, y]: Point) -> Point {
        let [x, y] = match self.rotation {
            90 => [y, x],
            180 => [1.0 - x, y],
            270 => [1.0 - y, 1.0 - x],
            _ => [x, 1.0 - y],
        };
        let [left, bottom, right, top] = self.bounds;
        [left + x * (right - left), bottom + y * (top - bottom)]
    }

    pub(crate) fn rotation(self) -> i32 {
        self.rotation
    }

    pub(crate) fn screen_bounds(self, [x0, y0, x1, y1]: [f64; 4]) -> Option<[f64; 4]> {
        let bounds = point_bounds(self.screen([x0, y0]), self.screen([x1, y1]));
        if !bounds.iter().all(|value| value.is_finite()) {
            return None;
        }
        let bounds = bounds.map(|value| value.clamp(0.0, 1.0));
        (bounds[0] < bounds[2] && bounds[1] < bounds[3]).then_some(bounds)
    }
}

fn point_bounds(a: Point, b: Point) -> [f64; 4] {
    [
        a[0].min(b[0]),
        a[1].min(b[1]),
        a[0].max(b[0]),
        a[1].max(b[1]),
    ]
}

fn subtype<'doc>(document: &'doc Document, annotation: &'doc Dictionary) -> Option<&'doc [u8]> {
    annotation
        .get_deref(b"Subtype", document)
        .ok()?
        .as_name()
        .ok()
}

fn ref_id(document: &Document, annotation: &Dictionary, key: &[u8]) -> Option<ObjectId> {
    document.dereference(annotation.get(key).ok()?).ok()?.0
}

fn number(document: &Document, object: &Object) -> Option<f64> {
    let number = document.dereference(object).ok()?.1.as_float_f64().ok()?;
    number.is_finite().then_some(number)
}

fn scalar(document: &Document, annotation: &Dictionary, key: &[u8]) -> Option<f64> {
    number(document, annotation.get(key).ok()?)
}

fn array<'doc>(
    document: &'doc Document,
    annotation: &'doc Dictionary,
    key: &[u8],
) -> Option<&'doc [Object]> {
    annotation
        .get_deref(key, document)
        .ok()?
        .as_array()
        .ok()
        .map(Vec::as_slice)
}

pub(super) fn read_string(
    document: &Document,
    annotation: &Dictionary,
    key: &[u8],
    max: usize,
) -> Result<String, PdfError> {
    let Ok(value) = annotation.get_deref(key, document) else {
        return Ok(String::new());
    };
    let Ok(bytes) = value.as_str() else {
        return Ok(String::new());
    };
    if bytes.len() > max.saturating_mul(2).saturating_add(2) {
        return Err(PdfError::Limit);
    }
    let text = lopdf::decode_text_string(value).unwrap_or_default();
    if text.len() > max {
        return Err(PdfError::Limit);
    }
    Ok(text)
}

fn annotation_names(
    document: &Document,
    annotations: &[Object],
    source_index: usize,
) -> Result<BTreeMap<usize, String>, PdfError> {
    let mut used = BTreeSet::new();
    let mut names = BTreeMap::new();
    for (ordinal, object) in annotations.iter().enumerate() {
        let Ok((_, Object::Dictionary(annotation))) = document.dereference(object) else {
            continue;
        };
        if !subtype(document, annotation)
            .is_some_and(|subtype| PdfAnnotationKind::from_subtype(subtype).is_some())
        {
            continue;
        }
        if names.len() >= MAX_PAGE_ANNOTATIONS {
            return Err(PdfError::Limit);
        }
        let preferred = read_string(document, annotation, b"NM", MAX_ID_BYTES)
            .ok()
            .filter(|name| !name.trim().is_empty());
        let mut id = preferred.unwrap_or_else(|| format!("annotation-{source_index}-{ordinal}"));
        if !used.insert(id.clone()) {
            let mut suffix = 0usize;
            loop {
                id = format!("annotation-{source_index}-{ordinal}-{suffix}");
                if used.insert(id.clone()) {
                    break;
                }
                suffix += 1;
            }
        }
        names.insert(ordinal, id);
    }
    Ok(names)
}

fn color(document: &Document, annotation: &Dictionary, kind: PdfAnnotationKind) -> [f64; 3] {
    let default = match kind {
        PdfAnnotationKind::Highlight | PdfAnnotationKind::Text => [1.0, 0.8, 0.0],
        PdfAnnotationKind::Stamp => {
            stamp::fallback_color(stamp::name(document, annotation).unwrap_or("Draft"))
        }
        _ => [0.0, 0.0, 0.0],
    };
    let Some(values) = array(document, annotation, b"C") else {
        return default;
    };
    let read = |value| number(document, value).unwrap_or(0.0).clamp(0.0, 1.0);
    match values {
        [gray] => [read(gray); 3],
        [red, green, blue] => [read(red), read(green), read(blue)],
        [cyan, magenta, yellow, black] => {
            let black = read(black);
            [cyan, magenta, yellow].map(|value| 1.0 - (read(value) + black).min(1.0))
        }
        _ => default,
    }
}

fn native_line_width(document: &Document, annotation: &Dictionary, frame: PageFrame) -> f64 {
    let width = annotation
        .get_deref(b"BS", document)
        .ok()
        .and_then(|style| style.as_dict().ok())
        .and_then(|style| scalar(document, style, b"W"))
        .or_else(|| {
            array(document, annotation, b"Border")
                .and_then(|border| number(document, border.get(2)?))
        })
        .unwrap_or(1.0);
    (width * frame.user_unit).clamp(0.0, MAX_LINE_WIDTH)
}

fn read_points(document: &Document, values: &[Object], frame: PageFrame) -> Option<Vec<Point>> {
    if values.len() % 2 != 0 {
        return None;
    }
    let mut output = Vec::with_capacity(values.len() / 2);
    for [x, y] in values.as_chunks::<2>().0 {
        let [x, y] = frame.screen([number(document, x)?, number(document, y)?]);
        if !x.is_finite() || !y.is_finite() {
            return None;
        }
        output.push([x.clamp(0.0, 1.0), y.clamp(0.0, 1.0)]);
    }
    Some(output)
}

// The Adobe-compatible Z order is also used by ONLYOFFICE. ISO files may
// instead put the four vertices counterclockwise, starting on the baseline.
fn canonical_quad([a, b, c, d]: Quad) -> Quad {
    let direction = (b[0] - a[0]) * (d[0] - c[0]) + (b[1] - a[1]) * (d[1] - c[1]);
    if direction < 0.0 {
        [d, c, a, b]
    } else {
        [a, b, c, d]
    }
}

fn read_quads(
    document: &Document,
    annotation: &Dictionary,
    frame: PageFrame,
) -> Result<Vec<Quad>, PdfError> {
    let Some(values) = array(document, annotation, b"QuadPoints") else {
        return Ok(Vec::new());
    };
    if values.len() > MAX_QUADS * 8 {
        return Err(PdfError::Limit);
    }
    let Some(points) = read_points(document, values, frame) else {
        return Ok(Vec::new());
    };
    Ok(points
        .as_chunks::<4>()
        .0
        .iter()
        .copied()
        .map(canonical_quad)
        .collect())
}

fn read_strokes(
    document: &Document,
    annotation: &Dictionary,
    frame: PageFrame,
) -> Result<Vec<Vec<Point>>, PdfError> {
    let Some(values) = array(document, annotation, b"InkList") else {
        return Ok(Vec::new());
    };
    if values.len() > MAX_STROKES {
        return Err(PdfError::Limit);
    }
    let mut points = 0usize;
    let mut strokes = Vec::new();
    for values in values {
        let Ok((_, Object::Array(values))) = document.dereference(values) else {
            continue;
        };
        points = points.saturating_add(values.len().div_ceil(2));
        if points > MAX_POINTS {
            return Err(PdfError::Limit);
        }
        if let Some(stroke) = read_points(document, values, frame)
            && !stroke.is_empty()
        {
            strokes.push(stroke);
        }
    }
    Ok(strokes)
}

pub(super) fn charge(remaining: &mut usize, requested: usize) -> Result<(), PdfError> {
    *remaining = remaining.checked_sub(requested).ok_or(PdfError::Limit)?;
    Ok(())
}

// ONLYOFFICE sdkjs 9d213886 pdf/src/annotations/base.js GetAscCommentData
// derives the status from the last Review reply and skips state notifications.
fn state_replies(
    document: &Document,
    annotations: &[Object],
    refs: &BTreeMap<ObjectId, usize>,
) -> (BTreeSet<usize>, BTreeMap<usize, bool>) {
    let mut state_replies = BTreeSet::new();
    let mut resolved = BTreeMap::new();
    for (ordinal, object) in annotations.iter().enumerate() {
        let Ok((_, Object::Dictionary(note))) = document.dereference(object) else {
            continue;
        };
        if subtype(document, note) != Some(b"Text".as_slice()) {
            continue;
        }
        let Some(&parent) = ref_id(document, note, b"IRT").and_then(|id| refs.get(&id)) else {
            continue;
        };
        if parent == ordinal {
            continue;
        }
        let Ok(model) = read_string(document, note, b"StateModel", 32) else {
            continue;
        };
        if model == "Marked" || model == "Review" {
            state_replies.insert(ordinal);
        }
        if model == "Review" {
            let state = read_string(document, note, b"State", 32).unwrap_or_default();
            resolved.insert(parent, matches!(state.as_str(), "Accepted" | "Completed"));
        }
    }
    (state_replies, resolved)
}

/// Read native markup geometry and the metadata needed by the editor.
pub(crate) fn read_annotations(
    document: &Document,
    pages: &[ObjectId],
) -> Result<Vec<PdfNativeAnnotation>, PdfError> {
    let mut output = Vec::new();
    let mut slots = MAX_ANNOTATION_SLOTS;
    let mut points = MAX_TOTAL_POINTS;
    let mut text = MAX_TOTAL_TEXT_BYTES;
    for (source_index, &page) in pages.iter().enumerate() {
        let dictionary = document.get_dictionary(page)?;
        let Some(annotations) = array(document, dictionary, b"Annots") else {
            continue;
        };
        charge(&mut slots, annotations.len())?;
        let names = annotation_names(document, annotations, source_index)?;
        let frame = PageFrame::new(document, page)?;
        let refs: BTreeMap<_, _> = annotations
            .iter()
            .enumerate()
            .filter_map(|(ordinal, object)| {
                let (id, _) = document.dereference(object).ok()?;
                Some((id?, ordinal))
            })
            .collect();
        let (state_replies, resolved) = state_replies(document, annotations, &refs);
        for (ordinal, id) in names {
            if state_replies.contains(&ordinal) {
                continue;
            }
            let Ok((_, Object::Dictionary(annotation))) =
                document.dereference(&annotations[ordinal])
            else {
                continue;
            };
            let Some(kind) =
                subtype(document, annotation).and_then(PdfAnnotationKind::from_subtype)
            else {
                continue;
            };
            let flags = annotation
                .get_deref(b"F", document)
                .and_then(Object::as_i64)
                .unwrap_or(0);
            // Exclude NoView auxiliary records and legacy invisible records.
            // Review-state replies have already been consumed above.
            if flags & (1 | 32) != 0 {
                continue;
            }
            let Ok(raw) = annotation
                .get(b"Rect")
                .map_err(PdfError::from)
                .and_then(|value| page_tree::box_coordinates(document, value))
            else {
                continue;
            };
            let Some(bounds) = frame.screen_bounds(raw) else {
                continue;
            };
            let quads = if kind.is_text_markup() {
                read_quads(document, annotation, frame)?
            } else {
                Vec::new()
            };
            let strokes = if kind == PdfAnnotationKind::Ink {
                read_strokes(document, annotation, frame)?
            } else {
                Vec::new()
            };
            let point_count = quads.len() * 4 + strokes.iter().map(Vec::len).sum::<usize>();
            charge(&mut points, point_count)?;
            let content = read_string(document, annotation, b"Contents", MAX_CONTENT_BYTES)?;
            let author = read_string(document, annotation, b"T", MAX_AUTHOR_BYTES)?;
            let mentions = if kind == PdfAnnotationKind::Text {
                mentions::read(document, annotation, &content).unwrap_or_default()
            } else { Vec::new() };
            let (stamp_name, stamp_date) = if kind == PdfAnnotationKind::Stamp {
                (
                    Some(
                        stamp::name(document, annotation)
                            .unwrap_or("Draft")
                            .to_owned(),
                    ),
                    stamp::date(document, annotation).map(str::to_owned),
                )
            } else {
                (None, None)
            };
            charge(
                &mut text,
                content.len()
                    + mentions::cost(&mentions)
                    + author.len()
                    + id.len()
                    + stamp_name.as_ref().map_or(0, String::len)
                    + stamp_date.as_ref().map_or(0, String::len),
            )?;
            if output.len() == MAX_ANNOTATIONS {
                return Err(PdfError::Limit);
            }
            let parent_ordinal =
                ref_id(document, annotation, b"IRT").and_then(|id| refs.get(&id).copied());
            output.push(PdfNativeAnnotation {
                note_transformable: (kind == PdfAnnotationKind::Text && annotation.has(b"AP")
                    && !stamp_transform::supports_transform(document, annotation)).then_some(false),
                stamp_transformable: (kind == PdfAnnotationKind::Stamp
                    && stamp::own_preset(document, annotation).is_none()
                    && !stamp_transform::supports_transform(document, annotation))
                    .then_some(false),
                paint: PdfAnnotationPaint::read(document, annotation, kind)
                    .or_else(|| PdfAnnotationPaint::native_dash(document, annotation, frame, kind)),
                frame: PdfAnnotationFrame::read(document, annotation, frame, kind).filter(|_| parent_ordinal.is_none()),
                visible: (flags & HIDDEN != 0).then_some(false),
                locked: (flags & LOCKED != 0).then_some(true),
                read_only: (flags & (READ_ONLY | LOCKED_CONTENTS) != 0).then_some(true),
                id,
                source_index,
                ordinal,
                parent_ordinal,
                resolved: resolved.get(&ordinal).copied(),
                rotation: frame.rotation,
                kind,
                color: color(document, annotation, kind),
                opacity: scalar(document, annotation, b"CA")
                    .unwrap_or(1.0)
                    .clamp(0.0, 1.0),
                line_width: native_line_width(document, annotation, frame),
                bounds,
                quads,
                strokes,
                content,
                mentions,
                author,
                stamp_name,
                stamp_date,
            });
        }
    }
    Ok(output)
}

fn normalized_point(point: Point) -> bool {
    point.iter().all(|value| (0.0..=1.0).contains(value))
}

fn valid_bounds(bounds: [f64; 4]) -> bool {
    bounds.iter().all(|value| (0.0..=1.0).contains(value))
        && bounds[0] < bounds[2]
        && bounds[1] < bounds[3]
}

fn distance(a: Point, b: Point) -> f64 {
    (a[0] - b[0]).hypot(a[1] - b[1])
}

fn mix(a: Point, b: Point, t: f64) -> Point {
    [a[0] + (b[0] - a[0]) * t, a[1] + (b[1] - a[1]) * t]
}

fn corners(bounds: [f64; 4]) -> Quad {
    let [left, top, right, bottom] = bounds;
    [[left, top], [right, top], [left, bottom], [right, bottom]]
}

fn valid_pdf_point(point: Point) -> bool {
    // Keep appearance operands representable within the bounded decimal stream.
    point
        .iter()
        .all(|value| value.is_finite() && value.abs() <= 1e12)
}

struct NativeGeometry {
    rect: [f64; 4],
    quads: Vec<Quad>,
    strokes: Vec<Vec<Point>>,
    line_width: f64,
}

fn point_values(points: impl Iterator<Item = Point>) -> Vec<Object> {
    points.flatten().map(Object::Real).collect()
}

fn annotation_geometry(
    frame: PageFrame,
    spec: &PdfAnnotationSpec,
    remaining_points: &mut usize,
) -> Result<NativeGeometry, PdfError> {
    if let Some(paint) = &spec.paint {
        paint.validate(spec.kind)?;
    }
    if !valid_bounds(spec.bounds)
        || spec.frame.is_some_and(|placement| spec.parent_id.is_some() || !placement.valid(spec.kind))
        || !spec.color.iter().all(|value| (0.0..=1.0).contains(value))
        || !(0.0..=1.0).contains(&spec.opacity)
        || !(0.0..=MAX_LINE_WIDTH).contains(&spec.line_width)
    {
        return Err(PdfError::Invalid(
            "Invalid PDF annotation geometry or style",
        ));
    }
    if spec.quads.len() > MAX_QUADS || spec.strokes.len() > MAX_STROKES {
        return Err(PdfError::Limit);
    }
    let mut count = spec.quads.len() * 4;
    for stroke in &spec.strokes {
        count = count.saturating_add(stroke.len());
    }
    if count > MAX_POINTS {
        return Err(PdfError::Limit);
    }
    charge(remaining_points, count)?;
    if !spec
        .quads
        .iter()
        .flatten()
        .all(|point| normalized_point(*point))
        || !spec
            .strokes
            .iter()
            .flatten()
            .all(|point| normalized_point(*point))
    {
        return Err(PdfError::Invalid(
            "PDF annotation points must lie within the page",
        ));
    }
    if (spec.kind != PdfAnnotationKind::Ink && !spec.strokes.is_empty())
        || (!spec.kind.is_text_markup() && !spec.quads.is_empty())
        || (spec.kind == PdfAnnotationKind::Ink
            && (spec.strokes.is_empty() || spec.strokes.iter().any(Vec::is_empty)))
    {
        return Err(PdfError::Invalid(
            "Invalid PDF annotation data for its subtype",
        ));
    }

    let mut quads = Vec::new();
    if spec.kind.is_text_markup() && spec.quads.is_empty() {
        charge(remaining_points, 4)?;
        quads.push(corners(spec.bounds).map(|point| frame.user(point)));
    }
    for quad in &spec.quads {
        let quad = quad.map(|point| frame.user(point));
        let [a, b, c, d] = quad;
        let area = |a: Point, b: Point, c: Point| {
            (b[0] - a[0]) * (c[1] - a[1]) - (b[1] - a[1]) * (c[0] - a[0])
        };
        let first = area(a, b, c);
        let second = area(b, d, c);
        if first == 0.0 || second == 0.0 || first.is_sign_positive() != second.is_sign_positive() {
            return Err(PdfError::Invalid(
                "Degenerate PDF text annotation quadrilateral",
            ));
        }
        quads.push(quad);
    }
    let strokes: Vec<Vec<Point>> = spec
        .strokes
        .iter()
        .map(|stroke| stroke.iter().map(|point| frame.user(*point)).collect())
        .collect();
    let mut rect = point_bounds(
        frame.user([spec.bounds[0], spec.bounds[1]]),
        frame.user([spec.bounds[2], spec.bounds[3]]),
    );
    let line_width = spec.line_width / frame.user_unit;
    if !line_width.is_finite() || line_width > 1e12 {
        return Err(PdfError::Invalid("Invalid PDF annotation stroke width"));
    }
    for point in quads.iter().flatten().chain(strokes.iter().flatten()) {
        if !valid_pdf_point(*point) {
            return Err(PdfError::Invalid("Invalid PDF annotation user coordinates"));
        }
        let margin = match spec.kind {
            PdfAnnotationKind::Squiggly => WAVE_AMPLITUDE_PT / frame.user_unit + line_width / 2.0,
            PdfAnnotationKind::Ink | PdfAnnotationKind::Underline | PdfAnnotationKind::Strikeout => line_width / 2.0,
            PdfAnnotationKind::Highlight if spec.paint.is_some() => line_width / 2.0,
            _ => 0.0,
        };
        rect[0] = rect[0].min(point[0] - margin);
        rect[1] = rect[1].min(point[1] - margin);
        rect[2] = rect[2].max(point[0] + margin);
        rect[3] = rect[3].max(point[1] + margin);
    }
    if !valid_pdf_point([rect[0], rect[1]])
        || !valid_pdf_point([rect[2], rect[3]])
        || rect[2] <= rect[0]
        || rect[3] <= rect[1]
    {
        return Err(PdfError::Invalid("Invalid PDF annotation rectangle"));
    }
    Ok(NativeGeometry {
        rect,
        quads,
        strokes,
        line_width,
    })
}

struct Appearance {
    stream: String,
    origin: Point,
}

impl Appearance {
    fn point(&mut self, [x, y]: Point, operation: &str) {
        writeln!(
            &mut self.stream,
            "{:.6} {:.6} {operation}",
            x - self.origin[0],
            y - self.origin[1]
        )
        .expect("writing appearance operators into a String cannot fail");
    }

    fn line_width(&mut self, width: f64) {
        writeln!(&mut self.stream, "{width:.6} w")
            .expect("writing appearance operators into a String cannot fail");
    }

    fn line(&mut self, start: Point, end: Point) {
        self.point(start, "m");
        self.point(end, "l");
        self.stream.push_str("S\n");
    }

    fn polygon(&mut self, points: &[Point]) {
        let Some((start, rest)) = points.split_first() else {
            return;
        };
        self.point(*start, "m");
        for point in rest {
            self.point(*point, "l");
        }
        self.stream.push_str("h\n");
    }
}

/// The AP Form XObject and default user-space geometry follow ONLYOFFICE
/// 17bd0351 SrcWriter/Annotation.cpp CTextMarkupAnnotation::SetAP/SetQuadPoints,
/// CInkAnnotation::SetInkList and CTextAnnotation::SetAP. The squiggle has a
/// bounded zig-zag path along the baseline, preserving text direction.
fn appearance(
    spec: &PdfAnnotationSpec,
    geometry: &NativeGeometry,
    user_unit: f64,
    budget: &mut usize,
) -> Result<Stream, PdfError> {
    let [red, green, blue] = spec.color;
    let stroke_opacity = spec.paint.as_ref().filter(|p| !p.inherit_opacity)
        .map_or(spec.opacity, |p| p.style.opacity);
    let mut state =
        dictionary! { "Type" => "ExtGState", "CA" => stroke_opacity, "ca" => spec.opacity };
    if spec.kind == PdfAnnotationKind::Highlight {
        state.set("BM", "Multiply");
    }
    let [left, bottom, right, top] = geometry.rect;
    let (width, height) = (right - left, top - bottom);
    let line_width = geometry.line_width;
    let mut ap = Appearance {
        stream: format!(
            "q\n/GS0 gs\n{red:.6} {green:.6} {blue:.6} rg\n{red:.6} {green:.6} {blue:.6} RG\n1 J 1 j\n"
        ),
        origin: [left, bottom],
    };
    if let Some(paint) = &spec.paint {
        if let Some([r, g, b]) = paint.color {
            writeln!(&mut ap.stream, "{r:.6} {g:.6} {b:.6} RG").expect("writing a String cannot fail");
        }
        paint.style.write_line_style(&mut ap.stream, line_width, user_unit);
    }
    for &[a, b, c, d] in &geometry.quads {
        if spec.kind == PdfAnnotationKind::Highlight {
            ap.polygon(&[a, b, d, c]);
            ap.stream.push_str(if spec.paint.is_some() { "B\n" } else { "f\n" });
            continue;
        }
        ap.line_width(line_width);
        if spec.kind == PdfAnnotationKind::Strikeout {
            ap.line(mix(c, a, 0.5), mix(d, b, 0.5));
            continue;
        }
        if spec.kind == PdfAnnotationKind::Underline {
            ap.line(c, d);
            continue;
        }
        // Use the bottom edge as the baseline. Follow the quad's own outward
        // normal so that rotation and reflections also transform the wave.
        let length = distance(c, d);
        if length <= f64::EPSILON {
            continue;
        }
        let mut normal = [(d[1] - c[1]) / length, (c[0] - d[0]) / length];
        if normal[0] * (a[0] - c[0]) + normal[1] * (a[1] - c[1]) > 0.0 {
            normal = [-normal[0], -normal[1]];
        }
        ap.point(c, "m");
        for step in 1..=8 {
            let [x, y] = mix(c, d, f64::from(step) / 8.0);
            let sign = if step % 2 == 1 { 1.0 } else { -1.0 };
            let offset = sign * WAVE_AMPLITUDE_PT / user_unit;
            ap.point([x + normal[0] * offset, y + normal[1] * offset], "l");
        }
        ap.stream.push_str("S\n");
    }
    if spec.kind == PdfAnnotationKind::Ink {
        ap.line_width(line_width);
        for stroke in &geometry.strokes {
            let Some((start, tail)) = stroke.split_first() else {
                continue;
            };
            ap.point(*start, "m");
            if tail.is_empty() {
                ap.point(*start, "l");
            }
            for point in tail {
                ap.point(*point, "l");
            }
            ap.stream.push_str("S\n");
        }
    }
    if spec.kind == PdfAnnotationKind::Text {
        let point = |x, y| [left + x * width, bottom + y * height];
        ap.stream.push_str("0.2 0.2 0.2 RG\n");
        ap.line_width(width.min(height) * 0.045);
        ap.polygon(&[
            point(0.08, 0.2),
            point(0.28, 0.2),
            point(0.28, 0.06),
            point(0.48, 0.2),
            point(0.92, 0.2),
            point(0.92, 0.92),
            point(0.08, 0.92),
        ]);
        ap.stream.push_str("B\n");
        for y in [0.42, 0.58, 0.74] {
            ap.line(point(0.24, y), point(0.76, y));
        }
    }
    ap.stream.push_str("Q\n");
    charge(budget, ap.stream.len())?;
    let resources = dictionary! { "ExtGState" => dictionary! { "GS0" => state } };
    Ok(Stream::new(
        dictionary! {
            "Type" => "XObject", "Subtype" => "Form", "FormType" => 1,
            "BBox" => vec![Object::Real(0.0), Object::Real(0.0), Object::Real(width), Object::Real(height)],
            "Resources" => resources,
        },
        ap.stream.into_bytes(),
    ))
}

pub(super) fn copy_dictionary(original: &Dictionary, budget: &mut usize) -> Result<Dictionary, PdfError> {
    let mut copy = Dictionary::new();
    for (key, value) in original.iter() {
        charge(
            budget,
            key.len().saturating_add(mem::size_of::<Vec<u8>>() * 2),
        )?;
        link_write::charge_inline(value, budget, 0)?;
        copy.set(key.clone(), value.clone());
    }
    Ok(copy)
}

// ISO 32000-1, 12.5.3, Table 165. Preserve independent print, rotation,
// zoom, NoView, read-only and contents-lock flags, including indirect values.
const HIDDEN: i64 = 1 << 1;
const READ_ONLY: i64 = 1 << 6;
const LOCKED: i64 = 1 << 7;
const LOCKED_CONTENTS: i64 = 1 << 9;

fn update_annotation_flags(
    document: &Document,
    dictionary: &mut Dictionary,
    spec: &PdfAnnotationSpec,
) -> Result<(), PdfError> {
    if spec.visible.is_none() && spec.locked.is_none() {
        return Ok(());
    }
    let mut flags = if dictionary.has(b"F") {
        dictionary.get_deref(b"F", document)?.as_i64()?
    } else if spec.replace_ordinal.is_some() {
        0
    } else {
        4
    };
    if let Some(visible) = spec.visible {
        flags = if visible { flags & !HIDDEN } else { flags | HIDDEN };
    }
    if let Some(locked) = spec.locked {
        flags = if locked { flags | LOCKED } else { flags & !LOCKED };
    }
    dictionary.set("F", flags);
    Ok(())
}

fn set_annotation(
    mut annotation: Dictionary,
    page: ObjectId,
    spec: &PdfAnnotationSpec,
    geometry: NativeGeometry,
    appearance: Option<ObjectId>,
    preserve_identity: bool,
) -> Dictionary {
    annotation.set("Type", "Annot");
    annotation.set("Subtype", spec.kind.subtype());
    annotation.set("P", page);
    if !preserve_identity || !annotation.has(b"NM") {
        annotation.set("NM", lopdf::text_string(&spec.id));
    }
    if !annotation.has(b"F") {
        annotation.set("F", 4);
    }
    annotation.set(
        "Rect",
        geometry
            .rect
            .into_iter()
            .map(Object::Real)
            .collect::<Vec<_>>(),
    );
    annotation.set("Contents", lopdf::text_string(&spec.content));
    mentions::write(&mut annotation, &spec.mentions);
    annotation.set("T", lopdf::text_string(&spec.author));
    if let Some(appearance) = appearance {
        annotation.set(
            "C",
            spec.color.into_iter().map(Object::Real).collect::<Vec<_>>(),
        );
        annotation.set("CA", spec.opacity);
        let width = geometry.line_width;
        annotation.set(
            "BS",
            dictionary! { "Type" => "Border", "W" => width, "S" => "S" },
        );
        annotation.set("AP", dictionary! { "N" => appearance });
        annotation.remove(b"AS");
    }
    if spec.kind.is_text_markup() {
        annotation.set(
            "QuadPoints",
            point_values(geometry.quads.into_iter().flatten()),
        );
    } else if spec.kind == PdfAnnotationKind::Ink {
        annotation.set(
            "InkList",
            geometry
                .strokes
                .into_iter()
                .map(|stroke| Object::Array(point_values(stroke.into_iter())))
                .collect::<Vec<_>>(),
        );
    } else if spec.kind == PdfAnnotationKind::Text {
        if !annotation.has(b"Name") {
            annotation.set("Name", "Comment");
        }
        if !annotation.has(b"Open") {
            annotation.set("Open", false);
        }
        if let Some(state) = spec.review_state {
            annotation.set("StateModel", lopdf::text_string("Review"));
            annotation.set("State", lopdf::text_string(state.name()));
            annotation.set("F", 2 | 8 | 16);
        }
    }
    annotation
}

fn resolve_stamp_update(
    document: &Document,
    original: &Dictionary,
    spec: &PdfAnnotationSpec,
) -> Result<Option<(&'static stamp::Preset, Option<String>)>, PdfError> {
    let own = stamp::own_preset(document, original);
    let source_name = stamp::name(document, original).unwrap_or("Draft");
    let requested = spec.stamp_name.as_deref();
    if spec.replace_ordinal.is_some()
        && own.is_none()
        && requested.is_none_or(|name| name == source_name)
    {
        let original_color = color(document, original, PdfAnnotationKind::Stamp);
        let original_opacity = scalar(document, original, b"CA")
            .unwrap_or(1.0)
            .clamp(0.0, 1.0);
        let style_changed = spec.stamp_date.is_some()
            || (spec.opacity - original_opacity).abs() > 1e-8
            || spec
                .color
                .iter()
                .zip(original_color)
                .any(|(a, b)| (a - b).abs() > 1e-8);
        if !style_changed {
            return Ok(None);
        }
        if requested.and_then(stamp::find).is_none() {
            return Err(PdfError::Invalid(
                "Changing the appearance of an imported PDF stamp requires a built-in preset",
            ));
        }
    }
    let preset = match requested {
        Some(name) => stamp::find(name),
        None => own,
    }
    .ok_or(PdfError::Invalid("Unknown built-in PDF stamp preset"))?;
    let date = if preset.dated() {
        spec.stamp_date
            .clone()
            .or_else(|| stamp::date(document, original).map(str::to_owned))
    } else if spec.stamp_date.is_some() {
        return Err(PdfError::Invalid(
            "A date is only supported on dated PDF stamp presets",
        ));
    } else {
        None
    };
    Ok(Some((preset, date)))
}

struct AnnotationEntry {
    page: usize,
    ordinal: usize,
    object: Option<ObjectId>,
    kind: Option<PdfAnnotationKind>,
    is_popup: bool,
    popup: Option<ObjectId>,
}

struct AnnotationGraph {
    entries: Vec<AnnotationEntry>,
    by_slot: BTreeMap<(usize, usize), usize>,
    by_object: BTreeMap<ObjectId, Vec<usize>>,
    dependents: BTreeMap<ObjectId, Vec<usize>>,
}

impl AnnotationGraph {
    fn new(document: &Document, page_ids: &[ObjectId]) -> Result<Self, PdfError> {
        let mut graph = Self {
            entries: Vec::new(),
            by_slot: BTreeMap::new(),
            by_object: BTreeMap::new(),
            dependents: BTreeMap::new(),
        };
        let mut remaining = MAX_ANNOTATION_SLOTS;
        for (page, &id) in page_ids.iter().enumerate() {
            let Some(annotations) = array(document, document.get_dictionary(id)?, b"Annots") else {
                continue;
            };
            charge(&mut remaining, annotations.len())?;
            for (ordinal, value) in annotations.iter().enumerate() {
                let Ok((object, Object::Dictionary(annotation))) = document.dereference(value)
                else {
                    continue;
                };
                let Some(subtype) = subtype(document, annotation) else {
                    continue;
                };
                let is_popup = subtype == b"Popup";
                let parent = if is_popup {
                    ref_id(document, annotation, b"Parent")
                } else if subtype == b"Link" || subtype == b"Widget" {
                    None
                } else {
                    ref_id(document, annotation, b"IRT")
                };
                let index = graph.entries.len();
                let kind = PdfAnnotationKind::from_subtype(subtype);
                graph.entries.push(AnnotationEntry {
                    page,
                    ordinal,
                    object,
                    kind,
                    is_popup,
                    popup: ref_id(document, annotation, b"Popup"),
                });
                graph.by_slot.insert((page, ordinal), index);
                if let Some(object) = object {
                    graph.by_object.entry(object).or_default().push(index);
                }
                if let Some(parent) = parent {
                    graph.dependents.entry(parent).or_default().push(index);
                }
            }
        }
        Ok(graph)
    }

    fn entry(&self, page: usize, ordinal: usize) -> Result<&AnnotationEntry, PdfError> {
        self.by_slot
            .get(&(page, ordinal))
            .map(|&index| &self.entries[index])
            .ok_or(PdfError::Invalid("Unknown PDF annotation index"))
    }

    fn candidates<'a>(&self, entries: &'a [usize], page: usize, all_pages: bool) -> &'a [usize] {
        if all_pages {
            return entries;
        }
        let start = entries.partition_point(|&index| self.entries[index].page < page);
        let end = entries.partition_point(|&index| self.entries[index].page <= page);
        &entries[start..end]
    }

    fn remove_slots(&self, plans: &[PdfPageSpec]) -> Result<Vec<BTreeSet<usize>>, PdfError> {
        let mut removed = vec![false; self.entries.len()];
        let mut count = self
            .by_object
            .iter()
            .map(|(&id, refs)| (id, refs.len()))
            .collect::<BTreeMap<_, _>>();
        let mut queue = VecDeque::new();
        let mut cascaded = BTreeSet::new();
        for (page, plan) in plans.iter().enumerate() {
            for &ordinal in &plan.remove_annotation_ordinals {
                let entry = self.entry(page, ordinal)?;
                if entry.kind.is_none() {
                    return Err(PdfError::Invalid(
                        "Only supported PDF markup may be removed",
                    ));
                }
                let index = self.by_slot[&(page, ordinal)];
                if removed[index] {
                    return Err(PdfError::Invalid("Repeated PDF annotation index"));
                }
                removed[index] = true;
                queue.push_back(index);
            }
        }
        while let Some(index) = queue.pop_front() {
            let entry = &self.entries[index];
            let mut last_occurrence = entry.object.is_none();
            if let Some(object) = entry.object {
                let remaining = count
                    .get_mut(&object)
                    .expect("object references were indexed");
                *remaining -= 1;
                last_occurrence = *remaining == 0;
                if let Some(dependents) = self.dependents.get(&object) {
                    let scope = if last_occurrence {
                        None
                    } else {
                        Some(entry.page)
                    };
                    if cascaded.insert((object, scope, false)) {
                        for &dependent in self.candidates(dependents, entry.page, last_occurrence) {
                            if !removed[dependent] {
                                removed[dependent] = true;
                                queue.push_back(dependent);
                            }
                        }
                    }
                }
            }
            if let Some(popup_id) = entry.popup
                && let Some(popup) = self.by_object.get(&popup_id)
            {
                let scope = if last_occurrence {
                    None
                } else {
                    Some(entry.page)
                };
                if cascaded.insert((popup_id, scope, true)) {
                    for &dependent in self.candidates(popup, entry.page, last_occurrence) {
                        if self.entries[dependent].is_popup && !removed[dependent] {
                            removed[dependent] = true;
                            queue.push_back(dependent);
                        }
                    }
                }
            }
        }
        let mut pages = vec![BTreeSet::new(); plans.len()];
        let mut remaining = MAX_ANNOTATIONS;
        for (entry, remove) in self.entries.iter().zip(removed) {
            if remove {
                charge(&mut remaining, 1)?;
                pages[entry.page].insert(entry.ordinal);
            }
        }
        Ok(pages)
    }
}

pub(super) struct WriteBudget {
    objects: u32,
    point_count: usize,
    text_bytes: usize,
    pub(super) copy_bytes: usize,
    pub(super) ap_bytes: usize,
}

impl WriteBudget {
    fn new(document: &Document) -> Self {
        Self {
            objects: document.max_id,
            point_count: MAX_TOTAL_POINTS,
            text_bytes: MAX_TOTAL_TEXT_BYTES,
            copy_bytes: MAX_COPY_BYTES,
            ap_bytes: MAX_AP_BYTES,
        }
    }

    pub(super) fn object_id(&mut self) -> Result<ObjectId, PdfError> {
        self.objects = self.objects.checked_add(1).ok_or(PdfError::Limit)?;
        Ok((self.objects, 0))
    }

    fn validate_name(&mut self, spec: &PdfAnnotationSpec) -> Result<(), PdfError> {
        if spec.id.trim().is_empty()
            || spec.id.len() > MAX_ID_BYTES
            || spec.author.len() > MAX_AUTHOR_BYTES
            || spec.content.len() > MAX_CONTENT_BYTES
            || spec
                .parent_id
                .as_ref()
                .is_some_and(|id| id.trim().is_empty() || id.len() > MAX_ID_BYTES)
        {
            return Err(PdfError::Invalid("Invalid PDF annotation identity or text"));
        }
        if !spec.mentions.is_empty() && (spec.kind != PdfAnnotationKind::Text || spec.review_state.is_some()
            || !mentions::valid(&spec.content, &spec.mentions))
        {
            return Err(PdfError::Invalid("Invalid PDF annotation mentions"));
        }
        if let Some(asset) = &spec.stamp_image_asset_id
            && (asset.is_empty() || asset.len() > MAX_ID_BYTES || spec.kind != PdfAnnotationKind::Stamp
                || spec.stamp_name.as_deref() != Some(image_stamp::NAME) || spec.stamp_date.is_some()
                || spec.replace_ordinal.is_some() || spec.state_only)
        {
            return Err(PdfError::Invalid("Invalid PDF image stamp resource"));
        }
        if spec.kind != PdfAnnotationKind::Stamp
            && (spec.stamp_name.is_some() || spec.stamp_date.is_some())
            || spec
                .stamp_name
                .as_deref()
                .is_some_and(|name| !stamp::valid_name(name))
            || spec
                .stamp_date
                .as_deref()
                .is_some_and(|date| !stamp::valid_date(date))
        {
            return Err(PdfError::Invalid("Invalid PDF stamp name or date"));
        }
        charge(
            &mut self.text_bytes,
            spec.id.len()
                + spec.content.len()
                + mentions::cost(&spec.mentions)
                + spec.author.len()
                + spec.parent_id.as_ref().map_or(0, String::len)
                + spec.stamp_image_asset_id.as_ref().map_or(0, String::len)
                + spec.stamp_name.as_ref().map_or(0, String::len)
                + spec.stamp_date.as_ref().map_or(0, String::len),
        )
    }
}

struct AnnotationPage {
    page: ObjectId,
    removed: BTreeSet<usize>,
    replaced: BTreeMap<usize, ObjectId>,
    additions: Vec<ObjectId>,
    order: Vec<usize>,
    copied: Option<Vec<Object>>,
}

#[derive(Clone, Copy)]
enum ParentReference {
    Object(ObjectId),
    Direct(usize),
}

fn dictionary_at<'doc>(
    document: &'doc Document,
    annotations: &'doc [Object],
    ordinal: usize,
) -> Result<&'doc Dictionary, PdfError> {
    Ok(document
        .dereference(
            annotations
                .get(ordinal)
                .ok_or(PdfError::Invalid("Unknown PDF annotation index"))?,
        )?
        .1
        .as_dict()?)
}

fn parent_object(
    document: &Document,
    annotations: &[Object],
    page: &mut AnnotationPage,
    reference: ParentReference,
    objects: &mut BTreeMap<ObjectId, Object>,
    budget: &mut WriteBudget,
) -> Result<ObjectId, PdfError> {
    match reference {
        ParentReference::Object(id) => Ok(id),
        ParentReference::Direct(ordinal) => {
            if let Some(&id) = page.replaced.get(&ordinal) {
                return Ok(id);
            }
            let mut annotation = copy_dictionary(
                dictionary_at(document, annotations, ordinal)?,
                &mut budget.copy_bytes,
            )?;
            annotation.set("P", page.page);
            let id = budget.object_id()?;
            objects.insert(id, annotation.into());
            page.replaced.insert(ordinal, id);
            Ok(id)
        }
    }
}

fn validate_reply_chain(
    document: &Document,
    changed: &BTreeMap<ObjectId, Object>,
    reply: ObjectId,
) -> Result<(), PdfError> {
    let mut current = reply;
    let mut seen = BTreeSet::new();
    for _ in 0..128 {
        if !seen.insert(current) {
            return Err(PdfError::Invalid("Cyclic PDF annotation reply"));
        }
        let object = changed
            .get(&current)
            .or_else(|| document.get_object(current).ok());
        let Some(annotation) = object.and_then(|value| value.as_dict().ok()) else {
            return Ok(());
        };
        let Ok(parent) = annotation.get(b"IRT").and_then(Object::as_reference) else {
            return Ok(());
        };
        current = if changed.contains_key(&parent) {
            parent
        } else {
            document
                .dereference(&Object::Reference(parent))
                .ok()
                .and_then(|(id, _)| id)
                .unwrap_or(parent)
        };
    }
    Err(PdfError::Limit)
}

fn plan_page(
    document: &Document,
    graph: &AnnotationGraph,
    page_index: usize,
    page_id: ObjectId,
    plan: &PdfPageSpec,
    removed: BTreeSet<usize>,
    objects: &mut BTreeMap<ObjectId, Object>,
    budget: &mut WriteBudget,
    images: &mut image_stamp::Images<'_, '_>,
) -> Result<AnnotationPage, PdfError> {
    let (annotations, direct) = link_write::annotation_list(document, page_id)?;
    let names = annotation_names(
        document,
        annotations,
        plan.source_index.unwrap_or(page_index),
    )?;
    let mut page = AnnotationPage {
        page: page_id,
        removed,
        replaced: BTreeMap::new(),
        additions: Vec::new(),
        order: Vec::new(),
        copied: None,
    };
    let mut ids = BTreeMap::new();
    for (ordinal, id) in &names {
        if page.removed.contains(ordinal) {
            continue;
        }
        let entry = graph.entry(page_index, *ordinal)?;
        ids.insert(
            id.as_str(),
            entry
                .object
                .map_or(ParentReference::Direct(*ordinal), ParentReference::Object),
        );
    }
    let mut assigned = Vec::new();
    let mut edited_ids = BTreeSet::new();
    for spec in &plan.annotations {
        budget.validate_name(spec)?;
        if !edited_ids.insert(spec.id.as_str()) {
            return Err(PdfError::Invalid("Repeated PDF annotation identifier"));
        }
        if spec.parent_id.is_some() && spec.kind != PdfAnnotationKind::Text {
            return Err(PdfError::Invalid(
                "Only text notes may be authored as replies",
            ));
        }
        if spec.review_state.is_some()
            && (spec.parent_id.is_none() || spec.replace_ordinal.is_some())
        {
            return Err(PdfError::Invalid("Invalid PDF review reply"));
        }
        let id = if let Some(ordinal) = spec.replace_ordinal {
            let entry = graph.entry(page_index, ordinal)?;
            if entry.kind != Some(spec.kind)
                || page.removed.contains(&ordinal)
                || names.get(&ordinal).map(String::as_str) != Some(spec.id.as_str())
                || page.replaced.contains_key(&ordinal)
            {
                return Err(PdfError::Invalid(
                    "Invalid or conflicting PDF annotation update",
                ));
            }
            let id = if let Some(id) = entry.object {
                let references = &graph.by_object[&id];
                if references.len() > 1 {
                    return Err(PdfError::Invalid(
                        "Cannot change an annotation shared by multiple slots",
                    ));
                }
                id
            } else {
                budget.object_id()?
            };
            page.replaced.insert(ordinal, id);
            id
        } else {
            if ids.contains_key(spec.id.as_str()) {
                return Err(PdfError::Invalid("Duplicate PDF annotation identifier"));
            }
            let id = budget.object_id()?;
            page.additions.push(id);
            id
        };
        ids.insert(&spec.id, ParentReference::Object(id));
        assigned.push((id, spec));
    }
    if ids.len() > MAX_PAGE_ANNOTATIONS {
        return Err(PdfError::Limit);
    }
    if !plan.annotation_order.is_empty() {
        let mut slots = BTreeMap::new();
        for (&ordinal, name) in &names {
            if !page.removed.contains(&ordinal) {
                slots.insert(name.as_str(), ordinal);
            }
        }
        let additions = plan.annotations.iter().filter(|spec| spec.replace_ordinal.is_none());
        for (index, spec) in additions.enumerate() {
            if spec.review_state.is_none() {
                slots.insert(spec.id.as_str(), annotations.len() + index);
            }
        }
        for id in &plan.annotation_order {
            let slot = slots.remove(id.as_str()).ok_or(PdfError::Invalid(
                "Unknown or repeated PDF annotation order entry",
            ))?;
            page.order.push(slot);
        }
    }
    let mut reply_ids = Vec::new();
    // Build all identities before resolving replies, allowing order-independent
    // insertion of notes and replies in one page transaction.
    let frame = if assigned.is_empty() {
        None
    } else {
        Some(PageFrame::new(document, page_id)?)
    };
    for (id, spec) in assigned {
        let frame = frame.ok_or(PdfError::Invalid("Missing PDF annotation frame"))?;
        let mut original = if let Some(ordinal) = spec.replace_ordinal {
            copy_dictionary(
                dictionary_at(document, annotations, ordinal)?,
                &mut budget.copy_bytes,
            )?
        } else {
            Dictionary::new()
        };
        update_annotation_flags(document, &mut original, spec)?;
        if spec.state_only {
            if spec.replace_ordinal.is_none() || spec.review_state.is_some()
                || (spec.visible.is_none() && spec.locked.is_none())
            {
                return Err(PdfError::Invalid("Invalid PDF annotation flags update"));
            }
            original.set("P", page_id);
            objects.insert(id, original.into());
            continue;
        }
        let geometry = annotation_geometry(frame, spec, &mut budget.point_count)?;
        let stamp_update = if spec.kind == PdfAnnotationKind::Stamp && spec.stamp_image_asset_id.is_none() {
            resolve_stamp_update(document, &original, spec)?
        } else {
            None
        };
        let placement = if matches!(spec.kind, PdfAnnotationKind::Stamp | PdfAnnotationKind::Text) {
            spec.frame.map(|transform| {
                let [l, t, r, b] = transform.bounds;
                let basis = point_bounds(frame.user([l, t]), frame.user([r, b]));
                stamp_transform::Placement::new(transform, frame.rotation(), basis, geometry.rect)
            }).transpose()?
        } else {
            None
        };
        let appearance = if spec.review_state.is_some() {
            None
        } else if spec.kind == PdfAnnotationKind::Text && spec.parent_id.is_none() {
            let imported = spec.replace_ordinal.is_some() && original.has(b"AP")
                && !original.has(b"OfficeViewerNoteIcon");
            let same_style = (scalar(document, &original, b"CA").unwrap_or(1.0).clamp(0.0, 1.0) - spec.opacity).abs() <= 1e-8
                && color(document, &original, spec.kind).iter().zip(spec.color).all(|(a, b)| (a - b).abs() <= 1e-8);
            if imported && same_style {
                let active = spec.frame.is_some_and(|p| p.angle != 0.0 || p.flip_x || p.flip_y);
                stamp_transform::imported(document, &mut original, placement.filter(|_| active), objects, budget)?;
                None
            } else if spec.replace_ordinal.is_some() && !original.has(b"AP") && same_style && placement.is_none() {
                // Preserve viewer-defined note icons during plain moves and text edits.
                None
            } else {
                original.remove(b"OfficeViewerStampSourceAP");
                original.set("OfficeViewerNoteIcon", true);
                let rect = placement.map_or(geometry.rect, |p| {
                    let [w, h] = p.size();
                    [0.0, 0.0, w, h]
                });
                let icon = NativeGeometry {
                    rect, line_width: geometry.line_width, quads: Vec::new(), strokes: Vec::new(),
                };
                let mut normal = appearance(spec, &icon, frame.user_unit, &mut budget.ap_bytes)?;
                if let Some(placement) = placement {
                    normal.dict.set("Matrix", [1.0, 0.0, 0.0, 1.0, 0.0, 0.0].map(Object::Real).to_vec());
                    placement.preset(&mut normal)?;
                }
                Some(normal)
            }
        } else if spec.kind == PdfAnnotationKind::Stamp {
            if let Some(asset) = &spec.stamp_image_asset_id {
                let [left, bottom, right, top] = geometry.rect;
                let size = placement.map_or([right - left, top - bottom], |p| p.size());
                let mut normal = images.appearance(asset, size, frame.rotation(), spec.opacity, objects, budget)?;
                if let Some(placement) = placement {
                    placement.preset(&mut normal)?;
                }
                Some(normal)
            } else if let Some((preset, date)) = &stamp_update {
                original.remove(b"OfficeViewerStampSourceAP");
                let [left, bottom, right, top] = geometry.rect;
                let size = placement.map_or([right - left, top - bottom], |p| p.size());
                let mut normal = stamp::appearance(
                    preset,
                    size,
                    frame.rotation(),
                    spec.color,
                    spec.opacity,
                    &spec.author,
                    date.as_deref(),
                    &spec.content,
                    &mut budget.ap_bytes,
                )?;
                let fonts = normal.dict.get_mut(b"Resources")?.as_dict_mut()?.get_mut(b"Font")?;
                crate::content::content_objects::externalize_font(fonts, 0, &mut |stream| {
                    // Font subsetting already charged the appearance byte budget.
                    let id = budget.object_id()?;
                    objects.insert(id, Object::Stream(stream));
                    Ok(id)
                })?;
                if let Some(placement) = placement {
                    placement.preset(&mut normal)?;
                }
                charge(&mut budget.ap_bytes, normal.content.len())?;
                Some(normal)
            } else {
                let active = spec.frame.is_some_and(|p| p.angle != 0.0 || p.flip_x || p.flip_y);
                stamp_transform::imported(
                    document, &mut original, placement.filter(|_| active), objects, budget,
                )?;
                None
            }
        } else {
            Some(appearance(spec, &geometry, frame.user_unit, &mut budget.ap_bytes)?)
        };
        let appearance_id = if let Some(appearance) = appearance {
            let appearance_id = budget.object_id()?;
            objects.insert(appearance_id, appearance.into());
            Some(appearance_id)
        } else {
            None
        };
        let mut annotation = set_annotation(
            original,
            page_id,
            spec,
            geometry,
            appearance_id,
            spec.replace_ordinal.is_some(),
        );
        if let Some(paint) = &spec.paint {
            paint.write(&mut annotation, frame, spec.line_width / frame.user_unit);
        } else {
            annotation.remove(b"OfficeViewerAnnotationStroke");
        }
        if let Some(placement) = spec.frame {
            placement.write(&mut annotation, frame);
        } else {
            annotation.remove(b"OfficeViewerAnnotationFrame");
        }
        if spec.stamp_image_asset_id.is_some() {
            annotation.set("Name", Object::Name(image_stamp::NAME.as_bytes().into()));
            annotation.set("Rotate", frame.rotation());
        }
        if let Some((preset, date)) = stamp_update {
            stamp::set_name(&mut annotation, preset, frame.rotation(), date.as_deref());
        }
        if let Some(parent) = &spec.parent_id {
            let reference = ids
                .get(parent.as_str())
                .copied()
                .ok_or(PdfError::Invalid("Unknown PDF reply parent"))?;
            let parent_id =
                parent_object(document, annotations, &mut page, reference, objects, budget)?;
            annotation.set("IRT", parent_id);
            annotation.set("RT", "R");
            reply_ids.push(id);
        }
        objects.insert(id, annotation.into());
    }
    for id in reply_ids {
        validate_reply_chain(document, objects, id)?;
    }
    if !direct {
        charge(
            &mut budget.copy_bytes,
            annotations.len().saturating_mul(mem::size_of::<Object>()),
        )?;
        let mut copied = Vec::new();
        copied
            .try_reserve_exact(annotations.len().saturating_add(page.additions.len()))
            .map_err(|_| PdfError::Limit)?;
        for (ordinal, value) in annotations.iter().enumerate() {
            if page.removed.contains(&ordinal) || page.replaced.contains_key(&ordinal) {
                copied.push(Object::Null);
            } else {
                link_write::charge_inline(value, &mut budget.copy_bytes, 0)?;
                copied.push(value.clone());
            }
        }
        page.copied = Some(copied);
    }
    Ok(page)
}

/// Write native markup annotations after link edits and compact the edited
/// Annots arrays only after resolving every original ordinal. Replies and popups follow the same cascade
/// as ONLYOFFICE `PdfEditor.cpp::DeleteAnnot` at fixed commit 17bd0351.
#[cfg(test)]
pub(crate) fn write_annotations(
    document: &mut Document,
    page_ids: &[ObjectId],
    plans: &[PdfPageSpec],
) -> Result<(), PdfError> {
    write_annotations_with_images(document, page_ids, plans, &mut ImageAssets::new(&[], &[], 0)?, &mut BTreeMap::new())
}

pub(crate) fn write_annotations_with_images(
    document: &mut Document,
    page_ids: &[ObjectId],
    plans: &[PdfPageSpec],
    assets: &mut ImageAssets<'_>,
    created: &mut BTreeMap<String, NativeImage>,
) -> Result<(), PdfError> {
    let mut images = image_stamp::Images { assets, created, minimum_version: None };
    if page_ids.len() != plans.len() {
        return Err(PdfError::Invalid(
            "PDF annotation plan does not match page count",
        ));
    }
    let mut remaining = MAX_ANNOTATIONS;
    let mut remaining_order = MAX_ANNOTATIONS;
    for plan in plans {
        if plan.annotation_order.len() > MAX_PAGE_ANNOTATIONS {
            return Err(PdfError::Limit);
        }
        charge(&mut remaining_order, plan.annotation_order.len())?;
        let count = plan
            .annotations
            .len()
            .saturating_add(plan.remove_annotation_ordinals.len());
        if count > MAX_PAGE_ANNOTATIONS {
            return Err(PdfError::Limit);
        }
        charge(&mut remaining, count)?;
    }
    if remaining == MAX_ANNOTATIONS && remaining_order == MAX_ANNOTATIONS {
        return Ok(());
    }
    let graph = AnnotationGraph::new(document, page_ids)?;
    let removed = graph.remove_slots(plans)?;
    let edited = plans
        .iter()
        .map(|plan| plan.annotations.len())
        .sum::<usize>();
    let deleted = removed.iter().map(BTreeSet::len).sum::<usize>();
    if edited.saturating_add(deleted) > MAX_ANNOTATIONS {
        return Err(PdfError::Limit);
    }
    let retained = graph
        .entries
        .iter()
        .filter(|entry| entry.kind.is_some() && !removed[entry.page].contains(&entry.ordinal))
        .count();
    let added = plans
        .iter()
        .flat_map(|plan| &plan.annotations)
        .filter(|spec| spec.replace_ordinal.is_none())
        .count();
    if retained.saturating_add(added) > MAX_ANNOTATIONS {
        return Err(PdfError::Limit);
    }
    let mut budget = WriteBudget::new(document);
    let mut objects = BTreeMap::new();
    let mut pages = Vec::new();
    for (page_index, ((&page_id, plan), removed)) in
        page_ids.iter().zip(plans).zip(removed).enumerate()
    {
        if removed.is_empty() && plan.annotations.is_empty() && plan.annotation_order.is_empty() {
            continue;
        }
        pages.push(plan_page(
            document,
            &graph,
            page_index,
            page_id,
            plan,
            removed,
            &mut objects,
            &mut budget,
            &mut images,
        )?);
    }
    // Prepare arrays before publishing the new appearance objects or dictionaries.
    for page in &pages {
        if page.copied.is_none() && !page.additions.is_empty() {
            document
                .get_dictionary_mut(page.page)?
                .get_mut(b"Annots")?
                .as_array_mut()?
                .try_reserve_exact(page.additions.len())
                .map_err(|_| PdfError::Limit)?;
        }
    }
    if plans.iter().flat_map(|plan| &plan.annotations).any(|spec| spec.locked == Some(true)) {
        let version = document.version.split_once('.').and_then(|(major, minor)| {
            Some((major.parse::<u8>().ok()?, minor.parse::<u8>().ok()?))
        });
        if version.is_none_or(|version| version < (1, 4)) {
            document.version = "1.4".into();
        }
    }
    if let Some((major, minor)) = images.minimum_version {
        let version = document.version.split_once('.').and_then(|(a, b)| Some((a.parse::<u8>().ok()?, b.parse::<u8>().ok()?)));
        if version.is_none_or(|current| current < (major, minor)) {
            document.version = format!("{major}.{minor}");
        }
    }
    document.max_id = budget.objects;
    document.objects.extend(objects);
    for page in pages {
        let dictionary = document.get_dictionary_mut(page.page)?;
        let mut annotations = if let Some(copied) = page.copied {
            copied
        } else {
            mem::take(dictionary.get_mut(b"Annots")?.as_array_mut()?)
        };
        for ordinal in page.removed {
            annotations[ordinal] = Object::Null;
        }
        for (ordinal, id) in page.replaced {
            annotations[ordinal] = Object::Reference(id);
        }
        annotations.extend(page.additions.into_iter().map(Object::Reference));
        if !page.order.is_empty() {
            // Resolve before compacting. Move owned entries, including direct dictionaries, exactly once.
            let ordered: Vec<_> = page.order.iter()
                .map(|&slot| mem::replace(&mut annotations[slot], Object::Null))
                .collect();
            let mut destinations = page.order;
            destinations.sort_unstable();
            for (slot, object) in destinations.into_iter().zip(ordered) {
                annotations[slot] = object;
            }
        }
        annotations.retain(|annotation| !matches!(annotation, Object::Null));
        dictionary.set("Annots", annotations);
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use lopdf::{self, Document, Object, ObjectId, Stream, dictionary};

    use super::{
        PageFrame, PdfAnnotationFrame, PdfAnnotationKind, PdfAnnotationPaint, PdfAnnotationReviewState,
        PdfAnnotationSpec, PdfDividerStrokeStyle, corners, read_annotations, read_string, scalar, write_annotations,
    };
    use crate::document::page_tree::{self, PdfError, PdfPageSpec};

    const WORKING_BYTES: usize = 16 * 1024 * 1024;
    const OUTPUT_BYTES: usize = 512 * 1024;

    fn rectangle(values: [i32; 4]) -> Vec<Object> {
        values.into_iter().map(Object::from).collect()
    }

    struct Fixture {
        document: Document,
        pages: [ObjectId; 2],
        parent: ObjectId,
        popup: ObjectId,
        reply: ObjectId,
        cross_reply: ObjectId,
        widget: ObjectId,
        square: ObjectId,
    }

    fn fixture() -> Fixture {
        let mut document = Document::with_version("1.7");
        let pages = document.new_object_id();
        let first = document.new_object_id();
        let second = document.new_object_id();
        let parent = document.new_object_id();
        let popup = document.add_object(dictionary! {
            "Type" => "Annot", "Subtype" => "Popup", "P" => first, "Parent" => parent,
            "Rect" => rectangle([40, 80, 130, 160]),
        });
        let link = document.add_object(dictionary! {
            "Type" => "Annot", "Subtype" => "Link", "P" => first, "Rect" => rectangle([23, 40, 67, 60]),
            "Dest" => vec![Object::Reference(second), Object::from("Fit")],
        });
        let note = |page| {
            dictionary! {
                "Type" => "Annot", "Subtype" => "Text", "P" => page, "Rect" => rectangle([40, 50, 60, 70]),
            }
        };
        let mut reply = note(first);
        reply.set("IRT", parent);
        reply.set("NM", lopdf::text_string("reply"));
        let reply = document.add_object(reply);
        let mut cross = note(second);
        cross.set("IRT", parent);
        let cross_reply = document.add_object(cross);
        let widget = document.add_object(
            dictionary! { "Type" => "Annot", "Subtype" => "Widget", "FT" => "Tx", "P" => first },
        );
        let square = document
            .add_object(dictionary! { "Type" => "Annot", "Subtype" => "Square", "P" => first });
        let mut annotation = note(first);
        annotation.set("NM", lopdf::text_string("imported-note"));
        annotation.set("Contents", lopdf::text_string("original"));
        annotation.set("Popup", popup);
        annotation.set("VendorExtension", "preserved");
        document.objects.insert(parent, annotation.into());
        let shared = document.add_object(
            [link, parent, popup, reply, widget, square]
                .into_iter()
                .map(Object::Reference)
                .collect::<Vec<_>>(),
        );
        document.objects.insert(first, dictionary! {
            "Type" => "Page", "Parent" => pages, "Annots" => shared, "UserUnit" => 2, "Rotate" => 90,
            "MediaBox" => rectangle([0, 0, 240, 360]), "CropBox" => rectangle([20, 30, 220, 330]),
        }.into());
        document.objects.insert(second, dictionary! {
            "Type" => "Page", "Parent" => pages, "Annots" => vec![Object::Reference(cross_reply)],
            "MediaBox" => rectangle([0, 0, 240, 360]), "CropBox" => rectangle([20, 30, 220, 330]),
        }.into());
        document.objects.insert(pages, dictionary! { "Type" => "Pages", "Count" => 2, "Kids" => vec![Object::Reference(first), Object::Reference(second)] }.into());
        let root = document.add_object(dictionary! { "Type" => "Catalog", "Pages" => pages });
        document.trailer.set("Root", root);
        Fixture {
            document,
            pages: [first, second],
            parent,
            popup,
            reply,
            cross_reply,
            widget,
            square,
        }
    }

    fn spec(id: &str, kind: PdfAnnotationKind) -> PdfAnnotationSpec {
        let bounds = [0.2, 0.25, 0.5, 0.4];
        PdfAnnotationSpec {
            paint: None,
            frame: None,
            visible: None,
            locked: None,
            state_only: false,
            id: id.into(),
            kind,
            color: [0.25, 0.5, 0.75],
            opacity: 0.5,
            line_width: 2.0,
            bounds,
            quads: if kind.is_text_markup() {
                vec![corners(bounds)]
            } else {
                Vec::new()
            },
            strokes: if kind == PdfAnnotationKind::Ink {
                vec![vec![[0.2, 0.3], [0.4, 0.35], [0.5, 0.4]], vec![[0.3, 0.3]]]
            } else {
                Vec::new()
            },
            content: "notes".into(),
            mentions: Vec::new(),
            author: "author".into(),
            stamp_image_asset_id: None,
            stamp_name: None,
            stamp_date: None,
            replace_ordinal: None,
            parent_id: None,
            review_state: None,
        }
    }

    fn pdf_bytes(document: &mut Document) -> Vec<u8> {
        let mut bytes = Vec::new();
        document
            .save_to(&mut bytes)
            .expect("serialize native PDF fixture");
        bytes
    }

    fn native_ids(document: &Document, page: ObjectId) -> Vec<ObjectId> {
        document
            .get_dictionary(page)
            .expect("retained page")
            .get_deref(b"Annots", document)
            .expect("retained annotation list")
            .as_array()
            .expect("page annotation array")
            .iter()
            .map(|entry| entry.as_reference().expect("native annotation references"))
            .collect()
    }

    #[test]
    fn imported_dash_uses_page_units_and_respects_border_precedence() {
        let Fixture { mut document, pages, .. } = fixture();
        let frame = PageFrame::new(&document, pages[0]).expect("scaled page");
        let dash = document.add_object(vec![Object::from(3), Object::from(1)]);
        let mut owner = dictionary! {
            "Border" => vec![0.into(), 0.into(), 1.into(), Object::Reference(dash)],
        };
        let read = |owner: &lopdf::Dictionary| {
            PdfAnnotationPaint::native_dash(&document, owner, frame, PdfAnnotationKind::Ink)
        };
        assert_eq!(read(&owner).expect("legacy dash").style.dash, vec![6.0, 2.0]);
        owner.set("BS", dictionary! { "S" => "S" });
        assert!(read(&owner).is_none());
        owner.set("BS", dictionary! { "S" => "D", "D" => vec![Object::from(2), Object::from(0), Object::from(4)] });
        assert_eq!(read(&owner).expect("BS dash").style.dash, vec![4.0, 0.0, 8.0]);
        assert!(PdfAnnotationPaint::native_dash(&document, &owner, frame, PdfAnnotationKind::Highlight).is_none());
        for invalid in [vec![-1, 2], vec![0, 0], vec![1; 33]] {
            owner.set("BS", dictionary! { "S" => "D", "D" => invalid.into_iter().map(Object::from).collect::<Vec<_>>() });
            assert!(read(&owner).is_none());
        }
    }

    #[test]
    fn highlight_stroke_and_fill_have_separate_color_opacity_and_dash_on_reopen() {
        let Fixture { mut document, pages, .. } = fixture();
        let source = pdf_bytes(&mut document);
        let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
        let mut mark = spec("outlined", PdfAnnotationKind::Highlight);
        let paint = PdfAnnotationPaint {
            color: Some([1.0, 0.0, 0.0]), inherit_opacity: false,
            style: PdfDividerStrokeStyle { opacity: 0.75, dash: vec![4.0, 2.0], dash_phase: 0.5,
                line_cap: crate::PdfDividerLineCap::Square, line_join: crate::PdfDividerLineJoin::Bevel,
                ..Default::default() },
        };
        mark.paint = Some(paint.clone());
        first.annotations.push(mark);
        let second = PdfPageSpec::new(Some(1), 200.0, 300.0, 0);
        let output = page_tree::write_pdf(Some(&source), &[first, second], WORKING_BYTES, OUTPUT_BYTES).expect("valid annotation fixture");
        let reopened = Document::load_mem(&output).expect("valid annotation fixture");
        let inventory = read_annotations(&reopened, &pages).expect("valid annotation fixture");
        let item = inventory.iter().find(|item| item.id == "outlined").expect("valid annotation fixture");
        assert_eq!(item.paint.as_ref(), Some(&paint));
        assert_eq!(item.opacity, 0.5);
        assert_eq!(item.color, [0.25, 0.5, 0.75]);
        let native = reopened.get_dictionary(native_ids(&reopened, pages[0])[item.ordinal]).expect("valid annotation fixture");
        let normal = native.get(b"AP").expect("valid annotation fixture").as_dict().expect("valid annotation fixture").get_deref(b"N", &reopened).expect("valid annotation fixture").as_stream().expect("valid annotation fixture");
        let operations = std::str::from_utf8(&normal.content).expect("valid annotation fixture");
        assert!(operations.contains("1.000000 0.000000 0.000000 RG"));
        assert!(operations.contains("2 J 2 j") && operations.contains(" d\n") && operations.contains("h\nB\n"));
        let resources = normal.dict.get(b"Resources").expect("valid annotation fixture").as_dict().expect("valid annotation fixture");
        let state = resources.get(b"ExtGState").expect("valid annotation fixture").as_dict().expect("valid annotation fixture").get(b"GS0").expect("valid annotation fixture").as_dict().expect("valid annotation fixture");
        assert_eq!(scalar(&reopened, state, b"CA"), Some(0.75));
        assert_eq!(scalar(&reopened, state, b"ca"), Some(0.5));
    }

    #[test]
    fn authored_note_appearance_reopens_with_its_frame_and_thread() {
        let Fixture { mut document, pages, .. } = fixture();
        let source = pdf_bytes(&mut document);
        let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
        let mut note = spec("framed-note", PdfAnnotationKind::Text);
        let placement = PdfAnnotationFrame {
            bounds: note.bounds, angle: 180.0, flip_x: true, flip_y: false,
        };
        note.frame = Some(placement);
        let mut reply = spec("framed-reply", PdfAnnotationKind::Text);
        reply.parent_id = Some(note.id.clone());
        first.annotations.extend([note, reply]);
        let second = PdfPageSpec::new(Some(1), 200.0, 300.0, 0);
        let bytes = page_tree::write_pdf(Some(&source), &[first, second], WORKING_BYTES, OUTPUT_BYTES).unwrap();
        let reopened = Document::load_mem(&bytes).unwrap();
        let annotations = read_annotations(&reopened, &pages).unwrap();
        let root = annotations.iter().find(|entry| entry.id == "framed-note").unwrap();
        let response = annotations.iter().find(|entry| entry.id == "framed-reply").unwrap();
        assert_eq!(root.frame, Some(placement));
        assert_eq!(response.parent_ordinal, Some(root.ordinal));
        assert!(response.frame.is_none());
        let native = reopened.get_dictionary(native_ids(&reopened, pages[0])[root.ordinal]).unwrap();
        let normal = native.get(b"AP").unwrap().as_dict().unwrap().get_deref(b"N", &reopened).unwrap().as_stream().unwrap();
        let matrix = normal.dict.get(b"Matrix").unwrap().as_array().unwrap();
        assert!(matrix[0].as_float_f64().unwrap() < 0.0);
        assert!(matrix[3].as_float_f64().unwrap() > 0.0);
    }

    #[test]
    fn projected_ink_retains_an_independent_editing_frame_in_user_space() {
        let Fixture { mut document, pages, .. } = fixture();
        let source = pdf_bytes(&mut document);
        let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
        let mut ink = spec("rotated-ink", PdfAnnotationKind::Ink);
        let placement = PdfAnnotationFrame {
            bounds: [0.25, 0.25, 0.5, 0.5], angle: 90.0, flip_x: true, flip_y: false,
        };
        ink.frame = Some(placement);
        first.annotations.push(ink);
        let second = PdfPageSpec::new(Some(1), 200.0, 300.0, 0);
        let output = page_tree::write_pdf(Some(&source), &[first, second], WORKING_BYTES, OUTPUT_BYTES).expect("valid annotation fixture");
        let reopened = Document::load_mem(&output).expect("valid annotation fixture");
        let inventory = read_annotations(&reopened, &pages).expect("valid annotation fixture");
        let item = inventory.iter().find(|item| item.id == "rotated-ink").expect("valid annotation fixture");
        assert_eq!(item.frame, Some(placement));
        let native = reopened.get_dictionary(native_ids(&reopened, pages[0])[item.ordinal]).expect("valid annotation fixture");
        assert!(native.has(b"InkList") && native.has(b"AP"));
        let mut rotated = PageFrame::new(&reopened, pages[0]).expect("valid annotation fixture");
        rotated.rotation = 180;
        let changed = PdfAnnotationFrame::read(&reopened, native, rotated, item.kind).expect("valid annotation fixture");
        assert_eq!(changed.bounds, [0.5, 0.25, 0.75, 0.5]);
        assert!(!changed.flip_x && changed.flip_y);
    }

    #[test]
    fn native_order_moves_only_requested_slots_and_keeps_reply_and_popup_identity() {
        let Fixture { mut document, pages, parent, reply, popup, widget, square, .. } = fixture();
        let before = native_ids(&document, pages[0]);
        let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
        let second = PdfPageSpec::new(Some(1), 200.0, 300.0, 0);
        first.annotation_order = vec!["reply".into(), "reply".into()];
        assert!(write_annotations(&mut document, &pages, &[first.clone(), second.clone()]).is_err());
        assert_eq!(native_ids(&document, pages[0]), before);
        first.annotation_order[1] = "imported-note".into();
        write_annotations(&mut document, &pages, &[first, second]).expect("reorder native notes");
        let saved = Document::load_mem(&pdf_bytes(&mut document)).expect("reopen the reordered page");
        assert_eq!(native_ids(&saved, pages[0]), [before[0], reply, popup, parent, widget, square]);
        let annotations = read_annotations(&saved, &pages).expect("read reply before parent");
        let child = annotations.iter().find(|item| item.id == "reply").expect("reply");
        assert_eq!(child.parent_ordinal, Some(3));
        assert_eq!(child.ordinal, 1);
    }

    #[test]
    fn native_reply_mentions_survive_reopening_with_plain_contents() {
        let Fixture { mut document, pages, .. } = fixture();
        let source = pdf_bytes(&mut document);
        let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
        first.annotations.push(spec("root-note", PdfAnnotationKind::Text));
        let mut reply = spec("tagged-reply", PdfAnnotationKind::Text);
        reply.parent_id = Some("root-note".into());
        reply.content = "😀 @张 已处理".into();
        reply.mentions.push(crate::annotations::mentions::PdfAnnotationMention {
            start: 3, label: "@张".into(), user_id: Some("reviewer-1".into()),
        });
        first.annotations.push(reply.clone());
        let second = PdfPageSpec::new(Some(1), 200.0, 300.0, 0);
        let saved = page_tree::write_pdf(Some(&source), &[first, second], WORKING_BYTES, OUTPUT_BYTES)
            .expect("write a reply with a mention");
        let reopened = Document::load_mem(&saved).expect("open native file");
        let notes = read_annotations(&reopened, &pages).expect("read native notes");
        let parent = notes.iter().find(|note| note.id == "root-note").expect("root");
        let item = notes.iter().find(|note| note.id == reply.id).expect("reply");
        assert_eq!(item.parent_ordinal, Some(parent.ordinal));
        assert_eq!(item.content, reply.content);
        assert_eq!(item.mentions, reply.mentions);
    }

    #[test]
    fn image_stamp_uses_a_shared_native_mask_and_reopens_without_the_manifest() {
        use crate::content::content_images::{PdfContentImageAssetSpec, PdfContentImageFormat, rgba_png_fixture};
        use crate::document::page_tree::PdfImageInputs;

        let Fixture { mut document, pages, .. } = fixture();
        let source = pdf_bytes(&mut document);
        let png = rgba_png_fixture();
        let asset = PdfContentImageAssetSpec { id: "seal".into(), format: PdfContentImageFormat::Png,
            offset: 0, length: png.len() };
        let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
        let second = PdfPageSpec::new(Some(1), 200.0, 300.0, 0);
        let mut stamp = spec("raster", PdfAnnotationKind::Stamp);
        stamp.stamp_name = Some("OfficeViewerCustomImage".into());
        stamp.stamp_image_asset_id = Some(asset.id.clone());
        first.annotations.push(stamp.clone());
        stamp.id = "raster-copy".into();
        first.annotations.push(stamp.clone());
        assert!(page_tree::write_pdf(Some(&source), &[first.clone(), second.clone()], WORKING_BYTES, OUTPUT_BYTES).is_err());
        let saved = page_tree::write_pdf_with_images(Some(&source), &[first, second.clone()],
            PdfImageInputs { assets: &[asset], bytes: &png }, WORKING_BYTES, OUTPUT_BYTES).unwrap();
        let reopened = Document::load_mem(&saved).unwrap();
        let annotations = read_annotations(&reopened, &pages).unwrap();
        let ids = native_ids(&reopened, pages[0]);
        let stamps: Vec<_> = annotations.iter().filter(|a| a.stamp_name == stamp.stamp_name).collect();
        assert_eq!(stamps.len(), 2);
        let resource = |ordinal: usize| {
            let annot = reopened.get_dictionary(ids[ordinal]).unwrap();
            assert_eq!(annot.get(b"Subtype").unwrap().as_name().unwrap(), b"Stamp");
            let ap = annot.get(b"AP").unwrap().as_dict().unwrap().get_deref(b"N", &reopened).unwrap().as_stream().unwrap();
            ap.dict.get(b"Resources").unwrap().as_dict().unwrap().get(b"XObject").unwrap().as_dict().unwrap()
                .get(b"Image").unwrap().as_reference().unwrap()
        };
        let image = resource(stamps[0].ordinal);
        assert_eq!(resource(stamps[1].ordinal), image);
        reopened.get_object(image).unwrap().as_stream().unwrap().dict.get_deref(b"SMask", &reopened).unwrap().as_stream().unwrap();
        let mut edit = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
        let item = stamps.iter().find(|a| a.id == stamp.id).unwrap();
        stamp.replace_ordinal = Some(item.ordinal);
        stamp.stamp_image_asset_id = None;
        stamp.color = item.color;
        stamp.opacity = item.opacity;
        stamp.bounds = [0.1, 0.2, 0.45, 0.5];
        edit.annotations.push(stamp);
        let moved = page_tree::write_pdf(Some(&saved), &[edit, second], WORKING_BYTES, OUTPUT_BYTES).unwrap();
        let after = Document::load_mem(&moved).unwrap();
        let notes = read_annotations(&after, &pages).unwrap();
        let item = notes.iter().find(|a| a.id == "raster-copy").unwrap();
        assert!((item.bounds[0] - 0.1).abs() < 1e-6);
    }

    #[test]
    fn custom_stamp_embeds_unicode_and_replaces_the_native_label() {
        let Fixture { mut document, pages, .. } = fixture();
        let mut source = pdf_bytes(&mut document);
        let mut stamp = spec("custom", PdfAnnotationKind::Stamp);
        stamp.stamp_name = Some("OfficeViewerCustomText".into());
        for label in ["复核 A", "审批 B"] {
            stamp.content = label.into();
            let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
            first.annotations.push(stamp.clone());
            let second = PdfPageSpec::new(Some(1), 200.0, 300.0, 0);
            source = page_tree::write_pdf(Some(&source), &[first, second], WORKING_BYTES, WORKING_BYTES)
                .expect("write the custom stamp and all embedded font streams");
            let reopened = Document::load_mem(&source).expect("reopen the native PDF");
            let annotations = read_annotations(&reopened, &pages).expect("read native stamps");
            let mut matches = annotations.iter().filter(|item| item.id == stamp.id);
            let item = matches.next().expect("retain the custom stamp");
            assert!(matches.next().is_none(), "editing must replace the same annotation");
            assert_eq!(item.content, label);
            assert_eq!(item.stamp_name, stamp.stamp_name);
            stamp.replace_ordinal = Some(item.ordinal);
            let annot = reopened.get_dictionary(native_ids(&reopened, pages[0])[item.ordinal]).expect("stamp dictionary");
            let normal = annot.get(b"AP").and_then(Object::as_dict).expect("appearance dictionary")
                .get_deref(b"N", &reopened).and_then(Object::as_stream).expect("normal appearance");
            let ops = std::str::from_utf8(&normal.content).expect("ASCII operators");
            let hex: String = label.encode_utf16().map(|unit| format!("{unit:04X}")).collect();
            assert!(ops.contains(&format!("/ActualText <FEFF{hex}>")), "update the appearance label");
            let fonts = normal.dict.get(b"Resources").and_then(Object::as_dict).expect("resources")
                .get(b"Font").and_then(Object::as_dict).expect("embedded font resources");
            for name in [b"OF0".as_slice(), b"OF0F1"] {
                let font = fonts.get(name).and_then(Object::as_dict).expect("Latin and CJK font");
                let id = font.get(b"ToUnicode").and_then(Object::as_reference).expect("indirect cmap");
                reopened.get_object(id).and_then(Object::as_stream).expect("resolvable cmap");
            }
        }
    }

    #[test]
    fn invalid_custom_stamp_does_not_publish_native_edits() {
        let Fixture { mut document, pages, .. } = fixture();
        let mut stamp = spec("invalid", PdfAnnotationKind::Stamp);
        stamp.stamp_name = Some("OfficeViewerCustomText".into());
        let before = document.max_id;
        for label in [" ".to_owned(), "one\ntwo".into(), "a".repeat(128)] {
            stamp.content = label;
            let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
            first.annotations.push(stamp.clone());
            let second = PdfPageSpec::new(Some(1), 200.0, 300.0, 0);
            assert!(write_annotations(&mut document, &pages, &[first, second]).is_err(), "reject malformed stamp");
            assert_eq!(document.max_id, before);
        }
    }

    #[test]
    fn dated_stamp_reopens_with_a_native_appearance_on_a_rotated_page() {
        let Fixture {
            mut document,
            pages,
            ..
        } = fixture();
        let source = pdf_bytes(&mut document);
        let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
        let mut stamp = spec("dated-stamp", PdfAnnotationKind::Stamp);
        stamp.stamp_name = Some("D_Approved".into());
        stamp.stamp_date = Some("2026-12-09".into());
        stamp.author = "Ada (QA)".into();
        stamp.color = [14, 138, 38].map(|value| f64::from(value) / 255.0);
        first.annotations.push(stamp.clone());
        let second = PdfPageSpec::new(Some(1), 200.0, 300.0, 0);
        let output =
            page_tree::write_pdf(Some(&source), &[first, second], WORKING_BYTES, OUTPUT_BYTES)
                .expect("write the dated rubber stamp");
        let reopened = Document::load_mem(&output).expect("reopen the stamped PDF");
        let annotations =
            read_annotations(&reopened, &pages).expect("read the stamp from native annotations");
        let imported = annotations
            .iter()
            .find(|annotation| annotation.id == "dated-stamp")
            .expect("expose the stamp and its original identity");
        assert_eq!(imported.kind, PdfAnnotationKind::Stamp);
        assert_eq!(imported.stamp_name.as_deref(), Some("D_Approved"));
        assert_eq!(imported.stamp_date.as_deref(), Some("2026-12-09"));
        assert_eq!(imported.bounds, stamp.bounds);
        assert_eq!(imported.color, stamp.color);
        let dictionary = reopened
            .get_dictionary(native_ids(&reopened, pages[0])[imported.ordinal])
            .expect("read the native annotation dictionary");
        assert_eq!(
            dictionary.get(b"Name").and_then(Object::as_name).ok(),
            Some(b"#D_Approved".as_slice())
        );
        assert_eq!(
            dictionary.get(b"Subtype").and_then(Object::as_name).ok(),
            Some(b"Stamp".as_slice())
        );
        let normal = dictionary
            .get_deref(b"AP", &reopened)
            .unwrap()
            .as_dict()
            .unwrap()
            .get_deref(b"N", &reopened)
            .unwrap()
            .as_stream()
            .unwrap();
        let matrix = normal.dict.get(b"Matrix").unwrap().as_array().unwrap();
        let matrix: Vec<_> = matrix
            .iter()
            .map(|value| value.as_float_f64().unwrap())
            .collect();
        assert_eq!(
            matrix,
            [0.0, 1.0, -1.0, 0.0, 30.0, 0.0],
            "orient the appearance relative to the current page rotation"
        );
        let ops = std::str::from_utf8(&normal.content).expect("read ASCII appearance operators");
        assert!(
            ops.contains("<415050524F564544> Tj"),
            "draw the approved label"
        );
        assert!(
            ops.contains("<627920416461202851412920617420323032362D31322D3039> Tj"),
            "draw the bounded author and date as literal text bytes"
        );
    }

    #[test]
    fn moving_an_imported_stamp_preserves_its_native_appearance_state() {
        let Fixture {
            mut document,
            pages,
            ..
        } = fixture();
        let appearance = document.add_object(Stream::new(
            dictionary! {
                "Type" => "XObject", "Subtype" => "Form",
                "BBox" => rectangle([0, 0, 100, 20]),
            },
            b"0 1 0 rg 0 0 100 20 re f".to_vec(),
        ));
        let foreign = document.add_object(dictionary! {
            "Type" => "Annot", "Subtype" => "Stamp", "Name" => "VendorStamp",
            "Rect" => rectangle([80, 80, 140, 110]),
            "P" => pages[0], "NM" => lopdf::text_string("foreign-stamp"),
            "AP" => dictionary! { "N" => dictionary! { "Ready" => Object::Reference(appearance) }},
            "AS" => "Ready", "VendorExtension" => "Retained",
        });
        let mut annotations: Vec<_> = native_ids(&document, pages[0])
            .into_iter()
            .map(Object::Reference)
            .collect();
        annotations.push(Object::Reference(foreign));
        document
            .get_dictionary_mut(pages[0])
            .unwrap()
            .set("Annots", annotations);
        let source = pdf_bytes(&mut document);
        let native = read_annotations(&document, &pages).expect("read the imported stamp");
        let stamp = native
            .iter()
            .find(|annotation| annotation.id == "foreign-stamp")
            .expect("expose a named stamp from another tool");
        assert_eq!(stamp.stamp_name.as_deref(), Some("VendorStamp"));
        let mut moved = spec(&stamp.id, PdfAnnotationKind::Stamp);
        moved.replace_ordinal = Some(stamp.ordinal);
        moved.stamp_name = stamp.stamp_name.clone();
        moved.color = stamp.color;
        moved.opacity = stamp.opacity;
        moved.bounds = [0.5, 0.4, 0.65, 0.55];
        let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
        first.annotations.push(moved);
        let second = PdfPageSpec::new(Some(1), 200.0, 300.0, 0);
        let output =
            page_tree::write_pdf(Some(&source), &[first, second], WORKING_BYTES, OUTPUT_BYTES)
                .expect("move an imported stamp with its original artwork");
        let reopened = Document::load_mem(&output).expect("reopen the moved stamp");
        let dictionary = reopened
            .get_dictionary(foreign)
            .expect("retain the native stamp identity");
        assert_eq!(
            dictionary.get(b"AS").and_then(Object::as_name).ok(),
            Some(b"Ready".as_slice())
        );
        assert!(
            dictionary.has(b"VendorExtension"),
            "keep the foreign annotation's data"
        );
        let state = dictionary
            .get_deref(b"AP", &reopened)
            .unwrap()
            .as_dict()
            .unwrap()
            .get(b"N")
            .unwrap()
            .as_dict()
            .unwrap();
        assert_eq!(
            state.get(b"Ready").and_then(Object::as_reference).unwrap(),
            appearance,
            "preserve the original appearance object and resources"
        );
        let annotations = read_annotations(&reopened, &pages).expect("read the new position");
        let moved = annotations
            .iter()
            .find(|annotation| annotation.id == "foreign-stamp")
            .unwrap();
        assert_eq!(moved.bounds, [0.5, 0.4, 0.65, 0.55]);
    }

    #[test]
    fn transformed_stamp_preserves_shared_state_forms_and_resets_after_reopening() {
        let Fixture { mut document, pages, .. } = fixture();
        let source_form = document.add_object(Stream::new(dictionary! {
            "Type" => "XObject", "Subtype" => "Form",
            "BBox" => rectangle([10, 20, 110, 40]),
            "Matrix" => vec![0, 1, -1, 0, 15, 5].into_iter().map(Object::from).collect::<Vec<_>>(),
        }, b"10 20 100 20 re f".to_vec()));
        let source_ap = document.add_object(dictionary! {
            "N" => dictionary! { "Ready" => source_form, "Other" => source_form },
            "R" => source_form, "D" => source_form,
        });
        let mut entries = native_ids(&document, pages[0]);
        for name in ["target", "sibling"] {
            entries.push(document.add_object(dictionary! {
                "Type" => "Annot", "Subtype" => "Stamp", "Name" => "Vendor",
                "NM" => lopdf::text_string(name), "P" => pages[0],
                "Rect" => rectangle([80, 80, 140, 110]), "AS" => "Ready", "AP" => source_ap,
            }));
        }
        let target = entries[entries.len() - 2];
        let sibling = entries[entries.len() - 1];
        document.get_dictionary_mut(pages[0]).unwrap().set(
            "Annots", entries.into_iter().map(Object::Reference).collect::<Vec<_>>(),
        );
        let mut source = pdf_bytes(&mut document);
        for angle in [90.0, -90.0, 0.0] {
            let native = read_annotations(&document, &pages).unwrap();
            let stamp = native.iter().find(|item| item.id == "target").unwrap();
            assert_ne!(stamp.stamp_transformable, Some(false));
            let mut edit = spec("target", PdfAnnotationKind::Stamp);
            edit.replace_ordinal = Some(stamp.ordinal);
            edit.stamp_name = stamp.stamp_name.clone();
            edit.color = stamp.color;
            edit.opacity = stamp.opacity;
            let basis = [0.3, 0.35, 0.7, 0.65];
            edit.frame = Some(PdfAnnotationFrame {
                bounds: basis, angle, flip_x: angle != 0.0, flip_y: false,
            });
            // The rotated page is 600 by 400 points. A 240 by 120 frame turns
            // into a 120 by 240 envelope, independent of the form's Matrix.
            edit.bounds = if angle == 0.0 { basis } else { [0.4, 0.2, 0.6, 0.8] };
            let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
            first.annotations.push(edit);
            let second = PdfPageSpec::new(Some(1), 200.0, 300.0, 0);
            source = page_tree::write_pdf(Some(&source), &[first, second], WORKING_BYTES, OUTPUT_BYTES)
                .expect("save the transformed stamp");
            document = Document::load_mem(&source).unwrap();
            let annotation = document.get_dictionary(target).unwrap();
            assert_eq!(annotation.get(b"AS").unwrap().as_name().unwrap(), b"Ready");
            let sibling_ap = document.get_dictionary(sibling).unwrap().get(b"AP").unwrap();
            assert_eq!(sibling_ap.as_reference().unwrap(), source_ap);
            if angle == 0.0 {
                assert_eq!(annotation.get(b"AP").unwrap().as_reference().unwrap(), source_ap);
                assert!(!annotation.has(b"OfficeViewerStampSourceAP"));
                continue;
            }
            let ap = annotation.get(b"AP").unwrap().as_dict().unwrap();
            let states = ap.get(b"N").unwrap().as_dict().unwrap();
            for (dictionary, key) in [(states, "Ready"), (states, "Other"), (ap, "R"), (ap, "D")] {
                let form = dictionary.get_deref(key.as_bytes(), &document).unwrap().as_stream().unwrap();
                let resources = form.dict.get(b"Resources").unwrap().as_dict().unwrap();
                let objects = resources.get(b"XObject").unwrap().as_dict().unwrap();
                assert_eq!(objects.get(b"Original").unwrap().as_reference().unwrap(), source_form);
            }
            let reopened = read_annotations(&document, &pages).unwrap();
            let target = reopened.iter().find(|entry| entry.id == "target").unwrap();
            assert_eq!(target.frame.unwrap().angle, angle);
            assert!(target.frame.unwrap().flip_x);
        }
    }

    #[test]
    fn rejects_unknown_presets_and_invalid_stamp_dates() {
        let Fixture { mut document, .. } = fixture();
        let source = pdf_bytes(&mut document);
        for (name, date) in [
            ("VendorUnknown", None),
            ("D_Approved", Some("2026-02-29")),
            ("SB_Draft", Some("2026-12-09")),
        ] {
            let mut stamp = spec("invalid-stamp", PdfAnnotationKind::Stamp);
            stamp.stamp_name = Some(name.into());
            stamp.stamp_date = date.map(str::to_owned);
            let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
            first.annotations.push(stamp);
            let second = PdfPageSpec::new(Some(1), 200.0, 300.0, 0);
            assert!(
                matches!(
                    page_tree::write_pdf(
                        Some(&source),
                        &[first, second],
                        WORKING_BYTES,
                        OUTPUT_BYTES
                    ),
                    Err(PdfError::Invalid(_))
                ),
                "reject a stamp preset or date that cannot be authored"
            );
        }
    }

    #[test]
    fn writes_native_appearances_and_reopens_all_markup_types_on_rotated_scaled_page() {
        let Fixture {
            mut document,
            pages,
            ..
        } = fixture();
        let source = pdf_bytes(&mut document);
        let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
        let kinds = [
            PdfAnnotationKind::Highlight,
            PdfAnnotationKind::Underline,
            PdfAnnotationKind::Strikeout,
            PdfAnnotationKind::Squiggly,
            PdfAnnotationKind::Ink,
            PdfAnnotationKind::Text,
        ];
        for (i, kind) in kinds.into_iter().enumerate() {
            first
                .annotations
                .push(spec(&format!("office-annotation-{i}"), kind));
        }
        let mut reply = spec("office-annotation-reply", PdfAnnotationKind::Text);
        reply.parent_id = Some("office-annotation-5".into());
        first.annotations.insert(0, reply);
        let second = PdfPageSpec::new(Some(1), 200.0, 300.0, 0);
        let output =
            page_tree::write_pdf(Some(&source), &[first, second], WORKING_BYTES, OUTPUT_BYTES)
                .expect("write real annotation objects");
        let reopened = Document::load_mem(&output).expect("parse PDF after markup write");
        let annotations = read_annotations(&reopened, &pages)
            .expect("read the authored annotations from their native objects");
        for (i, kind) in kinds.into_iter().enumerate() {
            let id = format!("office-annotation-{i}");
            let annotation = annotations
                .iter()
                .find(|item| item.id == id)
                .expect("retain authored identity /NM");
            assert_eq!(annotation.kind, kind);
            assert_eq!(annotation.rotation, 90);
            assert_eq!(annotation.color, [0.25, 0.5, 0.75]);
            assert_eq!(annotation.opacity, 0.5);
            assert_eq!(
                annotation.line_width, 2.0,
                "UserUnit scales the native border width back into PDF points"
            );
            if kind.is_text_markup() {
                let points = annotation.quads[0];
                assert_eq!(points, corners([0.2, 0.25, 0.5, 0.4]));
            }
            let reference = native_ids(&reopened, pages[0])[annotation.ordinal];
            let native = reopened
                .get_dictionary(reference)
                .expect("native markup dictionary");
            let ap = native
                .get_deref(b"AP", &reopened)
                .expect("annotation appearance dictionary")
                .as_dict()
                .expect("appearance must be a dictionary");
            let normal = ap
                .get_deref(b"N", &reopened)
                .expect("normal appearance")
                .as_stream()
                .expect("appearance is a PDF Form XObject");
            assert_eq!(
                normal.dict.get(b"Subtype").and_then(Object::as_name).ok(),
                Some(b"Form".as_slice())
            );
            let content =
                std::str::from_utf8(&normal.content).expect("appearance operators are ASCII");
            assert!(
                content.contains("/GS0 gs") && content.contains(" m\n"),
                "the appearance draws geometry using its graphics state"
            );
            if kind == PdfAnnotationKind::Squiggly {
                assert_eq!(content.matches(" l\n").count(), 8, "one eight-segment wave per run");
            }
        }
        let new_parent = annotations
            .iter()
            .find(|item| item.id == "office-annotation-5")
            .expect("authored parent note");
        let new_reply = annotations
            .iter()
            .find(|item| item.id == "office-annotation-reply")
            .expect("authored reply");
        assert_eq!(new_reply.parent_ordinal, Some(new_parent.ordinal));
    }

    #[test]
    fn flag_only_edits_keep_native_note_properties_and_recover_after_reopen() {
        let Fixture { mut document, pages, parent, .. } = fixture();
        let flags = document.add_object(Object::Integer(4 | 8 | 16));
        document.get_dictionary_mut(parent).unwrap().set("F", flags);
        let mut source = pdf_bytes(&mut document);
        for (visible, locked, expected) in [(false, true, 158), (true, false, 28)] {
            let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
            let mut note = spec("imported-note", PdfAnnotationKind::Text);
            note.replace_ordinal = Some(1);
            note.visible = Some(visible);
            note.locked = Some(locked);
            note.state_only = true;
            first.annotations.push(note);
            let second = PdfPageSpec::new(Some(1), 200.0, 300.0, 0);
            source = page_tree::write_pdf(Some(&source), &[first, second], WORKING_BYTES, OUTPUT_BYTES).unwrap();
            let saved = Document::load_mem(&source).unwrap();
            let original = saved.get_dictionary(parent).unwrap();
            assert_eq!(original.get(b"F").unwrap().as_i64().unwrap(), expected);
            assert!(original.has(b"Popup") && original.has(b"VendorExtension"));
            let annotations = read_annotations(&saved, &pages).unwrap();
            let note = annotations.iter().find(|entry| entry.id == "imported-note").unwrap();
            assert_eq!(note.content, "original");
            assert_eq!(note.visible.unwrap_or(true), visible);
            assert_eq!(note.locked.unwrap_or(false), locked);
        }
    }

    #[test]
    fn writes_hidden_native_review_replies_and_preserves_the_comment_thread() {
        let Fixture {
            mut document,
            pages,
            parent,
            ..
        } = fixture();
        let mut bytes = pdf_bytes(&mut document);
        let second = PdfPageSpec::new(Some(1), 200.0, 300.0, 0);
        for (id, state, resolved) in [
            ("completed", PdfAnnotationReviewState::Completed, true),
            ("reopened", PdfAnnotationReviewState::None, false),
        ] {
            let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
            let mut review = spec(id, PdfAnnotationKind::Text);
            review.parent_id = Some("imported-note".into());
            review.review_state = Some(state);
            first.annotations.push(review);
            bytes = page_tree::write_pdf(
                Some(&bytes),
                &[first, second.clone()],
                WORKING_BYTES,
                OUTPUT_BYTES,
            )
            .expect("save review state in a hidden native reply");
            let saved = Document::load_mem(&bytes).expect("reopen native review annotation");
            let displayed = read_annotations(&saved, &pages).expect("read threaded review state");
            let root = displayed
                .iter()
                .find(|item| item.id == "imported-note")
                .expect("read the original note");
            assert_eq!(root.resolved, Some(resolved));
            assert!(
                displayed.iter().any(|item| item.source_index == 0
                    && item.parent_ordinal == Some(root.ordinal)),
                "existing ordinary replies are still visible"
            );
            assert!(
                displayed.iter().all(|item| item.id != id),
                "the review record is not an ordinary visible comment"
            );
            let review_id = *native_ids(&saved, pages[0]).last().expect("review added");
            let review = saved.get_dictionary(review_id).expect("review dictionary");
            assert_eq!(
                read_string(&saved, review, b"StateModel", 32)
                    .ok()
                    .as_deref(),
                Some("Review")
            );
            assert_eq!(
                read_string(&saved, review, b"State", 32).ok().as_deref(),
                Some(state.name())
            );
            assert_eq!(
                review.get(b"IRT").and_then(Object::as_reference).ok(),
                Some(parent)
            );
        }
    }

    #[test]
    fn imported_update_and_cascade_deletion_keep_other_native_annotations_and_links_aligned() {
        let Fixture {
            mut document,
            pages,
            parent,
            popup,
            reply,
            cross_reply,
            widget,
            square,
        } = fixture();
        let source = pdf_bytes(&mut document);
        let current = read_annotations(&document, &pages).expect("read imported note and replies");
        let note = current
            .iter()
            .find(|item| item.id == "imported-note")
            .expect("source note");
        let mut edit = spec("imported-note", PdfAnnotationKind::Text);
        edit.replace_ordinal = Some(note.ordinal);
        edit.bounds = note.bounds;
        edit.content = "modified note".into();
        let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
        first.remove_link_ordinals.push(0);
        first.annotations.push(edit);
        let second = PdfPageSpec::new(Some(1), 200.0, 300.0, 0);
        let edited = page_tree::write_pdf(
            Some(&source),
            &[first, second.clone()],
            WORKING_BYTES,
            OUTPUT_BYTES,
        )
        .expect("update original annotation without a shifted ordinal");
        let saved = Document::load_mem(&edited).expect("reopen modified note");
        assert_eq!(
            native_ids(&saved, pages[0]),
            [parent, popup, reply, widget, square]
        );
        let note = saved
            .get_dictionary(parent)
            .expect("the parent note object id remains unchanged");
        assert_eq!(
            note.get(b"Popup").and_then(Object::as_reference).ok(),
            Some(popup)
        );
        assert_eq!(
            note.get(b"VendorExtension").and_then(Object::as_name).ok(),
            Some(b"preserved".as_slice())
        );
        assert_eq!(
            saved
                .get_dictionary(reply)
                .expect("same-page reply")
                .get(b"IRT")
                .and_then(Object::as_reference)
                .ok(),
            Some(parent)
        );
        assert_eq!(
            saved
                .get_dictionary(cross_reply)
                .expect("cross-page reply")
                .get(b"IRT")
                .and_then(Object::as_reference)
                .ok(),
            Some(parent)
        );

        let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
        first.remove_annotation_ordinals.push(0);
        let deleted =
            page_tree::write_pdf(Some(&edited), &[first, second], WORKING_BYTES, OUTPUT_BYTES)
                .expect("delete native note with popup and replies");
        let saved =
            Document::load_mem(&deleted).expect("reopen after cascading annotation deletion");
        assert_eq!(native_ids(&saved, pages[0]), [widget, square]);
        assert!(
            native_ids(&saved, pages[1]).is_empty(),
            "a dependent reply on a separate retained page must also be removed"
        );
        for id in [parent, popup, reply, cross_reply] {
            assert!(
                !saved.objects.contains_key(&id),
                "deleted annotation objects remove their last references"
            );
        }
    }

    #[test]
    fn rejects_conflicting_or_cyclic_annotation_plans_before_exporting_changes() {
        let Fixture {
            mut document,
            pages,
            ..
        } = fixture();
        let before = native_ids(&document, pages[0]);
        let count = document.objects.len();
        let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
        let mut a = spec("a", PdfAnnotationKind::Text);
        let mut b = spec("b", PdfAnnotationKind::Text);
        a.parent_id = Some("b".into());
        b.parent_id = Some("a".into());
        first.annotations = vec![a, b];
        let second = PdfPageSpec::new(Some(1), 200.0, 300.0, 0);
        assert!(
            matches!(
                write_annotations(&mut document, &pages, &[first.clone(), second.clone()]),
                Err(PdfError::Invalid(_))
            ),
            "cycle validation must reject the entire reply transaction"
        );
        first.annotations.clear();
        first.remove_annotation_ordinals.push(0);
        assert!(
            matches!(
                write_annotations(&mut document, &pages, &[first, second]),
                Err(PdfError::Invalid(_))
            ),
            "a link cannot be deleted via the markup annotation endpoint"
        );
        assert_eq!(document.objects.len(), count);
        assert_eq!(native_ids(&document, pages[0]), before);
    }
}
