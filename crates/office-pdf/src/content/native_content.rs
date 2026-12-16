//! Editable targets in ordinary PDF content streams. Source identities include
//! every painted Form instance; reading-order text spans cannot identify those
//! operations. Rewriting clones only the selected instance's resource branch.
pub(super) mod form_text;
mod paint_bounds;

use std::collections::{BTreeMap, BTreeSet};

use self::paint_bounds::PaintBounds;

use lopdf::content::{Content, Operation};
use lopdf::{Dictionary, Document, Object, ObjectId, Stream};
use pdf_oxide::fonts::FontInfo;

use crate::content::content_images::{NativeImage, PdfContentImageInfo, PdfContentImageSpec};
use crate::content::content_objects::{
    self, LayerChanges, PdfContentAlignment, PdfContentDirection,
};
use crate::content::content_objects::{PdfContentObjectKind, PdfContentObjectSpec};
use crate::content::native_fonts::{self, NativeFonts, NativeTextMetrics};
use crate::content::text_style::PdfTextBaseline;
use crate::document::page_boxes;
use crate::document::page_tree::{self, PdfError};

const MAX_FORM_DEPTH: usize = 8;
const MAX_PAGE_BYTES: usize = 16 * 1024 * 1024;
const MAX_OPERATIONS: usize = 262_144;
const SOURCE_KEY: &[u8] = b"OfficeViewerNativeSource";
const OPERATIONS_KEY: &[u8] = b"OfficeViewerNativeOperations";
const IDENTITY: [f64; 6] = [1.0, 0.0, 0.0, 1.0, 0.0, 0.0];

#[derive(Debug, Clone, PartialEq, Eq, PartialOrd, Ord)]
pub(super) struct SourcePath {
    root: String,
    operations: Vec<u32>,
}

impl SourcePath {
    fn child(&self, operation: u32) -> Self {
        let mut result = self.clone();
        result.operations.push(operation);
        result
    }

    fn id(&self, kind: &str) -> String {
        let indices = self
            .operations
            .iter()
            .map(u32::to_string)
            .collect::<Vec<_>>()
            .join(".");
        format!("native-{kind}-{}-{indices}", self.root)
    }

    fn contains(&self, other: &Self) -> bool {
        self.root == other.root && other.operations.starts_with(&self.operations)
    }
}

pub(super) struct SourceOperation {
    /// Byte offset of this showing operation in the grouped UTF-8 record.
    text_offset: usize,
    path: SourcePath,
    replacement: Vec<Operation>,
}

pub(super) struct NativeTarget {
    pub(super) object: PdfContentObjectSpec,
    pub(super) image: Option<NativeImage>,
    sources: Vec<SourceOperation>,
}

/// Only targets that actually changed are promoted into the author layer.
/// Unchanged targets retain their original font, clipping and paint operations.
pub(super) fn same_object(left: &PdfContentObjectSpec, right: &PdfContentObjectSpec) -> bool {
    fn same_value(left: &serde_json::Value, right: &serde_json::Value) -> bool {
        match (left, right) {
            (serde_json::Value::Number(left), serde_json::Value::Number(right)) => {
                match (left.as_f64(), right.as_f64()) {
                    (Some(left), Some(right)) => {
                        (left - right).abs() <= 1e-10 * left.abs().max(right.abs()).max(1.0)
                    }
                    _ => left == right,
                }
            }
            (serde_json::Value::Array(left), serde_json::Value::Array(right)) => {
                left.len() == right.len()
                    && left
                        .iter()
                        .zip(right)
                        .all(|(left, right)| same_value(left, right))
            }
            (serde_json::Value::Object(left), serde_json::Value::Object(right)) => {
                left.len() == right.len()
                    && left.iter().all(|(key, left)| {
                        right.get(key).is_some_and(|right| same_value(left, right))
                    })
            }
            _ => left == right,
        }
    }
    match (serde_json::to_value(left), serde_json::to_value(right)) {
        (Ok(left), Ok(right)) => same_value(&left, &right),
        _ => false,
    }
}

fn multiply(a: [f64; 6], b: [f64; 6]) -> [f64; 6] {
    [
        a[0] * b[0] + a[2] * b[1],
        a[1] * b[0] + a[3] * b[1],
        a[0] * b[2] + a[2] * b[3],
        a[1] * b[2] + a[3] * b[3],
        a[0] * b[4] + a[2] * b[5] + a[4],
        a[1] * b[4] + a[3] * b[5] + a[5],
    ]
}

fn point(matrix: [f64; 6], [x, y]: [f64; 2]) -> [f64; 2] {
    [
        matrix[0] * x + matrix[2] * y + matrix[4],
        matrix[1] * x + matrix[3] * y + matrix[5],
    ]
}

fn display_size([left, bottom, right, top]: [f64; 4], rotation: i32) -> [f64; 2] {
    if rotation.rem_euclid(180) == 90 {
        [top - bottom, right - left]
    } else {
        [right - left, top - bottom]
    }
}

fn physical_text_box(bounds: [f64; 4], frame: [f64; 4], rotation: i32) -> [f64; 4] {
    let [left, top, right, bottom] = bounds;
    let [width, height] = display_size(frame, rotation);
    let [x, y] = page_boxes::user_point(
        frame,
        rotation,
        [(left + right) / 2.0, (top + bottom) / 2.0],
    );
    let half_w = (right - left) * width / 2.0;
    let half_h = (bottom - top) * height / 2.0;
    [x - half_w, y - half_h, x + half_w, y + half_h]
}

fn numeric(object: &Object) -> Option<f64> {
    object
        .as_float_f64()
        .ok()
        .filter(|number| number.is_finite() && number.abs() <= 1e12)
}

fn matrix(values: &[Object]) -> Option<[f64; 6]> {
    if values.len() != 6 {
        return None;
    }
    let mut result = [0.0; 6];
    for (index, value) in values.iter().enumerate() {
        result[index] = numeric(value)?;
    }
    Some(result)
}

fn child_dictionary<'doc>(
    document: &'doc Document,
    owner: &'doc Dictionary,
    key: &[u8],
) -> Option<&'doc Dictionary> {
    owner.get_deref(key, document).ok()?.as_dict().ok()
}

struct RootStream<'doc> {
    index: usize,
    object_id: Option<ObjectId>,
    stream: &'doc Stream,
    path: SourcePath,
}

fn roots(document: &Document, page: ObjectId) -> Result<Vec<RootStream<'_>>, PdfError> {
    let overlay = content_objects::owned_streams(document, page)?;
    let contents = content_objects::content_list(document, document.get_dictionary(page)?)?;
    let mut counts = BTreeMap::<String, usize>::new();
    let mut result = Vec::new();
    for (index, value) in contents.into_iter().enumerate() {
        let (id, object) = document.dereference(value)?;
        if id.is_some() && id == overlay {
            continue;
        }
        let Object::Stream(stream) = object else {
            continue;
        };
        let token = stream
            .dict
            .get(SOURCE_KEY)
            .and_then(Object::as_str)
            .ok()
            .filter(|bytes| bytes.len() <= 64 && bytes.iter().all(u8::is_ascii_alphanumeric))
            .and_then(|bytes| std::str::from_utf8(bytes).ok())
            .map(str::to_owned)
            .unwrap_or_else(|| {
                id.map_or_else(
                    || format!("c{index}"),
                    |(id, generation)| format!("s{id}g{generation}"),
                )
            });
        let count = counts.entry(token.clone()).or_default();
        let path = SourcePath {
            root: format!("{token}r{count}"),
            operations: Vec::new(),
        };
        *count += 1;
        result.push(RootStream {
            index,
            object_id: id,
            stream,
            path,
        });
    }
    Ok(result)
}

fn operation_ids(stream: &Stream, count: usize) -> Result<Vec<Option<u32>>, PdfError> {
    if let Ok(value) = stream.dict.get(OPERATIONS_KEY) {
        let values = value.as_array()?;
        if values.len() != count {
            return Err(PdfError::Invalid(
                "Invalid native PDF operation identity map",
            ));
        }
        return values
            .iter()
            .map(|value| match value.as_i64()? {
                -1 => Ok(None),
                value => u32::try_from(value)
                    .map(Some)
                    .map_err(|_| PdfError::Invalid("Invalid native PDF operation identity")),
            })
            .collect();
    }
    (0..count)
        .map(|index| u32::try_from(index).map(Some).map_err(|_| PdfError::Limit))
        .collect()
}

fn decode(stream: &Stream, remaining: &mut usize) -> Result<Content, PdfError> {
    let bytes = stream.decompressed_content_with_limit(*remaining)?;
    *remaining = remaining.checked_sub(bytes.len()).ok_or(PdfError::Limit)?;
    let content = Content::decode(&bytes)?;
    if content.operations.len() > MAX_OPERATIONS {
        return Err(PdfError::Limit);
    }
    *remaining = remaining
        .checked_sub(content.operations.len().saturating_mul(64))
        .ok_or(PdfError::Limit)?;
    Ok(content)
}

fn root_token(path: &SourcePath) -> &str {
    path.root
        .rsplit_once('r')
        .map_or(path.root.as_str(), |(token, _)| token)
}

/// Address an original top-level stream without changing its object identities.
pub(super) struct SourceStreamIdentity {
    pub(super) index: usize,
    object_id: ObjectId,
    token: String,
}

impl SourceStreamIdentity {
    pub(super) fn rewrite(
        &self,
        document: &Document,
        mut bytes: Vec<u8>,
    ) -> Result<Stream, PdfError> {
        let original = document.get_object(self.object_id)?.as_stream()?;
        let mut stream = Stream::new(original.dict.clone(), Vec::new());
        // Readers may concatenate Contents streams directly. Keep both lexical boundaries.
        bytes.push(b'\n');
        bytes.insert(0, b'\n');
        stream.set_plain_content(bytes);
        stream.dict.set(
            SOURCE_KEY.to_vec(),
            Object::string_literal(self.token.as_str()),
        );
        Ok(stream)
    }
}

pub(super) fn match_source_streams(
    document: &Document,
    page: ObjectId,
    ids: impl IntoIterator<Item = ObjectId>,
) -> Result<Option<Vec<SourceStreamIdentity>>, PdfError> {
    let mut ids = ids.into_iter();
    let roots = roots(document, page)?;
    let mut matches = Vec::with_capacity(roots.len());
    for root in roots {
        let Some(id) = ids.next().filter(|id| Some(*id) == root.object_id) else {
            return Ok(None);
        };
        matches.push(SourceStreamIdentity {
            index: root.index,
            object_id: id,
            token: root_token(&root.path).to_owned(),
        });
    }
    Ok(ids.next().is_none().then_some(matches))
}

pub(super) fn same_operation(left: &Operation, right: &Operation) -> bool {
    left.operator == right.operator && left.operands == right.operands
}

/// Match the replacement scan's decoded operations to the source paths.
/// Tokens spanning streams cannot be assigned to independent operations.
pub(super) fn top_level_replacement_targets<'operation, 'target, T>(
    document: &Document,
    page: ObjectId,
    mut scanned: impl Iterator<Item = &'operation Operation>,
    targets: &BTreeMap<&str, &'target T>,
    working_bytes: usize,
) -> Result<Option<BTreeMap<usize, &'target T>>, PdfError> {
    let mut limit = MAX_PAGE_BYTES.min(working_bytes / 4);
    let mut result = BTreeMap::new();
    let mut position = 0;
    for root in roots(document, page)? {
        let content = decode(root.stream, &mut limit)?;
        let identities = operation_ids(root.stream, content.operations.len())?;
        for (operation, identity) in content.operations.iter().zip(identities) {
            if scanned
                .next()
                .is_none_or(|candidate| !same_operation(candidate, operation))
            {
                return Ok(None);
            }
            if matches!(operation.operator.as_str(), "Tj" | "TJ" | "'" | "\"")
                && let Some(identity) = identity
                && let Some(&target) = targets.get(root.path.child(identity).id("text").as_str())
            {
                result.insert(position, target);
            }
            position += 1;
        }
    }
    if scanned.next().is_some() {
        return Ok(None);
    }
    Ok(Some(result))
}

/// Keep ordinal edits in the author layer even for a later draw in a grouped
/// object. Never infer offsets by searching for a repeated substring.
pub(super) fn grouped_text_offsets<'a, T>(
    document: &Document,
    page: ObjectId,
    targets: &BTreeMap<&str, &'a T>,
    text: impl Fn(&'a T) -> &'a str,
    working_bytes: usize,
) -> Result<BTreeMap<String, (&'a T, Option<usize>)>, PdfError> {
    let mut offsets = BTreeMap::new();
    if targets.is_empty() {
        return Ok(offsets);
    }
    let mut fonts = NativeFonts::new(working_bytes);
    let mut remaining = working_bytes / 8;
    for native in read_page(document, page, None, working_bytes, &mut fonts)? {
        let Some(&target) = targets.get(native.object.id.as_str()) else { continue };
        if native.object.kind != PdfContentObjectKind::Text {
            continue;
        }
        let current = text(target) == native.object.text;
        for source in native.sources {
            if source.path.operations.len() != 1 {
                continue;
            }
            let id = source.path.id("text");
            remaining = remaining.checked_sub(id.len() + 96).ok_or(PdfError::Limit)?;
            if offsets.insert(id, (target, current.then_some(source.text_offset))).is_some() {
                return Err(PdfError::Invalid("Ambiguous PDF text operation"));
            }
        }
    }
    Ok(offsets)
}

pub(super) fn managed_top_level_text_ids(
    document: &Document,
    page: ObjectId,
    ids: &[String],
    working_bytes: usize,
) -> Result<BTreeSet<String>, PdfError> {
    if ids.is_empty() {
        return Ok(BTreeSet::new());
    }
    if !content_objects::valid_source_object_ids(ids) {
        return Err(PdfError::Invalid("Invalid PDF source content identities"));
    }
    let requested: BTreeSet<_> = ids.iter().map(String::as_str).collect();
    let mut fonts = NativeFonts::new(working_bytes);
    let native = read_page(document, page, None, working_bytes, &mut fonts)?;
    let mut operations = BTreeSet::new();
    for target in native {
        if target.object.kind == PdfContentObjectKind::Text
            && requested.contains(target.object.id.as_str())
        {
            for source in target.sources {
                if source.path.operations.len() == 1 {
                    operations.insert(source.path.id("text"));
                }
            }
        }
    }
    Ok(operations)
}

#[derive(Clone)]
struct GraphicsState {
    transform: [f64; 6],
    font: Vec<u8>,
    direct_font: Option<ObjectId>,
    font_size: f64,
    char_spacing: f64,
    word_spacing: f64,
    scale: f64,
    leading: f64,
    rise: f64,
    render_mode: i64,
    nonstroking_alpha: f64,
    normal_blend: bool,
    unmasked: bool,
    color: [f64; 3],
    editable: bool,
}

impl Default for GraphicsState {
    fn default() -> Self {
        Self {
            transform: IDENTITY,
            font: Vec::new(),
            direct_font: None,
            font_size: 0.0,
            char_spacing: 0.0,
            word_spacing: 0.0,
            scale: 100.0,
            leading: 0.0,
            rise: 0.0,
            render_mode: 0,
            nonstroking_alpha: 1.0,
            normal_blend: true,
            unmasked: true,
            color: [0.0; 3],
            editable: true,
        }
    }
}

struct TextMatrices {
    current: [f64; 6],
    line: [f64; 6],
    active: bool,
    known: bool,
}

impl Default for TextMatrices {
    fn default() -> Self {
        Self {
            current: IDENTITY,
            line: IDENTITY,
            active: false,
            known: true,
        }
    }
}

impl TextMatrices {
    fn next_line(&mut self, x: f64, y: f64) {
        self.line = multiply(self.line, [1.0, 0.0, 0.0, 1.0, x, y]);
        self.current = self.line;
        self.known = true;
    }
}

struct DecodedText {
    widths: BTreeMap<u32, f64>,
    mapped: bool,
    text: String,
    advance: f64,
    ascent: f64,
    descent: f64,
    name: String,
    bold: bool,
    italic: bool,
}

fn decode_text(font: &FontInfo, state: &GraphicsState, items: &[Object]) -> Option<DecodedText> {
    let composite = font.subtype == "Type0";
    if font.wmode != 0 || !composite && !font.best_mapping_provenance().is_from_file() {
        return None;
    }
    let mut text = String::new();
    let mut mapped = true;
    let mut widths = BTreeMap::new();
    let mut advance = 0.0;
    for item in items {
        if let Some(value) = numeric(item) {
            advance -= value * state.font_size * state.scale / 100_000.0;
            continue;
        }
        let bytes = item.as_str().ok()?;
        if composite && bytes.len() % 2 != 0 {
            return None;
        }
        for chunk in bytes.chunks(if composite { 2 } else { 1 }) {
            let code = if composite {
                u16::from_be_bytes([chunk[0], chunk[1]])
            } else {
                u16::from(chunk[0])
            };
            let start = text.len();
            if mapped {
                let decoded = if composite {
                    native_fonts::horizontal_cid_text(font, code)
                } else {
                    font.char_to_unicode(u32::from(code))
                };
                if let Some(value) = decoded
                    && !value.is_empty() && !value.contains('\u{fffd}')
                    && !value.chars().any(|ch| ch.is_control())
                    && text.len().saturating_add(value.len()) <= 65_536
                {
                    text.push_str(&value);
                } else if composite {
                    // Identity-H consumes exactly two bytes per CID. A missing
                    // Unicode mapping leaves /W and /DW advances fully defined.
                    // Never promote a partial string or suppress its source.
                    text.clear();
                    mapped = false;
                } else {
                    return None;
                }
            }
            // The PDF default /DW is 1000. The extractor's fallback heuristic
            // cannot be used to suppress source text with an exact advance.
            let width = if composite {
                font.cid_widths
                    .as_ref()
                    .and_then(|widths| widths.get(&code))
                    .copied()
                    .unwrap_or(if font.has_explicit_dw {
                        font.cid_default_width
                    } else {
                        1000.0
                    })
            } else {
                font.get_glyph_width(code)
            };
            let em = f64::from(width) * f64::from(font.font_matrix_a);
            if mapped && let Some(value) = text.get(start..) {
                let mut chars = value.chars();
                if let Some(ch) = chars.next() && chars.next().is_none() {
                    widths.insert(ch as u32, em);
                }
            }
            advance += (em * state.font_size
                + state.char_spacing
                + if chunk.len() == 1 && chunk[0] == 32 {
                    state.word_spacing
                } else {
                    0.0
                })
                * state.scale
                / 100.0;
        }
    }
    if text.len() > 65_536 || !advance.is_finite() {
        return None;
    }
    let lower = font.base_font.to_ascii_lowercase();
    Some(DecodedText {
        widths,
        mapped,
        text,
        advance,
        ascent: f64::from(font.ascent),
        descent: f64::from(font.descent),
        name: font.base_font.clone(),
        bold: font.font_weight.is_some_and(|value| value >= 700) || lower.contains("bold"),
        italic: font.flags.is_some_and(|flags| flags & 64 != 0)
            || lower.contains("italic")
            || lower.contains("oblique"),
    })
}

struct PageReader<'doc, 'fonts> {
    document: &'doc Document,
    fonts: &'fonts mut NativeFonts,
    box_: [f64; 4],
    rotation: i32,
    unit: f64,
    remaining: usize,
    targets: Vec<NativeTarget>,
    incomplete: bool,
    active_forms: BTreeSet<ObjectId>,
    group_boundary: bool,
    paint: PaintBounds,
}

impl PageReader<'_, '_> {
    fn object(
        &self,
        kind: PdfContentObjectKind,
        path: &SourcePath,
        transform: [f64; 6],
        rect: [f64; 4],
    ) -> Option<PdfContentObjectSpec> {
        let [left, bottom, right, top] = rect;
        let center = page_boxes::screen_point(
            self.box_,
            self.rotation,
            point(transform, [(left + right) / 2.0, (bottom + top) / 2.0]),
        );
        let x_length = transform[0].hypot(transform[1]);
        let y_length = transform[2].hypot(transform[3]);
        if x_length <= 1e-9
            || y_length <= 1e-9
            || (transform[0] * transform[2] + transform[1] * transform[3]).abs()
                > x_length * y_length * 1e-5
        {
            return None;
        }
        let [display_w, display_h] = display_size(self.box_, self.rotation);
        let width = (right - left).abs() * x_length;
        let height = (top - bottom).abs() * y_length;
        let origin =
            page_boxes::screen_point(self.box_, self.rotation, point(transform, [0.0, 0.0]));
        let baseline =
            page_boxes::screen_point(self.box_, self.rotation, point(transform, [1.0, 0.0]));
        let angle = ((baseline[1] - origin[1]) * display_h)
            .atan2((baseline[0] - origin[0]) * display_w)
            .to_degrees()
            .rem_euclid(360.0);
        let bounds = [
            center[0] - width / display_w / 2.0,
            center[1] - height / display_h / 2.0,
            center[0] + width / display_w / 2.0,
            center[1] + height / display_h / 2.0,
        ];
        if width <= 1e-8
            || height <= 1e-8
            || !bounds
                .iter()
                .all(|value| value.is_finite() && value.abs() <= 1e6)
        {
            return None;
        }
        Some(PdfContentObjectSpec {
            id: path.id(if kind == PdfContentObjectKind::Image {
                "image"
            } else {
                "text"
            }),
            kind,
            bounds,
            angle,
            fill: None,
            stroke: None,
            line_width: 1.0,
            text: String::new(),
            font_name: "Helvetica".into(),
            font_size: 12.0,
            native_metrics: None,
            auto_fit: None,
            auto_fit_min_height: None,
            horizontal_scale: None,
            char_spacing: None,
            bold: false,
            italic: false,
            underline: false,
            strikeout: false,
            baseline: PdfTextBaseline::Normal,
            text_background_color: None,
            text_color: [0.0; 3],
            alignment: PdfContentAlignment::Left,
            wrap: false,
            direction: PdfContentDirection::Ltr,
            flip_x: false,
            flip_y: false,
            visible: true,
            locked: false,
            basis_rotation: Some(self.rotation),
            image: None,
            divider_style: None,
            body: None,
            word_art: None,
            chart: None,
        })
    }

    fn add(&mut self, mut target: NativeTarget) -> Result<(), PdfError> {
        if !std::mem::take(&mut self.group_boundary) && let Some(previous) = self.targets.last_mut() {
            let a = &previous.object;
            let b = &target.object;
            let first = &previous.sources[0].path;
            let last = &target.sources[0].path;
            // Group operation identities in the source coordinate system so a
            // page rotation cannot change which fragments one ID suppresses.
            let horizontal = |angle: f64| {
                let difference =
                    (angle - f64::from(self.rotation) + 180.0).rem_euclid(360.0) - 180.0;
                difference.abs() < 1e-5
            };
            if a.kind == PdfContentObjectKind::Text
                && b.kind == a.kind
                && horizontal(a.angle)
                && horizontal(b.angle)
                && a.font_name == b.font_name
                && a.native_metrics.as_ref().zip(b.native_metrics.as_ref()).is_some_and(|(a, b)| {
                    a.ascent == b.ascent && a.descent == b.descent
                        && b.widths.iter().all(|&(code, width)| {
                            char::from_u32(code).and_then(|ch| a.width(ch)).is_none_or(|w| w == width)
                        })
                })
                && a.font_size == b.font_size
                && a.bold == b.bold
                && a.italic == b.italic
                && a.text_color == b.text_color
                && a.horizontal_scale == b.horizontal_scale
                && a.char_spacing == b.char_spacing
                && first.root == last.root
                && first.operations[..first.operations.len() - 1]
                    == last.operations[..last.operations.len() - 1]
                && a.text.len() + b.text.len() + 1 <= 65_536
            {
                let [left, bottom, right, top] =
                    physical_text_box(a.bounds, self.box_, self.rotation);
                let [next_left, next_bottom, next_right, next_top] =
                    physical_text_box(b.bounds, self.box_, self.rotation);
                let gap = (next_left - right) * self.unit;
                if (top - next_top).abs() * self.unit < a.font_size * 0.1
                    && gap >= -a.font_size * 0.1
                    && gap < a.font_size * 0.6
                {
                    if gap > a.font_size * 0.2
                        && !previous.object.text.ends_with(' ')
                        && !b.text.starts_with(' ')
                    {
                        previous.object.text.push(' ');
                    }
                    for source in &mut target.sources {
                        source.text_offset += previous.object.text.len();
                    }
                    previous.object.text.push_str(&b.text);
                    if let (Some(metrics), Some(next)) = (&mut previous.object.native_metrics, &b.native_metrics) {
                        for &(code, width) in &next.widths {
                            if let Err(index) = metrics.widths.binary_search_by_key(&code, |entry| entry.0) {
                                metrics.widths.insert(index, (code, width));
                            }
                        }
                    }
                    let [left, bottom, right, top] = [
                        left.min(next_left),
                        bottom.min(next_bottom),
                        right.max(next_right),
                        top.max(next_top),
                    ];
                    let [x, y] = page_boxes::screen_point(
                        self.box_,
                        self.rotation,
                        [(left + right) / 2.0, (bottom + top) / 2.0],
                    );
                    let [width, height] = display_size(self.box_, self.rotation);
                    let half_w = (right - left) / width / 2.0;
                    let half_h = (top - bottom) / height / 2.0;
                    previous.object.bounds = [x - half_w, y - half_h, x + half_w, y + half_h];
                    previous.sources.extend(target.sources);
                    return Ok(());
                }
            }
        }
        if self.targets.len() >= 8192 {
            // The source remains readable and authoritative after the editable
            // inventory fills. A later edit must not discard the unlisted tail.
            self.incomplete = true;
            return Ok(());
        }
        self.targets.push(target);
        Ok(())
    }

    fn show(
        &mut self,
        operation: &Operation,
        path: Option<SourcePath>,
        resources: &Dictionary,
        state: &mut GraphicsState,
        text: &mut TextMatrices,
    ) -> Result<(), PdfError> {
        let operands = &operation.operands;
        let mut prefix = Vec::new();
        if operation.operator == "\"" {
            let [word, character, _] = operands.as_slice() else {
                text.known = false;
                return Ok(());
            };
            let (Some(word), Some(character)) = (numeric(word), numeric(character)) else {
                text.known = false;
                return Ok(());
            };
            state.word_spacing = word;
            state.char_spacing = character;
            prefix.push(Operation::new("Tw", vec![word.into()]));
            prefix.push(Operation::new("Tc", vec![character.into()]));
        }
        if matches!(operation.operator.as_str(), "'" | "\"") {
            text.next_line(0.0, -state.leading);
            prefix.push(Operation::new("T*", Vec::new()));
        }
        let font = match state.direct_font {
            Some(id) => self.document.get_dictionary(id).ok(),
            None if state.font.is_empty() => None,
            None => child_dictionary(self.document, resources, b"Font")
                .and_then(|fonts| fonts.get_deref(&state.font, self.document).ok())
                .and_then(|font| font.as_dict().ok()),
        };
        let Some(font) = font else {
            self.incomplete = true;
            text.known = false;
            return Ok(());
        };
        let items = if operation.operator == "TJ" {
            operands
                .first()
                .and_then(|value| value.as_array().ok())
                .map(Vec::as_slice)
        } else {
            operands
                .get(if operation.operator == "\"" { 2 } else { 0 })
                .map(std::slice::from_ref)
        };
        let decoded = match (self.fonts.get(self.document, font)?, items) {
            (Some(font), Some(items)) => decode_text(font, state, items),
            _ => None,
        };
        let Some(decoded) = decoded else {
            self.incomplete = true;
            text.known = false;
            return Ok(());
        };
        if !decoded.mapped {
            self.incomplete = true;
            self.group_boundary = true;
        }
        let visible_text = text.active && state.render_mode != 3 && !decoded.text.trim().is_empty();
        let mut emitted = false;
        if text.active
            && text.known
            && state.editable
            && state.normal_blend
            && state.unmasked
            && state.nonstroking_alpha == 1.0
            && state.render_mode == 0
            && state.scale > 0.0
            && decoded.advance > 0.0
            && !decoded.text.trim().is_empty()
            && let Some(path) = path
        {
            let transform = multiply(state.transform, text.current);
            let font_size = state.font_size * transform[2].hypot(transform[3]) * self.unit;
            if (1.0..=288.0).contains(&font_size)
                && let Some(mut object) = self.object(
                    PdfContentObjectKind::Text,
                    &path,
                    transform,
                    [
                        0.0,
                        decoded.descent * state.font_size + state.rise,
                        decoded.advance,
                        decoded.ascent * state.font_size + state.rise,
                    ],
                )
            {
                let x_scale = transform[0].hypot(transform[1]);
                let y_scale = transform[2].hypot(transform[3]);
                object.text = decoded.text;
                object.font_name = decoded.name;
                object.font_size = font_size;
                object.native_metrics = Some(NativeTextMetrics {
                    font_name: object.font_name.clone(),
                    bold: decoded.bold,
                    italic: decoded.italic,
                    ascent: decoded.ascent,
                    descent: -decoded.descent,
                    widths: decoded.widths.into_iter().collect(),
                });
                object.horizontal_scale = Some(state.scale * x_scale / y_scale);
                object.char_spacing = Some(state.char_spacing * y_scale * self.unit);
                object.bold = decoded.bold;
                object.italic = decoded.italic;
                object.text_color = state.color;
                // Numeric-only TJ removes source text while preserving the exact
                // text-matrix advance, including kerning and word/char spacing.
                let shift = -decoded.advance * 100_000.0 / state.font_size / state.scale;
                prefix.push(Operation::new(
                    "TJ",
                    vec![Object::Array(vec![shift.into()])],
                ));
                self.add(NativeTarget {
                    object,
                    image: None,
                    sources: vec![SourceOperation {
                        text_offset: 0,
                        path,
                        replacement: prefix,
                    }],
                })?;
                emitted = true;
            }
        }
        if visible_text && !emitted {
            self.group_boundary = true;
            self.incomplete = true;
        }
        text.current = multiply(text.current, [1.0, 0.0, 0.0, 1.0, decoded.advance, 0.0]);
        Ok(())
    }

    fn walk(
        &mut self,
        stream: &Stream,
        path: &SourcePath,
        resources: &Dictionary,
        state: &mut GraphicsState,
        text: &mut TextMatrices,
        stack: &mut Vec<GraphicsState>,
        depth: usize,
    ) -> Result<(), PdfError> {
        let content = decode(stream, &mut self.remaining)?;
        let identities = operation_ids(stream, content.operations.len())?;
        for (operation, identity) in content.operations.iter().zip(identities) {
            self.paint.observe(operation, state.transform, self.box_);
            let current = identity.map(|identity| path.child(identity));
            let args = &operation.operands;
            let first = args.first().and_then(numeric);
            match operation.operator.as_str() {
                "q" => {
                    if stack.len() == 256 {
                        return Err(PdfError::Limit);
                    }
                    stack.push(state.clone());
                }
                "Q" => {
                    if let Some(previous) = stack.pop() {
                        *state = previous;
                    }
                }
                "cm" => {
                    if let Some(matrix) = matrix(args) {
                        state.transform = multiply(state.transform, matrix);
                    } else {
                        state.editable = false;
                    }
                }
                "BT" => {
                    *text = TextMatrices {
                        active: true,
                        ..TextMatrices::default()
                    };
                }
                "ET" => text.active = false,
                "Tm" => {
                    if let Some(matrix) = matrix(args) {
                        text.current = matrix;
                        text.line = matrix;
                        text.known = true;
                    } else {
                        text.known = false;
                    }
                }
                "Td" | "TD" => {
                    if let [x, y] = args.as_slice()
                        && let (Some(x), Some(y)) = (numeric(x), numeric(y))
                    {
                        if operation.operator == "TD" {
                            state.leading = -y;
                        }
                        text.next_line(x, y);
                    }
                }
                "T*" => text.next_line(0.0, -state.leading),
                "Tf" => {
                    if let [name, size] = args.as_slice()
                        && let (Ok(name), Some(size)) = (name.as_name(), numeric(size))
                    {
                        state.font = name.to_vec();
                        state.direct_font = None;
                        state.font_size = size;
                    } else {
                        state.font.clear();
                        state.direct_font = None;
                        state.font_size = 0.0;
                    }
                }
                "Tc" => {
                    if let Some(value) = first {
                        state.char_spacing = value;
                    }
                }
                "Tw" => {
                    if let Some(value) = first {
                        state.word_spacing = value;
                    }
                }
                "Tz" => {
                    if let Some(value) = first {
                        state.scale = value;
                    }
                }
                "TL" => {
                    if let Some(value) = first {
                        state.leading = value;
                    }
                }
                "Ts" => {
                    if let Some(value) = first {
                        state.rise = value;
                    }
                }
                "Tr" => {
                    if let Some(value) = args.first().and_then(|value| value.as_i64().ok()) {
                        state.render_mode = value;
                    }
                }
                "g" => {
                    if let Some(value) = first {
                        state.color = [value.clamp(0.0, 1.0); 3];
                    }
                }
                "rg" => {
                    if args.len() == 3 && args.iter().all(|value| numeric(value).is_some()) {
                        state.color = [
                            numeric(&args[0]).unwrap_or(0.0),
                            numeric(&args[1]).unwrap_or(0.0),
                            numeric(&args[2]).unwrap_or(0.0),
                        ]
                        .map(|value| value.clamp(0.0, 1.0));
                    }
                }
                "k" => {
                    if args.len() == 4
                        && let Some(black) = numeric(&args[3])
                    {
                        state.color = [0, 1, 2].map(|index| {
                            (1.0 - numeric(&args[index]).unwrap_or(0.0) - black).clamp(0.0, 1.0)
                        });
                    }
                }
                "cs" | "sc" | "scn" => state.editable = false,
                "gs" => {
                    if let Some(settings) = args
                        .first()
                        .and_then(|value| value.as_name().ok())
                        .and_then(|name| {
                            child_dictionary(self.document, resources, b"ExtGState")?
                                .get_deref(name, self.document)
                                .ok()
                        })
                        .and_then(|value| value.as_dict().ok())
                    {
                        if settings.has(b"SMask") {
                            state.unmasked = settings
                                .get_deref(b"SMask", self.document)
                                .is_ok_and(|value| value.as_name().ok() == Some(b"None"));
                        }
                        if settings.has(b"BM") {
                            state.normal_blend =
                                settings.get_deref(b"BM", self.document).is_ok_and(|value| {
                                    let first = match value {
                                        Object::Array(values) => values
                                            .first()
                                            .and_then(|item| self.document.dereference(item).ok())
                                            .map(|(_, item)| item),
                                        value => Some(value),
                                    };
                                    matches!(
                                        first.and_then(|item| item.as_name().ok()),
                                        Some(b"Normal" | b"Compatible")
                                    )
                                });
                        }
                        if settings.has(b"ca") {
                            match settings.get_deref(b"ca", self.document).ok().and_then(numeric) {
                                Some(alpha) if (0.0..=1.0).contains(&alpha) => {
                                    state.nonstroking_alpha = alpha;
                                }
                                _ => state.editable = false,
                            }
                        }
                        // An ExtGState font is a reference and size, independent of
                        // the resource names of a page or a nested Form XObject.
                        if settings.has(b"Font") {
                            state.font.clear();
                            state.direct_font = None;
                            state.font_size = 0.0;
                            if let Ok(Object::Array(pair)) = settings.get_deref(b"Font", self.document)
                                && let [Object::Reference(id), size] = pair.as_slice()
                                && let Ok((_, value)) = self.document.dereference(size)
                                && let Some(size) = numeric(value)
                                && self.document.get_dictionary(*id).is_ok()
                            {
                                state.direct_font = Some(*id);
                                state.font_size = size;
                            }
                        }
                    } else {
                        // A malformed gs cannot safely inherit the preceding font.
                        state.editable = false;
                    }
                }
                "Tj" | "TJ" | "'" | "\"" => {
                    self.show(operation, current, resources, state, text)?
                }
                "Do" => {
                    let Some((id, object)) = args
                        .first()
                        .and_then(|value| value.as_name().ok())
                        .and_then(|name| {
                            child_dictionary(self.document, resources, b"XObject")?
                                .get(name)
                                .ok()
                        })
                        .and_then(|value| self.document.dereference(value).ok())
                    else {
                        continue;
                    };
                    let (Some(id), Object::Stream(child), Some(current)) = (id, object, current)
                    else {
                        continue;
                    };
                    match child
                        .dict
                        .get_deref(b"Subtype", self.document)
                        .and_then(Object::as_name)
                        .ok()
                    {
                        Some(b"Form") if depth < MAX_FORM_DEPTH && self.active_forms.insert(id) => {
                            let resources =
                                child_dictionary(self.document, &child.dict, b"Resources")
                                    .unwrap_or(resources);
                            let mut child_state = state.clone();
                            let form_matrix = child
                                .dict
                                .get_deref(b"Matrix", self.document)
                                .ok()
                                .and_then(|value| value.as_array().ok())
                                .and_then(|values| matrix(values));
                            if let Some(transform) = form_matrix {
                                child_state.transform = multiply(child_state.transform, transform);
                            }
                            let bbox = if child.dict.has(b"OC") || child.dict.has(b"Group")
                                || (child.dict.has(b"Matrix") && form_matrix.is_none())
                            {
                                None
                            } else {
                                child.dict.get_deref(b"BBox", self.document).ok()
                                    .and_then(|object| object.as_array().ok())
                                    .and_then(|values| {
                                        let [l, b, r, t] = values.as_slice() else { return None };
                                        Some([numeric(l)?, numeric(b)?, numeric(r)?, numeric(t)?])
                                    })
                            };
                            let form = self.paint.form(child_state.transform, self.box_, bbox);
                            let caller = std::mem::replace(&mut self.paint, form);
                            self.walk(
                                child,
                                &current,
                                resources,
                                &mut child_state,
                                &mut TextMatrices::default(),
                                &mut Vec::new(),
                                depth + 1,
                            )?;
                            let child_paint = std::mem::replace(&mut self.paint, caller);
                            self.paint.merge_form(child_paint);
                            self.active_forms.remove(&id);
                        }
                        Some(b"Image")
                            if state.editable
                                && state.normal_blend
                                && state.unmasked
                                && state.nonstroking_alpha > 0.0 =>
                        {
                            if !child.dict.has(b"Mask")
                                && !child.dict.has(b"SMask")
                                && !child.dict.has(b"ImageMask")
                                && !child.dict.has(b"SMaskInData")
                                && !child.dict.has(b"OC")
                            {
                                self.paint.image(state.transform, self.box_);
                            }
                            let extent = |key| {
                                child
                                    .dict
                                    .get_deref(key, self.document)
                                    .ok()?
                                    .as_i64()
                                    .ok()
                                    .and_then(|value| u32::try_from(value).ok())
                            };
                            let (Some(width), Some(height)) = (extent(b"Width"), extent(b"Height"))
                            else {
                                self.incomplete = true;
                                continue;
                            };
                            if width == 0
                                || height == 0
                                || u64::from(width) * u64::from(height) > 8_000_000
                            {
                                self.incomplete = true;
                                continue;
                            }
                            if let Some(mut object) = self.object(
                                PdfContentObjectKind::Image,
                                &current,
                                state.transform,
                                [0.0, 0.0, 1.0, 1.0],
                            ) {
                                object.flip_y = state.transform[0] * state.transform[3]
                                    - state.transform[1] * state.transform[2]
                                    < 0.0;
                                object.image = Some(PdfContentImageSpec {
                                    asset_id: format!("native-image-{}g{}", id.0, id.1),
                                    image_source_type: None,
                                    crop: [0.0, 0.0, 1.0, 1.0],
                                    width: Some(width),
                                    height: Some(height),
                                    opacity: (state.nonstroking_alpha != 1.0)
                                        .then_some(state.nonstroking_alpha),
                                    visual_signature: None,
                                });
                                self.add(NativeTarget {
                                    object,
                                    image: Some(NativeImage {
                                        id,
                                        info: PdfContentImageInfo { width, height },
                                        orientation: 1,
                                    }),
                                    sources: vec![SourceOperation {
                                        text_offset: 0,
                                        path: current,
                                        replacement: Vec::new(),
                                    }],
                                })?;
                            } else {
                                self.incomplete = true;
                            }
                        }
                        Some(b"Form" | b"Image") => self.incomplete = true,
                        _ => {}
                    }
                }
                _ => {}
            }
        }
        Ok(())
    }
}

pub(super) fn read_page(
    document: &Document,
    page: ObjectId,
    rotation: Option<i32>,
    working_bytes: usize,
    fonts: &mut NativeFonts,
) -> Result<Vec<NativeTarget>, PdfError> {
    read_page_inventory(document, page, rotation, working_bytes, fonts).map(|(targets, _)| targets)
}

pub(super) fn read_page_inventory(
    document: &Document,
    page: ObjectId,
    rotation: Option<i32>,
    working_bytes: usize,
    fonts: &mut NativeFonts,
) -> Result<(Vec<NativeTarget>, bool), PdfError> {
    read_page_with_paint(document, page, rotation, working_bytes, fonts).map(|(items, partial, _)| (items, partial))
}

pub(super) fn read_page_with_paint(
    document: &Document,
    page: ObjectId,
    rotation: Option<i32>,
    working_bytes: usize,
    fonts: &mut NativeFonts,
) -> Result<(Vec<NativeTarget>, bool, Option<[f64; 4]>), PdfError> {
    let box_ = page_tree::visible_page_box(document, page)?;
    let geometry = page_tree::page_geometry(document, page)?;
    let empty = Dictionary::new();
    let resources = content_objects::resources(document, page)?.unwrap_or(&empty);
    let mut reader = PageReader {
        document,
        fonts,
        box_,
        rotation: rotation.unwrap_or(geometry.rotation),
        unit: geometry.width / (box_[2] - box_[0]),
        remaining: MAX_PAGE_BYTES.min(working_bytes / 4),
        targets: Vec::new(),
        incomplete: false,
        active_forms: BTreeSet::new(),
        group_boundary: false,
        paint: PaintBounds::default(),
    };
    let mut state = GraphicsState::default();
    let mut text = TextMatrices::default();
    let mut stack = Vec::new();
    for root in roots(document, page)? {
        reader.walk(
            root.stream,
            &root.path,
            resources,
            &mut state,
            &mut text,
            &mut stack,
            0,
        )?;
    }
    Ok((reader.targets, reader.incomplete, reader.paint.finish()))
}

struct SourceWriter<'doc, 'changes> {
    document: &'doc Document,
    changes: &'changes mut LayerChanges,
    replacements: BTreeMap<SourcePath, Vec<Operation>>,
    remaining: usize,
}

impl SourceWriter<'_, '_> {
    fn affected(&self, path: &SourcePath) -> bool {
        self.replacements
            .keys()
            .any(|candidate| path.contains(candidate))
    }

    fn rewrite(
        &mut self,
        stream: &Stream,
        path: &SourcePath,
        resources: &mut Dictionary,
        depth: usize,
    ) -> Result<Stream, PdfError> {
        if depth > MAX_FORM_DEPTH {
            return Err(PdfError::Limit);
        }
        let content = decode(stream, &mut self.remaining)?;
        let identities = operation_ids(stream, content.operations.len())?;
        let mut operations = Vec::new();
        let mut output_ids = Vec::<Object>::new();
        let mut suppressed_start = None;
        for (mut operation, identity) in content.operations.into_iter().zip(identities) {
            let current = identity.map(|identity| path.child(identity));
            if let Some(replacement) = current
                .as_ref()
                .and_then(|path| self.replacements.get(path))
            {
                suppressed_start.get_or_insert(operations.len());
                for (index, item) in replacement.iter().enumerate() {
                    operations.push(item.clone());
                    output_ids.push(if index + 1 == replacement.len() {
                        Object::Integer(i64::from(identity.unwrap_or(0)))
                    } else {
                        Object::Integer(-1)
                    });
                }
                continue;
            }
            // ET discards the text matrix. Numeric-only TJ advances immediately
            // before it can be mistaken for spaces by extractors. Keep operation
            // identities and quote prefixes, and never touch source kerning or
            // shifts that can position a later show (even in another stream).
            if let Some(start) = suppressed_start.take()
                && operation.operator == "ET"
            {
                for item in &mut operations[start..] {
                    if item.operator == "TJ" {
                        item.operands = vec![Object::Array(Vec::new())];
                    }
                }
            }
            if operation.operator == "Do"
                && let Some(current) = current
                && self.affected(&current)
            {
                let name = operation
                    .operands
                    .first()
                    .ok_or(PdfError::Invalid("Missing native PDF Form operand"))?
                    .as_name()?;
                let xobjects = child_dictionary(self.document, resources, b"XObject")
                    .ok_or(PdfError::Invalid("Missing native PDF Form resources"))?;
                let (_, child) = self.document.dereference(xobjects.get(name)?)?;
                let child = child.as_stream()?;
                if child.dict.get_deref(b"Subtype", self.document)?.as_name()? != b"Form" {
                    return Err(PdfError::Invalid(
                        "Native PDF source path no longer names a Form",
                    ));
                }
                let child_resources =
                    child_dictionary(self.document, &child.dict, b"Resources").unwrap_or(resources);
                let mut child_resources = self.changes.copy_dictionary(child_resources, None)?;
                let mut replacement =
                    self.rewrite(child, &current, &mut child_resources, depth + 1)?;
                replacement.dict.set("Resources", child_resources);
                let id = self.changes.add_stream(replacement)?;
                let mut xobjects = self.changes.copy_dictionary(xobjects, None)?;
                let mut index = 0usize;
                let name = loop {
                    if index > 32_000 {
                        return Err(PdfError::Limit);
                    }
                    let name = format!("OfficeViewerNativeForm{index}").into_bytes();
                    if !xobjects.has(&name) {
                        break name;
                    }
                    index += 1;
                };
                xobjects.set(name.clone(), id);
                resources.set("XObject", xobjects);
                operation.operands = vec![Object::Name(name)];
            }
            operations.push(operation);
            output_ids.push(Object::Integer(identity.map_or(-1, i64::from)));
        }
        let bytes = Content { operations }.encode()?;
        if bytes.len() > MAX_PAGE_BYTES {
            return Err(PdfError::Limit);
        }
        let mut dictionary = self.changes.copy_dictionary(&stream.dict, None)?;
        dictionary.remove(b"Filter");
        dictionary.remove(b"DecodeParms");
        dictionary.remove(b"Length");
        dictionary.set(OPERATIONS_KEY.to_vec(), output_ids);
        Ok(Stream::new(dictionary, bytes))
    }
}

/// Replace a page-local source stream and each affected nested Form. Shared
/// streams and resource dictionaries remain untouched for all other instances.
pub(super) fn stage_source(
    document: &Document,
    page: ObjectId,
    targets: &[NativeTarget],
    promoted: &BTreeSet<&str>,
    resources: &mut Dictionary,
    changes: &mut LayerChanges,
    working_bytes: usize,
) -> Result<Option<Vec<Object>>, PdfError> {
    let mut replacements = BTreeMap::new();
    for target in targets {
        if promoted.contains(target.object.id.as_str()) {
            for source in &target.sources {
                replacements.insert(source.path.clone(), source.replacement.clone());
            }
        }
    }
    if replacements.is_empty() {
        return Ok(None);
    }
    let mut writer = SourceWriter {
        document,
        changes,
        replacements,
        remaining: MAX_PAGE_BYTES.min(working_bytes / 4),
    };
    let mut changed = BTreeMap::<usize, Object>::new();
    for root in roots(document, page)? {
        if writer.affected(&root.path) {
            let mut stream = writer.rewrite(root.stream, &root.path, resources, 0)?;
            // Strip only the occurrence suffix; reuse on one page is counted by
            // roots() again after export, without depending on new object IDs.
            stream.dict.set(
                SOURCE_KEY.to_vec(),
                Object::string_literal(root_token(&root.path)),
            );
            let id = writer.changes.add_stream(stream)?;
            changed.insert(root.index, Object::Reference(id));
        }
    }
    let original = content_objects::content_list(document, document.get_dictionary(page)?)?;
    let mut result = Vec::with_capacity(original.len());
    for (index, value) in original.into_iter().enumerate() {
        result.push(changed.remove(&index).unwrap_or_else(|| value.clone()));
    }
    Ok(Some(result))
}

#[cfg(test)]
#[path = "native_content_tests.rs"]
mod tests;
