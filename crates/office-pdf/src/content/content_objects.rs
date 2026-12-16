//! Editable authored objects are PDF Form XObjects. A private page dictionary
//! indexes their editable properties and the single overlay content stream.
use std::collections::{BTreeMap, BTreeSet};
use std::fmt::Write;

use lopdf::content::Content;
use lopdf::{self, Dictionary, Document, Object, ObjectId, Stream, dictionary};
use serde::{Deserialize, Serialize};
use unicode_bidi::{BidiInfo, Level};

use crate::content::chart::{self, PdfChartSpec};
use crate::content::content_image_extract::{self, PdfContentImageData};
use crate::content::content_images::{
    self, ImageAssets, NativeImage, PdfContentImageSpec,
    PdfVisualSignatureMethod,
};
use crate::content::divider::PdfDividerStrokeStyle;
use crate::content::native_content::{self, NativeTarget};
use crate::content::native_fonts::{NativeFonts, NativeTextMetrics};
use crate::content::structured_content::{MAX_BODY_BYTES, PdfStructuredContent};
use crate::content::structured_layout;
use crate::content::text_style::{PdfTextAutoFit, PdfTextBaseline, PdfTextSpacing};
use crate::content::word_art::{self, PdfWordArtStyle};
use crate::document::page_boxes;
use crate::document::page_tree::{self, PdfError, PdfPageSpec};
use crate::forms::form;
use crate::navigation::link_write;
use crate::security::protection::{self, PdfAccess};

const PRIVATE_KEY: &[u8] = b"OfficeViewerObjects";
const MAX_PAGE_OBJECTS: usize = 512;
const MAX_OBJECTS: usize = 8192;
const MAX_TEXT_BYTES: usize = 65_536;
const MAX_TOTAL_TEXT_BYTES: usize = 2 * 1024 * 1024;
const MAX_ID_BYTES: usize = 256;
const MAX_FONT_NAME_BYTES: usize = 1024;
const MAX_OUTPUT_BYTES: usize = 16 * 1024 * 1024;
const MAX_RESOURCE_COUNT: usize = 32_000;

#[derive(Debug, Clone, Copy, PartialEq, Eq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub enum PdfContentObjectKind {
    Text,
    Rectangle,
    Ellipse,
    Line,
    Image,
    Divider,
    Paragraph,
    List,
    Table,
}

impl PdfContentObjectKind {
    fn name(self) -> &'static str {
        match self {
            Self::Text => "Text",
            Self::Rectangle => "Rectangle",
            Self::Ellipse => "Ellipse",
            Self::Line => "Line",
            Self::Image => "Image",
            Self::Divider => "Divider",
            Self::Paragraph => "Paragraph",
            Self::List => "List",
            Self::Table => "Table",
        }
    }

    fn parse(value: &[u8]) -> Option<Self> {
        match value {
            b"Text" => Some(Self::Text),
            b"Rectangle" => Some(Self::Rectangle),
            b"Ellipse" => Some(Self::Ellipse),
            b"Line" => Some(Self::Line),
            b"Image" => Some(Self::Image),
            b"Divider" => Some(Self::Divider),
            b"Paragraph" => Some(Self::Paragraph),
            b"List" => Some(Self::List),
            b"Table" => Some(Self::Table),
            _ => None,
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub enum PdfContentAlignment {
    Left,
    Center,
    Right,
    Justify,
}

impl PdfContentAlignment {
    fn name(self) -> &'static str {
        match self {
            Self::Left => "Left",
            Self::Center => "Center",
            Self::Right => "Right",
            Self::Justify => "Justify",
        }
    }
    fn parse(value: &[u8]) -> Option<Self> {
        match value {
            b"Left" => Some(Self::Left),
            b"Center" => Some(Self::Center),
            b"Right" => Some(Self::Right),
            b"Justify" => Some(Self::Justify),
            _ => None,
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub enum PdfContentDirection {
    Ltr,
    Rtl,
    Vertical,
}

impl PdfContentDirection {
    fn name(self) -> &'static str {
        match self {
            Self::Ltr => "Ltr",
            Self::Rtl => "Rtl",
            Self::Vertical => "Vertical",
        }
    }
    fn parse(value: &[u8]) -> Option<Self> {
        match value {
            b"Ltr" => Some(Self::Ltr),
            b"Rtl" => Some(Self::Rtl),
            b"Vertical" => Some(Self::Vertical),
            _ => None,
        }
    }
}

fn default_visibility() -> bool {
    true
}

/// One authored object. Bounds are normalized screen coordinates in the
/// page rotation recorded by basisRotation. Angle is clockwise about center.
/// Font and line sizes are physical PDF points, including UserUnit.
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfContentObjectSpec {
    pub id: String,
    pub kind: PdfContentObjectKind,
    pub bounds: [f64; 4],
    pub angle: f64,
    pub fill: Option<[f64; 3]>,
    pub stroke: Option<[f64; 3]>,
    pub line_width: f64,
    pub text: String,
    pub font_name: String,
    pub font_size: f64,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub native_metrics: Option<NativeTextMetrics>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub auto_fit: Option<PdfTextAutoFit>,
    /// Minimum authored height in physical points, independent of UserUnit.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub auto_fit_min_height: Option<f64>,
    /// Authored percentage. Omission preserves the legacy 100% fallback.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub horizontal_scale: Option<f64>,
    /// Physical points, independent of the PDF page's UserUnit.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub char_spacing: Option<f64>,
    pub bold: bool,
    pub italic: bool,
    #[serde(default)]
    pub underline: bool,
    #[serde(default)]
    pub strikeout: bool,
    #[serde(default, skip_serializing_if = "PdfTextBaseline::is_normal")]
    pub baseline: PdfTextBaseline,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub text_background_color: Option<[f64; 3]>,
    pub text_color: [f64; 3],
    pub alignment: PdfContentAlignment,
    pub wrap: bool,
    pub direction: PdfContentDirection,
    #[serde(default)]
    pub flip_x: bool,
    /// Reflect object content in its local vertical axis, independently of page rotation.
    #[serde(default)]
    pub flip_y: bool,
    #[serde(default = "default_visibility")]
    pub visible: bool,
    #[serde(default)]
    pub locked: bool,
    #[serde(default)]
    pub basis_rotation: Option<i32>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub image: Option<PdfContentImageSpec>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub divider_style: Option<PdfDividerStrokeStyle>,
    /// Paragraph, list, or table data with its own editable records.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub body: Option<PdfStructuredContent>,
    /// Native text fill, outline, effects and DrawingML warp selection.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub word_art: Option<PdfWordArtStyle>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub chart: Option<PdfChartSpec>,
}

/// The authoring record and current physical page identity. Its native Form
/// remains independently visible and selectable in ordinary PDF readers.
#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct PdfNativeContentObject {
    pub source_index: usize,
    pub rotation: i32,
    #[serde(flatten)]
    pub object: PdfContentObjectSpec,
}

fn charge(budget: &mut usize, amount: usize) -> Result<(), PdfError> {
    *budget = budget.checked_sub(amount).ok_or(PdfError::Limit)?;
    Ok(())
}

fn rotation_valid(rotation: i32) -> bool {
    matches!(rotation, 0 | 90 | 180 | 270)
}

pub(super) fn validate(spec: &PdfContentObjectSpec, budget: &mut usize) -> Result<(), PdfError> {
    let [left, top, right, bottom] = spec.bounds;
    let rgb = |color: [f64; 3]| {
        color
            .iter()
            .all(|component| (0.0..=1.0).contains(component))
    };
    let shape_bounds = if spec.kind == PdfContentObjectKind::Line {
        left <= right && top <= bottom && (left < right || top < bottom)
    } else {
        left < right && top < bottom
    };
    if spec.id.trim().is_empty()
        || spec.id.len() > MAX_ID_BYTES
        || spec.font_name.len() > MAX_FONT_NAME_BYTES
        || spec.text.len() > MAX_TEXT_BYTES
        || spec
            .text
            .chars()
            .any(|ch| ch.is_control() && !matches!(ch, '\r' | '\n' | '\t'))
        || !spec.bounds.iter().all(|value| (-1e6..=1e6).contains(value))
        || !shape_bounds
        || !spec.angle.is_finite()
        || !spec.fill.is_none_or(rgb)
        || !spec.stroke.is_none_or(rgb)
        || !rgb(spec.text_color)
        || !spec.text_background_color.is_none_or(rgb)
        || !(0.0..=72.0).contains(&spec.line_width)
        || !(1.0..=288.0).contains(&spec.font_size)
        || spec.native_metrics.as_ref().is_some_and(|m| {
            spec.kind != PdfContentObjectKind::Text || m.font_name.len() > MAX_FONT_NAME_BYTES || !m.valid()
        })
        || !spec.horizontal_scale.is_none_or(f64::is_finite)
        || !spec.char_spacing.is_none_or(f64::is_finite)
        || !spec
            .auto_fit_min_height
            .is_none_or(|height| height.is_finite() && (0.0..=1e6).contains(&height))
        || !spec.basis_rotation.is_none_or(rotation_valid)
    {
        return Err(PdfError::Invalid("Invalid PDF content object"));
    }
    if let Some(metrics) = &spec.native_metrics {
        charge(budget, metrics.font_name.len() + std::mem::size_of_val(metrics.widths.as_slice()))?;
    }
    if (spec.auto_fit.is_some() || spec.auto_fit_min_height.is_some())
        && (!matches!(
            spec.kind,
            PdfContentObjectKind::Text
                | PdfContentObjectKind::Paragraph
                | PdfContentObjectKind::List
        ) || spec.word_art.is_some())
    {
        return Err(PdfError::Invalid(
            "PDF auto-fit requires an editable text object",
        ));
    }
    if spec.kind == PdfContentObjectKind::Line && spec.stroke.is_none() {
        return Err(PdfError::Invalid("PDF line object requires a stroke"));
    }
    match (spec.kind, &spec.body) {
        (PdfContentObjectKind::Text, Some(body @ PdfStructuredContent::Paragraph { blocks }))
            if spec.word_art.is_none() =>
        {
            let mut offset = 0;
            for (index, block) in blocks.iter().enumerate() {
                if index > 0 {
                    if spec.text.as_bytes().get(offset) != Some(&b'\n') {
                        return Err(PdfError::Invalid(
                            "PDF text-box story differs from its text",
                        ));
                    }
                    offset += 1;
                }
                let end = offset
                    .checked_add(block.text.len())
                    .ok_or(PdfError::Limit)?;
                if spec.text.as_bytes().get(offset..end) != Some(block.text.as_bytes()) {
                    return Err(PdfError::Invalid(
                        "PDF text-box story differs from its text",
                    ));
                }
                offset = end;
            }
            if offset != spec.text.len() {
                return Err(PdfError::Invalid(
                    "PDF text-box story differs from its text",
                ));
            }
            body.validate(budget)?;
        }
        (PdfContentObjectKind::Paragraph, Some(body @ PdfStructuredContent::Paragraph { .. }))
        | (PdfContentObjectKind::List, Some(body @ PdfStructuredContent::List { .. }))
        | (PdfContentObjectKind::Table, Some(body @ PdfStructuredContent::Table { .. }))
            if spec.text.is_empty() =>
        {
            body.validate(budget)?
        }
        (
            PdfContentObjectKind::Paragraph
            | PdfContentObjectKind::List
            | PdfContentObjectKind::Table,
            _,
        )
        | (_, Some(_)) => {
            return Err(PdfError::Invalid(
                "Structured PDF content differs from its element kind",
            ));
        }
        _ => {}
    }
    if spec.kind == PdfContentObjectKind::Divider {
        if spec.fill.is_some() || spec.line_width <= 0.0 || !spec.text.is_empty() {
            return Err(PdfError::Invalid(
                "PDF divider requires an unfilled vector with a positive stroke width",
            ));
        }
        if let Some(style) = &spec.divider_style {
            style.validate()?;
        }
    } else if spec.divider_style.is_some() {
        return Err(PdfError::Invalid("PDF divider style requires a divider"));
    }
    match (spec.kind, &spec.image) {
        (PdfContentObjectKind::Image, Some(image)) => content_images::validate_spec(image)?,
        (PdfContentObjectKind::Image, None) | (_, Some(_)) => {
            return Err(PdfError::Invalid("Invalid PDF image object data"));
        }
        _ => {}
    }
    if let Some(style) = &spec.word_art {
        if spec.kind != PdfContentObjectKind::Text {
            return Err(PdfError::Invalid("PDF WordArt requires a text object"));
        }
        style.validate()?;
        let bytes = serde_json::to_vec(style)
            .map_err(|_| PdfError::Invalid("Invalid PDF WordArt style"))?;
        if bytes.len() > word_art::MAX_STYLE_BYTES {
            return Err(PdfError::Limit);
        }
        charge(budget, bytes.len())?;
    }
    if let Some(chart) = &spec.chart {
        if spec.kind != PdfContentObjectKind::Rectangle || !spec.text.is_empty() {
            return Err(PdfError::Invalid(
                "Editable PDF charts require a rectangle object",
            ));
        }
        chart.validate()?;
        let bytes =
            serde_json::to_vec(chart).map_err(|_| PdfError::Invalid("Invalid PDF chart data"))?;
        if bytes.len() > chart::MAX_CHART_BYTES {
            return Err(PdfError::Limit);
        }
        charge(budget, bytes.len())?;
    }
    charge(
        budget,
        spec.id.len()
            + if spec.kind == PdfContentObjectKind::Text && spec.body.is_some() {
                0 // The canonical story was charged above; this text is its compatibility mirror.
            } else {
                spec.text.len()
            }
            + spec.font_name.len()
            + spec.image.as_ref().map_or(0, |image| image.asset_id.len()),
    )
}

fn reference(document: &Document, object: &Object) -> Option<ObjectId> {
    document.dereference(object).ok()?.0
}

fn dictionary<'doc>(
    document: &'doc Document,
    owner: &'doc Dictionary,
    key: &[u8],
) -> Option<&'doc Dictionary> {
    owner.get_deref(key, document).ok()?.as_dict().ok()
}

pub(super) fn resources(
    document: &Document,
    mut page: ObjectId,
) -> Result<Option<&Dictionary>, PdfError> {
    let mut seen = BTreeSet::new();
    for _ in 0..64 {
        if !seen.insert(page) {
            return Err(PdfError::Invalid("Cyclic PDF resources inheritance"));
        }
        let leaf = document.get_dictionary(page)?;
        if let Ok(value) = leaf.get_deref(b"Resources", document)
            && !matches!(value, Object::Null)
        {
            return Ok(Some(value.as_dict()?));
        }
        let Some(parent) = leaf
            .get(b"Parent")
            .ok()
            .and_then(|value| reference(document, value))
        else {
            return Ok(None);
        };
        page = parent;
    }
    Err(PdfError::Limit)
}

pub(super) fn content_list<'doc>(
    document: &'doc Document,
    page: &'doc Dictionary,
) -> Result<Vec<&'doc Object>, PdfError> {
    let Ok(content) = page.get(b"Contents") else {
        return Ok(Vec::new());
    };
    let (_, resolved) = document.dereference(content)?;
    match resolved {
        Object::Null => Ok(Vec::new()),
        Object::Array(values) if values.len() <= MAX_RESOURCE_COUNT => Ok(values.iter().collect()),
        Object::Array(_) => Err(PdfError::Limit),
        Object::Stream(_) => Ok(vec![content]),
        _ => Err(PdfError::Invalid("Invalid PDF page content list")),
    }
}

struct OwnedLayer<'doc> {
    overlay: ObjectId,
    resource_key: &'doc [u8],
    objects: &'doc [Object],
}

fn read_layer<'doc>(
    document: &'doc Document,
    page_id: ObjectId,
) -> Result<Option<OwnedLayer<'doc>>, PdfError> {
    let page = document.get_dictionary(page_id)?;
    let Some(metadata) = dictionary(document, page, PRIVATE_KEY) else {
        return Ok(None);
    };
    if !metadata.has_type(b"OfficeViewerObjectLayer") {
        return Ok(None);
    }
    let invalid = || PdfError::Invalid("Invalid native PDF author object layer");
    if metadata
        .get_deref(b"Version", document)
        .and_then(Object::as_i64)
        .ok()
        != Some(1)
    {
        return Err(invalid());
    }
    let overlay = metadata
        .get(b"Overlay")
        .ok()
        .and_then(|value| reference(document, value))
        .ok_or_else(invalid)?;
    let layer = metadata
        .get(b"Layer")
        .ok()
        .and_then(|value| reference(document, value))
        .ok_or_else(invalid)?;
    let key = metadata.get_deref(b"Resource", document)?.as_name()?;
    if key.is_empty() || key.len() > 64 || !key.iter().all(u8::is_ascii_alphanumeric) {
        return Err(invalid());
    }
    let resource_dict = resources(document, page_id)?
        .and_then(|owner| dictionary(document, owner, b"XObject"))
        .ok_or_else(invalid)?;
    if resource_dict
        .get(key)
        .ok()
        .and_then(|value| reference(document, value))
        != Some(layer)
    {
        return Err(invalid());
    }
    let form = document.get_object(layer)?.as_stream()?;
    if form
        .dict
        .get_deref(b"Subtype", document)
        .and_then(Object::as_name)
        .ok()
        != Some(b"Form".as_slice())
        || form
            .dict
            .get_deref(b"OfficeViewerLayer", document)
            .and_then(Object::as_name)
            .ok()
            != Some(b"Objects".as_slice())
    {
        return Err(invalid());
    }
    let count = content_list(document, page)?
        .iter()
        .filter(|value| reference(document, value) == Some(overlay))
        .count();
    if count != 1 {
        return Err(invalid());
    }
    let stream = document.get_object(overlay)?.as_stream()?;
    if stream
        .dict
        .get_deref(b"OfficeViewerLayer", document)
        .and_then(Object::as_name)
        .ok()
        != Some(b"PageContents".as_slice())
    {
        return Err(invalid());
    }
    let contents = stream.get_plain_content_with_limit(4096)?;
    let operations = Content::decode(&contents)?.operations;
    let [save, draw, restore] = operations.as_slice() else {
        return Err(invalid());
    };
    if save.operator != "q"
        || !save.operands.is_empty()
        || draw.operator != "Do"
        || draw.operands.first().and_then(|value| value.as_name().ok()) != Some(key)
        || draw.operands.len() != 1
        || restore.operator != "Q"
        || !restore.operands.is_empty()
    {
        return Err(invalid());
    }
    let objects = metadata.get_deref(b"Objects", document)?.as_array()?;
    if objects.len() > MAX_PAGE_OBJECTS {
        return Err(PdfError::Limit);
    }
    Ok(Some(OwnedLayer {
        overlay,
        resource_key: key,
        objects,
    }))
}

/// The owned author overlay is isolated from original text editing. Its
/// stream is verified to contain only the single Form XObject invocation.
pub(crate) fn owned_streams(
    document: &Document,
    page: ObjectId,
) -> Result<Option<ObjectId>, PdfError> {
    Ok(read_layer(document, page)?.map(|layer| layer.overlay))
}

fn embedded_string(
    document: &Document,
    owner: &Dictionary,
    key: &[u8],
    limit: usize,
) -> Result<String, PdfError> {
    let value = owner.get_deref(key, document)?;
    let bytes = value.as_str()?;
    if bytes.len() > limit.saturating_mul(2).saturating_add(2) {
        return Err(PdfError::Limit);
    }
    let result = lopdf::decode_text_string(value)?;
    if result.len() > limit {
        return Err(PdfError::Limit);
    }
    Ok(result)
}

fn numeric_array<const N: usize>(
    document: &Document,
    owner: &Dictionary,
    key: &[u8],
) -> Result<[f64; N], PdfError> {
    let values = owner.get_deref(key, document)?.as_array()?;
    if values.len() != N {
        return Err(PdfError::Invalid("Invalid PDF object metadata coordinate"));
    }
    let mut result = [0.0; N];
    for (index, value) in values.iter().enumerate() {
        result[index] = document.dereference(value)?.1.as_float_f64()?;
    }
    Ok(result)
}

fn optional_color(
    document: &Document,
    owner: &Dictionary,
    key: &[u8],
) -> Result<Option<[f64; 3]>, PdfError> {
    if !owner.has(key) || matches!(owner.get_deref(key, document)?, Object::Null) {
        Ok(None)
    } else {
        numeric_array(document, owner, key).map(Some)
    }
}

fn read_spec(document: &Document, owner: &Dictionary) -> Result<PdfContentObjectSpec, PdfError> {
    let invalid = || PdfError::Invalid("Invalid authored PDF object metadata");
    let name =
        |key: &[u8]| -> Result<&[u8], PdfError> { Ok(owner.get_deref(key, document)?.as_name()?) };
    let number = |key: &[u8]| -> Result<f64, PdfError> {
        Ok(owner.get_deref(key, document)?.as_float_f64()?)
    };
    let boolean =
        |key: &[u8]| -> Result<bool, PdfError> { Ok(owner.get_deref(key, document)?.as_bool()?) };
    let rotation = owner.get_deref(b"BasisRotation", document)?.as_i64()?;
    let rotation = i32::try_from(rotation).map_err(|_| invalid())?;
    let kind = PdfContentObjectKind::parse(name(b"Kind")?).ok_or_else(invalid)?;
    let image = if kind == PdfContentObjectKind::Image {
        let native = read_native_image(document, owner)?;
        Some(PdfContentImageSpec {
            asset_id: embedded_string(document, owner, b"ImageID", MAX_ID_BYTES)?,
            image_source_type: owner
                .get_deref(b"ImageSourceType", document)
                .and_then(Object::as_name)
                .ok()
                .and_then(content_images::PdfImageSourceType::from_pdf_name),
            crop: numeric_array(document, owner, b"Crop")?,
            width: Some(native.info.width),
            height: Some(native.info.height),
            opacity: owner.has(b"ImageOpacity").then(|| number(b"ImageOpacity")).transpose()?,
            visual_signature: owner
                .get_deref(b"VisualSignature", document)
                .and_then(Object::as_name)
                .ok()
                .and_then(PdfVisualSignatureMethod::from_pdf_name),
        })
    } else {
        None
    };
    Ok(PdfContentObjectSpec {
        id: embedded_string(document, owner, b"ID", MAX_ID_BYTES)?,
        kind,
        bounds: numeric_array(document, owner, b"Bounds")?,
        angle: number(b"Angle")?,
        fill: optional_color(document, owner, b"Fill")?,
        stroke: optional_color(document, owner, b"Stroke")?,
        line_width: number(b"LineWidth")?,
        text: embedded_string(document, owner, b"Text", MAX_TEXT_BYTES)?,
        font_name: embedded_string(document, owner, b"FontName", MAX_FONT_NAME_BYTES)?,
        font_size: number(b"FontSize")?,
        native_metrics: if owner.has(b"NativeMetrics") {
            let bytes = owner.get_deref(b"NativeMetrics", document)?.as_str()?;
            if bytes.len() > MAX_BODY_BYTES {
                return Err(PdfError::Limit);
            }
            Some(serde_json::from_slice(bytes).map_err(|_| invalid())?)
        } else {
            None
        },
        auto_fit: if owner.has(b"AutoFit") {
            Some(PdfTextAutoFit::parse(name(b"AutoFit")?).ok_or_else(invalid)?)
        } else {
            None
        },
        auto_fit_min_height: if owner.has(b"AutoFitMinHeight") {
            Some(number(b"AutoFitMinHeight")?)
        } else {
            None
        },
        horizontal_scale: if owner.has(b"HorizontalScale") {
            Some(number(b"HorizontalScale")?)
        } else {
            None
        },
        char_spacing: if owner.has(b"CharSpacing") {
            Some(number(b"CharSpacing")?)
        } else {
            None
        },
        bold: boolean(b"Bold")?,
        italic: boolean(b"Italic")?,
        underline: owner.has(b"Underline") && boolean(b"Underline")?,
        strikeout: owner.has(b"Strikeout") && boolean(b"Strikeout")?,
        baseline: if owner.has(b"TextBaseline") {
            PdfTextBaseline::parse(name(b"TextBaseline")?).ok_or_else(invalid)?
        } else {
            PdfTextBaseline::Normal
        },
        text_background_color: optional_color(document, owner, b"TextBackgroundColor")?,
        text_color: numeric_array(document, owner, b"TextColor")?,
        alignment: PdfContentAlignment::parse(name(b"Alignment")?).ok_or_else(invalid)?,
        wrap: boolean(b"Wrap")?,
        direction: PdfContentDirection::parse(name(b"Direction")?).ok_or_else(invalid)?,
        flip_x: boolean(b"FlipX")?,
        flip_y: owner.has(b"FlipY") && boolean(b"FlipY")?,
        visible: !owner.has(b"Visible") || boolean(b"Visible")?,
        locked: owner.has(b"Locked") && boolean(b"Locked")?,
        basis_rotation: Some(rotation),
        image,
        divider_style: PdfDividerStrokeStyle::read(document, owner)?,
        body: if owner.has(b"StructuredBody") {
            let bytes = owner.get_deref(b"StructuredBody", document)?.as_str()?;
            if bytes.len() > MAX_BODY_BYTES {
                return Err(PdfError::Limit);
            }
            Some(
                serde_json::from_slice(bytes)
                    .map_err(|_| PdfError::Invalid("Invalid authored PDF content body"))?,
            )
        } else {
            None
        },
        word_art: if owner.has(b"WordArt") {
            let bytes = owner.get_deref(b"WordArt", document)?.as_str()?;
            if bytes.len() > word_art::MAX_STYLE_BYTES {
                return Err(PdfError::Limit);
            }
            Some(
                serde_json::from_slice(bytes)
                    .map_err(|_| PdfError::Invalid("Invalid authored PDF WordArt"))?,
            )
        } else {
            None
        },
        chart: if owner.has(b"Chart") {
            let bytes = owner.get_deref(b"Chart", document)?.as_str()?;
            if bytes.len() > chart::MAX_CHART_BYTES {
                return Err(PdfError::Limit);
            }
            Some(
                serde_json::from_slice(bytes)
                    .map_err(|_| PdfError::Invalid("Invalid authored PDF chart data"))?,
            )
        } else {
            None
        },
    })
}

fn read_native_image(document: &Document, owner: &Dictionary) -> Result<NativeImage, PdfError> {
    let form = owner.get_deref(b"Form", document)?.as_stream()?;
    let resources = form.dict.get_deref(b"Resources", document)?.as_dict()?;
    let xobjects = resources.get_deref(b"XObject", document)?.as_dict()?;
    let id = reference(document, xobjects.get(b"Image")?)
        .ok_or(PdfError::Invalid("Missing authored PDF image reference"))?;
    content_images::read_embedded(document, id)
}

/// Recover the source image and orientation of one native authored PDF object.
///
/// The selected physical page must own the object record. Encrypted files use
/// the supplied credential and must grant copying before reading the asset.
pub fn read_authored_pdf_image(
    source: &[u8],
    source_index: usize,
    object_id: &str,
    password: Option<&str>,
    working_bytes: usize,
    output_bytes: usize,
) -> Result<PdfContentImageData, PdfError> {
    if object_id.trim().is_empty() || object_id.len() > MAX_ID_BYTES {
        return Err(PdfError::Invalid("Invalid authored PDF image ID"));
    }
    let (document, permissions) = protection::load_authenticated(source, password, working_bytes)?;
    if permissions.is_some_and(|permission| !permission.grant(PdfAccess::Copy)) {
        return Err(PdfError::PermissionDenied);
    }
    let root = page_tree::page_root(&document)?;
    let pages = page_tree::source_pages(&document, root)?;
    let page = pages
        .get(source_index)
        .ok_or(PdfError::Invalid("Missing PDF image source page"))?;
    let layer = read_layer(&document, *page)?;
    if layer.is_none() || object_id.starts_with("native-image-") {
        let mut fonts = NativeFonts::new(working_bytes);
        if let Some(image) =
            native_content::read_page(&document, *page, None, working_bytes, &mut fonts)?
                .into_iter()
                .find(|target| target.object.id == object_id)
                .and_then(|target| target.image)
        {
            return content_image_extract::extract(
                &document,
                image,
                working_bytes.saturating_sub(source.len()),
                output_bytes,
            );
        }
        if layer.is_none() {
            return Err(PdfError::Invalid("Missing native PDF image target"));
        }
    }
    let layer = layer.ok_or(PdfError::Invalid("Missing authored PDF image layer"))?;
    let mut owner = None;
    for value in layer.objects {
        let candidate = document.dereference(value)?.1.as_dict()?;
        if embedded_string(&document, candidate, b"ID", MAX_ID_BYTES)? == object_id
            && owner.replace(candidate).is_some()
        {
            return Err(PdfError::Invalid("Duplicate authored PDF image ID"));
        }
    }
    let owner = owner.ok_or(PdfError::Invalid("Missing authored PDF image"))?;
    if PdfContentObjectKind::parse(owner.get_deref(b"Kind", &document)?.as_name()?)
        != Some(PdfContentObjectKind::Image)
    {
        return Err(PdfError::Invalid("Selected PDF object is not an image"));
    }
    let image = read_native_image(&document, owner)?;
    content_image_extract::extract(
        &document,
        image,
        working_bytes.saturating_sub(source.len()),
        output_bytes,
    )
}

fn numbers<const N: usize>(values: [f64; N]) -> Vec<Object> {
    values.into_iter().map(Object::Real).collect()
}

fn write_spec(
    spec: &PdfContentObjectSpec,
    basis_rotation: i32,
    object: ObjectId,
    budget: &mut usize,
) -> Result<Dictionary, PdfError> {
    let mut metadata = dictionary! {
        "ID" => lopdf::text_string(&spec.id), "Kind" => spec.kind.name(), "Bounds" => numbers(spec.bounds),
        "Angle" => spec.angle.rem_euclid(360.0), "LineWidth" => spec.line_width,
        "Text" => lopdf::text_string(&spec.text), "FontName" => lopdf::text_string(&spec.font_name), "FontSize" => spec.font_size,
        "Bold" => spec.bold, "Italic" => spec.italic, "Underline" => spec.underline, "Strikeout" => spec.strikeout,
        "TextColor" => numbers(spec.text_color), "Alignment" => spec.alignment.name(),
        "Wrap" => spec.wrap, "Direction" => spec.direction.name(), "FlipX" => spec.flip_x, "FlipY" => spec.flip_y, "BasisRotation" => basis_rotation,
        "Visible" => spec.visible, "Locked" => spec.locked,
        "Form" => object,
    };
    if let Some(fill) = spec.fill {
        metadata.set("Fill", numbers(fill));
    }
    if !spec.baseline.is_normal() {
        metadata.set("TextBaseline", spec.baseline.name());
    }
    if let Some(background) = spec.text_background_color {
        metadata.set("TextBackgroundColor", numbers(background));
    }
    if let Some(scale) = spec.horizontal_scale {
        metadata.set("HorizontalScale", scale);
    }
    if let Some(spacing) = spec.char_spacing {
        metadata.set("CharSpacing", spacing);
    }
    if let Some(metrics) = &spec.native_metrics {
        let bytes = serde_json::to_vec(metrics).map_err(|_| PdfError::Invalid("Invalid PDF font metrics"))?;
        if bytes.len() > MAX_BODY_BYTES {
            return Err(PdfError::Limit);
        }
        charge(budget, bytes.len())?;
        metadata.set("NativeMetrics", Object::String(bytes, lopdf::StringFormat::Hexadecimal));
    }
    if let Some(fit) = spec.auto_fit {
        metadata.set("AutoFit", fit.name());
    }
    if let Some(height) = spec.auto_fit_min_height {
        metadata.set("AutoFitMinHeight", height);
    }
    if let Some(stroke) = spec.stroke {
        metadata.set("Stroke", numbers(stroke));
    }
    if let Some(style) = &spec.divider_style {
        metadata.set("DividerStyle", style.metadata());
    }
    if let Some(body) = &spec.body {
        // File-private authoring data. The Worker control DTO stays typed and
        // standard readers consume the separately written vector/text stream.
        let encoded = serde_json::to_vec(body)
            .map_err(|_| PdfError::Invalid("Invalid authored PDF content body"))?;
        if encoded.len() > MAX_BODY_BYTES {
            return Err(PdfError::Limit);
        }
        charge(budget, encoded.len())?;
        metadata.set(
            "StructuredBody",
            Object::String(encoded, lopdf::StringFormat::Hexadecimal),
        );
    }
    if let Some(style) = &spec.word_art {
        let bytes = serde_json::to_vec(style)
            .map_err(|_| PdfError::Invalid("Invalid PDF WordArt style"))?;
        charge(budget, bytes.len())?;
        metadata.set(
            "WordArt",
            Object::String(bytes, lopdf::StringFormat::Hexadecimal),
        );
    }
    if let Some(chart) = &spec.chart {
        let bytes =
            serde_json::to_vec(chart).map_err(|_| PdfError::Invalid("Invalid PDF chart data"))?;
        charge(budget, bytes.len())?;
        metadata.set(
            "Chart",
            Object::String(bytes, lopdf::StringFormat::Hexadecimal),
        );
    }
    if let Some(image) = &spec.image {
        metadata.set("ImageID", lopdf::text_string(&image.asset_id));
        if let Some(source_type) = image.image_source_type {
            metadata.set("ImageSourceType", source_type.pdf_name());
        }
        metadata.set("Crop", numbers(image.crop));
        if let Some(alpha) = image.opacity {
            metadata.set("ImageOpacity", alpha);
        }
        if let Some(method) = image.visual_signature {
            metadata.set("VisualSignature", method.pdf_name());
        }
    }
    Ok(metadata)
}

/// Read author objects while retaining the coordinate basis used for their
/// physical placement. An ordinary page rotation leaves the native Form intact.
pub(crate) fn read_content_objects(
    document: &Document,
    pages: &[ObjectId],
) -> Result<Vec<PdfNativeContentObject>, PdfError> {
    let mut result = Vec::new();
    let mut text_budget = MAX_TOTAL_TEXT_BYTES;
    for (source_index, &page) in pages.iter().enumerate() {
        let Some(layer) = read_layer(document, page)? else {
            continue;
        };
        let mut ids = BTreeSet::new();
        let rotation = page_tree::page_geometry(document, page)?.rotation;
        for value in layer.objects {
            let object = read_spec(document, document.dereference(value)?.1.as_dict()?)?;
            validate(&object, &mut text_budget)?;
            if !ids.insert(object.id.clone()) {
                return Err(PdfError::Invalid("Duplicate PDF content object ID"));
            }
            if result.len() == MAX_OBJECTS {
                return Err(PdfError::Limit);
            }
            result.push(PdfNativeContentObject {
                source_index,
                rotation,
                object,
            });
        }
    }
    Ok(result)
}

/// Import-time source targets share the existing editable object model. Their
/// opaque IDs retain the complete operation path, including painted Form reuse.
/// The original raster remains authoritative until an object actually changes.
pub(crate) fn read_editable_content_objects(
    document: &Document,
    pages: &[ObjectId],
    working_bytes: usize,
) -> Result<(Vec<PdfNativeContentObject>, bool), PdfError> {
    read_editable_inventory(document, pages, working_bytes, None)
}

pub(crate) fn read_editable_inventory(
    document: &Document,
    pages: &[ObjectId],
    working_bytes: usize,
    mut native_paint: Option<&mut [Option<[f64; 4]>]>,
) -> Result<(Vec<PdfNativeContentObject>, bool), PdfError> {
    let authored = read_content_objects(document, pages)?;
    let mut result = Vec::new();
    let mut fonts = NativeFonts::new(working_bytes);
    let mut budget = MAX_TOTAL_TEXT_BYTES;
    for entry in &authored {
        validate(&entry.object, &mut budget)?;
    }
    let mut reserved = authored.len();
    let mut authored = authored.into_iter().peekable();
    let mut incomplete = false;
    for (source_index, &page) in pages.iter().enumerate() {
        let mut ids = BTreeSet::new();
        let mut page_authored = Vec::new();
        while authored
            .peek()
            .is_some_and(|entry| entry.source_index == source_index)
        {
            let Some(entry) = authored.next() else {
                break;
            };
            page_authored.push(entry);
        }
        if page_authored.len() >= MAX_PAGE_OBJECTS || result.len() + reserved >= MAX_OBJECTS {
            incomplete = true;
        } else {
            // A previously readable PDF stays open when a source page's native
            // edit inventory cannot be built. Its drawing remains available.
            match native_content::read_page_with_paint(
                document,
                page,
                None,
                working_bytes,
                &mut fonts,
            ) {
                Ok((targets, page_incomplete, paint)) => {
                    if let Some(entry) = native_paint.as_deref_mut().and_then(|pages| pages.get_mut(source_index)) {
                        *entry = paint;
                    }
                    incomplete |= page_incomplete;
                    let rotation = page_tree::page_geometry(document, page)?.rotation;
                    for target in targets {
                        if ids.len() + page_authored.len() >= MAX_PAGE_OBJECTS
                            || result.len() + reserved >= MAX_OBJECTS
                        {
                            incomplete = true;
                            break;
                        }
                        let mut next_budget = budget;
                        if validate(&target.object, &mut next_budget).is_err() {
                            incomplete = true;
                            continue;
                        }
                        budget = next_budget;
                        if !ids.insert(target.object.id.clone()) {
                            return Err(PdfError::Invalid(
                                "Duplicate native PDF content object ID",
                            ));
                        }
                        result.push(PdfNativeContentObject {
                            source_index,
                            rotation,
                            object: target.object,
                        });
                    }
                }
                Err(_) => incomplete = true,
            }
        }
        for entry in page_authored {
            reserved -= 1;
            if !ids.insert(entry.object.id.clone()) {
                return Err(PdfError::Invalid(
                    "Duplicate native and authored PDF object ID",
                ));
            }
            if result.len() == MAX_OBJECTS {
                return Err(PdfError::Limit);
            }
            result.push(entry);
        }
    }
    Ok((result, incomplete || fonts.incomplete()))
}

/// Object replacement validation must not count source text a second time.
/// This changes only its temporary document, and retains the author layer.
pub(crate) fn exclude_native_text_sources(
    document: &mut Document,
    page: ObjectId,
    ids: &[String],
    working_bytes: usize,
) -> Result<(), PdfError> {
    if ids.is_empty() {
        return Ok(());
    }
    if !valid_source_object_ids(ids) {
        return Err(PdfError::Invalid(
            "Invalid PDF replacement source identities",
        ));
    }
    let mut fonts = NativeFonts::new(working_bytes);
    let native = native_content::read_page(document, page, None, working_bytes, &mut fonts)?;
    let requested: BTreeSet<_> = ids.iter().map(String::as_str).collect();
    let excluded = native
        .iter()
        .filter(|target| {
            target.object.kind == PdfContentObjectKind::Text
                && requested.contains(target.object.id.as_str())
        })
        .map(|target| target.object.id.as_str())
        .collect();
    let mut resources = resources(document, page)?.cloned().unwrap_or_default();
    let mut changes = LayerChanges::new(document);
    let contents = native_content::stage_source(
        document,
        page,
        &native,
        &excluded,
        &mut resources,
        &mut changes,
        working_bytes,
    )?;
    let Some(contents) = contents else {
        return Ok(());
    };
    document.max_id = changes.next_id;
    document.objects.extend(changes.objects);
    let page = document.get_dictionary_mut(page)?;
    page.set("Resources", resources);
    page.set("Contents", contents);
    Ok(())
}

pub(super) fn valid_source_object_ids(ids: &[String]) -> bool {
    ids.len() <= MAX_PAGE_OBJECTS
        && ids
            .iter()
            .all(|id| !id.is_empty() && id.len() <= MAX_ID_BYTES)
        && ids.iter().collect::<BTreeSet<_>>().len() == ids.len()
}

/// Update editable bounds after a page-frame change. Native Form matrices and
/// clipping are already anchored in the original physical coordinate space.
pub(crate) fn reframe_content_objects(
    document: &mut Document,
    page: ObjectId,
    old: [f64; 4],
    new: [f64; 4],
) -> Result<(), PdfError> {
    if old == new {
        return Ok(());
    }
    let Some(layer) = read_layer(document, page)? else {
        return Ok(());
    };
    let page_dictionary = document.get_dictionary(page)?;
    let metadata = dictionary(document, page_dictionary, PRIVATE_KEY)
        .ok_or(PdfError::Invalid("Missing authored PDF object layer"))?;
    let mut budget = MAX_OUTPUT_BYTES;
    let mut objects = Vec::with_capacity(layer.objects.len());
    for entry in layer.objects {
        let resolved = document.dereference(entry)?.1;
        link_write::charge_inline(resolved, &mut budget, 0)?;
        let mut object = resolved.as_dict()?.clone();
        let spec = read_spec(document, &object)?;
        let rotation = spec
            .basis_rotation
            .ok_or(PdfError::Invalid("Missing authored PDF object rotation"))?;
        let [left, top, right, bottom] = spec.bounds;
        let first = page_boxes::screen_point(
            new,
            rotation,
            page_boxes::user_point(old, rotation, [left, top]),
        );
        let last = page_boxes::screen_point(
            new,
            rotation,
            page_boxes::user_point(old, rotation, [right, bottom]),
        );
        let bounds = page_boxes::enclosing(first, last);
        if !bounds.iter().all(|value| (-1e6..=1e6).contains(value)) {
            return Err(PdfError::Limit);
        }
        object.set("Bounds", numbers(bounds));
        objects.push(Object::Dictionary(object));
    }
    let mut metadata = metadata.clone();
    metadata.set("Objects", objects);
    document
        .get_dictionary_mut(page)?
        .set(PRIVATE_KEY.to_vec(), metadata);
    Ok(())
}

pub(super) struct ObjectPlacement {
    pub(super) width: f64,
    pub(super) height: f64,
    matrix: [f64; 6],
    basis_rotation: i32,
    pub(super) user_unit: f64,
}

impl ObjectPlacement {
    fn new(
        document: &Document,
        page: ObjectId,
        spec: &PdfContentObjectSpec,
    ) -> Result<Self, PdfError> {
        let [left, bottom, right, top] = page_tree::visible_page_box(document, page)?;
        let geometry = page_tree::page_geometry(document, page)?;
        let (raw_w, raw_h) = (right - left, top - bottom);
        let basis_rotation = spec.basis_rotation.unwrap_or(geometry.rotation);
        let user_unit = geometry.width / raw_w;
        let (display_w, display_h) = if basis_rotation % 180 == 90 {
            (raw_h, raw_w)
        } else {
            (raw_w, raw_h)
        };
        let [x0, y0, x1, y1] = spec.bounds;
        let width = (x1 - x0) * display_w;
        let height = (y1 - y0) * display_h;
        let (x, y) = ((x0 + x1) * 0.5 * display_w, (y0 + y1) * 0.5 * display_h);
        let center = match basis_rotation {
            90 => [left + y, bottom + x],
            180 => [right - x, bottom + y],
            270 => [right - y, top - x],
            _ => [left + x, top - y],
        };
        // Local XObject coordinates increase upward. The authored clockwise
        // angle acts in the top-down basis before the page's inverse rotation.
        let vector = |x: f64, y: f64| match basis_rotation {
            90 => [y, x],
            180 => [-x, y],
            270 => [-y, -x],
            _ => [x, -y],
        };
        let (sin, cos) = spec.angle.rem_euclid(360.0).to_radians().sin_cos();
        let [mut a, mut b] = vector(cos, sin);
        let [mut c, mut d] = vector(sin, -cos);
        // Reflect in authored coordinates before rotation. Line and divider
        // painters already reverse endpoints for flip_x (including dash origin).
        if spec.flip_x
            && !matches!(
                spec.kind,
                PdfContentObjectKind::Line | PdfContentObjectKind::Divider
            )
        {
            a = -a;
            b = -b;
        }
        if spec.flip_y {
            c = -c;
            d = -d;
        }
        let e = center[0] - a * width / 2.0 - c * height / 2.0;
        let f = center[1] - b * width / 2.0 - d * height / 2.0;
        let matrix = [a, b, c, d, e, f];
        if !user_unit.is_finite()
            || user_unit <= 0.0
            || ![width, height]
                .iter()
                .chain(&matrix)
                .all(|value| value.is_finite() && value.abs() <= 1e12)
        {
            return Err(PdfError::Invalid("Invalid PDF content object placement"));
        }
        Ok(Self {
            width,
            height,
            matrix,
            basis_rotation,
            user_unit,
        })
    }
}

pub(super) fn paint_color(output: &mut String, [r, g, b]: [f64; 3], stroke: bool) {
    writeln!(
        output,
        "{r:.6} {g:.6} {b:.6} {}",
        if stroke { "RG" } else { "rg" }
    )
    .expect("writing a String cannot fail");
}

pub(crate) const ELLIPSE_CONTROL: f64 = 0.5522847498;

fn paint_shape(output: &mut String, spec: &PdfContentObjectSpec, placement: &ObjectPlacement) {
    let (w, h) = (placement.width, placement.height);
    if let Some(fill) = spec.fill {
        paint_color(output, fill, false);
    }
    if let Some(stroke) = spec.stroke {
        paint_color(output, stroke, true);
    }
    if spec.stroke.is_some() {
        let line_width = spec.line_width / placement.user_unit;
        writeln!(output, "{line_width:.6} w 1 J 1 j").expect("writing a String cannot fail");
    }
    match spec.kind {
        PdfContentObjectKind::Line => {
            let (from, to) = if spec.flip_x { (w, 0.0) } else { (0.0, w) };
            writeln!(output, "{from:.6} {h:.6} m {to:.6} 0 l S")
                .expect("writing a String cannot fail");
            return;
        }
        PdfContentObjectKind::Ellipse => {
            let (x, y) = (w / 2.0, h / 2.0);
            let (kx, ky) = (x * ELLIPSE_CONTROL, y * ELLIPSE_CONTROL);
            writeln!(
                output,
                "{w:.6} {y:.6} m {w:.6} {:.6} {:.6} {h:.6} {x:.6} {h:.6} c",
                y + ky,
                x + kx
            )
            .expect("writing a String cannot fail");
            writeln!(
                output,
                "{:.6} {h:.6} 0 {:.6} 0 {y:.6} c 0 {:.6} {:.6} 0 {x:.6} 0 c",
                x - kx,
                y + ky,
                y - ky,
                x - kx
            )
            .expect("writing a String cannot fail");
            writeln!(
                output,
                "{:.6} 0 {w:.6} {:.6} {w:.6} {y:.6} c h",
                x + kx,
                y - ky
            )
            .expect("writing a String cannot fail");
        }
        _ => {
            writeln!(output, "0 0 {w:.6} {h:.6} re").expect("writing a String cannot fail");
        }
    }
    output.push_str(match (spec.fill.is_some(), spec.stroke.is_some()) {
        (true, true) => "B\n",
        (true, false) => "f\n",
        (false, true) => "S\n",
        _ => "n\n",
    });
}

fn font_family(value: &str) -> String {
    let name = value.rsplit_once('+').map_or(value, |(_, name)| name);
    let lower = name
        .chars()
        .filter(|ch| ch.is_alphanumeric())
        .flat_map(char::to_lowercase)
        .collect::<String>();
    let mut family = lower.as_str();
    for suffix in [
        "bolditalic",
        "boldoblique",
        "regular",
        "italic",
        "oblique",
        "bold",
        "roman",
        "mt",
        "ps",
    ] {
        if let Some(stripped) = family.strip_suffix(suffix) {
            family = stripped;
        }
    }
    family.to_owned()
}

#[derive(Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub(super) struct FontStyle<'text> {
    pub(super) name: &'text str,
    pub(super) bold: bool,
    pub(super) italic: bool,
}

impl<'text> From<&'text PdfContentObjectSpec> for FontStyle<'text> {
    fn from(spec: &'text PdfContentObjectSpec) -> Self {
        Self {
            name: &spec.font_name,
            bold: spec.bold,
            italic: spec.italic,
        }
    }
}

pub(super) struct FontPlan {
    pub(super) fonts: Vec<Object>,
    // Fallback runs are stored internally as [face, CID high, CID low].
    // Only the two-byte CID is emitted into a PDF text-show operator.
    pub(super) multiplex: bool,
    pub(super) encoded: Vec<Vec<u8>>,
    pub(super) synthetic_bold: bool,
    pub(super) synthetic_italic: bool,
}

impl FontPlan {
    fn key(key: &str, index: usize) -> String {
        if index == 0 {
            key.to_owned()
        } else {
            format!("{key}F{index}")
        }
    }
    pub(super) fn install(self, key: &str, fonts: &mut Dictionary) {
        for (index, font) in self.fonts.into_iter().enumerate() {
            fonts.set(Self::key(key, index), font);
        }
    }
    pub(super) fn resources(self) -> Dictionary {
        let mut fonts = Dictionary::new();
        self.install("OF0", &mut fonts);
        fonts
    }
    pub(super) fn emit(
        &self,
        output: &mut String,
        bytes: &[u8],
        key: &str,
        size: f64,
        spacing: f64,
    ) {
        if !self.multiplex {
            output.push('<');
            for byte in bytes {
                write!(output, "{byte:02X}").unwrap();
            }
            output.push_str("> Tj\n");
            return;
        }
        let mut active = None;
        for entry in bytes.chunks_exact(3) {
            if active != Some(entry[0]) {
                if active.is_some() {
                    output.push_str("> Tj ");
                }
                write!(
                    output,
                    "/{} {size:.6} Tf <",
                    Self::key(key, usize::from(entry[0]))
                )
                .unwrap();
                active = Some(entry[0]);
            }
            write!(output, "{:02X}{:02X}", entry[1], entry[2]).unwrap();
            if spacing != 0.0 && entry[1..] == [0, 32] {
                write!(output, "> Tj [{}] TJ <", -1000.0 * spacing / size).unwrap();
            }
        }
        if active.is_some() {
            output.push_str("> Tj\n");
        }
    }
}

/// Encoding text successfully does not mean a matching font is available
/// to paint it in a Worker. Reuse only a self-contained source resource for
/// a new appearance. Original page contents and their fonts remain untouched.
fn has_font_program(document: &Document, font: &Dictionary) -> bool {
    let subtype = font
        .get_deref(b"Subtype", document)
        .and_then(Object::as_name)
        .ok();
    if subtype == Some(b"Type3") {
        return dictionary(document, font, b"CharProcs").is_some_and(|procs| !procs.is_empty());
    }
    let face = if subtype == Some(b"Type0") {
        let Some(descendant) = font
            .get_deref(b"DescendantFonts", document)
            .ok()
            .and_then(|v| v.as_array().ok())
            .and_then(|v| v.first())
            .and_then(|first| document.dereference(first).ok())
            .and_then(|(_, value)| value.as_dict().ok())
        else {
            return false;
        };
        descendant
    } else {
        font
    };
    dictionary(document, face, b"FontDescriptor").is_some_and(|descriptor| {
        [b"FontFile".as_slice(), b"FontFile2", b"FontFile3"]
            .into_iter()
            .any(|key| {
                descriptor
                    .get_deref(key, document)
                    .ok()
                    .and_then(|v| v.as_stream().ok())
                    .is_some_and(|stream| !stream.content.is_empty())
            })
    })
}

pub(super) fn choose_font(
    document: &Document,
    page: ObjectId,
    spec: FontStyle<'_>,
    lines: &[String],
    budget: &mut usize,
) -> Result<FontPlan, PdfError> {
    choose_font_with_metrics(document, page, spec, lines, budget, None)
}

pub(super) fn choose_font_with_metrics(
    document: &Document,
    page: ObjectId,
    spec: FontStyle<'_>,
    lines: &[String],
    budget: &mut usize,
    metrics: Option<&NativeTextMetrics>,
) -> Result<FontPlan, PdfError> {
    let family = font_family(spec.name);
    if let Some(fonts) =
        resources(document, page)?.and_then(|owner| dictionary(document, owner, b"Font"))
    {
        if fonts.len() > MAX_RESOURCE_COUNT {
            return Err(PdfError::Limit);
        }
        for (_, value) in fonts.iter() {
            let Ok((_, Object::Dictionary(font))) = document.dereference(value) else {
                continue;
            };
            let Ok(base) = font
                .get_deref(b"BaseFont", document)
                .and_then(Object::as_name)
            else {
                continue;
            };
            if base.len() > MAX_FONT_NAME_BYTES {
                continue;
            }
            let name = String::from_utf8_lossy(base);
            if family.is_empty() || font_family(&name) != family {
                continue;
            }
            let lower = name.to_ascii_lowercase();
            let bold = lower.contains("bold") || lower.contains("heavy") || lower.contains("black");
            let italic = lower.contains("italic") || lower.contains("oblique");
            if (bold && !spec.bold) || (italic && !spec.italic) || !has_font_program(document, font)
            {
                continue;
            }
            if let Ok(encoding) = font.get_font_encoding_with_limit(document, 1024 * 1024)
                && let Some(encoded) = form::encoded_lines(&encoding, lines)
            {
                link_write::charge_inline(value, budget, 0)?;
                return Ok(FontPlan {
                    fonts: vec![value.clone()],
                    multiplex: false,
                    encoded,
                    synthetic_bold: spec.bold && !bold,
                    synthetic_italic: spec.italic && !italic,
                });
            }
        }
    }
    crate::content::authored_fonts::plan_measured(lines, spec.bold, spec.italic, budget, None, metrics)
}

pub(super) struct TextLine {
    pub(super) logical: String,
    pub(super) final_line: bool,
}

fn text_lines(text: &str, wrap: bool, width: f64, size: f64) -> Vec<TextLine> {
    text_lines_with_indent(text, wrap, width, size, 0.0)
}

pub(super) fn text_lines_with_indent(
    text: &str,
    wrap: bool,
    width: f64,
    size: f64,
    first_indent: f64,
) -> Vec<TextLine> {
    let normalized = text
        .replace("\r\n", "\n")
        .replace('\r', "\n")
        .replace('\t', "    ");
    let mut output = Vec::new();
    for paragraph in normalized.split('\n') {
        if !wrap {
            output.push(TextLine {
                logical: paragraph.to_owned(),
                final_line: true,
            });
            continue;
        }
        let mut line = String::new();
        let mut measured = 0.0;
        let mut line_width = if output.is_empty() {
            (width - first_indent).max(0.001)
        } else {
            width
        };
        for token in paragraph.split_inclusive(char::is_whitespace) {
            let token_width = form::approximate_width(token) * size;
            if !line.is_empty() && measured + token_width > line_width {
                output.push(TextLine {
                    logical: std::mem::take(&mut line),
                    final_line: false,
                });
                measured = 0.0;
                line_width = width;
            }
            if token_width <= line_width {
                line.push_str(token);
                measured += token_width;
                continue;
            }
            for ch in token.chars() {
                let next = form::approximate_width(ch.encode_utf8(&mut [0u8; 4])) * size;
                if !line.is_empty() && measured + next > line_width {
                    output.push(TextLine {
                        logical: std::mem::take(&mut line),
                        final_line: false,
                    });
                    measured = 0.0;
                    line_width = width;
                }
                line.push(ch);
                measured += next;
            }
        }
        output.push(TextLine {
            logical: line,
            final_line: true,
        });
    }
    output
}

pub(super) fn visual_line(text: &str, direction: PdfContentDirection) -> String {
    // Same unicode-bidi 0.3.18 as Docs. This supplies visual order, while
    // original complex-script glyph shaping still depends on available fonts.
    let level = if direction == PdfContentDirection::Rtl {
        Level::rtl()
    } else {
        Level::ltr()
    };
    let info = BidiInfo::new(text, Some(level));
    let reordered = info
        .paragraphs
        .first()
        .map(|paragraph| info.reorder_line(paragraph, paragraph.range.clone()));
    reordered.as_deref().unwrap_or(text).chars().filter(|ch| !matches!(ch, '\u{200e}' | '\u{200f}' | '\u{202a}'..='\u{202e}' | '\u{2066}'..='\u{2069}')).collect()
}

// Streams (font programs, CID maps and ToUnicode) must be indirect in a
// serialized PDF. Stage them alongside the appearance so an error rolls
// back the complete edit, including its object-number allocation.
pub(crate) fn externalize_font(
    object: &mut Object,
    depth: usize,
    add_stream: &mut impl FnMut(Stream) -> Result<ObjectId, PdfError>,
) -> Result<(), PdfError> {
    if depth > 32 {
        return Err(PdfError::Limit);
    }
    match object {
        Object::Stream(_) => {
            let Object::Stream(stream) = std::mem::replace(object, Object::Null) else {
                unreachable!()
            };
            *object = Object::Reference(add_stream(stream)?);
        }
        Object::Dictionary(dict) => {
            for (_, value) in dict.iter_mut() {
                externalize_font(value, depth + 1, add_stream)?;
            }
        }
        Object::Array(values) => {
            for value in values {
                externalize_font(value, depth + 1, add_stream)?;
            }
        }
        _ => {}
    }
    Ok(())
}

/// Draw a single-line stamp with the same embedded glyphs and advances as page text.
pub(crate) fn stamp_label(
    output: &mut String,
    text: &str,
    width: f64,
    height: f64,
    budget: &mut usize,
) -> Result<Dictionary, PdfError> {
    let visual = visual_line(text, PdfContentDirection::Ltr);
    let mut advance = 0.0;
    let font = super::authored_fonts::plan_measured(&[visual], true, false, budget, Some(&mut advance), None)?;
    if advance <= 0.0 {
        return Err(PdfError::Invalid("PDF stamp needs visible text"));
    }
    let size = ((width - 24.0) / advance).min(24.0);
    let x = (width - advance * size) / 2.0;
    let baseline = height / 2.0 - size * 0.375;
    actual_text(output, text);
    show_text(output, &font.encoded[0], x, baseline, size, &font, "OF0", 0.0);
    output.push_str("EMC\n");
    Ok(font.resources())
}

pub(super) fn actual_text(output: &mut String, actual: &str) {
    output.push_str("/Span << /ActualText <FEFF");
    for unit in actual.encode_utf16() {
        write!(output, "{unit:04X}").expect("writing a String cannot fail");
    }
    output.push_str("> >> BDC\n");
}

pub(super) fn show_text(
    output: &mut String,
    bytes: &[u8],
    x: f64,
    y: f64,
    size: f64,
    font: &FontPlan,
    font_key: &str,
    spacing: f64,
) {
    show_spaced_text(
        output,
        bytes,
        x,
        y,
        size,
        font,
        font_key,
        spacing,
        PdfTextSpacing::default(),
    );
}

pub(super) fn show_spaced_text(
    output: &mut String,
    bytes: &[u8],
    x: f64,
    y: f64,
    size: f64,
    font: &FontPlan,
    font_key: &str,
    spacing: f64,
    text_spacing: PdfTextSpacing,
) {
    let shear = if font.synthetic_italic { 0.2 } else { 0.0 };
    let render_mode = if font.synthetic_bold { 2 } else { 0 };
    if font.synthetic_bold {
        writeln!(output, "{:.6} w", size * 0.025).expect("writing a String cannot fail");
    }
    write!(
        output,
        "BT /{font_key} {size:.6} Tf {render_mode} Tr {spacing:.6} Tw {:.6} Tc {:.6} Tz 1 0 {shear:.6} 1 {x:.6} {y:.6} Tm ",
        text_spacing.char_spacing, text_spacing.horizontal_scale
    )
    .expect("writing a String cannot fail");
    font.emit(output, bytes, font_key, size, spacing);
    output.push_str("ET\n");
}

/// Uses the same physical offsets for plain and structured text decorations.
pub(super) fn decorate_text(
    output: &mut String,
    [x, y]: [f64; 2],
    size: f64,
    width: f64,
    direction: PdfContentDirection,
    underline: bool,
    strikeout: bool,
) {
    if width <= 0.0 || !underline && !strikeout {
        return;
    }
    output.push_str("q [] 0 d 0 J\n");
    for (enabled, offset) in [(underline, -0.13), (strikeout, 0.29)] {
        if !enabled {
            continue;
        }
        let [x1, y1, x2, y2] = if direction == PdfContentDirection::Vertical {
            let x = x + width - size * offset;
            [x, y, x, y + size]
        } else {
            let y = y + size * offset;
            [x, y, x + width, y]
        };
        writeln!(
            output,
            "{:.6} w {x1:.6} {y1:.6} m {x2:.6} {y2:.6} l S",
            size * 0.055
        )
        .expect("writing a String cannot fail");
    }
    output.push_str("Q\n");
}

/// Lay out the visible characters of each upright text column.
pub(super) fn vertical_columns(
    text: &str,
    wrap: bool,
    first_rows: usize,
    standard_rows: usize,
    max_columns: usize,
) -> Vec<TextLine> {
    if max_columns == 0 {
        return Vec::new();
    }
    let mut columns = vec![TextLine {
        logical: String::new(),
        final_line: true,
    }];
    let mut rows = first_rows;
    let mut row = 0;
    let normalized = text
        .replace("\r\n", "\n")
        .replace('\r', "\n")
        .replace('\t', "    ");
    for character in normalized.chars() {
        if character == '\n' || wrap && row >= rows {
            columns
                .last_mut()
                .expect("vertical layout starts with a column")
                .final_line = character == '\n';
            if columns.len() == max_columns {
                break;
            }
            columns.push(TextLine {
                logical: String::new(),
                final_line: true,
            });
            rows = standard_rows;
            row = 0;
        }
        if character == '\n' {
            continue;
        }
        if row < rows {
            columns
                .last_mut()
                .expect("vertical layout starts with a column")
                .logical
                .push(character);
        }
        row += 1;
    }
    columns
}

/// Standard PDF path and text-show operators inside a Form XObject. The
/// private author index follows ONLYOFFICE 17bd0351
/// PdfEditor.cpp::AddShapeXML and SrcWriter/Document.cpp::AddShapeXML, which
/// likewise keep mutable shape metadata alongside independently rendered PDF content.
fn object_form(
    document: &Document,
    page: ObjectId,
    spec: &PdfContentObjectSpec,
    placement: &ObjectPlacement,
    image: Option<NativeImage>,
    copy_budget: &mut usize,
) -> Result<Stream, PdfError> {
    let [w, h] = [placement.width, placement.height];
    let line_width = spec.line_width / placement.user_unit;
    let font_size = spec.font_size / placement.user_unit;
    if !line_width.is_finite()
        || !font_size.is_finite()
        || line_width > 1e12
        || font_size > 1e12
        || font_size <= 0.0
    {
        return Err(PdfError::Invalid("Invalid PDF object physical size"));
    }
    let mut output = String::from("q\n");
    let mut resources = Dictionary::new();
    if spec.kind == PdfContentObjectKind::Divider {
        if let Some(color) = spec.stroke {
            paint_color(&mut output, color, true);
            let default_style = PdfDividerStrokeStyle::default();
            spec.divider_style.as_ref().unwrap_or(&default_style).paint(
                &mut output,
                &mut resources,
                [w, h],
                line_width,
                placement.user_unit,
                spec.flip_x,
            );
        }
    } else {
        paint_shape(&mut output, spec, placement);
    }
    if let (Some(spec), Some(image)) = (&spec.image, image) {
        if let Some(alpha) = spec.opacity.filter(|alpha| *alpha < 1.0) {
            resources.set(
                "ExtGState",
                dictionary! { "OfficeImageOpacity" => dictionary! { "Type" => "ExtGState", "ca" => alpha } },
            );
            output.push_str("/OfficeImageOpacity gs\n");
        }
        content_images::draw_image(&mut output, spec, image, w, h);
        resources.set("XObject", dictionary! { "Image" => image.id });
    } else if let Some(body) = &spec.body {
        writeln!(&mut output, "q 0 0 {w:.6} {h:.6} re W n").expect("writing a String cannot fail");
        let fonts = structured_layout::paint(
            document,
            page,
            spec,
            placement,
            body,
            &mut output,
            copy_budget,
        )?;
        resources.set("Font", fonts);
        output.push_str("Q\n");
    } else if let Some(style) = &spec.word_art {
        if !spec.text.is_empty() {
            resources = word_art::paint(
                document,
                page,
                spec,
                placement,
                style,
                &mut output,
                copy_budget,
            )?;
        }
    } else if let Some(chart) = &spec.chart {
        writeln!(&mut output, "q 0 0 {w:.6} {h:.6} re W n").expect("writing a String cannot fail");
        let fonts = chart::paint(
            document,
            page,
            spec,
            chart,
            [w, h],
            &mut output,
            copy_budget,
        )?;
        resources.set("Font", fonts);
        output.push_str("Q\n");
    } else if matches!(
        spec.kind,
        PdfContentObjectKind::Text
            | PdfContentObjectKind::Rectangle
            | PdfContentObjectKind::Ellipse
    ) && !spec.text.is_empty()
    {
        writeln!(&mut output, "q 0 0 {w:.6} {h:.6} re W n").expect("writing a String cannot fail");
        let font = structured_layout::paint_text_box(
            document,
            page,
            spec,
            placement,
            &mut output,
            copy_budget,
        )?;
        resources.set("Font", font);
        output.push_str("Q\n");
    }
    output.push_str("Q\n");
    let padding = if spec.stroke.is_some() {
        (line_width / 2.0).max(0.001)
    } else {
        0.0
    };
    // The outer form allows for a horizontal advance in readers that test
    // rotated text before projecting its bounds. Clip the paint separately.
    let [a, b, c, d, ..] = placement.matrix;
    let padding = if resources.has(b"Font") && (a < 0.0 || d < 0.0 || b != 0.0 || c != 0.0) {
        let origin = -padding;
        let width = w + 2.0 * padding;
        let height = h + 2.0 * padding;
        output = format!("q\n{origin:.9} {origin:.9} {width:.9} {height:.9} re W n\n{output}Q\n");
        padding + w.hypot(h)
    } else {
        padding
    };
    Ok(Stream::new(
        dictionary! {
            "Type" => "XObject", "Subtype" => "Form", "FormType" => 1,
            "BBox" => numbers([-padding, -padding, w + padding, h + padding]), "Resources" => resources,
        },
        output.into_bytes(),
    ))
}

pub(super) struct LayerChanges {
    objects: BTreeMap<ObjectId, Object>,
    next_id: u32,
    output_budget: usize,
    copy_budget: usize,
    minimum_pdf_version: Option<(u8, u8)>,
}

impl LayerChanges {
    fn new(document: &Document) -> Self {
        Self {
            objects: BTreeMap::new(),
            next_id: document.max_id,
            output_budget: MAX_OUTPUT_BYTES,
            copy_budget: MAX_OUTPUT_BYTES,
            minimum_pdf_version: None,
        }
    }

    pub(super) fn add_stream(&mut self, stream: Stream) -> Result<ObjectId, PdfError> {
        charge(&mut self.output_budget, stream.content.len())?;
        self.add_object(Object::Stream(stream))
    }

    fn add_object(&mut self, object: Object) -> Result<ObjectId, PdfError> {
        self.next_id = self.next_id.checked_add(1).ok_or(PdfError::Limit)?;
        let id = (self.next_id, 0);
        self.objects.insert(id, object);
        Ok(id)
    }

    pub(super) fn copy_dictionary(
        &mut self,
        original: &Dictionary,
        skip: Option<&[u8]>,
    ) -> Result<Dictionary, PdfError> {
        if original.len() > MAX_RESOURCE_COUNT {
            return Err(PdfError::Limit);
        }
        let mut result = Dictionary::new();
        for (key, value) in original.iter() {
            if skip == Some(key.as_slice()) {
                continue;
            }
            charge(
                &mut self.copy_budget,
                key.len().saturating_add(std::mem::size_of::<Vec<u8>>() * 2),
            )?;
            link_write::charge_inline(value, &mut self.copy_budget, 0)?;
            result.set(key.clone(), value.clone());
        }
        Ok(result)
    }
}

#[derive(Default)]
struct EmbeddedImages {
    objects: BTreeMap<(ObjectId, String), (String, NativeImage)>,
    pages: BTreeMap<(ObjectId, String), Option<NativeImage>>,
    assets: BTreeMap<String, Option<NativeImage>>,
}

fn add_native<K: Ord>(lookup: &mut BTreeMap<K, Option<NativeImage>>, key: K, image: NativeImage) {
    lookup
        .entry(key)
        .and_modify(|previous| {
            if previous.is_some_and(|asset| asset.id != image.id) {
                *previous = None;
            }
        })
        .or_insert(Some(image));
}

impl EmbeddedImages {
    fn add_targets(&mut self, page: ObjectId, targets: &[NativeTarget]) {
        for target in targets {
            if let (Some(image), Some(spec)) = (target.image, target.object.image.as_ref()) {
                let asset = spec.asset_id.clone();
                self.objects
                    .insert((page, target.object.id.clone()), (asset.clone(), image));
                add_native(&mut self.pages, (page, asset.clone()), image);
                add_native(&mut self.assets, asset, image);
            }
        }
    }

    fn add_page(
        &mut self,
        document: &Document,
        page: ObjectId,
        layer: &OwnedLayer<'_>,
    ) -> Result<(), PdfError> {
        for object in layer.objects {
            let record = document.dereference(object)?.1.as_dict()?;
            if record.get_deref(b"Kind", document)?.as_name()? != b"Image" {
                continue;
            }
            let id = embedded_string(document, record, b"ID", MAX_ID_BYTES)?;
            let asset = embedded_string(document, record, b"ImageID", MAX_ID_BYTES)?;
            let image = read_native_image(document, record)?;
            self.objects.insert((page, id), (asset.clone(), image));
            add_native(&mut self.pages, (page, asset.clone()), image);
            add_native(&mut self.assets, asset, image);
        }
        Ok(())
    }

    fn lookup(&self, page: ObjectId, id: &str, asset: &str) -> Option<NativeImage> {
        let original = self
            .objects
            .get(&(page, id.to_owned()))
            .filter(|(original, _)| original == asset)
            .map(|(_, image)| *image);
        original
            .or_else(|| self.pages.get(&(page, asset.to_owned())).copied().flatten())
            .or_else(|| self.assets.get(asset).copied().flatten())
    }
}

struct LayerImages<'source> {
    imported: ImageAssets<'source>,
    embedded: EmbeddedImages,
    created: BTreeMap<String, NativeImage>,
    promoted: BTreeMap<ObjectId, ObjectId>,
}

impl LayerImages<'_> {
    fn resolve(
        &mut self,
        document: &Document,
        page: ObjectId,
        id: &str,
        spec: &PdfContentImageSpec,
        changes: &mut LayerChanges,
    ) -> Result<NativeImage, PdfError> {
        let native = if let Some(image) = self.created.get(&spec.asset_id) {
            *image
        } else if self.imported.has(&spec.asset_id) {
            let mut encoded = self.imported.take_image(&spec.asset_id)?;
            if let Some(mask) = encoded.mask.take() {
                encoded.main.dict.set("SMask", changes.add_stream(mask)?);
            }
            let image = NativeImage {
                id: changes.add_stream(encoded.main)?,
                info: encoded.info,
                orientation: encoded.orientation,
            };
            changes.minimum_pdf_version = changes.minimum_pdf_version.max(encoded.version);
            self.created.insert(spec.asset_id.clone(), image);
            image
        } else {
            let mut image = self
                .embedded
                .lookup(page, id, &spec.asset_id)
                .ok_or(PdfError::Invalid("Missing or ambiguous PDF image asset"))?;
            let source = document.get_object(image.id)?.as_stream()?;
            // The authored reader requires a marked XObject. Other pages and
            // nested Forms can still paint the original image independently.
            if !source
                .dict
                .get_deref(b"OfficeViewerImage", document)
                .and_then(Object::as_bool)
                .unwrap_or(false)
            {
                let promoted = if let Some(&id) = self.promoted.get(&image.id) {
                    id
                } else {
                    charge(&mut changes.copy_budget, source.content.len())?;
                    let mut dict = changes.copy_dictionary(&source.dict, Some(b"Length"))?;
                    dict.set("OfficeViewerImage", true);
                    dict.set("OfficeViewerOrientation", i64::from(image.orientation));
                    let id = changes.add_stream(Stream::new(dict, source.content.clone()))?;
                    self.promoted.insert(image.id, id);
                    id
                };
                image.id = promoted;
            }
            image
        };
        if spec.width.is_some_and(|value| value != native.info.width)
            || spec.height.is_some_and(|value| value != native.info.height)
        {
            return Err(PdfError::Invalid(
                "PDF image dimensions differ from the asset",
            ));
        }
        Ok(native)
    }
}

fn build_layer(
    document: &Document,
    page: ObjectId,
    specs: &[PdfContentObjectSpec],
    resource_key: &[u8],
    images: &mut LayerImages<'_>,
    changes: &mut LayerChanges,
) -> Result<(ObjectId, Dictionary), PdfError> {
    let mut content = String::new();
    let mut resources = Dictionary::new();
    let mut records = Vec::new();
    for (index, spec) in specs.iter().enumerate() {
        let placement = ObjectPlacement::new(document, page, spec)?;
        if spec.word_art.is_some()
            || spec
                .divider_style
                .as_ref()
                .is_some_and(|style| style.opacity < 1.0)
        {
            changes.minimum_pdf_version = changes.minimum_pdf_version.max(Some((1, 4)));
        }
        let image = spec
            .image
            .as_ref()
            .map(|image| images.resolve(document, page, &spec.id, image, changes))
            .transpose()?;
        let mut form = object_form(
            document,
            page,
            spec,
            &placement,
            image,
            &mut changes.copy_budget,
        )?;
        if let Ok(fonts) = form
            .dict
            .get_mut(b"Resources")?
            .as_dict_mut()?
            .get_mut(b"Font")
        {
            for (_, font) in fonts.as_dict_mut()?.iter_mut() {
                externalize_font(font, 0, &mut |stream| changes.add_stream(stream))?;
                // Each Form may reuse /OF0 for a different subset. Give direct
                // fonts their own identity for readers caching by name and ref.
                if matches!(font, Object::Dictionary(_)) {
                    charge(&mut changes.output_budget, std::mem::size_of::<Object>())?;
                    let dictionary = std::mem::replace(font, Object::Null);
                    *font = Object::Reference(changes.add_object(dictionary)?);
                }
            }
        }
        let id = changes.add_stream(form)?;
        let name = format!("Obj{index}");
        resources.set(name.as_bytes().to_vec(), id);
        // Keep the Form and its record for a later reveal. Hiding is reversible,
        // so it must never be used as a substitute for redaction.
        if spec.visible {
            let [a, b, c, d, e, f] = placement.matrix;
            writeln!(
                &mut content,
                "q {a:.9} {b:.9} {c:.9} {d:.9} {e:.9} {f:.9} cm /{name} Do Q"
            )
            .expect("writing a String cannot fail");
        }
        records.push(Object::Dictionary(write_spec(
            spec,
            placement.basis_rotation,
            id,
            &mut changes.output_budget,
        )?));
    }
    let box_coordinates = page_tree::visible_page_box(document, page)?;
    let layer = Stream::new(
        dictionary! {
            "Type" => "XObject", "Subtype" => "Form", "FormType" => 1, "BBox" => numbers(box_coordinates),
            "Resources" => dictionary! { "XObject" => resources }, "OfficeViewerLayer" => "Objects",
        },
        content.into_bytes(),
    );
    let layer_id = changes.add_stream(layer)?;
    let key = std::str::from_utf8(resource_key)
        .map_err(|_| PdfError::Invalid("Invalid PDF object layer resource key"))?;
    let overlay = Stream::new(
        dictionary! { "OfficeViewerLayer" => "PageContents" },
        format!("q /{key} Do Q\n").into_bytes(),
    );
    let overlay_id = changes.add_stream(overlay)?;
    let metadata = dictionary! {
        "Type" => "OfficeViewerObjectLayer", "Version" => 1,
        "Overlay" => overlay_id, "Layer" => layer_id, "Resource" => Object::Name(resource_key.to_vec()),
        "Objects" => records,
    };
    Ok((layer_id, metadata))
}

mod clean_image_crops;
pub(crate) use clean_image_crops::clean_image_crops;

mod redaction_layer;
pub(crate) use redaction_layer::{AuthorHit, RedactionLayer};

mod element_stack;
pub(crate) use element_stack::{compose_element_stack, element_stack, valid_element_stack, validate_saved_stack};

struct PageLayerWrite {
    page: ObjectId,
    resources: Dictionary,
    contents: Vec<Object>,
    metadata: Option<Dictionary>,
}

fn new_resource_key(xobjects: &Dictionary) -> Result<Vec<u8>, PdfError> {
    for index in 0..=MAX_RESOURCE_COUNT {
        let name = format!("OfficeViewerObjects{index}").into_bytes();
        if !xobjects.has(&name) {
            return Ok(name);
        }
    }
    Err(PdfError::Limit)
}

fn stage_page(
    document: &Document,
    page_id: ObjectId,
    previous: Option<OwnedLayer<'_>>,
    interleaved: bool,
    specs: &[PdfContentObjectSpec],
    native: &[NativeTarget],
    source_ids: Option<&[String]>,
    images: &mut LayerImages<'_>,
    changes: &mut LayerChanges,
    working_bytes: usize,
) -> Result<Option<PageLayerWrite>, PdfError> {
    let page = document.get_dictionary(page_id)?;
    let by_id: BTreeMap<_, _> = specs.iter().map(|spec| (spec.id.as_str(), spec)).collect();
    if source_ids.is_some_and(|ids| !valid_source_object_ids(ids)) {
        return Err(PdfError::Invalid("Invalid PDF source content identities"));
    }
    let has_native_specs = specs.iter().any(|spec| spec.id.starts_with("native-"));
    let mut promoted: BTreeSet<_> = native
        .iter()
        .filter(|target| {
            by_id.get(target.object.id.as_str()).map_or_else(
                || source_ids.map_or(has_native_specs, |ids| ids.contains(&target.object.id)),
                |spec| !native_content::same_object(&target.object, spec),
            )
        })
        .map(|target| target.object.id.as_str())
        .collect();
    let native_ids: BTreeSet<_> = native
        .iter()
        .map(|target| target.object.id.as_str())
        .collect();
    let retained_order: Vec<_> = native
        .iter()
        .filter(|target| by_id.contains_key(target.object.id.as_str()))
        .map(|target| target.object.id.as_str())
        .collect();
    let requested_order: Vec<_> = specs
        .iter()
        .filter(|spec| native_ids.contains(spec.id.as_str()))
        .map(|spec| spec.id.as_str())
        .collect();
    // A deliberate layer move must also materialize otherwise unchanged native
    // objects, so the author layer can express the requested order.
    let authored_before_native = specs.iter().any(|spec| {
        !native_ids.contains(spec.id.as_str())
            && specs
                .iter()
                .skip_while(|candidate| candidate.id != spec.id)
                .skip(1)
                .any(|candidate| native_ids.contains(candidate.id.as_str()))
    });
    if has_native_specs && (interleaved || retained_order != requested_order || authored_before_native) {
        promoted.extend(requested_order.iter().copied());
    }
    let author_specs: Vec<_> = specs
        .iter()
        .filter(|spec| {
            !native_ids.contains(spec.id.as_str()) || promoted.contains(spec.id.as_str())
        })
        .cloned()
        .collect();
    let specs = author_specs.as_slice();
    if previous.is_none() && specs.is_empty() && promoted.is_empty() {
        return Ok(None);
    }
    if previous.is_none() && page.has(PRIVATE_KEY) {
        return Err(PdfError::Invalid(
            "Cannot overwrite another PDF application object layer",
        ));
    }
    let original_resources = resources(document, page_id)?;
    let mut page_resources = original_resources
        .map(|resources| changes.copy_dictionary(resources, Some(b"XObject")))
        .transpose()?
        .unwrap_or_default();
    let xobjects = original_resources
        .and_then(|resources| dictionary(document, resources, b"XObject"))
        .map(|dictionary| {
            changes.copy_dictionary(
                dictionary,
                previous.as_ref().map(|layer| layer.resource_key),
            )
        })
        .transpose()?
        .unwrap_or_default();
    if let Some(resources) = original_resources
        && resources.has(b"XObject")
        && dictionary(document, resources, b"XObject").is_none()
    {
        return Err(PdfError::Invalid("Invalid PDF page XObject resources"));
    }
    page_resources.set("XObject", xobjects);
    let source_contents = native_content::stage_source(
        document,
        page_id,
        native,
        &promoted,
        &mut page_resources,
        changes,
        working_bytes,
    )?;
    let mut xobjects = match page_resources.remove(b"XObject") {
        Some(Object::Dictionary(xobjects)) => xobjects,
        _ => Dictionary::new(),
    };
    let old_overlay = previous.as_ref().map(|layer| layer.overlay);
    let (metadata, overlay) = if specs.is_empty() {
        (None, None)
    } else {
        let key = previous
            .as_ref()
            .map(|layer| layer.resource_key.to_vec())
            .map_or_else(|| new_resource_key(&xobjects), Ok)?;
        let (layer, metadata) = build_layer(document, page_id, specs, &key, images, changes)?;
        let overlay = metadata.get(b"Overlay")?.as_reference()?;
        xobjects.set(key, layer);
        (Some(metadata), Some(overlay))
    };
    if !xobjects.is_empty() {
        page_resources.set("XObject", xobjects);
    }

    let original =
        source_contents.unwrap_or(content_list(document, page)?.into_iter().cloned().collect());
    let mut contents = Vec::new();
    if old_overlay.is_none() && !original.is_empty() && overlay.is_some() {
        // Original content streams have one combined graphics state. A save
        // and restore around that original sequence ensures the appended
        // author layer sees the page's initial transform and clipping region.
        let guard = changes.add_stream(Stream::new(Dictionary::new(), b"q\n".to_vec()))?;
        contents.push(Object::Reference(guard));
    }
    for value in original {
        if old_overlay.is_some() && reference(document, &value) == old_overlay {
            if let Some(overlay) = overlay {
                contents.push(Object::Reference(overlay));
            }
            continue;
        }
        link_write::charge_inline(&value, &mut changes.copy_budget, 0)?;
        contents.push(value);
    }
    if old_overlay.is_none()
        && let Some(overlay) = overlay
    {
        if !contents.is_empty() {
            let guard = changes.add_stream(Stream::new(Dictionary::new(), b"Q\n".to_vec()))?;
            contents.push(Object::Reference(guard));
        }
        contents.push(Object::Reference(overlay));
    }
    Ok(Some(PageLayerWrite {
        page: page_id,
        resources: page_resources,
        contents,
        metadata,
    }))
}

/// Replace each supplied authored layer atomically. The source content
/// streams and unrelated resources remain in the same native object graph.
/// A None plan leaves the previous author layer unchanged, including its
/// physical placement across pending page rotations.
#[cfg(test)]
pub(crate) fn write_content_objects_with_images(
    document: &mut Document,
    page_ids: &[ObjectId],
    plans: &[PdfPageSpec],
    assets: &[crate::content::content_images::PdfContentImageAssetSpec],
    bytes: &[u8],
    working_bytes: usize,
) -> Result<(), PdfError> {
    let imported = ImageAssets::new(assets, bytes, working_bytes)?;
    write_content_objects_with_assets(document, page_ids, plans, imported, BTreeMap::new(), working_bytes)
}

pub(crate) fn write_content_objects_with_assets(
    document: &mut Document,
    page_ids: &[ObjectId],
    plans: &[PdfPageSpec],
    imported: ImageAssets<'_>,
    created: BTreeMap<String, NativeImage>,
    working_bytes: usize,
) -> Result<(), PdfError> {
    if page_ids.len() != plans.len() {
        return Err(PdfError::Invalid(
            "PDF content-object plan does not match pages",
        ));
    }
    if plans.iter().all(|plan| plan.content_objects.is_none()) {
        return Ok(());
    }
    let previous = page_ids
        .iter()
        .map(|&page| read_layer(document, page))
        .collect::<Result<Vec<_>, _>>()?;
    let mut images = LayerImages {
        imported,
        embedded: EmbeddedImages::default(),
        created,
        promoted: BTreeMap::new(),
    };
    if plans.iter().any(|plan| {
        plan.content_objects
            .as_ref()
            .is_some_and(|specs| specs.iter().any(|spec| spec.image.is_some()))
    }) {
        for (&page, layer) in page_ids.iter().zip(&previous) {
            if let Some(layer) = layer {
                images.embedded.add_page(document, page, layer)?;
            }
        }
    }
    let mut remaining_objects = MAX_OBJECTS;
    let mut remaining = MAX_TOTAL_TEXT_BYTES;
    let mut fonts = NativeFonts::new(working_bytes);
    let mut changes = LayerChanges::new(document);
    let mut pages = Vec::new();
    for ((&page, plan), previous) in page_ids.iter().zip(plans).zip(previous) {
        let mut ids = BTreeSet::new();
        if let Some(specs) = &plan.content_objects {
            if specs.len() > MAX_PAGE_OBJECTS {
                return Err(PdfError::Limit);
            }
            charge(&mut remaining_objects, specs.len())?;
            for spec in specs {
                validate(spec, &mut remaining)?;
                if !ids.insert(spec.id.as_str()) {
                    return Err(PdfError::Invalid("Duplicate PDF content object ID"));
                }
            }
            let rotation = specs
                .iter()
                .find(|spec| spec.id.starts_with("native-"))
                .and_then(|spec| spec.basis_rotation);
            // Author-only plans do not need a source inventory. In particular,
            // an unreadable font or a very large source stream must not break
            // existing shape/annotation edits on an otherwise readable PDF.
            let manages_native = specs.iter().any(|spec| spec.id.starts_with("native-"))
                || plan
                    .source_content_object_ids
                    .as_ref()
                    .is_some_and(|ids| ids.iter().any(|id| id.starts_with("native-")));
            let native = if manages_native {
                native_content::read_page(document, page, rotation, working_bytes, &mut fonts)?
            } else {
                Vec::new()
            };
            images.embedded.add_targets(page, &native);
            if let Some(change) = stage_page(
                document,
                page,
                previous,
                plan.element_stack.is_some(),
                specs,
                &native,
                plan.source_content_object_ids.as_deref(),
                &mut images,
                &mut changes,
                working_bytes,
            )? {
                pages.push(change);
            }
        } else if let Some(previous) = previous {
            charge(&mut remaining_objects, previous.objects.len())?;
            let mut ids = BTreeSet::new();
            for value in previous.objects {
                let spec = read_spec(document, document.dereference(value)?.1.as_dict()?)?;
                validate(&spec, &mut remaining)?;
                if !ids.insert(spec.id) {
                    return Err(PdfError::Invalid("Duplicate PDF content object ID"));
                }
            }
        }
    }
    if let Some((major, minor)) = changes.minimum_pdf_version {
        let version = document.version.split_once('.').and_then(|(major, minor)| {
            Some((major.parse::<u8>().ok()?, minor.parse::<u8>().ok()?))
        });
        if version.is_none_or(|version| version < (major, minor)) {
            document.version = format!("{major}.{minor}");
        }
    }
    document.max_id = changes.next_id;
    document.objects.extend(changes.objects);
    for change in pages {
        let page = document.get_dictionary_mut(change.page)?;
        page.set("Resources", change.resources);
        match change.contents.len() {
            0 => {
                page.remove(b"Contents");
            }
            1 => {
                if let Some(stream) = change.contents.into_iter().next() {
                    page.set("Contents", stream);
                }
            }
            _ => {
                page.set("Contents", change.contents);
            }
        }
        if let Some(metadata) = change.metadata {
            page.set(PRIVATE_KEY.to_vec(), metadata);
        } else {
            page.remove(PRIVATE_KEY);
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use std::borrow::Cow;
    use std::io::Cursor;

    use lopdf::content::Content;
    use lopdf::{Dictionary, Document, Object, ObjectId, Stream, dictionary};

    use super::{
        PRIVATE_KEY, PdfContentAlignment, PdfContentDirection, PdfContentObjectKind,
        PdfContentObjectSpec, dictionary as child_dict, owned_streams, read_authored_pdf_image,
        read_content_objects, read_native_image, write_content_objects_with_images,
    };
    use crate::content::content_images::{
        PdfContentImageAssetSpec, PdfContentImageFormat, PdfContentImageSpec,
        PdfVisualSignatureMethod, rgba_png_fixture,
    };
    use crate::content::divider::{PdfDividerLineCap, PdfDividerStrokeStyle};
    use crate::content::structured_content::PdfStructuredContent;
    use crate::document::page_tree::{self, PdfError, PdfImageInputs, PdfPageSpec};
    use crate::security::protection::{self, PdfPermissionSettings};

    const WORKING_BYTES: usize = 16 * 1024 * 1024;
    const OUTPUT_BYTES: usize = 512 * 1024;

    struct Fixture {
        document: Document,
        pages: [ObjectId; 2],
        content: ObjectId,
        existing_form: ObjectId,
    }

    fn rectangle(values: [i32; 4]) -> Vec<Object> {
        values.map(Object::from).into_iter().collect()
    }

    fn fixture() -> Fixture {
        let mut document = Document::with_version("1.7");
        let page_root = document.new_object_id();
        let content = document.add_object(Stream::new(
            Dictionary::new(),
            b"1 0 0 1 12 15 cm 0.2 g 20 30 2 2 re f\n".to_vec(),
        ));
        let existing_form = document.add_object(Stream::new(
            dictionary! {
                "Type" => "XObject", "Subtype" => "Form", "BBox" => rectangle([0, 0, 10, 10]),
            },
            b"q Q\n".to_vec(),
        ));
        let resources = document.add_object(dictionary! {
            "XObject" => dictionary! { "OfficeViewerObjects0" => existing_form },
            "ProcSet" => vec![Object::from("PDF"), Object::from("Text")],
        });
        let pages = [90, 0].map(|rotation| {
            document.add_object(dictionary! {
            "Type" => "Page", "Parent" => page_root, "Rotate" => rotation, "Contents" => content,
            "MediaBox" => rectangle([0, 0, 240, 360]), "CropBox" => rectangle([10, 20, 210, 320]),
            "UserUnit" => 2, "Resources" => resources,
        })
        });
        document.objects.insert(page_root, dictionary! {
            "Type" => "Pages", "Count" => 2, "Kids" => pages.into_iter().map(Object::Reference).collect::<Vec<_>>(),
        }.into());
        let root = document.add_object(dictionary! { "Type" => "Catalog", "Pages" => page_root });
        document.trailer.set("Root", root);
        Fixture {
            document,
            pages,
            content,
            existing_form,
        }
    }

    #[test]
    fn painted_extent_preserves_subpixel_edges_and_falls_back_for_source_marks() {
        use crate::rendering::render;

        let mut page = PdfPageSpec::new(None, 400.0, 600.0, 90);
        let mut rect = spec("thin", PdfContentObjectKind::Rectangle);
        rect.bounds = [0.111, 0.2, 0.5, 0.6];
        rect.basis_rotation = Some(0);
        rect.line_width = 0.24;
        let mut text = spec("hidden", PdfContentObjectKind::Text);
        text.visible = false;
        page.content_objects = Some(vec![rect.clone(), text.clone()]);
        let bounds = render::vector_painted_bounds(&page).expect("authored rectangle");
        for (actual, expected) in bounds.into_iter().zip([0.3998, 0.1107, 0.8002, 0.5003]) {
            assert!((actual - expected).abs() < 1e-12);
        }
        text.visible = true;
        page.content_objects = Some(vec![rect.clone(), text]);
        assert!(render::vector_painted_bounds(&page).is_none());
        page.content_objects = Some(vec![rect]);
        page.source_index = Some(0);
        assert!(render::vector_painted_bounds(&page).is_none());
    }

    #[test]
    fn painted_extent_tracks_cubic_quadrants_and_mirrored_round_caps() {
        use crate::rendering::render;

        let mut page = PdfPageSpec::new(None, 400.0, 400.0, 0);
        let mut shape = spec("arc", PdfContentObjectKind::Ellipse);
        shape.bounds = [0.25, 0.25, 0.75, 0.75];
        shape.angle = 45.0;
        page.content_objects = Some(vec![shape.clone()]);
        let arc = render::vector_painted_bounds(&page).expect("rotated cubic");
        assert!((arc[0] - 0.245).abs() < 1e-9);
        shape.kind = PdfContentObjectKind::Line;
        shape.fill = None;
        shape.flip_x = true;
        page.content_objects = Some(vec![shape.clone()]);
        let line = render::vector_painted_bounds(&page).expect("mirrored line");
        assert!((line[1] - 0.495).abs() < 1e-12);
        assert!((line[2] - 0.505 - 0.25 * 2.0_f64.sqrt()).abs() < 1e-12);
        shape.line_width = 0.0;
        page.content_objects = Some(vec![shape]);
        assert!(render::vector_painted_bounds(&page).is_none());
    }

    fn spec(id: &str, kind: PdfContentObjectKind) -> PdfContentObjectSpec {
        PdfContentObjectSpec {
            id: id.into(),
            kind,
            bounds: [0.1, 0.2, 0.5, 0.6],
            angle: 0.0,
            fill: Some([1.0, 0.9, 0.7]),
            stroke: Some([0.0, 0.3, 0.6]),
            line_width: 4.0,
            text: if kind == PdfContentObjectKind::Text {
                "Native PDF".into()
            } else {
                String::new()
            },
            font_name: "Times New Roman".into(),
            font_size: 16.0,
            native_metrics: None,
            auto_fit: None,
            auto_fit_min_height: None,
            horizontal_scale: None,
            char_spacing: None,
            bold: true,
            italic: false,
            underline: false,
            strikeout: false,
            baseline: super::PdfTextBaseline::Normal,
            text_background_color: None,
            text_color: [0.0, 0.0, 0.0],
            alignment: PdfContentAlignment::Center,
            wrap: true,
            direction: PdfContentDirection::Ltr,
            flip_x: false,
            flip_y: false,
            visible: true,
            locked: false,
            basis_rotation: None,
            image: None,
            divider_style: None,
            body: None,
            word_art: None,
            chart: None,
        }
    }

    fn bytes(document: &mut Document) -> Vec<u8> {
        let mut result = Vec::new();
        document
            .save_to(&mut result)
            .expect("serialize source object-layer fixture");
        result
    }

    fn layer(document: &Document, page_id: ObjectId) -> &Dictionary {
        child_dict(
            document,
            document.get_dictionary(page_id).expect("page identity"),
            PRIVATE_KEY,
        )
        .expect("authored page layer metadata")
    }

    /// Decode native text-show operations through their selected font, not as ASCII.
    fn shown_text(document: &Document, form: &Stream) -> String {
        shown_strings(document, form).concat()
    }

    fn shown_strings(document: &Document, form: &Stream) -> Vec<String> {
        let resources = child_dict(document, &form.dict, b"Resources").unwrap();
        let fonts = child_dict(document, resources, b"Font").unwrap();
        let mut encoding = None;
        let mut text = Vec::new();
        for op in content_operations(form).operations {
            match op.operator.as_str() {
                "Tf" => {
                    let name = op.operands[0].as_name().unwrap();
                    let font = child_dict(document, fonts, name).unwrap();
                    encoding = Some(
                        font.get_font_encoding_with_limit(document, 1024 * 1024)
                            .unwrap(),
                    );
                }
                "Tj" => text.push(
                    encoding
                        .as_ref()
                        .unwrap()
                        .bytes_to_string(op.operands[0].as_str().unwrap())
                        .unwrap(),
                ),
                _ => {}
            }
        }
        text
    }

    fn content_operations(stream: &Stream) -> Content<Vec<lopdf::content::Operation>> {
        let bytes = stream
            .get_plain_content()
            .expect("decode native content stream");
        Content::decode(&bytes).expect("parse standard PDF operations")
    }

    #[test]
    fn structured_pdf_objects_keep_editable_records_and_native_appearance() {
        let Fixture {
            mut document,
            pages,
            ..
        } = fixture();
        let source = bytes(&mut document);
        let structured = [
            (
                PdfContentObjectKind::Paragraph,
                "paragraph",
                [0.08, 0.06, 0.9, 0.3],
                serde_json::json!({
                    "kind": "paragraph",
                    "blocks": [
                        { "id": "heading", "text": "PDF paragraph", "style": { "align": "left", "spacingAfter": 3 },
                          "textStyle": { "fontFamily": "Helvetica", "bold": false, "underline": true } },
                        { "id": "body", "text": "Second block" }
                    ]
                }),
            ),
            (
                PdfContentObjectKind::List,
                "list",
                [0.08, 0.32, 0.9, 0.56],
                serde_json::json!({
                    "kind": "list", "listKind": "ordered", "preset": "orderedMultilevel", "startNumber": 7,
                    "items": [
                        { "id": "parent", "level": 0, "text": "List parent" },
                        { "id": "child", "level": 1, "text": "List child" },
                        { "id": "plain", "level": 0, "text": "Plain paragraph", "paragraph": true },
                        { "id": "next", "level": 0, "text": "Next root" }
                    ]
                }),
            ),
            (
                PdfContentObjectKind::Table,
                "table",
                [0.08, 0.58, 0.9, 0.94],
                serde_json::json!({
                    "kind": "table", "rowCount": 2, "columnCount": 2, "rowSizes": [2, 1], "columnSizes": [1, 2],
                    "cells": [
                        { "id": "heading-cell", "text": "Merged heading", "style": { "fill": [0.9, 0.9, 1.0], "borders": { "bottom": { "color": [1.0, 0.0, 0.0], "width": 6 } } } },
                        { "id": "covered-cell", "text": "Recover after split" },
                        { "id": "left-cell", "text": "Visible cell", "style": {
                            "fontFamily": "Courier", "fontSize": 13, "bold": true,
                            "italic": true, "underline": true, "strikeout": true
                        } },
                        { "id": "right-cell", "text": "Another cell" }
                    ],
                    "merges": [{ "top": 0, "left": 0, "bottom": 0, "right": 1 }],
                    "theme": { "styleId": "light", "options": { "firstRow": true, "bandRow": true } }
                }),
            ),
        ];
        let mut expected = Vec::new();
        let objects = structured
            .into_iter()
            .map(|(kind, id, bounds, body)| {
                let body: PdfStructuredContent =
                    serde_json::from_value(body).expect("valid structured editor DTO");
                expected.push(serde_json::to_value(&body).expect("capture editable element state"));
                let mut object = spec(id, kind);
                object.bounds = bounds;
                object.stroke = None;
                object.fill = None;
                object.font_name = "Helvetica".into();
                object.bold = false;
                object.body = Some(body);
                object
            })
            .collect();
        let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
        first.content_objects = Some(objects);
        let second = PdfPageSpec::new(Some(1), 400.0, 600.0, 0);
        let saved =
            page_tree::write_pdf(Some(&source), &[first, second], WORKING_BYTES, OUTPUT_BYTES)
                .expect("write authored structures on the rotated physical page");

        let reopened = Document::load_mem(&saved).expect("reopen authored PDF file");
        let objects = read_content_objects(&reopened, &pages)
            .expect("read structured metadata through the native reader");
        assert_eq!(
            objects.len(),
            3,
            "each structure has a separate editable identity"
        );
        for (object, expected) in objects.iter().zip(&expected) {
            assert_eq!(object.object.basis_rotation, Some(90));
            assert_eq!(
                serde_json::to_value(&object.object.body).expect("serialize native DTO"),
                *expected
            );
        }

        let records = layer(&reopened, pages[0])
            .get_deref(b"Objects", &reopened)
            .and_then(Object::as_array)
            .expect("native object Form references");
        let native = |index: usize| {
            let stream = records[index]
                .as_dict()
                .expect("native object record")
                .get_deref(b"Form", &reopened)
                .and_then(Object::as_stream)
                .expect("load independently rendered Form");
            stream
        };
        assert_eq!(shown_strings(&reopened, native(0)), ["PDF paragraph", "Second block"]);
        assert_eq!(shown_strings(&reopened, native(1)),
            ["7.", "List parent", "7.1.", "List child", "Plain paragraph", "8.", "Next root"]);
        let table = content_operations(native(2));
        assert_eq!(shown_strings(&reopened, native(2)), ["Merged heading", "Visible cell", "Another cell"]);
        assert!(
            table
                .operations
                .iter()
                .any(|operation| operation.operator == "f"),
            "cell colors paint real PDF paths"
        );
        // The 13pt cell also paints an underline and a strikeout. Separate
        // those strokes by their physical width from the grid itself.
        let mut width = 0.0;
        let mut boundaries = 0;
        let mut decorations = 0;
        for op in &table.operations {
            match op.operator.as_str() {
                "w" => width = op.operands[0].as_float_f64().unwrap() * 2.0,
                "S" if (width - 13.0 * 0.055).abs() < 1e-6 => decorations += 1,
                "S" => boundaries += 1,
                _ => {}
            }
        }
        assert_eq!(decorations, 2);
        assert_eq!(
            boundaries, 11,
            "the shared grid paints one edge per visible segment and skips the covered interior border"
        );

        let rotated = page_tree::write_pdf(
            Some(&saved),
            &[
                PdfPageSpec::new(Some(0), 400.0, 600.0, 180),
                PdfPageSpec::new(Some(1), 400.0, 600.0, 0),
            ],
            WORKING_BYTES,
            OUTPUT_BYTES,
        )
        .expect("rotate without rebuilding the authored structures");
        let rotated = Document::load_mem(&rotated).expect("reopen rotated result");
        let objects = read_content_objects(&rotated, &pages)
            .expect("recover authored structure basis after page rotation");
        assert_eq!(objects[2].object.basis_rotation, Some(90));
        assert_eq!(
            serde_json::to_value(&objects[2].object.body).expect("serialize rotated table"),
            expected[2]
        );
    }

    #[test]
    fn text_context_baseline_highlight_and_record_lists_survive_native_write_reopen() {
        let Fixture {
            mut document,
            pages,
            ..
        } = fixture();
        let source = bytes(&mut document);
        let body: PdfStructuredContent = serde_json::from_value(serde_json::json!({
            "kind":"paragraph","blocks":[
                {"id":"ordered","text":"A2","list":{"kind":"ordered","preset":"orderedDecimalDot","startNumber":4},
                    "textRuns":[{"start":0,"end":1,"textStyle":{"baseline":"normal","textBackgroundColor":null}},
                        {"start":1,"end":2,"textStyle":{"baseline":"superscript"}}]},
                {"id":"cleared","text":"B","list":null,"textStyle":{"baseline":"subscript","textBackgroundColor":null}}
            ]
        })).expect("valid text context native fixture");
        let expected_body =
            serde_json::to_value(&body).expect("capture explicit missing and null fields");
        let mut authored = spec("script-list", PdfContentObjectKind::Paragraph);
        authored.font_name = "Helvetica".into();
        authored.font_size = 12.0;
        authored.bold = false;
        authored.fill = None;
        authored.stroke = None;
        authored.baseline = super::PdfTextBaseline::Normal;
        authored.text_background_color = Some([1.0, 1.0, 0.0]);
        authored.body = Some(body);
        let before_layout =
            crate::content::structured_layout::layout_content_records(&authored, 300.0, 180.0)
                .expect("capture source Canvas geometry");
        let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
        first.content_objects = Some(vec![authored]);
        let saved = page_tree::write_pdf(
            Some(&source),
            &[first, PdfPageSpec::new(Some(1), 400.0, 600.0, 0)],
            WORKING_BYTES,
            OUTPUT_BYTES,
        )
        .expect("write structured PDF text context");
        let reopened = Document::load_mem(&saved).expect("reopen native PDF text context");
        let objects = read_content_objects(&reopened, &pages)
            .expect("recover authored text context metadata");
        assert_eq!(
            objects.len(),
            1,
            "all context changes retain one durable element"
        );
        let restored = &objects[0].object;
        assert_eq!(
            restored.id, "script-list",
            "native reopen preserves element identity"
        );
        assert_eq!(
            restored.baseline,
            super::PdfTextBaseline::Normal,
            "root baseline survives independently of local scripts"
        );
        assert_eq!(
            restored.text_background_color,
            Some([1.0, 1.0, 0.0]),
            "root highlighting is persisted"
        );
        assert_eq!(
            serde_json::to_value(&restored.body).expect("serialize restored text context"),
            expected_body,
            "missing inheritance and explicit null list/background values are not flattened"
        );
        let after_layout =
            crate::content::structured_layout::layout_content_records(restored, 300.0, 180.0)
                .expect("reopened Canvas geometry");
        assert_eq!(
            serde_json::to_value(&after_layout).expect("serialize reopened layout"),
            serde_json::to_value(&before_layout).expect("serialize original layout"),
            "native glyphs, caret segments and markers use the same semantic snapshot after reopen"
        );
        let native_objects = layer(&reopened, pages[0])
            .get_deref(b"Objects", &reopened)
            .and_then(Object::as_array)
            .expect("native authored objects");
        let form = native_objects[0]
            .as_dict()
            .expect("native object metadata")
            .get_deref(b"Form", &reopened)
            .and_then(Object::as_stream)
            .expect("native authored Form");
        assert!(
            content_operations(form)
                .operations
                .iter()
                .any(|operation| operation.operator == "f"),
            "text highlighting is rendered into a real native PDF path"
        );
    }

    #[test]
    fn preset_and_custom_table_themes_survive_native_reopen_and_paint_their_real_appearance() {
        let Fixture {
            mut document,
            pages,
            ..
        } = fixture();
        let source = bytes(&mut document);
        let themes = [
            serde_json::json!({"styleId":"univerPrimaryHeaderBandedRows",
                "options":{"firstRow":true,"bandRow":true,"bandCol":false}}),
            serde_json::json!({"styleId":"author.palette","options":{"firstRow":true,"bandRow":false},
                "snapshot":{"id":"author.palette","name":"Author palette",
                    "wholeTable":{"fill":[0.2,0.3,0.4],"fontFamily":"Courier","bold":false,
                        "borders":{"bottom":{"color":[1.0,0.0,0.0],"width":2.0}}},
                    "firstRow":{"fill":[0.1,0.2,0.3],"fontColor":[1.0,1.0,1.0]}}}),
        ];
        let expected: Vec<_> = themes.into_iter().map(|theme| serde_json::json!({
            "kind":"table","rowCount":2,"columnCount":2,"rowSizes":[1.0,1.0],"columnSizes":[1.0,1.0],
            "cells":[{"id":"heading","text":"Heading"},{"id":"covered","text":"Retain after split"},
                {"id":"body","text":"Body"},{"id":"local","text":"Local","style":{"fill":[0.9,0.8,0.7],"fontColor":[1.0,0.0,0.0]}}],
            "merges":[{"top":0,"left":0,"bottom":0,"right":1}],
            "defaultCellStyle":{"padding":{"top":4.5,"right":4.5,"bottom":4.5,"left":4.5}},"theme":theme
        })).collect();
        let objects = expected
            .iter()
            .enumerate()
            .map(|(index, body)| {
                let mut object = spec(
                    if index == 0 { "preset" } else { "custom" },
                    PdfContentObjectKind::Table,
                );
                let top = 0.08 + index as f64 * 0.42;
                object.bounds = [0.08, top, 0.92, top + 0.32];
                object.stroke = None;
                object.fill = None;
                object.font_name = "Helvetica".into();
                object.bold = false;
                object.body = Some(serde_json::from_value(body.clone()).expect("table theme DTO"));
                object
            })
            .collect();
        let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
        first.content_objects = Some(objects);
        let saved = page_tree::write_pdf(
            Some(&source),
            &[first, PdfPageSpec::new(Some(1), 400.0, 600.0, 0)],
            WORKING_BYTES,
            OUTPUT_BYTES,
        )
        .expect("native themed table write");
        let reopened = Document::load_mem(&saved).expect("reopen native themed tables");
        let objects = read_content_objects(&reopened, &pages).expect("native table metadata");
        assert_eq!(objects.len(), expected.len());
        for (object, expected) in objects.iter().zip(&expected) {
            assert_eq!(
                serde_json::to_value(&object.object.body).unwrap(),
                *expected
            );
            assert_eq!(object.object.basis_rotation, Some(90));
        }
        let records = layer(&reopened, pages[0])
            .get_deref(b"Objects", &reopened)
            .unwrap()
            .as_array()
            .unwrap();
        for (index, expected_fill, expected_width) in [
            (0, [247.0 / 255.0, 250.0 / 255.0, 1.0], 0.75),
            (1, [0.1, 0.2, 0.3], 2.0),
        ] {
            let stream = records[index]
                .as_dict()
                .unwrap()
                .get_deref(b"Form", &reopened)
                .unwrap()
                .as_stream()
                .unwrap();
            let native = content_operations(stream);
            assert!(
                native
                    .operations
                    .iter()
                    .filter(|operation| operation.operator == "rg")
                    .any(|operation| {
                        operation
                            .operands
                            .iter()
                            .zip(expected_fill)
                            .all(|(operand, expected)| {
                                (operand.as_float_f64().unwrap() - expected).abs() < 1e-6
                            })
                    }),
                "selected theme colors paint native PDF paths"
            );
            assert!(
                native
                    .operations
                    .iter()
                    .any(|operation| operation.operator == "w"
                        && (operation.operands[0].as_float_f64().unwrap() * 2.0 - expected_width).abs()
                            < 1e-6),
                "PDF point border widths survive the appearance writer"
            );
            assert!(
                native
                    .operations
                    .iter()
                    .filter(|operation| operation.operator == "Tj")
                    .all(|operation| operation.operands[0].as_str().unwrap()
                        != b"Retain after split"),
                "covered content stays in editable metadata without duplicate native painting"
            );
        }
        let rotated = page_tree::write_pdf(
            Some(&saved),
            &[
                PdfPageSpec::new(Some(0), 400.0, 600.0, 180),
                PdfPageSpec::new(Some(1), 400.0, 600.0, 0),
            ],
            WORKING_BYTES,
            OUTPUT_BYTES,
        )
        .expect("rotate saved themed tables");
        let rotated = Document::load_mem(&rotated).unwrap();
        let objects = read_content_objects(&rotated, &pages).unwrap();
        for (object, expected) in objects.iter().zip(&expected) {
            assert_eq!(
                serde_json::to_value(&object.object.body).unwrap(),
                *expected
            );
        }
    }

    #[test]
    fn structured_vertical_objects_write_upright_glyph_columns_and_keep_their_direction() {
        let Fixture {
            mut document,
            pages,
            ..
        } = fixture();
        let source = bytes(&mut document);
        let bodies = [
            (
                PdfContentObjectKind::Paragraph,
                "para",
                serde_json::json!({
                    "kind": "paragraph", "blocks": [{ "id": "text", "text": "AAAAB" }]
                }),
            ),
            (
                PdfContentObjectKind::List,
                "list",
                serde_json::json!({
                    "kind": "list", "listKind": "ordered", "preset": "orderedDecimalDot", "startNumber": 4,
                    "items": [{ "id": "item", "text": "Go", "level": 0 }]
                }),
            ),
            (
                PdfContentObjectKind::Table,
                "table",
                serde_json::json!({
                    "kind": "table", "rowCount": 1, "columnCount": 1, "rowSizes": [1], "columnSizes": [1],
                    "cells": [{ "id": "cell", "text": "AA", "style": { "verticalAlign": "middle" } }], "merges": []
                }),
            ),
        ];
        let objects = bodies
            .into_iter()
            .enumerate()
            .map(|(index, (kind, id, json))| {
                let mut object = spec(id, kind);
                let top = 0.07 + index as f64 * 0.25;
                object.bounds = [0.1, top, 0.72, top + 0.2];
                object.font_name = "Helvetica".into();
                object.bold = false;
                object.stroke = None;
                object.fill = None;
                object.direction = PdfContentDirection::Vertical;
                object.alignment = PdfContentAlignment::Left;
                object.body = Some(serde_json::from_value(json).expect("valid structured content"));
                object
            })
            .collect();
        let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
        first.content_objects = Some(objects);
        let output = page_tree::write_pdf(
            Some(&source),
            &[first, PdfPageSpec::new(Some(1), 400.0, 600.0, 0)],
            WORKING_BYTES,
            OUTPUT_BYTES,
        )
        .expect("write vertical native text and tables");
        let reopened = Document::load_mem(&output).expect("reopen the vertically authored objects");
        let objects =
            read_content_objects(&reopened, &pages).expect("recover the authoring records");
        assert!(
            objects
                .iter()
                .all(|object| object.object.direction == PdfContentDirection::Vertical),
            "the authoring direction remains editable after reopening"
        );
        let records = layer(&reopened, pages[0])
            .get_deref(b"Objects", &reopened)
            .and_then(Object::as_array)
            .expect("native authored Form references");
        let operations = |index: usize| {
            let stream = records[index]
                .as_dict()
                .expect("authored record")
                .get_deref(b"Form", &reopened)
                .and_then(Object::as_stream)
                .expect("standard PDF Form XObject");
            content_operations(stream).operations
        };
        let paragraph = operations(0);
        let positions: Vec<_> = paragraph
            .iter()
            .filter(|operation| operation.operator == "Tm")
            .map(|operation| {
                assert_eq!(
                    operation.operands[1].as_float_f64().expect("font matrix"),
                    0.0
                );
                assert_eq!(
                    operation.operands[2].as_float_f64().expect("font matrix"),
                    0.0
                );
                [4, 5].map(|index| {
                    operation.operands[index]
                        .as_float_f64()
                        .expect("glyph position")
                })
            })
            .collect();
        assert_eq!(positions.len(), 5);
        assert_eq!(
            positions[0][0], positions[1][0],
            "upright glyphs share the first column"
        );
        assert!(
            positions[0][1] > positions[1][1],
            "glyphs progress toward the bottom"
        );
        assert!(
            positions[3][0] < positions[0][0],
            "a wrapped column lies to the left"
        );
        assert!(
            paragraph
                .iter()
                .any(|operation| operation.operator == "BDC"),
            "vertical columns carry logical reading text"
        );
        let glyphs = |index: usize| {
            let form = records[index]
                .as_dict()
                .unwrap()
                .get_deref(b"Form", &reopened)
                .unwrap()
                .as_stream()
                .unwrap();
            shown_text(&reopened, form)
        };
        assert_eq!(
            glyphs(1),
            "4.Go",
            "the ordered marker remains native editable text"
        );
        assert_eq!(
            glyphs(2),
            "AA",
            "the table cell writes native text within its clipped region"
        );
    }

    #[test]
    fn reflected_form_axes_preserve_center_and_endpoint_direction() {
        let Fixture { document, pages, .. } = fixture();
        for page in pages {
            let mut text = spec("text", PdfContentObjectKind::Text);
            text.angle = 37.0;
            let placement = super::ObjectPlacement::new(&document, page, &text).unwrap();
            let [a, b, c, d, e, f] = placement.matrix;
            let (w, h) = (placement.width, placement.height);
            for (x, y) in [(true, false), (false, true), (true, true)] {
                text.flip_x = x;
                text.flip_y = y;
                let reflected = super::ObjectPlacement::new(&document, page, &text).unwrap();
                let [ra, rb, rc, rd, re, rf] = reflected.matrix;
                assert_eq!([ra, rb], if x { [-a, -b] } else { [a, b] });
                assert_eq!([rc, rd], if y { [-c, -d] } else { [c, d] });
                assert!((re - e + ((ra - a) * w + (rc - c) * h) / 2.0).abs() < 1e-9);
                assert!((rf - f + ((rb - b) * w + (rd - d) * h) / 2.0).abs() < 1e-9);
            }
            for kind in [PdfContentObjectKind::Line, PdfContentObjectKind::Divider] {
                let mut line = spec("line", kind);
                let base = super::ObjectPlacement::new(&document, page, &line).unwrap();
                line.flip_x = true;
                let reversed = super::ObjectPlacement::new(&document, page, &line).unwrap();
                assert_eq!(base.matrix, reversed.matrix);
            }
        }
    }

    #[test]
    fn interleaved_notes_persist_without_baking_ink_into_content() {
        use crate::annotations::annotation::{self, PdfAnnotationKind, PdfAnnotationSpec};
        let mut page = PdfPageSpec::new(None, 400.0, 600.0, 0);
        page.content_objects = Some(vec![spec("box", PdfContentObjectKind::Rectangle)]);
        page.annotations.push(PdfAnnotationSpec {
            id: "memo".into(), kind: PdfAnnotationKind::Text, bounds: [0.1, 0.1, 0.2, 0.2],
            color: [1.0, 0.7, 0.0], opacity: 1.0, line_width: 1.0,
            content: "review".into(), mentions: vec![], author: "A".into(), paint: None, frame: None,
            visible: None, locked: None, state_only: false, quads: vec![], strokes: vec![],
            stamp_name: None, stamp_image_asset_id: None, stamp_date: None, replace_ordinal: None, parent_id: None, review_state: None,
        });
        page.element_stack = Some("AC".into());
        let saved = page_tree::write_pdf(None, &[page], WORKING_BYTES, OUTPUT_BYTES).unwrap();
        let source = Document::load_mem(&saved).unwrap();
        let id = source.get_pages()[&1];
        assert_eq!(super::element_stack(&source, id), Some("AC"));
        let notes = annotation::read_annotations(&source, &[id]).unwrap();
        assert_eq!(notes.len(), 1);
        let mut reopened = PdfPageSpec::new(Some(0), 400.0, 600.0, 0);
        for stack in ["AAC", "ACC"] {
            reopened.element_stack = Some(stack.into());
            assert!(page_tree::write_pdf(Some(&saved), std::slice::from_ref(&reopened), WORKING_BYTES, OUTPUT_BYTES).is_err());
        }
        reopened.element_stack = Some("AC".into());
        let preview = page_tree::write_pdf_for_output(Some(&saved), std::slice::from_ref(&reopened),
            PdfImageInputs::default(), WORKING_BYTES, OUTPUT_BYTES, true).unwrap();
        let raster = Document::load_mem(&preview).unwrap();
        assert!(annotation::read_annotations(&raster, &[id]).unwrap().is_empty());
        let key = layer(&source, id).get(b"Resource").unwrap().as_name().unwrap();
        let painted = |document: &Document| {
            let xobjects = super::resources(document, id).unwrap().unwrap()
                .get_deref(b"XObject", document).unwrap().as_dict().unwrap();
            let stream = xobjects.get_deref(key, document).unwrap().as_stream().unwrap();
            content_operations(stream).operations.into_iter().filter(|op| op.operator == "Do")
                .map(|op| op.operands[0].as_name().unwrap().to_vec()).collect::<Vec<_>>()
        };
        assert_eq!(painted(&raster), vec![b"Slot0".to_vec(), b"Slot1".to_vec()]);
        let mut temporary = Document::load_mem(&saved).unwrap();
        let previous_layer = layer(&temporary, id).get(b"Layer").unwrap().as_reference().unwrap();
        let original_stream = temporary.get_object(previous_layer).unwrap().as_stream().unwrap().content.clone();
        super::compose_element_stack(&mut temporary, id, "AC").unwrap();
        assert_eq!(temporary.get_object(previous_layer).unwrap().as_stream().unwrap().content, original_stream);
        assert_eq!(painted(&temporary), painted(&raster));
        assert_eq!(super::element_stack(&temporary, id), None);
        assert_eq!(painted(&source), vec![b"Obj0".to_vec()]);
        reopened.element_stack = None;
        reopened.remove_annotation_ordinals.push(notes[0].ordinal);
        let removed = page_tree::write_pdf(Some(&saved), &[reopened], WORKING_BYTES, OUTPUT_BYTES).unwrap();
        let cleared = Document::load_mem(&removed).unwrap();
        assert_eq!(super::element_stack(&cleared, id), None);
        assert_eq!(painted(&cleared), painted(&source));
        assert!(annotation::read_annotations(&cleared, &[id]).unwrap().is_empty());
    }

    #[test]
    fn hidden_forms_round_trip_without_a_paint_operation_and_legacy_records_stay_visible() {
        let Fixture { mut document, pages, .. } = fixture();
        let source = bytes(&mut document);
        let mut hidden = spec("hidden", PdfContentObjectKind::Rectangle);
        hidden.visible = false;
        hidden.locked = true;
        let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 0);
        first.content_objects = Some(vec![hidden, spec("painted", PdfContentObjectKind::Rectangle)]);
        let second = PdfPageSpec::new(Some(1), 400.0, 600.0, 0);
        let bytes = page_tree::write_pdf(Some(&source), &[first, second], WORKING_BYTES, OUTPUT_BYTES).unwrap();
        let reopened = Document::load_mem(&bytes).unwrap();
        let objects = read_content_objects(&reopened, &pages).unwrap();
        assert!(!objects[0].object.visible && objects[0].object.locked);
        assert!(objects[1].object.visible && !objects[1].object.locked);
        let metadata = layer(&reopened, pages[0]);
        let stream = metadata.get_deref(b"Layer", &reopened).unwrap().as_stream().unwrap();
        let content = content_operations(stream);
        let paints: Vec<_> = content.operations.iter().filter(|op| op.operator == "Do")
            .map(|op| op.operands[0].as_name().unwrap()).collect();
        assert_eq!(paints, vec![b"Obj1".as_slice()]);
        let records = metadata.get_deref(b"Objects", &reopened).unwrap().as_array().unwrap();
        let mut legacy = records[0].as_dict().unwrap().clone();
        assert!(legacy.get_deref(b"Form", &reopened).unwrap().as_stream().is_ok());
        legacy.remove(b"Visible");
        legacy.remove(b"Locked");
        let old = super::read_spec(&reopened, &legacy).unwrap();
        assert!(old.visible && !old.locked);
    }

    #[test]
    fn divider_round_trips_its_vector_stroke_in_a_rotated_page() {
        let Fixture {
            mut document,
            pages,
            ..
        } = fixture();
        document.version = "1.3".into();
        let source = bytes(&mut document);
        let mut divider = spec("divider", PdfContentObjectKind::Divider);
        divider.bounds = [0.125, 0.25, 0.75, 0.255];
        divider.stroke = Some([0.1, 0.2, 0.3]);
        divider.fill = None;
        divider.line_width = 2.0;
        let style = PdfDividerStrokeStyle {
            opacity: 0.75,
            dash: vec![4.0, 2.0],
            dash_phase: 0.5,
            line_cap: PdfDividerLineCap::Square,
            ..PdfDividerStrokeStyle::default()
        };
        divider.divider_style = Some(style.clone());
        let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
        first.content_objects = Some(vec![divider]);
        let second = PdfPageSpec::new(Some(1), 400.0, 600.0, 0);
        let output =
            page_tree::write_pdf(Some(&source), &[first, second], WORKING_BYTES, OUTPUT_BYTES)
                .expect("write a divider as a native vector path");
        let reopened = Document::load_mem(&output).expect("reopen native PDF divider");
        assert!(
            reopened.version.parse::<f32>().expect("PDF version") >= 1.4,
            "transparency requires PDF 1.4 or later"
        );
        let objects =
            read_content_objects(&reopened, &pages).expect("recover editable divider state");
        let divider = &objects[0].object;
        assert_eq!(divider.id, "divider");
        assert_eq!(divider.kind, PdfContentObjectKind::Divider);
        assert_eq!(divider.divider_style.as_ref(), Some(&style));
        assert_eq!(divider.basis_rotation, Some(90));
        let objects = layer(&reopened, pages[0])
            .get_deref(b"Objects", &reopened)
            .and_then(Object::as_array)
            .expect("native layer contains editable object records");
        let stream = objects[0]
            .as_dict()
            .expect("divider metadata")
            .get_deref(b"Form", &reopened)
            .and_then(Object::as_stream)
            .expect("paint divider in a native Form XObject");
        let content = content_operations(stream);
        let operation = |name: &str| {
            content
                .operations
                .iter()
                .find(|op| op.operator == name)
                .expect("required divider operator")
        };
        let from = operation("m");
        let to = operation("l");
        assert_eq!(
            from.operands[1], to.operands[1],
            "the vector lies at one vertical position"
        );
        assert!(
            to.operands[0].as_float_f64().expect("finite end") > 0.0,
            "the vector has a positive length"
        );
        assert_eq!(operation("J").operands[0], Object::Integer(2));
        assert_eq!(
            operation("d").operands[0]
                .as_array()
                .expect("native dash pattern")
                .len(),
            2
        );
        assert_eq!(operation("gs").operands[0], Object::Name(b"GS0".to_vec()));
        assert!(
            operation("S").operands.is_empty(),
            "the path uses native stroke semantics"
        );
    }

    #[test]
    fn divider_without_a_stroke_reopens_and_can_be_painted_again() {
        let Fixture {
            mut document,
            pages,
            ..
        } = fixture();
        let source = bytes(&mut document);
        let mut divider = spec("hidden-divider", PdfContentObjectKind::Divider);
        divider.bounds = [0.125, 0.25, 0.75, 0.255];
        divider.stroke = None;
        divider.fill = None;
        divider.line_width = 1.5;
        divider.divider_style = Some(PdfDividerStrokeStyle {
            dash: vec![4.0, 2.0],
            ..PdfDividerStrokeStyle::default()
        });
        let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
        first.content_objects = Some(vec![divider]);
        let second = PdfPageSpec::new(Some(1), 400.0, 600.0, 0);
        let output = page_tree::write_pdf(
            Some(&source),
            &[first, second.clone()],
            WORKING_BYTES,
            OUTPUT_BYTES,
        )
        .expect("save an editable divider without painting a stroke");
        let reopened = Document::load_mem(&output).expect("reopen hidden divider");
        let mut objects = read_content_objects(&reopened, &pages).expect("recover hidden divider");
        let hidden = &objects[0].object;
        assert_eq!(hidden.id, "hidden-divider");
        assert_eq!(hidden.stroke, None);
        assert_eq!(hidden.line_width, 1.5);
        assert_eq!(hidden.bounds, [0.125, 0.25, 0.75, 0.255]);
        let records = layer(&reopened, pages[0])
            .get_deref(b"Objects", &reopened)
            .and_then(Object::as_array)
            .expect("hidden divider keeps its author record");
        let form = records[0]
            .as_dict()
            .expect("hidden divider metadata")
            .get_deref(b"Form", &reopened)
            .and_then(Object::as_stream)
            .expect("hidden divider keeps its native form");
        let operators = content_operations(form).operations;
        assert!(
            operators
                .iter()
                .all(|op| matches!(op.operator.as_str(), "q" | "Q")),
            "a divider with no stroke must not paint or allocate color resources"
        );
        let mut restored = objects.remove(0).object;
        restored.stroke = Some([0.1, 0.2, 0.3]);
        let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
        first.content_objects = Some(vec![restored]);
        let output =
            page_tree::write_pdf(Some(&output), &[first, second], WORKING_BYTES, OUTPUT_BYTES)
                .expect("restore the divider stroke in the existing native layer");
        let reopened = Document::load_mem(&output).expect("reopen restored divider");
        let objects = read_content_objects(&reopened, &pages).expect("recover restored divider");
        assert_eq!(objects[0].object.id, "hidden-divider");
        assert_eq!(objects[0].object.stroke, Some([0.1, 0.2, 0.3]));
        assert_eq!(objects[0].object.bounds, [0.125, 0.25, 0.75, 0.255]);
    }

    #[test]
    fn newly_authored_round_glyph_is_not_a_solid_rectangle_after_saving() {
        let mut box_text = spec("letter", PdfContentObjectKind::Text);
        box_text.text = "O".into();
        box_text.bold = false;
        box_text.font_name = "Helvetica".into();
        box_text.font_size = 48.0;
        box_text.fill = None;
        box_text.stroke = None;
        box_text.bounds = [0.05, 0.05, 0.95, 0.95];
        let mut page = PdfPageSpec::new(None, 160.0, 160.0, 0);
        page.content_objects = Some(vec![box_text]);
        let bytes = page_tree::write_pdf(None, &[page], WORKING_BYTES, OUTPUT_BYTES).unwrap();
        let raster = crate::render_pdf_page(
            Some(bytes),
            &PdfPageSpec::new(Some(0), 160.0, 160.0, 0),
            72,
            false,
            WORKING_BYTES,
            OUTPUT_BYTES,
        )
        .unwrap();
        let stride = raster.width as usize;
        // A ring must contain at least one scanline with two dark strokes
        // separated by light interior pixels. Neither a missing glyph nor the
        // rasterizer's solid rectangle fallback satisfies this assertion.
        let has_counter = raster.pixels.chunks_exact(stride * 4).any(|row| {
            let ink = row
                .chunks_exact(4)
                .map(|px| px[3] > 160 && px[0] < 100 && px[1] < 100 && px[2] < 100)
                .collect::<Vec<_>>();
            let Some(left) = ink.iter().position(|&v| v) else {
                return false;
            };
            let right = ink.iter().rposition(|&v| v).unwrap_or(left);
            right - left > 12 && ink[left..right].windows(6).any(|w| w.iter().all(|&v| !v))
        });
        assert!(has_counter, "saved O must retain its hollow glyph");
    }

    #[test]
    fn name_and_encoding_alone_are_not_a_renderable_source_font() {
        let mut source = fixture();
        let unembedded = dictionary! { "Type"=>"Font", "Subtype"=>"Type1", "BaseFont"=>"Helvetica", "Encoding"=>"WinAnsiEncoding" };
        let page = source.pages[0];
        let resources = source.document.get_page_resources(page).unwrap().1;
        let resource = *resources.first().expect("fixture has indirect resources");
        source
            .document
            .get_dictionary_mut(resource)
            .unwrap()
            .set("Font", dictionary! { "F1"=>unembedded });
        let mut budget = OUTPUT_BYTES;
        let plan = super::choose_font(
            &source.document,
            page,
            super::FontStyle {
                name: "Helvetica",
                bold: false,
                italic: false,
            },
            &["Hello".into()],
            &mut budget,
        )
        .unwrap();
        assert!(
            plan.multiplex,
            "embed a subset instead of copying the font name"
        );
    }

    #[test]
    fn independent_form_font_subsets_keep_their_own_unicode_mapping() {
        let mut page = PdfPageSpec::new(None, 400.0, 600.0, 0);
        let mut objects = Vec::new();
        for (id, top, text) in [
            ("first", 0.1, "Page paragraph"),
            ("second", 0.4, "Table heading"),
        ] {
            let mut object = spec(id, PdfContentObjectKind::Text);
            object.text = text.into();
            object.bounds = [0.1, top, 0.9, top + 0.2];
            object.font_name = "Arial".into();
            object.bold = false;
            objects.push(object);
        }
        page.content_objects = Some(objects);
        let bytes = page_tree::write_pdf(None, &[page], WORKING_BYTES, OUTPUT_BYTES)
            .expect("write two forms with independently encoded fonts");
        let spans = crate::read_pdf_text(
            bytes,
            crate::PdfSearchPage::new(0, 0),
            WORKING_BYTES,
            OUTPUT_BYTES,
        )
        .expect("extract both subsets from the native file");
        let text = spans
            .iter()
            .map(|span| span.text.as_str())
            .collect::<Vec<_>>()
            .join(" ");
        assert!(text.contains("Page paragraph"), "{text}");
        assert!(text.contains("Table heading"), "{text}");
    }

    #[test]
    fn mixed_script_text_box_reopens_with_embedded_glyphs_and_unicode() {
        // A blank source has no fonts to borrow. Do not rely on fonts
        // installed on the test machine or on private authoring metadata.
        let mut object = spec("mixed", PdfContentObjectKind::Text);
        object.text = "编辑 ABC".into();
        object.fill = None;
        object.stroke = None;
        let mut page = PdfPageSpec::new(None, 400.0, 600.0, 0);
        page.content_objects = Some(vec![object]);
        let bytes = page_tree::write_pdf(None, &[page], WORKING_BYTES, OUTPUT_BYTES)
            .expect("write a native mixed-script text box");
        let saved = Document::load_mem(&bytes).unwrap();
        let page_id = *saved.get_pages().get(&1).unwrap();
        let records = layer(&saved, page_id)
            .get_deref(b"Objects", &saved)
            .unwrap()
            .as_array()
            .unwrap();
        let form = records[0]
            .as_dict()
            .unwrap()
            .get_deref(b"Form", &saved)
            .unwrap()
            .as_stream()
            .unwrap();
        let resources = child_dict(&saved, &form.dict, b"Resources").unwrap();
        let fonts = child_dict(&saved, resources, b"Font").unwrap();
        assert_eq!(fonts.len(), 2);
        for (_, font) in fonts.iter() {
            let font = saved.dereference(font).unwrap().1.as_dict().unwrap();
            let child = &font.get(b"DescendantFonts").unwrap().as_array().unwrap()[0];
            let descriptor =
                child_dict(&saved, child.as_dict().unwrap(), b"FontDescriptor").unwrap();
            let program = descriptor
                .get_deref(b"FontFile2", &saved)
                .unwrap()
                .as_stream()
                .unwrap();
            assert!(!program.content.is_empty());
            assert!(
                font.get_deref(b"ToUnicode", &saved)
                    .unwrap()
                    .as_stream()
                    .is_ok()
            );
        }
        let spans = crate::read_pdf_text(
            bytes,
            crate::PdfSearchPage::new(0, 0),
            WORKING_BYTES,
            OUTPUT_BYTES,
        )
        .unwrap();
        assert_eq!(
            spans
                .iter()
                .map(|span| span.text.as_str())
                .collect::<String>()
                .replace(' ', ""),
            "编辑ABC"
        );
    }

    #[test]
    fn writes_native_paths_and_text_using_the_rotated_visible_frame() {
        let Fixture {
            mut document,
            pages,
            content,
            existing_form,
        } = fixture();
        let source = bytes(&mut document);
        let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
        first.content_objects = Some(vec![
            spec("same", PdfContentObjectKind::Rectangle),
            spec("txt", PdfContentObjectKind::Text),
            spec("ellipse", PdfContentObjectKind::Ellipse),
            spec("line", PdfContentObjectKind::Line),
        ]);
        let mut second = PdfPageSpec::new(Some(1), 400.0, 600.0, 0);
        second.content_objects = Some(vec![spec("same", PdfContentObjectKind::Text)]);
        let output =
            page_tree::write_pdf(Some(&source), &[first, second], WORKING_BYTES, OUTPUT_BYTES)
                .expect("write two independent native page object layers");
        let saved = Document::load_mem(&output).expect("reopen native object layers");
        let objects = read_content_objects(&saved, &pages)
            .expect("recover all author records in visual order");
        let identity: Vec<_> = objects
            .iter()
            .map(|item| {
                (
                    item.source_index,
                    item.object.id.as_str(),
                    item.object.basis_rotation,
                )
            })
            .collect();
        assert_eq!(
            identity,
            [
                (0, "same", Some(90)),
                (0, "txt", Some(90)),
                (0, "ellipse", Some(90)),
                (0, "line", Some(90)),
                (1, "same", Some(0))
            ]
        );

        let overlay = owned_streams(&saved, pages[0])
            .expect("validate owned overlay")
            .expect("one owned page stream");
        assert_eq!(saved.get_page_contents(pages[0]).last(), Some(&overlay));
        let native = saved
            .get_object(content)
            .expect("preserve original content object")
            .as_stream()
            .expect("original stream");
        assert_eq!(native.content, b"1 0 0 1 12 15 cm 0.2 g 20 30 2 2 re f\n");
        let resources = child_dict(
            &saved,
            saved
                .get_dictionary(pages[0])
                .expect("original page record"),
            b"Resources",
        )
        .expect("page resources");
        let xobjects = child_dict(&saved, resources, b"XObject").expect("page XObject resources");
        assert_eq!(
            xobjects
                .get(b"OfficeViewerObjects0")
                .and_then(Object::as_reference)
                .ok(),
            Some(existing_form)
        );
        assert!(
            xobjects.has(b"OfficeViewerObjects1"),
            "the new layer uses a resource name that is free"
        );

        let layer = layer(&saved, pages[0]);
        let form = layer
            .get_deref(b"Layer", &saved)
            .expect("author layer form")
            .as_stream()
            .expect("native Form XObject");
        let operations = content_operations(form).operations;
        let placement = operations
            .iter()
            .find(|operation| operation.operator == "cm")
            .expect("place the first object in native page coordinates");
        let matrix: Vec<_> = placement
            .operands
            .iter()
            .map(|operand| operand.as_float_f64().expect("matrix number"))
            .collect();
        assert_eq!(matrix, [0.0, 1.0, -1.0, 0.0, 130.0, 50.0]);
        let records = layer
            .get_deref(b"Objects", &saved)
            .expect("author objects")
            .as_array()
            .expect("author array");
        let object_form = |index: usize| {
            records[index]
                .as_dict()
                .expect("object record")
                .get_deref(b"Form", &saved)
                .expect("object graphics")
                .as_stream()
                .expect("native object form")
        };
        assert_eq!(shown_text(&saved, object_form(1)), "Native PDF");
        assert!(
            content_operations(object_form(2))
                .operations
                .iter()
                .any(|op| op.operator == "c"),
            "ellipse uses Bezier paths"
        );
        assert!(
            content_operations(object_form(3))
                .operations
                .iter()
                .any(|op| op.operator == "l"),
            "line uses native stroke geometry"
        );
    }

    #[test]
    fn partial_author_rectangle_reopens_as_editable_visible_and_hidden_fragments() {
        use crate::security::redaction::{self, PdfRedactionPage, PdfRedactionRect};
        let Fixture { mut document, pages, .. } = fixture();
        document.get_dictionary_mut(pages[0]).unwrap().remove(b"Contents");
        let source = bytes(&mut document);
        let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
        let second = PdfPageSpec::new(Some(1), 400.0, 600.0, 0);
        let mut visible = spec("paint", PdfContentObjectKind::Rectangle);
        visible.stroke = None;
        visible.flip_x = true;
        let mut hidden = visible.clone();
        hidden.id = "concealed".into();
        hidden.visible = false;
        first.content_objects = Some(vec![visible.clone(), hidden]);
        let write = |page: &PdfPageSpec| page_tree::write_pdf(Some(&source), &[page.clone(), second.clone()],
            WORKING_BYTES, OUTPUT_BYTES).unwrap();
        let redact = |input: &[u8]| redaction::redact_pdf(input, &[PdfRedactionPage::new(0, 90,
            vec![PdfRedactionRect::new(0.2, 0.3, 0.1, 0.1)])], WORKING_BYTES, OUTPUT_BYTES);
        let initial = write(&first);
        let mut original = Document::load_mem(&initial).unwrap();
        let old = layer(&original, pages[0]).get(b"Objects").unwrap().as_array().unwrap();
        let forms = [0, 1].map(|i| old[i].as_dict().unwrap().get(b"Form").unwrap().as_reference().unwrap());
        let output = redact(&initial).unwrap();
        let saved = Document::load_mem(&output).unwrap();
        let pieces = read_content_objects(&saved, &pages).unwrap();
        assert_eq!(pieces.len(), 8);
        for (group, id) in ["paint", "concealed"].into_iter().enumerate() {
            assert!(!saved.objects.contains_key(&forms[group]));
            let mut area = 0.0;
            let parts = &pieces[group * 4..group * 4 + 4];
            assert_eq!(parts[0].object.id, id);
            for item in parts {
                let part = &item.object;
                assert_eq!(part.visible, group == 0);
                assert_eq!(part.fill, visible.fill);
                assert!(part.flip_x);
                let [l, t, r, b] = part.bounds;
                assert!(r <= 0.200001 || l >= 0.299999 || b <= 0.300001 || t >= 0.399999);
                area += (r - l) * (b - t);
            }
            assert!((area - 0.15).abs() < 1e-6);
        }
        original.get_dictionary_mut(pages[1]).unwrap().set("Alias", forms[0]);
        assert!(redact(&bytes(&mut original)).is_err());
        for angle in [0.0, 90.0, 180.0, 270.0] {
            let mut bordered = visible.clone();
            bordered.angle = angle;
            bordered.stroke = Some([1.0, 0.0, 0.0]);
            first.content_objects = Some(vec![bordered.clone()]);
            let output = redact(&write(&first)).unwrap();
            let saved = Document::load_mem(&output).unwrap();
            let parts = read_content_objects(&saved, &pages).unwrap();
            assert!(parts.iter().any(|piece| piece.object.fill == bordered.stroke));
            assert!(parts.iter().any(|piece| piece.object.fill == bordered.fill));
            for item in parts {
                let [l, t, r, b] = item.object.bounds;
                assert!(r <= 0.200001 || l >= 0.299999 || b <= 0.300001 || t >= 0.399999);
                assert!(item.object.stroke.is_none());
                assert_eq!(item.object.angle, 0.0);
            }
        }
        for case in ["hairline", "angle", "locked", "text"] {
            let mut invalid = visible.clone();
            match case {
                "hairline" => { invalid.stroke = Some([1.0, 0.0, 0.0]); invalid.line_width = 0.0; }
                "angle" => invalid.angle = 22.0,
                "locked" => invalid.locked = true,
                _ => invalid.text = "private".into(),
            }
            first.content_objects = Some(vec![invalid]);
            assert!(redact(&write(&first)).is_err());
        }
    }

    #[test]
    fn redaction_requires_explicit_consent_to_remove_partially_covered_author_records() {
        use crate::security::redaction::{self, PdfRedactionPage, PdfRedactionRect};
        let Fixture { mut document, pages, .. } = fixture();
        // The fixture shares one source stream. Isolate it here so a surviving
        // reference to the removed author Form is the only conflict under test.
        document.get_dictionary_mut(pages[0]).unwrap().remove(b"Contents");
        let source = bytes(&mut document);
        let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
        let second = PdfPageSpec::new(Some(1), 400.0, 600.0, 0);
        let mut secret = spec("secret", PdfContentObjectKind::Text);
        secret.text = "PRIVATE".into();
        let mut hidden = secret.clone();
        hidden.id = "hidden".into();
        hidden.visible = false;
        let mut keep = spec("keep", PdfContentObjectKind::Text);
        keep.bounds = [0.72, 0.75, 0.94, 0.90];
        keep.text = "PUBLIC".into();
        first.content_objects = Some(vec![secret, keep, hidden]);
        let initial = page_tree::write_pdf(Some(&source), &[first.clone(), second.clone()],
            WORKING_BYTES, OUTPUT_BYTES).unwrap();
        let mut original = Document::load_mem(&initial).unwrap();
        let records = layer(&original, pages[0])
            .get(b"Objects")
            .unwrap()
            .as_array()
            .unwrap();
        let removed = [0, 2].map(|i| {
            records[i]
                .as_dict()
                .unwrap()
                .get(b"Form")
                .unwrap()
                .as_reference()
                .unwrap()
        });
        let redact = |source: &[u8], width| {
            redaction::redact_pdf(
                source,
                &[PdfRedactionPage::new(
                    0,
                    90,
                    vec![PdfRedactionRect::new(0.05, 0.12, width, 0.55)],
                )],
                WORKING_BYTES,
                OUTPUT_BYTES,
            )
        };
        assert!(
            redact(&initial, 0.23).is_err(),
            "partial text is protected by default"
        );
        let mut area =
            PdfRedactionPage::new(0, 90, vec![PdfRedactionRect::new(0.05, 0.12, 0.23, 0.55)]);
        area.remove_intersecting_objects = true;
        let remove = |input: &[u8], page: &PdfRedactionPage| {
            redaction::redact_pdf(
                input,
                std::slice::from_ref(page),
                WORKING_BYTES,
                OUTPUT_BYTES,
            )
        };
        let partial = remove(&initial, &area).expect("remove intersecting visible and hidden text");
        let reopened = Document::load_mem(&partial).expect("reopen redacted document");
        for id in removed {
            assert!(
                !reopened.objects.contains_key(&id),
                "retire the entire original Form"
            );
        }
        let remaining = read_content_objects(&reopened, &pages).expect("read surviving records");
        assert_eq!(remaining.len(), 1, "only the unrelated neighbour survives");
        assert_eq!(
            remaining[0].object.id, "keep",
            "preserve the neighbour's identity"
        );
        let mut selection = PdfRedactionRect::new(0.7, 0.1, 0.1, 0.1);
        selection.text_selection = true;
        area.regions.push(selection);
        assert!(
            matches!(
                remove(&initial, &area),
                Err(PdfError::Invalid(
                    "Whole object removal requires PDF area marks"
                ))
            ),
            "reject mixed marks before rewriting any object"
        );
        area.regions.pop();
        let output = redact(&initial, 0.54).unwrap();
        let saved = Document::load_mem(&output).unwrap();
        for id in removed { assert!(!saved.objects.contains_key(&id)); }
        let objects = read_content_objects(&saved, &pages).unwrap();
        assert_eq!(objects.len(), 1);
        assert_eq!(objects[0].object.id, "keep");
        assert_eq!(objects[0].object.text, "PUBLIC");
        assert!(owned_streams(&saved, pages[0]).unwrap().is_some());
        for key in ["Text", "StructuredBody", "SourcePayload"] {
            let mut aliased = Document::load_mem(&initial).unwrap();
            let payload = aliased.try_add_object(Object::string_literal("PRIVATE")).unwrap();
            aliased.get_dictionary_mut(pages[1]).unwrap().set("SharedText", payload);
            let metadata = aliased.get_dictionary_mut(pages[0]).unwrap()
                .get_mut(PRIVATE_KEY).unwrap().as_dict_mut().unwrap();
            let Object::Array(items) = metadata.get_mut(b"Objects").unwrap() else { panic!() };
            items[0].as_dict_mut().unwrap().set(key, payload);
            assert!(redact(&bytes(&mut aliased), 0.54).is_err());
        }
        original.get_dictionary_mut(pages[1]).unwrap().set("PrivateForm", removed[1]);
        assert!(redact(&bytes(&mut original), 0.54).is_err());
        first.content_objects.as_mut().unwrap()[0].locked = true;
        let locked = page_tree::write_pdf(Some(&source), &[first, second], WORKING_BYTES, OUTPUT_BYTES).unwrap();
        assert!(redact(&locked, 0.54).is_err());
        assert!(
            remove(&locked, &area).is_err(),
            "consent cannot override a locked object"
        );
    }

    #[test]
    fn rotation_reordering_and_clearing_preserve_original_streams_and_objects() {
        let Fixture {
            mut document,
            pages,
            content,
            ..
        } = fixture();
        let original = bytes(&mut document);
        let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
        let second = PdfPageSpec::new(Some(1), 400.0, 600.0, 0);
        first.content_objects = Some(vec![
            spec("shape", PdfContentObjectKind::Rectangle),
            spec("text", PdfContentObjectKind::Text),
        ]);
        let initial = page_tree::write_pdf(
            Some(&original),
            &[first, second.clone()],
            WORKING_BYTES,
            OUTPUT_BYTES,
        )
        .expect("initial native objects");
        let initial_doc = Document::load_mem(&initial).expect("read initial PDF");
        let overlay = owned_streams(&initial_doc, pages[0]).expect("read initial author overlay");
        let rotated = PdfPageSpec::new(Some(0), 400.0, 600.0, 180);
        let turned = page_tree::write_pdf(
            Some(&initial),
            &[rotated.clone(), second.clone()],
            WORKING_BYTES,
            OUTPUT_BYTES,
        )
        .expect("rotate the page without regenerating author objects");
        let turned_doc = Document::load_mem(&turned).expect("reopen rotation result");
        assert_eq!(
            owned_streams(&turned_doc, pages[0]).expect("read the preserved overlay"),
            overlay
        );
        let mut objects = read_content_objects(&turned_doc, &pages)
            .expect("read author coordinates in the original basis");
        assert_eq!(objects[0].rotation, 180);
        assert_eq!(objects[0].object.basis_rotation, Some(90));

        objects.swap(0, 1);
        objects[0].object.text = "Moved text".into();
        objects[0].object.bounds = [0.2, 0.3, 0.7, 0.9];
        let mut edit = rotated;
        edit.content_objects = Some(objects.into_iter().map(|object| object.object).collect());
        let updated = page_tree::write_pdf(
            Some(&turned),
            &[edit.clone(), second.clone()],
            WORKING_BYTES,
            OUTPUT_BYTES,
        )
        .expect("replace and reorder the author object layer");
        let saved = Document::load_mem(&updated).expect("reopen edited native objects");
        let objects = read_content_objects(&saved, &pages).expect("read edited author order");
        assert_eq!(objects[0].object.id, "text");
        assert_eq!(objects[0].object.text, "Moved text");
        assert_eq!(objects[0].object.basis_rotation, Some(90));

        edit.content_objects = Some(Vec::new());
        let empty =
            page_tree::write_pdf(Some(&updated), &[edit, second], WORKING_BYTES, OUTPUT_BYTES)
                .expect("remove only objects added by the editor");
        let saved = Document::load_mem(&empty).expect("reopen cleared object layer");
        assert_eq!(
            owned_streams(&saved, pages[0]).expect("inspect cleared page"),
            None
        );
        assert!(
            saved.get_page_contents(pages[0]).contains(&content),
            "original page artwork survives object deletion"
        );
    }

    #[test]
    fn invalid_object_batch_has_no_partial_native_changes() {
        let Fixture {
            mut document,
            pages,
            ..
        } = fixture();
        let count = document.objects.len();
        let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
        let mut second = PdfPageSpec::new(Some(1), 400.0, 600.0, 0);
        first.content_objects = Some(vec![spec("safe", PdfContentObjectKind::Rectangle)]);
        second.content_objects = Some(vec![
            spec("duplicate", PdfContentObjectKind::Text),
            spec("duplicate", PdfContentObjectKind::Line),
        ]);
        assert!(
            matches!(
                write_content_objects_with_images(
                    &mut document,
                    &pages,
                    &[first, second],
                    &[],
                    &[],
                    WORKING_BYTES
                ),
                Err(PdfError::Invalid(_))
            ),
            "duplicate author identity on one page rejects the complete batch"
        );
        assert_eq!(document.objects.len(), count);
        assert_eq!(
            owned_streams(&document, pages[0]).expect("inspect native source after rejected batch"),
            None
        );
    }

    #[test]
    fn partial_author_image_erases_source_and_mask_on_rotated_page_and_rejects_conflicts() {
        use crate::security::redaction::{PdfRedactionPage, PdfRedactionRect, redact_pdf};
        let Fixture { mut document, pages, .. } = fixture();
        document.get_dictionary_mut(pages[0]).unwrap().remove(b"Contents");
        let original = bytes(&mut document);
        let png = rgba_png_fixture();
        let asset = PdfContentImageAssetSpec { id: "photo".into(), format: PdfContentImageFormat::Png,
            offset: 0, length: png.len() };
        let write = |flip, locked, duplicate: Option<bool>| {
            let mut photo = spec("visible", PdfContentObjectKind::Image);
            photo.fill = None;
            photo.stroke = None;
            photo.flip_x = flip;
            photo.locked = locked;
            photo.image = Some(PdfContentImageSpec {
                asset_id: asset.id.clone(), image_source_type: None, crop: [0.0, 0.0, 1.0, 1.0],
                width: Some(2), height: Some(1), opacity: Some(0.5), visual_signature: None,
            });
            let mut objects = vec![photo.clone()];
            if let Some(other_flip) = duplicate {
                photo.id = "hidden".into();
                photo.flip_x = other_flip;
                photo.visible = false;
                objects.push(photo);
            }
            let mut page = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
            page.content_objects = Some(objects);
            let second = PdfPageSpec::new(Some(1), 400.0, 600.0, 0);
            page_tree::write_pdf_with_images(Some(&original), &[page, second],
                PdfImageInputs { assets: std::slice::from_ref(&asset), bytes: &png }, WORKING_BYTES, OUTPUT_BYTES).unwrap()
        };
        let apply = |input: &[u8]| redact_pdf(input, &[PdfRedactionPage::new(0, 90,
            vec![PdfRedactionRect::new(0.14, 0.23, 0.09, 0.12)])], WORKING_BYTES, OUTPUT_BYTES);
        let ids = |doc: &Document| {
            let records = layer(doc, pages[0]).get(b"Objects").unwrap().as_array().unwrap();
            let main = read_native_image(doc, records[0].as_dict().unwrap()).unwrap().id;
            let mask = doc.get_object(main).unwrap().as_stream().unwrap().dict.get(b"SMask").unwrap().as_reference().unwrap();
            [main, mask]
        };
        for flip in [false, true] {
            let input = write(flip, false, Some(flip));
            let mut source = Document::load_mem(&input).unwrap();
            let old = ids(&source);
            let result = Document::load_mem(&apply(&input).unwrap()).unwrap();
            assert!(old.iter().all(|id| !result.objects.contains_key(id)));
            let [image, mask] = ids(&result);
            let samples = |id| result.get_object(id).unwrap().as_stream().unwrap().get_plain_content_with_limit(16).unwrap();
            assert_eq!(samples(image), if flip { [255, 0, 0, 0, 0, 0] } else { [0, 0, 0, 13, 42, 24] });
            assert_eq!(samples(mask), if flip { [128, 0] } else { [0, 255] });
            let records = layer(&result, pages[0]).get(b"Objects").unwrap().as_array().unwrap();
            assert_eq!(read_native_image(&result, records[1].as_dict().unwrap()).unwrap().id, image);
            let objects = read_content_objects(&result, &pages).unwrap();
            assert!(!objects[1].object.visible);
            assert_eq!(objects[0].object.image.as_ref().unwrap().opacity, Some(0.5));
            source.get_dictionary_mut(pages[1]).unwrap().set("OtherSource", old[0]);
            assert!(apply(&bytes(&mut source)).is_err());
        }
        assert!(apply(&write(false, true, None)).is_err());
        assert!(apply(&write(false, false, Some(true))).is_err());
    }

    #[test]
    fn crop_copy_clears_clipped_colour_and_alpha_but_keeps_shared_editable_geometry() {
        use crate::security::sanitize::{PdfSanitizeOptions, sanitize_pdf};
        let Fixture { mut document, pages, .. } = fixture();
        let original = bytes(&mut document);
        let png = rgba_png_fixture();
        let asset = PdfContentImageAssetSpec { id: "photo".into(), format: PdfContentImageFormat::Png,
            offset: 0, length: png.len() };
        let mut photo = spec("left", PdfContentObjectKind::Image);
        photo.image = Some(PdfContentImageSpec {
            asset_id: asset.id.clone(), image_source_type: None, crop: [0.5, 0.0, 1.0, 1.0],
            width: Some(2), height: Some(1), opacity: None, visual_signature: None,
        });
        let write = |left: f64| {
            let mut other = photo.clone();
            other.id = "right".into();
            other.image.as_mut().unwrap().crop[0] = left;
            let mut page = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
            page.content_objects = Some(vec![photo.clone(), other]);
            let second = PdfPageSpec::new(Some(1), 400.0, 600.0, 0);
            page_tree::write_pdf_with_images(Some(&original), &[page, second],
                PdfImageInputs { assets: std::slice::from_ref(&asset), bytes: &png }, WORKING_BYTES, OUTPUT_BYTES).unwrap()
        };
        let cleanup = |bytes: &[u8]| sanitize_pdf(bytes, PdfSanitizeOptions { cropped_image_pixels: true,
            ..Default::default() }, WORKING_BYTES, OUTPUT_BYTES);
        let images = |document: &Document| {
            let records = layer(document, pages[0]).get(b"Objects").unwrap().as_array().unwrap();
            let image = |i: usize| read_native_image(document, records[i].as_dict().unwrap()).unwrap().id;
            assert_eq!(image(0), image(1));
            let main = document.get_object(image(0)).unwrap().as_stream().unwrap();
            let mask_id = main.dict.get(b"SMask").unwrap().as_reference().unwrap();
            let mask = document.get_object(mask_id).unwrap().as_stream().unwrap();
            ([image(0), mask_id], main.get_plain_content().unwrap(), mask.get_plain_content().unwrap())
        };
        let input = write(0.5);
        let mut source = Document::load_mem(&input).unwrap();
        let (old, samples, alpha) = images(&source);
        assert_eq!(samples, [255, 0, 0, 13, 42, 24]);
        assert_eq!(alpha, [128, 255]);
        let cleaned = Document::load_mem(&cleanup(&input).unwrap()).unwrap();
        let (_, samples, alpha) = images(&cleaned);
        assert_eq!(samples, [0, 0, 0, 13, 42, 24]);
        assert_eq!(alpha, [0, 255]);
        assert!(old.iter().all(|id| !cleaned.objects.contains_key(id)));
        let objects = read_content_objects(&cleaned, &pages).unwrap();
        assert_eq!(objects[0].object.image.as_ref().unwrap().crop, [0.5, 0.0, 1.0, 1.0]);
        assert!(cleanup(&write(0.0)).is_err());
        assert!(cleanup(&write(0.1)).is_err());
        let records = layer(&source, pages[0]).get(b"Objects").unwrap().as_array().unwrap();
        let form = records[0].as_dict().unwrap().get(b"Form").unwrap().as_reference().unwrap();
        let mut alias = Document::load_mem(&input).unwrap();
        alias.get_dictionary_mut(pages[1]).unwrap().set("OtherAppearance", form);
        assert!(cleanup(&bytes(&mut alias)).is_err());
        let mut mismatched = Document::load_mem(&input).unwrap();
        let stream = mismatched.get_object_mut(form).unwrap().as_stream_mut().unwrap();
        stream.set_plain_content(b"q /Image Do Q".to_vec());
        assert!(cleanup(&bytes(&mut mismatched)).is_err());
        source.get_dictionary_mut(pages[1]).unwrap().set("SharedAlpha", old[1]);
        assert!(cleanup(&bytes(&mut source)).is_err());
    }

    #[test]
    fn native_image_resources_are_shared_and_survive_crop_or_replacement_after_reopen() {
        let Fixture {
            mut document,
            pages,
            ..
        } = fixture();
        let original = bytes(&mut document);
        let png = rgba_png_fixture();
        let asset = PdfContentImageAssetSpec {
            id: "tiny-png".into(),
            format: PdfContentImageFormat::Png,
            offset: 0,
            length: png.len(),
        };
        let mut photo = spec("photo", PdfContentObjectKind::Image);
        photo.image = Some(PdfContentImageSpec {
            asset_id: asset.id.clone(),
            image_source_type: Some(crate::PdfImageSourceType::Uuid),
            crop: [0.2, 0.1, 0.8, 0.9],
            width: Some(2),
            height: Some(1),
            opacity: Some(0.5),
            visual_signature: Some(PdfVisualSignatureMethod::Drawn),
        });
        let mut duplicate = photo.clone();
        duplicate.id = "duplicate".into();
        let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
        let second = PdfPageSpec::new(Some(1), 400.0, 600.0, 0);
        first.content_objects = Some(vec![photo, duplicate]);
        let image_source = PdfImageInputs {
            assets: &[asset],
            bytes: &png,
        };
        let output = page_tree::write_pdf_with_images(
            Some(&original),
            &[first.clone(), second.clone()],
            image_source,
            WORKING_BYTES,
            OUTPUT_BYTES,
        )
        .expect("native writer embeds an independent image resource once");
        let saved = Document::load_mem(&output).expect("reopen cropped image objects");
        let first_layer = layer(&saved, pages[0]);
        let entries = first_layer
            .get_deref(b"Objects", &saved)
            .expect("image metadata")
            .as_array()
            .expect("author records");
        let a = read_native_image(&saved, entries[0].as_dict().expect("image record"))
            .expect("native image XObject");
        let b = read_native_image(&saved, entries[1].as_dict().expect("image record"))
            .expect("duplicated native image XObject");
        assert_eq!(
            a.id, b.id,
            "both authored Forms point at the same embedded PNG"
        );
        let native = saved
            .get_object(a.id)
            .expect("embedded image")
            .as_stream()
            .expect("native image stream");
        assert_eq!(
            native
                .dict
                .get_deref(b"SMask", &saved)
                .expect("native transparency mask")
                .as_stream()
                .expect("mask stream")
                .get_plain_content()
                .expect("inflate mask"),
            [128, 255]
        );
        let appearance = entries[0]
            .as_dict()
            .expect("image record")
            .get_deref(b"Form", &saved)
            .expect("form with crop")
            .as_stream()
            .expect("image form stream");
        let operations = content_operations(appearance).operations;
        let alpha = appearance
            .dict
            .get_deref(b"Resources", &saved)
            .and_then(Object::as_dict)
            .and_then(|resources| resources.get_deref(b"ExtGState", &saved))
            .and_then(Object::as_dict)
            .and_then(|states| states.get_deref(b"OfficeImageOpacity", &saved))
            .and_then(Object::as_dict)
            .and_then(|state| state.get_deref(b"ca", &saved))
            .and_then(Object::as_float_f64)
            .expect("nonstroking alpha is defined in the image Form resources");
        assert_eq!(alpha, 0.5);
        let alpha_at = operations.iter().position(|op| op.operator == "gs");
        let image_at = operations.iter().position(|op| op.operator == "Do");
        assert!(alpha_at.zip(image_at).is_some_and(|(gs, draw)| gs < draw),
            "the graphics state must be active when the image is drawn");
        assert!(
            operations.iter().any(|op| op.operator == "W"),
            "the crop is applied before drawing the complete original image"
        );
        assert!(
            operations.iter().any(|op| op.operator == "Do"
                && op.operands[0].as_name().ok() == Some(b"Image".as_slice())),
            "standard readers draw the Image XObject"
        );

        let mut descriptors: Vec<_> = read_content_objects(&saved, &pages)
            .expect("recover original oriented crop and dimensions")
            .into_iter()
            .map(|entry| entry.object)
            .collect();
        let image = descriptors[0]
            .image
            .as_mut()
            .expect("reopened image metadata");
        assert_eq!((image.width, image.height), (Some(2), Some(1)));
        assert_eq!(image.opacity, Some(0.5));
        assert_eq!(image.image_source_type, Some(crate::PdfImageSourceType::Uuid));
        assert_eq!(
            image.visual_signature,
            Some(PdfVisualSignatureMethod::Drawn)
        );
        image.crop = [0.0, 0.0, 0.5, 1.0];
        let jpeg = include_bytes!("../../../office-writer/tests/fixtures/pdf-page.jpg");
        descriptors[1].image = Some(PdfContentImageSpec {
            asset_id: "replacement-jpeg".into(),
            image_source_type: None,
            crop: [0.0, 0.0, 1.0, 1.0],
            width: None,
            height: None,
            opacity: None,
            visual_signature: None,
        });
        let replacement = PdfContentImageAssetSpec {
            id: "replacement-jpeg".into(),
            format: PdfContentImageFormat::Jpeg,
            offset: 0,
            length: jpeg.len(),
        };
        first.content_objects = Some(descriptors);
        let output = page_tree::write_pdf_with_images(
            Some(&output),
            &[first, second],
            PdfImageInputs {
                assets: &[replacement],
                bytes: jpeg,
            },
            WORKING_BYTES,
            OUTPUT_BYTES,
        )
        .expect("crop the saved native PNG and replace only the other object");
        let updated =
            Document::load_mem(&output).expect("reopen cropped and replaced image objects");
        let entries = layer(&updated, pages[0])
            .get_deref(b"Objects", &updated)
            .expect("image metadata")
            .as_array()
            .expect("author records");
        let reused = read_native_image(&updated, entries[0].as_dict().expect("image record"))
            .expect("native reused image");
        let replaced = read_native_image(&updated, entries[1].as_dict().expect("image record"))
            .expect("native replacement image");
        assert_eq!(
            reused.id, a.id,
            "cropping avoids re-encoding embedded image samples and mask"
        );
        assert_ne!(
            replaced.id, a.id,
            "replacement changes only the requested author object's asset"
        );
        let native = updated
            .get_object(replaced.id)
            .expect("embedded replacement")
            .as_stream()
            .expect("native JPEG stream");
        assert_eq!(native.content.as_slice(), jpeg.as_slice());
    }

    #[test]
    fn copy_authored_image_recovers_original_samples_and_respects_reader_permissions() {
        const JPEG: &[u8] = include_bytes!("../../../office-writer/tests/fixtures/pdf-page.jpg");
        const RGBA: [u8; 8] = [255, 0, 0, 128, 13, 42, 24, 255];
        const EXIF: &[u8] = b"II\x2a\x00\x08\x00\x00\x00\x01\x00\x12\x01\x03\x00\x01\x00\x00\x00\x06\x00\x00\x00\x00\x00\x00\x00";
        let mut png = Vec::new();
        let mut png_info = png::Info::with_size(2, 1);
        png_info.color_type = png::ColorType::Rgba;
        png_info.exif_metadata = Some(Cow::Borrowed(EXIF));
        let mut writer = png::Encoder::with_info(&mut png, png_info)
            .expect("encode the oriented fixture")
            .write_header()
            .expect("write the RGBA fixture header");
        writer
            .write_image_data(&RGBA)
            .expect("write fixture colors and alpha");
        writer.finish().expect("finish the oriented fixture");

        let Fixture { mut document, .. } = fixture();
        let source = bytes(&mut document);
        let images = [
            PdfContentImageAssetSpec {
                id: "native-alpha".into(),
                format: PdfContentImageFormat::Png,
                offset: 0,
                length: png.len(),
            },
            PdfContentImageAssetSpec {
                id: "native-jpeg".into(),
                format: PdfContentImageFormat::Jpeg,
                offset: png.len(),
                length: JPEG.len(),
            },
        ];
        let mut first = PdfPageSpec::new(Some(0), 400.0, 600.0, 90);
        let mut objects = Vec::new();
        for asset in &images {
            let mut object = spec(&asset.id, PdfContentObjectKind::Image);
            object.image = Some(PdfContentImageSpec {
                asset_id: asset.id.clone(),
                image_source_type: None,
                crop: [0.2, 0.1, 0.8, 0.9],
                width: None,
                height: None,
                opacity: None,
                visual_signature: None,
            });
            objects.push(object);
        }
        first.content_objects = Some(objects);
        let packed = [png.as_slice(), JPEG].concat();
        let saved = page_tree::write_pdf_with_images(
            Some(&source),
            &[first, PdfPageSpec::new(Some(1), 400.0, 600.0, 0)],
            PdfImageInputs {
                assets: &images,
                bytes: &packed,
            },
            WORKING_BYTES,
            OUTPUT_BYTES,
        )
        .expect("save a rotated transparent PNG and a native JPEG into the PDF");
        let copy =
            read_authored_pdf_image(&saved, 0, "native-alpha", None, WORKING_BYTES, OUTPUT_BYTES)
                .expect("recover the full oriented PNG from a cropped page image");
        assert_eq!(copy.format, PdfContentImageFormat::Png);
        let mut reader = png::Decoder::new(Cursor::new(copy.bytes))
            .read_info()
            .expect("reopen the clipboard PNG");
        let mut samples = [0; 8];
        let frame = reader
            .next_frame(&mut samples)
            .expect("decode copied RGB and alpha");
        assert_eq!(
            (frame.width, frame.height, frame.color_type),
            (2, 1, png::ColorType::Rgba)
        );
        assert_eq!(
            samples, RGBA,
            "native mask preserves the uncropped alpha and RGB samples"
        );
        assert_eq!(
            reader.info().exif_metadata.as_deref(),
            Some(EXIF),
            "author orientation survives PNG reconstruction"
        );
        let copy =
            read_authored_pdf_image(&saved, 0, "native-jpeg", None, WORKING_BYTES, OUTPUT_BYTES)
                .expect("recover the embedded DCT JPEG");
        assert_eq!(copy.format, PdfContentImageFormat::Jpeg);
        assert_eq!(
            copy.bytes, JPEG,
            "native JPEG keeps the original byte stream"
        );
        assert!(
            matches!(
                read_authored_pdf_image(
                    &saved,
                    1,
                    "native-alpha",
                    None,
                    WORKING_BYTES,
                    OUTPUT_BYTES
                ),
                Err(PdfError::Invalid(_))
            ),
            "the image must be owned by the specified physical page"
        );
        assert!(
            matches!(
                read_authored_pdf_image(&saved, 0, "native-alpha", None, WORKING_BYTES, 20),
                Err(PdfError::Limit)
            ),
            "PNG header and output writes share the same byte limit"
        );

        let encrypted = protection::protect_pdf(
            saved,
            "reader",
            "owner",
            PdfPermissionSettings {
                copy: false,
                ..PdfPermissionSettings::default()
            },
            WORKING_BYTES,
            OUTPUT_BYTES,
        )
        .expect("restrict the PDF reader's Copy permission");
        assert!(
            matches!(
                read_authored_pdf_image(
                    &encrypted,
                    0,
                    "native-jpeg",
                    Some("reader"),
                    WORKING_BYTES,
                    OUTPUT_BYTES
                ),
                Err(PdfError::PermissionDenied)
            ),
            "a reader may open the file while Copy stays restricted"
        );
        assert_eq!(
            read_authored_pdf_image(
                &encrypted,
                0,
                "native-jpeg",
                Some("owner"),
                WORKING_BYTES,
                OUTPUT_BYTES
            )
            .expect("the authenticated owner can copy their image")
            .bytes,
            JPEG,
        );
    }
}
