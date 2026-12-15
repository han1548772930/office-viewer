//! Author native AcroForm fields and remove fields previously authored here.
use std::collections::{BTreeMap, BTreeSet};

use lopdf::{self, Dictionary, Document, Object, ObjectId, dictionary};
use serde::{Deserialize, Serialize};

use crate::document::page_tree::{self, PdfError, PdfPageSpec};
use crate::forms::form::{self, PdfFormValue, PdfFormValueSpec};
use crate::navigation::link_write;

const FIELD_ID_KEY: &[u8] = b"OfficeViewerFieldID";
const MAX_FIELDS: usize = 1_024;
const MAX_WIDGETS: usize = 4_096;
const MAX_WIDGETS_PER_FIELD: usize = 1_024;
const MAX_NODES: usize = 32_000;
const MAX_DEPTH: usize = 64;
const MAX_NAME_BYTES: usize = 1_024;
const MAX_ID_BYTES: usize = 256;
const MAX_VALUE_BYTES: usize = 65_536;
const MAX_TEXT_BYTES: usize = 2 * 1024 * 1024;
const MAX_COPY_BYTES: usize = 8 * 1024 * 1024;
const READ_ONLY: i64 = 1;
const REQUIRED: i64 = 1 << 1;
const NO_EXPORT: i64 = 1 << 2;
const MULTILINE: i64 = 1 << 12;
const NO_TOGGLE_TO_OFF: i64 = 1 << 14;
const RADIO: i64 = 1 << 15;
const COMBO: i64 = 1 << 17;
const EDITABLE: i64 = 1 << 18;
const MULTI_SELECT: i64 = 1 << 21;
const DO_NOT_SCROLL: i64 = form::FLAG_DO_NOT_SCROLL;

#[derive(Debug, Clone, Copy, PartialEq, Eq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub enum PdfFormDesignKind {
    Text,
    Checkbox,
    Radio,
    Dropdown,
    List,
}

#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfFormDesignChoiceSpec {
    pub value: String,
    pub label: String,
}

/// One appearance of an authored field, with final page order and
/// normalized bounds in the authoring session's screen coordinate system.
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfFormDesignWidgetSpec {
    pub page_index: usize,
    pub bounds: [f64; 4],
    #[serde(default)]
    pub basis_rotation: Option<i32>,
    /// Optional native /MK/R. Independent of the placement coordinate system.
    #[serde(default)]
    pub widget_rotation: Option<i32>,
    #[serde(default)]
    pub on_value: Option<String>,
    /// Optional /Opt text, distinct from the widget's /AS name.
    #[serde(default)]
    pub export_value: Option<String>,
}

/// Terminal field properties. Multiple Widgets share one native value.
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfFormDesignFieldSpec {
    pub id: String,
    pub name: String,
    #[serde(default)]
    pub mapping_name: Option<String>,
    #[serde(default)]
    pub quadding: Option<u8>,
    /// Zero-based /Opt index of the first visible list choice.
    #[serde(default)]
    pub top_index: Option<usize>,
    pub label: String,
    pub kind: PdfFormDesignKind,
    #[serde(default)]
    pub required: bool,
    #[serde(default)]
    pub no_export: bool,
    #[serde(default)]
    pub radios_in_unison: bool,
    #[serde(default)]
    pub do_not_spell_check: bool,
    /// Disallow scrolling beyond the text widget's visible bounds.
    #[serde(default)]
    pub do_not_scroll: bool,
    #[serde(default)]
    pub password: bool,
    #[serde(default)]
    pub commit_on_selection: bool,
    /// Order authored /Opt pairs by display label before resolving selection indices.
    #[serde(default)]
    pub sort_options: bool,
    #[serde(default)]
    pub read_only: bool,
    #[serde(default)]
    pub multiline: bool,
    /// Positions each character in one cell of a single-line text Widget.
    #[serde(default)]
    pub comb: bool,
    #[serde(default)]
    pub max_length: Option<usize>,
    #[serde(default)]
    pub editable: bool,
    #[serde(default)]
    pub multi_select: bool,
    #[serde(default)]
    pub no_toggle_to_off: bool,
    #[serde(default)]
    pub default_value: Option<PdfFormValue>,
    #[serde(default)]
    pub options: Vec<PdfFormDesignChoiceSpec>,
    pub widgets: Vec<PdfFormDesignWidgetSpec>,
}

/// Add and remove authored fields in one native PDF transaction.
#[derive(Debug, Default, Clone, Deserialize)]
#[serde(default, rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfFormDesignPlan {
    pub fields: Vec<PdfFormDesignFieldSpec>,
    pub remove_field_ids: Vec<String>,
}

impl PdfFormDesignPlan {
    pub(crate) fn is_empty(&self) -> bool {
        self.fields.is_empty() && self.remove_field_ids.is_empty()
    }
}

/// Apply an authoring transaction to the materialized PDF page order.
pub fn edit_pdf_form_design(
    bytes: &[u8],
    plan: &PdfFormDesignPlan,
    working_bytes: usize,
    output_bytes: usize,
) -> Result<Vec<u8>, PdfError> {
    let limit = output_bytes.min(working_bytes / 6);
    if plan.is_empty() {
        if bytes.len() > limit {
            return Err(PdfError::Limit);
        }
        return Ok(bytes.to_vec());
    }
    let mut document = page_tree::load_pdf(bytes, working_bytes)?;
    if page_tree::has_signatures(&document) {
        return Err(PdfError::Signed);
    }
    let pages = page_tree::source_pages(&document, page_tree::page_root(&document)?)?;
    write_form_design(&mut document, &pages, plan)?;
    document.prune_objects();
    page_tree::serialize(&mut document, limit)
}

fn charge(remaining: &mut usize, count: usize) -> Result<(), PdfError> {
    *remaining = remaining.checked_sub(count).ok_or(PdfError::Limit)?;
    Ok(())
}

fn is_name(value: &str, limit: usize) -> bool {
    !value.trim().is_empty() && value.len() <= limit && !value.chars().any(char::is_control)
}

fn text(document: &Document, field: &Dictionary, key: &[u8], limit: usize) -> Option<String> {
    let value = field.get_deref(key, document).ok()?;
    if value.as_str().ok()?.len() > limit.saturating_mul(2).saturating_add(2) {
        return None;
    }
    let text = lopdf::decode_text_string(value).ok()?;
    (text.len() <= limit).then_some(text)
}

/// A durable editor identity for a field created by this module.
pub(crate) fn design_id(document: &Document, field: &Dictionary) -> Option<String> {
    text(document, field, FIELD_ID_KEY, MAX_ID_BYTES).filter(|id| is_name(id, MAX_ID_BYTES))
}

fn array<'doc>(
    document: &'doc Document,
    owner: &'doc Dictionary,
    key: &[u8],
) -> Result<&'doc [Object], PdfError> {
    let Ok(value) = owner.get(key) else {
        return Ok(&[]);
    };
    let value = document.dereference(value)?.1;
    if matches!(value, Object::Null) {
        Ok(&[])
    } else {
        Ok(value.as_array()?)
    }
}

fn reference(document: &Document, value: &Object) -> Option<ObjectId> {
    document.dereference(value).ok()?.0
}

fn widget(document: &Document, field: &Dictionary) -> bool {
    field
        .get_deref(b"Subtype", document)
        .and_then(Object::as_name)
        .ok()
        == Some(b"Widget".as_slice())
}

struct ExistingFields {
    names: BTreeMap<String, Option<ObjectId>>,
    designed: BTreeMap<String, Option<(ObjectId, Option<ObjectId>)>>,
}

impl ExistingFields {
    fn read(document: &Document, roots: &[Object]) -> Result<Self, PdfError> {
        if roots.len() > MAX_NODES {
            return Err(PdfError::Limit);
        }
        let mut layout = Self {
            names: BTreeMap::new(),
            designed: BTreeMap::new(),
        };
        let mut pending: Vec<_> = roots.iter().rev().map(|root| (root, None, 0)).collect();
        let mut seen = BTreeSet::new();
        let mut remaining = MAX_NODES;
        while let Some((value, parent, depth)) = pending.pop() {
            charge(&mut remaining, 1)?;
            if depth >= MAX_DEPTH {
                return Err(PdfError::Limit);
            }
            let Ok((id, Object::Dictionary(field))) = document.dereference(value) else {
                continue;
            };
            if id.is_some_and(|id| !seen.insert(id)) {
                continue;
            }
            if depth == 0
                && let Some(name) = text(document, field, b"T", MAX_NAME_BYTES)
            {
                // Duplicate imported roots still reserve the name.
                layout
                    .names
                    .entry(name)
                    .and_modify(|entry| *entry = None)
                    .or_insert(id);
            }
            if let Some(id) = id
                && let Some(design) = design_id(document, field)
            {
                layout
                    .designed
                    .entry(design)
                    .and_modify(|entry| *entry = None)
                    .or_insert(Some((id, parent)));
            }
            let children = array(document, field, b"Kids")?;
            if children.len() > remaining.saturating_sub(pending.len()) {
                return Err(PdfError::Limit);
            }
            // A parent must be independently addressable for an authored
            // child to be removed. Preserve malformed direct subtrees.
            if let Some(id) = id {
                pending.extend(
                    children
                        .iter()
                        .rev()
                        .map(|child| (child, Some(id), depth + 1)),
                );
            }
        }
        Ok(layout)
    }
}

fn native_type(spec: &PdfFormDesignFieldSpec) -> (&'static str, i64) {
    let (kind, mut flags) = match spec.kind {
        // ONLYOFFICE sdkjs 9d213886 pdf/src/forms/text.js SetComb pairs the
        // comb display with a fixed character limit and disabled scrolling.
        PdfFormDesignKind::Text if spec.comb => ("Tx", form::FLAG_COMB | DO_NOT_SCROLL),
        PdfFormDesignKind::Text => ("Tx", if spec.multiline { MULTILINE } else { 0 }),
        PdfFormDesignKind::Checkbox => ("Btn", 0),
        PdfFormDesignKind::Radio => (
            "Btn",
            RADIO
                | if spec.no_toggle_to_off {
                    NO_TOGGLE_TO_OFF
                } else {
                    0
                },
        ),
        PdfFormDesignKind::Dropdown => ("Ch", COMBO | if spec.editable { EDITABLE } else { 0 }),
        PdfFormDesignKind::List => ("Ch", if spec.multi_select { MULTI_SELECT } else { 0 }),
    };
    if spec.required {
        flags |= REQUIRED;
    }
    if spec.no_export {
        flags |= NO_EXPORT;
    }
    if spec.radios_in_unison {
        flags |= form::FLAG_RADIOS_IN_UNISON;
    }
    if spec.do_not_spell_check {
        flags |= form::FLAG_DO_NOT_SPELL_CHECK;
    }
    if spec.do_not_scroll {
        flags |= DO_NOT_SCROLL;
    }
    if spec.password {
        flags |= form::FLAG_PASSWORD;
    }
    if spec.commit_on_selection {
        flags |= form::FLAG_COMMIT_ON_SELECTION;
    }
    if spec.sort_options {
        flags |= form::FLAG_SORT_OPTIONS;
    }
    (kind, flags)
}

fn first_value(kind: PdfFormDesignKind) -> PdfFormValue {
    match kind {
        PdfFormDesignKind::Text => PdfFormValue::Text {
            text: String::new(),
        },
        PdfFormDesignKind::Checkbox | PdfFormDesignKind::Radio => {
            PdfFormValue::Button { name: None }
        }
        PdfFormDesignKind::Dropdown | PdfFormDesignKind::List => {
            PdfFormValue::Choice { values: Vec::new() }
        }
    }
}

fn native_value(value: &PdfFormValue, multi_select: bool) -> Object {
    match value {
        PdfFormValue::Text { text } => lopdf::text_string(text),
        PdfFormValue::Button { name } => Object::Name(
            name.as_ref()
                .map_or(b"Off".as_slice(), |name| name.as_bytes())
                .to_vec(),
        ),
        PdfFormValue::Choice { values } if multi_select => Object::Array(
            values
                .iter()
                .map(|value| lopdf::text_string(value))
                .collect(),
        ),
        PdfFormValue::Choice { values } => values
            .first()
            .map_or(Object::Array(Vec::new()), |value| lopdf::text_string(value)),
    }
}

fn validate_field(
    field: &PdfFormDesignFieldSpec,
    page_count: usize,
    text_bytes: &mut usize,
    widget_count: &mut usize,
) -> Result<(), PdfError> {
    if !is_name(&field.id, MAX_ID_BYTES)
        || !is_name(&field.name, MAX_NAME_BYTES)
        || field.name.contains('.')
        || field
            .mapping_name
            .as_deref()
            .is_some_and(|name| !is_name(name, MAX_NAME_BYTES))
        || field.quadding.is_some_and(|q| {
            q > 2
                || matches!(
                    field.kind,
                    PdfFormDesignKind::Checkbox | PdfFormDesignKind::Radio
                )
        })
        || field.label.len() > MAX_NAME_BYTES
        || field.label.chars().any(char::is_control)
        || field.widgets.is_empty()
        || field.widgets.len() > MAX_WIDGETS_PER_FIELD
        || field.options.len() > MAX_FIELDS
        || field.top_index.is_some_and(|index| {
            field.kind != PdfFormDesignKind::List || index >= field.options.len()
        })
        || field
            .max_length
            .is_some_and(|length| !(1..=MAX_VALUE_BYTES).contains(&length))
    {
        return Err(PdfError::Invalid("Invalid authored PDF field properties"));
    }
    if (field.max_length.is_some() || field.multiline || field.comb || field.password)
        && field.kind != PdfFormDesignKind::Text
        || field.password && (field.comb || field.multiline || field.default_value.is_some())
        || (field.commit_on_selection || field.sort_options)
            && !matches!(
                field.kind,
                PdfFormDesignKind::Dropdown | PdfFormDesignKind::List
            )
        || field.comb && (field.multiline || field.max_length.is_none())
        || field.editable && field.kind != PdfFormDesignKind::Dropdown
        || field.multi_select && field.kind != PdfFormDesignKind::List
        || (field.no_toggle_to_off || field.radios_in_unison)
            && field.kind != PdfFormDesignKind::Radio
        || field.do_not_scroll && field.kind != PdfFormDesignKind::Text
        || field.do_not_spell_check
            && field.kind != PdfFormDesignKind::Text
            && !(field.kind == PdfFormDesignKind::Dropdown && field.editable)
        || !field.options.is_empty()
            && !matches!(
                field.kind,
                PdfFormDesignKind::Dropdown | PdfFormDesignKind::List
            )
    {
        return Err(PdfError::Invalid(
            "Invalid property for this PDF field type",
        ));
    }
    charge(
        text_bytes,
        field.id.len()
            + field.name.len()
            + field.label.len()
            + field.mapping_name.as_ref().map_or(0, String::len),
    )?;
    charge(widget_count, field.widgets.len())?;
    let mut on_values = BTreeSet::new();
    let mut exports = BTreeMap::new();
    for widget in &field.widgets {
        let [left, top, right, bottom] = widget.bounds;
        if widget.page_index >= page_count
            || widget
                .widget_rotation
                .is_some_and(|r| !matches!(r, 0 | 90 | 180 | 270))
            || !widget
                .bounds
                .iter()
                .all(|value| (0.0..=1.0).contains(value))
            || left >= right
            || top >= bottom
            || widget
                .basis_rotation
                .is_some_and(|rotation| !matches!(rotation, 0 | 90 | 180 | 270))
        {
            return Err(PdfError::Invalid("Invalid authored PDF field geometry"));
        }
        match field.kind {
            PdfFormDesignKind::Checkbox => {
                let value = widget.on_value.as_deref().unwrap_or("Yes");
                if !is_name(value, MAX_NAME_BYTES) || value == "Off" {
                    return Err(PdfError::Invalid("Invalid PDF checkbox export value"));
                }
                if on_values.first().is_some_and(|existing| *existing != value) {
                    return Err(PdfError::Invalid(
                        "A checkbox field must use one export value",
                    ));
                }
                on_values.insert(value);
                charge(text_bytes, value.len())?;
            }
            PdfFormDesignKind::Radio => {
                let value = widget.on_value.as_deref().ok_or(PdfError::Invalid(
                    "An authored radio button needs an export value",
                ))?;
                if !is_name(value, MAX_NAME_BYTES)
                    || value == "Off"
                    || (!on_values.insert(value) && !field.radios_in_unison)
                {
                    return Err(PdfError::Invalid(
                        "Duplicate or invalid authored PDF radio export value",
                    ));
                }
                charge(text_bytes, value.len())?;
            }
            _ if widget.on_value.is_some() || widget.export_value.is_some() => {
                return Err(PdfError::Invalid("Only PDF buttons take an export state"));
            }
            _ => continue,
        }
        let state = widget.on_value.as_deref().unwrap_or("Yes");
        if let Some(export) = &widget.export_value {
            if !is_name(export, MAX_VALUE_BYTES) {
                return Err(PdfError::Invalid("Invalid PDF button export value"));
            }
            charge(text_bytes, export.len())?;
        }
        let export = widget.export_value.as_deref().unwrap_or(state);
        if exports
            .insert(state, export)
            .is_some_and(|old| old != export)
        {
            return Err(PdfError::Invalid("Conflicting PDF button export values"));
        }
    }
    let mut options = BTreeSet::new();
    for option in &field.options {
        if option.value.len() > MAX_VALUE_BYTES
            || option.label.len() > MAX_VALUE_BYTES
            || option.value.chars().any(char::is_control)
            || option.label.chars().any(char::is_control)
            || !options.insert(option.value.as_str())
        {
            return Err(PdfError::Invalid("Invalid or duplicated PDF choice option"));
        }
        charge(text_bytes, option.value.len() + option.label.len())?;
    }
    if let Some(default) = &field.default_value {
        match (field.kind, default) {
            (PdfFormDesignKind::Text, PdfFormValue::Text { text })
                if text.len() <= MAX_VALUE_BYTES =>
            {
                charge(text_bytes, text.len())?
            }
            (
                PdfFormDesignKind::Checkbox | PdfFormDesignKind::Radio,
                PdfFormValue::Button { name },
            ) if name
                .as_ref()
                .is_none_or(|name| on_values.contains(name.as_str())) =>
            {
                charge(text_bytes, name.as_ref().map_or(0, String::len))?;
            }
            (
                PdfFormDesignKind::Dropdown | PdfFormDesignKind::List,
                PdfFormValue::Choice { values },
            ) if values.len() <= MAX_FIELDS && (values.len() <= 1 || field.multi_select) => {
                for value in values {
                    charge(text_bytes, value.len())?;
                }
            }
            _ => return Err(PdfError::Invalid("Invalid default for this PDF field type")),
        }
    }
    Ok(())
}

fn user_rectangle(
    document: &Document,
    page: ObjectId,
    spec: &PdfFormDesignWidgetSpec,
) -> Result<(Vec<Object>, i32), PdfError> {
    let [left, bottom, right, top] = page_tree::visible_page_box(document, page)?;
    let rotation = spec.basis_rotation.map_or_else(
        || page_tree::page_geometry(document, page).map(|geometry| geometry.rotation),
        Ok,
    )?;
    let point = |x: f64, y: f64| {
        let [x, y] = match rotation {
            90 => [y, x],
            180 => [1.0 - x, y],
            270 => [1.0 - y, 1.0 - x],
            _ => [x, 1.0 - y],
        };
        [left + x * (right - left), bottom + y * (top - bottom)]
    };
    let [x0, y0, x1, y1] = spec.bounds;
    let a = point(x0, y0);
    let b = point(x1, y1);
    if a.iter().chain(&b).any(|value| !value.is_finite()) || a[0] == b[0] || a[1] == b[1] {
        return Err(PdfError::Invalid("Invalid native PDF widget rectangle"));
    }
    let rectangle = [
        a[0].min(b[0]),
        a[1].min(b[1]),
        a[0].max(b[0]),
        a[1].max(b[1]),
    ];
    Ok((rectangle.into_iter().map(Object::Real).collect(), rotation))
}

struct Staged {
    objects: BTreeMap<ObjectId, Object>,
    max_id: u32,
    remaining: usize,
}

impl Staged {
    fn new(document: &Document) -> Self {
        Self {
            objects: BTreeMap::new(),
            max_id: document.max_id,
            remaining: MAX_COPY_BYTES,
        }
    }

    fn reserve(&mut self) -> Result<ObjectId, PdfError> {
        self.max_id = self.max_id.checked_add(1).ok_or(PdfError::Limit)?;
        Ok((self.max_id, 0))
    }

    fn dictionary(&mut self, original: &Dictionary) -> Result<Dictionary, PdfError> {
        let mut result = Dictionary::new();
        for (key, value) in original.iter() {
            charge(&mut self.remaining, key.len())?;
            link_write::charge_inline(value, &mut self.remaining, 0)?;
            result.set(key.clone(), value.clone());
        }
        Ok(result)
    }

    fn filtered(
        &mut self,
        document: &Document,
        array: &[Object],
        removed: &BTreeSet<ObjectId>,
    ) -> Result<Vec<Object>, PdfError> {
        if array.len() > MAX_NODES {
            return Err(PdfError::Limit);
        }
        let mut result = Vec::new();
        for value in array {
            if reference(document, value).is_some_and(|id| removed.contains(&id)) {
                continue;
            }
            link_write::charge_inline(value, &mut self.remaining, 0)?;
            result.push(value.clone());
        }
        Ok(result)
    }
}

fn authored_widgets(
    document: &Document,
    field: ObjectId,
    detached: &mut BTreeSet<ObjectId>,
) -> Result<(), PdfError> {
    let field_dict = document.get_dictionary(field)?;
    detached.insert(field);
    let kids = array(document, field_dict, b"Kids")?;
    if kids.len() > MAX_WIDGETS_PER_FIELD {
        return Err(PdfError::Limit);
    }
    for value in kids {
        let (id, value) = document.dereference(value)?;
        let child = value.as_dict()?;
        if !widget(document, child)
            || child
                .get(b"Parent")
                .ok()
                .and_then(|value| reference(document, value))
                != Some(field)
        {
            return Err(PdfError::Invalid(
                "Authored PDF field has a non-Widget child",
            ));
        }
        if let Some(id) = id {
            detached.insert(id);
        }
    }
    Ok(())
}

fn acroform_font(
    document: &Document,
    form: &mut Dictionary,
    stage: &mut Staged,
) -> Result<String, PdfError> {
    let mut resources = match form.get_deref(b"DR", document) {
        Ok(value) if !matches!(value, Object::Null) => stage.dictionary(value.as_dict()?)?,
        _ => Dictionary::new(),
    };
    let mut fonts = match resources.get_deref(b"Font", document) {
        Ok(value) if !matches!(value, Object::Null) => stage.dictionary(value.as_dict()?)?,
        _ => Dictionary::new(),
    };
    if fonts.len() > MAX_NODES {
        return Err(PdfError::Limit);
    }
    for index in 0..=MAX_NODES {
        let name = format!("OVHelv{index}");
        if let Ok((_, Object::Dictionary(existing))) = fonts
            .get(name.as_bytes())
            .and_then(|value| document.dereference(value))
        {
            if existing
                .get_deref(b"BaseFont", document)
                .and_then(Object::as_name)
                .ok()
                == Some(b"Helvetica".as_slice())
                && existing
                    .get_deref(b"Encoding", document)
                    .and_then(Object::as_name)
                    .ok()
                    == Some(b"WinAnsiEncoding".as_slice())
            {
                return Ok(name);
            }
        }
        if fonts.has(name.as_bytes()) {
            continue;
        }
        let font_id = stage.reserve()?;
        stage.objects.insert(font_id, dictionary! { "Type" => "Font", "Subtype" => "Type1", "BaseFont" => "Helvetica", "Encoding" => "WinAnsiEncoding" }.into());
        fonts.set(name.as_bytes().to_vec(), font_id);
        resources.set("Font", fonts);
        form.set("DR", resources);
        return Ok(name);
    }
    Err(PdfError::Limit)
}

struct CreatedField {
    field: ObjectId,
    flags: i64,
    initial_page: usize,
    initial: PdfFormValue,
}

fn create_field(
    document: &Document,
    page_ids: &[ObjectId],
    spec: &PdfFormDesignFieldSpec,
    font: &str,
    staged: &mut Staged,
    additions: &mut BTreeMap<ObjectId, Vec<ObjectId>>,
) -> Result<CreatedField, PdfError> {
    let field_id = staged.reserve()?;
    let (kind, flags) = native_type(spec);
    let mut field = dictionary! {
        "FT" => kind, "T" => lopdf::text_string(&spec.name), "TU" => lopdf::text_string(&spec.label), "Ff" => flags,
        "DA" => Object::string_literal(format!("/{font} 0 Tf 0 g").into_bytes()),
    };
    if let Some(index) = spec.top_index {
        field.set("TI", index as i64);
    }
    if let Some(q) = spec.quadding {
        field.set("Q", i64::from(q));
    }
    if let Some(name) = &spec.mapping_name {
        field.set("TM", lopdf::text_string(name));
    }
    field.set(FIELD_ID_KEY.to_vec(), lopdf::text_string(&spec.id));
    if let Some(max) = spec.max_length {
        field.set("MaxLen", max as i64);
    }
    if !spec.options.is_empty() {
        let mut options: Vec<_> = spec.options.iter().collect();
        if spec.sort_options {
            options.sort_by(|a, b| a.label.cmp(&b.label));
        }
        field.set(
            "Opt",
            options
                .into_iter()
                .map(|option| {
                    Object::Array(vec![
                        lopdf::text_string(&option.value),
                        lopdf::text_string(&option.label),
                    ])
                })
                .collect::<Vec<_>>(),
        );
    }
    if spec
        .widgets
        .iter()
        .any(|widget| widget.export_value.is_some())
    {
        // The option index follows /Kids even if the pages are reordered.
        let options = spec
            .widgets
            .iter()
            .map(|widget| {
                let state = widget.on_value.as_deref().unwrap_or("Yes");
                lopdf::text_string(widget.export_value.as_deref().unwrap_or(state))
            })
            .collect::<Vec<_>>();
        field.set("Opt", options);
    }
    let initial = spec
        .default_value
        .clone()
        .unwrap_or_else(|| first_value(spec.kind));
    if let Some(default) = &spec.default_value {
        field.set("DV", native_value(default, spec.multi_select));
    }
    field.set("V", native_value(&initial, spec.multi_select));
    let mut kids = Vec::new();
    for widget in &spec.widgets {
        let page = page_ids[widget.page_index];
        let id = staged.reserve()?;
        let (rect, rotation) = user_rectangle(document, page, widget)?;
        let mut native = dictionary! {
            "Type" => "Annot", "Subtype" => "Widget", "Rect" => rect, "P" => page, "Parent" => field_id, "F" => 4,
            "BS" => dictionary! { "W" => 1, "S" => "S" },
            "MK" => dictionary! { "BG" => vec![Object::Integer(1)], "BC" => vec![Object::Real(0.40)], "R" => widget.widget_rotation.unwrap_or(rotation) },
        };
        if matches!(
            spec.kind,
            PdfFormDesignKind::Checkbox | PdfFormDesignKind::Radio
        ) {
            // The appearance generator reads this explicit export state
            // when a new Widget doesn't have a native AP dictionary yet.
            let on = widget.on_value.as_deref().unwrap_or("Yes");
            native.set("AS", Object::Name(on.as_bytes().to_vec()));
        }
        kids.push(Object::Reference(id));
        additions.entry(page).or_default().push(id);
        staged.objects.insert(id, native.into());
    }
    field.set("Kids", kids);
    staged.objects.insert(field_id, field.into());
    Ok(CreatedField {
        field: field_id,
        flags: flags | if spec.read_only { READ_ONLY } else { 0 },
        initial_page: spec.widgets[0].page_index,
        initial,
    })
}

fn rollback(
    document: &mut Document,
    objects: BTreeMap<ObjectId, Option<Object>>,
    original_max_id: u32,
) {
    for (id, original) in objects {
        if let Some(original) = original {
            document.objects.insert(id, original);
        } else {
            document.objects.remove(&id);
        }
    }
    document.max_id = original_max_id;
}

/// Native field and Widget creation mirrors the separate field-owner and
/// Widget records handled by ONLYOFFICE web-apps f79972a4 FormsTab.js and
/// x2t 17bd0351 PdfEditor.cpp::EditWidgets. Existing value and AP code
/// supplies the default appearance for each authored Widget.
pub(crate) fn write_form_design(
    document: &mut Document,
    page_ids: &[ObjectId],
    plan: &PdfFormDesignPlan,
) -> Result<(), PdfError> {
    if plan.is_empty() {
        return Ok(());
    }
    if page_tree::has_signatures(document) {
        return Err(PdfError::Signed);
    }
    if plan
        .fields
        .len()
        .saturating_add(plan.remove_field_ids.len())
        > MAX_FIELDS
    {
        return Err(PdfError::Limit);
    }
    let catalog_id = reference(document, document.trailer.get(b"Root")?)
        .ok_or(PdfError::Invalid("Missing native PDF catalog"))?;
    let catalog = document.get_dictionary(catalog_id)?;
    let form = catalog
        .get(b"AcroForm")
        .ok()
        .map(|value| document.dereference(value))
        .transpose()?;
    let form = match form {
        Some((_, Object::Null)) | None => None,
        Some((id, value)) => Some((id, value.as_dict()?)),
    };
    let fields = form
        .map(|(_, form)| array(document, form, b"Fields"))
        .transpose()?
        .unwrap_or_default();
    let existing = ExistingFields::read(document, fields)?;
    let mut detached = BTreeSet::new();
    let mut parents = BTreeSet::new();
    for id in &plan.remove_field_ids {
        let (field, parent) =
            existing
                .designed
                .get(id)
                .copied()
                .flatten()
                .ok_or(PdfError::Invalid(
                    "Unknown or ambiguous authored PDF field to remove",
                ))?;
        if detached.contains(&field) {
            return Err(PdfError::Invalid("Repeated authored PDF field deletion"));
        }
        authored_widgets(document, field, &mut detached)?;
        if let Some(parent) = parent {
            parents.insert(parent);
        }
    }
    let mut names = BTreeSet::new();
    let mut ids = BTreeSet::new();
    let mut text_bytes = MAX_TEXT_BYTES;
    let mut widget_count = MAX_WIDGETS;
    for field in &plan.fields {
        validate_field(field, page_ids.len(), &mut text_bytes, &mut widget_count)?;
        if !ids.insert(field.id.as_str())
            || existing
                .designed
                .get(&field.id)
                .is_some_and(|entry| entry.is_none_or(|(id, _)| !detached.contains(&id)))
            || !names.insert(field.name.as_str())
            || existing
                .names
                .get(&field.name)
                .is_some_and(|id| id.is_none_or(|id| !detached.contains(&id)))
        {
            return Err(PdfError::Invalid(
                "Duplicate authored PDF field identity or name",
            ));
        }
    }
    let mut staged = Staged::new(document);
    let mut form_dict = form
        .map(|(_, form)| staged.dictionary(form))
        .transpose()?
        .unwrap_or_default();
    let mut fields = staged.filtered(document, fields, &detached)?;
    let mut created = Vec::new();
    let mut additions = BTreeMap::new();
    if !plan.fields.is_empty() {
        let font = acroform_font(document, &mut form_dict, &mut staged)?;
        if !form_dict.has(b"DA") {
            form_dict.set(
                "DA",
                Object::string_literal(format!("/{font} 0 Tf 0 g").into_bytes()),
            );
        }
        for field in &plan.fields {
            let result = create_field(
                document,
                page_ids,
                field,
                &font,
                &mut staged,
                &mut additions,
            )?;
            fields.push(Object::Reference(result.field));
            created.push(result);
        }
    }
    form_dict.set("Fields", fields);
    if !detached.is_empty()
        && let Some((_, original)) = form
    {
        let order = array(document, original, b"CO")?;
        if order
            .iter()
            .any(|value| reference(document, value).is_some_and(|id| detached.contains(&id)))
        {
            form_dict.set("CO", staged.filtered(document, order, &detached)?);
        }
    }
    for parent in parents {
        if detached.contains(&parent) {
            continue;
        }
        let original = document.get_dictionary(parent)?;
        let mut revised = staged.dictionary(original)?;
        revised.set(
            "Kids",
            staged.filtered(document, array(document, original, b"Kids")?, &detached)?,
        );
        staged.objects.insert(parent, revised.into());
    }
    for &page in page_ids {
        let original = document.get_dictionary(page)?;
        let entries = array(document, original, b"Annots")?;
        let added = additions.remove(&page);
        if added.is_none()
            && !entries
                .iter()
                .any(|value| reference(document, value).is_some_and(|id| detached.contains(&id)))
        {
            continue;
        }
        let mut array = staged.filtered(document, entries, &detached)?;
        if let Some(added) = added {
            array.extend(added.into_iter().map(Object::Reference));
        }
        let mut revised = staged.dictionary(original)?;
        revised.set("Annots", array);
        staged.objects.insert(page, revised.into());
    }
    if let Some((Some(id), _)) = form {
        staged.objects.insert(id, form_dict.into());
    } else {
        let mut revised = staged.dictionary(catalog)?;
        revised.set("AcroForm", form_dict);
        staged.objects.insert(catalog_id, revised.into());
    }
    let mut appearance_plans = Vec::new();
    if !created.is_empty() {
        for (index, &page) in page_ids.iter().enumerate() {
            let geometry = page_tree::page_geometry(document, page)?;
            appearance_plans.push(PdfPageSpec::new(
                Some(index),
                geometry.width,
                geometry.height,
                geometry.rotation,
            ));
        }
        for field in &created {
            appearance_plans[field.initial_page]
                .form_values
                .push(PdfFormValueSpec {
                    field_id: format!("field-{}-{}", field.field.0, field.field.1),
                    value: field.initial.clone(),
                    reset: false,
                });
        }
    }

    let original_max_id = document.max_id;
    let mut backup = BTreeMap::new();
    document.max_id = staged.max_id;
    for (id, object) in staged.objects {
        backup.insert(id, document.objects.insert(id, object));
    }
    if !created.is_empty() {
        if let Err(error) = form::write_forms(document, page_ids, &appearance_plans) {
            rollback(document, backup, original_max_id);
            return Err(error);
        }
        // ReadOnly is restored after composing the initial appearance. The
        // fill API is never exposed to the temporary staging state.
        for field in created {
            document
                .get_dictionary_mut(field.field)?
                .set("Ff", field.flags);
        }
        let required = if plan
            .fields
            .iter()
            .any(|field| field.radios_in_unison || field.comb || field.commit_on_selection)
        {
            Some("1.5")
        } else if plan
            .fields
            .iter()
            .any(|field| field.do_not_spell_check || field.do_not_scroll)
        {
            Some("1.4")
        } else {
            None
        };
        if let Some(version) = required.filter(|version| document.version.as_str() < *version) {
            document.version = version.into();
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use lopdf::{self, Document, Object, ObjectId, dictionary};

    use super::{
        PdfFormDesignChoiceSpec, PdfFormDesignFieldSpec, PdfFormDesignKind, PdfFormDesignPlan,
        PdfFormDesignWidgetSpec, write_form_design,
    };
    use crate::document::page_tree::{self, PdfError, PdfPageSpec};
    use crate::forms::form::{self, PdfFormValue, PdfFormWidgetKind};

    const WORKING_BYTES: usize = 16 * 1024 * 1024;
    const OUTPUT_BYTES: usize = 512 * 1024;

    fn empty_document() -> (Document, Vec<ObjectId>) {
        let specs = [
            PdfPageSpec::new(None, 240.0, 320.0, 90),
            PdfPageSpec::new(None, 240.0, 320.0, 0),
        ];
        let bytes = page_tree::write_pdf(None, &specs, WORKING_BYTES, OUTPUT_BYTES)
            .expect("write two blank source pages");
        let document = Document::load_mem(&bytes).expect("reopen blank source document");
        let root = page_tree::page_root(&document).expect("source page tree");
        let ids = page_tree::source_pages(&document, root).expect("source page identities");
        (document, ids)
    }

    fn field(id: &str, kind: PdfFormDesignKind) -> PdfFormDesignFieldSpec {
        PdfFormDesignFieldSpec {
            id: id.into(),
            name: id.into(),
            label: format!("Field {id}"),
            mapping_name: None,
            quadding: None,
            top_index: None,
            kind,
            required: false,
            no_export: false,
            radios_in_unison: false,
            do_not_spell_check: false,
            do_not_scroll: false,
            password: false,
            commit_on_selection: false,
            sort_options: false,
            read_only: false,
            multiline: false,
            comb: false,
            max_length: None,
            editable: false,
            multi_select: false,
            no_toggle_to_off: false,
            default_value: None,
            options: Vec::new(),
            widgets: vec![PdfFormDesignWidgetSpec {
                page_index: 0,
                bounds: [0.125, 0.25, 0.625, 0.5],
                basis_rotation: None,
                widget_rotation: None,
                on_value: None,
                export_value: None,
            }],
        }
    }

    fn choice_options() -> Vec<PdfFormDesignChoiceSpec> {
        [("n", "North"), ("s", "South")]
            .into_iter()
            .map(|(value, label)| PdfFormDesignChoiceSpec {
                value: value.into(),
                label: label.into(),
            })
            .collect()
    }

    fn roundtrip(document: &mut Document) -> Document {
        document.prune_objects();
        let mut bytes = Vec::new();
        document
            .save_to(&mut bytes)
            .expect("save native authored forms");
        Document::load_mem(&bytes).expect("reopen native authored forms")
    }

    fn native_widget<'doc>(
        document: &'doc Document,
        page: ObjectId,
        index: usize,
    ) -> &'doc lopdf::Dictionary {
        let page = document.get_dictionary(page).expect("retained PDF page");
        let entries = page
            .get_deref(b"Annots", document)
            .expect("Widget list")
            .as_array()
            .expect("native annotation list");
        document
            .dereference(&entries[index])
            .expect("resolve authored Widget")
            .1
            .as_dict()
            .expect("native Widget dictionary")
    }

    #[test]
    fn authored_radio_repeats_require_unison_and_write_both_appearances() {
        let (mut document, pages) = empty_document();
        document.version = "1.3".into();
        let mut radio = field("delivery", PdfFormDesignKind::Radio);
        radio.widgets[0].on_value = Some("North".into());
        radio.widgets.push(PdfFormDesignWidgetSpec {
            page_index: 1,
            ..radio.widgets[0].clone()
        });
        radio.default_value = Some(PdfFormValue::Button {
            name: Some("North".into()),
        });
        let mut change = PdfFormDesignPlan {
            fields: vec![radio],
            remove_field_ids: Vec::new(),
        };
        assert!(write_form_design(&mut document, &pages, &change).is_err());
        assert_eq!(document.version, "1.3");
        change.fields[0].radios_in_unison = true;
        change.fields[0].widgets[1].export_value = Some("other".into());
        assert!(write_form_design(&mut document, &pages, &change).is_err());
        change.fields[0].widgets[1].export_value = None;
        write_form_design(&mut document, &pages, &change).expect("linked widgets");
        let saved = roundtrip(&mut document);
        assert_eq!(saved.version, "1.5");
        let widgets = form::read_form_fields(&saved, &pages).expect("reopen shared field");
        assert_eq!(widgets.len(), 2);
        for widget in widgets {
            assert!(widget.radios_in_unison);
            let native = native_widget(&saved, pages[widget.source_index], widget.ordinal);
            assert_eq!(native.get(b"AS").unwrap().as_name().unwrap(), b"North");
        }
    }

    #[test]
    fn spell_check_flag_requires_text_or_editable_combo() {
        let (mut document, pages) = empty_document();
        let mut combo = field("delivery", PdfFormDesignKind::Dropdown);
        combo.options = choice_options();
        combo.do_not_spell_check = true;
        let mut change = PdfFormDesignPlan {
            fields: vec![combo],
            remove_field_ids: Vec::new(),
        };
        assert!(write_form_design(&mut document, &pages, &change).is_err());
        change.fields[0].editable = true;
        write_form_design(&mut document, &pages, &change).expect("editable choice");
        let saved = roundtrip(&mut document);
        let widgets = form::read_form_fields(&saved, &pages).expect("reopen editable choice");
        assert!(widgets[0].do_not_spell_check && widgets[0].editable);
    }

    #[test]
    fn reopen_password_and_commit_on_selection_flags() {
        let (mut document, pages) = empty_document();
        let mut input = field("code", PdfFormDesignKind::Text);
        input.password = true;
        let mut list = field("list", PdfFormDesignKind::List);
        list.options = choice_options();
        list.commit_on_selection = true;
        list.sort_options = true;
        list.options.reverse();
        list.default_value = Some(PdfFormValue::Choice { values: vec!["s".into()] });
        let mut change = PdfFormDesignPlan {
            fields: vec![input, list],
            remove_field_ids: Vec::new(),
        };
        change.fields[0].default_value = Some(PdfFormValue::Text {
            text: "private".into(),
        });
        assert!(
            write_form_design(&mut document, &pages, &change).is_err(),
            "reject persisted password defaults"
        );
        change.fields[0].default_value = None;
        change.fields[1].top_index = Some(change.fields[1].options.len());
        assert!(
            write_form_design(&mut document, &pages, &change).is_err(),
            "reject a missing list row"
        );
        change.fields[1].top_index = Some(1);
        write_form_design(&mut document, &pages, &change).expect("write both widget flags");
        let saved = roundtrip(&mut document);
        let widgets = form::read_form_fields(&saved, &pages).expect("read authored flags");
        assert!(
            widgets.iter().any(|f| f.password && !f.commit_on_selection),
            "only the text field masks input"
        );
        assert!(
            widgets
                .iter()
                .any(|f| !f.password && f.commit_on_selection && f.top_index == Some(1)
                    && f.sort_options && f.options[0].value == "n" && f.options[1].value == "s"
                    && matches!(&f.value, PdfFormValue::Choice { values } if values.len() == 1 && values[0] == "s")),
            "sorted labels keep export values, selection and visible index"
        );
    }

    #[test]
    fn native_comb_requires_a_character_limit_and_centers_each_glyph() {
        let (mut document, pages) = empty_document();
        let mut code = field("code", PdfFormDesignKind::Text);
        code.comb = true;
        code.default_value = Some(PdfFormValue::Text { text: "AB".into() });
        let mut change = PdfFormDesignPlan {
            fields: vec![code],
            remove_field_ids: Vec::new(),
        };
        assert!(
            matches!(
                write_form_design(&mut document, &pages, &change),
                Err(PdfError::Invalid(_))
            ),
            "a comb field without MaxLen must be rejected before mutation"
        );
        change.fields[0].max_length = Some(8);
        write_form_design(&mut document, &pages, &change).expect("write a native comb field");
        let saved = roundtrip(&mut document);
        let widgets = form::read_form_fields(&saved, &pages).expect("read the comb Widget");
        let widget = &widgets[0];
        assert!(widget.comb, "the native Comb flag must survive reopening");
        assert!(
            widget.do_not_scroll,
            "the inherited DoNotScroll flag must survive reopening"
        );
        assert_eq!(widget.max_length, Some(8));
        let native = native_widget(&saved, pages[0], widget.ordinal);
        let owner = native
            .get_deref(b"Parent", &saved)
            .and_then(Object::as_dict)
            .expect("shared field owner");
        let flags = owner
            .get(b"Ff")
            .and_then(Object::as_i64)
            .expect("field carries its flags");
        assert_eq!(
            flags & (form::FLAG_COMB | super::DO_NOT_SCROLL),
            form::FLAG_COMB | super::DO_NOT_SCROLL
        );
        let appearance = native
            .get_deref(b"AP", &saved)
            .and_then(Object::as_dict)
            .expect("comb Widget appearance");
        let normal = appearance
            .get_deref(b"N", &saved)
            .and_then(Object::as_stream)
            .expect("comb appearance stream");
        let operators = std::str::from_utf8(&normal.content).expect("read appearance operators");
        assert!(
            operators.contains("<41> Tj") && operators.contains("<42> Tj"),
            "each character must be positioned in its own comb cell"
        );
    }

    #[test]
    fn native_design_reopens_all_five_types_and_shared_radio_widgets() {
        let (mut document, pages) = empty_document();
        let mut text = field("text", PdfFormDesignKind::Text);
        text.required = true;
        text.mapping_name = Some("contact.姓名".into());
        text.quadding = Some(2);
        text.widgets[0].widget_rotation = Some(180);
        text.read_only = true;
        text.multiline = true;
        text.max_length = Some(50);
        text.default_value = Some(PdfFormValue::Text {
            text: "First\nSecond".into(),
        });
        let mut checkbox = field("checkbox", PdfFormDesignKind::Checkbox);
        checkbox.widgets[0].on_value = Some("Accepted".into());
        checkbox.widgets[0].export_value = Some("接受".into());
        checkbox.default_value = Some(PdfFormValue::Button {
            name: Some("Accepted".into()),
        });
        let mut radio = field("radio", PdfFormDesignKind::Radio);
        radio.no_toggle_to_off = true;
        radio.widgets[0].on_value = Some("North".into());
        radio.widgets.push(PdfFormDesignWidgetSpec {
            page_index: 1,
            bounds: [0.25, 0.25, 0.5, 0.5],
            basis_rotation: Some(0),
            widget_rotation: None,
            on_value: Some("South".into()),
            export_value: Some("南区".into()),
        });
        radio.default_value = Some(PdfFormValue::Button {
            name: Some("South".into()),
        });
        let mut dropdown = field("dropdown", PdfFormDesignKind::Dropdown);
        dropdown.options = choice_options();
        dropdown.default_value = Some(PdfFormValue::Choice {
            values: vec!["n".into()],
        });
        let mut list = field("list", PdfFormDesignKind::List);
        list.widgets[0].page_index = 1;
        list.options = choice_options();
        list.multi_select = true;
        list.default_value = Some(PdfFormValue::Choice {
            values: vec!["n".into(), "s".into()],
        });
        let change = PdfFormDesignPlan {
            fields: vec![text, checkbox, radio, dropdown, list],
            remove_field_ids: Vec::new(),
        };
        write_form_design(&mut document, &pages, &change)
            .expect("write authored native field tree and real Widget appearances");
        let saved = roundtrip(&mut document);
        let widgets = form::read_form_fields(&saved, &pages)
            .expect("read native authored Widgets from saved PDF");
        assert_eq!(
            widgets.len(),
            6,
            "five fields including a two-page radio group"
        );
        let text = widgets
            .iter()
            .find(|field| field.design_id.as_deref() == Some("text"))
            .expect("authored field identity");
        assert_eq!(text.kind, PdfFormWidgetKind::Text);
        assert_eq!(text.mapping_name.as_deref(), Some("contact.姓名"));
        assert_eq!(text.quadding, 2);
        assert_eq!(text.widget_rotation, 180);
        assert!(
            text.read_only && text.required && text.multiline,
            "native field flags survive initial appearance generation"
        );
        assert_eq!(
            text.default_value,
            Some(PdfFormValue::Text {
                text: "First\nSecond".into()
            })
        );
        assert_eq!(
            text.value,
            text.default_value
                .clone()
                .expect("the initial value comes from the default")
        );
        assert_eq!(text.bounds, [0.125, 0.25, 0.625, 0.5]);
        let widget = native_widget(&saved, pages[0], text.ordinal);
        let appearance = widget
            .get_deref(b"AP", &saved)
            .expect("readonly Text Widget has a native appearance")
            .as_dict()
            .expect("appearance dictionary");
        let normal = appearance
            .get_deref(b"N", &saved)
            .expect("normal appearance")
            .as_stream()
            .expect("native Form XObject");
        let operations = std::str::from_utf8(&normal.content).expect("native text operators");
        assert!(
            operations.contains("<4669727374> Tj") && operations.contains("<5365636F6E64> Tj"),
            "both authored lines appear in the native text Form"
        );
        let matrix = normal
            .dict
            .get(b"Matrix")
            .and_then(Object::as_array)
            .expect("rotate the authoring appearance");
        // The explicit 180-degree widget rotation overrides the rotated page basis.
        assert_eq!(
            matrix[..4]
                .iter()
                .map(|n| n.as_float_f64().unwrap())
                .collect::<Vec<_>>(),
            [-1.0, 0.0, 0.0, -1.0]
        );

        let radio: Vec<_> = widgets
            .iter()
            .filter(|field| field.design_id.as_deref() == Some("radio"))
            .collect();
        assert_eq!(radio.len(), 2);
        assert_eq!(radio[0].export_value.as_deref(), Some("North"));
        assert_eq!(radio[1].export_value.as_deref(), Some("南区"));
        assert!(
            widgets
                .iter()
                .any(|field| field.design_id.as_deref() == Some("checkbox")
                    && field.export_value.as_deref() == Some("接受")
                    && field.on_value.as_deref() == Some("Accepted"))
        );
        assert_eq!(
            radio[0].field_id, radio[1].field_id,
            "both Widgets address the same field value"
        );
        assert_eq!(
            radio[0].value,
            PdfFormValue::Button {
                name: Some("South".into())
            }
        );
        assert!(
            radio.iter().all(|field| field.no_toggle_to_off),
            "radio group preserves its native mode"
        );
        for (field, expected) in radio
            .into_iter()
            .zip([b"Off".as_slice(), b"South".as_slice()])
        {
            let widget = native_widget(&saved, pages[field.source_index], field.ordinal);
            assert_eq!(
                widget.get(b"AS").and_then(Object::as_name).ok(),
                Some(expected)
            );
        }
        let values: Vec<_> = widgets
            .iter()
            .filter(|field| {
                matches!(
                    field.kind,
                    PdfFormWidgetKind::Dropdown | PdfFormWidgetKind::List
                )
            })
            .map(|field| &field.value)
            .collect();
        assert_eq!(
            values,
            [
                &PdfFormValue::Choice {
                    values: vec!["n".into()]
                },
                &PdfFormValue::Choice {
                    values: vec!["n".into(), "s".into()]
                }
            ]
        );
    }

    #[test]
    fn remove_authored_fields_preserves_unknown_imported_fields_and_annotations() {
        let (mut document, pages) = empty_document();
        let existing = document.add_object(dictionary! {
            "Subtype" => "Widget", "FT" => "Btn", "Ff" => 65_536, "P" => pages[0], "T" => lopdf::text_string("imported"),
            "Rect" => vec![Object::Integer(10), Object::Integer(10), Object::Integer(40), Object::Integer(25)], "VendorFlag" => true,
        });
        let note = document.add_object(
            dictionary! { "Subtype" => "Text", "Contents" => lopdf::text_string("keep") },
        );
        document
            .get_dictionary_mut(pages[0])
            .expect("source page")
            .set(
                "Annots",
                vec![Object::Reference(existing), Object::Reference(note)],
            );
        let form = document.add_object(
            dictionary! { "Fields" => vec![Object::Reference(existing)], "VendorFormFlag" => true },
        );
        document
            .catalog_mut()
            .expect("source catalog")
            .set("AcroForm", form);
        let source = roundtrip(&mut document);
        let mut new_source = source;
        let spec = PdfFormDesignPlan {
            fields: vec![field("authored", PdfFormDesignKind::Text)],
            remove_field_ids: Vec::new(),
        };
        write_form_design(&mut new_source, &pages, &spec)
            .expect("add a field alongside an imported unsupported Widget");
        let mut edited = roundtrip(&mut new_source);
        let remove = PdfFormDesignPlan {
            fields: Vec::new(),
            remove_field_ids: vec!["authored".into()],
        };
        write_form_design(&mut edited, &pages, &remove)
            .expect("delete only a recognizable authored field");
        let saved = roundtrip(&mut edited);
        let catalog_form = saved
            .get_dictionary(form)
            .expect("original form identity survives");
        assert!(
            catalog_form.has(b"VendorFormFlag"),
            "unrelated form settings survive authored field operations"
        );
        assert_eq!(
            catalog_form
                .get_deref(b"Fields", &saved)
                .and_then(Object::as_array)
                .expect("native fields"),
            &[Object::Reference(existing)]
        );
        let page = saved
            .get_dictionary(pages[0])
            .expect("native retained page");
        assert_eq!(
            page.get_deref(b"Annots", &saved)
                .and_then(Object::as_array)
                .expect("native annotation order"),
            &[Object::Reference(existing), Object::Reference(note)]
        );
        assert!(
            saved
                .get_dictionary(existing)
                .expect("imported Widget remains")
                .has(b"VendorFlag"),
            "unknown imported field dictionary remains intact"
        );
    }

    #[test]
    fn failed_initial_appearance_rolls_back_the_staged_form_objects() {
        let (mut document, pages) = empty_document();
        let max_id = document.max_id;
        let mut text = field("too_long", PdfFormDesignKind::Text);
        text.max_length = Some(3);
        text.default_value = Some(PdfFormValue::Text {
            text: "Too long".into(),
        });
        let plan = PdfFormDesignPlan {
            fields: vec![text],
            remove_field_ids: Vec::new(),
        };
        assert!(
            matches!(
                write_form_design(&mut document, &pages, &plan),
                Err(PdfError::Invalid(_))
            ),
            "appearance preparation rejects an invalid initial value"
        );
        assert_eq!(document.max_id, max_id);
        assert!(
            !document
                .catalog()
                .expect("original catalog")
                .has(b"AcroForm"),
            "failed design leaves no partial form"
        );
        assert!(
            !document
                .get_dictionary(pages[0])
                .expect("original page")
                .has(b"Annots"),
            "failed design leaves no partial Widget references"
        );
    }
}
