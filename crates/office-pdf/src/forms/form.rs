use std::collections::{BTreeMap, BTreeSet};
use std::fmt::Write;

use lopdf::content::Content;
use lopdf::{self, Dictionary, Document, Encoding, Object, ObjectId, Stream, dictionary};
use serde::{Deserialize, Serialize};

use crate::annotations::annotation::PageFrame;
use crate::document::page_tree::{self, PdfError, PdfPageSpec};
use crate::forms::form_action::{self, PdfNativeFormSubmission};
use crate::forms::form_design;
use crate::navigation::link_write;

const MAX_FIELD_NODES: usize = 32_000;
const MAX_FIELD_DEPTH: usize = 64;
pub(super) const MAX_WIDGETS: usize = 16_000;
const MAX_PAGE_WIDGETS: usize = 1024;
pub(super) const MAX_PAGE_ANNOTATIONS: usize = 131_072;
const MAX_OPTIONS: usize = 1024;
pub(super) const MAX_VALUE_BYTES: usize = 65_536;
pub(super) const MAX_NAME_BYTES: usize = 1024;
const MAX_READ_BYTES: usize = 4 * 1024 * 1024;
const MAX_EDITS: usize = 1024;
const MAX_EDIT_BYTES: usize = 2 * 1024 * 1024;
const MAX_AP_BYTES: usize = 8 * 1024 * 1024;
const MAX_COPY_BYTES: usize = 8 * 1024 * 1024;
const FLAG_READ_ONLY: i64 = 1;
pub(super) const FLAG_REQUIRED: i64 = 1 << 1;
pub(super) const FLAG_NO_EXPORT: i64 = 1 << 2;
const FLAG_MULTILINE: i64 = 1 << 12;
pub(super) const FLAG_PASSWORD: i64 = 1 << 13;
const FLAG_NO_TOGGLE_TO_OFF: i64 = 1 << 14;
const FLAG_RADIO: i64 = 1 << 15;
const FLAG_PUSHBUTTON: i64 = 1 << 16;
const FLAG_COMBO: i64 = 1 << 17;
pub(super) const FLAG_SORT_OPTIONS: i64 = 1 << 19;
const FLAG_EDITABLE: i64 = 1 << 18;
pub(super) const FLAG_FILE_SELECT: i64 = 1 << 20;
const FLAG_MULTI_SELECT: i64 = 1 << 21;
pub(crate) const FLAG_COMB: i64 = 1 << 24;
pub(super) const FLAG_DO_NOT_SPELL_CHECK: i64 = 1 << 22;
pub(super) const FLAG_DO_NOT_SCROLL: i64 = 1 << 23;
pub(super) const FLAG_RADIOS_IN_UNISON: i64 = 1 << 25;
pub(super) const FLAG_COMMIT_ON_SELECTION: i64 = 1 << 26;

/// AcroForm Widget types that share a native terminal field value.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub enum PdfFormWidgetKind {
    Text,
    Checkbox,
    Radio,
    Dropdown,
    List,
}

impl PdfFormWidgetKind {
    fn from_type(field_type: &[u8], flags: i64) -> Option<Self> {
        match field_type {
            b"Tx" => Some(Self::Text),
            b"Btn" if flags & FLAG_PUSHBUTTON != 0 => None,
            b"Btn" if flags & FLAG_RADIO != 0 => Some(Self::Radio),
            b"Btn" => Some(Self::Checkbox),
            b"Ch" if flags & FLAG_COMBO != 0 => Some(Self::Dropdown),
            b"Ch" => Some(Self::List),
            _ => None,
        }
    }

    pub(super) fn is_button(self) -> bool {
        matches!(self, Self::Checkbox | Self::Radio)
    }
}

/// The terminal field's typed value. Button name null represents /Off.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(
    tag = "kind",
    rename_all = "camelCase",
    rename_all_fields = "camelCase",
    deny_unknown_fields
)]
#[non_exhaustive]
pub enum PdfFormValue {
    Text { text: String },
    Button { name: Option<String> },
    Choice { values: Vec<String> },
}

impl PdfFormValue {
    pub(super) fn text_bytes(&self) -> usize {
        match self {
            Self::Text { text } => text.len(),
            Self::Button { name } => name.as_ref().map_or(0, String::len),
            Self::Choice { values } => values.iter().map(String::len).sum(),
        }
    }
}

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct PdfFormChoice {
    pub value: String,
    pub label: String,
    #[serde(skip)]
    native_index: usize,
}

/// Page tab traversal from /Tabs /R or /C and the document's /Direction.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize)]
#[serde(rename_all = "kebab-case")]
#[non_exhaustive]
pub enum PdfFormTabOrder {
    Row,
    RowRightToLeft,
    Column,
    ColumnRightToLeft,
}

/// A displayed native Widget. Repeated Widgets of a terminal field share fieldId.
#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct PdfNativeFormField {
    pub id: String,
    pub field_id: String,
    pub design_id: Option<String>,
    pub source_index: usize,
    pub ordinal: usize,
    /// Order of this widget in the logical structure for pages with /Tabs /S.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub structure_order: Option<usize>,
    /// Spatial tab traversal in the page's displayed orientation (ISO 32000-1, 12.5.1).
    #[serde(skip_serializing_if = "Option::is_none")]
    pub tab_order: Option<PdfFormTabOrder>,
    pub rotation: i32,
    /// Counterclockwise native widget rotation, independent of clockwise page rotation.
    pub widget_rotation: i32,
    /// Effective variable-text justification (/Q), including the AcroForm default.
    pub quadding: u8,
    /// First visible option in the filtered list. Absent for non-list widgets.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub top_index: Option<usize>,
    pub bounds: [f64; 4],
    pub kind: PdfFormWidgetKind,
    pub name: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub mapping_name: Option<String>,
    pub label: String,
    pub value: PdfFormValue,
    pub default_value: Option<PdfFormValue>,
    pub read_only: bool,
    pub required: bool,
    pub no_export: bool,
    pub radios_in_unison: bool,
    pub do_not_spell_check: bool,
    pub do_not_scroll: bool,
    pub commit_on_selection: bool,
    /// ISO 32000-1 Table 230. Readers preserve the stored /Opt order.
    pub sort_options: bool,
    pub multiline: bool,
    pub password: bool,
    pub comb: bool,
    pub max_length: Option<usize>,
    pub editable: bool,
    pub multi_select: bool,
    pub no_toggle_to_off: bool,
    pub options: Vec<PdfFormChoice>,
    pub on_value: Option<String>,
    pub export_value: Option<String>,
}

/// A value change addressed to the native terminal field, independent of page order.
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfFormValueSpec {
    pub field_id: String,
    pub value: PdfFormValue,
    #[serde(default)]
    pub reset: bool,
}

pub(super) fn charge(remaining: &mut usize, used: usize) -> Result<(), PdfError> {
    *remaining = remaining.checked_sub(used).ok_or(PdfError::Limit)?;
    Ok(())
}

fn reference(document: &Document, value: &Object) -> Option<ObjectId> {
    document.dereference(value).ok()?.0
}

pub(super) fn field_name(id: ObjectId) -> String {
    format!("field-{}-{}", id.0, id.1)
}

pub(super) fn widget_name(id: ObjectId) -> String {
    format!("widget-{}-{}", id.0, id.1)
}

pub(super) fn array<'doc>(
    document: &'doc Document,
    dict: &'doc Dictionary,
    key: &[u8],
) -> Option<&'doc [Object]> {
    dict.get_deref(key, document)
        .ok()?
        .as_array()
        .ok()
        .map(Vec::as_slice)
}

pub(super) fn dict<'doc>(
    document: &'doc Document,
    object: &'doc Dictionary,
    key: &[u8],
) -> Option<&'doc Dictionary> {
    object.get_deref(key, document).ok()?.as_dict().ok()
}

fn number(document: &Document, value: &Object) -> Option<f64> {
    let value = document.dereference(value).ok()?.1.as_float_f64().ok()?;
    value.is_finite().then_some(value)
}

fn integer(document: &Document, value: &Object) -> Option<i64> {
    document.dereference(value).ok()?.1.as_i64().ok()
}

pub(super) fn text(value: &Object, limit: usize) -> Result<String, PdfError> {
    let Ok(bytes) = value.as_str() else {
        return Ok(String::new());
    };
    if bytes.len() > limit.saturating_mul(2).saturating_add(2) {
        return Err(PdfError::Limit);
    }
    let result = lopdf::decode_text_string(value).unwrap_or_default();
    if result.len() > limit {
        return Err(PdfError::Limit);
    }
    Ok(result)
}

pub(super) fn name_bytes(bytes: &[u8]) -> String {
    if let Ok(name) = std::str::from_utf8(bytes) {
        return name.to_owned();
    }
    let mut name = String::new();
    for byte in bytes {
        write!(&mut name, "#{byte:02X}").expect("writing a String cannot fail");
    }
    name
}

fn widget_subtype(document: &Document, object: &Dictionary) -> bool {
    object
        .get_deref(b"Subtype", document)
        .and_then(Object::as_name)
        .is_ok_and(|name| name == b"Widget")
}

pub(super) struct FieldTree {
    pub(super) parents: BTreeMap<ObjectId, Option<ObjectId>>,
    pub(super) widgets: BTreeMap<ObjectId, Vec<ObjectId>>,
    pub(super) widget_fields: BTreeMap<ObjectId, ObjectId>,
    pub(super) widget_indices: BTreeMap<ObjectId, usize>,
    pub(super) order: Vec<ObjectId>,
}

impl FieldTree {
    fn new(document: &Document, form: &Dictionary) -> Result<Self, PdfError> {
        let mut tree = Self {
            parents: BTreeMap::new(),
            widgets: BTreeMap::new(),
            widget_fields: BTreeMap::new(),
            widget_indices: BTreeMap::new(),
            order: Vec::new(),
        };
        let Some(fields) = array(document, form, b"Fields") else {
            return Ok(tree);
        };
        if fields.len() > MAX_FIELD_NODES {
            return Err(PdfError::Limit);
        }
        let mut pending: Vec<_> = fields
            .iter()
            .rev()
            .map(|object| (object, None, 0usize))
            .collect();
        let mut remaining = MAX_FIELD_NODES;
        while let Some((object, parent, depth)) = pending.pop() {
            charge(&mut remaining, 1)?;
            if depth >= MAX_FIELD_DEPTH {
                return Err(PdfError::Limit);
            }
            let Ok((id, Object::Dictionary(field))) = document.dereference(object) else {
                continue;
            };
            let Some(id) = id else {
                continue;
            };
            if tree.parents.contains_key(&id) {
                continue;
            }
            tree.parents.insert(id, parent);
            tree.order.push(id);
            if widget_subtype(document, field) {
                // A merged field/widget owns its value; a pure Widget child
                // shares the parent field's value with its siblings.
                let owner = if field.has(b"T") || parent.is_none() {
                    id
                } else {
                    parent.unwrap_or(id)
                };
                tree.widget_fields.insert(id, owner);
                let widgets = tree.widgets.entry(owner).or_default();
                tree.widget_indices.insert(id, widgets.len());
                widgets.push(id);
            }
            if let Some(children) = array(document, field, b"Kids") {
                if children.len() > remaining.saturating_sub(pending.len()) {
                    return Err(PdfError::Limit);
                }
                pending.extend(
                    children
                        .iter()
                        .rev()
                        .map(|child| (child, Some(id), depth + 1)),
                );
            }
        }
        Ok(tree)
    }

    pub(super) fn inherited<'doc>(
        &self,
        document: &'doc Document,
        mut id: ObjectId,
        key: &[u8],
    ) -> Option<&'doc Object> {
        for _ in 0..MAX_FIELD_DEPTH {
            let field = document.get_dictionary(id).ok()?;
            if let Ok(value) = field.get_deref(key, document)
                && !matches!(value, Object::Null)
            {
                return Some(value);
            }
            id = self.parents.get(&id).copied().flatten()?;
        }
        None
    }

    pub(super) fn full_name(
        &self,
        document: &Document,
        field: ObjectId,
    ) -> Result<String, PdfError> {
        let mut parts = Vec::new();
        let mut id = Some(field);
        let mut bytes = MAX_NAME_BYTES;
        for _ in 0..MAX_FIELD_DEPTH {
            let Some(owner) = id else {
                break;
            };
            let node = document.get_dictionary(owner)?;
            if let Ok(value) = node.get_deref(b"T", document) {
                let part = text(value, MAX_NAME_BYTES)?;
                if !part.is_empty() {
                    charge(
                        &mut bytes,
                        part.len().saturating_add(usize::from(!parts.is_empty())),
                    )?;
                    parts.push(part);
                }
            }
            id = self.parents.get(&owner).copied().flatten();
        }
        parts.reverse();
        Ok(parts.join("."))
    }
}

fn read_choices(
    document: &Document,
    value: Option<&Object>,
) -> Result<Vec<PdfFormChoice>, PdfError> {
    let Some(Object::Array(entries)) = value else {
        return Ok(Vec::new());
    };
    if entries.len() > MAX_OPTIONS {
        return Err(PdfError::Limit);
    }
    let mut bytes = MAX_READ_BYTES;
    let mut choices = Vec::new();
    for (native_index, option) in entries.iter().enumerate() {
        let Ok((_, option)) = document.dereference(option) else {
            continue;
        };
        let (value, label) = match option {
            Object::String(..) => {
                let value = text(option, MAX_VALUE_BYTES)?;
                (value.clone(), value)
            }
            Object::Array(pair) if pair.len() == 2 => (
                text(document.dereference(&pair[0])?.1, MAX_VALUE_BYTES)?,
                text(document.dereference(&pair[1])?.1, MAX_VALUE_BYTES)?,
            ),
            _ => continue,
        };
        charge(&mut bytes, value.len().saturating_add(label.len()))?;
        choices.push(PdfFormChoice {
            value,
            label,
            native_index,
        });
    }
    Ok(choices)
}

fn value_for(
    document: &Document,
    kind: PdfFormWidgetKind,
    value: Option<&Object>,
) -> Result<PdfFormValue, PdfError> {
    Ok(match kind {
        PdfFormWidgetKind::Text => PdfFormValue::Text {
            text: value
                .map(|value| text(value, MAX_VALUE_BYTES))
                .transpose()?
                .unwrap_or_default(),
        },
        PdfFormWidgetKind::Checkbox | PdfFormWidgetKind::Radio => {
            let name = match value {
                Some(Object::Name(name)) => {
                    if name.len() > MAX_NAME_BYTES {
                        return Err(PdfError::Limit);
                    }
                    Some(name_bytes(name))
                }
                Some(value @ Object::String(..)) => Some(text(value, MAX_NAME_BYTES)?),
                _ => None,
            }
            .filter(|name| !name.is_empty() && name != "Off");
            if name
                .as_ref()
                .is_some_and(|name| name.len() > MAX_NAME_BYTES)
            {
                return Err(PdfError::Limit);
            }
            PdfFormValue::Button { name }
        }
        PdfFormWidgetKind::Dropdown | PdfFormWidgetKind::List => {
            let mut values = Vec::new();
            let mut remaining = MAX_VALUE_BYTES;
            if let Some(Object::Array(items)) = value {
                if items.len() > MAX_OPTIONS {
                    return Err(PdfError::Limit);
                }
                for value in items {
                    let value = text(document.dereference(value)?.1, MAX_VALUE_BYTES)?;
                    charge(&mut remaining, value.len())?;
                    values.push(value);
                }
            } else if let Some(value @ Object::String(..)) = value {
                values.push(text(value, MAX_VALUE_BYTES)?);
            }
            PdfFormValue::Choice { values }
        }
    })
}

fn button_states(document: &Document, widget: &Dictionary) -> Result<Vec<Vec<u8>>, PdfError> {
    let Some(ap) = dict(document, widget, b"AP") else {
        return Ok(Vec::new());
    };
    let Some(normal) = dict(document, ap, b"N") else {
        return Ok(Vec::new());
    };
    if normal.len() > MAX_OPTIONS {
        return Err(PdfError::Limit);
    }
    let mut states = Vec::new();
    for (name, _) in normal.iter() {
        if name.as_slice() == b"Off" {
            continue;
        }
        if name.len() > MAX_NAME_BYTES || name_bytes(name).len() > MAX_NAME_BYTES {
            return Err(PdfError::Limit);
        }
        states.push(name.clone());
    }
    Ok(states)
}

pub(super) fn widget_on_state(
    document: &Document,
    widget: &Dictionary,
    kind: PdfFormWidgetKind,
    index: usize,
) -> Result<Vec<u8>, PdfError> {
    let states = button_states(document, widget)?;
    let current = widget
        .get_deref(b"AS", document)
        .ok()
        .and_then(|value| value.as_name().ok())
        .filter(|state| *state != b"Off");
    if let Some(state) = current
        && (states.is_empty() || states.iter().any(|name| name == state))
    {
        if state.len() > MAX_NAME_BYTES || name_bytes(state).len() > MAX_NAME_BYTES {
            return Err(PdfError::Limit);
        }
        return Ok(state.to_vec());
    }
    Ok(states.into_iter().next().unwrap_or_else(|| {
        if kind == PdfFormWidgetKind::Radio {
            index.to_string().into_bytes()
        } else {
            b"Yes".to_vec()
        }
    }))
}

pub(super) fn button_export(
    document: &Document,
    tree: &FieldTree,
    owner: ObjectId,
    index: usize,
) -> Result<Option<String>, PdfError> {
    let Some(option) = tree
        .inherited(document, owner, b"Opt")
        .and_then(|opt| opt.as_array().ok())
        .and_then(|choices| choices.get(index))
    else {
        return Ok(None);
    };
    let (_, option) = document.dereference(option)?;
    if !matches!(option, Object::String(..)) {
        return Ok(None);
    }
    text(option, MAX_VALUE_BYTES).map(Some)
}

pub(super) struct FieldData {
    pub(super) kind: PdfFormWidgetKind,
    pub(super) flags: i64,
    design_id: Option<String>,
    pub(super) name: String,
    pub(super) mapping_name: Option<String>,
    pub(super) label: String,
    pub(super) value: PdfFormValue,
    default_value: Option<PdfFormValue>,
    max_length: Option<usize>,
    options: Vec<PdfFormChoice>,
}

impl FieldData {
    fn comb_cells(&self) -> Option<usize> {
        (self.kind == PdfFormWidgetKind::Text
            && self.flags & (FLAG_MULTILINE | FLAG_PASSWORD | FLAG_FILE_SELECT | FLAG_COMB)
                == FLAG_COMB)
            .then_some(self.max_length)
            .flatten()
    }

    pub(super) fn new(
        document: &Document,
        tree: &FieldTree,
        owner: ObjectId,
    ) -> Result<Option<Self>, PdfError> {
        let Some(field_type) = tree
            .inherited(document, owner, b"FT")
            .and_then(|value| value.as_name().ok())
        else {
            return Ok(None);
        };
        let flags = tree
            .inherited(document, owner, b"Ff")
            .and_then(|value| value.as_i64().ok())
            .unwrap_or(0);
        let Some(kind) = PdfFormWidgetKind::from_type(field_type, flags) else {
            return Ok(None);
        };
        let name = tree.full_name(document, owner)?;
        // /TM belongs to this terminal field. A parent's mapping name is not inherited.
        let mapping_name = document
            .get_dictionary(owner)?
            .get_deref(b"TM", document)
            .ok()
            .map(|value| text(value, MAX_NAME_BYTES))
            .transpose()?
            .filter(|value| !value.is_empty());
        let label = tree
            .inherited(document, owner, b"TU")
            .map(|value| text(value, MAX_NAME_BYTES))
            .transpose()?
            .filter(|label| !label.is_empty())
            .unwrap_or_else(|| name.clone());
        let value = tree.inherited(document, owner, b"V");
        let mut current = value_for(document, kind, value)?;
        if kind.is_button()
            && value.is_none()
            && let Some(widgets) = tree.widgets.get(&owner)
        {
            for &widget in widgets {
                let widget = document.get_dictionary(widget)?;
                let state = widget.get_deref(b"AS", document).ok();
                let selected = value_for(document, kind, state)?;
                if matches!(selected, PdfFormValue::Button { name: Some(_) }) {
                    current = selected;
                    break;
                }
            }
        }
        let default_value = tree
            .inherited(document, owner, b"DV")
            .map(|value| value_for(document, kind, Some(value)))
            .transpose()?;
        let max_length = tree
            .inherited(document, owner, b"MaxLen")
            .and_then(|value| value.as_i64().ok())
            .and_then(|max| usize::try_from(max).ok())
            .filter(|max| *max > 0);
        let options = if matches!(kind, PdfFormWidgetKind::Dropdown | PdfFormWidgetKind::List) {
            read_choices(document, tree.inherited(document, owner, b"Opt"))?
        } else {
            Vec::new()
        };
        Ok(Some(Self {
            kind,
            flags,
            design_id: form_design::design_id(document, document.get_dictionary(owner)?),
            name,
            mapping_name,
            label,
            value: current,
            default_value,
            max_length,
            options,
        }))
    }

    fn bytes(&self) -> usize {
        self.name.len()
            + self.mapping_name.as_ref().map_or(0, String::len)
            + self.label.len()
            + self.design_id.as_ref().map_or(0, String::len)
            + self.value.text_bytes()
            + self
                .default_value
                .as_ref()
                .map_or(0, PdfFormValue::text_bytes)
            + self
                .options
                .iter()
                .map(|option| option.value.len() + option.label.len())
                .sum::<usize>()
    }
}

pub(super) fn widget_flags(document: &Document, widget: &Dictionary) -> i64 {
    widget
        .get_deref(b"F", document)
        .and_then(Object::as_i64)
        .unwrap_or(0)
}

pub(super) fn visible_widget(widget_flags: i64) -> bool {
    widget_flags & (1 | 2 | 32) == 0
}

pub(super) fn screen_bounds(
    document: &Document,
    page: ObjectId,
    widget: &Dictionary,
) -> Result<Option<([f64; 4], i32)>, PdfError> {
    let Ok(rectangle) = widget.get(b"Rect") else {
        return Ok(None);
    };
    let Ok(bounds) = page_tree::box_coordinates(document, rectangle) else {
        return Ok(None);
    };
    let frame = PageFrame::new(document, page)?;
    Ok(frame
        .screen_bounds(bounds)
        .map(|bounds| (bounds, frame.rotation())))
}

/// Read the page Widgets and their inherited terminal field values. This
/// models the parent/Widget separation used by ONLYOFFICE 17bd0351
/// core/PdfFile/PdfEditor.cpp::EditWidgets and SrcWriter/Annotation.cpp::SetV.
pub(crate) fn inspect_forms(
    document: &Document,
    pages: &[ObjectId],
) -> Result<(Vec<PdfNativeFormField>, PdfNativeFormSubmission), PdfError> {
    let catalog = document.catalog()?;
    let Some(form) = dict(document, catalog, b"AcroForm") else {
        return Ok((Vec::new(), PdfNativeFormSubmission::default()));
    };
    let right_to_left = dict(document, catalog, b"ViewerPreferences").is_some_and(|preferences| {
        preferences
            .get_deref(b"Direction", document)
            .and_then(Object::as_name)
            .is_ok_and(|direction| direction == b"R2L")
    });
    let tree = FieldTree::new(document, form)?;
    let mut output = Vec::new();
    let mut structured = BTreeMap::new();
    let mut remaining = MAX_READ_BYTES;
    let mut slots = MAX_PAGE_ANNOTATIONS;
    let mut fields = BTreeMap::<ObjectId, Option<FieldData>>::new();
    for (source_index, &page) in pages.iter().enumerate() {
        let dictionary = document.get_dictionary(page)?;
        let tabs = dictionary
            .get_deref(b"Tabs", document)
            .and_then(Object::as_name)
            .ok();
        let use_structure = tabs == Some(b"S".as_slice());
        let tab_order = match (tabs, right_to_left) {
            (Some(b"R"), false) => Some(PdfFormTabOrder::Row),
            (Some(b"R"), true) => Some(PdfFormTabOrder::RowRightToLeft),
            (Some(b"C"), false) => Some(PdfFormTabOrder::Column),
            (Some(b"C"), true) => Some(PdfFormTabOrder::ColumnRightToLeft),
            _ => None,
        };
        let Some(annotations) = array(document, dictionary, b"Annots") else {
            continue;
        };
        charge(&mut slots, annotations.len())?;
        let mut page_widgets = 0;
        for (ordinal, annotation) in annotations.iter().enumerate() {
            let Ok((Some(widget_id), Object::Dictionary(widget))) =
                document.dereference(annotation)
            else {
                continue;
            };
            let Some(&owner) = tree.widget_fields.get(&widget_id) else {
                continue;
            };
            let flags = widget_flags(document, widget);
            if !visible_widget(flags) {
                continue;
            }
            let Some((bounds, rotation)) = screen_bounds(document, page, widget)? else {
                continue;
            };
            if !fields.contains_key(&owner) {
                fields.insert(owner, FieldData::new(document, &tree, owner)?);
            }
            let Some(field) = fields[&owner].as_ref() else {
                continue;
            };
            let (on_value, export_value) = if field.kind.is_button() {
                let index = tree.widget_indices[&widget_id];
                let state = name_bytes(&widget_on_state(document, widget, field.kind, index)?);
                let export =
                    button_export(document, &tree, owner, index)?.unwrap_or_else(|| state.clone());
                (Some(state), Some(export))
            } else {
                (None, None)
            };
            charge(
                &mut remaining,
                field.bytes()
                    + on_value.as_ref().map_or(0, String::len)
                    + export_value.as_ref().map_or(0, String::len)
                    + field.options.len() * 48
                    + 128,
            )?;
            page_widgets += 1;
            if page_widgets > MAX_PAGE_WIDGETS || output.len() == MAX_WIDGETS {
                return Err(PdfError::Limit);
            }
            if use_structure {
                structured.insert(widget_id, (page, output.len()));
            }
            output.push(PdfNativeFormField {
                id: widget_name(widget_id),
                field_id: field_name(owner),
                design_id: field.design_id.clone(),
                source_index,
                ordinal,
                structure_order: None,
                tab_order,
                rotation,
                widget_rotation: widget_rotation(document, dict(document, widget, b"MK")),
                quadding: field_quadding(document, form, &tree, widget_id),
                top_index: (field.kind == PdfFormWidgetKind::List && !field.options.is_empty())
                    .then(|| list_top_index(document, &tree, widget_id, &field.options)),
                bounds,
                kind: field.kind,
                name: field.name.clone(),
                mapping_name: field.mapping_name.clone(),
                label: field.label.clone(),
                value: field.value.clone(),
                default_value: field.default_value.clone(),
                read_only: field.flags & FLAG_READ_ONLY != 0 || flags & 64 != 0,
                required: field.flags & FLAG_REQUIRED != 0,
                no_export: field.flags & FLAG_NO_EXPORT != 0,
                radios_in_unison: field.kind == PdfFormWidgetKind::Radio
                    && field.flags & FLAG_RADIOS_IN_UNISON != 0,
                do_not_scroll: field.kind == PdfFormWidgetKind::Text
                    && field.flags & FLAG_DO_NOT_SCROLL != 0,
                do_not_spell_check: field.flags & FLAG_DO_NOT_SPELL_CHECK != 0
                    && (field.kind == PdfFormWidgetKind::Text
                        || field.kind == PdfFormWidgetKind::Dropdown
                            && field.flags & FLAG_EDITABLE != 0),
                sort_options: field.flags & FLAG_SORT_OPTIONS != 0
                    && matches!(
                        field.kind,
                        PdfFormWidgetKind::Dropdown | PdfFormWidgetKind::List
                    ),
                commit_on_selection: field.flags & FLAG_COMMIT_ON_SELECTION != 0
                    && matches!(
                        field.kind,
                        PdfFormWidgetKind::Dropdown | PdfFormWidgetKind::List
                    ),
                multiline: field.flags & FLAG_MULTILINE != 0,
                password: field.flags & FLAG_PASSWORD != 0,
                comb: field.comb_cells().is_some(),
                max_length: field.max_length,
                editable: field.flags & FLAG_EDITABLE != 0,
                multi_select: field.flags & FLAG_MULTI_SELECT != 0,
                no_toggle_to_off: field.kind == PdfFormWidgetKind::Radio
                    && field.flags & FLAG_NO_TOGGLE_TO_OFF != 0,
                options: field.options.clone(),
                on_value,
                export_value,
            });
        }
    }
    if !structured.is_empty()
        && let Some(order) = super::structure_order::widget_order(document, &structured)
    {
        for (rank, slot) in order.into_iter().enumerate() {
            output[slot].structure_order = Some(rank);
        }
    }
    Ok((
        output,
        form_action::inspect(document, pages, &tree, &mut fields)?,
    ))
}

#[cfg(test)]
pub(crate) fn read_form_fields(
    document: &Document,
    pages: &[ObjectId],
) -> Result<Vec<PdfNativeFormField>, PdfError> {
    inspect_forms(document, pages).map(|(fields, _)| fields)
}

/// A hidden widget never grants ordinary editing. The only permitted write
/// for a fully hidden terminal is the typed reset value of its own field.
pub(super) fn hidden_reset_value(
    document: &Document,
    widgets: &[ObjectId],
    field: &FieldData,
) -> Option<(PdfFormValue, Vec<ObjectId>)> {
    if widgets.is_empty() || field.flags & (FLAG_READ_ONLY | FLAG_FILE_SELECT | FLAG_PASSWORD) != 0
    {
        return None;
    }
    let mut matching_buttons = Vec::new();
    for (index, &id) in widgets.iter().enumerate() {
        let widget = document.get_dictionary(id).ok()?;
        let flags = widget_flags(document, widget);
        if flags & 2 == 0 || flags & (64 | 128 | 512) != 0 {
            return None;
        }
        if let Some(PdfFormValue::Button { name: Some(name) }) = &field.default_value {
            let states = button_states(document, widget).ok()?;
            let matches_default = if states.is_empty() {
                name_bytes(&widget_on_state(document, widget, field.kind, index).ok()?) == *name
            } else {
                states.iter().any(|state| name_bytes(state) == *name)
            };
            if matches_default {
                matching_buttons.push(id);
            }
        }
    }
    if matches!(
        &field.default_value,
        Some(PdfFormValue::Button { name: Some(_) })
    ) && matching_buttons.is_empty()
    {
        return None;
    }
    let value = match &field.default_value {
        Some(default) => default.clone(),
        None => value_for(document, field.kind, None).ok()?,
    };
    editing_value(field, &value, true).ok()?;
    Some((value, matching_buttons))
}

fn editing_value(field: &FieldData, value: &PdfFormValue, reset: bool) -> Result<(), PdfError> {
    if field.flags & FLAG_READ_ONLY != 0 {
        return Err(PdfError::Invalid("PDF form field is read-only"));
    }
    let valid = match (field.kind, value) {
        (PdfFormWidgetKind::Text, PdfFormValue::Text { text }) => {
            text.len() <= MAX_VALUE_BYTES
                && field
                    .max_length
                    .is_none_or(|max| text.chars().count() <= max)
                && !text
                    .chars()
                    .any(|ch| ch.is_control() && !matches!(ch, '\r' | '\n' | '\t'))
                && (field.flags & FLAG_MULTILINE != 0 || !text.contains(['\r', '\n']))
        }
        (PdfFormWidgetKind::Checkbox | PdfFormWidgetKind::Radio, PdfFormValue::Button { name }) => {
            let disabling = field.kind == PdfFormWidgetKind::Radio
                && field.flags & FLAG_NO_TOGGLE_TO_OFF != 0
                && name.is_none()
                && matches!(field.value, PdfFormValue::Button { name: Some(_) });
            let reset_off = reset
                && field
                    .default_value
                    .as_ref()
                    .is_none_or(|value| matches!(value, PdfFormValue::Button { name: None }));
            (!disabling || reset_off)
                && name.as_ref().is_none_or(|name| {
                    !name.is_empty() && name.len() <= MAX_NAME_BYTES && name != "Off"
                })
        }
        (
            PdfFormWidgetKind::Dropdown | PdfFormWidgetKind::List,
            PdfFormValue::Choice { values },
        ) => {
            let editable =
                field.kind == PdfFormWidgetKind::Dropdown && field.flags & FLAG_EDITABLE != 0;
            let distinct = values.iter().collect::<BTreeSet<_>>();
            values.len() <= MAX_OPTIONS
                && distinct.len() == values.len()
                && (field.flags & FLAG_MULTI_SELECT != 0 || values.len() <= 1)
                && values.iter().all(|value| {
                    !value.chars().any(char::is_control)
                        && (editable || field.options.iter().any(|option| option.value == *value))
                })
                && values.iter().map(String::len).sum::<usize>() <= MAX_VALUE_BYTES
        }
        _ => false,
    };
    if valid {
        Ok(())
    } else {
        Err(PdfError::Invalid("Invalid PDF form field value"))
    }
}

struct WidgetBox {
    width: f64,
    height: f64,
    matrix: [f64; 6],
    background: Option<[f64; 3]>,
    border: Option<[f64; 3]>,
    border_width: f64,
}

fn pdf_color(values: &[Object], document: &Document) -> Option<[f64; 3]> {
    let color = |value| number(document, value).map(|value| value.clamp(0.0, 1.0));
    match values {
        [gray] => Some([color(gray)?; 3]),
        [red, green, blue] => Some([color(red)?, color(green)?, color(blue)?]),
        [cyan, magenta, yellow, black] => {
            let black = color(black)?;
            Some([
                1.0 - (color(cyan)? + black).min(1.0),
                1.0 - (color(magenta)? + black).min(1.0),
                1.0 - (color(yellow)? + black).min(1.0),
            ])
        }
        _ => None,
    }
}

fn widget_rotation(document: &Document, characteristics: Option<&Dictionary>) -> i32 {
    let degrees = characteristics
        .and_then(|mk| integer(document, mk.get(b"R").ok()?))
        .unwrap_or(0)
        .rem_euclid(360);
    match degrees {
        90 | 180 | 270 => degrees as i32,
        _ => 0,
    }
}

fn list_top_index(
    document: &Document,
    tree: &FieldTree,
    widget: ObjectId,
    options: &[PdfFormChoice],
) -> usize {
    let requested = tree
        .inherited(document, widget, b"TI")
        .and_then(|value| value.as_i64().ok())
        .and_then(|value| usize::try_from(value).ok())
        .unwrap_or(0);
    let index = options.partition_point(|option| option.native_index < requested);
    if index < options.len() { index } else { 0 }
}

fn field_quadding(
    document: &Document,
    form: &Dictionary,
    tree: &FieldTree,
    widget: ObjectId,
) -> u8 {
    match tree
        .inherited(document, widget, b"Q")
        .or_else(|| form.get_deref(b"Q", document).ok())
        .and_then(|value| value.as_i64().ok())
    {
        Some(1) => 1,
        Some(2) => 2,
        _ => 0,
    }
}

impl WidgetBox {
    fn new(document: &Document, widget: &Dictionary) -> Result<Self, PdfError> {
        let [left, bottom, right, top] =
            page_tree::box_coordinates(document, widget.get(b"Rect")?)?;
        let (w, h) = (right - left, top - bottom);
        if !w.is_finite() || !h.is_finite() || w <= 0.0 || h <= 0.0 || w.max(h) > 1e9 {
            return Err(PdfError::Invalid("Invalid PDF form appearance rectangle"));
        }
        let characteristics = dict(document, widget, b"MK");
        let rotate = widget_rotation(document, characteristics);
        let (width, height, matrix) = match rotate {
            90 => (h, w, [0.0, 1.0, -1.0, 0.0, w, 0.0]),
            180 => (w, h, [-1.0, 0.0, 0.0, -1.0, w, h]),
            270 => (h, w, [0.0, -1.0, 1.0, 0.0, 0.0, h]),
            _ => (w, h, [1.0, 0.0, 0.0, 1.0, 0.0, 0.0]),
        };
        let background = characteristics
            .and_then(|mk| array(document, mk, b"BG"))
            .and_then(|values| pdf_color(values, document));
        let border = characteristics
            .and_then(|mk| array(document, mk, b"BC"))
            .and_then(|values| pdf_color(values, document));
        let border_width = dict(document, widget, b"BS")
            .and_then(|style| number(document, style.get(b"W").ok()?))
            .or_else(|| {
                array(document, widget, b"Border")
                    .and_then(|border| number(document, border.get(2)?))
            })
            .unwrap_or(1.0)
            .clamp(0.0, width.min(height) / 2.0);
        Ok(Self {
            width,
            height,
            matrix,
            background,
            border,
            border_width,
        })
    }

    fn frame(&self, output: &mut String, fallback_button: bool) {
        let w = self.width;
        let h = self.height;
        if let Some([r, g, b]) = self.background.or(fallback_button.then_some([1.0; 3])) {
            writeln!(output, "{r:.6} {g:.6} {b:.6} rg 0 0 {w:.6} {h:.6} re f")
                .expect("writing a String cannot fail");
        }
        if let Some([r, g, b]) = self.border.or(fallback_button.then_some([0.0; 3]))
            && self.border_width > 0.0
        {
            let inset = self.border_width / 2.0;
            let width = w - self.border_width;
            let height = h - self.border_width;
            writeln!(
                output,
                "{r:.6} {g:.6} {b:.6} RG {:.6} w {inset:.6} {inset:.6} {width:.6} {height:.6} re S",
                self.border_width
            )
            .expect("writing a String cannot fail");
        }
    }

    fn form(&self, resources: Dictionary, content: String) -> Stream {
        Stream::new(
            dictionary! {
                "Type" => "XObject", "Subtype" => "Form", "FormType" => 1,
                "BBox" => vec![Object::Real(0.0), Object::Real(0.0), Object::Real(self.width), Object::Real(self.height)],
                "Matrix" => self.matrix.into_iter().map(Object::Real).collect::<Vec<_>>(),
                "Resources" => resources,
            },
            content.into_bytes(),
        )
    }
}

struct DefaultAppearance {
    alias: Vec<u8>,
    size: f64,
    color: [f64; 3],
}

fn default_appearance(
    document: &Document,
    form: &Dictionary,
    tree: &FieldTree,
    widget: ObjectId,
) -> Result<DefaultAppearance, PdfError> {
    let mut appearance = DefaultAppearance {
        alias: Vec::new(),
        size: 0.0,
        color: [0.0; 3],
    };
    let value = tree
        .inherited(document, widget, b"DA")
        .or_else(|| form.get_deref(b"DA", document).ok());
    let Some(bytes) = value.and_then(|value| value.as_str().ok()) else {
        return Ok(appearance);
    };
    if bytes.len() > 4096 {
        return Err(PdfError::Limit);
    }
    let Ok(content) = Content::decode(bytes) else {
        return Ok(appearance);
    };
    for operation in content.operations {
        if operation.operator == "Tf"
            && let [font, size] = operation.operands.as_slice()
            && let Ok(alias) = font.as_name()
            && alias.len() <= MAX_NAME_BYTES
            && let Some(size) = number(document, size)
            && size >= 0.0
        {
            appearance.alias = alias.to_vec();
            appearance.size = size;
        } else if matches!(operation.operator.as_str(), "g" | "rg" | "k")
            && let Some(color) = pdf_color(&operation.operands, document)
        {
            appearance.color = color;
        }
    }
    Ok(appearance)
}

fn resolve_font<'doc>(
    document: &'doc Document,
    resources: &'doc Dictionary,
    alias: &[u8],
) -> Option<&'doc Object> {
    dict(document, resources, b"Font")?.get(alias).ok()
}

fn native_font<'doc>(
    document: &'doc Document,
    form: &'doc Dictionary,
    tree: &FieldTree,
    widget_id: ObjectId,
    alias: &[u8],
) -> Option<&'doc Object> {
    if alias.is_empty() {
        return None;
    }
    if let Some(resources) = tree
        .inherited(document, widget_id, b"DR")
        .and_then(|value| value.as_dict().ok())
        && let Some(font) = resolve_font(document, resources, alias)
    {
        return Some(font);
    }
    if let Some(resources) = dict(document, form, b"DR")
        && let Some(font) = resolve_font(document, resources, alias)
    {
        return Some(font);
    }
    let widget = document.get_dictionary(widget_id).ok()?;
    let appearance = dict(document, widget, b"AP")?
        .get_deref(b"N", document)
        .ok()?
        .as_stream()
        .ok()?;
    resolve_font(
        document,
        dict(document, &appearance.dict, b"Resources")?,
        alias,
    )
}

pub(crate) fn encoded_lines(encoding: &Encoding<'_>, lines: &[String]) -> Option<Vec<Vec<u8>>> {
    lines
        .iter()
        .map(|line| {
            let bytes = Document::encode_text(encoding, line);
            (Document::decode_text(encoding, &bytes).ok().as_deref() == Some(line.as_str()))
                .then_some(bytes)
        })
        .collect()
}

pub(crate) fn predefined_cjk_font(lines: &[String]) -> Option<(Object, Vec<Vec<u8>>)> {
    let contains = |test: fn(char) -> bool| lines.iter().flat_map(|line| line.chars()).any(test);
    let han = |ch: char| {
        ('\u{3400}'..='\u{9fff}').contains(&ch) || ('\u{f900}'..='\u{faff}').contains(&ch)
    };
    let japanese = |ch: char| ('\u{3040}'..='\u{30ff}').contains(&ch);
    let korean = |ch: char| {
        ('\u{ac00}'..='\u{d7af}').contains(&ch) || ('\u{1100}'..='\u{11ff}').contains(&ch)
    };
    let (base, cmap, ordering, supplement) = if contains(korean) {
        ("HYSMyeongJo-Medium", "UniKS-UCS2-H", "Korea1", 2)
    } else if contains(japanese) {
        ("HeiseiMin-W3", "UniJIS-UCS2-H", "Japan1", 5)
    } else if contains(han) {
        ("STSong-Light", "UniGB-UCS2-H", "GB1", 4)
    } else {
        return None;
    };
    if !lines.iter().flat_map(|line| line.chars()).all(|ch| {
        ch.is_ascii()
            || han(ch)
            || (ordering == "Japan1" && japanese(ch))
            || (ordering == "Korea1" && korean(ch))
            || ('\u{3000}'..='\u{303f}').contains(&ch)
            || ('\u{ff00}'..='\u{ffef}').contains(&ch)
    }) {
        return None;
    }
    // These predefined Adobe CMaps have a standard PDF font mapping. Existing
    // embedded font resources are preferred when they can represent the text.
    let descriptor = dictionary! {
        "Type" => "FontDescriptor", "FontName" => base, "Flags" => 6,
        "FontBBox" => vec![Object::Integer(-100), Object::Integer(-250), Object::Integer(1100), Object::Integer(1000)],
        "ItalicAngle" => 0, "Ascent" => 880, "Descent" => -120, "CapHeight" => 880, "StemV" => 80,
    };
    let descendant = dictionary! {
        "Type" => "Font", "Subtype" => "CIDFontType0", "BaseFont" => base, "DW" => 1000,
        "CIDSystemInfo" => dictionary! { "Registry" => Object::string_literal("Adobe"), "Ordering" => Object::string_literal(ordering), "Supplement" => supplement },
        "FontDescriptor" => descriptor,
    };
    let font = dictionary! { "Type" => "Font", "Subtype" => "Type0", "BaseFont" => base, "Encoding" => cmap,
    "DescendantFonts" => vec![Object::Dictionary(descendant)] };
    let encoded = lines
        .iter()
        .map(|line| line.encode_utf16().flat_map(u16::to_be_bytes).collect())
        .collect();
    Some((font.into(), encoded))
}

fn appearance_font(
    document: &Document,
    form: &Dictionary,
    tree: &FieldTree,
    widget: ObjectId,
    alias: &[u8],
    lines: &[String],
    budget: &mut usize,
) -> Result<(Object, Vec<Vec<u8>>), PdfError> {
    if let Some(font) = native_font(document, form, tree, widget, alias)
        && let Ok((_, Object::Dictionary(dictionary))) = document.dereference(font)
        && let Ok(encoding) = dictionary.get_font_encoding_with_limit(document, 1024 * 1024)
        && let Some(encoded) = encoded_lines(&encoding, lines)
    {
        link_write::charge_inline(font, budget, 0)?;
        return Ok((font.clone(), encoded));
    }
    let win_ansi = Encoding::SimpleEncoding(b"WinAnsiEncoding");
    if let Some(encoded) = encoded_lines(&win_ansi, lines) {
        return Ok((dictionary! { "Type" => "Font", "Subtype" => "Type1", "BaseFont" => "Helvetica", "Encoding" => "WinAnsiEncoding" }.into(), encoded));
    }
    predefined_cjk_font(lines).ok_or(PdfError::Invalid(
        "PDF form value cannot be represented in an available appearance font",
    ))
}

pub(crate) fn approximate_width(text: &str) -> f64 {
    text.chars()
        .map(|ch| match ch {
            'i' | 'l' | 'I' | '!' | ' ' => 0.28,
            'W' | 'M' | 'm' | 'w' => 0.9,
            ch if ch.is_ascii() || (ch as u32) < 0x300 => 0.56,
            _ => 1.0,
        })
        .sum()
}

fn append_text(output: &mut String, bytes: &[u8], position: [f64; 2], size: f64, color: [f64; 3]) {
    let [x, y] = position;
    let [r, g, b] = color;
    write!(
        output,
        "BT /OF0 {size:.6} Tf {r:.6} {g:.6} {b:.6} rg 1 0 0 1 {x:.6} {y:.6} Tm <"
    )
    .expect("writing a String cannot fail");
    for byte in bytes {
        write!(output, "{byte:02X}").expect("writing a String cannot fail");
    }
    output.push_str("> Tj ET\n");
}

fn wrapped_lines(text: &str, width: f64, size: f64) -> Vec<String> {
    let mut lines = Vec::new();
    let normalized = text.replace("\r\n", "\n").replace('\r', "\n");
    for paragraph in normalized.split('\n') {
        let mut line = String::new();
        let mut measured = 0.0;
        for ch in paragraph.chars() {
            let units = approximate_width(ch.encode_utf8(&mut [0u8; 4]));
            if !line.is_empty() && (measured + units) * size > width {
                lines.push(std::mem::take(&mut line));
                measured = 0.0;
            }
            line.push(ch);
            measured += units;
        }
        lines.push(line);
    }
    lines
}

fn text_appearance(
    document: &Document,
    form: &Dictionary,
    tree: &FieldTree,
    widget_id: ObjectId,
    field: &FieldData,
    value: &PdfFormValue,
    copy_budget: &mut usize,
) -> Result<Stream, PdfError> {
    let widget = document.get_dictionary(widget_id)?;
    let geometry = WidgetBox::new(document, widget)?;
    let da = default_appearance(document, form, tree, widget_id)?;
    let padding = (geometry.border_width + 1.0).min(geometry.width.min(geometry.height) / 4.0);
    let width = geometry.width - 2.0 * padding;
    let height = geometry.height - 2.0 * padding;
    let multiline = field.kind == PdfFormWidgetKind::Text && field.flags & FLAG_MULTILINE != 0;
    let comb_cells = field.comb_cells();
    let list = field.kind == PdfFormWidgetKind::List;
    let mut selected = BTreeSet::new();
    let first_option = list_top_index(document, tree, widget_id, &field.options);
    let mut lines = match value {
        PdfFormValue::Text { text } => {
            let display = if field.flags & FLAG_PASSWORD != 0 {
                "•".repeat(text.chars().count())
            } else {
                text.clone()
            };
            vec![display]
        }
        PdfFormValue::Choice { values } if list => {
            selected.extend(values.iter().map(String::as_str));
            field
                .options
                .iter()
                .skip(first_option)
                .map(|option| option.label.clone())
                .collect()
        }
        PdfFormValue::Choice { values } => vec![
            values
                .first()
                .map(|value| {
                    field
                        .options
                        .iter()
                        .find(|option| option.value == *value)
                        .map_or_else(|| value.clone(), |option| option.label.clone())
                })
                .unwrap_or_default(),
        ],
        _ => return Err(PdfError::Invalid("Invalid text widget appearance value")),
    };
    if comb_cells.is_some() {
        lines = lines[0].chars().map(|ch| ch.to_string()).collect();
    }
    let max_line = lines
        .iter()
        .map(|line| approximate_width(line))
        .fold(1.0, f64::max);
    let size = if da.size > 0.0 {
        da.size.min(4096.0)
    } else if multiline || list {
        (height * 0.65).min(12.0).max(0.01)
    } else {
        let columns = comb_cells.unwrap_or(1) as f64;
        (height * 0.8)
            .min(width / columns / max_line)
            .min(72.0)
            .max(0.01)
    };
    if multiline {
        lines = wrapped_lines(&lines[0], width, size);
    }
    if field.kind == PdfFormWidgetKind::Text
        && field.flags & FLAG_DO_NOT_SCROLL != 0
        && comb_cells.is_none()
        && (lines
            .iter()
            .any(|line| approximate_width(line) * size > width + 1e-6)
            || size * (1.0 + 1.2 * lines.len().saturating_sub(1) as f64) > height + 1e-6)
    {
        return Err(PdfError::Invalid(
            "Text exceeds non-scrolling PDF field bounds",
        ));
    }
    let (font, encoded) = appearance_font(
        document,
        form,
        tree,
        widget_id,
        &da.alias,
        &lines,
        copy_budget,
    )?;
    let mut output = String::from("q\n");
    geometry.frame(&mut output, false);
    writeln!(
        &mut output,
        "{padding:.6} {padding:.6} {width:.6} {height:.6} re W n"
    )
    .expect("writing a String cannot fail");
    let alignment = field_quadding(document, form, tree, widget_id);
    let spare_cells = comb_cells.unwrap_or(0).saturating_sub(lines.len());
    let first_cell = match alignment {
        1 => spare_cells / 2,
        2 => spare_cells,
        _ => 0,
    };
    let advance = size * 1.2;
    for (index, (line, bytes)) in lines.iter().zip(encoded).enumerate() {
        let measured = approximate_width(line) * size;
        let (x, y) = if let Some(cells) = comb_cells {
            let cell = width / cells as f64;
            (
                padding + cell * (first_cell + index) as f64 + (cell - measured) / 2.0,
                padding + (height - size) / 2.0 + size * 0.18,
            )
        } else {
            let x = match alignment {
                1 => padding + (width - measured) / 2.0,
                2 => padding + width - measured,
                _ => padding,
            };
            let y = if multiline || list {
                geometry.height - padding - size - index as f64 * advance
            } else {
                padding + (height - size) / 2.0 + size * 0.18
            };
            (x, y)
        };
        if y + size < padding {
            break;
        }
        let highlighted = list
            && field
                .options
                .get(first_option + index)
                .is_some_and(|option| selected.contains(option.value.as_str()));
        if highlighted {
            writeln!(
                &mut output,
                "0.15 0.35 0.65 rg {padding:.6} {:.6} {width:.6} {advance:.6} re f",
                y - size * 0.2
            )
            .expect("writing a String cannot fail");
        }
        append_text(
            &mut output,
            &bytes,
            [x, y],
            size,
            if highlighted { [1.0; 3] } else { da.color },
        );
    }
    output.push_str("Q\n");
    Ok(geometry.form(
        dictionary! { "Font" => dictionary! { "OF0" => font } },
        output,
    ))
}

fn button_appearance(
    document: &Document,
    widget: &Dictionary,
    kind: PdfFormWidgetKind,
    selected: bool,
) -> Result<Stream, PdfError> {
    let geometry = WidgetBox::new(document, widget)?;
    let mut output = String::from("q\n");
    geometry.frame(&mut output, true);
    let (w, h) = (geometry.width, geometry.height);
    if kind == PdfFormWidgetKind::Radio {
        let r = w.min(h) * 0.35;
        let x = w / 2.0;
        let y = h / 2.0;
        let circle = |output: &mut String, radius: f64| {
            let k = radius * 0.55228475;
            write!(
                output,
                "{:.6} {y:.6} m {:.6} {:.6} {:.6} {:.6} {x:.6} {:.6} c\n",
                x + radius,
                x + radius,
                y + k,
                x + k,
                y + radius,
                y + radius
            )
            .expect("writing a String cannot fail");
            write!(
                output,
                "{:.6} {:.6} {:.6} {:.6} {:.6} {y:.6} c {:.6} {:.6} {:.6} {:.6} {x:.6} {:.6} c\n",
                x - k,
                y + radius,
                x - radius,
                y + k,
                x - radius,
                x - radius,
                y - k,
                x - k,
                y - radius,
                y - radius
            )
            .expect("writing a String cannot fail");
            writeln!(
                output,
                "{:.6} {:.6} {:.6} {:.6} {:.6} {y:.6} c h",
                x + k,
                y - radius,
                x + radius,
                y - k,
                x + radius
            )
            .expect("writing a String cannot fail");
        };
        output.push_str("0 0 0 RG 0 0 0 rg\n");
        writeln!(&mut output, "{:.6} w", r * 0.16).expect("writing a String cannot fail");
        circle(&mut output, r);
        output.push_str("S\n");
        if selected {
            circle(&mut output, r * 0.55);
            output.push_str("f\n");
        }
    } else if selected {
        writeln!(
            &mut output,
            "0 0 0 RG 1 J 1 j {:.6} w {:.6} {:.6} m {:.6} {:.6} l {:.6} {:.6} l S",
            w.min(h) * 0.12,
            w * 0.22,
            h * 0.50,
            w * 0.42,
            h * 0.27,
            w * 0.78,
            h * 0.73
        )
        .expect("writing a String cannot fail");
    }
    output.push_str("Q\n");
    Ok(geometry.form(Dictionary::new(), output))
}

struct FormChanges {
    objects: BTreeMap<ObjectId, Object>,
    max_id: u32,
    copy_bytes: usize,
    ap_bytes: usize,
}

fn copy_dictionary(source: &Dictionary, remaining: &mut usize) -> Result<Dictionary, PdfError> {
    let mut copy = Dictionary::new();
    for (key, value) in source.iter() {
        charge(
            remaining,
            key.len().saturating_add(std::mem::size_of::<Vec<u8>>() * 2),
        )?;
        link_write::charge_inline(value, remaining, 0)?;
        copy.set(key.clone(), value.clone());
    }
    Ok(copy)
}

impl FormChanges {
    fn new(document: &Document) -> Self {
        Self {
            objects: BTreeMap::new(),
            max_id: document.max_id,
            copy_bytes: MAX_COPY_BYTES,
            ap_bytes: MAX_AP_BYTES,
        }
    }

    fn dictionary<'a>(
        &'a mut self,
        document: &Document,
        id: ObjectId,
    ) -> Result<&'a mut Dictionary, PdfError> {
        let entry = self.objects.entry(id);
        let entry = match entry {
            std::collections::btree_map::Entry::Occupied(entry) => entry.into_mut(),
            std::collections::btree_map::Entry::Vacant(entry) => entry.insert(Object::Dictionary(
                copy_dictionary(document.get_dictionary(id)?, &mut self.copy_bytes)?,
            )),
        };
        Ok(entry.as_dict_mut()?)
    }

    fn appearance(&mut self, stream: Stream) -> Result<ObjectId, PdfError> {
        charge(&mut self.ap_bytes, stream.content.len())?;
        self.max_id = self.max_id.checked_add(1).ok_or(PdfError::Limit)?;
        let id = (self.max_id, 0);
        self.objects.insert(id, Object::Stream(stream));
        Ok(id)
    }

    fn commit(self, document: &mut Document) {
        document.max_id = self.max_id;
        document.objects.extend(self.objects);
    }
}

fn normal_appearance(document: &Document, widget: &Dictionary, state: &[u8]) -> bool {
    dict(document, widget, b"AP")
        .and_then(|ap| dict(document, ap, b"N"))
        .and_then(|normal| normal.get_deref(state, document).ok())
        .is_some_and(|value| value.as_stream().is_ok())
}

fn set_button_appearance(
    document: &Document,
    widget_id: ObjectId,
    kind: PdfFormWidgetKind,
    on: &[u8],
    enabled: bool,
    changes: &mut FormChanges,
) -> Result<(), PdfError> {
    let widget = document.get_dictionary(widget_id)?;
    let missing_off = !normal_appearance(document, widget, b"Off");
    let missing_on = !normal_appearance(document, widget, on);
    if (missing_off || missing_on) && WidgetBox::new(document, widget).is_ok() {
        let original_ap = dict(document, widget, b"AP");
        let mut ap = original_ap
            .map(|source| copy_dictionary(source, &mut changes.copy_bytes))
            .transpose()?
            .unwrap_or_default();
        let mut normal = original_ap
            .and_then(|ap| dict(document, ap, b"N"))
            .map(|source| copy_dictionary(source, &mut changes.copy_bytes))
            .transpose()?
            .unwrap_or_default();
        if missing_off {
            let appearance = button_appearance(document, widget, kind, false)?;
            normal.set("Off", changes.appearance(appearance)?);
        }
        if missing_on {
            let appearance = button_appearance(document, widget, kind, true)?;
            normal.set(on.to_vec(), changes.appearance(appearance)?);
        }
        ap.set("N", normal);
        changes.dictionary(document, widget_id)?.set("AP", ap);
    }
    let state = if enabled { on } else { b"Off" };
    changes
        .dictionary(document, widget_id)?
        .set("AS", Object::Name(state.to_vec()));
    Ok(())
}

fn set_text_appearance(
    document: &Document,
    form: &Dictionary,
    tree: &FieldTree,
    widget_id: ObjectId,
    field: &FieldData,
    value: &PdfFormValue,
    changes: &mut FormChanges,
) -> Result<(), PdfError> {
    let widget = document.get_dictionary(widget_id)?;
    if WidgetBox::new(document, widget).is_err() {
        // A hidden or degenerate Widget still shares the terminal V but has
        // no visible rectangle where an updated appearance could be drawn.
        return Ok(());
    }
    let appearance = text_appearance(
        document,
        form,
        tree,
        widget_id,
        field,
        value,
        &mut changes.copy_bytes,
    )?;
    let id = changes.appearance(appearance)?;
    let mut ap = dict(document, widget, b"AP")
        .map(|source| copy_dictionary(source, &mut changes.copy_bytes))
        .transpose()?
        .unwrap_or_default();
    ap.set("N", id);
    let widget = changes.dictionary(document, widget_id)?;
    widget.set("AP", ap);
    widget.remove(b"AS");
    Ok(())
}

fn choice_value(field: &FieldData, values: &[String]) -> (Option<Object>, Vec<usize>) {
    let mut selected = BTreeSet::new();
    for value in values {
        if let Some(index) = field
            .options
            .iter()
            .position(|option| option.value == *value)
        {
            selected.insert(index);
        }
    }
    let selected: Vec<_> = selected
        .into_iter()
        .map(|index| &field.options[index])
        .collect();
    let value = if values.is_empty() {
        None
    } else if field.flags & FLAG_MULTI_SELECT != 0 {
        Some(Object::Array(
            selected
                .iter()
                .map(|option| lopdf::text_string(&option.value))
                .collect(),
        ))
    } else {
        Some(lopdf::text_string(&values[0]))
    };
    (
        value,
        selected.iter().map(|option| option.native_index).collect(),
    )
}

fn replace_field_value(dict: &mut Dictionary, value: Option<&Object>, indices: Option<&[usize]>) {
    if let Some(value) = value {
        dict.set("V", value.clone());
    } else {
        dict.remove(b"V");
    }
    if let Some(indices) = indices {
        if indices.is_empty() {
            dict.remove(b"I");
        } else {
            dict.set(
                "I",
                indices
                    .iter()
                    .map(|&index| Object::Integer(index as i64))
                    .collect::<Vec<_>>(),
            );
        }
    }
}

fn update_field(
    document: &Document,
    form: &Dictionary,
    tree: &FieldTree,
    owner: ObjectId,
    widgets: &[ObjectId],
    field: &FieldData,
    value: &PdfFormValue,
    reset: bool,
    changes: &mut FormChanges,
) -> Result<(), PdfError> {
    editing_value(field, value, reset)?;
    let mut indices = None;
    let native_value = match value {
        PdfFormValue::Text { text } => {
            for &widget in widgets {
                set_text_appearance(document, form, tree, widget, field, value, changes)?;
            }
            changes.dictionary(document, owner)?.remove(b"RV");
            Some(lopdf::text_string(text))
        }
        PdfFormValue::Choice { values } => {
            for &widget in widgets {
                set_text_appearance(document, form, tree, widget, field, value, changes)?;
            }
            let (value, selected) = choice_value(field, values);
            indices = Some(selected);
            value.or_else(|| {
                // An inherited value must be overridden even when clearing an
                // individual child field of a malformed hierarchy.
                let parent = tree.parents[&owner]?;
                tree.inherited(document, parent, b"V")
                    .map(|_| Object::Array(Vec::new()))
            })
        }
        PdfFormValue::Button { name } => {
            let mut states = Vec::with_capacity(widgets.len());
            let mut matches = Vec::new();
            for &widget_id in widgets {
                let widget = document.get_dictionary(widget_id)?;
                let index = tree.widget_indices[&widget_id];
                let mut state = widget_on_state(document, widget, field.kind, index)?;
                if let Some(name) = name
                    && let Some(candidate) = button_states(document, widget)?
                        .into_iter()
                        .find(|candidate| name_bytes(candidate) == *name)
                {
                    state = candidate;
                }
                if name
                    .as_ref()
                    .is_some_and(|name| name_bytes(&state) == *name)
                {
                    matches.push(states.len());
                }
                let selected = widget
                    .get_deref(b"AS", document)
                    .ok()
                    .and_then(|value| value.as_name().ok())
                    == Some(state.as_slice());
                states.push((widget_id, state, selected));
            }
            if name.is_some() && matches.is_empty() {
                return Err(PdfError::Invalid("Unknown PDF button export state"));
            }
            let same_state_all =
                field.kind != PdfFormWidgetKind::Radio || field.flags & FLAG_RADIOS_IN_UNISON != 0;
            let selected = matches
                .iter()
                .copied()
                .find(|index| states[*index].2)
                .or_else(|| matches.first().copied());
            for (index, (widget, state, _)) in states.iter().enumerate() {
                let enabled = if same_state_all {
                    matches.binary_search(&index).is_ok()
                } else {
                    Some(index) == selected
                };
                set_button_appearance(document, *widget, field.kind, state, enabled, changes)?;
            }
            Some(Object::Name(
                selected
                    .map(|index| states[index].1.clone())
                    .unwrap_or_else(|| b"Off".to_vec()),
            ))
        }
    };
    replace_field_value(
        changes.dictionary(document, owner)?,
        native_value.as_ref(),
        indices.as_deref(),
    );
    // Some malformed producers duplicate terminal V on the individual Widget.
    // Keep these copies synchronized as well, without touching unrelated fields.
    for &widget in widgets {
        if widget != owner && document.get_dictionary(widget)?.has(b"V") {
            replace_field_value(
                changes.dictionary(document, widget)?,
                native_value.as_ref(),
                indices.as_deref(),
            );
            if field.kind == PdfFormWidgetKind::Text {
                changes.dictionary(document, widget)?.remove(b"RV");
            }
        }
    }
    Ok(())
}

struct WidgetMembership {
    retained: BTreeMap<ObjectId, ObjectId>,
    removed: BTreeSet<ObjectId>,
}

impl WidgetMembership {
    fn new(document: &Document, tree: &FieldTree, page_ids: &[ObjectId]) -> Result<Self, PdfError> {
        let page_ids: BTreeSet<_> = page_ids.iter().copied().collect();
        let mut membership = Self {
            retained: BTreeMap::new(),
            removed: BTreeSet::new(),
        };
        let mut slots = MAX_PAGE_ANNOTATIONS;
        for (&id, object) in &document.objects {
            let Ok(page) = object.as_dict() else {
                continue;
            };
            if page
                .get_deref(b"Type", document)
                .and_then(Object::as_name)
                .ok()
                != Some(b"Page".as_slice())
            {
                continue;
            }
            let Some(annotations) = array(document, page, b"Annots") else {
                continue;
            };
            charge(&mut slots, annotations.len())?;
            for annotation in annotations {
                let Some(widget) = reference(document, annotation) else {
                    continue;
                };
                if !tree.widget_fields.contains_key(&widget) {
                    continue;
                }
                if page_ids.contains(&id) {
                    membership.retained.entry(widget).or_insert(id);
                } else {
                    membership.removed.insert(widget);
                }
            }
        }
        for &widget in tree.widget_fields.keys() {
            let dictionary = document.get_dictionary(widget)?;
            if let Ok(value) = dictionary.get(b"P")
                && let Some(page) = reference(document, value)
                && !page_ids.contains(&page)
                && document
                    .get_dictionary(page)
                    .is_ok_and(|dict| dict.has_type(b"Page"))
            {
                membership.removed.insert(widget);
            }
        }
        membership
            .removed
            .retain(|widget| !membership.retained.contains_key(widget));
        Ok(membership)
    }

    fn editable(&self, document: &Document, widgets: &[ObjectId]) -> bool {
        widgets.iter().any(|widget| {
            let Some(&page) = self.retained.get(widget) else {
                return false;
            };
            document.get_dictionary(*widget).is_ok_and(|dict| {
                let flags = widget_flags(document, dict);
                visible_widget(flags)
                    && flags & 64 == 0
                    && screen_bounds(document, page, dict).ok().flatten().is_some()
            })
        })
    }
}

fn filtered_array(
    document: &Document,
    owner: &Dictionary,
    key: &[u8],
    removed: &BTreeSet<ObjectId>,
    budget: &mut usize,
) -> Result<Option<Vec<Object>>, PdfError> {
    let Some(values) = array(document, owner, key) else {
        return Ok(None);
    };
    if values.len() > MAX_FIELD_NODES {
        return Err(PdfError::Limit);
    }
    if !values
        .iter()
        .any(|value| reference(document, value).is_some_and(|id| removed.contains(&id)))
    {
        return Ok(None);
    }
    let mut output = Vec::new();
    for value in values {
        if reference(document, value).is_some_and(|id| removed.contains(&id)) {
            continue;
        }
        link_write::charge_inline(value, budget, 0)?;
        output.push(value.clone());
    }
    Ok(Some(output))
}

fn retain_button_widgets(
    document: &Document,
    tree: &FieldTree,
    changes: &mut FormChanges,
    retained: impl Fn(&ObjectId) -> bool,
) -> Result<(), PdfError> {
    for (&owner, widgets) in &tree.widgets {
        if !retained(&owner) || widgets.iter().all(&retained) {
            continue;
        }
        let Some(field) = FieldData::new(document, tree, owner)? else {
            continue;
        };
        if !field.kind.is_button() {
            continue;
        }
        let mut retained_states = BTreeSet::new();
        let survivors: Vec<_> = widgets.iter().filter(|id| retained(id)).copied().collect();
        if let Some(Object::Array(options)) = tree.inherited(document, owner, b"Opt") {
            let mut kept = Vec::new();
            for id in &survivors {
                let Some(option) = options.get(tree.widget_indices[id]) else {
                    break;
                };
                link_write::charge_inline(option, &mut changes.copy_bytes, 0)?;
                kept.push(option.clone());
            }
            changes.dictionary(document, owner)?.set("Opt", kept);
        }
        for &widget_id in &survivors {
            let widget = document.get_dictionary(widget_id)?;
            let states = button_states(document, widget)?;
            if states.is_empty() {
                retained_states.insert(name_bytes(&widget_on_state(
                    document,
                    widget,
                    field.kind,
                    tree.widget_indices[&widget_id],
                )?));
            } else {
                retained_states.extend(states.iter().map(|state| name_bytes(state)));
            }
        }
        let staged_value = changes
            .objects
            .get(&owner)
            .and_then(|value| value.as_dict().ok())
            .and_then(|dictionary| dictionary.get(b"V").ok())
            .map(|value| value_for(document, field.kind, Some(value)))
            .transpose()?;
        let value = staged_value.as_ref().unwrap_or(&field.value);
        if matches!(value, PdfFormValue::Button { name: Some(name) } if !retained_states.contains(name))
        {
            changes.dictionary(document, owner)?.set("V", "Off");
            for &widget in &survivors {
                changes.dictionary(document, widget)?.set("AS", "Off");
            }
        }
        if matches!(&field.default_value, Some(PdfFormValue::Button { name: Some(name) }) if !retained_states.contains(name))
        {
            changes.dictionary(document, owner)?.set("DV", "Off");
        }
    }
    Ok(())
}

/// Prepare the button dictionaries used by a page copy without mutating the source fields.
pub(crate) fn copied_button_fields(
    document: &Document,
    fields: &BTreeSet<ObjectId>,
    remaining: &mut usize,
) -> Result<BTreeMap<ObjectId, Object>, PdfError> {
    if fields.is_empty() {
        return Ok(BTreeMap::new());
    }
    let form = document
        .catalog()?
        .get_deref(b"AcroForm", document)?
        .as_dict()?;
    let tree = FieldTree::new(document, form)?;
    let mut changes = FormChanges::new(document);
    let budget = changes.copy_bytes.min(*remaining);
    changes.copy_bytes = budget;
    retain_button_widgets(document, &tree, &mut changes, |id| fields.contains(id))?;
    charge(remaining, budget - changes.copy_bytes)?;
    Ok(changes.objects)
}

fn remove_widgets(
    document: &Document,
    form: &Dictionary,
    tree: &FieldTree,
    membership: &WidgetMembership,
    changes: &mut FormChanges,
) -> Result<(), PdfError> {
    if !membership.removed.is_empty() {
        let mut removed = membership.removed.clone();
        // Empty ancestors left after deleting all their Widgets no longer
        // belong in the AcroForm tree. Keep non-widget field siblings intact.
        for _ in 0..MAX_FIELD_DEPTH {
            let candidates: BTreeSet<_> = removed
                .iter()
                .filter_map(|id| tree.parents.get(id).copied().flatten())
                .filter(|id| !removed.contains(id))
                .collect();
            let mut changed = false;
            for parent in candidates {
                let field = document.get_dictionary(parent)?;
                if let Some(children) = array(document, field, b"Kids")
                    && !children.is_empty()
                    && children.iter().all(|child| {
                        reference(document, child).is_some_and(|id| removed.contains(&id))
                    })
                {
                    changed |= removed.insert(parent);
                }
            }
            if !changed {
                break;
            }
        }
        for &id in &removed {
            if membership.removed.contains(&id) {
                changes.dictionary(document, id)?.remove(b"P");
            }
        }
        let parents: BTreeSet<_> = removed
            .iter()
            .filter_map(|id| tree.parents.get(id).copied().flatten())
            .filter(|id| !removed.contains(id))
            .collect();
        for id in parents {
            if let Some(children) = filtered_array(
                document,
                document.get_dictionary(id)?,
                b"Kids",
                &removed,
                &mut changes.copy_bytes,
            )? {
                changes.dictionary(document, id)?.set("Kids", children);
            }
        }
        retain_button_widgets(document, tree, changes, |id| !removed.contains(id))?;
        let roots = filtered_array(document, form, b"Fields", &removed, &mut changes.copy_bytes)?;
        let calculation_order =
            filtered_array(document, form, b"CO", &removed, &mut changes.copy_bytes)?;
        if roots.is_some() || calculation_order.is_some() {
            let catalog_id = reference(document, document.trailer.get(b"Root")?)
                .ok_or(PdfError::Invalid("Missing PDF catalog identity"))?;
            let form_value = document.get_dictionary(catalog_id)?.get(b"AcroForm")?;
            let form = if let Some(id) = reference(document, form_value) {
                changes.dictionary(document, id)?
            } else {
                changes
                    .dictionary(document, catalog_id)?
                    .get_mut(b"AcroForm")?
                    .as_dict_mut()?
            };
            if let Some(roots) = roots {
                form.set("Fields", roots);
            }
            if let Some(order) = calculation_order {
                form.set("CO", order);
            }
        }
    }
    for (&widget, &page) in &membership.retained {
        let dictionary = document.get_dictionary(widget)?;
        if dictionary
            .get(b"P")
            .ok()
            .and_then(|value| reference(document, value))
            .is_some_and(|old| old != page)
        {
            changes.dictionary(document, widget)?.set("P", page);
        }
    }
    Ok(())
}

/// Update original terminal values and every surviving widget appearance.
/// ONLYOFFICE 17bd0351 SrcWriter/Annotation.cpp::CCheckBoxWidget::SetV/SetAP,
/// CTextWidget::SetV and CChoiceWidget::SetV/SetI operate on the value owner
/// and distinct Widget appearance state, which is retained here as well.
pub(crate) fn write_forms(
    document: &mut Document,
    page_ids: &[ObjectId],
    plans: &[PdfPageSpec],
) -> Result<(), PdfError> {
    if page_ids.len() != plans.len() {
        return Err(PdfError::Invalid("PDF form plan does not match page count"));
    }
    let mut edits = BTreeMap::<&str, (&PdfFormValue, bool)>::new();
    let mut bytes = MAX_EDIT_BYTES;
    for plan in plans {
        for edit in &plan.form_values {
            if edit.field_id.len() > MAX_NAME_BYTES || edit.field_id.is_empty() {
                return Err(PdfError::Invalid("Invalid PDF form field identifier"));
            }
            if let Some((previous, reset)) = edits.get(edit.field_id.as_str()) {
                if *previous != &edit.value || *reset != edit.reset {
                    return Err(PdfError::Invalid("Conflicting PDF form field values"));
                }
                continue;
            }
            if edits.len() >= MAX_EDITS {
                return Err(PdfError::Limit);
            }
            charge(
                &mut bytes,
                edit.field_id.len().saturating_add(edit.value.text_bytes()),
            )?;
            edits.insert(&edit.field_id, (&edit.value, edit.reset));
        }
    }
    let Some(form) = dict(document, document.catalog()?, b"AcroForm") else {
        return if edits.is_empty() {
            Ok(())
        } else {
            Err(PdfError::Invalid("PDF does not contain an AcroForm"))
        };
    };
    let tree = FieldTree::new(document, form)?;
    let membership = WidgetMembership::new(document, &tree, page_ids)?;
    let mut changes = FormChanges::new(document);
    let fields: BTreeMap<_, _> = tree
        .widgets
        .keys()
        .copied()
        .map(|id| (field_name(id), id))
        .collect();
    let mut hidden_pages = BTreeMap::new();
    for (id, (value, reset)) in edits {
        let owner = *fields
            .get(id)
            .ok_or(PdfError::Invalid("Unknown PDF form field identifier"))?;
        let field = FieldData::new(document, &tree, owner)?
            .ok_or(PdfError::Invalid("Unsupported PDF form field type"))?;
        let widgets = &tree.widgets[&owner];
        if !membership.editable(document, widgets) {
            let owners: BTreeSet<_> = widgets
                .iter()
                .filter_map(|id| membership.retained.get(id).copied())
                .collect();
            let allowed_reset = reset
                && !owners.is_empty()
                && hidden_reset_value(document, widgets, &field).is_some_and(
                    |(default, buttons)| {
                        &default == value
                            && (buttons.is_empty()
                                || buttons
                                    .iter()
                                    .any(|id| membership.retained.contains_key(id)))
                    },
                );
            if !allowed_reset {
                return Err(PdfError::Invalid(
                    "PDF form field is not editable on a retained page",
                ));
            }
            hidden_pages.insert(id, owners);
        }
        let surviving: Vec<_> = widgets
            .iter()
            .copied()
            .filter(|widget| !membership.removed.contains(widget))
            .collect();
        update_field(
            document,
            form,
            &tree,
            owner,
            &surviving,
            &field,
            value,
            reset,
            &mut changes,
        )?;
    }
    if !hidden_pages.is_empty() {
        for (page, plan) in page_ids.iter().zip(plans) {
            for edit in &plan.form_values {
                if hidden_pages
                    .get(edit.field_id.as_str())
                    .is_some_and(|owners| !owners.contains(page))
                {
                    return Err(PdfError::Invalid(
                        "Hidden PDF field reset belongs to a different page",
                    ));
                }
            }
        }
    }
    remove_widgets(document, form, &tree, &membership, &mut changes)?;
    changes.commit(document);
    Ok(())
}

#[cfg(test)]
mod tests {
    use lopdf::{self, Document, Object, ObjectId, Stream, dictionary};

    use super::{
        PdfFormTabOrder, PdfFormValue, PdfFormValueSpec, PdfFormWidgetKind, read_form_fields,
        write_forms,
    };
    use crate::document::page_tree::{self, PdfError, PdfPageSpec};

    const WORKING_BYTES: usize = 16 * 1024 * 1024;
    const OUTPUT_BYTES: usize = 512 * 1024;

    #[test]
    fn reports_spatial_tabs_and_direction_without_reordering_the_widgets() {
        let Fixture { mut doc, pages, .. } = fixture();
        let row = doc.add_object(Object::Name(b"R".to_vec()));
        doc.get_dictionary_mut(pages[0])
            .expect("first page")
            .set("Tabs", row);
        doc.get_dictionary_mut(pages[1])
            .expect("second page")
            .set("Tabs", "C");
        let fields = read_form_fields(&doc, &pages).expect("default reading direction");
        assert_eq!(fields[0].tab_order, Some(PdfFormTabOrder::Row));
        assert_eq!(fields[4].tab_order, Some(PdfFormTabOrder::Column));

        let direction = doc.add_object(Object::Name(b"R2L".to_vec()));
        let preferences = doc.add_object(dictionary! { "Direction" => direction });
        doc.catalog_mut()
            .expect("catalog")
            .set("ViewerPreferences", preferences);
        let rtl = read_form_fields(&doc, &pages).expect("indirect viewer preferences");
        assert_eq!(rtl[0].tab_order, Some(PdfFormTabOrder::RowRightToLeft));
        assert_eq!(rtl[4].tab_order, Some(PdfFormTabOrder::ColumnRightToLeft));
        assert_eq!(
            serde_json::to_value(&rtl[4]).expect("wire field")["tabOrder"],
            "column-right-to-left"
        );
        assert!(
            rtl.iter()
                .zip(fields)
                .all(|(right, left)| right.id == left.id && right.ordinal == left.ordinal),
            "reading direction must not reorder the annotation array"
        );
    }

    fn rect(values: [i32; 4]) -> Vec<Object> {
        values.into_iter().map(Object::from).collect()
    }

    struct Fixture {
        doc: Document,
        pages: [ObjectId; 2],
        text_owner: ObjectId,
        text_widgets: [ObjectId; 2],
        check: ObjectId,
        radio: ObjectId,
        radio_widgets: [ObjectId; 2],
        radio_ap: ObjectId,
        dropdown: ObjectId,
        readonly: ObjectId,
    }

    fn fixture() -> Fixture {
        let mut doc = Document::with_version("1.7");
        let root = doc.new_object_id();
        let first = doc.new_object_id();
        let second = doc.new_object_id();
        let text_owner = doc.new_object_id();
        let radio = doc.new_object_id();
        let group = doc.new_object_id();
        let text_widgets = [first, second].map(|page| {
            doc.add_object(dictionary! {
                "Type" => "Annot", "Subtype" => "Widget", "Parent" => text_owner, "P" => page,
                "Rect" => rect([20, 40, 120, 70]),
            })
        });
        doc.objects.insert(text_owner, dictionary! {
            "FT" => "Tx", "T" => lopdf::text_string("name"), "TU" => lopdf::text_string("Contact name"),
            "Parent" => group, "Kids" => text_widgets.into_iter().map(Object::Reference).collect::<Vec<_>>(),
            "V" => lopdf::text_string("old"), "DV" => lopdf::text_string("default"), "MaxLen" => 30,
            "Vendor" => "keep",
        }.into());
        doc.objects.insert(group, dictionary! { "T" => lopdf::text_string("contact"), "Kids" => vec![Object::Reference(text_owner)] }.into());

        let check = doc.add_object(dictionary! {
            "Subtype" => "Widget", "FT" => "Btn", "P" => first, "T" => lopdf::text_string("check"),
            "Rect" => rect([30, 100, 50, 120]), "V" => "Off", "AS" => "Off",
        });
        let existing_ap = doc.add_object(Stream::new(
            dictionary! {
                "Type" => "XObject", "Subtype" => "Form", "BBox" => rect([0, 0, 20, 20]),
            },
            b"q Q".to_vec(),
        ));
        let radio_ap = doc.add_object(
            dictionary! { "N" => dictionary! { "Off" => existing_ap, "North" => existing_ap } },
        );
        let south_ap = doc.add_object(
            dictionary! { "N" => dictionary! { "Off" => existing_ap, "South" => existing_ap } },
        );
        let radio_widgets = [(first, radio_ap, "North"), (second, south_ap, "Off")].map(|(page, ap, selected)| doc.add_object(dictionary! {
            "Subtype" => "Widget", "P" => page, "Parent" => radio, "Rect" => rect([60, 100, 80, 120]), "AP" => ap, "AS" => selected,
        }));
        doc.objects.insert(radio, dictionary! {
            "FT" => "Btn", "T" => lopdf::text_string("region"), "Ff" => (super::FLAG_RADIO | super::FLAG_NO_TOGGLE_TO_OFF),
            "V" => "North", "DV" => "Off", "Kids" => radio_widgets.into_iter().map(Object::Reference).collect::<Vec<_>>(),
        }.into());
        let dropdown = doc.add_object(dictionary! {
            "Subtype" => "Widget", "FT" => "Ch", "T" => lopdf::text_string("mode"), "P" => first,
            "Rect" => rect([20, 150, 160, 175]), "Ff" => super::FLAG_COMBO, "V" => lopdf::text_string("a"),
            "Opt" => vec![Object::Array(vec![lopdf::text_string("a"), lopdf::text_string("Alpha")]),
                Object::Array(vec![lopdf::text_string("b"), lopdf::text_string("Beta")])],
        });
        let readonly = doc.add_object(dictionary! {
            "Subtype" => "Widget", "FT" => "Tx", "T" => lopdf::text_string("lock"), "Ff" => super::FLAG_READ_ONLY,
            "P" => second, "Rect" => rect([20, 190, 100, 215]), "V" => lopdf::text_string("protected"),
        });
        let hidden = doc.add_object(dictionary! {
            "Subtype" => "Widget", "FT" => "Tx", "T" => lopdf::text_string("hidden"), "F" => 2,
            "P" => second, "Rect" => rect([20, 220, 130, 245]), "V" => lopdf::text_string("hidden"),
        });
        let all = [
            [text_widgets[0], check, radio_widgets[0], dropdown],
            [text_widgets[1], radio_widgets[1], readonly, hidden],
        ];
        for (index, page) in [first, second].into_iter().enumerate() {
            doc.objects.insert(page, dictionary! {
                "Type" => "Page", "Parent" => root, "Annots" => all[index].iter().copied().map(Object::Reference).collect::<Vec<_>>(),
                "MediaBox" => rect([0, 0, 240, 360]), "CropBox" => rect([10, 20, 210, 320]),
                "Rotate" => if index == 0 { 90 } else { 0 },
            }.into());
        }
        doc.objects.insert(root, dictionary! { "Type" => "Pages", "Count" => 2, "Kids" => vec![Object::Reference(first), Object::Reference(second)] }.into());
        let font = doc.add_object(dictionary! { "Type" => "Font", "Subtype" => "Type1", "BaseFont" => "Helvetica", "Encoding" => "WinAnsiEncoding" });
        let form = doc.add_object(dictionary! {
            "Fields" => [group, check, radio, dropdown, readonly, hidden].into_iter().map(Object::Reference).collect::<Vec<_>>(),
            "DA" => Object::string_literal("/Helv 10 Tf 0 g"), "DR" => dictionary! { "Font" => dictionary! { "Helv" => font } },
        });
        let catalog = doc
            .add_object(dictionary! { "Type" => "Catalog", "Pages" => root, "AcroForm" => form });
        doc.trailer.set("Root", catalog);
        Fixture {
            doc,
            pages: [first, second],
            text_owner,
            text_widgets,
            check,
            radio,
            radio_widgets,
            radio_ap,
            dropdown,
            readonly,
        }
    }

    fn edit(id: ObjectId, value: PdfFormValue) -> PdfFormValueSpec {
        PdfFormValueSpec {
            field_id: super::field_name(id),
            value,
            reset: false,
        }
    }

    #[test]
    fn hidden_radio_default_requires_the_retained_export_state() {
        let Fixture {
            mut doc,
            pages,
            radio,
            radio_widgets,
            check,
            ..
        } = fixture();
        for widget in radio_widgets {
            doc.get_dictionary_mut(widget).unwrap().set("F", 2);
        }
        doc.get_dictionary_mut(radio).unwrap().set("DV", "South");
        let widget = doc.get_dictionary_mut(check).unwrap();
        widget.set("Ff", super::FLAG_PUSHBUTTON);
        widget.set("A", dictionary! { "S" => "ResetForm" });
        let (_, data) = super::inspect_forms(&doc, &pages).unwrap();
        let field = data
            .fields
            .iter()
            .find(|field| field.name == "region")
            .unwrap();
        assert_eq!(field.hidden_reset_value, Some(button(Some("South"))));
        assert_eq!(field.hidden_reset_button_pages, [1]);
        let mut first = PdfPageSpec::new(Some(0), 200.0, 300.0, 90);
        let second = PdfPageSpec::new(Some(1), 200.0, 300.0, 0);
        let mut reset = edit(radio, button(Some("South")));
        reset.reset = true;
        first.form_values.push(reset);
        assert!(write_forms(&mut doc, &pages[..1], &[first.clone()]).is_err());
        write_forms(&mut doc, &pages, &[first, second]).unwrap();
        let reopened = Document::load_mem(&bytes(&mut doc)).unwrap();
        let (_, data) = super::inspect_forms(&reopened, &pages).unwrap();
        let field = data
            .fields
            .iter()
            .find(|field| field.name == "region")
            .unwrap();
        assert_eq!(field.value, button(Some("South")));
    }

    #[test]
    fn hidden_widget_only_accepts_its_own_default_on_a_retained_page() {
        let Fixture { mut doc, pages, .. } = fixture();
        let id = doc
            .get_dictionary(pages[1])
            .unwrap()
            .get(b"Annots")
            .unwrap()
            .as_array()
            .unwrap()
            .last()
            .unwrap()
            .as_reference()
            .unwrap();
        doc.get_dictionary_mut(id)
            .unwrap()
            .set("DV", lopdf::text_string("reset"));
        let first = PdfPageSpec::new(Some(0), 200.0, 300.0, 90);
        let mut second = PdfPageSpec::new(Some(1), 200.0, 300.0, 0);
        second.form_values.push(edit(id, text("reset")));
        assert!(write_forms(&mut doc, &pages, &[first.clone(), second.clone()]).is_err());
        second.form_values[0].reset = true;
        second.form_values[0].value = text("other");
        assert!(write_forms(&mut doc, &pages, &[first.clone(), second.clone()]).is_err());
        second.form_values[0].value = text("reset");
        for flags in [2 | 64, 2 | 128, 2 | 512] {
            doc.get_dictionary_mut(id).unwrap().set("F", flags);
            assert!(write_forms(&mut doc, &pages, &[first.clone(), second.clone()]).is_err());
        }
        doc.get_dictionary_mut(id).unwrap().set("F", 2);
        assert!(write_forms(&mut doc, &pages[..1], &[second.clone()]).is_err());
        assert!(write_forms(&mut doc, &pages, &[second.clone(), first.clone()]).is_err());
        write_forms(&mut doc, &pages, &[first, second]).unwrap();
        let reopened = Document::load_mem(&bytes(&mut doc)).unwrap();
        let widget = reopened.get_dictionary(id).unwrap();
        assert_eq!(
            super::text(widget.get(b"V").unwrap(), 256).unwrap(),
            "reset"
        );
        assert!(!super::visible_widget(super::widget_flags(
            &reopened, widget
        )));
    }

    fn text(value: &str) -> PdfFormValue {
        PdfFormValue::Text { text: value.into() }
    }

    fn button(value: Option<&str>) -> PdfFormValue {
        PdfFormValue::Button {
            name: value.map(str::to_owned),
        }
    }

    fn bytes(doc: &mut Document) -> Vec<u8> {
        let mut output = Vec::new();
        doc.save_to(&mut output)
            .expect("serialize native AcroForm fixture");
        output
    }

    fn normal_stream(doc: &Document, widget: ObjectId) -> &Stream {
        doc.get_dictionary(widget)
            .expect("native widget")
            .get_deref(b"AP", doc)
            .expect("appearance dictionary")
            .as_dict()
            .expect("appearance dictionary")
            .get_deref(b"N", doc)
            .expect("normal appearance")
            .as_stream()
            .expect("real Form XObject appearance")
    }

    #[test]
    fn short_comb_text_uses_whole_cells_and_inherited_justification() {
        let mut positions = Vec::new();
        for q in [0, 1, 2] {
            let Fixture {
                mut doc,
                pages,
                text_owner,
                text_widgets,
                ..
            } = fixture();
            let form = doc
                .catalog()
                .unwrap()
                .get(b"AcroForm")
                .unwrap()
                .as_reference()
                .unwrap();
            doc.get_dictionary_mut(form).unwrap().set("Q", 2);
            let owner = doc.get_dictionary_mut(text_owner).unwrap();
            owner.set("Ff", super::FLAG_COMB);
            owner.set("MaxLen", 7);
            if q != 2 {
                owner.set("Q", q);
            }
            let mut first = PdfPageSpec::new(Some(0), 200.0, 300.0, 90);
            first.form_values.push(edit(text_owner, text("AA")));
            let second = PdfPageSpec::new(Some(1), 200.0, 300.0, 0);
            write_forms(&mut doc, &pages, &[first, second]).expect("write comb value");
            let reopened = Document::load_mem(&bytes(&mut doc)).expect("reopen");
            let field = read_form_fields(&reopened, &pages)
                .unwrap()
                .into_iter()
                .find(|f| f.field_id == super::field_name(text_owner))
                .unwrap();
            assert_eq!(i32::from(field.quadding), q);
            let stream = normal_stream(&reopened, text_widgets[0]);
            let ops = super::Content::decode(&stream.content).unwrap();
            let x: Vec<_> = ops
                .operations
                .iter()
                .filter(|op| op.operator == "Tm")
                .map(|op| op.operands[4].as_float_f64().unwrap())
                .collect();
            assert_eq!(x.len(), 2);
            positions.push(x);
        }
        let step = positions[0][1] - positions[0][0];
        assert!(step > 0.0);
        for (q, offset) in [(1, 2.0), (2, 5.0)] {
            for glyph in 0..2 {
                assert!((positions[q][glyph] - positions[0][glyph] - offset * step).abs() < 0.001);
            }
        }
    }

    #[test]
    fn max_length_counts_a_supplementary_character_once_on_write_and_reopen() {
        let Fixture {
            mut doc,
            pages,
            text_owner,
            ..
        } = fixture();
        let owner = doc.get_dictionary_mut(text_owner).expect("text field");
        owner.set("MaxLen", 1);
        // Use a password appearance so this checks /V independently of installed glyphs.
        owner.set("Ff", super::FLAG_PASSWORD);
        let mut first = PdfPageSpec::new(Some(0), 200.0, 300.0, 90);
        first.form_values = vec![edit(text_owner, text("𠮷A"))];
        let second = PdfPageSpec::new(Some(1), 200.0, 300.0, 0);
        assert!(write_forms(&mut doc, &pages, &[first.clone(), second.clone()]).is_err());
        first.form_values[0].value = text("𠮷");
        write_forms(&mut doc, &pages, &[first, second]).expect("write one character");
        let reopened = Document::load_mem(&bytes(&mut doc)).expect("reopen");
        let widgets = read_form_fields(&reopened, &pages).expect("inspect");
        assert_eq!(
            widgets
                .iter()
                .filter(|widget| widget.field_id == super::field_name(text_owner)
                    && widget.value == text("𠮷")
                    && widget.max_length == Some(1))
                .count(),
            2
        );
    }

    #[test]
    fn submit_actions_and_native_export_values_survive_form_edits() {
        let Fixture {
            mut doc,
            pages,
            text_owner,
            radio,
            ..
        } = fixture();
        doc.get_dictionary_mut(text_owner)
            .expect("text field")
            .set("Ff", super::FLAG_REQUIRED);
        doc.get_dictionary_mut(radio).expect("radio field").set(
            "Opt",
            vec![
                lopdf::text_string("North parcel"),
                lopdf::text_string("South parcel"),
            ],
        );
        let action = doc.add_object(dictionary! {
            "S" => "SubmitForm", "F" => dictionary! { "Type" => "Filespec", "FS" => "URL", "F" => lopdf::text_string("submit") },
            "Fields" => vec![Object::Reference(text_owner), lopdf::text_string("region")], "Flags" => 4,
        });
        let widget = doc.add_object(dictionary! {
            "Subtype" => "Widget", "FT" => "Btn", "Ff" => super::FLAG_PUSHBUTTON, "P" => pages[0],
            "T" => lopdf::text_string("send"), "Rect" => rect([20, 230, 140, 255]),
            "MK" => dictionary! { "CA" => lopdf::text_string("Submit application") }, "A" => action,
        });
        let catalog = doc
            .trailer
            .get(b"Root")
            .and_then(Object::as_reference)
            .expect("catalog identity");
        let form = doc
            .catalog()
            .expect("catalog")
            .get(b"AcroForm")
            .and_then(Object::as_reference)
            .expect("AcroForm identity");
        doc.get_dictionary_mut(catalog)
            .expect("catalog dictionary")
            .set(
                "URI",
                dictionary! { "Base" => lopdf::text_string("https://example.test/forms/") },
            );
        for (owner, key) in [(form, b"Fields".as_slice()), (pages[0], b"Annots")] {
            let dictionary = doc
                .get_dictionary_mut(owner)
                .expect("native action container");
            let mut entries = dictionary
                .get(key)
                .and_then(Object::as_array)
                .expect("field or Widget references")
                .clone();
            entries.push(Object::Reference(widget));
            dictionary.set(key.to_vec(), entries);
        }
        let reset = doc.add_object(dictionary! {
            "S" => "ResetForm", "Fields" => vec![Object::Reference(text_owner)], "Flags" => 1,
        });
        doc.get_dictionary_mut(widget).unwrap().set("A", reset);
        let (_, reset_data) =
            super::inspect_forms(&doc, &pages).expect("read native reset without a URL");
        assert_eq!(reset_data.actions[0].action_type, "ResetForm");
        let hidden = reset_data
            .fields
            .iter()
            .find(|field| field.name == "hidden")
            .unwrap();
        assert_eq!(hidden.hidden_reset_value, Some(text("")));
        assert!(reset_data.actions[0].diagnostic.is_none());
        assert!(reset_data.actions[0].target.is_none());
        assert_eq!(reset_data.actions[0].flags, 1);
        assert!(!reset_data.fields.is_empty());
        let extra = doc.add_object(dictionary! {
            "S" => "ResetForm", "Fields" => vec![Object::Reference(text_owner)],
            "Next" => dictionary! { "S" => "ResetForm", "Flags" => 1 },
        });
        doc.get_dictionary_mut(reset).unwrap().set(
            "Next",
            vec![
                Object::Reference(extra),
                Object::Dictionary(dictionary! { "S" => "ResetForm" }),
            ],
        );
        let (_, chained) = super::inspect_forms(&doc, &pages).unwrap();
        let steps = &chained.actions[0].reset_steps;
        assert!(chained.actions[0].diagnostic.is_none());
        assert_eq!(
            steps.iter().map(|step| step.flags).collect::<Vec<_>>(),
            [0, 1, 0]
        );
        assert_eq!(steps[0].selectors.as_ref().unwrap().len(), 1);
        doc.get_dictionary_mut(widget)
            .expect("button")
            .set("A", action);
        doc.get_dictionary_mut(action)
            .expect("submit")
            .set("Next", reset);
        let (_, mixed) = super::inspect_forms(&doc, &pages).expect("submit then reset");
        assert_eq!(
            mixed.actions[0].reset_steps.len(),
            4,
            "only reset descendants execute after submit"
        );
        let next_page = doc.add_object(dictionary! { "S" => "Named", "N" => "NextPage" });
        doc.get_dictionary_mut(action).expect("submit").set(
            "Next",
            vec![Object::Reference(reset), Object::Reference(next_page)],
        );
        let (_, ordered) = super::inspect_forms(&doc, &pages).expect("terminal page action");
        assert_eq!(ordered.actions[0].navigation, Some("next"), "terminal action retained");
        assert_eq!(ordered.actions[0].reset_steps.len(), 4, "nested resets remain in order");
        let fixed = doc.add_object(dictionary! {
            "S" => "GoTo", "D" => vec![Object::Reference(pages[0]), Object::Name(b"Fit".to_vec())]
        });
        doc.get_dictionary_mut(action)
            .expect("submit")
            .set("Next", fixed);
        let (_, explicit) =
            super::inspect_forms(&doc, &pages).expect("terminal explicit destination");
        assert_eq!(
            explicit.actions[0].navigation_source_index,
            Some(0),
            "bind the retained page"
        );
        doc.get_dictionary_mut(action).expect("submit").set(
            "Next",
            vec![Object::Reference(next_page), Object::Reference(reset)],
        );
        let (_, invalid) = super::inspect_forms(&doc, &pages).expect("non-final navigation");
        assert!(
            invalid.actions[0].diagnostic.is_some()
                && invalid.actions[0].reset_steps.is_empty()
                && invalid.actions[0].navigation.is_none(),
            "unsupported order must not publish a partial action"
        );
        doc.get_dictionary_mut(action)
            .expect("submit")
            .remove(b"Next");
        doc.get_dictionary_mut(widget)
            .expect("button")
            .set("A", reset);
        for invalid in [reset, extra, action] {
            doc.get_dictionary_mut(extra).unwrap().set("Next", invalid);
            let (_, rejected) = super::inspect_forms(&doc, &pages).unwrap();
            assert!(rejected.actions[0].diagnostic.is_some());
            assert!(rejected.actions[0].reset_steps.is_empty());
        }
        doc.get_dictionary_mut(widget).unwrap().set("A", action);
        doc.get_dictionary_mut(action).unwrap().set("Flags", 20);
        doc.get_dictionary_mut(widget)
            .unwrap()
            .set("TM", lopdf::text_string(" "));
        let (_, coordinates) = super::inspect_forms(&doc, &pages).expect("read coordinate button");
        assert_eq!(coordinates.actions[0].coordinate_name.as_deref(), Some(""));
        doc.get_dictionary_mut(widget).unwrap().remove(b"TM");
        doc.get_dictionary_mut(action).unwrap().set("Flags", 4);
        let (fields, before) =
            super::inspect_forms(&doc, &pages).expect("read explicit native submit action");
        assert_eq!(before.actions.len(), 1);
        let submit = &before.actions[0];
        assert_eq!(submit.action_type, "SubmitForm");
        assert_eq!(submit.label, "Submit application");
        assert_eq!(submit.target.as_deref(), Some("submit"));
        assert_eq!(
            submit.base_url.as_deref(),
            Some("https://example.test/forms/")
        );
        assert_eq!(submit.flags, 4);
        assert!(
            submit.diagnostic.is_none(),
            "URL submission uses an explicit activation"
        );
        let selectors = submit.selectors.as_ref().expect("native field selection");
        use crate::forms::form_action::PdfSubmissionSelector;
        assert!(
            matches!(&selectors[0], PdfSubmissionSelector::Field(id) if *id == super::field_name(text_owner)),
            "selector keeps the field node identity"
        );
        assert!(
            matches!(&selectors[1], PdfSubmissionSelector::Name(name) if name == "region"),
            "selector keeps the fully qualified field name"
        );
        assert!(
            before
                .fields
                .iter()
                .any(|field| field.name == "hidden" && field.source_indices == [1]),
            "hidden field values keep their source membership"
        );
        assert!(
            fields.iter().any(|field| field.name == "region"
                && field.export_value.as_deref() == Some("South parcel")),
            "radio widgets expose export strings independently from appearance names"
        );

        let source = bytes(&mut doc);
        let mut first = PdfPageSpec::new(Some(0), 200.0, 300.0, 90);
        first.form_values = vec![
            edit(text_owner, text("Updated")),
            edit(radio, button(Some("South"))),
        ];
        let saved = page_tree::write_pdf(
            Some(&source),
            &[first, PdfPageSpec::new(Some(1), 200.0, 300.0, 0)],
            WORKING_BYTES,
            OUTPUT_BYTES,
        )
        .expect("save field edits through the normal PDF writer");
        let doc = Document::load_mem(&saved).expect("reopen native submission fixture");
        let (_, after) =
            super::inspect_forms(&doc, &pages).expect("read submit controls after native edits");
        assert_eq!(after.actions[0].id, submit.id);
        assert_eq!(after.actions[0].target, submit.target);
        let name = after
            .fields
            .iter()
            .find(|field| field.name == "contact.name")
            .expect("terminal field");
        assert!(
            name.required,
            "Required inherits native field flags on reopen"
        );
        assert_eq!(name.value, text("Updated"));
        let region = after
            .fields
            .iter()
            .find(|field| field.name == "region")
            .expect("radio field");
        assert_eq!(region.value, button(Some("South")));
        assert_eq!(
            region.selected_export_value.as_deref(),
            Some("South parcel")
        );
        assert_eq!(
            doc.get_dictionary(widget)
                .expect("native push button")
                .get(b"A")
                .and_then(Object::as_reference)
                .ok(),
            Some(action)
        );
    }

    #[test]
    fn native_acroform_roundtrip_updates_shared_values_and_appearance_resources() {
        let Fixture {
            mut doc,
            pages,
            text_owner,
            text_widgets,
            check,
            radio,
            radio_widgets,
            radio_ap,
            dropdown,
            readonly: _,
        } = fixture();
        let entries = read_form_fields(&doc, &pages).expect("read the original widget field tree");
        let text_fields: Vec<_> = entries
            .iter()
            .filter(|field| field.field_id == super::field_name(text_owner))
            .collect();
        assert_eq!(text_fields.len(), 2);
        assert_eq!(text_fields[0].name, "contact.name");
        assert_eq!(text_fields[0].label, "Contact name");
        assert_eq!(text_fields[0].rotation, 90);
        assert_eq!(text_fields[0].value, text("old"));
        assert!(
            !entries.iter().any(|field| field.name == "hidden"),
            "hidden Widgets do not expose a visible input"
        );
        let source = bytes(&mut doc);

        let mut first = PdfPageSpec::new(Some(0), 200.0, 300.0, 90);
        first.form_values = vec![
            edit(text_owner, text("New")),
            edit(check, button(Some("Yes"))),
            edit(radio, button(Some("South"))),
            edit(
                dropdown,
                PdfFormValue::Choice {
                    values: vec!["b".into()],
                },
            ),
        ];
        let mut second = PdfPageSpec::new(Some(1), 200.0, 300.0, 0);
        second.form_values.push(edit(text_owner, text("New")));
        let saved =
            page_tree::write_pdf(Some(&source), &[first, second], WORKING_BYTES, OUTPUT_BYTES)
                .expect("apply and serialize the complete form edit");
        let reopened = Document::load_mem(&saved).expect("reopen filled PDF");
        let fields = read_form_fields(&reopened, &pages)
            .expect("extract persisted values from the native field tree");
        for field in fields
            .iter()
            .filter(|field| field.field_id == super::field_name(text_owner))
        {
            assert_eq!(field.value, text("New"));
        }
        let native_field = reopened
            .get_dictionary(text_owner)
            .expect("shared field identity remains");
        assert_eq!(
            native_field.get(b"Vendor").and_then(Object::as_name).ok(),
            Some(b"keep".as_slice())
        );
        for widget in text_widgets {
            let ap = normal_stream(&reopened, widget);
            assert_eq!(
                ap.dict.get(b"Subtype").and_then(Object::as_name).ok(),
                Some(b"Form".as_slice())
            );
            let operations = std::str::from_utf8(&ap.content).expect("serialized text operators");
            assert!(
                operations.contains("<4E6577> Tj"),
                "both shared Widget appearances carry the new native text"
            );
        }
        assert_eq!(
            reopened
                .get_dictionary(check)
                .expect("merged checkbox")
                .get(b"AS")
                .and_then(Object::as_name)
                .ok(),
            Some(b"Yes".as_slice())
        );
        let check_ap = super::dict(
            &reopened,
            reopened.get_dictionary(check).expect("merged checkbox"),
            b"AP",
        )
        .expect("generated state dictionary");
        let normal =
            super::dict(&reopened, check_ap, b"N").expect("normal button appearance states");
        for name in [b"Off".as_slice(), b"Yes".as_slice()] {
            assert!(
                normal
                    .get_deref(name, &reopened)
                    .is_ok_and(|stream| stream.as_stream().is_ok()),
                "fallback checkbox has both native state streams"
            );
        }
        assert_eq!(
            reopened
                .get_dictionary(radio_widgets[0])
                .expect("north widget")
                .get(b"AP")
                .and_then(Object::as_reference)
                .ok(),
            Some(radio_ap)
        );
        assert_eq!(
            reopened
                .get_dictionary(radio_widgets[0])
                .expect("north widget")
                .get(b"AS")
                .and_then(Object::as_name)
                .ok(),
            Some(b"Off".as_slice())
        );
        assert_eq!(
            reopened
                .get_dictionary(radio_widgets[1])
                .expect("south widget")
                .get(b"AS")
                .and_then(Object::as_name)
                .ok(),
            Some(b"South".as_slice())
        );
        let dropdown = reopened.get_dictionary(dropdown).expect("choice field");
        assert_eq!(
            dropdown.get(b"I").and_then(Object::as_array).ok(),
            Some(&vec![Object::Integer(1)])
        );
        assert_eq!(
            dropdown.get(b"V").and_then(Object::as_str).ok(),
            Some(b"b".as_slice())
        );
    }

    #[test]
    fn removing_a_page_prunes_only_its_widgets_and_clears_an_omitted_radio_state() {
        let Fixture {
            mut doc,
            pages,
            text_owner,
            text_widgets,
            check,
            radio,
            radio_widgets,
            ..
        } = fixture();
        doc.get_dictionary_mut(radio).expect("radio").set(
            "Opt",
            vec![
                lopdf::text_string("North parcel"),
                lopdf::text_string("South parcel"),
            ],
        );
        let source = bytes(&mut doc);
        let copy =
            crate::document::page_copy::copy_pdf_page(&source, 1, WORKING_BYTES, OUTPUT_BYTES)
                .expect("copy just the second page");
        let copied = Document::load_mem(&copy.bytes).expect("reopen copy");
        let order =
            page_tree::source_pages(&copied, page_tree::page_root(&copied).unwrap()).unwrap();
        let widgets = read_form_fields(&copied, &order).expect("read all widgets");
        assert!(widgets.iter().any(|field| field.source_index == 2
            && field.export_value.as_deref() == Some("South parcel")
            && field.value == button(None)));
        assert!(widgets.iter().any(|field| field.source_index == 0
            && field.export_value.as_deref() == Some("North parcel")
            && field.value == button(Some("North"))));
        let second = PdfPageSpec::new(Some(1), 200.0, 300.0, 0);
        let output = page_tree::write_pdf(Some(&source), &[second], WORKING_BYTES, OUTPUT_BYTES)
            .expect("extract the second page with its shared form fields");
        let saved = Document::load_mem(&output).expect("reopen extracted AcroForm");
        let root_id = saved
            .catalog()
            .expect("catalog")
            .get(b"Pages")
            .and_then(Object::as_reference)
            .expect("native page root");
        assert_eq!(
            page_tree::source_pages(&saved, root_id).expect("actual retained page tree"),
            [pages[1]]
        );
        assert!(
            !saved.objects.contains_key(&pages[0]),
            "removed widgets cannot keep the omitted page alive"
        );
        let text = saved
            .get_dictionary(text_owner)
            .expect("the shared field remains");
        assert_eq!(
            text.get_deref(b"Kids", &saved)
                .and_then(Object::as_array)
                .ok(),
            Some(&vec![Object::Reference(text_widgets[1])])
        );
        for id in [check, text_widgets[0], radio_widgets[0]] {
            assert!(
                !saved.objects.contains_key(&id),
                "deleted page fields lose their native field-tree references"
            );
        }
        let radio = saved
            .get_dictionary(radio)
            .expect("remaining shared radio group");
        assert_eq!(
            radio.get(b"V").and_then(Object::as_name).ok(),
            Some(b"Off".as_slice())
        );
        assert_eq!(
            radio
                .get_deref(b"Kids", &saved)
                .and_then(Object::as_array)
                .ok(),
            Some(&vec![Object::Reference(radio_widgets[1])])
        );
        assert!(
            read_form_fields(&saved, &[pages[1]])
                .expect("read remaining widgets")
                .iter()
                .any(|field| field.kind == PdfFormWidgetKind::Radio
                    && field.export_value.as_deref() == Some("South parcel"))
        );
    }

    #[test]
    fn read_only_conflicts_and_no_toggle_to_off_are_rejected_before_publishing() {
        let Fixture {
            mut doc,
            pages,
            text_owner,
            radio,
            readonly,
            ..
        } = fixture();
        let mut first = PdfPageSpec::new(Some(0), 200.0, 300.0, 90);
        let mut second = PdfPageSpec::new(Some(1), 200.0, 300.0, 0);
        let count = doc.objects.len();
        first.form_values.push(edit(text_owner, text("valid")));
        second
            .form_values
            .push(edit(readonly, text("unauthorized")));
        assert!(
            matches!(
                write_forms(&mut doc, &pages, &[first.clone(), second.clone()]),
                Err(PdfError::Invalid(_))
            ),
            "read-only field invalidates the batch before object changes"
        );
        second.form_values = vec![edit(text_owner, text("conflict"))];
        assert!(
            matches!(
                write_forms(&mut doc, &pages, &[first.clone(), second.clone()]),
                Err(PdfError::Invalid(_))
            ),
            "duplicate field edits must agree"
        );
        first.form_values = vec![edit(radio, button(None))];
        second.form_values.clear();
        assert!(
            matches!(
                write_forms(&mut doc, &pages, &[first.clone(), second.clone()]),
                Err(PdfError::Invalid(_))
            ),
            "a regular toggle cannot clear a NoToggleToOff radio group"
        );
        assert_eq!(doc.objects.len(), count);
        assert_eq!(
            doc.get_dictionary(text_owner)
                .expect("original terminal value")
                .get(b"V")
                .and_then(Object::as_str)
                .ok(),
            Some(b"old".as_slice())
        );
        first.form_values[0].reset = true;
        write_forms(&mut doc, &pages, &[first, second])
            .expect("reset to the original off default is permitted");
        assert_eq!(
            doc.get_dictionary(radio)
                .expect("native radio field")
                .get(b"V")
                .and_then(Object::as_name)
                .ok(),
            Some(b"Off".as_slice())
        );
    }
}
