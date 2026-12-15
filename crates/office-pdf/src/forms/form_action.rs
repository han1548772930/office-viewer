//! Inspect explicit AcroForm submission targets without running native actions.

use std::collections::{BTreeMap, BTreeSet};
use std::fmt::Write;

use lopdf::{Dictionary, Document, Object, ObjectId};
use serde::Serialize;

use crate::document::page_tree::PdfError;
use crate::forms::form::{
    self, FLAG_FILE_SELECT, FLAG_NO_EXPORT, FLAG_REQUIRED, FieldData, FieldTree, MAX_NAME_BYTES,
    MAX_PAGE_ANNOTATIONS, PdfFormValue,
};
use crate::navigation::links;

const MAX_ACTIONS: usize = 4096;
const MAX_SELECTORS: usize = 1024;
const MAX_URI_BYTES: usize = 4096;
const MAX_BYTES: usize = 4 * 1024 * 1024;

/// Native action inspection used by the fill surface and explicit submit command.
#[derive(Debug, Default, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct PdfNativeFormSubmission {
    pub actions: Vec<PdfNativeFormAction>,
    pub fields: Vec<PdfNativeSubmissionField>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct PdfNativeFormAction {
    pub id: String,
    pub source_index: usize,
    pub rotation: i32,
    pub bounds: [f64; 4],
    pub label: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub coordinate_name: Option<String>,
    pub action_type: String,
    pub event: &'static str,
    pub target: Option<String>,
    pub base_url: Option<String>,
    pub flags: u32,
    pub selectors: Option<Vec<PdfSubmissionSelector>>,
    pub diagnostic: Option<PdfFormActionProblem>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub reset_steps: Vec<PdfResetStep>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub navigation: Option<&'static str>,
    /// Document-local explicit GoTo destination, resolved against retained pages.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub navigation_source_index: Option<usize>,
}

#[derive(Debug, Serialize)]
#[non_exhaustive]
pub struct PdfResetStep {
    pub flags: u32,
    pub selectors: Option<Vec<PdfSubmissionSelector>>,
}

/// The native /Fields array can refer to field nodes or fully-qualified names.
#[derive(Debug, Serialize)]
#[serde(tag = "kind", content = "value", rename_all = "camelCase")]
#[non_exhaustive]
pub enum PdfSubmissionSelector {
    Field(String),
    Name(String),
}

#[derive(Debug, Clone, Copy, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub enum PdfFormActionProblem {
    InvalidAction,
    InvalidFields,
    InvalidTarget,
    ActionChain,
    UnsupportedAction,
    PassiveTrigger,
    ReadOnly,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct PdfNativeSubmissionField {
    pub field_id: String,
    pub name: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub mapping_name: Option<String>,
    pub label: String,
    pub ancestor_ids: Vec<String>,
    pub source_indices: Vec<usize>,
    pub required: bool,
    pub no_export: bool,
    pub file_select: bool,
    pub value: PdfFormValue,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub hidden_reset_value: Option<PdfFormValue>,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    pub hidden_reset_button_pages: Vec<usize>,
    pub button_exports: Vec<PdfSubmissionButtonExport>,
    pub selected_export_value: Option<String>,
}

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub struct PdfSubmissionButtonExport {
    pub state: String,
    pub value: String,
    pub fdf_name: Option<String>,
}

fn target(document: &Document, action: &Dictionary) -> Option<String> {
    let file = action.get_deref(b"F", document).ok()?;
    let file = if let Ok(spec) = file.as_dict() {
        if spec
            .get_deref(b"FS", document)
            .and_then(Object::as_name)
            .is_ok_and(|fs| fs != b"URL")
        {
            return None;
        }
        spec.get_deref(b"UF", document)
            .or_else(|_| spec.get_deref(b"F", document))
            .ok()?
    } else {
        file
    };
    form::text(file, MAX_URI_BYTES)
        .ok()
        .filter(|value| !value.trim().is_empty() && !value.chars().any(char::is_control))
}

fn selectors(
    document: &Document,
    tree: &FieldTree,
    action: &Dictionary,
) -> Result<Option<Vec<PdfSubmissionSelector>>, PdfFormActionProblem> {
    let invalid = PdfFormActionProblem::InvalidFields;
    if !action.has(b"Fields") {
        return Ok(None);
    }
    let data = action.get_deref(b"Fields", document).map_err(|_| invalid)?;
    if matches!(data, Object::Null) {
        return Ok(None);
    }
    let entries = data.as_array().map_err(|_| invalid)?;
    if entries.len() > MAX_SELECTORS {
        return Err(invalid);
    }
    let mut result = Vec::with_capacity(entries.len());
    for entry in entries {
        let (id, object) = match document.dereference(entry) {
            Ok(resolved) => resolved,
            Err(_) if matches!(entry, Object::Reference(_)) => {
                result.push(PdfSubmissionSelector::Field(form::field_name(
                    entry.as_reference().map_err(|_| invalid)?,
                )));
                continue;
            }
            Err(_) => return Err(invalid),
        };
        if let Some(id) = id.filter(|id| tree.parents.contains_key(id)) {
            let owner = tree.widget_fields.get(&id).copied().unwrap_or(id);
            result.push(PdfSubmissionSelector::Field(form::field_name(owner)));
        } else if matches!(object, Object::String(..)) {
            let name = form::text(object, MAX_NAME_BYTES).map_err(|_| invalid)?;
            if name.is_empty() {
                return Err(invalid);
            }
            result.push(PdfSubmissionSelector::Name(name));
        } else if let (Some(id), Object::Dictionary(_)) = (id, object) {
            result.push(PdfSubmissionSelector::Field(form::field_name(id)));
        } else {
            return Err(invalid);
        }
    }
    Ok(Some(result))
}

// ISO 32000-1 12.6.2 and 12.7.5.3. Only reset-only trees are idempotent
// local changes. Do not activate a prefix of a mixed or cyclic action tree.
struct FormActionChain {
    resets: Vec<PdfResetStep>,
    navigation: Option<&'static str>,
    navigation_source_index: Option<usize>,
}

fn action_chain(
    document: &Document,
    pages: &BTreeMap<ObjectId, usize>,
    tree: &FieldTree,
    source: &Dictionary,
    root_selectors: usize,
    remaining: &mut usize,
) -> Result<FormActionChain, PdfFormActionProblem> {
    const MAX_STEPS: usize = 64;
    let invalid = PdfFormActionProblem::ActionChain;
    let mut result = Vec::new();
    let mut selectors_left = MAX_SELECTORS - root_selectors;
    // Track the active DFS path only. A shared action in two branches is valid.
    let mut ancestors: Vec<&Dictionary> = Vec::new();
    let mut pending = vec![(source, 0)];
    while let Some((node, depth)) = pending.pop() {
        ancestors.truncate(depth);
        if ancestors.iter().any(|&parent| std::ptr::eq(parent, node)) {
            return Err(invalid);
        }
        ancestors.push(node);
        if depth != 0 {
            let name = links::named_navigation(document, node);
            let goto = node
                .get_deref(b"S", document)
                .and_then(Object::as_name)
                .ok()
                == Some(b"GoTo");
            if name.is_some() || goto {
                // A view change is only representable after all content changes.
                if node.has(b"Next") || !pending.is_empty() {
                    return Err(invalid);
                }
                let navigation_source_index = if goto {
                    let destination = node
                        .get_deref(b"D", document)
                        .and_then(Object::as_array)
                        .map_err(|_| invalid)?;
                    let [Object::Reference(page_id), Object::Name(view)] = destination.as_slice()
                    else {
                        return Err(invalid);
                    };
                    if !matches!(view.as_slice(), b"Fit" | b"FitB") {
                        return Err(invalid);
                    }
                    Some(*pages.get(page_id).ok_or(invalid)?)
                } else {
                    None
                };
                return Ok(FormActionChain {
                    resets: result,
                    navigation: name,
                    navigation_source_index,
                });
            }
            let kind = node.get_deref(b"S", document).and_then(Object::as_name);
            if kind.ok() != Some(b"ResetForm".as_slice()) {
                return Err(invalid);
            }
            let flags = if node.has(b"Flags") {
                node.get_deref(b"Flags", document)
                    .and_then(Object::as_i64)
                    .map_err(|_| invalid)?
            } else {
                0
            };
            if !matches!(flags, 0 | 1) {
                return Err(invalid);
            }
            let selection = selectors(document, tree, node)?;
            selectors_left = selectors_left
                .checked_sub(selection.as_ref().map_or(0, Vec::len))
                .ok_or(invalid)?;
            result.push(PdfResetStep { flags: flags as u32, selectors: selection });
        }
        if !node.has(b"Next") {
            continue;
        }
        let next = node.get_deref(b"Next", document).map_err(|_| invalid)?;
        let children = match next {
            Object::Array(array) => array.as_slice(),
            Object::Dictionary(_) => std::slice::from_ref(next),
            _ => return Err(invalid),
        };
        if children.is_empty() || children.len() > MAX_STEPS - result.len() - pending.len() {
            return Err(invalid);
        }
        *remaining = remaining.checked_sub(children.len()).ok_or(invalid)?;
        for child in children.iter().rev() {
            let (_, child) = document.dereference(child).map_err(|_| invalid)?;
            let child = child.as_dict().map_err(|_| invalid)?;
            pending.push((child, depth + 1));
        }
    }
    Ok(FormActionChain {
        resets: result,
        navigation: None,
        navigation_source_index: None,
    })
}

fn selection_bytes(entries: Option<&[PdfSubmissionSelector]>) -> usize {
    entries.unwrap_or_default().iter().map(|entry| match entry {
        PdfSubmissionSelector::Field(value) | PdfSubmissionSelector::Name(value) => value.len() + 24,
    }).sum()
}

fn describe_action(
    document: &Document,
    pages: &BTreeMap<ObjectId, usize>,
    tree: &FieldTree,
    source: Option<&Dictionary>,
    action: &mut PdfNativeFormAction,
    remaining: &mut usize,
) {
    let Some(source) = source else {
        action.diagnostic = Some(PdfFormActionProblem::InvalidAction);
        return;
    };
    action.action_type = source
        .get_deref(b"S", document)
        .and_then(Object::as_name)
        .ok()
        .filter(|name| name.len() <= 128)
        .map_or_else(|| "Unknown".into(), form::name_bytes);
    if !matches!(action.action_type.as_str(), "SubmitForm" | "ResetForm") {
        action.diagnostic = Some(PdfFormActionProblem::UnsupportedAction);
        return;
    }
    if action.action_type == "SubmitForm" {
        action.target = target(document, source);
        if action.target.is_none() {
            action.diagnostic = Some(PdfFormActionProblem::InvalidTarget);
        }
    }
    if source.has(b"Flags") {
        match source
            .get_deref(b"Flags", document)
            .and_then(Object::as_i64)
            .ok()
            .and_then(|value| u32::try_from(value).ok())
        {
            Some(flags) => action.flags = flags,
            None => action.diagnostic = Some(PdfFormActionProblem::InvalidAction),
        }
    }
    match selectors(document, tree, source) {
        Ok(selectors) => action.selectors = selectors,
        Err(problem) => action.diagnostic = Some(problem),
    }
    if source.has(b"Next") {
        if action.diagnostic.is_some() || action.action_type == "ResetForm" && action.flags > 1 {
            action.diagnostic = Some(PdfFormActionProblem::ActionChain);
            return;
        }
        let count = action.selectors.as_ref().map_or(0, Vec::len);
        match action_chain(document, pages, tree, source, count, remaining) {
            Ok(chain) => {
                action.reset_steps = chain.resets;
                action.navigation = chain.navigation;
                action.navigation_source_index = chain.navigation_source_index;
            }
            Err(problem) => action.diagnostic = Some(problem),
        }
    }
}

fn widget_actions<'doc>(
    document: &'doc Document,
    widget: &'doc Dictionary,
    owner: &'doc Dictionary,
) -> Vec<(&'static str, Option<&'doc Dictionary>)> {
    let mut actions = Vec::new();
    if widget.has(b"A") {
        actions.push(("activate", form::dict(document, widget, b"A")));
    }
    for (dictionary, descriptors) in [
        (
            widget,
            &[
                (b"D".as_slice(), "mouseDown"),
                (b"U", "mouseUp"),
                (b"E", "enter"),
                (b"X", "exit"),
                (b"Fo", "focus"),
                (b"Bl", "blur"),
                (b"PO", "pageOpen"),
                (b"PC", "pageClose"),
                (b"PV", "pageVisible"),
                (b"PI", "pageInvisible"),
            ][..],
        ),
        (
            owner,
            &[
                (b"K".as_slice(), "keystroke"),
                (b"F", "format"),
                (b"V", "validate"),
                (b"C", "calculate"),
            ][..],
        ),
    ] {
        if let Some(additional) = form::dict(document, dictionary, b"AA") {
            for &(key, event) in descriptors {
                if additional.has(key) {
                    actions.push((event, form::dict(document, additional, key)));
                }
            }
        }
    }
    actions
}

fn widget_label(
    document: &Document,
    tree: &FieldTree,
    owner: ObjectId,
    widget: &Dictionary,
) -> Result<String, PdfError> {
    let caption = form::dict(document, widget, b"MK")
        .and_then(|appearance| appearance.get_deref(b"CA", document).ok());
    if let Some(label) = caption.or_else(|| tree.inherited(document, owner, b"TU")) {
        let label = form::text(label, MAX_NAME_BYTES)?;
        if !label.is_empty() {
            return Ok(label);
        }
    }
    tree.full_name(document, owner)
}

fn inspect_actions(
    document: &Document,
    pages: &[ObjectId],
    tree: &FieldTree,
    budget: &mut usize,
) -> Result<
    (
        Vec<PdfNativeFormAction>,
        BTreeMap<ObjectId, BTreeSet<usize>>,
        BTreeMap<ObjectId, Option<usize>>,
    ),
    PdfError,
> {
    let base_url = links::document_base_url(document.catalog()?, document);
    let page_indices: BTreeMap<_, _> = pages
        .iter()
        .enumerate()
        .map(|(index, &page)| (page, index))
        .collect();
    let mut memberships = BTreeMap::<ObjectId, BTreeSet<usize>>::new();
    let mut widget_pages = BTreeMap::new();
    let mut actions = Vec::new();
    let mut seen = BTreeSet::new();
    let mut slots = MAX_PAGE_ANNOTATIONS;
    let mut remaining_steps = MAX_ACTIONS;
    for (source_index, &page) in pages.iter().enumerate() {
        let Some(annotations) = form::array(document, document.get_dictionary(page)?, b"Annots")
        else {
            continue;
        };
        form::charge(&mut slots, annotations.len())?;
        for annotation in annotations {
            let Ok((Some(id), Object::Dictionary(widget))) = document.dereference(annotation)
            else {
                continue;
            };
            let Some(&owner) = tree.widget_fields.get(&id) else {
                continue;
            };
            memberships.entry(owner).or_default().insert(source_index);
            widget_pages.entry(id).and_modify(|page| {
                if *page != Some(source_index) { *page = None; }
            }).or_insert(Some(source_index));
            let widget_flags = form::widget_flags(document, widget);
            if !form::visible_widget(widget_flags) || !seen.insert(id) {
                continue;
            }
            let found = widget_actions(document, widget, document.get_dictionary(owner)?);
            if found.is_empty() {
                continue;
            }
            let Some((bounds, rotation)) = form::screen_bounds(document, page, widget)? else {
                continue;
            };
            let label = widget_label(document, tree, owner, widget)?;
            let field_flags = tree
                .inherited(document, owner, b"Ff")
                .and_then(|value| value.as_i64().ok())
                .unwrap_or(0);
            for (event, source) in found {
                if actions.len() == MAX_ACTIONS {
                    return Err(PdfError::Limit);
                }
                let mut action = PdfNativeFormAction {
                    id: format!("{}-{event}", form::widget_name(id)),
                    source_index,
                    rotation,
                    bounds,
                    label: label.clone(),
                    coordinate_name: None,
                    action_type: String::new(),
                    event,
                    target: None,
                    base_url: base_url.clone(),
                    flags: 0,
                    selectors: None,
                    diagnostic: None,
                    reset_steps: Vec::new(),
                    navigation: None,
                    navigation_source_index: None,
                };
                describe_action(
                    document,
                    &page_indices,
                    tree,
                    source,
                    &mut action,
                    &mut remaining_steps,
                );
                if action.action_type == "SubmitForm" && action.flags & 0x14 == 0x14 {
                    let mapping = document.get_dictionary(owner)?.get_deref(b"TM", document).ok()
                        .map(|value| form::text(value, MAX_NAME_BYTES)).transpose()?;
                    action.coordinate_name = match mapping.as_deref() {
                        Some(" ") => Some(String::new()),
                        None | Some("") => Some(tree.full_name(document, owner)?).filter(|name| !name.is_empty()),
                        _ => mapping,
                    };
                }
                if action.diagnostic.is_none() {
                    if !matches!(event, "activate" | "mouseDown" | "mouseUp") {
                        action.diagnostic = Some(PdfFormActionProblem::PassiveTrigger);
                    } else if widget_flags & 64 != 0 || field_flags & 1 != 0 {
                        action.diagnostic = Some(PdfFormActionProblem::ReadOnly);
                    }
                }
                let selector_cost =
                    (if action.navigation.is_some() || action.navigation_source_index.is_some() {
                        32
                    } else {
                        0
                    }) + selection_bytes(action.selectors.as_deref())
                        + action
                            .reset_steps
                            .iter()
                            .map(|step| 32 + selection_bytes(step.selectors.as_deref()))
                            .sum::<usize>();
                form::charge(
                    budget,
                    128 + action.id.len()
                        + label.len()
                        + action.action_type.len()
                        + action.coordinate_name.as_ref().map_or(0, String::len)
                        + selector_cost
                        + action.target.as_ref().map_or(0, String::len)
                        + action.base_url.as_ref().map_or(0, String::len),
                )?;
                actions.push(action);
            }
        }
    }
    for (&id, &owner) in &tree.widget_fields {
        let widget = document.get_dictionary(id)?;
        let page = widget
            .get(b"P")
            .ok()
            .and_then(|value| document.dereference(value).ok())
            .and_then(|(id, _)| id);
        if let Some(index) = page.and_then(|page| page_indices.get(&page)) {
            memberships.entry(owner).or_default().insert(*index);
        }
    }
    Ok((actions, memberships, widget_pages))
}

fn button_exports(
    document: &Document,
    tree: &FieldTree,
    id: ObjectId,
    field: &FieldData,
    budget: &mut usize,
    remaining: &mut usize,
) -> Result<(Vec<PdfSubmissionButtonExport>, Option<String>), PdfError> {
    if !field.kind.is_button() {
        return Ok((Vec::new(), None));
    }
    let mut exports = Vec::new();
    let mut selected = None;
    for (index, &widget) in tree.widgets.get(&id).into_iter().flatten().enumerate() {
        form::charge(remaining, 1)?;
        let widget = document.get_dictionary(widget)?;
        let raw = form::widget_on_state(document, widget, field.kind, index)?;
        let state = form::name_bytes(&raw);
        let option = form::button_export(document, tree, id, index)?;
        let fdf_name = option.is_none().then(|| fdf_name(&raw)).flatten();
        let value = option.unwrap_or_else(|| state.clone());
        form::charge(
            budget,
            24 + state.len() + value.len() + fdf_name.as_ref().map_or(0, String::len),
        )?;
        if selected.is_none()
            && matches!(&field.value, PdfFormValue::Button { name: Some(name) } if *name == state)
            && widget
                .get_deref(b"AS", document)
                .and_then(Object::as_name)
                .is_ok_and(|name| name == raw.as_slice())
        {
            form::charge(budget, value.len())?;
            selected = Some(value.clone());
        }
        exports.push(PdfSubmissionButtonExport {
            state,
            value,
            fdf_name,
        });
    }
    if let PdfFormValue::Button { name: Some(state) } = &field.value
        && !exports.iter().any(|entry| &entry.state == state)
        && let Some(raw) = tree
            .inherited(document, id, b"V")
            .and_then(|value| value.as_name().ok())
    {
        form::charge(remaining, 1)?;
        let fdf_name = fdf_name(raw);
        form::charge(
            budget,
            24 + state.len() * 2 + fdf_name.as_ref().map_or(0, String::len),
        )?;
        exports.push(PdfSubmissionButtonExport {
            state: state.clone(),
            value: state.clone(),
            fdf_name,
        });
    }
    Ok((exports, selected))
}

fn fdf_name(raw: &[u8]) -> Option<String> {
    if raw.is_empty() || raw.contains(&0) {
        return None;
    }
    let mut encoded = String::with_capacity(raw.len() * 3);
    for byte in raw {
        write!(&mut encoded, "#{byte:02X}").expect("writing a String cannot fail");
    }
    Some(encoded)
}

pub(super) fn inspect(
    document: &Document,
    pages: &[ObjectId],
    tree: &FieldTree,
    cached: &mut BTreeMap<ObjectId, Option<FieldData>>,
) -> Result<PdfNativeFormSubmission, PdfError> {
    let mut budget = MAX_BYTES;
    let (actions, mut memberships, widget_pages) = inspect_actions(document, pages, tree, &mut budget)?;
    if !actions
        .iter()
        .any(|action| matches!(action.action_type.as_str(), "SubmitForm" | "ResetForm") && action.diagnostic.is_none())
    {
        return Ok(PdfNativeFormSubmission {
            actions,
            fields: Vec::new(),
        });
    }
    let parents: BTreeSet<_> = tree
        .parents
        .iter()
        .filter_map(|(id, parent)| {
            let parent = (*parent)?;
            (tree.widget_fields.get(id) != Some(&parent)).then_some(parent)
        })
        .collect();
    let mut fields = Vec::new();
    let supports_reset = actions.iter().any(|action| (action.action_type == "ResetForm" || !action.reset_steps.is_empty()) && action.diagnostic.is_none());
    let mut exports_left = form::MAX_WIDGETS;
    for &id in &tree.order {
        if tree
            .widget_fields
            .get(&id)
            .is_some_and(|owner| *owner != id)
            || parents.contains(&id)
        {
            continue;
        }
        let field = match cached.entry(id) {
            std::collections::btree_map::Entry::Occupied(entry) => entry.into_mut(),
            std::collections::btree_map::Entry::Vacant(entry) => {
                entry.insert(FieldData::new(document, tree, id)?)
            }
        };
        let Some(field) = field else {
            continue;
        };
        if field.name.is_empty() {
            continue;
        }
        let mut source_indices: Vec<_> = memberships
            .remove(&id)
            .unwrap_or_default()
            .into_iter()
            .collect();
        let mut ancestor_ids = Vec::new();
        let mut parent = tree.parents.get(&id).copied().flatten();
        while let Some(ancestor) = parent {
            ancestor_ids.push(form::field_name(ancestor));
            parent = tree.parents.get(&ancestor).copied().flatten();
        }
        form::charge(
            &mut budget,
            128 + field.name.len()
                + field.mapping_name.as_ref().map_or(0, String::len)
                + field.label.len()
                + field.value.text_bytes()
                + source_indices.len() * 8
                + ancestor_ids.iter().map(String::len).sum::<usize>(),
        )?;
        let (button_exports, selected_export_value) =
            button_exports(document, tree, id, field, &mut budget, &mut exports_left)?;
        // Only /Annots binds a widget to an editable page in the native
        // writer. /P alone is sufficient for submission, never for reset.
        let mut hidden_reset_button_pages = Vec::new();
        let hidden_reset_value = if supports_reset && !source_indices.is_empty() {
            tree.widgets.get(&id).and_then(|widgets| {
                let (value, buttons) = form::hidden_reset_value(document, widgets, field)?;
                let owners = widgets.iter().map(|id| widget_pages.get(id).copied().flatten())
                    .collect::<Option<BTreeSet<_>>>()?;
                source_indices = owners.into_iter().collect();
                hidden_reset_button_pages = buttons.iter().filter_map(|id| widget_pages[id])
                    .collect::<BTreeSet<_>>().into_iter().collect();
                Some(value)
            })
        } else { None };
        if let Some(value) = &hidden_reset_value {
            form::charge(&mut budget, 32 + value.text_bytes() + hidden_reset_button_pages.len() * 8)?;
        }
        fields.push(PdfNativeSubmissionField {
            hidden_reset_value,
            hidden_reset_button_pages,
            field_id: form::field_name(id),
            name: field.name.clone(),
            mapping_name: field.mapping_name.clone(),
            label: field.label.clone(),
            ancestor_ids,
            source_indices,
            required: field.flags & FLAG_REQUIRED != 0,
            no_export: field.flags & FLAG_NO_EXPORT != 0,
            file_select: field.flags & FLAG_FILE_SELECT != 0,
            value: field.value.clone(),
            button_exports,
            selected_export_value,
        });
    }
    Ok(PdfNativeFormSubmission { actions, fields })
}
