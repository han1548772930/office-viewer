//! ISO 32000-1 §8.11.4.3. Project each configuration onto surviving OCGs.
//! A layer used by another view must never be silently destroyed.
use std::collections::{BTreeMap, BTreeSet};
use std::mem::size_of;

use lopdf::{Dictionary, Document, Object, ObjectId};

use super::{MAX_DEPTH, MAX_GROUPS};
use crate::document::page_tree::PdfError;

pub(super) fn view_intent(document: &Document, owner: &Dictionary) -> Result<bool, PdfError> {
    if !owner.has(b"Intent") { return Ok(true); }
    let intent = owner.get_deref(b"Intent", document)?;
    Ok(match intent {
        Object::Array(values) if values.len() == 1 => values[0].as_name()? == b"View",
        Object::Name(value) => value.as_slice() == b"View",
        _ => false,
    })
}

struct Projection<'a> {
    document: &'a Document,
    states: &'a BTreeMap<ObjectId, bool>,
    remaining: &'a mut usize,
}

impl Projection<'_> {
    fn reserve(&mut self, count: usize) -> Result<(), PdfError> {
        let bytes = count.checked_mul(size_of::<Object>()).ok_or(PdfError::Limit)?;
        *self.remaining = (*self.remaining).checked_sub(bytes).ok_or(PdfError::Limit)?;
        Ok(())
    }

    fn visible(&self, id: ObjectId) -> Result<bool, PdfError> {
        self.states.get(&id).copied().ok_or(PdfError::Invalid("Unknown PDF configuration layer"))
    }

    fn text(&mut self, value: &Object) -> Result<Object, PdfError> {
        let len = value.as_str()?.len();
        *self.remaining = (*self.remaining).checked_sub(len).ok_or(PdfError::Limit)?;
        Ok(value.clone())
    }

    fn members(&mut self, values: &[Object], seen: &mut BTreeSet<ObjectId>) -> Result<Vec<Object>, PdfError> {
        if values.len() > MAX_GROUPS { return Err(PdfError::Limit); }
        self.reserve(values.len())?;
        let mut output = Vec::new();
        for value in values {
            let id = value.as_reference()?;
            if !seen.insert(id) { return Err(PdfError::Invalid("Duplicate PDF configuration member")); }
            if self.visible(id)? { output.push(Object::Reference(id)); }
        }
        Ok(output)
    }

    fn validate_context(&mut self, name: &[u8], entry: &Dictionary) -> Result<(), PdfError> {
        let document = self.document;
        let invalid = || PdfError::Invalid("Invalid PDF contextual usage");
        match name {
            b"Zoom" => {
                if !entry.has(b"min") && !entry.has(b"max") { return Err(invalid()); }
                let min = if entry.has(b"min") { entry.get_deref(b"min", document)?.as_float()? } else { 0.0 };
                if !min.is_finite() || min < 0.0 { return Err(invalid()); }
                if entry.has(b"max") {
                    let max = entry.get_deref(b"max", document)?.as_float()?;
                    if !max.is_finite() || max <= min { return Err(invalid()); }
                }
            }
            b"Language" => {
                if entry.get_deref(b"Lang", document)?.as_str()?.is_empty()
                    || entry.has(b"Preferred") && !matches!(entry.get_deref(b"Preferred", document)?.as_name()?, b"ON" | b"OFF")
                { return Err(invalid()); }
            }
            b"User" => {
                if !matches!(entry.get_deref(b"Type", document)?.as_name()?, b"Ind" | b"Ttl" | b"Org") { return Err(invalid()); }
                match entry.get_deref(b"Name", document)? {
                    Object::String(value, _) if !value.is_empty() => {}
                    Object::Array(values) if !values.is_empty() && values.len() <= MAX_GROUPS => {
                        self.reserve(values.len())?;
                        for value in values {
                            if document.dereference(value)?.1.as_str()?.is_empty() { return Err(invalid()); }
                        }
                    }
                    _ => return Err(invalid()),
                }
            }
            _ => return Err(invalid()),
        }
        Ok(())
    }

    // ISO 32000-1 tables 102–103. Apply the category, which can differ from the
    // event. Never infer a hidden state from the current screen or locale.
    fn applications(&mut self, rules: &[Object], potentially_on: &mut BTreeSet<ObjectId>) -> Result<Vec<Object>, PdfError> {
        let document = self.document;
        self.reserve(rules.len())?;
        let mut output = Vec::new();
        // §8.11.4.4: repeated applications for one event are conjunctive. An
        // unconditional OFF dominates a variable recommendation in that event,
        // but never a recommendation for another event (e.g. Print vs View).
        let mut recommendations = BTreeMap::new();
        for rule in rules {
            let rule = document.dereference(rule)?.1.as_dict()?;
            let event = rule.get_deref(b"Event", document)?.as_name()?;
            if !matches!(event, b"View" | b"Print" | b"Export") {
                return Err(PdfError::Invalid("Unknown PDF usage event"));
            }
            let categories = rule.get_deref(b"Category", document)?.as_array()?;
            if categories.is_empty() || categories.len() > 6 {
                return Err(PdfError::Invalid("Unsupported PDF usage categories"));
            }
            self.reserve(categories.len() + 4)?;
            let mut keys = Vec::new();
            for value in categories {
                let name = document.dereference(value)?.1.as_name()?;
                let state_key = match name {
                    b"View" => b"ViewState".as_slice(),
                    b"Print" => b"PrintState",
                    b"Export" => b"ExportState",
                    b"Zoom" | b"User" | b"Language" => b"",
                    _ => return Err(PdfError::Invalid("Unsupported PDF usage category")),
                };
                if keys.contains(&(name, state_key)) { return Err(PdfError::Invalid("Repeated PDF usage category")); }
                keys.push((name, state_key));
            }
            if !rule.has(b"OCGs") { continue; }
            let groups = rule.get_deref(b"OCGs", document)?.as_array()?;
            let kept = self.members(groups, &mut BTreeSet::new())?;
            // Language matching is relative to all OCGs in this application.
            // Removing even an OFF entry may change exact/partial matches.
            if !kept.is_empty() && groups.len() != kept.len()
                && keys.iter().any(|(name, _)| *name == b"Language")
            {
                return Err(PdfError::Invalid("Cannot change PDF language matching population"));
            }
            for group in groups {
                let id = group.as_reference()?;
                let hidden = !self.visible(id)?;
                let dynamic = keys.iter().any(|(_, state)| state.is_empty());
                let layer = document.get_dictionary(id)?;
                if !layer.has(b"Usage") {
                    if hidden && dynamic {
                        return Err(PdfError::Invalid("Missing dynamic PDF layer usage"));
                    }
                    continue;
                }
                let usage = layer.get_deref(b"Usage", document)?.as_dict()?;
                let mut recommendation = None;
                for &(name, state_key) in &keys {
                    if !usage.has(name) {
                        if hidden && state_key.is_empty() {
                            return Err(PdfError::Invalid("Missing contextual PDF usage category"));
                        }
                        continue;
                    }
                    let entry = usage.get_deref(name, document)?.as_dict()?;
                    if state_key.is_empty() {
                        self.validate_context(name, entry)?;
                        // Keep the usage dictionary on its original surviving group.
                        // Test radio conflicts against the possibility of ON, without
                        // permanently evaluating a viewer-dependent predicate.
                        recommendation = Some(recommendation.unwrap_or(true));
                        continue;
                    }
                    if name == b"Print" && !entry.has(state_key) { continue; }
                    let on = match entry.get_deref(state_key, document)?.as_name()? {
                        b"ON" => true,
                        b"OFF" => false,
                        _ => return Err(PdfError::Invalid("Invalid PDF usage state")),
                    };
                    recommendation = Some(recommendation.unwrap_or(true) && on);
                }
                if let Some(on) = recommendation {
                    self.reserve(1)?;
                    let possible = recommendations.entry((id, event)).or_insert(true);
                    *possible &= on;
                }
            }
            if !kept.is_empty() {
                let mut projected = Dictionary::new();
                projected.set("Event", Object::Name(event.to_vec()));
                projected.set("Category", keys.iter().map(|(key, _)| Object::Name(key.to_vec())).collect::<Vec<_>>());
                projected.set("OCGs", kept);
                output.push(Object::Dictionary(projected));
            }
        }
        for ((id, _), on) in recommendations {
            if !on { continue; }
            if !self.visible(id)? {
                return Err(PdfError::Invalid("PDF usage requires a hidden layer"));
            }
            potentially_on.insert(id);
        }
        Ok(output)
    }

    fn order(&mut self, values: &[Object], seen: &mut BTreeSet<ObjectId>, depth: usize) -> Result<Vec<Object>, PdfError> {
        if depth > MAX_DEPTH { return Err(PdfError::Limit); }
        self.reserve(values.len())?;
        let mut output = Vec::new();
        let mut previous = None;
        let mut heading = None;
        for (index, value) in values.iter().enumerate() {
            if let Object::Reference(id) = value && self.states.contains_key(id) {
                if !seen.insert(*id) { return Err(PdfError::Invalid("Duplicate PDF layer order entry")); }
                let visible = self.visible(*id)?;
                previous = Some(visible);
                if visible { output.push(Object::Reference(*id)); }
                continue;
            }
            let document = self.document;
            let (_, resolved) = document.dereference(value)?;
            if index == 0 && depth != 0 && matches!(resolved, Object::String(..)) {
                heading = Some(self.text(resolved)?);
                continue;
            }
            let children = resolved.as_array()?;
            let labeled = match children.first() {
                Some(first) => matches!(document.dereference(first)?.1, Object::String(..)),
                None => false,
            };
            let subtree = self.order(children, seen, depth + 1)?;
            if !subtree.is_empty() {
                if !labeled && previous != Some(true) {
                    return Err(PdfError::Invalid("Cannot reparent visible PDF sublayers"));
                }
                output.push(Object::Array(subtree));
            }
            previous = None;
        }
        if !output.is_empty() && let Some(label) = heading { output.insert(0, label); }
        Ok(output)
    }
}

pub(super) fn project(
    document: &Document,
    config: &Dictionary,
    states: &BTreeMap<ObjectId, bool>,
    remaining: &mut usize,
    alternate: bool,
) -> Result<Dictionary, PdfError> {
    if !view_intent(document, config)? {
        return Err(PdfError::Invalid("Unsupported dynamic PDF layer configuration"));
    }
    let mut projection = Projection { document, states, remaining };
    projection.reserve(12)?;
    let mut output = Dictionary::new();
    for key in [b"Name".as_slice(), b"Creator"] {
        if config.has(key) { output.set(key, projection.text(config.get_deref(key, document)?)?); }
    }
    if config.has(b"ListMode") {
        let mode = config.get_deref(b"ListMode", document)?.as_name()?;
        if mode != b"AllPages" && mode != b"VisiblePages" { return Err(PdfError::Invalid("Invalid PDF layer list mode")); }
        output.set("ListMode", Object::Name(mode.to_vec()));
    }
    let mut potentially_on = BTreeSet::new();
    let mut disabled_in_view = BTreeSet::new();
    let mut base_on = true;
    if alternate {
        let base = if config.has(b"BaseState") { config.get_deref(b"BaseState", document)?.as_name()? } else { b"ON" };
        if base != b"ON" && base != b"OFF" && base != b"Unchanged" { return Err(PdfError::Invalid("Invalid alternate PDF layer state")); }
        base_on = base != b"OFF";
        output.set("BaseState", Object::Name(base.to_vec()));
        let mut overrides = BTreeSet::new();
        let mut disabled = 0;
        for key in [b"ON".as_slice(), b"OFF"] {
            if !config.has(key) { continue; }
            let values = config.get_deref(key, document)?.as_array()?;
            let kept = projection.members(values, &mut overrides)?;
            if key == b"ON" && values.len() != kept.len() {
                return Err(PdfError::Invalid("Alternate PDF view needs hidden layer"));
            }
            if key == b"OFF" {
                disabled = values.len() - kept.len();
                for item in &kept { disabled_in_view.insert(item.as_reference()?); }
            } else {
                for item in &kept { potentially_on.insert(item.as_reference()?); }
            }
            output.set(key, kept);
        }
        if base_on && states.values().filter(|on| !**on).count() != disabled {
            return Err(PdfError::Invalid("Alternate PDF view enables a hidden layer"));
        }
    } else {
        output.set("BaseState", "ON");
    }
    if config.has(b"AS") {
        let rules = config.get_deref(b"AS", document)?.as_array()?;
        output.set("AS", projection.applications(rules, &mut potentially_on)?);
    }
    if config.has(b"Locked") {
        let locked = projection.members(config.get_deref(b"Locked", document)?.as_array()?, &mut BTreeSet::new())?;
        output.set("Locked", locked);
    }
    if config.has(b"Order") {
        let order = projection.order(config.get_deref(b"Order", document)?.as_array()?, &mut BTreeSet::new(), 0)?;
        output.set("Order", order);
    }
    if config.has(b"RBGroups") {
        let rows = config.get_deref(b"RBGroups", document)?.as_array()?;
        projection.reserve(rows.len())?;
        let mut groups = Vec::new();
        for row in rows {
            let (_, row) = document.dereference(row)?;
            let members = projection.members(row.as_array()?, &mut BTreeSet::new())?;
            let mut active = false;
            for item in &members {
                let id = item.as_reference()?;
                if potentially_on.contains(&id) || base_on && !disabled_in_view.contains(&id) {
                    if active { return Err(PdfError::Invalid("Conflicting PDF radio group state")); }
                    active = true;
                }
            }
            if members.len() > 1 { groups.push(Object::Array(members)); }
        }
        output.set("RBGroups", groups);
    }
    Ok(output)
}
