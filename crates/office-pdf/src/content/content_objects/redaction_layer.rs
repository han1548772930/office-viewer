//! Permanent removal of authored elements and selected image samples. Hidden records and their
//! source images must be considered even if there is no visible Do operation.
use std::collections::BTreeSet;
use std::fmt::Write;

use lopdf::content::Content;
use lopdf::{Dictionary, Document, Object, ObjectId, Stream, dictionary};

use super::{MAX_PAGE_OBJECTS, PdfContentObjectKind, PdfContentObjectSpec, object_form, write_spec, MAX_TOTAL_TEXT_BYTES, ObjectPlacement, PRIVATE_KEY, charge, clean_image_crops,
    element_stack, numbers, read_layer, read_native_image, read_spec, validate, validate_saved_stack};
use crate::content::content_image_extract;
use crate::document::page_boxes;
use crate::security::redaction;
use crate::document::page_tree::{self, PdfError};
use crate::navigation::link_write;
use crate::security::redaction_images::ImageBudget;
use crate::security::redaction_xobjects::Replacements;
use pdf_oxide::redaction::RegionSet;

pub(crate) enum AuthorHit {
    Keep,
    Remove,
    Partial,
}

struct Replacement {
    index: usize,
    source: ObjectId,
    mask: Option<ObjectId>,
    appearance: Stream,
    colour: Stream,
    alpha: Stream,
}

impl Replacement {
    fn install(mut self, document: &mut Document, replacements: &mut Replacements) -> Result<ObjectId, PdfError> {
        let image = replacements.managed_image(document, self.source, self.mask, self.colour, self.alpha)?;
        self.appearance.dict.get_mut(b"Resources")?.as_dict_mut()?
            .get_mut(b"XObject")?.as_dict_mut()?.set("Image", image);
        Ok(document.try_add_object(self.appearance)?)
    }
}

fn image_transform(appearance: &Stream, mut matrix: [f64; 6]) -> Result<[f64; 6], PdfError> {
    // The verified writer emits the crop transform then the EXIF transform.
    // Compose the serialized operands so the sample map follows the reader.
    let commands = Content::decode_strict(&appearance.content)?.operations;
    let mut count = 0;
    for op in commands.iter().filter(|op| op.operator == "cm") {
        let [a, b, c, d, e, f] = matrix;
        let mut local = [0.0; 6];
        if op.operands.len() != 6 { return Err(INVALID); }
        for (value, operand) in local.iter_mut().zip(&op.operands) { *value = operand.as_float_f64()?; }
        let [p, q, r, s, u, v] = local;
        matrix = [a*p + c*q, b*p + d*q, a*r + c*s, b*r + d*s, a*u + c*v + e, b*u + d*v + f];
        count += 1;
    }
    if count != 2 || !matrix.iter().all(|value| value.is_finite()) { return Err(INVALID); }
    Ok(matrix)
}

const INVALID: PdfError = PdfError::Invalid("Unverifiable PDF redaction author layer");
const STACK: &[u8] = b"OfficeViewerElementStack";

pub(crate) struct RedactionLayer {
    pub(crate) overlay: ObjectId,
    pub(crate) key: Vec<u8>,
    forms: Dictionary,
    records: Vec<Object>,
    content: String,
    stack: Option<String>,
    images: Vec<Replacement>,
    fragments: Vec<(usize, Stream)>,
    replacement_bytes: usize,
    removed_images: BTreeSet<ObjectId>,
}

// The private writer emits the editable body inline. An indirect string,
// dictionary or array could survive pruning via a second reachable owner.
// charge_inline has already bounded both depth and size before this walk.
fn inline_payload(value: &Object) -> bool {
    match value {
        Object::Reference(_) | Object::Stream(_) => false,
        Object::Array(items) => items.iter().all(inline_payload),
        Object::Dictionary(fields) => fields.iter().all(|(_, value)| inline_payload(value)),
        _ => true,
    }
}

pub(super) fn private_record(record: &Dictionary) -> bool {
    record.iter().all(|(key, value)| match key.as_slice() {
        b"Form" => matches!(value, Object::Reference(_)),
        b"ID" | b"Kind" | b"Bounds" | b"Angle" | b"LineWidth" | b"Text" | b"FontName"
        | b"FontSize" | b"Bold" | b"Italic" | b"Underline" | b"Strikeout" | b"TextColor"
        | b"Alignment" | b"Wrap" | b"Direction" | b"FlipX" | b"FlipY" | b"BasisRotation"
        | b"Visible" | b"Locked" | b"Fill" | b"TextBaseline" | b"TextBackgroundColor"
        | b"HorizontalScale" | b"CharSpacing" | b"AutoFit" | b"AutoFitMinHeight" | b"Stroke"
        | b"DividerStyle" | b"StructuredBody" | b"WordArt" | b"Chart" | b"ImageID"
        | b"ImageSourceType" | b"Crop" | b"ImageOpacity" | b"VisualSignature" => inline_payload(value),
        _ => false,
    })
}

impl RedactionLayer {
    pub(crate) fn plan(
        document: &Document,
        page: ObjectId,
        retired: &mut BTreeSet<ObjectId>,
        budget: &mut usize,
        remove_intersecting_objects: bool,
        image_budget: &mut ImageBudget,
        regions: &RegionSet,
        mut output_limit: usize,
        mut hit: impl FnMut([f64; 4]) -> Result<AuthorHit, PdfError>,
    ) -> Result<Option<Self>, PdfError> {
        let owner = document.get_dictionary(page)?;
        if !owner.has(PRIVATE_KEY) { return Ok(None); }
        let layer = read_layer(document, page)?.ok_or(INVALID)?;
        let metadata = owner.get(PRIVATE_KEY)?.as_dict()?;
        let original = metadata.get(b"Layer")?.as_reference()?;
        if metadata.len() != 6 || metadata.get(b"Version")?.as_i64()? != 1
            || metadata.get(b"Objects")?.as_array()?.len() != layer.objects.len()
            || metadata.get(b"Overlay")?.as_reference()? != layer.overlay
            || metadata.get(b"Resource")?.as_name()? != layer.resource_key
        {
            return Err(INVALID);
        }
        let overlay = document.get_object(layer.overlay)?.as_stream()?;
        let key = std::str::from_utf8(layer.resource_key).map_err(|_| INVALID)?;
        let command = format!("q /{key} Do Q\n");
        if overlay.get_plain_content_with_limit(command.len() + 1)? != command.as_bytes() {
            return Err(INVALID);
        }
        charge(budget, command.len())?;
        let appearance = document.get_object(original)?.as_stream()?;
        if appearance.dict.iter().any(|(key, _)| !matches!(key.as_slice(),
            b"Type" | b"Subtype" | b"FormType" | b"BBox" | b"Resources" | b"OfficeViewerLayer"
            | b"Length" | b"Filter" | b"DecodeParms"))
            || appearance.dict.get(b"FormType")?.as_i64()? != 1
        {
            return Err(INVALID);
        }
        let resources = appearance.dict.get(b"Resources")?.as_dict()?;
        let bindings = resources.get(b"XObject")?.as_dict()?;
        if resources.len() != 1 { return Err(INVALID); }
        if bindings.len() != layer.objects.len() { return Err(INVALID); }
        let bytes = appearance.get_plain_content_with_limit((*budget).min(256 * 1024))?;
        charge(budget, bytes.len())?;
        let commands = Content::decode_strict(&bytes)?.operations;
        let mut operations = commands.iter();
        let mut plan = Self {
            overlay: layer.overlay,
            key: layer.resource_key.to_vec(),
            forms: Dictionary::new(),
            records: Vec::new(),
            content: String::new(),
            stack: None,
            images: Vec::new(),
            fragments: Vec::new(),
            replacement_bytes: 0,
            removed_images: BTreeSet::new(),
        };
        let mut keep = Vec::with_capacity(layer.objects.len());
        let mut ids = BTreeSet::new();
        let mut text = MAX_TOTAL_TEXT_BYTES;
        retired.insert(original);
        retired.insert(layer.overlay);
        for (index, record) in layer.objects.iter().enumerate() {
            link_write::charge_inline(record, budget, 0)?;
            let record = record.as_dict()?;
            if !private_record(record) { return Err(INVALID); }
            let spec = read_spec(document, record)?;
            validate(&spec, &mut text)?;
            if !ids.insert(spec.id.clone()) { return Err(INVALID); }
            let placement = ObjectPlacement::new(document, page, &spec)?;
            let mut matrix = placement.matrix;
            let form_id = record.get(b"Form")?.as_reference()?;
            let name = format!("Obj{index}");
            if bindings.get(name.as_bytes())?.as_reference()? != form_id { return Err(INVALID); }
            let form = document.get_object(form_id)?.as_stream()?;
            if form.dict.get(b"Subtype")?.as_name()? != b"Form" || form.dict.has(b"Matrix") {
                return Err(INVALID);
            }
            if spec.visible {
                let save = operations.next().ok_or(INVALID)?;
                let transform = operations.next().ok_or(INVALID)?;
                let draw = operations.next().ok_or(INVALID)?;
                let restore = operations.next().ok_or(INVALID)?;
                if save.operator != "q" || !save.operands.is_empty()
                    || transform.operator != "cm" || transform.operands.len() != 6
                    || draw.operator != "Do" || draw.operands.len() != 1
                    || draw.operands[0].as_name()? != name.as_bytes()
                    || restore.operator != "Q" || !restore.operands.is_empty()
                {
                    return Err(INVALID);
                }
                for (value, operand) in matrix.iter_mut().zip(&transform.operands) {
                    let actual = operand.as_float_f64()?;
                    if !actual.is_finite() || (actual - *value).abs() > 0.001 { return Err(INVALID); }
                    *value = actual;
                }
            }
            let bbox = page_tree::box_coordinates(document, form.dict.get(b"BBox")?)?;
            let bbox = if form.dict.get(b"Resources")?.as_dict()?.has(b"Font")
                && (bbox[0] < -placement.width || bbox[1] < -placement.height)
            {
                clipped_form_bounds(form, bbox, budget)?
            } else {
                bbox
            };
            let bounds = transformed_bounds(matrix, bbox, &placement)?;
            let mut action = hit(bounds)?;
            if matches!(action, AuthorHit::Partial)
                && spec.angle.rem_euclid(90.0) != 0.0
                && regions.regions.iter().all(|area| {
                    let cut = area.bbox.map(f64::from);
                    separated_form(matrix, bbox, cut) && separated_form(placement.matrix, bbox, cut)
                })
            {
                action = AuthorHit::Keep;
            }
            if !matches!(action, AuthorHit::Keep) && spec.locked {
                return Err(PdfError::Invalid("PDF redaction covers a locked object"));
            }
            if remove_intersecting_objects && matches!(action, AuthorHit::Partial) {
                action = AuthorHit::Remove;
            }
            if matches!(action, AuthorHit::Partial) && spec.kind == PdfContentObjectKind::Rectangle {
                if spec.angle.rem_euclid(90.0) != 0.0 || (spec.stroke.is_none() && spec.fill.is_none())
                    || !spec.text.is_empty() || spec.body.is_some() || spec.chart.is_some()
                    || spec.word_art.is_some() || spec.image.is_some() { return Err(INVALID); }
                clean_image_crops::checked_appearance(document, page, &spec, None, form_id, budget)?;
                let frame = page_tree::visible_page_box(document, page)?;
                let screen = |point| page_boxes::screen_point(frame, placement.basis_rotation, point);
                let cuts = regions.regions.iter().map(|area| {
                    let [x, y, r, t] = area.bbox.map(f64::from);
                    page_boxes::enclosing(screen([x, y]), screen([r, t]))
                });
                let fragments = rectangle_paint(&spec, &placement, cuts,
                    MAX_PAGE_OBJECTS.saturating_sub(plan.records.len()))?;
                keep.push(fragments.len());
                retired.insert(form_id);
                for (part, paint) in fragments.into_iter().enumerate() {
                    let mut piece = spec.clone();
                    piece.bounds = paint.bounds;
                    piece.angle = 0.0;
                    piece.kind = paint.kind;
                    piece.fill = Some(paint.color);
                    piece.stroke = None;
                    if part > 0 {
                        piece.id = format!("{}:fragment-{part}", spec.id);
                        if !ids.insert(piece.id.clone()) { return Err(INVALID); }
                    }
                    validate(&piece, &mut text)?;
                    let placed = ObjectPlacement::new(document, page, &piece)?;
                    let appearance = object_form(document, page, &piece, &placed, None, budget)?;
                    let record = write_spec(&piece, placed.basis_rotation, form_id, budget)?;
                    let before = output_limit;
                    charge(&mut output_limit, appearance.content.len())?;
                    link_write::charge_inline(&Object::Dictionary(record.clone()), &mut output_limit, 0)?;
                    plan.replacement_bytes += before - output_limit;
                    plan.fragments.push((plan.records.len(), appearance));
                    plan.append(record, piece.visible, placed.matrix, budget)?;
                }
                continue;
            }
            keep.push(usize::from(!matches!(action, AuthorHit::Remove)));
            if matches!(action, AuthorHit::Partial) {
                let image = spec.image.as_ref().ok_or(INVALID)?;
                if spec.fill.is_some() || spec.stroke.is_some() || !spec.text.is_empty()
                    || image.visual_signature.is_some() { return Err(INVALID); }
                let native = read_native_image(document, record)?;
                let appearance = clean_image_crops::checked_appearance(document, page, &spec, Some(native), form_id, budget)?;
                let transforms = [image_transform(&appearance, matrix)?, image_transform(&appearance, placement.matrix)?];
                let (w, h) = (native.info.width as usize, native.info.height as usize);
                let (width, height) = if native.orientation >= 5 { (h, w) } else { (w, h) };
                let clip = content_image_extract::sample_clip(native, image.crop);
                if let Some(coverage) = image_budget.coverage(width, height, &transforms, clip, regions)? {
                    let before = output_limit;
                    charge(&mut output_limit, appearance.content.len())?;
                    let (colour, alpha) = content_image_extract::redact_samples(document, native,
                        &coverage, &mut output_limit)?;
                    plan.replacement_bytes += before - output_limit;
                    retired.insert(form_id);
                    retired.insert(native.id);
                    let dict = &document.get_object(native.id)?.as_stream()?.dict;
                    let mask = dict.get(b"SMask").ok().map(Object::as_reference).transpose()?;
                    if let Some(id) = mask { retired.insert(id); }
                    plan.images.push(Replacement { index: plan.records.len(), source: native.id, mask, appearance, colour, alpha });
                }
            }
            if matches!(action, AuthorHit::Remove) {
                retired.insert(form_id);
                if spec.image.is_some() {
                    let image = read_native_image(document, record)?.id;
                    retired.insert(image);
                    plan.removed_images.insert(image);
                    let dict = &document.get_object(image)?.as_stream()?.dict;
                    for key in [b"SMask".as_slice(), b"Mask"] {
                        if let Ok(Object::Reference(id)) = dict.get(key) {
                            retired.insert(*id);
                            plan.removed_images.insert(*id);
                        }
                    }
                }
                continue;
            }
            plan.append(record.clone(), spec.visible, matrix, budget)?;
        }
        if operations.next().is_some() { return Err(INVALID); }
        if owner.has(STACK) {
            let old = element_stack(document, page).ok_or(INVALID)?;
            validate_saved_stack(document, page, old)?;
            let mut slots = keep.into_iter();
            let mut remaining = String::new();
            for slot in old.chars() {
                let count = if slot == 'A' { 1 } else { slots.next().ok_or(INVALID)? };
                remaining.extend(std::iter::repeat_n(slot, count));
            }
            if slots.next().is_some() { return Err(INVALID); }
            if remaining.contains("AC") { plan.stack = Some(remaining); }
        }
        Ok(Some(plan))
    }

    fn append(&mut self, record: Dictionary, visible: bool, matrix: [f64; 6], budget: &mut usize) -> Result<(), PdfError> {
        if self.records.len() >= MAX_PAGE_OBJECTS { return Err(PdfError::Limit); }
        let name = format!("Obj{}", self.records.len());
        if visible {
            let [a, b, c, d, e, f] = matrix;
            let start = self.content.len();
            writeln!(&mut self.content,
                "q {a:.9} {b:.9} {c:.9} {d:.9} {e:.9} {f:.9} cm /{name} Do Q")
                .expect("writing to String cannot fail");
            charge(budget, self.content.len() - start)?;
        }
        self.forms.set(name.into_bytes(), record.get(b"Form")?.as_reference()?);
        self.records.push(Object::Dictionary(record));
        Ok(())
    }

    pub(crate) fn has_fragments(&self) -> bool { !self.fragments.is_empty() }

    pub(crate) fn encoded_bytes(&self) -> usize {
        if self.records.is_empty() { return 0; }
        self.replacement_bytes.saturating_add(self.content.len()).saturating_add(self.key.len()).saturating_add(b"q / Do Q\n".len())
    }

    pub(crate) fn install(
        mut self,
        document: &mut Document,
        page: ObjectId,
        contents: ObjectId,
        replacements: &mut Replacements,
    ) -> Result<(), PdfError> {
        for image in self.removed_images { replacements.remove(image)?; }
        let owner = document.get_dictionary_mut(page)?;
        owner.remove(PRIVATE_KEY);
        owner.remove(STACK);
        if self.records.is_empty() { return Ok(()); }
        if !self.images.is_empty() {
            // A newly introduced soft mask requires PDF 1.4 or later.
            let version = document.version.split_once('.').and_then(|(major, minor)| {
                Some((major.parse::<u8>().ok()?, minor.parse::<u8>().ok()?))
            });
            if version.is_none_or(|v| v < (1, 4)) { document.version = "1.4".into(); }
        }
        for (index, appearance) in self.fragments {
            let id = document.try_add_object(appearance)?;
            self.forms.set(format!("Obj{index}").into_bytes(), id);
            self.records.get_mut(index).ok_or(INVALID)?.as_dict_mut()?.set("Form", id);
        }
        for replacement in self.images {
            let index = replacement.index;
            let id = replacement.install(document, replacements)?;
            self.forms.set(format!("Obj{index}").into_bytes(), id);
            self.records.get_mut(index).ok_or(INVALID)?.as_dict_mut()?.set("Form", id);
        }
        let bbox = page_tree::visible_page_box(document, page)?;
        let layer = document.try_add_object(Stream::new(dictionary! {
            "Type" => "XObject", "Subtype" => "Form", "FormType" => 1, "BBox" => numbers(bbox),
            "Resources" => dictionary! { "XObject" => self.forms }, "OfficeViewerLayer" => "Objects",
        }, self.content.into_bytes()))?;
        let key = std::str::from_utf8(&self.key).map_err(|_| INVALID)?;
        let overlay = document.try_add_object(Stream::new(
            dictionary! { "OfficeViewerLayer" => "PageContents" },
            format!("q /{key} Do Q\n").into_bytes(),
        ))?;
        let owner = document.get_dictionary_mut(page)?;
        let resources = owner.get_mut(b"Resources")?.as_dict_mut()?;
        if !resources.has(b"XObject") { resources.set("XObject", Dictionary::new()); }
        let forms = resources.get_mut(b"XObject")?.as_dict_mut()?;
        if forms.has(&self.key) { return Err(INVALID); }
        forms.set(self.key.clone(), layer);
        owner.set("Contents", vec![Object::Reference(contents), Object::Reference(overlay)]);
        owner.set(PRIVATE_KEY.to_vec(), dictionary! {
            "Type" => "OfficeViewerObjectLayer", "Version" => 1, "Overlay" => overlay,
            "Layer" => layer, "Resource" => Object::Name(self.key), "Objects" => self.records,
        });
        if let Some(stack) = self.stack {
            owner.set(STACK.to_vec(), Object::string_literal(stack.into_bytes()));
        }
        Ok(())
    }
}

struct PaintFragment {
    kind: PdfContentObjectKind,
    bounds: [f64; 4],
    color: [f64; 3],
}

// Convert the verified writer's round-joined stroke into four strips and four
// discs. Never stroke a cut edge: that would put paint back inside the removal.
fn rectangle_paint(
    spec: &PdfContentObjectSpec,
    placement: &ObjectPlacement,
    cuts: impl Iterator<Item = [f64; 4]> + Clone,
    limit: usize,
) -> Result<Vec<PaintFragment>, PdfError> {
    let [x0, y0, x1, y1] = spec.bounds;
    let sx = (x1 - x0) / placement.width;
    let sy = (y1 - y0) / placement.height;
    let (w, h) = if spec.angle.rem_euclid(180.0) == 0.0 {
        (placement.width, placement.height)
    } else {
        (placement.height, placement.width)
    };
    let (x, y) = ((x0 + x1) * 0.5, (y0 + y1) * 0.5);
    let (left, right) = (x - w * sx * 0.5, x + w * sx * 0.5);
    let (top, bottom) = (y - h * sy * 0.5, y + h * sy * 0.5);
    let mut result = Vec::new();
    let mut boxes = Vec::with_capacity(5);
    let mut inset = [0.0; 2];
    if let Some(color) = spec.stroke {
        let width = spec.line_width / placement.user_unit;
        // A zero-width stroke is device dependent, so it cannot be flattened.
        if width < 0.000001 || !width.is_finite() {
            return Err(INVALID);
        }
        let (dx, dy) = (width * sx * 0.5, width * sy * 0.5);
        inset = [dx, dy];
        for cx in [left, right] {
            boxes.push(([cx - dx, top, cx + dx, bottom], color));
            for cy in [top, bottom] {
                let bounds = [cx - dx, cy - dy, cx + dx, cy + dy];
                let pieces = redaction::rectangle_fragments(bounds, cuts.clone(), limit)?;
                if pieces.is_empty() {
                    continue;
                }
                // Partial circular arcs have no lossless editable representation.
                if pieces.as_slice() != [bounds] {
                    return Err(INVALID);
                }
                if result.len() >= limit {
                    return Err(PdfError::Limit);
                }
                result.push(PaintFragment { kind: PdfContentObjectKind::Ellipse, bounds, color });
            }
        }
        for cy in [top, bottom] {
            boxes.push(([left, cy - dy, right, cy + dy], color));
        }
    }
    let [dx, dy] = inset;
    if let Some(color) = spec.fill {
        if left + dx < right - dx && top + dy < bottom - dy {
            boxes.push(([left + dx, top + dy, right - dx, bottom - dy], color));
        }
    }
    for (bounds, color) in boxes {
        let remaining = limit.checked_sub(result.len()).ok_or(PdfError::Limit)?;
        let pieces = redaction::rectangle_fragments(bounds, cuts.clone(), remaining)?;
        for bounds in pieces {
            result.push(PaintFragment { kind: PdfContentObjectKind::Rectangle, bounds, color });
        }
    }
    Ok(result)
}

// A rotated text form can have an oversized extraction box. Only narrow
// its paint bounds when a single rectangular clip survives the entire form.
fn clipped_form_bounds(
    form: &Stream,
    outer: [f64; 4],
    budget: &mut usize,
) -> Result<[f64; 4], PdfError> {
    let bytes = form.get_plain_content_with_limit(*budget)?;
    charge(budget, bytes.len())?;
    let operations = Content::decode_strict(&bytes)?.operations;
    let [save, rect, clip, finish, body @ .., restore] = operations.as_slice() else {
        return Ok(outer);
    };
    if save.operator != "q" || rect.operator != "re" || clip.operator != "W"
        || finish.operator != "n" || restore.operator != "Q"
        || [save, clip, finish, restore].iter().any(|op| !op.operands.is_empty())
    {
        return Ok(outer);
    }
    let mut depth = 0usize;
    for op in body {
        match op.operator.as_str() {
            "q" => depth += 1,
            "Q" => depth = depth.checked_sub(1).ok_or(INVALID)?,
            _ => (),
        }
    }
    let [x, y, w, h] = rect.operands.as_slice() else { return Err(INVALID) };
    let (x, y) = (x.as_float_f64()?, y.as_float_f64()?);
    let bounds = [x, y, x + w.as_float_f64()?, y + h.as_float_f64()?];
    if depth != 0 || !bounds.iter().all(|number| number.is_finite()) || x < outer[0]
        || y < outer[1] || bounds[2] > outer[2] || bounds[3] > outer[3]
    {
        return Err(INVALID);
    }
    Ok(bounds)
}

// The axis-aligned test in hit() includes empty corners of rotated forms.
// A strict separating axis must hold for both persisted and author matrices.
fn separated_form(
    [a, b, c, d, e, f]: [f64; 6],
    [left, bottom, right, top]: [f64; 4],
    [x, y, r, t]: [f64; 4],
) -> bool {
    let project = |[u, v]: [f64; 2]| [a * u + c * v + e, b * u + d * v + f];
    let shape = [[left, bottom], [right, bottom], [right, top], [left, top]].map(project);
    let mark = [[x, y], [r, y], [r, t], [x, t]];
    [[1.0, 0.0], [0.0, 1.0], [-b, a], [-d, c]]
        .into_iter()
        .any(|[i, j]| {
            let length = i.hypot(j);
            if !length.is_finite() || length <= 1e-12 {
                return false;
            }
            let range = |points: [[f64; 2]; 4]| {
                let values = points.map(|[u, v]| (i * u + j * v) / length);
                (
                    values.into_iter().fold(f64::INFINITY, f64::min),
                    values.into_iter().fold(f64::NEG_INFINITY, f64::max),
                )
            };
            let (start, end) = range(shape);
            let (near, far) = range(mark);
            end + 0.001 < near || far + 0.001 < start
        })
}

#[cfg(test)]
mod overlap_tests {
    #[test]
    fn empty_corner_is_separate_but_touching_edges_are_not() {
        let matrix = [1., 1., -1., 1., 10., 0.];
        let bbox = [0., 0., 10., 10.];
        assert!(
            super::separated_form(matrix, bbox, [0., 0., 3., 3.]),
            "empty bounding corner"
        );
        assert!(
            !super::separated_form(matrix, bbox, [0., 0., 5., 5.]),
            "touching edge"
        );
        assert!(
            !super::separated_form(matrix, bbox, [9., 9., 11., 11.]),
            "inside"
        );
    }
}

fn transformed_bounds(
    matrix: [f64; 6],
    bbox: [f64; 4],
    placement: &ObjectPlacement,
) -> Result<[f64; 4], PdfError> {
    let [left, bottom, right, top] = bbox;
    if left > 0.001 || bottom > 0.001 || right + 0.001 < placement.width
        || top + 0.001 < placement.height
    {
        return Err(INVALID);
    }
    let mut bounds = [f64::INFINITY, f64::INFINITY, f64::NEG_INFINITY, f64::NEG_INFINITY];
    // Include both the persisted drawing matrix and the editable record, which
    // may have been rounded independently by the PDF number serializer.
    for [a, b, c, d, e, f] in [matrix, placement.matrix] {
        for x in [left, right] {
            for y in [bottom, top] {
                let (x, y) = (a * x + c * y + e, b * x + d * y + f);
                if !x.is_finite() || !y.is_finite() { return Err(INVALID); }
                bounds[0] = bounds[0].min(x);
                bounds[1] = bounds[1].min(y);
                bounds[2] = bounds[2].max(x);
                bounds[3] = bounds[3].max(y);
            }
        }
    }
    Ok(bounds)
}
