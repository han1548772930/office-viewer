//! Permanent removal of complete authored elements. Hidden records and their
//! source images must be considered even if there is no visible Do operation.
use super::*;

const INVALID: PdfError = PdfError::Invalid("Unverifiable PDF redaction author layer");
const STACK: &[u8] = b"OfficeViewerElementStack";

pub(crate) struct RedactionLayer {
    pub(crate) overlay: ObjectId,
    pub(crate) key: Vec<u8>,
    forms: Dictionary,
    records: Vec<Object>,
    content: String,
    stack: Option<String>,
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

fn private_record(record: &Dictionary) -> bool {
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
        mut remove: impl FnMut([f64; 4]) -> Result<bool, PdfError>,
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
            let bounds = transformed_bounds(matrix, bbox, &placement)?;
            let removed = remove(bounds)?;
            keep.push(!removed);
            if removed {
                if spec.locked { return Err(PdfError::Invalid("PDF redaction covers a locked object")); }
                retired.insert(form_id);
                if spec.image.is_some() {
                    let image = read_native_image(document, record)?.id;
                    retired.insert(image);
                    let dict = &document.get_object(image)?.as_stream()?.dict;
                    for key in [b"SMask".as_slice(), b"Mask"] {
                        if let Ok(Object::Reference(id)) = dict.get(key) { retired.insert(*id); }
                    }
                }
                continue;
            }
            let name = format!("Obj{}", plan.records.len());
            if spec.visible {
                let [a, b, c, d, e, f] = matrix;
                let start = plan.content.len();
                writeln!(&mut plan.content,
                    "q {a:.9} {b:.9} {c:.9} {d:.9} {e:.9} {f:.9} cm /{name} Do Q")
                    .expect("writing to String cannot fail");
                charge(budget, plan.content.len() - start)?;
            }
            plan.forms.set(name.as_bytes().to_vec(), form_id);
            plan.records.push(Object::Dictionary(record.clone()));
        }
        if operations.next().is_some() { return Err(INVALID); }
        if owner.has(STACK) {
            let old = element_stack(document, page).ok_or(INVALID)?;
            validate_saved_stack(document, page, old)?;
            let mut slots = keep.into_iter();
            let remaining: String = old.chars().filter(|&slot| {
                slot == 'A' || slots.next().unwrap_or(false)
            }).collect();
            if remaining.contains("AC") { plan.stack = Some(remaining); }
        }
        Ok(Some(plan))
    }

    pub(crate) fn encoded_bytes(&self) -> usize {
        if self.records.is_empty() { return 0; }
        self.content.len().saturating_add(self.key.len()).saturating_add(b"q / Do Q\n".len())
    }

    pub(crate) fn install(
        self,
        document: &mut Document,
        page: ObjectId,
        contents: ObjectId,
    ) -> Result<(), PdfError> {
        let owner = document.get_dictionary_mut(page)?;
        owner.remove(PRIVATE_KEY);
        owner.remove(STACK);
        if self.records.is_empty() { return Ok(()); }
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
