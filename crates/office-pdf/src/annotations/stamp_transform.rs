//! Rubber stamp placement in native page coordinates. Only the form invocation
//! changes for an imported stamp. Source streams may be shared across pages.

use std::collections::BTreeMap;

use lopdf::{Dictionary, Document, Object, ObjectId, Stream, dictionary};

use super::annotation::{self, PdfAnnotationFrame, WriteBudget};
use crate::document::page_tree::{self, PdfError};

const SOURCE: &[u8] = b"OfficeViewerStampSourceAP";
const MAX_STATES: usize = 256;

#[derive(Clone, Copy)]
pub(super) struct Placement {
    size: [f64; 2],
    // Rotation in Y-up user space after reflecting in the displayed axes.
    linear: [f64; 4],
    envelope: [f64; 2],
}

impl Placement {
    pub(super) fn new(
        frame: PdfAnnotationFrame,
        rotation: i32,
        basis: [f64; 4],
        rect: [f64; 4],
    ) -> Result<Self, PdfError> {
        let (flip_x, flip_y) = if rotation % 180 == 0 {
            (frame.flip_x, frame.flip_y)
        } else {
            (frame.flip_y, frame.flip_x)
        };
        let (sin, cos) = frame.angle.to_radians().sin_cos();
        let sx = if flip_x { -1.0 } else { 1.0 };
        let sy = if flip_y { -1.0 } else { 1.0 };
        let w = basis[2] - basis[0];
        let h = basis[3] - basis[1];
        let envelope = [w * cos.abs() + h * sin.abs(), w * sin.abs() + h * cos.abs()];
        for axis in 0..2 {
            let projected = rect[axis + 2] - rect[axis];
            let shift = rect[axis + 2] + rect[axis] - basis[axis + 2] - basis[axis];
            let tolerance = 1e-6 * envelope[axis].max(1.0);
            if !projected.is_finite() || !shift.is_finite() || !envelope[axis].is_finite()
                || (projected - envelope[axis]).abs() > tolerance || shift.abs() > tolerance
            {
                return Err(PdfError::Invalid("Inconsistent PDF stamp placement"));
            }
        }
        Ok(Self {
            size: [w, h],
            linear: [sx * cos, -sx * sin, sy * sin, sy * cos],
            envelope,
        })
    }

    pub(super) fn size(self) -> [f64; 2] {
        self.size
    }

    // ISO 32000-1 12.5.5: fit the appearance's Matrix-transformed BBox before
    // applying the annotation transform. The inner Do applies its own Matrix.
    fn fit(self, [l, b, r, t]: [f64; 4]) -> Result<[f64; 6], PdfError> {
        if r <= l || t <= b {
            return Err(PdfError::Invalid("Empty PDF stamp appearance"));
        }
        let [w, h] = self.size;
        let [a, b1, c, d] = self.linear;
        let x = w / (r - l);
        let y = h / (t - b);
        let e = (self.envelope[0] - a * x * (r + l) - c * y * (t + b)) / 2.0;
        let f = (self.envelope[1] - b1 * x * (r + l) - d * y * (t + b)) / 2.0;
        let matrix = [a * x, b1 * x, c * y, d * y, e, f];
        if matrix.iter().any(|v| !v.is_finite() || v.abs() > 1e12) || x < 1e-10 || y < 1e-10 {
            return Err(PdfError::Invalid("Invalid PDF stamp appearance scale"));
        }
        Ok(matrix)
    }

    pub(super) fn preset(self, stream: &mut Stream) -> Result<(), PdfError> {
        let [w, h] = self.size;
        let [a, b, c, d, e, f] = self.fit([0.0, 0.0, w, h])?;
        let matrix = stream.dict.get(b"Matrix")?.as_array()?;
        let [u, v, s, t, x, y] = matrix.as_slice() else {
            return Err(PdfError::Invalid("Invalid preset stamp matrix"));
        };
        let (u, v) = (u.as_float_f64()?, v.as_float_f64()?);
        let (s, t) = (s.as_float_f64()?, t.as_float_f64()?);
        let (x, y) = (x.as_float_f64()?, y.as_float_f64()?);
        let combined = [a*u+c*v, b*u+d*v, a*s+c*t, b*s+d*t, a*x+c*y+e, b*x+d*y+f];
        stream.dict.set("Matrix", combined.map(Object::Real).to_vec());
        Ok(())
    }

    fn wrap(
        self,
        document: &Document,
        source: &Object,
        objects: &mut BTreeMap<ObjectId, Object>,
        budget: &mut WriteBudget,
    ) -> Result<ObjectId, PdfError> {
        let (reference, value) = document.dereference(source)?;
        let reference = reference.ok_or(PdfError::Invalid("Missing stamp form reference"))?;
        let bbox = transformed_box(document, &value.as_stream()?.dict)?;
        let [a, b, c, d, e, f] = self.fit(bbox)?;
        let body = format!(
            "q\n{a:.14} {b:.14} {c:.14} {d:.14} {e:.14} {f:.14} cm\n/Original Do\nQ\n"
        );
        annotation::charge(&mut budget.ap_bytes, body.len())?;
        annotation::charge(&mut budget.copy_bytes, 512)?;
        let id = budget.object_id()?;
        let [w, h] = self.envelope;
        let wrapper = Stream::new(dictionary! {
            "Type" => "XObject", "Subtype" => "Form", "FormType" => 1,
            "BBox" => [0.0, 0.0, w, h].map(Object::Real).to_vec(),
            "Resources" => dictionary! { "XObject" => dictionary! { "Original" => reference } },
        }, body.into_bytes());
        objects.insert(id, wrapper.into());
        Ok(id)
    }
}

pub(crate) fn transformed_box(document: &Document, dict: &Dictionary) -> Result<[f64; 4], PdfError> {
    let [l, b, r, t] = page_tree::box_coordinates(document, dict.get(b"BBox")?)?;
    if l >= r || b >= t {
        return Err(PdfError::Invalid("Empty stamp BBox"));
    }
    if !dict.has(b"Matrix") {
        return Ok([l, b, r, t]);
    }
    let entries = dict.get_deref(b"Matrix", document)?.as_array()?;
    if entries.len() != 6 {
        return Err(PdfError::Invalid("Invalid stamp form Matrix"));
    }
    let mut matrix = [0.0; 6];
    for (value, entry) in matrix.iter_mut().zip(entries) {
        *value = document.dereference(entry)?.1.as_float_f64()?;
    }
    let [a, v, c, d, x, y] = matrix;
    if !matrix.iter().all(|value| value.is_finite()) || a * d == v * c {
        return Err(PdfError::Invalid("Degenerate stamp form Matrix"));
    }
    let cx = a * (l + r) + c * (b + t) + 2.0 * x;
    let cy = v * (l + r) + d * (b + t) + 2.0 * y;
    let w = a.abs() * (r - l) + c.abs() * (t - b);
    let h = v.abs() * (r - l) + d.abs() * (t - b);
    Ok([(cx - w) / 2.0, (cy - h) / 2.0, (cx + w) / 2.0, (cy + h) / 2.0])
}

/// Reject missing or unusable appearance states before offering a transform.
/// Rect-only moves can still preserve those annotations verbatim.
pub(super) fn supports_transform(document: &Document, original: &Dictionary) -> bool {
    let key = if original.has(b"OfficeViewerAnnotationFrame") && original.has(SOURCE) {
        SOURCE
    } else {
        b"AP"
    };
    let Ok(Object::Dictionary(ap)) = original.get_deref(key, document) else {
        return false;
    };
    let valid = |source: &Object| {
        let Ok((Some(_), Object::Stream(form))) = document.dereference(source) else {
            return false;
        };
        transformed_box(document, &form.dict).is_ok_and(|[l, b, r, t]| {
            r > l && t > b && [l, b, r, t].iter().all(|v| v.is_finite())
        })
    };
    for key in [b"N", b"R", b"D"] {
        if key != b"N" && !ap.has(key) {
            continue;
        }
        let Ok(source) = ap.get(key) else { return false };
        if let Ok((_, Object::Dictionary(states))) = document.dereference(source) {
            if states.is_empty() || states.len() > MAX_STATES
                || !states.iter().all(|(_, stream)| valid(stream))
            {
                return false;
            }
        } else if !valid(source) {
            return false;
        }
    }
    true
}

// Keep the pristine AP for absolute edits after reopening and for resetting to
// identity. Every state, including rollover and pressed, keeps its source stream.
pub(super) fn imported(
    document: &Document,
    original: &mut Dictionary,
    placement: Option<Placement>,
    objects: &mut BTreeMap<ObjectId, Object>,
    budget: &mut WriteBudget,
) -> Result<(), PdfError> {
    if original.has(b"OfficeViewerAnnotationFrame") {
        if let Some(pristine) = original.remove(SOURCE) {
            original.set("AP", pristine);
        }
    }
    let Some(placement) = placement else { return Ok(()) };
    let ap = original.get_deref(b"AP", document)?.as_dict()?;
    let mut copy = annotation::copy_dictionary(ap, &mut budget.copy_bytes)?;
    for key in [b"N", b"R", b"D"] {
        if key != b"N" && !ap.has(key) {
            continue;
        }
        let source = ap.get(key)?;
        let value = document.dereference(source)?.1;
        if let Object::Dictionary(states) = value {
            if states.is_empty() || states.len() > MAX_STATES {
                return Err(PdfError::Limit);
            }
            let mut transformed = Dictionary::new();
            for (state, stream) in states.iter() {
                annotation::charge(&mut budget.copy_bytes, state.len())?;
                let id = placement.wrap(document, stream, objects, budget)?;
                transformed.set(state.clone(), id);
            }
            copy.set(key.to_vec(), transformed);
        } else {
            copy.set(key.to_vec(), placement.wrap(document, source, objects, budget)?);
        }
    }
    let pristine = original.remove(b"AP").ok_or(PdfError::Invalid("Missing stamp AP"))?;
    original.set(SOURCE.to_vec(), pristine);
    original.set("AP", copy);
    Ok(())
}
