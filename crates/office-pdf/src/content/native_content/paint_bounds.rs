//! Physical edges of simple opaque native marks. The current path is separate
//! from the graphics state and survives a q/Q pair and stream boundaries.
use lopdf::content::Operation;

use super::{numeric, point};
use crate::document::page_boxes;

#[derive(Default)]
pub(super) struct PaintBounds {
    bounds: Option<[f64; 4]>,
    rectangle: Option<[f64; 4]>,
    complex_path: bool,
    disabled: bool,
}

impl PaintBounds {
    pub(super) fn finish(self) -> Option<[f64; 4]> {
        if self.disabled { None } else { self.bounds }
    }

    pub(super) fn observe(&mut self, op: &Operation, transform: [f64; 6], frame: [f64; 4]) {
        if self.disabled { return; }
        match op.operator.as_str() {
            // These operations can suppress a mark or alter its coverage.
            "gs" | "W" | "W*" | "BDC" | "scn" | "Tr" => self.disabled = true,
            "re" => {
                if self.rectangle.is_some() { self.complex_path = true; }
                let [x, y, w, h] = op.operands.as_slice() else {
                    self.disabled = true;
                    return;
                };
                if let (Some(x), Some(y), Some(w), Some(h)) = (numeric(x), numeric(y), numeric(w), numeric(h)) {
                    self.rectangle = rectangle(transform, frame, x, y, w, h);
                } else { self.complex_path = true; }
            }
            "m" | "l" | "c" | "v" | "y" => self.complex_path = true,
            "f" | "F" | "f*" | "n" | "B" | "B*" | "b" | "b*" | "S" | "s" => {
                if !self.complex_path && matches!(op.operator.as_str(), "f" | "F" | "f*")
                    && let Some(bounds) = self.rectangle
                {
                    self.include(bounds);
                }
                self.rectangle = None;
                self.complex_path = false;
            }
            _ => {}
        }
    }

    pub(super) fn image(&mut self, transform: [f64; 6], frame: [f64; 4]) {
        if !self.disabled && let Some(bounds) = rectangle(transform, frame, 0.0, 0.0, 1.0, 1.0) {
            self.include(bounds);
        }
    }

    fn include(&mut self, [l, t, r, b]: [f64; 4]) {
        self.bounds = Some(match self.bounds {
            Some([a, c, d, e]) => [a.min(l), c.min(t), d.max(r), e.max(b)],
            None => [l, t, r, b],
        });
    }
}

fn rectangle(transform: [f64; 6], frame: [f64; 4], x: f64, y: f64, w: f64, h: f64) -> Option<[f64; 4]> {
    let [a, b, c, d, _, _] = transform;
    if w == 0.0 || h == 0.0 || a * d == b * c { return None; }
    let mut bounds = [1.0_f64, 1.0, 0.0, 0.0];
    for corner in [[x, y], [x + w, y], [x, y + h], [x + w, y + h]] {
        let [u, v] = page_boxes::screen_point(frame, 0, point(transform, corner));
        if !u.is_finite() || !v.is_finite() { return None; }
        if (b != 0.0 || c != 0.0) && (a != 0.0 || d != 0.0)
            && (!(0.0..=1.0).contains(&u) || !(0.0..=1.0).contains(&v))
        {
            // Clipping a general parallelogram requires polygon intersection.
            return None;
        }
        bounds[0] = bounds[0].min(u).max(0.0);
        bounds[1] = bounds[1].min(v).max(0.0);
        bounds[2] = bounds[2].max(u).min(1.0);
        bounds[3] = bounds[3].max(v).min(1.0);
    }
    (bounds[2] > bounds[0] && bounds[3] > bounds[1]).then_some(bounds)
}

#[cfg(test)]
mod tests {
    use super::PaintBounds;
    use lopdf::content::Operation;

    #[test]
    fn crop_and_reflection_are_resolved_before_rotation() {
        let mut paint = PaintBounds::default();
        let frame = [20.0, 30.0, 120.0, 130.0];
        let matrix = [-1.0, 0.0, 0.0, 1.0, 120.0, 30.0];
        paint.observe(&Operation::new("re", vec![10.into(), 20.into(), 100.into(), 60.into()]), matrix, frame);
        paint.observe(&Operation::new("f*", vec![]), matrix, frame);
        paint.image([10.0, 0.0, 0.0, 5.0, 50.0, 30.0], frame);
        assert_eq!(paint.finish(), Some([0.0, 1.0 - 0.8, 0.9, 1.0]));
    }

    #[test]
    fn clipping_or_cancelling_subpaths_do_not_contribute_edges() {
        let frame = [0.0, 0.0, 1.0, 1.0];
        let matrix = [1.0, 0.0, 0.0, 1.0, 0.0, 0.0];
        for sequence in [["re", "re", "f*"], ["W", "re", "f"], ["re", "n", "f"]] {
            let mut paint = PaintBounds::default();
            for op in sequence {
                let args = if op == "re" { vec![0.into(), 0.into(), 1.into(), 1.into()] } else { vec![] };
                paint.observe(&Operation::new(op, args), matrix, frame);
            }
            assert!(paint.finish().is_none());
        }
    }
}
