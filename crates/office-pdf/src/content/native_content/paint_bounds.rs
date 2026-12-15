//! Physical edges of simple opaque native marks. The current path is separate
//! from the graphics state and survives a q/Q pair and stream boundaries.
use lopdf::content::Operation;

use super::{numeric, point};
use crate::content::convex_clip;
use crate::document::page_boxes;

type Rect = [f64; 4];
type Quad = [[f64; 2]; 4];

#[derive(Clone)]
struct Visibility {
    clip: Option<Vec<[f64; 2]>>,
}

impl Default for Visibility {
    fn default() -> Self {
        Self {
            clip: Some(vec![[0., 0.], [1., 0.], [1., 1.], [0., 1.]]),
        }
    }
}

#[derive(Default)]
pub(super) struct PaintBounds {
    bounds: Option<Rect>,
    rectangle: Option<Quad>,
    complex_path: bool,
    pending_clip: bool,
    // Marked content is independent of the graphics-state stack. A BDC
    // property list can select an optional layer whose visibility is unknown.
    marked_depth: usize,
    suppressed_at: Option<usize>,
    state: Visibility,
    stack: Vec<Visibility>,
}

impl PaintBounds {
    pub(super) fn finish(self) -> Option<Rect> {
        self.bounds
    }

    /// A Form starts a new path and graphics-state stack. Its transformed
    /// BBox clips all marks in addition to the caller's active clip.
    pub(super) fn form(&self, transform: [f64; 6], frame: Rect, bbox: Option<Rect>) -> Self {
        let clip = bbox.and_then(|[x, y, right, top]| {
            if self.suppressed_at.is_some() {
                return None;
            }
            let quad = rectangle(transform, frame, x, y, right - x, top - y)?;
            clipped(quad, self.state.clip.as_deref()?)
        });
        Self {
            state: Visibility { clip },
            ..Self::default()
        }
    }

    pub(super) fn merge_form(&mut self, child: Self) {
        if let Some(edges) = child.finish() {
            self.include(edges);
        }
    }

    pub(super) fn observe(&mut self, op: &Operation, transform: [f64; 6], frame: Rect) {
        match op.operator.as_str() {
            // PageReader enforces a 256-level q/Q nesting limit.
            "q" => self.stack.push(self.state.clone()),
            "Q" => {
                if let Some(saved) = self.stack.pop() {
                    self.state = saved;
                }
            }
            "BDC" | "BMC" => {
                self.marked_depth += 1;
                if op.operator == "BDC" && self.suppressed_at.is_none() {
                    self.suppressed_at = Some(self.marked_depth);
                }
            }
            "EMC" => {
                if self.suppressed_at == Some(self.marked_depth) {
                    self.suppressed_at = None;
                }
                self.marked_depth = self.marked_depth.saturating_sub(1);
            }
            "gs" | "scn" | "Tr" => self.state.clip = None,
            // W and W* apply *after* the path is painted, including when
            // construction and painting occur in different content streams.
            "W" | "W*" => self.pending_clip = true,
            "re" => {
                if self.rectangle.is_some() || self.pending_clip {
                    self.complex_path = true;
                }
                let [x, y, w, h] = op.operands.as_slice() else {
                    self.complex_path = true;
                    return;
                };
                if let (Some(x), Some(y), Some(w), Some(h)) =
                    (numeric(x), numeric(y), numeric(w), numeric(h))
                {
                    self.rectangle = rectangle(transform, frame, x, y, w, h);
                    self.complex_path |= self.rectangle.is_none();
                } else {
                    self.complex_path = true;
                }
            }
            "m" | "l" | "c" | "v" | "y" => self.complex_path = true,
            "f" | "F" | "f*" | "n" | "B" | "B*" | "b" | "b*" | "S" | "s" => {
                let quad = self.rectangle.take().filter(|_| !self.complex_path);
                let visible = quad
                    .zip(self.state.clip.as_deref())
                    .and_then(|(quad, clip)| clipped(quad, clip));
                if self.suppressed_at.is_none()
                    && matches!(op.operator.as_str(), "f" | "F" | "f*")
                    && let Some(rect) = visible.as_deref().and_then(bounds)
                {
                    self.include(rect);
                }
                if self.pending_clip {
                    self.state.clip = visible.filter(|_| self.suppressed_at.is_none());
                }
                self.pending_clip = false;
                self.complex_path = false;
            }
            _ => {}
        }
    }

    pub(super) fn image(&mut self, transform: [f64; 6], frame: Rect) {
        if self.suppressed_at.is_none()
            && let Some(clip) = self.state.clip.as_deref()
            && let Some(quad) = rectangle(transform, frame, 0.0, 0.0, 1.0, 1.0)
            && let Some(bounds) = clipped(quad, clip).as_deref().and_then(bounds)
        {
            self.include(bounds);
        }
    }

    fn include(&mut self, [l, t, r, b]: Rect) {
        self.bounds = Some(match self.bounds {
            Some([a, c, d, e]) => [a.min(l), c.min(t), d.max(r), e.max(b)],
            None => [l, t, r, b],
        });
    }
}

fn rectangle(transform: [f64; 6], frame: Rect, x: f64, y: f64, w: f64, h: f64) -> Option<Quad> {
    let [a, b, c, d, _, _] = transform;
    if w == 0.0 || h == 0.0 || a * d == b * c {
        return None;
    }
    let corners = [[x, y], [x + w, y], [x + w, y + h], [x, y + h]]
        .map(|corner| page_boxes::screen_point(frame, 0, point(transform, corner)));
    corners
        .iter()
        .flatten()
        .all(|v| v.is_finite())
        .then_some(corners)
}

fn clipped(quad: Quad, clip: &[[f64; 2]]) -> Option<Vec<[f64; 2]>> {
    let subject = convex_clip::contour(&quad).ok()?;
    convex_clip::clipped(subject, clip, |point| point).ok()
}

fn bounds(points: &[[f64; 2]]) -> Option<Rect> {
    let &[x, y] = points.first()?;
    let mut edges = [x, y, x, y];
    for &[u, v] in points {
        edges[0] = edges[0].min(u);
        edges[1] = edges[1].min(v);
        edges[2] = edges[2].max(u);
        edges[3] = edges[3].max(v);
    }
    (edges[0] < edges[2] && edges[1] < edges[3]).then_some(edges)
}

#[cfg(test)]
mod tests {
    use super::PaintBounds;
    use lopdf::content::Operation;

    #[test]
    fn skewed_form_clips_images_at_its_actual_sides() {
        let frame = [0., 0., 1., 1.];
        let parent = PaintBounds::default();
        let mut child = parent.form([0.5, 0.5, -0.5, 0.5, 0.5, 0.], frame, Some(frame));
        child.image([0.125, 0., 0., 0.125, 0., 0.], frame);
        assert!(child.bounds.is_none(), "corner outside the diamond");
        child.image([0.25, 0., 0., 0.5, 0., 0.], frame);
        assert_eq!(
            child.finish(),
            Some([0., 0.5, 0.25, 0.75]),
            "only the triangle is visible"
        );
    }

    #[test]
    fn crop_and_reflection_are_resolved_before_rotation() {
        let mut paint = PaintBounds::default();
        let frame = [20.0, 30.0, 120.0, 130.0];
        let matrix = [-1.0, 0.0, 0.0, 1.0, 120.0, 30.0];
        paint.observe(
            &Operation::new("re", vec![10.into(), 20.into(), 100.into(), 60.into()]),
            matrix,
            frame,
        );
        paint.observe(&Operation::new("f*", vec![]), matrix, frame);
        paint.image([10.0, 0.0, 0.0, 5.0, 50.0, 30.0], frame);
        assert_eq!(paint.finish(), Some([0.0, 1.0 - 0.8, 0.9, 1.0]));
    }

    #[test]
    fn clipping_or_cancelling_subpaths_do_not_contribute_edges() {
        let frame = [0.0, 0.0, 1.0, 1.0];
        let matrix = [1.0, 0.0, 0.0, 1.0, 0.0, 0.0];
        for sequence in [
            ["re", "re", "f*"],
            ["W", "re", "f"],
            ["W", "n", "f"],
            ["re", "n", "f"],
        ] {
            let mut paint = PaintBounds::default();
            for op in sequence {
                let args = if op == "re" {
                    vec![0.into(), 0.into(), 1.into(), 1.into()]
                } else {
                    vec![]
                };
                paint.observe(&Operation::new(op, args), matrix, frame);
            }
            assert!(paint.finish().is_none());
        }
    }

    #[test]
    fn skewed_images_intersect_the_crop_perimeter_and_reject_empty_corners() {
        let frame = [0., 0., 1., 1.];
        let mut paint = PaintBounds::default();
        paint.image([0.5, 0.5, -0.5, 0.5, -0.25, 0.0], frame);
        assert_eq!(paint.finish(), Some([0., 0.25, 0.25, 0.75]));
        let mut paint = PaintBounds::default();
        paint.image([0.5, 0.5, -0.5, 0.5, -0.375, -0.875], frame);
        assert_eq!(paint.finish(), None);
    }

    #[test]
    fn nested_rectangular_clips_restore_the_prior_scope_and_keep_the_current_path() {
        let frame = [0., 0., 8., 8.];
        let identity = [1., 0., 0., 1., 0., 0.];
        let mut paint = PaintBounds::default();
        let mut op = |name, args| paint.observe(&Operation::new(name, args), identity, frame);
        op("re", vec![1.into(), 1.into(), 6.into(), 6.into()]);
        op("W*", vec![]);
        op("n", vec![]);
        op("q", vec![]);
        op("re", vec![2.into(), 2.into(), 3.into(), 3.into()]);
        op("W", vec![]);
        op("n", vec![]);
        op("re", vec![0.into(), 0.into(), 8.into(), 8.into()]);
        op("f", vec![]);
        op("re", vec![6.into(), 6.into(), 2.into(), 2.into()]);
        op("Q", vec![]);
        op("f", vec![]);
        assert_eq!(paint.finish(), Some([0.25, 0.125, 0.875, 0.75]));
    }
}
