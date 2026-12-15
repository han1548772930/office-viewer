//! Shared bounded convex path intersection for physical marks and native images.
use crate::document::page_tree::PdfError;

type Point = [f64; 2];
const UNSUPPORTED: PdfError = PdfError::Invalid("Cannot verify convex PDF clipping path");

fn cross([x, y]: Point, [u, v]: Point, [a, b]: Point) -> f64 {
    (u - x) * (b - y) - (v - y) * (a - x)
}

// Only accept simple convex contours. For every directed edge all other
// vertices must be strictly on the same side, excluding stars and retracing.
pub(crate) fn contour(points: &[Point]) -> Result<Vec<Point>, PdfError> {
    let mut points = points.to_vec();
    if !points.is_empty() && points.first() == points.last() {
        points.pop();
    }
    if !(3..=16).contains(&points.len()) {
        return Err(UNSUPPORTED);
    }
    if points
        .iter()
        .flatten()
        .any(|v| !(-1_000_000.0..=1_000_000.0).contains(v))
    {
        return Err(UNSUPPORTED);
    }
    let orientation = cross(points[0], points[1], points[2]);
    for (i, &a) in points.iter().enumerate() {
        let j = (i + 1) % points.len();
        for (k, &point) in points.iter().enumerate() {
            if k != i && k != j && orientation * cross(a, points[j], point) <= 0. {
                return Err(UNSUPPORTED);
            }
        }
    }
    if orientation < 0. {
        points.reverse();
    }
    Ok(points)
}

// Keep vertices in the subject coordinate system. Only distance tests use
// page space, so a reflected image never changes the winding of the clip.
pub(crate) fn clipped(
    mut polygon: Vec<Point>,
    mask: &[Point],
    project: impl Fn(Point) -> Point,
) -> Result<Vec<Point>, PdfError> {
    for (index, &a) in mask.iter().enumerate() {
        let b = mask[(index + 1) % mask.len()];
        let mut previous = *polygon.last().ok_or(UNSUPPORTED)?;
        let mut before = cross(a, b, project(previous));
        let mut output = Vec::with_capacity(polygon.len() + 1);
        for point in polygon {
            let after = cross(a, b, project(point));
            if !before.is_finite() || !after.is_finite() {
                return Err(UNSUPPORTED);
            }
            if (before < 0. && after > 0.) || (before > 0. && after < 0.) {
                let t = before / (before - after);
                output.push([
                    previous[0] + (point[0] - previous[0]) * t,
                    previous[1] + (point[1] - previous[1]) * t,
                ]);
            }
            if after >= 0. {
                output.push(point);
            }
            previous = point;
            before = after;
        }
        if output.len() > 32 {
            return Err(PdfError::Limit);
        }
        polygon = output;
    }
    if polygon.len() < 3
        || !polygon[1..]
            .windows(2)
            .any(|pair| cross(polygon[0], pair[0], pair[1]) > 0.)
    {
        return Err(UNSUPPORTED);
    }
    Ok(polygon)
}
