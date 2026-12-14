//! ISO 32000-1 sections 8.5.4 and 8.9. Only direct image draws are in scope.
//! Keep each source grid intact and detach old resources before releasing bytes.
use std::collections::{BTreeMap, BTreeSet};

use lopdf::content::Content;
use lopdf::{Dictionary, Document};

use super::{MAX_PAGE_CONTENT, MAX_PAGE_OPERATIONS, MAX_STACK, Transform};
use crate::content::{content_image_extract, content_images};
use crate::document::page_tree::{self, PdfError};
use crate::security::hidden_layers;
use crate::security::redaction_images::RedactedImage;
use crate::security::redaction_xobjects::{Replacements, RewrittenXObject};

const UNSUPPORTED: PdfError =
    PdfError::Invalid("Cannot verify convex PDF image crop or its other uses");
type Point = [f64; 2];
const FULL: [Point; 4] = [[0., 0.], [1., 0.], [1., 1.], [0., 1.]];

#[derive(Clone)]
struct State {
    matrix: Transform,
    clip: Option<Vec<Point>>,
}

fn cross([x, y]: Point, [u, v]: Point, [a, b]: Point) -> f64 {
    (u - x) * (b - y) - (v - y) * (a - x)
}

// Only accept simple convex contours. For every directed edge all other
// vertices must be strictly on the same side, excluding stars and retracing.
fn contour(points: &[Point]) -> Result<Vec<Point>, PdfError> {
    let mut points = points.to_vec();
    if !points.is_empty() && points.first() == points.last() {
        points.pop();
    }
    if !(3..=16).contains(&points.len()) {
        return Err(UNSUPPORTED);
    }
    let mut bounds = None;
    for &point in &points {
        super::include(&mut bounds, point)?;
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
fn clipped(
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

impl State {
    fn crop(&self) -> Result<Vec<Point>, PdfError> {
        let Some(clip) = &self.clip else {
            return Ok(FULL.to_vec());
        };
        let Transform([a, b, c, d, _, _]) = self.matrix;
        let scale = a.abs().max(b.abs()).max(c.abs()).max(d.abs());
        let determinant = a * d - b * c;
        if !determinant.is_finite() || determinant.abs() <= f64::EPSILON * scale * scale {
            return Err(UNSUPPORTED);
        }
        clipped(FULL.to_vec(), clip, |[x, y]| self.matrix.point(x, 1. - y))
    }
}

// Path coordinates use the transform at construction time and survive q/Q.
fn scan(
    document: &Document,
    page: &Dictionary,
    objects: &Dictionary,
    limit: usize,
) -> Result<BTreeMap<Vec<u8>, Vec<Point>>, PdfError> {
    let mut data = Vec::new();
    for id in super::content_streams(document, page, &mut BTreeSet::new())? {
        let stream = document.get_object(id)?.as_stream()?;
        let bytes = super::decode_content(
            stream,
            limit.checked_sub(data.len()).ok_or(PdfError::Limit)?,
        )?;
        data.extend_from_slice(&bytes);
    }
    let ops = Content::decode_strict(&data)?.operations;
    if ops.len() > MAX_PAGE_OPERATIONS {
        return Err(PdfError::Limit);
    }
    let mut state = State {
        matrix: Transform::IDENTITY,
        clip: None,
    };
    let mut stack = Vec::new();
    let mut path: Option<Vec<Point>> = None;
    let mut points = Vec::with_capacity(5);
    let mut closed = false;
    let mut complex = false;
    let mut pending = false;
    let mut draws = BTreeMap::new();
    for op in ops {
        let args = &op.operands;
        let code = op.operator.as_str();
        if pending
            && !matches!(
                code,
                "n" | "S" | "s" | "f" | "F" | "f*" | "B" | "B*" | "b" | "b*"
            )
        {
            return Err(UNSUPPORTED);
        }
        match code {
            "q" if args.is_empty() => {
                if stack.len() >= MAX_STACK {
                    return Err(PdfError::Limit);
                }
                stack.push(state.clone());
            }
            "Q" if args.is_empty() => state = stack.pop().ok_or(UNSUPPORTED)?,
            "cm" => state.matrix = Transform(super::values(args)?).then(state.matrix)?,
            "re" => {
                complex |= path.is_some() || !points.is_empty();
                if !complex {
                    let [x, y, w, h] = super::values(args)?;
                    path = Some(
                        FULL.map(|[u, v]| state.matrix.point(x + w * u, y + h * v))
                            .to_vec(),
                    );
                }
            }
            "m" | "l"
                if !complex
                    && !closed
                    && path.is_none()
                    && (code == "m") == points.is_empty()
                    && points.len() < 17 =>
            {
                let [x, y] = super::values(args)?;
                points.push(state.matrix.point(x, y));
            }
            "h" if !closed && !points.is_empty() && args.is_empty() => closed = true,
            "m" | "l" | "c" | "v" | "y" | "h" => complex = true,
            "W" | "W*" if !complex && args.is_empty() => {
                if !points.is_empty() {
                    path = Some(std::mem::take(&mut points));
                }
                pending = true;
            }
            "n" | "S" | "s" | "f" | "F" | "f*" | "B" | "B*" | "b" | "b*" if args.is_empty() => {
                if pending {
                    let mask = contour(&path.ok_or(UNSUPPORTED)?)?;
                    state.clip = Some(match state.clip.take() {
                        Some(old) => clipped(old, &mask, |point| point)?,
                        None => mask,
                    });
                }
                pending = false;
                points.clear();
                closed = false;
                complex = false;
                path = None;
            }
            "Do" if path.is_none() && points.is_empty() && !complex => {
                let name = super::name_operand(args)?;
                let source = objects.get_deref(name, document)?.as_stream()?;
                if source.dict.get_deref(b"Subtype", document)?.as_name()? != b"Image" {
                    return Err(UNSUPPORTED);
                }
                let crop = state.crop()?;
                if draws
                    .insert(name.to_vec(), crop.clone())
                    .is_some_and(|old| old != crop)
                {
                    return Err(UNSUPPORTED);
                }
            }
            "Tr" if matches!(super::values::<1>(args)?, [0.] | [1.] | [2.] | [3.]) => (),
            "BT" | "ET" | "Tc" | "Tw" | "Tz" | "TL" | "Tf" | "Ts" | "Td" | "TD" | "Tm" | "T*"
            | "Tj" | "TJ" | "'" | "\"" | "BMC" | "BDC" | "EMC" | "MP" | "DP" | "w" | "J" | "j"
            | "M" | "d" | "ri" | "i" | "gs" | "sh" | "CS" | "cs" | "SC" | "SCN" | "sc" | "scn"
            | "G" | "g" | "RG" | "rg" | "K" | "k" => (),
            _ => return Err(UNSUPPORTED),
        }
    }
    if !stack.is_empty() || pending || complex || path.is_some() || !points.is_empty() {
        return Err(UNSUPPORTED);
    }
    Ok(draws)
}

#[cfg(test)]
mod tests {
    use super::{contour, scan};
    use lopdf::{Dictionary, Document, Stream, dictionary};

    #[test]
    fn a_nearly_singular_image_transform_cannot_prove_pixel_visibility() {
        let state = super::State {
            matrix: super::Transform([1., 1., 1., 1. + f64::EPSILON, 0., 0.]),
            clip: Some(super::FULL.to_vec()),
        };
        assert!(state.crop().is_err());
    }

    #[test]
    fn explicit_path_and_rectangle_crop_the_same_image_pixels() {
        for path in [
            "1 1 2 1 re W n",
            "1 1 m 1 2 l 3 2 l 3 1 l h W* n",
            "1 1 m 3 1 l 3 2 l 1 2 l 1 1 l W S",
        ] {
            let mut doc = Document::new();
            let content = format!("q 2 0 0 2 10 20 cm {path} 4 0 0 2 0 0 cm /Im Do Q");
            let id = doc.add_object(Stream::new(Dictionary::new(), content.into_bytes()));
            let image = doc.add_object(Stream::new(dictionary! {"Subtype" => "Image"}, vec![0]));
            let page = dictionary! {"Contents" => id};
            let objects = dictionary! {"Im" => image};
            let crops = scan(&doc, &page, &objects, 4096).expect("valid rectangular image clip");
            let polygon = &crops[b"Im".as_slice()];
            assert_eq!(polygon.len(), 4, "four projected corners");
            for corner in [[0.25, 0.], [0.75, 0.], [0.75, 0.5], [0.25, 0.5]] {
                assert!(polygon.contains(&corner), "missing {corner:?} for {path}");
            }
        }
    }

    #[test]
    fn clips_require_a_single_convex_path_in_perimeter_order() {
        let (a, b, c, d) = ([1., 2.], [1., 4.], [7., 4.], [7., 2.]);
        for path in [&[a, b, c, d][..], &[d, c, b, a, d]] {
            assert_eq!(
                contour(path).expect("valid path").len(),
                4,
                "both windings are accepted"
            );
        }
        for path in [&[a, b][..], &[a, c, b, d], &[a, b, c, d, b], &[a, a, b, b]] {
            assert!(contour(path).is_err(), "reject ambiguous path {path:?}");
        }
    }
}

pub(in crate::security) fn clean(
    document: &mut Document,
    working: usize,
    limit: usize,
) -> Result<(), PdfError> {
    let pages = page_tree::source_pages(document, page_tree::page_root(document)?)?;
    let mut pixels = content_images::asset_pixels(working);
    let mut remaining = limit;
    let mut copy = working / 6;
    let mut replacements = Replacements::default();
    let mut retired = BTreeSet::new();
    let mut uses = BTreeMap::new();
    for page in pages {
        let Some(source) = page_tree::inherited(document, page, b"Resources")? else {
            continue;
        };
        let resources = document.dereference(source)?.1.as_dict()?;
        if !resources.has(b"XObject") {
            continue;
        }
        let objects = resources.get_deref(b"XObject", document)?.as_dict()?;
        let draws = scan(
            document,
            document.get_dictionary(page)?,
            objects,
            MAX_PAGE_CONTENT.min(working / 256),
        )?;
        let mut changed = BTreeMap::new();
        for (name, crop) in draws {
            let id = objects.get(&name)?.as_reference()?;
            if uses.insert(id, crop.clone()).is_some_and(|old| old != crop) {
                return Err(UNSUPPORTED);
            }
            if crop == FULL {
                continue;
            }
            let (image, mask) = content_image_extract::clean_native_crop(
                document,
                id,
                &crop,
                &mut pixels,
                &mut remaining,
            )?;
            retired.insert(id);
            if let Some((mask_id, _)) = &mask {
                retired.insert(*mask_id);
            }
            changed.insert(
                name,
                RewrittenXObject::Image {
                    source: id,
                    image: RedactedImage { image, mask },
                },
            );
        }
        if changed.is_empty() {
            continue;
        }
        let mut fresh = hidden_layers::copy_dictionary(resources, &mut copy)?;
        let mut bindings = hidden_layers::copy_dictionary(objects, &mut copy)?;
        for name in changed.keys() {
            bindings.remove(name);
        }
        fresh.set("XObject", bindings);
        replacements.install(document, &mut fresh, changed)?;
        document.get_dictionary_mut(page)?.set("Resources", fresh);
    }
    if !retired.is_empty() {
        document.prune_objects();
        if retired.iter().any(|id| document.objects.contains_key(id)) {
            return Err(UNSUPPORTED);
        }
    }
    Ok(())
}
