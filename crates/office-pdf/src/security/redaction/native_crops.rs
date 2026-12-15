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
type Regions = Vec<Vec<Point>>;
const FULL: [Point; 4] = [[0., 0.], [1., 0.], [1., 1.], [0., 1.]];

#[derive(Clone)]
struct State {
    matrix: Transform,
    clip: Option<Regions>,
}

use crate::content::convex_clip::{clipped, contour};

impl State {
    fn crop(&self) -> Result<Regions, PdfError> {
        let Some(clip) = &self.clip else {
            return Ok(vec![FULL.to_vec()]);
        };
        let Transform([a, b, c, d, _, _]) = self.matrix;
        let scale = a.abs().max(b.abs()).max(c.abs()).max(d.abs());
        let determinant = a * d - b * c;
        if !determinant.is_finite() || determinant.abs() <= f64::EPSILON * scale * scale {
            return Err(UNSUPPORTED);
        }
        clip.iter()
            .map(|mask| clipped(FULL.to_vec(), mask, |[x, y]| self.matrix.point(x, 1. - y)))
            .collect()
    }
}

// Disjoint subpaths have the same interior under both winding rules.
fn separate(a: &[Point], b: &[Point]) -> bool {
    (0..2).any(|axis| {
        let before =
            |p: &[Point], q: &[Point]| p.iter().all(|x| q.iter().all(|y| x[axis] <= y[axis]));
        before(a, b) || before(b, a)
    })
}

fn same_winding(path: &[Vec<Point>]) -> bool {
    let positive = |p: &[Point]| {
        let [x, y] = p[0];
        let [u, v] = p[1];
        let [r, t] = p[2];
        (u - x) * (t - y) > (v - y) * (r - x)
    };
    path.iter().all(|p| positive(p) == positive(&path[0]))
}

// Cut the subject against successive directed edges of a convex mask. Each
// outside piece can be emitted immediately, leaving a convex remainder.
fn outside_pieces(subject: &[Point], mask: &[Point], output: &mut Regions) -> Result<(), PdfError> {
    let mut remaining = subject.to_vec();
    for (index, &[x, y]) in mask.iter().enumerate() {
        let [u, v] = mask[(index + 1) % mask.len()];
        let side = |[a, b]: Point| (u - x) * (b - y) - (v - y) * (a - x);
        let mut last = *remaining.last().ok_or(UNSUPPORTED)?;
        let mut before = side(last);
        let mut inside = Vec::new();
        let mut outside = Vec::new();
        for point in remaining {
            let after = side(point);
            if before * after < 0.0 {
                let t = before / (before - after);
                let edge = [
                    last[0] + t * (point[0] - last[0]),
                    last[1] + t * (point[1] - last[1]),
                ];
                inside.push(edge);
                outside.push(edge);
            }
            if after >= 0.0 {
                inside.push(point);
            }
            if after <= 0.0 {
                outside.push(point);
            }
            before = after;
            last = point;
        }
        if outside.len() >= 3 {
            if output.len() == 16 {
                return Err(PdfError::Limit);
            }
            output.push(contour(&outside)?);
        }
        if inside.len() < 3 {
            break;
        }
        remaining = inside;
    }
    Ok(())
}

// Partition overlapping rectangles at their exact edges. The winding must
// come from the input path, before contour() normalizes the vertex order.
fn clip_masks(path: &[Vec<Point>], even_odd: bool) -> Result<Regions, PdfError> {
    if !(1..=16).contains(&path.len()) {
        return Err(UNSUPPORTED);
    }
    let masks = path
        .iter()
        .map(|p| contour(p))
        .collect::<Result<Regions, _>>()?;
    if masks
        .iter()
        .enumerate()
        .all(|(i, mask)| masks[..i].iter().all(|old| separate(old, mask)))
    {
        return Ok(masks);
    }
    let rectangular = masks.iter().all(|polygon| {
        polygon.len() == 4
            && (0..4).all(|i| {
                let [x, y] = polygon[i];
                let [u, v] = polygon[(i + 1) % 4];
                x == u || y == v
            })
    });
    if !rectangular {
        if !even_odd && same_winding(path) {
            return Ok(masks);
        }
        let [a, b] = masks.as_slice() else {
            return Err(UNSUPPORTED);
        };
        let mut pieces = Regions::new();
        outside_pieces(a, b, &mut pieces)?;
        outside_pieces(b, a, &mut pieces)?;
        return if pieces.is_empty() {
            Err(UNSUPPORTED)
        } else {
            Ok(pieces)
        };
    }
    let mut rectangles = Vec::new();
    let mut xs = Vec::new();
    let mut ys = Vec::new();
    for source in path {
        let [x, y] = source[0];
        let [u, v] = source[1];
        let [r, t] = source[2];
        let sign = if (u - x) * (t - y) > (v - y) * (r - x) {
            1
        } else {
            -1
        };
        rectangles.push(([x.min(r), y.min(t), x.max(r), y.max(t)], sign));
        xs.extend([x, r]);
        ys.extend([y, t]);
    }
    for axis in [&mut xs, &mut ys] {
        axis.sort_by(f64::total_cmp);
        axis.dedup();
    }
    let mut regions = Regions::new();
    for row in ys.windows(2) {
        let (y, t) = (row[0], row[1]);
        let mut start = None;
        for col in xs.windows(2) {
            let (x, r) = (col[0], col[1]);
            let mut winding = 0_i32;
            for &([left, bottom, right, top], sign) in &rectangles {
                if x >= left && r <= right && y >= bottom && t <= top {
                    winding += sign;
                }
            }
            let visible = if even_odd {
                winding % 2 != 0
            } else {
                winding != 0
            };
            if visible {
                start.get_or_insert(x);
                if Some(&r) != xs.last() {
                    continue;
                }
            }
            if let Some(left) = start.take() {
                let right = if visible { r } else { x };
                if let Some(old) = regions
                    .iter_mut()
                    .find(|p| p[3] == [left, y] && p[2] == [right, y])
                {
                    old[2][1] = t;
                    old[3][1] = t;
                } else {
                    if regions.len() == 16 {
                        return Err(PdfError::Limit);
                    }
                    regions.push(vec![[left, y], [right, y], [right, t], [left, t]]);
                }
            }
        }
    }
    if regions.is_empty() {
        return Err(UNSUPPORTED);
    }
    Ok(regions)
}

// Path coordinates use the transform at construction time and survive q/Q.
fn scan(
    document: &Document,
    page: &Dictionary,
    objects: &Dictionary,
    limit: usize,
) -> Result<BTreeMap<Vec<u8>, Regions>, PdfError> {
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
    let mut path = Regions::new();
    let mut points = Vec::with_capacity(5);
    let mut closed = false;
    let mut complex = false;
    let mut pending = false;
    let mut even_odd = false;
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
            "re" | "m" => {
                if !points.is_empty() && !complex {
                    path.push(std::mem::take(&mut points));
                }
                closed = false;
                complex |= path.len() >= 16;
                if code == "m" && !complex {
                    let [x, y] = super::values(args)?;
                    points.push(state.matrix.point(x, y));
                    continue;
                }
                if !complex {
                    let [x, y, w, h] = super::values(args)?;
                    path.push(
                        FULL.map(|[u, v]| state.matrix.point(x + w * u, y + h * v))
                            .to_vec(),
                    );
                }
            }
            "l" if !complex && !closed && !points.is_empty() && points.len() < 17 => {
                let [x, y] = super::values(args)?;
                points.push(state.matrix.point(x, y));
            }
            "h" if !closed && !points.is_empty() && args.is_empty() => closed = true,
            "l" | "c" | "v" | "y" | "h" => complex = true,
            "W" | "W*" if !complex && args.is_empty() => {
                if !points.is_empty() {
                    path.push(std::mem::take(&mut points));
                }
                pending = true;
                even_odd = code == "W*";
            }
            "n" | "S" | "s" | "f" | "F" | "f*" | "B" | "B*" | "b" | "b*" if args.is_empty() => {
                if pending {
                    let masks = clip_masks(&path, even_odd)?;
                    state.clip = Some(match state.clip.take() {
                        Some(old) => {
                            let mut intersections = Regions::new();
                            for polygon in old {
                                for mask in &masks {
                                    if separate(&polygon, mask) {
                                        continue;
                                    }
                                    if intersections.len() == 16 {
                                        return Err(PdfError::Limit);
                                    }
                                    intersections.push(clipped(polygon.clone(), mask, |p| p)?);
                                }
                            }
                            if intersections.is_empty() {
                                return Err(UNSUPPORTED);
                            }
                            intersections
                        }
                        None => masks,
                    });
                }
                pending = false;
                points.clear();
                closed = false;
                complex = false;
                path.clear();
            }
            "Do" if path.is_empty() && points.is_empty() && !complex => {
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
    if !stack.is_empty() || pending || complex || !path.is_empty() || !points.is_empty() {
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
            clip: Some(vec![super::FULL.to_vec()]),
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
            let polygon = &crops[b"Im".as_slice()][0];
            assert_eq!(polygon.len(), 4, "four projected corners");
            for corner in [[0.25, 0.], [0.75, 0.], [0.75, 0.5], [0.25, 0.5]] {
                assert!(polygon.contains(&corner), "missing {corner:?} for {path}");
            }
        }
    }

    #[test]
    fn compound_rectangle_clips_respect_winding_and_parity() {
        for (path, spans) in [
            ("3 0 1 1 re W*", vec![(0., 0.5), (0.75, 1.)]),
            ("1 0 1 1 re W*", vec![(0., 0.25)]),
            ("1 0 2 1 re W", vec![(0., 0.75)]),
            ("1 0 2 1 re W*", vec![(0., 0.25), (0.5, 0.75)]),
            ("3 0 -2 1 re W", vec![(0., 0.25), (0.5, 0.75)]),
        ] {
            let mut doc = Document::new();
            let ops = format!("0 0 2 1 re {path} n 4 0 0 1 0 0 cm /Im Do");
            let content = doc.add_object(Stream::new(Dictionary::new(), ops.into_bytes()));
            let image = doc.add_object(Stream::new(dictionary! {"Subtype" => "Image"}, vec![0]));
            let found = scan(
                &doc,
                &dictionary! {"Contents"=>content},
                &dictionary! {"Im"=>image},
                4096,
            );
            let draws = found.expect("bounded compound crop");
            let polygons = &draws[b"Im".as_slice()];
            assert_eq!(
                polygons.len(),
                spans.len(),
                "number of visible regions for {path}"
            );
            for (polygon, (left, right)) in polygons.iter().zip(spans) {
                assert!(
                    polygon.contains(&[left, 0.]) && polygon.contains(&[right, 1.]),
                    "visible endpoints for {path}"
                );
            }
        }
    }

    #[test]
    fn triangular_hole_respects_source_orientation_and_even_odd_clip() {
        let mut hole = vec![[0.25, 0.25], [0.75, 0.25], [0.5, 0.75]];
        let outer = super::FULL.to_vec();
        let parity = super::clip_masks(&[outer.clone(), hole.clone()], true).expect("cut triangle");
        let area: f64 = parity
            .iter()
            .map(|p| {
                p.iter()
                    .enumerate()
                    .map(|(i, [x, y])| {
                        let [u, v] = p[(i + 1) % p.len()];
                        x * v - y * u
                    })
                    .sum::<f64>()
                    * 0.5
            })
            .sum();
        assert!(
            (area - 0.875).abs() < 1e-10,
            "only the triangular hole is removed"
        );
        hole.reverse();
        assert_eq!(
            super::clip_masks(&[outer, hole], false).expect("opposite winding"),
            parity,
            "nonzero cut agrees"
        );
    }

    #[test]
    fn a_hole_must_not_retain_inner_pixels() {
        let outer = super::FULL.to_vec();
        let inner = vec![[0.25, 0.25], [0.75, 0.25], [0.75, 0.75], [0.25, 0.75]];
        let pieces = super::clip_masks(&[outer.clone(), inner], true).expect("hole");
        assert_eq!(
            pieces.len(),
            4,
            "four non-overlapping bands around the hole"
        );
        assert!(
            pieces
                .iter()
                .all(|p| p[2][0] <= 0.25 || p[2][1] <= 0.25 || p[0][0] >= 0.75 || p[0][1] >= 0.75),
            "none of the crop bands intersects the hole"
        );
        assert!(
            super::clip_masks(&[outer.clone(), outer], true).is_err(),
            "an entirely cancelled path cannot preserve a source"
        );
    }

    #[test]
    fn nested_mixed_subpaths_only_keep_the_four_visible_corners() {
        let mut doc = Document::new();
        let ops = b"0 0 m 2 0 l 2 6 l 0 6 l h 4 0 2 6 re W* n
            0 0 m 6 0 l 6 2 l 0 2 l 0 4 m 0 6 l 6 6 l 6 4 l h W n
            6 0 0 6 0 0 cm /Im Do";
        let content = doc.add_object(Stream::new(Dictionary::new(), ops.to_vec()));
        let image = doc.add_object(Stream::new(dictionary! {"Subtype" => "Image"}, vec![0]));
        let draws = scan(
            &doc,
            &dictionary! {"Contents"=>content},
            &dictionary! {"Im"=>image},
            4096,
        )
        .expect("independent intersections");
        let corners = &draws[b"Im".as_slice()];
        assert_eq!(corners.len(), 4, "two columns intersect two rows");
        for point in super::FULL {
            assert_eq!(
                corners.iter().filter(|p| p.contains(&point)).count(),
                1,
                "unique corner"
            );
        }
        assert!(
            corners
                .iter()
                .flatten()
                .flatten()
                .all(|v| (*v - 0.5).abs() > 0.16),
            "retain gaps"
        );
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
            if crop.len() == 1 && crop[0] == FULL {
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
