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
            |p: &[Point], q: &[Point]| p.iter().all(|x| q.iter().all(|y| x[axis] < y[axis]));
        before(a, b) || before(b, a)
    })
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
            }
            "n" | "S" | "s" | "f" | "F" | "f*" | "B" | "B*" | "b" | "b*" if args.is_empty() => {
                if pending {
                    if path.is_empty() {
                        return Err(UNSUPPORTED);
                    }
                    let masks = path
                        .iter()
                        .map(|p| contour(p))
                        .collect::<Result<Regions, _>>()?;
                    for (index, mask) in masks.iter().enumerate() {
                        if masks[..index].iter().any(|old| !separate(old, mask)) {
                            return Err(UNSUPPORTED);
                        }
                    }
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
    fn disjoint_subpaths_preserve_gaps_and_reject_overlapping_windows() {
        for (x, expected) in [(3, true), (1, false)] {
            let mut doc = Document::new();
            let ops = format!("0 0 2 1 re {x} 0 1 1 re W* n 4 0 0 1 0 0 cm /Im Do");
            let content = doc.add_object(Stream::new(Dictionary::new(), ops.into_bytes()));
            let image = doc.add_object(Stream::new(dictionary! {"Subtype" => "Image"}, vec![0]));
            let found = scan(
                &doc,
                &dictionary! {"Contents"=>content},
                &dictionary! {"Im"=>image},
                4096,
            );
            assert_eq!(found.is_ok(), expected, "disjointness at x={x}");
            if let Ok(draws) = found {
                assert_eq!(draws[b"Im".as_slice()].len(), 2, "preserve the central gap");
            }
        }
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
