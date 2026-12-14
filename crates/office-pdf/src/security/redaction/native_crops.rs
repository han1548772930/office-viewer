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
    PdfError::Invalid("Cannot verify rectangular PDF image crop or its other uses");
type Bounds = [f64; 4];
const FULL: Bounds = [0., 0., 1., 1.];

#[derive(Clone, Copy)]
struct State {
    matrix: Transform,
    clip: Option<Bounds>,
}

fn axis_aligned(Transform([a, b, c, d, _, _]): Transform) -> bool {
    (a != 0. && d != 0. && b == 0. && c == 0.) || (a == 0. && d == 0. && b != 0. && c != 0.)
}

fn intersection([l, b, r, t]: Bounds, [x, y, u, v]: Bounds) -> Result<Bounds, PdfError> {
    let result = [l.max(x), b.max(y), r.min(u), t.min(v)];
    if result[0] >= result[2] || result[1] >= result[3] {
        return Err(UNSUPPORTED);
    }
    Ok(result)
}

impl State {
    fn rect(&self, [x, y, w, h]: Bounds) -> Result<Bounds, PdfError> {
        if !axis_aligned(self.matrix) {
            return Err(UNSUPPORTED);
        }
        let mut bounds = None;
        super::include(&mut bounds, self.matrix.point(x, y))?;
        super::include(&mut bounds, self.matrix.point(x + w, y + h))?;
        bounds.ok_or(UNSUPPORTED)
    }

    fn crop(&self) -> Result<Bounds, PdfError> {
        let Some(clip) = self.clip else {
            return Ok(FULL);
        };
        let [l, b, r, t] = intersection(clip, self.rect(FULL)?)?;
        let Transform([a, bx, c, d, x, y]) = self.matrix;
        let inverse = |u: f64, v: f64| {
            if a != 0. {
                [(u - x) / a, 1. - (v - y) / d]
            } else {
                [(v - y) / bx, 1. - (u - x) / c]
            }
        };
        let [u, v] = inverse(l, b);
        let [s, w] = inverse(r, t);
        intersection(FULL, [u.min(s), v.min(w), u.max(s), v.max(w)])
    }
}

// Clipping implicitly closes the subpath. Accept either winding and an
// optional explicit line back to the start, with no extra subpaths.
fn polygon_rect(points: &[[f64; 2]]) -> Result<Bounds, PdfError> {
    let [a, b, c, d] = match points {
        [a, b, c, d] => [a, b, c, d],
        [a, b, c, d, end] if a == end => [a, b, c, d],
        _ => return Err(UNSUPPORTED),
    };
    let horizontal = a[1] == b[1] && b[0] == c[0] && c[1] == d[1] && d[0] == a[0];
    let vertical = a[0] == b[0] && b[1] == c[1] && c[0] == d[0] && d[1] == a[1];
    if !(horizontal || vertical) || a[0] == c[0] || a[1] == c[1] {
        return Err(UNSUPPORTED);
    }
    let mut bounds = None;
    for &point in points {
        super::include(&mut bounds, point)?;
    }
    bounds.ok_or(UNSUPPORTED)
}

// Path coordinates use the transform at construction time and survive q/Q.
fn scan(
    document: &Document,
    page: &Dictionary,
    objects: &Dictionary,
    limit: usize,
) -> Result<BTreeMap<Vec<u8>, Bounds>, PdfError> {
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
    let mut path = None;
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
                stack.push(state);
            }
            "Q" if args.is_empty() => state = stack.pop().ok_or(UNSUPPORTED)?,
            "cm" => state.matrix = Transform(super::values(args)?).then(state.matrix)?,
            "re" => {
                complex |= path.is_some() || !points.is_empty() || !axis_aligned(state.matrix);
                if !complex {
                    path = Some(state.rect(super::values(args)?)?);
                }
            }
            "m" | "l"
                if !complex
                    && !closed
                    && path.is_none()
                    && (code == "m") == points.is_empty()
                    && points.len() < 5 =>
            {
                let [x, y] = super::values(args)?;
                points.push(state.matrix.point(x, y));
            }
            "h" if !closed && !points.is_empty() && args.is_empty() => closed = true,
            "m" | "l" | "c" | "v" | "y" | "h" => complex = true,
            "W" | "W*" if !complex && args.is_empty() => {
                if !points.is_empty() {
                    path = Some(polygon_rect(&points)?);
                }
                pending = true;
            }
            "n" | "S" | "s" | "f" | "F" | "f*" | "B" | "B*" | "b" | "b*" if args.is_empty() => {
                if pending {
                    let rect = path.ok_or(UNSUPPORTED)?;
                    state.clip = Some(intersection(state.clip.unwrap_or(rect), rect)?);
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
                    .insert(name.to_vec(), crop)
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
    use super::{polygon_rect, scan};
    use lopdf::{Dictionary, Document, Stream, dictionary};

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
            assert_eq!(
                crops.get(b"Im".as_slice()),
                Some(&[0.25, 0., 0.75, 0.5]),
                "crop must be projected into the original sample grid for {path}"
            );
        }
    }

    #[test]
    fn clips_require_a_single_rectangle_in_perimeter_order() {
        let (a, b, c, d) = ([1., 2.], [1., 4.], [7., 4.], [7., 2.]);
        for path in [&[a, b, c, d][..], &[d, c, b, a, d]] {
            assert_eq!(
                polygon_rect(path).expect("rectangular path"),
                [1., 2., 7., 4.],
                "both windings have the same bounds"
            );
        }
        for path in [
            &[a, b, c][..],
            &[a, c, b, d],
            &[a, b, c, d, b],
            &[a, a, b, b],
        ] {
            assert!(polygon_rect(path).is_err(), "reject non-rectangle {path:?}");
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
            if uses.insert(id, crop).is_some_and(|old| old != crop) {
                return Err(UNSUPPORTED);
            }
            if crop == FULL {
                continue;
            }
            let (image, mask) = content_image_extract::clean_native_crop(
                document,
                id,
                crop,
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
