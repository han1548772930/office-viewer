use std::collections::{BTreeMap, BTreeSet};
use std::mem;

use lopdf::{self, Dictionary, Document, Object, ObjectId, dictionary};
use serde::Deserialize;

use crate::document::page_tree::{self, PdfError, PdfPageSpec};
use crate::navigation::destination::{self, PdfDestination};

const MAX_PAGE_LINK_EDITS: usize = 1_024;
const MAX_LINK_EDITS: usize = 16_000;
const MAX_AUTHORED_LINK_BYTES: usize = 2 * 1024 * 1024;
const MAX_INLINE_ANNOTATION_COPY_BYTES: usize = 8 * 1024 * 1024;
const MAX_INLINE_DEPTH: usize = 100;
const MAX_LINK_ID_BYTES: usize = 256;
const MAX_URI_BYTES: usize = 4096;

/// A link to add to the native page annotation list.
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfLinkSpec {
    pub id: String,
    /// Normalized [left, bottom, right, top] inside the unrotated visible page box.
    pub bounds: [f64; 4],
    pub target: PdfLinkTargetSpec,
    /// Replace the target of an original page annotation at this array index.
    #[serde(default)]
    pub replace_ordinal: Option<usize>,
    /// Displacement in unrotated, normalized CropBox coordinates from the source.
    #[serde(default)]
    pub translation: Option<[f64; 2]>,
}

impl PdfLinkSpec {
    /// Create a link on an unoccupied rectangle of the page.
    pub fn new(id: String, bounds: [f64; 4], target: PdfLinkTargetSpec) -> Self {
        Self {
            id,
            bounds,
            target,
            replace_ordinal: None,
            translation: None,
        }
    }
}

/// Destination for an authored link. Page indexes refer to the final write order.
#[derive(Debug, Clone, Deserialize)]
#[serde(
    tag = "kind",
    rename_all = "camelCase",
    rename_all_fields = "camelCase",
    deny_unknown_fields
)]
#[non_exhaustive]
pub enum PdfLinkTargetSpec {
    /// Keep the source action, including relative URI and named navigation semantics.
    Original,
    Named {
        name: String,
    },
    Page {
        page_index: usize,
        destination: Option<PdfDestination>,
    },
    Uri {
        url: String,
    },
}

fn valid_uri(url: &str) -> bool {
    // PDF URI actions carry an ASCII URI. UI callers normalize Unicode URLs first.
    let Some((scheme, address)) = url.split_once(':') else {
        return false;
    };
    if address.is_empty() || url.len() > MAX_URI_BYTES {
        return false;
    }
    let mut bytes = address.bytes();
    while let Some(byte) = bytes.next() {
        if byte == b'%' {
            if !bytes.next().is_some_and(|byte| byte.is_ascii_hexdigit())
                || !bytes.next().is_some_and(|byte| byte.is_ascii_hexdigit())
            {
                return false;
            }
        } else if !byte.is_ascii_alphanumeric() && !b"-._~:/?#[]@!$&'()*+,;=".contains(&byte) {
            return false;
        }
    }
    if scheme.eq_ignore_ascii_case("http") || scheme.eq_ignore_ascii_case("https") {
        return address
            .strip_prefix("//")
            .is_some_and(|authority_and_path| {
                !authority_and_path
                    .split(['/', '?', '#'])
                    .next()
                    .unwrap_or_default()
                    .is_empty()
            });
    }
    scheme.eq_ignore_ascii_case("mailto") || scheme.eq_ignore_ascii_case("tel")
}

fn native_rectangle(bounds: [f64; 4], visible: [f64; 4]) -> Result<Vec<Object>, PdfError> {
    let [x0, y0, x1, y1] = bounds;
    if !bounds.iter().all(|value| (0.0..=1.0).contains(value)) || x0 >= x1 || y0 >= y1 {
        return Err(PdfError::Invalid("Invalid PDF link bounds"));
    }
    let [left, bottom, right, top] = visible;
    let width = right - left;
    let height = top - bottom;
    let rectangle = [
        left + x0 * width,
        bottom + y0 * height,
        left + x1 * width,
        bottom + y1 * height,
    ];
    if !rectangle.iter().all(|value| value.is_finite())
        || rectangle[0] >= rectangle[2]
        || rectangle[1] >= rectangle[3]
    {
        return Err(PdfError::Invalid("Invalid PDF link rectangle"));
    }
    Ok(rectangle.into_iter().map(Object::Real).collect())
}

fn set_destination(
    document: &Document,
    annotation: &mut Dictionary,
    page_ids: &[ObjectId],
    link: &PdfLinkSpec,
) -> Result<(), PdfError> {
    annotation.set("NM", lopdf::text_string(&link.id));
    match &link.target {
        PdfLinkTargetSpec::Original => {
            return Err(PdfError::Invalid("Missing original PDF link"));
        }
        PdfLinkTargetSpec::Named { name } => {
            let action = match name.as_str() {
                "first" => "FirstPage",
                "last" => "LastPage",
                "previous" => "PrevPage",
                "next" => "NextPage",
                _ => return Err(PdfError::Invalid("Invalid PDF navigation action")),
            };
            annotation.set("A", dictionary! { "S" => "Named", "N" => action });
        }
        PdfLinkTargetSpec::Page {
            page_index,
            destination,
        } => {
            let target = *page_ids
                .get(*page_index)
                .ok_or(PdfError::Invalid("Invalid PDF link page index"))?;
            annotation.set(
                "Dest",
                destination::write(
                    document,
                    target,
                    destination.as_ref().unwrap_or(&PdfDestination::Fit),
                )?,
            );
        }
        PdfLinkTargetSpec::Uri { url } => {
            if !valid_uri(url) {
                return Err(PdfError::Invalid("Invalid PDF link URI"));
            }
            annotation.set(
                "A",
                dictionary! {
                    "S" => "URI", "URI" => Object::string_literal(url.as_str())
                },
            );
        }
    }
    Ok(())
}

fn charge(budget: &mut usize, bytes: usize) -> Result<(), PdfError> {
    *budget = budget.checked_sub(bytes).ok_or(PdfError::Limit)?;
    Ok(())
}

// References are copied by value. Bound copies of inline objects in shared
// annotation arrays so many pages cannot multiply arbitrary direct payloads.
pub(crate) fn charge_inline(
    value: &Object,
    budget: &mut usize,
    depth: usize,
) -> Result<(), PdfError> {
    if depth >= MAX_INLINE_DEPTH {
        return Err(PdfError::Limit);
    }
    charge(budget, mem::size_of::<Object>())?;
    let dictionary = match value {
        Object::String(bytes, _) | Object::Name(bytes) => return charge(budget, bytes.len()),
        Object::Array(items) => {
            for item in items {
                charge_inline(item, budget, depth + 1)?;
            }
            return Ok(());
        }
        Object::Dictionary(dictionary) => dictionary,
        Object::Stream(stream) => {
            charge(budget, stream.content.len())?;
            &stream.dict
        }
        _ => return Ok(()),
    };
    for (key, value) in dictionary.iter() {
        charge_inline_entry(key, value, budget, depth + 1)?;
    }
    Ok(())
}

fn charge_inline_entry(
    key: &[u8],
    value: &Object,
    budget: &mut usize,
    depth: usize,
) -> Result<(), PdfError> {
    charge(
        budget,
        key.len().saturating_add(mem::size_of::<Vec<u8>>() * 2),
    )?;
    charge_inline(value, budget, depth)
}

pub(crate) fn annotation_list<'doc>(
    document: &'doc Document,
    page: ObjectId,
) -> Result<(&'doc [Object], bool), PdfError> {
    let Ok(value) = document.get_dictionary(page)?.get(b"Annots") else {
        return Ok((&[], false));
    };
    let (indirect, value) = document.dereference(value)?;
    match value {
        Object::Array(annotations) => Ok((annotations, indirect.is_none())),
        Object::Null => Ok((&[], false)),
        _ => Err(PdfError::Invalid("Invalid PDF annotation list")),
    }
}

struct AnnotationEdit {
    page: ObjectId,
    removed: BTreeSet<usize>,
    replacements: BTreeMap<usize, Dictionary>,
    copied_annotations: Option<Vec<Object>>,
    added: Vec<Dictionary>,
}

fn original_link<'doc>(
    document: &'doc Document,
    annotations: &'doc [Object],
    ordinal: usize,
) -> Result<&'doc Dictionary, PdfError> {
    let value = annotations
        .get(ordinal)
        .ok_or(PdfError::Invalid("Unknown PDF link annotation index"))?;
    let link = document
        .dereference(value)
        .and_then(|(_, value)| value.as_dict())
        .map_err(|_| PdfError::Invalid("Invalid PDF link annotation"))?;
    if !link
        .get_deref(b"Subtype", document)
        .and_then(Object::as_name)
        .is_ok_and(|subtype| subtype == b"Link")
    {
        return Err(PdfError::Invalid("Only PDF link annotations may be edited"));
    }
    Ok(link)
}

// Build private coordinate arrays even if several pages share the original
// annotation, its Rect, or its individual QuadPoints numbers.
fn translate_link(
    document: &Document,
    original: &Dictionary,
    replacement: &mut Dictionary,
    bounds: [f64; 4],
    visible: [f64; 4],
    delta: [f64; 2],
    budget: &mut usize,
) -> Result<(), PdfError> {
    if !delta.iter().all(|v| (-1.0..=1.0).contains(v)) {
        return Err(PdfError::Invalid("Invalid PDF link displacement"));
    }
    native_rectangle(bounds, visible)?;
    let size = [visible[2] - visible[0], visible[3] - visible[1]];
    let rect = page_tree::box_coordinates(document, original.get(b"Rect")?)?;
    for i in 0..4 {
        let axis = i % 2;
        let source = ((rect[i] - visible[axis]) / size[axis]).clamp(0.0, 1.0);
        if (source + delta[axis] - bounds[i]).abs() > 1e-10 {
            return Err(PdfError::Invalid("PDF link movement must preserve size"));
        }
    }
    for key in [b"Rect".as_slice(), b"QuadPoints".as_slice()] {
        let Ok(value) = original.get(key) else { continue };
        let coords = document.dereference(value)?.1.as_array()?;
        let valid = if key == b"Rect" {
            coords.len() == 4
        } else {
            !coords.is_empty() && coords.len() % 8 == 0
        };
        if !valid {
            return Err(PdfError::Invalid("Invalid PDF link coordinate count"));
        }
        charge(budget, coords.len().saturating_mul(mem::size_of::<Object>()))?;
        let mut moved = Vec::new();
        moved.try_reserve_exact(coords.len()).map_err(|_| PdfError::Limit)?;
        for (i, coordinate) in coords.iter().enumerate() {
            let value = document.dereference(coordinate)?.1.as_float_f64()?;
            let shifted = value + delta[i % 2] * size[i % 2];
            if !shifted.is_finite() {
                return Err(PdfError::Invalid("Invalid translated PDF link coordinate"));
            }
            moved.push(Object::Real(shifted));
        }
        replacement.set(key.to_vec(), moved);
    }
    Ok(())
}

/// Write the rectangles added through the Link tool in fixed ONLYOFFICE
/// web-apps f79972a4 InsTab.js, and remove only requested native Link entries.
/// The annotation dictionaries follow x2t 17bd0351 SrcWriter/Annotation.cpp.
pub(crate) fn write_links(
    document: &mut Document,
    page_ids: &[ObjectId],
    plans: &[PdfPageSpec],
) -> Result<(), PdfError> {
    if page_ids.len() != plans.len() {
        return Err(PdfError::Invalid("PDF link plan does not match page count"));
    }
    let mut edits = Vec::new();
    let mut links_remaining = MAX_LINK_EDITS;
    let mut new_objects = 0u32;
    let mut text_remaining = MAX_AUTHORED_LINK_BYTES;
    let mut copy_remaining = MAX_INLINE_ANNOTATION_COPY_BYTES;
    for (&page, plan) in page_ids.iter().zip(plans) {
        let count = plan
            .links
            .len()
            .saturating_add(plan.remove_link_ordinals.len());
        if count == 0 {
            continue;
        }
        if count > MAX_PAGE_LINK_EDITS {
            return Err(PdfError::Limit);
        }
        charge(&mut links_remaining, count)?;
        let (original, take_direct_array) = annotation_list(document, page)?;
        let mut removed = BTreeSet::new();
        for &index in &plan.remove_link_ordinals {
            if !removed.insert(index) {
                return Err(PdfError::Invalid("Repeated PDF link annotation index"));
            }
            original_link(document, original, index)?;
        }

        let mut ids = BTreeSet::new();
        let mut replacements = BTreeMap::new();
        let mut added = Vec::new();
        let visible = plan
            .links
            .iter()
            .any(|link| link.replace_ordinal.is_none() || link.translation.is_some())
            .then(|| page_tree::visible_page_box(document, page))
            .transpose()?;
        new_objects += plan.links.len() as u32;
        for link in &plan.links {
            if link.id.trim().is_empty() || link.id.len() > MAX_LINK_ID_BYTES {
                return Err(PdfError::Invalid("Invalid PDF link identifier"));
            }
            if !ids.insert(link.id.as_str()) {
                return Err(PdfError::Invalid("Duplicate PDF link identifier"));
            }
            charge(&mut text_remaining, link.id.len())?;
            if let PdfLinkTargetSpec::Uri { url } = &link.target {
                if url.len() > MAX_URI_BYTES {
                    return Err(PdfError::Invalid("Invalid PDF link URI"));
                }
                charge(&mut text_remaining, url.len())?;
            }
            if let Some(ordinal) = link.replace_ordinal {
                if removed.contains(&ordinal) || replacements.contains_key(&ordinal) {
                    return Err(PdfError::Invalid("Conflicting PDF link annotation edits"));
                }
                let original = original_link(document, original, ordinal)?;
                let mut replacement = Dictionary::new();
                let keep_target = matches!(link.target, PdfLinkTargetSpec::Original);
                for (key, value) in original.iter() {
                    if link.translation.is_some() && matches!(key.as_slice(), b"Rect" | b"QuadPoints") {
                        continue;
                    }
                    if keep_target || !matches!(key.as_slice(), b"A" | b"Dest" | b"NM") {
                        charge_inline_entry(key, value, &mut copy_remaining, 0)?;
                        replacement.set(key.clone(), value.clone());
                    }
                }
                if let Some(delta) = link.translation {
                    translate_link(
                        document, original, &mut replacement, link.bounds,
                        visible.ok_or(PdfError::Invalid("Missing PDF link page box"))?,
                        delta, &mut copy_remaining,
                    )?;
                }
                if !keep_target {
                    set_destination(document, &mut replacement, page_ids, link)?;
                }
                replacements.insert(ordinal, replacement);
            } else {
                if link.translation.is_some() {
                    return Err(PdfError::Invalid("Cannot translate a new PDF link"));
                }
                let visible = visible.ok_or(PdfError::Invalid("Missing PDF link page box"))?;
                let mut annotation = dictionary! {
                    "Type" => "Annot",
                    "Subtype" => "Link",
                    "Rect" => native_rectangle(link.bounds, visible)?,
                    "Border" => vec![Object::Integer(0); 3],
                    "P" => page,
                };
                set_destination(document, &mut annotation, page_ids, link)?;
                added.push(annotation);
            }
        }
        let mut copied_annotations = if take_direct_array {
            None
        } else {
            if original.len() > copy_remaining / mem::size_of::<Object>() {
                return Err(PdfError::Limit);
            }
            let mut copied = Vec::new();
            copied
                .try_reserve_exact(original.len().saturating_add(added.len()))
                .map_err(|_| PdfError::Limit)?;
            Some(copied)
        };
        for (index, value) in original.iter().enumerate() {
            if removed.contains(&index) || replacements.contains_key(&index) {
                if let Some(copied) = &mut copied_annotations {
                    charge(&mut copy_remaining, mem::size_of::<Object>())?;
                    copied.push(Object::Null);
                }
                continue;
            }
            if !ids.is_empty()
                && let Ok((_, Object::Dictionary(entry))) = document.dereference(value)
                && let Ok(name) = entry.get_deref(b"NM", document)
                && name
                    .as_str()
                    .is_ok_and(|bytes| bytes.len() <= MAX_LINK_ID_BYTES * 2 + 2)
                && let Ok(name) = lopdf::decode_text_string(name)
                && ids.contains(name.as_str())
            {
                return Err(PdfError::Invalid("Duplicate PDF link identifier"));
            }
            if let Some(copied) = &mut copied_annotations {
                charge_inline(value, &mut copy_remaining, 0)?;
                copied.push(value.clone());
            }
        }
        edits.push(AnnotationEdit {
            page,
            removed,
            replacements,
            copied_annotations,
            added,
        });
    }

    if document.max_id.checked_add(new_objects).is_none() {
        return Err(PdfError::Limit);
    }
    for edit in &edits {
        let growth = edit.added.len();
        if edit.copied_annotations.is_none() && growth > 0 {
            document
                .get_dictionary_mut(edit.page)?
                .get_mut(b"Annots")?
                .as_array_mut()?
                .try_reserve_exact(growth)
                .map_err(|_| PdfError::Limit)?;
        }
    }

    // Validation precedes mutations so a rejected operation cannot partially
    // replace an annotation list. The page identities were validated above.
    for edit in edits {
        let mut annotations = match edit.copied_annotations {
            Some(copied) => copied,
            None => mem::take(
                document
                    .get_dictionary_mut(edit.page)?
                    .get_mut(b"Annots")?
                    .as_array_mut()?,
            ),
        };
        for (index, replacement) in edit.replacements {
            let id = document.try_add_object(replacement)?;
            annotations[index] = Object::Reference(id);
        }
        // Other annotation editors address the same original array. Keep
        // its slots until every editor has applied its changes.
        for index in edit.removed {
            annotations[index] = Object::Null;
        }
        for annotation in edit.added {
            let id = document.try_add_object(annotation)?;
            annotations.push(Object::Reference(id));
        }
        document
            .get_dictionary_mut(edit.page)?
            .set("Annots", annotations);
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use lopdf::{self, Document, Object, ObjectId, Stream, dictionary};

    use super::{PdfLinkSpec, PdfLinkTargetSpec, write_links};
    use crate::document::page_tree::{self, PdfError, PdfPageSpec};
    use crate::navigation::destination::PdfDestination;
    use crate::navigation::links::{self, PdfLinkTarget};

    const WORKING_BYTES: usize = 8 * 1024 * 1024;
    const OUTPUT_BYTES: usize = 256 * 1024;

    #[test]
    fn precise_authored_link_roundtrips_after_source_page_reordering() {
        let Source { mut document, .. } = source();
        let mut input = Vec::new();
        document
            .save_to(&mut input)
            .expect("serialize original page graph");
        let mut source_page = PdfPageSpec::new(Some(0), 200.0, 300.0, 90);
        source_page.links.push(PdfLinkSpec::new(
            "office-link-315".into(),
            [0.6, 0.2, 0.8, 0.6],
            PdfLinkTargetSpec::Named {
                name: "previous".into(),
            },
        ));
        source_page.links.push(PdfLinkSpec::new(
            "office-link-314".into(),
            [0.1, 0.2, 0.4, 0.6],
            PdfLinkTargetSpec::Page {
                page_index: 0,
                destination: Some(PdfDestination::Xyz {
                    left: Some(0.25),
                    top: Some(0.75),
                    zoom: Some(1.5),
                }),
            },
        ));
        let bytes = page_tree::write_pdf(
            Some(&input),
            &[PdfPageSpec::new(Some(1), 200.0, 300.0, 0), source_page],
            WORKING_BYTES,
            OUTPUT_BYTES,
        )
        .expect("write reordered links");
        let opened = Document::load_mem(&bytes).expect("reopen native file");
        let pages = page_tree::source_pages(&opened, page_tree::page_root(&opened).expect("root"))
            .expect("native page order");
        let links = links::read_links(&opened, &pages).expect("read destinations");
        assert!(links.iter().any(|link| link.id == "office-link-315"
            && matches!(link.target, PdfLinkTarget::Named { name: "previous" })));
        let link = links
            .iter()
            .find(|link| link.id == "office-link-314")
            .expect("authored link");
        assert_eq!(link.source_index, 1);
        assert!(
            matches!(
                link.target,
                PdfLinkTarget::Page {
                    source_index: 0,
                    destination: Some(PdfDestination::Xyz {
                        left: Some(0.25),
                        top: Some(0.75),
                        zoom: Some(1.5)
                    })
                }
            ),
            "native write must retain destination view and final page identity"
        );
    }

    fn numbers(values: &[i32]) -> Vec<Object> {
        values.iter().copied().map(Object::from).collect()
    }

    struct Source {
        document: Document,
        first: ObjectId,
        second: ObjectId,
        shared: ObjectId,
        removed: ObjectId,
        edited: ObjectId,
    }

    fn source() -> Source {
        let mut document = Document::with_version("1.7");
        let pages = document.new_object_id();
        let first = document.new_object_id();
        let second = document.new_object_id();
        let removed = document.add_object(dictionary! {
            "Type" => "Annot", "Subtype" => "Link", "P" => first, "Rect" => numbers(&[30, 55, 80, 75]),
            "Dest" => vec![Object::Reference(second), Object::from("Fit")],
        });
        let appearance = document.add_object(Stream::new(
            dictionary! {
                "Type" => "XObject", "Subtype" => "Form", "BBox" => numbers(&[0, 0, 25, 15]),
            },
            b"q 0 0 25 15 re S Q".to_vec(),
        ));
        let edited = document.add_object(dictionary! {
            "Type" => "Annot", "Subtype" => "Link", "P" => first,
            "Rect" => numbers(&[70, 80, 110, 100]),
            "QuadPoints" => numbers(&[70, 100, 110, 100, 70, 96, 110, 96, 72, 80, 108, 80, 110, 88, 74, 88]),
            "Border" => numbers(&[1, 1, 2]), "AP" => dictionary! { "N" => appearance },
            "Dest" => vec![Object::Reference(first), Object::from("Fit")],
        });
        let note = dictionary! {
            "Type" => "Annot", "Subtype" => "Text", "Rect" => numbers(&[85, 95, 120, 136]),
            "Contents" => lopdf::text_string("original note"),
        };
        let shared = document.add_object(vec![note.into(), removed.into(), edited.into()]);
        for id in [first, second] {
            document.objects.insert(
                id,
                dictionary! {
                    "Type" => "Page", "Parent" => pages, "Annots" => shared,
                }
                .into(),
            );
        }
        document.objects.insert(
            pages,
            dictionary! {
                "Type" => "Pages", "Count" => 2, "Kids" => vec![first.into(), second.into()],
                "MediaBox" => numbers(&[0, 0, 320, 420]), "CropBox" => numbers(&[20, 30, 220, 330]),
            }
            .into(),
        );
        let catalog = document.add_object(dictionary! { "Type" => "Catalog", "Pages" => pages });
        document.trailer.set("Root", catalog);
        Source {
            document,
            first,
            second,
            shared,
            removed,
            edited,
        }
    }

    fn entries(document: &Document, id: ObjectId) -> &[Object] {
        document
            .get_dictionary(id)
            .expect("retain source page identities")
            .get_deref(b"Annots", document)
            .expect("resolve page annotations")
            .as_array()
            .expect("annotations are an array")
    }

    #[test]
    fn translates_shared_link_geometry_without_rebuilding_native_actions() {
        let Source { mut document, first, second, edited, .. } = source();
        let original = document.get_dictionary(edited).unwrap().clone();
        let indirect = document.add_object(original.get(b"QuadPoints").unwrap().clone());
        document.get_dictionary_mut(edited).unwrap().set("QuadPoints", indirect);
        let mut page = PdfPageSpec::new(Some(0), 200.0, 300.0, 90);
        let mut link = PdfLinkSpec::new(
            "link-0-2".into(), [0.35, 80.0 / 300.0, 0.55, 100.0 / 300.0],
            PdfLinkTargetSpec::Original,
        );
        link.replace_ordinal = Some(2);
        link.translation = Some([0.1, 0.1]);
        page.links.push(link);
        write_links(&mut document, &[first], &[page]).unwrap();
        let mut bytes = Vec::new();
        document.save_to(&mut bytes).unwrap();
        let reopened = Document::load_mem(&bytes).unwrap();
        let moved = reopened.dereference(&entries(&reopened, first)[2]).unwrap().1.as_dict().unwrap();
        let untouched = reopened.dereference(&entries(&reopened, second)[2]).unwrap().1.as_dict().unwrap();
        for key in [b"Dest".as_slice(), b"AP", b"Border", b"P"] {
            assert_eq!(moved.get(key).unwrap(), untouched.get(key).unwrap());
        }
        for key in [b"Rect".as_slice(), b"QuadPoints"] {
            let before = untouched.get_deref(key, &reopened).unwrap().as_array().unwrap();
            assert_eq!(before, original.get(key).unwrap().as_array().unwrap());
            let after = moved.get_deref(key, &reopened).unwrap().as_array().unwrap();
            assert_eq!(before.len(), after.len());
            for (i, (old, new)) in before.iter().zip(after).enumerate() {
                assert_eq!(old.as_float_f64().unwrap() + [20.0, 30.0][i % 2], new.as_float_f64().unwrap());
            }
        }
    }

    #[test]
    fn rejects_invalid_link_movement_before_publishing_edits() {
        let Source { mut document, first, edited, .. } = source();
        let mut page = PdfPageSpec::new(Some(0), 200.0, 300.0, 0);
        let mut link = PdfLinkSpec::new(
            "link-0-2".into(), [0.35, 80.0 / 300.0, 0.55, 100.0 / 300.0],
            PdfLinkTargetSpec::Original,
        );
        link.replace_ordinal = Some(2);
        page.links.push(link);
        for delta in [[f64::NAN, 0.0], [0.1, 0.2], [2.0, 0.1]] {
            page.links[0].translation = Some(delta);
            assert!(write_links(&mut document, &[first], &[page.clone()]).is_err());
        }
        page.links[0].translation = Some([0.1, 0.1]);
        document.get_dictionary_mut(edited).unwrap().set("QuadPoints", numbers(&[70, 80]));
        assert!(write_links(&mut document, &[first], &[page]).is_err());
        assert_eq!(entries(&document, first)[2], Object::Reference(edited));
    }

    #[test]
    fn clipped_link_retains_full_dimensions_when_moved_into_the_visible_page() {
        let Source { mut document, first, second, removed, .. } = source();
        document.get_dictionary_mut(removed).unwrap().set("Rect", numbers(&[0, 60, 80, 90]));
        let original = links::read_links(&document, &[first, second]).unwrap();
        let before = original.iter().find(|l| l.source_index == 0 && l.ordinal == 1).unwrap();
        assert_eq!(before.bounds, [0.0, 0.1, 0.3, 0.2]);
        assert_eq!(before.unclipped_bounds, Some([-0.1, 0.1, 0.3, 0.2]));
        let mut page = PdfPageSpec::new(Some(0), 200.0, 300.0, 0);
        let mut edit = PdfLinkSpec::new(before.id.clone(), [0.2, 0.1, 0.5, 0.2], PdfLinkTargetSpec::Original);
        edit.translation = Some([0.2, 0.0]);
        edit.replace_ordinal = Some(1);
        page.links.push(edit);
        write_links(&mut document, &[first], &[page]).unwrap();
        let mut bytes = Vec::new();
        document.save_to(&mut bytes).unwrap();
        let reopened = Document::load_mem(&bytes).unwrap();
        let after = links::read_links(&reopened, &[first, second]).unwrap();
        let moved = after.iter().find(|l| l.source_index == 0 && l.ordinal == 1).unwrap();
        assert_eq!(moved.bounds, [0.1, 0.1, 0.5, 0.2]);
        assert!(moved.unclipped_bounds.is_none());
        let unchanged = after.iter().find(|l| l.source_index == 1 && l.ordinal == 1).unwrap();
        assert_eq!(unchanged.unclipped_bounds, before.unclipped_bounds);
    }

    #[test]
    fn malformed_link_quads_fall_back_to_the_whole_rectangle() {
        for points in [
            vec![70, 100],
            vec![70, 100, 110, 100, 110, 100, 70, 100],
            vec![
                70, 80, 110, 80, 110, 100, 70, 100, 69, 80, 110, 80, 110, 100, 69, 100,
            ],
        ] {
            let Source {
                mut document,
                first,
                second,
                edited,
                ..
            } = source();
            let array = document.add_object(numbers(&points));
            document
                .get_dictionary_mut(edited)
                .unwrap()
                .set("QuadPoints", array);
            let links = links::read_links(&document, &[first, second]).unwrap();
            let link = links
                .iter()
                .find(|l| l.source_index == 0 && l.ordinal == 2)
                .unwrap();
            assert!(link.quads.is_empty());
            assert_eq!(link.bounds, [0.25, 50.0 / 300.0, 0.45, 70.0 / 300.0]);
        }
    }

    #[test]
    fn native_write_round_trips_links_without_changing_shared_annotations() {
        let Source {
            mut document,
            first,
            second,
            shared,
            removed,
            edited,
        } = source();
        let mut input = Vec::new();
        document
            .save_to(&mut input)
            .expect("serialize original PDFs with shared annotations");

        let mut rotated = PdfPageSpec::new(Some(0), 200.0, 300.0, 90);
        rotated.remove_link_ordinals.push(1);
        let mut replacement = PdfLinkSpec::new(
            "office-link-1".into(),
            [0.0, 0.0, 1.0, 1.0],
            PdfLinkTargetSpec::Uri {
                url: "https://example.test/a%20b".into(),
            },
        );
        replacement.replace_ordinal = Some(2);
        rotated.links.push(replacement);
        rotated.links.push(PdfLinkSpec::new(
            "office-link-2".into(),
            [0.125, 0.25, 0.5, 0.75],
            PdfLinkTargetSpec::Page {
                page_index: 0,
                destination: None,
            },
        ));
        let output = page_tree::write_pdf(
            Some(&input),
            &[PdfPageSpec::new(Some(1), 200.0, 300.0, 0), rotated],
            WORKING_BYTES,
            OUTPUT_BYTES,
        )
        .expect("write and rotate the page with authored and removed links");
        let reopened = Document::load_mem(&output).expect("reopen the native PDF after link edits");

        let untouched = reopened
            .get_dictionary(second)
            .expect("untouched page must survive");
        assert_eq!(
            untouched.get(b"Annots").and_then(Object::as_reference).ok(),
            Some(shared)
        );
        let original = entries(&reopened, second);
        assert_eq!(&original[1..], &[removed.into(), edited.into()]);
        let saved = entries(&reopened, first);
        assert_eq!(
            saved.len(),
            3,
            "write one deletion, one replacement, and one addition"
        );
        assert_eq!(
            saved[0], original[0],
            "retain inline non-link annotations during copy on write"
        );
        let decoded =
            links::read_links(&reopened, &[second, first]).expect("read retained geometry");
        let updated = decoded
            .iter()
            .find(|link| link.id == "office-link-1")
            .expect("replacement");
        assert_eq!(
            updated.quads,
            [
                [
                    0.25,
                    70.0 / 300.0,
                    0.45,
                    70.0 / 300.0,
                    0.45,
                    66.0 / 300.0,
                    0.25,
                    66.0 / 300.0
                ],
                [
                    0.26,
                    50.0 / 300.0,
                    0.44,
                    50.0 / 300.0,
                    0.45,
                    58.0 / 300.0,
                    0.27,
                    58.0 / 300.0
                ],
            ]
        );
        let previous = reopened
            .get_dictionary(edited)
            .expect("other page still refers to the original link");
        let replacement = reopened
            .dereference(&saved[1])
            .expect("resolve replaced link")
            .1
            .as_dict()
            .expect("replacement is a native annotation");
        for key in [b"Rect".as_slice(), b"QuadPoints", b"Border", b"AP", b"P"] {
            assert_eq!(
                replacement.get(key).ok(),
                previous.get(key).ok(),
                "replacement preserves native field {key:?}"
            );
        }
        assert!(
            previous.has(b"Dest") && !replacement.has(b"Dest"),
            "the old destination remains only on the unedited link"
        );
        let action = replacement
            .get_deref(b"A", &reopened)
            .expect("write URI as a PDF action")
            .as_dict()
            .expect("native URI action dictionary");
        assert_eq!(
            action.get(b"S").and_then(Object::as_name).ok(),
            Some(b"URI".as_slice())
        );
        assert_eq!(
            action.get(b"URI").and_then(Object::as_str).ok(),
            Some(b"https://example.test/a%20b".as_slice())
        );
        assert_eq!(
            replacement.get(b"NM").and_then(Object::as_str).ok(),
            Some(b"office-link-1".as_slice())
        );

        let annotation = reopened
            .dereference(&saved[2])
            .expect("resolve added link")
            .1
            .as_dict()
            .expect("added object is a PDF annotation");
        let rectangle = annotation
            .get(b"Rect")
            .expect("link stores a user-space rectangle");
        assert_eq!(
            page_tree::box_coordinates(&reopened, rectangle).expect("valid rectangle"),
            [45.0, 105.0, 120.0, 255.0]
        );
        assert_eq!(
            annotation.get(b"P").and_then(Object::as_reference).ok(),
            Some(first)
        );
        let destination = annotation
            .get(b"Dest")
            .and_then(Object::as_array)
            .expect("write native local destination");
        assert_eq!(
            destination,
            &[Object::Reference(second), Object::from("Fit")]
        );
    }

    #[test]
    fn rejects_invalid_edit_batches_before_changing_direct_or_shared_annotation_lists() {
        let Source {
            mut document,
            first,
            second,
            shared,
            ..
        } = source();
        let direct = entries(&document, first).to_vec();
        document
            .get_dictionary_mut(first)
            .expect("direct page fixture")
            .set("Annots", direct.clone());
        let count = document.objects.len();
        let mut edit = PdfPageSpec::new(Some(0), 200.0, 300.0, 0);
        edit.links.push(PdfLinkSpec::new(
            "office-link-1".into(),
            [0.0, 0.0, 0.5, 0.5],
            PdfLinkTargetSpec::Page {
                page_index: 1,
                destination: None,
            },
        ));
        let mut invalid = PdfPageSpec::new(Some(1), 200.0, 300.0, 0);
        invalid.remove_link_ordinals.push(0);
        let result = write_links(&mut document, &[first, second], &[edit.clone(), invalid]);
        assert!(
            matches!(result, Err(PdfError::Invalid(_))),
            "a text-note ordinal cannot be deleted as a link"
        );
        assert_eq!(
            document.objects.len(),
            count,
            "a rejected page invalidates the batch before publishing new objects"
        );
        assert_eq!(
            entries(&document, first),
            direct,
            "a rejected batch must leave the direct annotation array intact"
        );
        assert_eq!(
            document
                .get_dictionary(second)
                .expect("shared page fixture")
                .get(b"Annots")
                .and_then(Object::as_reference)
                .ok(),
            Some(shared)
        );

        edit.links[0].replace_ordinal = Some(1);
        edit.remove_link_ordinals.push(1);
        assert!(
            matches!(
                write_links(&mut document, &[first], &[edit.clone()]),
                Err(PdfError::Invalid(_))
            ),
            "one original link slot cannot be removed and replaced in the same batch"
        );
        edit.remove_link_ordinals.clear();
        edit.links[0].target = PdfLinkTargetSpec::Uri {
            url: "javascript:alert(1)".into(),
        };
        assert!(
            matches!(
                write_links(&mut document, &[first], &[edit.clone()]),
                Err(PdfError::Invalid(_))
            ),
            "URI actions are restricted to known protocols"
        );
        assert_eq!(
            entries(&document, first),
            direct,
            "invalid replacements must preserve the original target"
        );

        edit.links[0].replace_ordinal = None;
        edit.links[0].target = PdfLinkTargetSpec::Uri {
            url: "mailto:team@example.test".into(),
        };
        write_links(&mut document, &[first], &[edit]).expect("append to a direct annotation array");
        assert_eq!(
            &entries(&document, first)[..direct.len()],
            direct,
            "appending to a direct array preserves the old order"
        );
    }
}
