//! Permanent PDF region redaction followed by a fresh native write.
//!
//! Reference: ONLYOFFICE x2t 17bd0351, core/PdfFile/PdfEditor.cpp and
//! SrcWriter/RedactOutputDev.cpp. The writer applies a visible fill after removing
//! the underlying marks. Coordinates use the current visible page and rotation.

use std::collections::{BTreeMap, BTreeSet, HashMap};

use lopdf::content::{Content, Operation};
use lopdf::{DecompressError, Dictionary, Document, Object, ObjectId, Stream, StringFormat};
use pdf_oxide::PdfDocument;
use pdf_oxide::fonts::FontInfo;
use pdf_oxide::geometry::{Point, Rect};
use pdf_oxide::object::Object as RenderObject;
use pdf_oxide::redaction::overlay;
use pdf_oxide::redaction::{DEFAULT_EDGE_PADDING, RedactionOptions, RedactionRegion, RegionSet};
use serde::Deserialize;

use crate::content::content_objects::{AuthorHit, RedactionLayer};
use crate::document::page_boxes;
use crate::document::page_tree::{self, PdfError};
use crate::security::redaction_annotations;
use crate::security::redaction_images::{self, ImageBudget};
use crate::security::redaction_xobjects::{self, RewrittenXObject};

pub(super) mod native_crops;

const MAX_PAGES: usize = 4_000;
const MAX_REGIONS: usize = 4_096;
const MAX_PAGE_REGIONS: usize = 256;
const MAX_PAGE_CONTENT: usize = 512 * 1024;
const MAX_STREAMS_PER_PAGE: usize = 128;
const MAX_PAGE_OPERATIONS: usize = 32_768;
const MAX_PAGE_GLYPHS: usize = 65_536;
const MAX_SHOW_BYTES: usize = 16_384;
const MAX_PAGE_FONTS: usize = 64;
const MAX_STACK: usize = 128;
const MAX_FORM_DEPTH: usize = 32;
const MAX_FORM_VISITS: usize = 1_024;
const MAX_RECTANGLE_FRAGMENTS: usize = 2_048;
const MAX_COORDINATE: f64 = 1_000_000.0;

/// A rectangle in upper-left normalized coordinates on the rotated visible page.
#[derive(Clone, Copy, Debug, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfRedactionRect {
    pub x: f64,
    pub y: f64,
    pub width: f64,
    pub height: f64,
    #[serde(default)]
    pub fill: Option<[u8; 3]>,
    /// Target text by glyph advance center for search and selection marks.
    #[serde(default)]
    pub text_selection: bool,
}

impl PdfRedactionRect {
    /// Mark the given rectangle for an opaque black redaction.
    pub fn new(x: f64, y: f64, width: f64, height: f64) -> Self {
        Self {
            x,
            y,
            width,
            height,
            fill: None,
            text_selection: false,
        }
    }
}

/// Regions on one source page, with the display rotation used to author them.
#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfRedactionPage {
    pub source_index: usize,
    pub rotation: i32,
    pub regions: Vec<PdfRedactionRect>,
    /// Remove supported independent annotations completely covered by an area mark.
    #[serde(default)]
    pub remove_covered_annotations: bool,
    /// Explicitly remove intersecting author objects, including portions outside area marks.
    #[serde(default)]
    pub remove_intersecting_objects: bool,
}

impl PdfRedactionPage {
    /// Bind normalized regions to the supplied page and display rotation.
    pub fn new(source_index: usize, rotation: i32, regions: Vec<PdfRedactionRect>) -> Self {
        Self {
            source_index,
            rotation,
            regions,
            remove_covered_annotations: false,
            remove_intersecting_objects: false,
        }
    }
}

/// Apply all regions atomically. Unverifiable content on a target page or a
/// surviving reference to redacted bytes causes the whole operation to fail.
pub fn redact_pdf(
    bytes: &[u8],
    pages: &[PdfRedactionPage],
    working_bytes: usize,
    output_bytes: usize,
) -> Result<Vec<u8>, PdfError> {
    validate_plan(pages)?;
    let document = page_tree::load_pdf(bytes, working_bytes)?;
    rewrite_document(document, bytes, Some(pages), working_bytes, output_bytes)
}

/// Remove page content outside the intersection of inherited MediaBox and
/// CropBox. Reuse the bounded native operator, image and Form rewrite. Internal
/// empty region lists describe the exterior, never accepted by redact_pdf.
pub(super) fn clean_cropped_content(
    document: Document,
    bytes: &[u8],
    working_bytes: usize,
    output_bytes: usize,
) -> Result<Vec<u8>, PdfError> {
    rewrite_document(document, bytes, None, working_bytes, output_bytes)
}

fn rewrite_document(
    mut document: Document,
    bytes: &[u8],
    requested: Option<&[PdfRedactionPage]>,
    working_bytes: usize,
    output_bytes: usize,
) -> Result<Vec<u8>, PdfError> {
    let output_limit = output_bytes.min(working_bytes / 6);
    let page_limit = MAX_PAGE_CONTENT.min(working_bytes / 256);
    if output_limit == 0 || page_limit == 0 {
        return Err(PdfError::Limit);
    }
    if page_tree::has_signatures(&document) {
        return Err(PdfError::Signed);
    }
    validate_catalog(&document)?;
    let native_pages = page_tree::source_pages(&document, page_tree::page_root(&document)?)?;
    let mut cropped = Vec::new();
    let pages = if let Some(requested) = requested {
        requested
    } else {
        for (index, &id) in native_pages.iter().enumerate() {
            let Some(crop) = page_tree::inherited(&document, id, b"CropBox")? else {
                continue;
            };
            let crop = page_tree::box_coordinates(&document, crop)?;
            let media = page_tree::inherited(&document, id, b"MediaBox")?
                .ok_or(PdfError::Invalid("Missing PDF MediaBox"))?;
            let media = page_tree::box_coordinates(&document, media)?;
            if crop[0].max(media[0]) >= crop[2].min(media[2])
                || crop[1].max(media[1]) >= crop[3].min(media[3])
            {
                return Err(PdfError::Invalid("Empty PDF crop intersection"));
            }
            if page_tree::visible_page_box(&document, id)? != media {
                if cropped.len() >= MAX_PAGES || (cropped.len() + 1) * 4 > MAX_REGIONS {
                    return Err(PdfError::Limit);
                }
                cropped.push(PdfRedactionPage::new(index, 0, Vec::new()));
            }
        }
        if cropped.is_empty() {
            return page_tree::serialize(&mut document, output_limit);
        }
        cropped.as_slice()
    };
    // FontInfo supplies the standard PDF font widths. It is given only a
    // synthetic dictionary of verified standard-font fields from the native graph.
    let font_document = PdfDocument::from_bytes(bytes.to_vec()).map_err(PdfError::Render)?;
    if font_document.is_encrypted() {
        return Err(PdfError::Protected);
    }
    let mut retired = BTreeSet::new();
    let mut rewritten_bytes = 0usize;
    let mut split_objects = false;
    let mut replacements = redaction_xobjects::Replacements::default();
    let mut image_budget = ImageBudget::new(working_bytes);
    for target in pages {
        let id = *native_pages
            .get(target.source_index)
            .ok_or(PdfError::Invalid(
                "PDF redaction page is outside the document",
            ))?;
        let output = rewrite_page(
            &document,
            &font_document,
            id,
            target,
            page_limit,
            output_limit.saturating_sub(rewritten_bytes),
            &mut retired,
            &mut image_budget,
        )?;
        rewritten_bytes = rewritten_bytes
            .checked_add(output.data.len())
            .ok_or(PdfError::Limit)?;
        if let Some(layer) = &output.author_layer {
            split_objects |= layer.has_fragments();
            rewritten_bytes = rewritten_bytes.checked_add(layer.encoded_bytes()).ok_or(PdfError::Limit)?;
        }
        for image in output.objects.values() {
            rewritten_bytes = rewritten_bytes
                .checked_add(image.encoded_bytes())
                .ok_or(PdfError::Limit)?;
        }
        if rewritten_bytes > output_limit {
            return Err(PdfError::Limit);
        }
        for removed in output.fully_removed { replacements.remove(removed)?; }
        let mut resources = output.resources;
        if let Some(resources) = &mut resources {
            replacements.install(&mut document, resources, output.objects)?;
        }
        let stream = document.try_add_object(Stream::new(Dictionary::new(), output.data))?;
        let page = document.get_dictionary_mut(id)?;
        page.set("Contents", Object::Reference(stream));
        if let Some(resources) = resources {
            page.set("Resources", resources);
        }
        if let Some(annotations) = output.annotations {
            if annotations.is_empty() {
                page.remove(b"Annots");
            } else {
                page.set("Annots", annotations);
            }
        }
        page.remove(b"Thumb");
        if let Some(layer) = output.author_layer {
            layer.install(&mut document, id, stream, &mut replacements)?;
        }
    }
    drop(font_document);
    if split_objects {
        // A split may fit a page but exceed the document-wide author budget.
        crate::content::content_objects::read_content_objects(&document, &native_pages)?;
    }

    // Xref and object streams are regenerated by the native full writer.
    // Any old content object that is still reachable can still be recovered.
    document.trailer.remove(b"Prev");
    document.trailer.remove(b"XRefStm");
    document.prune_objects();
    if retired.iter().any(|id| document.objects.contains_key(id)) {
        return Err(PdfError::Invalid(
            "PDF redaction content is referenced elsewhere",
        ));
    }
    page_tree::serialize(&mut document, output_limit)
}

fn validate_plan(pages: &[PdfRedactionPage]) -> Result<(), PdfError> {
    if pages.is_empty() {
        return Err(PdfError::Invalid("No PDF regions selected for redaction"));
    }
    if pages.len() > MAX_PAGES {
        return Err(PdfError::Limit);
    }
    let mut indices = BTreeSet::new();
    let mut count = 0;
    for page in pages {
        if !indices.insert(page.source_index)
            || page.regions.is_empty()
            || ![0, 90, 180, 270].contains(&page.rotation)
        {
            return Err(PdfError::Invalid("Invalid PDF redaction page"));
        }
        count += page.regions.len();
        if page.regions.len() > MAX_PAGE_REGIONS || count > MAX_REGIONS {
            return Err(PdfError::Limit);
        }
        if page.remove_intersecting_objects && page.regions.iter().any(|area| area.text_selection) {
            return Err(PdfError::Invalid(
                "Whole object removal requires PDF area marks",
            ));
        }
    }
    Ok(())
}

fn validate_catalog(document: &Document) -> Result<(), PdfError> {
    let catalog = document.catalog()?;
    let alternate = catalog
        .get(b"NeedsRendering")
        .ok()
        .map(|value| document.dereference(value)?.1.as_bool())
        .transpose()?
        .unwrap_or(false);
    if catalog.has(b"StructTreeRoot") || alternate {
        return Err(PdfError::Invalid(
            "PDF redaction cannot verify tagged or alternate page content",
        ));
    }
    if let Ok(form) = catalog.get(b"AcroForm")
        && document.dereference(form)?.1.as_dict()?.has(b"XFA")
    {
        return Err(PdfError::Invalid("PDF redaction cannot verify XFA content"));
    }
    Ok(())
}

struct RewrittenPage {
    annotations: Option<Vec<Object>>,
    author_layer: Option<RedactionLayer>,
    fully_removed: BTreeSet<ObjectId>,
    data: Vec<u8>,
    resources: Option<Dictionary>,
    objects: BTreeMap<Vec<u8>, RewrittenXObject>,
}

struct RewriteContext<'task> {
    document: &'task Document,
    font_document: &'task PdfDocument,
    retired: &'task mut BTreeSet<ObjectId>,
    image_budget: &'task mut ImageBudget,
    input_left: usize,
    operators_left: usize,
    glyphs_left: usize,
    forms_left: usize,
    active_forms: BTreeSet<ObjectId>,
    fully_removed: BTreeSet<ObjectId>,
}

fn rewrite_page(
    document: &Document,
    font_document: &PdfDocument,
    id: ObjectId,
    page: &PdfRedactionPage,
    input_limit: usize,
    output_limit: usize,
    retired: &mut BTreeSet<ObjectId>,
    image_budget: &mut ImageBudget,
) -> Result<RewrittenPage, PdfError> {
    let dictionary = document.get_dictionary(id)?;
    if dictionary.has(b"StructParents")
        || dictionary.has(b"StructParent")
        || dictionary.has(b"PresSteps")
        || dictionary.has(b"Alternates")
    {
        return Err(PdfError::Invalid(
            "PDF redaction cannot verify alternate page content",
        ));
    }
    let geometry = page_tree::visible_page_box(document, id)?;
    let crop = page.regions.is_empty();
    let mut regions = RegionSet::new(page.source_index);
    let mut area_regions = RegionSet::new(page.source_index);
    let mut text_regions = Vec::new();
    if page.regions.is_empty() {
        // PDF page rotation never changes the crop in default user space.
        // Cover the full accepted coordinate range, including off-media marks.
        if !geometry.iter().all(|&value| valid_coordinate(value)) {
            return Err(PdfError::Invalid("Unsupported PDF crop coordinates"));
        }
        let [l, b, r, t] = geometry.map(|value| value as f32);
        if r <= l || t <= b {
            return Err(PdfError::Invalid("Degenerate PDF crop"));
        }
        let m = MAX_COORDINATE as f32;
        for [x0, y0, x1, y1] in [
            [-m, -m, l, m], [r, -m, m, m], [l, -m, r, b], [l, t, r, m],
        ] {
            if x0 < x1 && y0 < y1 {
                let exterior = RedactionRegion::from_rect(x0, y0, x1, y1, None);
                regions.push(exterior.clone());
                area_regions.push(exterior);
            }
        }
    }
    for area in &page.regions {
        let region = native_region(*area, geometry, page.rotation)?;
        regions.push(region.clone());
        if area.text_selection {
            text_regions.push((region, false));
        } else {
            area_regions.push(region);
        }
    }
    let annotations = redaction_annotations::plan(
        document, id, page, geometry, retired, input_limit, |bounds| {
            if !bounds.iter().all(|&value| valid_coordinate(value)) {
                return Err(PdfError::Invalid("PDF redaction cannot verify annotation bounds"));
            }
            Ok(overlaps(&regions, &rect(bounds, 0.01), crop))
        },
    )?;
    if let Ok(thumbnail) = dictionary.get(b"Thumb") {
        let (object_id, object) = referenced_object(document, thumbnail)?;
        object.as_stream()?;
        retired.insert(object_id);
    }
    let resources = page_tree::inherited(document, id, b"Resources")?
        .map(|resources| resolved_dictionary(document, resources))
        .transpose()?;
    let fonts = resources
        .and_then(|resources| resources.get(b"Font").ok())
        .map(|fonts| resolved_dictionary(document, fonts))
        .transpose()?;
    let xobjects = resources
        .and_then(|resources| resources.get(b"XObject").ok())
        .map(|objects| resolved_dictionary(document, objects))
        .transpose()?;
    let mut rewrite = PageRewrite::new(
        &regions,
        crop,
        area_regions,
        text_regions,
        input_limit * 8,
        output_limit,
    );
    let mut streams = content_streams(document, dictionary, retired)?;
    let mut layer_budget = input_limit.min(output_limit);
    let author_cuts: Vec<_> = rewrite.area_regions.regions.iter()
        .map(|region| region.bbox.map(f64::from)).collect();
    let author_layer = RedactionLayer::plan(document, id, retired, &mut layer_budget,
        page.remove_intersecting_objects,
        image_budget, &rewrite.area_regions, output_limit, |bounds| {
        if !bounds.iter().all(|&value| valid_coordinate(value)) {
            return Err(PdfError::Invalid("Invalid PDF author layer coordinates"));
        }
        if !overlaps(&regions, &rect(bounds, 0.0), crop) { return Ok(AuthorHit::Keep); }
        if fully_covered(bounds, &author_cuts) { return Ok(AuthorHit::Remove); }
        if !rewrite.text_regions.is_empty() || !overlaps(&rewrite.area_regions, &rect(bounds, 0.0), crop) {
            return Err(PdfError::Invalid("PDF text redaction intersects an authored object"));
        }
        Ok(AuthorHit::Partial)
    })?;
    if let Some(layer) = &author_layer {
        rewrite.total_limit = output_limit.checked_sub(layer.encoded_bytes()).ok_or(PdfError::Limit)?;
        rewrite.output_limit = rewrite.output_limit.min(rewrite.total_limit);
        if streams.pop() != Some(layer.overlay) {
            return Err(PdfError::Invalid("PDF author overlay is not the last page stream"));
        }
    }
    let mut context = RewriteContext {
        document,
        font_document,
        retired,
        image_budget,
        input_left: input_limit - (input_limit.min(output_limit) - layer_budget),
        operators_left: MAX_PAGE_OPERATIONS,
        glyphs_left: MAX_PAGE_GLYPHS,
        forms_left: MAX_FORM_VISITS,
        active_forms: BTreeSet::new(),
        fully_removed: BTreeSet::new(),
    };
    for stream in streams {
        let stream = document
            .objects
            .get(&stream)
            .ok_or(PdfError::Invalid("Missing original PDF redaction content"))?
            .as_stream()?;
        let body = decode_content(stream, context.input_left)?;
        context.input_left -= body.len();
        let content = Content::decode_strict(&body)?;
        rewrite.add_operations(content.operations, fonts, xobjects, resources, &mut context)?;
    }
    if let Some(layer) = &author_layer {
        if rewrite.graphics.ctm.0 != Transform::IDENTITY.0
            || rewrite.retained_objects.contains(&layer.key)
            || rewrite.removed_objects.contains_key(&layer.key)
        {
            return Err(PdfError::Invalid("Unexpected PDF author layer transform or reuse"));
        }
    }
    let resources = rewrite.detach_resources(resources, xobjects, context.retired)?;
    let objects = std::mem::take(&mut rewrite.rewritten_objects);
    Ok(RewrittenPage {
        annotations,
        author_layer,
        fully_removed: context.fully_removed,
        data: if page.regions.is_empty() {
            rewrite.finish_content()?
        } else {
            rewrite.finish()?
        },
        resources,
        objects,
    })
}

impl PageRewrite<'_> {
    fn detach_resources(
        &self,
        resources: Option<&Dictionary>,
        xobjects: Option<&Dictionary>,
        retired: &mut BTreeSet<ObjectId>,
    ) -> Result<Option<Dictionary>, PdfError> {
        let resources = if xobjects.is_none() {
            None
        } else {
            if self
                .removed_objects
                .keys()
                .any(|name| self.retained_objects.contains(name))
            {
                return Err(PdfError::Invalid(
                    "PDF redaction cannot remove an XObject reused outside the region",
                ));
            }
            let mut resources = resources
                .ok_or(PdfError::Invalid("Missing PDF redaction image resources"))?
                .clone();
            let originals =
                xobjects.ok_or(PdfError::Invalid("Missing PDF redaction XObject resources"))?;
            let mut xobjects = Dictionary::new();
            // Only Do can consume an XObject in the verified operator subset.
            // Drop unused bindings as well, including the caller's Form binding
            // when a legacy child inherits its resource dictionary.
            for name in &self.retained_objects {
                xobjects.set(name.clone(), originals.get(name)?.clone());
            }
            for id in self.removed_objects.values() {
                retired.insert(*id);
            }
            if xobjects.is_empty() {
                resources.remove(b"XObject");
            } else {
                resources.set("XObject", xobjects);
            }
            Some(resources)
        };
        for object in self.rewritten_objects.values() {
            if let RewrittenXObject::Image { image, .. } = object
                && let Some((id, _)) = &image.mask
            {
                retired.insert(*id);
            }
        }
        Ok(resources)
    }
}

fn native_region(
    area: PdfRedactionRect,
    geometry: [f64; 4],
    rotation: i32,
) -> Result<RedactionRegion, PdfError> {
    let right = area.x + area.width;
    let bottom = area.y + area.height;
    if ![area.x, area.y, right, bottom]
        .iter()
        .all(|value| (0.0..=1.0).contains(value))
        || area.width <= 0.0
        || area.height <= 0.0
    {
        return Err(PdfError::Invalid("Invalid PDF redaction rectangle"));
    }
    let first = page_boxes::user_point(geometry, rotation, [area.x, area.y]);
    let second = page_boxes::user_point(geometry, rotation, [right, bottom]);
    let bounds = page_boxes::enclosing(first, second);
    if !bounds.iter().all(|value| valid_coordinate(*value)) {
        return Err(PdfError::Invalid(
            "PDF redaction exceeds the supported coordinate range",
        ));
    }
    let [left, bottom, right, top] = bounds.map(|value| value as f32);
    if right - left < 0.001 || top - bottom < 0.001 {
        return Err(PdfError::Invalid("PDF redaction rectangle is too small"));
    }
    Ok(RedactionRegion::from_rect(
        left,
        bottom,
        right,
        top,
        area.fill
            .map(|fill| fill.map(|channel| f32::from(channel) / 255.0)),
    ))
}

fn referenced_object<'document>(
    document: &'document Document,
    reference: &Object,
) -> Result<(ObjectId, &'document Object), PdfError> {
    let id = reference.as_reference()?;
    let object = document.objects.get(&id).ok_or(PdfError::Invalid(
        "Missing indirect PDF object in redaction target",
    ))?;
    Ok((id, object))
}

fn resolved_dictionary<'document>(
    document: &'document Document,
    object: &'document Object,
) -> Result<&'document Dictionary, PdfError> {
    Ok(document.dereference(object)?.1.as_dict()?)
}

pub(super) fn content_streams(
    document: &Document,
    page: &Dictionary,
    retired: &mut BTreeSet<ObjectId>,
) -> Result<Vec<ObjectId>, PdfError> {
    let Ok(contents) = page.get(b"Contents") else {
        return Ok(Vec::new());
    };
    let list = match contents {
        Object::Reference(_) => {
            let (id, contents) = referenced_object(document, contents)?;
            retired.insert(id);
            match contents {
                Object::Stream(_) => return Ok(vec![id]),
                Object::Array(list) => list,
                _ => return Err(PdfError::Invalid("Invalid PDF redaction content reference")),
            }
        }
        Object::Array(list) => list,
        _ => return Err(PdfError::Invalid("Invalid PDF redaction content")),
    };
    if list.len() > MAX_STREAMS_PER_PAGE {
        return Err(PdfError::Limit);
    }
    let mut ids = Vec::new();
    for reference in list {
        let (id, object) = referenced_object(document, reference)?;
        object.as_stream()?;
        retired.insert(id);
        ids.push(id);
    }
    Ok(ids)
}

pub(super) fn decode_content(stream: &Stream, remaining: usize) -> Result<Vec<u8>, PdfError> {
    // Alternate contents and non-stream metadata cannot be detached safely here.
    if stream
        .dict
        .iter()
        .any(|(key, _)| !matches!(key.as_slice(), b"Length" | b"Filter" | b"DecodeParms"))
    {
        return Err(PdfError::Invalid(
            "PDF redaction content stream has unsupported properties",
        ));
    }
    decode_content_bytes(stream, remaining)
}

fn decode_content_bytes(stream: &Stream, remaining: usize) -> Result<Vec<u8>, PdfError> {
    if stream.dict.has(b"DecodeParms") {
        return Err(PdfError::Invalid(
            "PDF redaction cannot verify stream decode parameters",
        ));
    }
    if stream.dict.has(b"Filter") {
        let filters = stream.filters()?;
        if filters.is_empty()
            || !filters.iter().all(|filter| {
                matches!(
                    *filter,
                    b"FlateDecode"
                        | b"Fl"
                        | b"ASCII85Decode"
                        | b"A85"
                        | b"ASCIIHexDecode"
                        | b"AHx"
                        | b"RunLengthDecode"
                        | b"RL"
                )
            })
        {
            return Err(PdfError::Invalid(
                "PDF redaction cannot verify content stream filters",
            ));
        }
    } else if stream.content.len() > remaining {
        return Err(PdfError::Limit);
    }
    let decoded =
        stream
            .decompressed_content_with_limit(remaining)
            .map_err(|error| match error {
                lopdf::Error::Decompress(DecompressError::MemoryLimitExceeded { .. }) => {
                    PdfError::Limit
                }
                _ => error.into(),
            })?;
    if decoded.len() > remaining {
        return Err(PdfError::Limit);
    }
    Ok(decoded)
}

#[derive(Clone, Copy)]
struct Transform([f64; 6]);

impl Transform {
    const IDENTITY: Self = Self([1.0, 0.0, 0.0, 1.0, 0.0, 0.0]);

    fn translated(self, x: f64, y: f64) -> Result<Self, PdfError> {
        Self([1.0, 0.0, 0.0, 1.0, x, y]).then(self)
    }

    fn then(self, next: Self) -> Result<Self, PdfError> {
        let [a, b, c, d, e, f] = self.0;
        let [p, q, r, s, u, v] = next.0;
        let matrix = [
            a * p + b * r,
            a * q + b * s,
            c * p + d * r,
            c * q + d * s,
            e * p + f * r + u,
            e * q + f * s + v,
        ];
        if !matrix.iter().all(|number| valid_coordinate(*number)) {
            return Err(PdfError::Invalid("Unverifiable PDF redaction transform"));
        }
        Ok(Self(matrix))
    }

    fn point(self, x: f64, y: f64) -> [f64; 2] {
        let [a, b, c, d, e, f] = self.0;
        [a * x + c * y + e, b * x + d * y + f]
    }
}

fn valid_coordinate(value: f64) -> bool {
    (-MAX_COORDINATE..=MAX_COORDINATE).contains(&value)
}

// Ordinary redactions use proportional padding. A crop exterior extends to
// the coordinate limit, so its height must never scale the visible margin.
fn overlaps(regions: &RegionSet, mark: &Rect, crop: bool) -> bool {
    if !crop { return regions.any_intersects(mark, DEFAULT_EDGE_PADDING); }
    let e = DEFAULT_EDGE_PADDING;
    regions.regions.iter().any(|region| {
        let [l,b,r,t] = region.bbox;
        Rect::from_points(l-e,b-e,r+e,t+e).intersects(mark)
    })
}

fn rect([left, bottom, right, top]: [f64; 4], margin: f64) -> Rect {
    Rect::from_points(
        (left - margin) as f32,
        (bottom - margin) as f32,
        (right + margin) as f32,
        (top + margin) as f32,
    )
}

fn include(bounds: &mut Option<[f64; 4]>, [x, y]: [f64; 2]) -> Result<(), PdfError> {
    if !valid_coordinate(x) || !valid_coordinate(y) {
        return Err(PdfError::Invalid("Unverifiable PDF redaction bounds"));
    }
    let [left, bottom, right, top] = bounds.get_or_insert([x, y, x, y]);
    *left = left.min(x);
    *bottom = bottom.min(y);
    *right = right.max(x);
    *top = top.max(y);
    Ok(())
}

#[derive(Clone)]
struct Graphics {
    ctm: Transform,
    font: Option<Vec<u8>>,
    size: f64,
    char_space: f64,
    word_space: f64,
    scale: f64,
    leading: f64,
    rise: f64,
    line_width: f64,
    miter_limit: f64,
}

impl Default for Graphics {
    fn default() -> Self {
        Self {
            ctm: Transform::IDENTITY,
            font: None,
            size: 0.0,
            char_space: 0.0,
            word_space: 0.0,
            scale: 1.0,
            leading: 0.0,
            rise: 0.0,
            line_width: 1.0,
            miter_limit: 10.0,
        }
    }
}

#[derive(Clone, Copy)]
struct TextPosition {
    text: Transform,
    line: Transform,
}

impl TextPosition {
    fn from_line(line: Transform) -> Self {
        Self { text: line, line }
    }
}

#[derive(Clone)]
struct StandardFont {
    widths: [f64; 128],
    ambiguous_quotes: bool,
}

impl StandardFont {
    fn load(
        document: &Document,
        fonts: Option<&Dictionary>,
        name: &[u8],
        font_document: &PdfDocument,
    ) -> Result<Self, PdfError> {
        const UNSUPPORTED: PdfError =
            PdfError::Invalid("PDF redaction requires a verified single-byte standard font");
        let font = fonts.ok_or(UNSUPPORTED)?.get(name)?;
        let font = resolved_dictionary(document, font)?;
        let base = font.get(b"BaseFont")?.as_name()?;
        if font.get(b"Type")?.as_name()? != b"Font"
            || font.get(b"Subtype")?.as_name()? != b"Type1"
            || !matches!(
                base,
                b"Courier"
                    | b"Courier-Bold"
                    | b"Courier-Oblique"
                    | b"Courier-BoldOblique"
                    | b"Helvetica"
                    | b"Helvetica-Bold"
                    | b"Helvetica-Oblique"
                    | b"Helvetica-BoldOblique"
                    | b"Times-Roman"
                    | b"Times-Bold"
                    | b"Times-Italic"
                    | b"Times-BoldItalic"
            )
            || font.iter().any(|(key, _)| {
                !matches!(
                    key.as_slice(),
                    b"Type" | b"Subtype" | b"BaseFont" | b"Name" | b"Encoding"
                )
            })
        {
            return Err(UNSUPPORTED);
        }
        let encoding = font
            .get(b"Encoding")
            .map_or(Ok(b"StandardEncoding".as_slice()), Object::as_name)?;
        if !matches!(encoding, b"StandardEncoding" | b"WinAnsiEncoding") {
            return Err(UNSUPPORTED);
        }
        let name = str::from_utf8(base).map_err(|_| UNSUPPORTED)?;
        let encoding_name = str::from_utf8(encoding).map_err(|_| UNSUPPORTED)?;
        let render_font = RenderObject::Dictionary(HashMap::from([
            ("Type".into(), RenderObject::Name("Font".into())),
            ("Subtype".into(), RenderObject::Name("Type1".into())),
            ("BaseFont".into(), RenderObject::Name(name.into())),
            ("Encoding".into(), RenderObject::Name(encoding_name.into())),
        ]));
        let info = FontInfo::from_dict(&render_font, font_document).map_err(PdfError::Render)?;
        let widths =
            std::array::from_fn(|code| f64::from(info.get_glyph_width(code as u16)) / 1000.0);
        Ok(Self {
            widths,
            ambiguous_quotes: !base.starts_with(b"Courier"),
        })
    }

    fn width(&self, code: u8) -> Result<f64, PdfError> {
        if !(32..=126).contains(&code) || self.ambiguous_quotes && matches!(code, 39 | 96) {
            return Err(PdfError::Invalid(
                "PDF redaction cannot verify the text encoding",
            ));
        }
        let width = self.widths[usize::from(code)];
        if !(0.0..=2.0).contains(&width) {
            return Err(PdfError::Invalid(
                "PDF redaction cannot verify a glyph width",
            ));
        }
        Ok(width)
    }
}

fn values<const N: usize>(operands: &[Object]) -> Result<[f64; N], PdfError> {
    if operands.len() != N {
        return Err(PdfError::Invalid("Invalid PDF redaction operator operands"));
    }
    let mut numbers = [0.0; N];
    for (value, object) in numbers.iter_mut().zip(operands) {
        *value = number(object)?;
    }
    Ok(numbers)
}

fn number(object: &Object) -> Result<f64, PdfError> {
    let value = object.as_float_f64()?;
    if !valid_coordinate(value) {
        return Err(PdfError::Invalid(
            "PDF redaction operand is outside the coordinate range",
        ));
    }
    Ok(value)
}

#[derive(Default)]
struct Path {
    operations: Vec<Operation>,
    bounds: Option<[f64; 4]>,
    clipping: bool,
}

impl Path {
    fn add(&mut self, operation: Operation, ctm: Transform) -> Result<(), PdfError> {
        const INVALID_PATH: PdfError = PdfError::Invalid("Invalid PDF redaction path");
        if self.clipping {
            return Err(INVALID_PATH);
        }
        let operands = &operation.operands;
        match operation.operator.as_str() {
            "re" => {
                let [x, y, width, height] = values(operands)?;
                for point in [
                    [x, y],
                    [x, y + height],
                    [x + width, y],
                    [x + width, y + height],
                ] {
                    include(&mut self.bounds, ctm.point(point[0], point[1]))?;
                }
            }
            "m" | "l" | "c" | "v" | "y" => {
                let expected = match operation.operator.as_str() {
                    "c" => 6,
                    "v" | "y" => 4,
                    _ => 2,
                };
                if operands.len() != expected
                    || (self.bounds.is_none() && operation.operator != "m")
                {
                    return Err(INVALID_PATH);
                }
                let (points, _) = operands.as_chunks::<2>();
                for [x, y] in points {
                    include(&mut self.bounds, ctm.point(number(x)?, number(y)?))?;
                }
            }
            "h" | "W" | "W*" => {
                if self.bounds.is_none() || !operands.is_empty() {
                    return Err(INVALID_PATH);
                }
                self.clipping = operation.operator != "h";
            }
            _ => return Err(INVALID_PATH),
        }
        self.operations.push(operation);
        Ok(())
    }

    fn finish(
        self,
        operator: &str,
        graphics: &Graphics,
        regions: &RegionSet,
        crop: bool,
    ) -> Result<Vec<Operation>, PdfError> {
        let Some(bounds) = self.bounds else {
            return Ok(Vec::new());
        };
        let stroked = matches!(operator, "S" | "s" | "B" | "B*" | "b" | "b*");
        let margin = if stroked {
            let [a, b, c, d, _, _] = graphics.ctm.0;
            0.5 + (a.abs() + c.abs()).max(b.abs() + d.abs())
                * graphics.line_width
                * graphics.miter_limit.max(2.0)
        } else {
            0.125
        };
        let candidate = rect(bounds, margin);
        if !overlaps(regions, &candidate, crop) {
            return Ok(self.operations);
        }
        if operator == "n" {
            // Rectangular clipping retains only its geometry. A complex
            // overlapping clip may itself encode an outline of hidden content.
            if self.clipping && !(self.operations.len() == 2 && self.operations[0].operator == "re")
            {
                return Err(PdfError::Invalid(
                    "PDF redaction intersects a complex clipping path",
                ));
            }
            return Ok(if self.clipping {
                self.operations
            } else {
                Vec::new()
            });
        }
        if !self.clipping
            && regions.regions.iter().any(|region| {
                let [left, bottom, right, top] = region.bbox;
                candidate.x >= left
                    && candidate.y >= bottom
                    && candidate.right() <= right
                    && candidate.top() <= top
            })
        {
            return Ok(Vec::new());
        }
        if !stroked
            && !self.clipping
            && self
                .operations
                .iter()
                .all(|command| command.operator == "re")
            && let Some(inverse) = path_inverse(graphics.ctm)
        {
            let mut rectangles = Vec::new();
            if self.operations.len() > MAX_RECTANGLE_FRAGMENTS {
                return Err(PdfError::Limit);
            }
            for rectangle in &self.operations {
                let [x, y, w, h] = values(&rectangle.operands)?;
                let bounds = page_boxes::enclosing([x, y], [x + w, y + h]);
                if rectangles.iter().any(|other| areas_overlap(bounds, *other)) {
                    return Err(PdfError::Invalid(
                        "PDF redaction intersects overlapping subpaths",
                    ));
                }
                rectangles.push(bounds);
            }
            let mut commands = Vec::new();
            for rectangle in rectangles {
                let [a,b,c,d,_,_] = graphics.ctm.0;
                if (b == 0. && c == 0.) || (a == 0. && d == 0.) {
                    commands.extend(subtract_regions(rectangle, inverse, regions)?);
                } else {
                    let cuts = regions.regions.iter().map(|region| region.bbox.map(f64::from));
                    commands.extend(affine_fragments(rectangle, graphics.ctm, inverse, cuts)?);
                }
                if commands.len() > MAX_RECTANGLE_FRAGMENTS {
                    return Err(PdfError::Limit);
                }
            }
            return Ok(commands);
        }
        Err(PdfError::Invalid(
            "PDF redaction intersects a partially covered vector path",
        ))
    }
}

fn areas_overlap(left: [f64; 4], right: [f64; 4]) -> bool {
    left[0].max(right[0]) < left[2].min(right[2]) && left[1].max(right[1]) < left[3].min(right[3])
}

fn path_inverse(transform: Transform) -> Option<Transform> {
    let [a, b, c, d, e, f] = transform.0;
    let det = a * d - b * c;
    let scale = a.abs().max(b.abs()).max(c.abs()).max(d.abs());
    if !det.is_finite() || det.abs() < 1e-12 * (scale * scale).max(1.) {
        return None;
    }
    Some(Transform([
        d / det,
        -b / det,
        -c / det,
        a / det,
        (c * f - d * e) / det,
        (b * e - a * f) / det,
    ]))
}

// Partition the convex subject at each side of the removal box. Only the
// inside remainder goes to the next side. Discard the final intersection.
fn affine_fragments(
    [l,b,r,t]: [f64;4],
    matrix: Transform,
    inverse: Transform,
    cuts: impl Iterator<Item = [f64;4]>,
) -> Result<Vec<Operation>, PdfError> {
    let corners = [[l,b],[r,b],[r,t],[l,t]].map(|[x,y]| matrix.point(x,y));
    let mut polygons = vec![corners.to_vec()];
    for [left,bottom,right,top] in cuts {
        let mut pieces = Vec::new();
        for mut polygon in polygons {
            for (axis, edge, sign) in [(0,left,1.),(0,right,-1.),(1,bottom,1.),(1,top,-1.)] {
                let Some(mut previous) = polygon.last().copied() else { break };
                let mut inside = Vec::new();
                let mut outside = Vec::new();
                for current in polygon {
                    let before = sign * (previous[axis] - edge);
                    let after = sign * (current[axis] - edge);
                    if before * after < 0. {
                        let other = 1 - axis;
                        let mut hit = [edge;2];
                        hit[other] = previous[other] + (current[other] - previous[other]) * before / (before - after);
                        inside.push(hit);
                        outside.push(hit);
                    }
                    if after >= 0. { inside.push(current); }
                    if after <= 0. { outside.push(current); }
                    previous = current;
                }
                if outside.len() >= 3 {
                    pieces.push(outside);
                    if pieces.len() > MAX_RECTANGLE_FRAGMENTS / 4 { return Err(PdfError::Limit); }
                }
                polygon = inside;
                if polygon.len() < 3 { break; }
            }
        }
        polygons = pieces;
    }
    let mut result = Vec::new();
    for polygon in polygons {
        for (index, [x,y]) in polygon.into_iter().enumerate() {
            let [u,v] = inverse.point(x,y);
            let [px,py] = matrix.point(u,v);
            if !valid_coordinate(u) || !valid_coordinate(v) || (px-x).abs().max((py-y).abs()) > 1e-7 {
                return Err(PdfError::Invalid("Unstable PDF redaction path transform"));
            }
            result.push(Operation::new(if index == 0 { "m" } else { "l" }, vec![Object::Real(u),Object::Real(v)]));
        }
        result.push(Operation::new("h", vec![]));
        if result.len() > MAX_RECTANGLE_FRAGMENTS { return Err(PdfError::Limit); }
    }
    Ok(result)
}

fn subtract_regions(
    rectangle: [f64; 4],
    inverse: Transform,
    regions: &RegionSet,
) -> Result<Vec<Operation>, PdfError> {
    let cuts = regions.regions.iter().map(|region| {
        let [x, y, right, top] = region.bbox.map(f64::from);
        page_boxes::enclosing(inverse.point(x, y), inverse.point(right, top))
    });
    let fragments = rectangle_fragments(rectangle, cuts, MAX_RECTANGLE_FRAGMENTS)?;
    Ok(fragments
        .into_iter()
        .map(|[left, bottom, right, top]| {
            Operation::new(
                "re",
                [left, bottom, right - left, top - bottom]
                    .map(Object::Real)
                    .into(),
            )
        })
        .collect())
}

/// Independent of axis orientation. The editable layer supplies its own
/// normalized coordinates and tighter page object limit.
pub(super) fn fully_covered(bounds: [f64; 4], areas: &[[f64; 4]]) -> bool {
    let [left, bottom, right, top] = bounds;
    if areas.iter().any(|&[l, b, r, t]| l <= left && b <= bottom && right <= r && top <= t) {
        return true;
    }
    if areas.len() < 2 || left >= right || bottom >= top {
        return false;
    }
    let hits = areas.iter().copied().filter(|&[l, b, r, t]| {
        l < right && b < top && left < r && bottom < t
    });
    rectangle_fragments(bounds, hits, MAX_REGIONS).is_ok_and(|pieces| pieces.is_empty())
}

pub(crate) fn rectangle_fragments(
    rectangle: [f64; 4],
    cuts: impl Iterator<Item = [f64; 4]>,
    limit: usize,
) -> Result<Vec<[f64; 4]>, PdfError> {
    let mut fragments = vec![rectangle];
    for [redact_x, redact_y, redact_right, redact_top] in cuts {
        let mut kept = Vec::new();
        for [left, bottom, right, top] in fragments {
            let cut_left = left.max(redact_x);
            let cut_bottom = bottom.max(redact_y);
            let cut_right = right.min(redact_right);
            let cut_top = top.min(redact_top);
            if cut_left >= cut_right || cut_bottom >= cut_top {
                kept.push([left, bottom, right, top]);
                continue;
            }
            let pieces = [
                [left, bottom, cut_left, top],
                [cut_right, bottom, right, top],
                [cut_left, bottom, cut_right, cut_bottom],
                [cut_left, cut_top, cut_right, top],
            ];
            for [x0, y0, x1, y1] in pieces {
                if x1 > x0 && y1 > y0 {
                    kept.push([x0, y0, x1, y1]);
                }
            }
            if kept.len() > limit {
                return Err(PdfError::Limit);
            }
        }
        if kept.len() > limit {
            return Err(PdfError::Limit);
        }
        fragments = kept;
        if fragments.is_empty() {
            break;
        }
    }
    Ok(fragments)
}

struct PageRewrite<'regions> {
    regions: &'regions RegionSet,
    crop: bool,
    area_regions: RegionSet,
    text_regions: Vec<(RedactionRegion, bool)>,
    graphics: Graphics,
    graphics_stack: Vec<Graphics>,
    text: Option<TextPosition>,
    fonts: BTreeMap<Vec<u8>, StandardFont>,
    inherited_font: Option<StandardFont>,
    path: Path,
    output: Vec<u8>,
    output_limit: usize,
    total_limit: usize,
    resource_bytes: usize,
    marked_content: usize,
    removed_objects: BTreeMap<Vec<u8>, ObjectId>,
    retained_objects: BTreeSet<Vec<u8>>,
    rewritten_objects: BTreeMap<Vec<u8>, RewrittenXObject>,
}

impl<'regions> PageRewrite<'regions> {
    fn new(
        regions: &'regions RegionSet,
        crop: bool,
        area_regions: RegionSet,
        text_regions: Vec<(RedactionRegion, bool)>,
        output_limit: usize,
        total_limit: usize,
    ) -> Self {
        Self {
            regions,
            crop,
            area_regions,
            text_regions,
            graphics: Graphics::default(),
            graphics_stack: Vec::new(),
            text: None,
            fonts: BTreeMap::new(),
            inherited_font: None,
            path: Path::default(),
            output: b"q\n".to_vec(),
            output_limit,
            total_limit,
            resource_bytes: 0,
            marked_content: 0,
            removed_objects: BTreeMap::new(),
            retained_objects: BTreeSet::new(),
            rewritten_objects: BTreeMap::new(),
        }
    }

    fn add_operations(
        &mut self,
        operations: Vec<Operation>,
        fonts: Option<&Dictionary>,
        xobjects: Option<&Dictionary>,
        resources: Option<&Dictionary>,
        context: &mut RewriteContext<'_>,
    ) -> Result<(), PdfError> {
        context.operators_left = context
            .operators_left
            .checked_sub(operations.len())
            .ok_or(PdfError::Limit)?;
        for operation in operations {
            let name = operation.operator.as_str();
            if matches!(name, "m" | "l" | "c" | "v" | "y" | "re" | "h" | "W" | "W*") {
                if self.text.is_some() {
                    return Err(PdfError::Invalid(
                        "PDF redaction cannot verify a path inside text",
                    ));
                }
                self.path.add(operation, self.graphics.ctm)?;
                continue;
            }
            if matches!(
                name,
                "f" | "F" | "f*" | "S" | "s" | "B" | "B*" | "b" | "b*" | "n"
            ) {
                values::<0>(&operation.operands)?;
                if self.text.is_some() {
                    return Err(PdfError::Invalid(
                        "PDF redaction cannot verify a path inside text",
                    ));
                }
                let path = std::mem::take(&mut self.path);
                let commands = path.finish(name, &self.graphics, self.regions, self.crop)?;
                if !commands.is_empty() {
                    for command in commands {
                        self.emit(command)?;
                    }
                    self.emit(operation)?;
                }
                continue;
            }
            if self.path.bounds.is_some() {
                return Err(PdfError::Invalid(
                    "PDF redaction cannot verify interleaved path commands",
                ));
            }
            match name {
                "q" | "Q" | "cm" => self.graphics_state(&operation)?,
                "w" | "M" | "J" | "j" | "d" | "i" => self.line_state(&operation)?,
                "g" | "G" => {
                    values::<1>(&operation.operands)?;
                }
                "rg" | "RG" => {
                    values::<3>(&operation.operands)?;
                }
                "k" | "K" => {
                    values::<4>(&operation.operands)?;
                }
                "ri" => {
                    name_operand(&operation.operands)?;
                }
                "Tf" => self.select_font(
                    &operation.operands,
                    context.document,
                    fonts,
                    context.font_document,
                )?,
                "Tc" | "Tw" | "Tz" | "TL" | "Tr" | "Ts" => self.text_state(&operation)?,
                "BT" | "ET" => self.text_boundary(&operation)?,
                "Tm" | "Td" | "TD" | "T*" => {
                    self.text_position(&operation)?;
                    continue;
                }
                "Tj" | "TJ" | "'" | "\"" => {
                    self.show(&operation, &mut context.glyphs_left)?;
                    continue;
                }
                "BMC" | "EMC" | "MP" => self.marked_content(&operation)?,
                "Do" => {
                    if self.rewrite_object(&operation, xobjects, resources, context)? {
                        continue;
                    }
                }
                _ => {
                    return Err(PdfError::Invalid(
                        "PDF redaction cannot verify a page content operator",
                    ));
                }
            }
            self.emit(operation)?;
        }
        Ok(())
    }

    fn rewrite_object(
        &mut self,
        operation: &Operation,
        xobjects: Option<&Dictionary>,
        resources: Option<&Dictionary>,
        context: &mut RewriteContext<'_>,
    ) -> Result<bool, PdfError> {
        const UNSUPPORTED: PdfError =
            PdfError::Invalid("PDF redaction cannot verify a non-image XObject");
        if self.text.is_some() {
            return Err(UNSUPPORTED);
        }
        let document = context.document;
        let name = name_operand(&operation.operands)?;
        let reference = xobjects.ok_or(UNSUPPORTED)?.get(name)?;
        let object = document.dereference(reference)?.1;
        let stream = object.as_stream()?;
        let image = &stream.dict;
        if image.get_deref(b"Subtype", document)?.as_name()? == b"Form" {
            let (id, _) = referenced_object(document, reference)?;
            self.rewrite_form(name, id, stream, resources, context)?;
            return Ok(false);
        }
        if image.get_deref(b"Subtype", document)?.as_name()? != b"Image"
            || image.has(b"OPI")
            || image.has(b"Alternates")
        {
            return Err(UNSUPPORTED);
        }
        // ONLYOFFICE 17bd0351 RedactOutputDev.cpp maps regions using the current CTM.
        let mut bounds = None;
        for (x, y) in [(0.0, 0.0), (1.0, 0.0), (0.0, 1.0), (1.0, 1.0)] {
            include(&mut bounds, self.graphics.ctm.point(x, y))?;
        }
        let bounds = bounds.ok_or(UNSUPPORTED)?;
        let candidate = rect(bounds, 0.0);
        if !overlaps(self.regions, &candidate, self.crop)
        {
            self.retained_objects.insert(name.to_vec());
            return Ok(false);
        }
        redaction_images::retire_palette(document, image, context.retired)?;
        let fully_covered = !image.has(b"SMask") && !image.has(b"Mask")
            && self.area_regions.regions.iter().any(|region| {
                let [left, bottom, right, top] = region.bbox;
                candidate.x >= left
                    && candidate.y >= bottom
                    && candidate.right() <= right
                    && candidate.top() <= top
            });
        let (id, _) = referenced_object(document, reference)?;
        if fully_covered {
            context.fully_removed.insert(id);
        } else {
            let rewritten = redaction_images::rewrite_image(
                document,
                stream,
                self.graphics.ctm.0,
                self.regions,
                context.image_budget,
            )?;
            self.retain_object(name, RewrittenXObject::Image { source: id, image: rewritten })?;
        }
        self.removed_objects.insert(name.to_vec(), id);
        Ok(fully_covered)
    }

    /// Reuse the page rewrite in the Form's local coordinates. Geometry checks
    /// use the inherited CTM; output stays local and receives no page overlay.
    /// ONLYOFFICE 17bd0351 RedactOutputDev.cpp::drawForm uses the same resource
    /// replacement boundary. This version rejects unverified alternate payloads.
    fn rewrite_form(
        &mut self,
        name: &[u8],
        id: ObjectId,
        stream: &Stream,
        inherited_resources: Option<&Dictionary>,
        context: &mut RewriteContext<'_>,
    ) -> Result<(), PdfError> {
        const UNSUPPORTED: PdfError = PdfError::Invalid("Unsupported PDF redaction Form XObject");
        let document = context.document;
        let dictionary = &stream.dict;
        if dictionary.iter().any(|(key, _)| {
            !matches!(
                key.as_slice(),
                b"Type"
                    | b"Subtype"
                    | b"FormType"
                    | b"Group"
                    | b"BBox"
                    | b"Matrix"
                    | b"Resources"
                    | b"Length"
                    | b"Filter"
                    | b"DecodeParms"
                    | b"Name"
            )
        }) || dictionary.has(b"FormType")
            && dictionary.get_deref(b"FormType", document)?.as_i64()? != 1
        {
            return Err(UNSUPPORTED);
        }
        let group = dictionary.get(b"Group").ok()
            .map(|group| redaction_xobjects::transparency_group(document, group))
            .transpose()?;
        let bbox = dictionary.get_deref(b"BBox", document)?;
        let [left, bottom, right, top] = values::<4>(bbox.as_array()?)?;
        if left >= right || bottom >= top {
            return Err(UNSUPPORTED);
        }
        let matrix = if dictionary.has(b"Matrix") {
            Transform(values(
                dictionary.get_deref(b"Matrix", document)?.as_array()?,
            )?)
        } else {
            Transform::IDENTITY
        };
        let ctm = matrix.then(self.graphics.ctm)?;
        let [a, b, c, d, _, _] = ctm.0;
        if (a * d - b * c).abs() < 1e-12 {
            return Err(UNSUPPORTED);
        }
        let mut bounds = None;
        for [x, y] in [[left, bottom], [left, top], [right, bottom], [right, top]] {
            include(&mut bounds, ctm.point(x, y))?;
        }
        let candidate = rect(bounds.ok_or(UNSUPPORTED)?, 0.0);
        if !overlaps(self.regions, &candidate, self.crop)
        {
            self.retained_objects.insert(name.to_vec());
            return Ok(());
        }
        if context.active_forms.len() >= MAX_FORM_DEPTH {
            return Err(PdfError::Limit);
        }
        if !context.active_forms.insert(id) {
            return Err(PdfError::Invalid("Cyclic PDF redaction Form resources"));
        }
        context.forms_left = context.forms_left.checked_sub(1).ok_or(PdfError::Limit)?;
        let resources = if dictionary.has(b"Resources") {
            Some(dictionary.get_deref(b"Resources", document)?.as_dict()?)
        } else {
            inherited_resources
        };
        let fonts = resources
            .and_then(|resources| resources.get(b"Font").ok())
            .map(|fonts| resolved_dictionary(document, fonts))
            .transpose()?;
        let xobjects = resources
            .and_then(|resources| resources.get(b"XObject").ok())
            .map(|objects| resolved_dictionary(document, objects))
            .transpose()?;
        let body = decode_content_bytes(stream, context.input_left)?;
        context.input_left -= body.len();
        let operations = Content::decode_strict(&body)?.operations;
        let mut child = Self::new(
            self.regions,
            self.crop,
            self.area_regions.clone(),
            self.text_regions.clone(),
            self.output_limit,
            self.remaining_bytes(),
        );
        child.graphics = self.graphics.clone();
        child.graphics.ctm = ctm;
        // An inherited font belongs to the caller's scope. A later /F1 Tf in
        // this Form must resolve its own /F1 instead of reusing caller metrics.
        child.inherited_font = match &self.graphics.font {
            Some(name) => self.fonts.get(name).cloned(),
            None => self.inherited_font.clone(),
        };
        child.graphics.font = None;
        child.add_operations(operations, fonts, xobjects, resources, context)?;
        for ((_, parent_hit), (_, child_hit)) in
            self.text_regions.iter_mut().zip(&child.text_regions)
        {
            *parent_hit |= child_hit;
        }
        let resources = child
            .detach_resources(resources, xobjects, context.retired)?
            .or_else(|| resources.cloned());
        let objects = std::mem::take(&mut child.rewritten_objects);
        let mut replacement = Dictionary::new();
        replacement.set("Type", "XObject");
        replacement.set("Subtype", "Form");
        replacement.set("FormType", 1);
        if let Some(group) = group { replacement.set("Group", group); }
        replacement.set("BBox", bbox.clone());
        replacement.set("Matrix", matrix.0.map(Object::Real).to_vec());
        if let Some(resources) = resources {
            replacement.set("Resources", resources);
        }
        let stream = Stream::new(replacement, child.finish_content()?);
        self.retain_object(name, RewrittenXObject::Form { source: id, stream, objects })?;
        self.removed_objects.insert(name.to_vec(), id);
        context.active_forms.remove(&id);
        Ok(())
    }

    fn graphics_state(&mut self, operation: &Operation) -> Result<(), PdfError> {
        if self.text.is_some() {
            return Err(PdfError::Invalid(
                "PDF redaction cannot verify graphics state inside text",
            ));
        }
        match operation.operator.as_str() {
            "q" => {
                values::<0>(&operation.operands)?;
                if self.graphics_stack.len() == MAX_STACK {
                    return Err(PdfError::Limit);
                }
                self.graphics_stack.push(self.graphics.clone());
            }
            "Q" => {
                values::<0>(&operation.operands)?;
                self.graphics = self
                    .graphics_stack
                    .pop()
                    .ok_or(PdfError::Invalid("Unbalanced PDF redaction graphics state"))?;
            }
            _ => {
                let transform = Transform(values(&operation.operands)?);
                self.graphics.ctm = transform.then(self.graphics.ctm)?;
            }
        }
        Ok(())
    }

    fn line_state(&mut self, operation: &Operation) -> Result<(), PdfError> {
        const INVALID_LINE: PdfError = PdfError::Invalid("Invalid PDF redaction line state");
        let operands = &operation.operands;
        if operation.operator == "d" {
            let [dash, offset] = operands.as_slice() else {
                return Err(INVALID_LINE);
            };
            number(offset)?;
            for length in dash.as_array()? {
                if number(length)? < 0.0 {
                    return Err(INVALID_LINE);
                }
            }
            return Ok(());
        }
        let [value] = values(operands)?;
        match operation.operator.as_str() {
            "w" if value >= 0.0 => self.graphics.line_width = value,
            "M" if value >= 1.0 => self.graphics.miter_limit = value,
            "J" | "j" if matches!(value, 0.0 | 1.0 | 2.0) => {}
            "i" if (0.0..=100.0).contains(&value) => {}
            _ => return Err(INVALID_LINE),
        }
        Ok(())
    }

    fn marked_content(&mut self, operation: &Operation) -> Result<(), PdfError> {
        if operation.operator == "EMC" {
            values::<0>(&operation.operands)?;
            self.marked_content = self
                .marked_content
                .checked_sub(1)
                .ok_or(PdfError::Invalid("Unbalanced PDF redaction marked content"))?;
        } else {
            if !matches!(name_operand(&operation.operands)?, b"Artifact" | b"Span") {
                return Err(PdfError::Invalid(
                    "PDF redaction cannot verify marked content",
                ));
            }
            if operation.operator == "BMC" {
                self.marked_content += 1;
                if self.marked_content > MAX_STACK {
                    return Err(PdfError::Limit);
                }
            }
        }
        Ok(())
    }

    fn select_font(
        &mut self,
        operands: &[Object],
        document: &Document,
        fonts: Option<&Dictionary>,
        font_document: &PdfDocument,
    ) -> Result<(), PdfError> {
        let [font, size] = operands else {
            return Err(PdfError::Invalid("Invalid PDF redaction font operands"));
        };
        let name = font.as_name()?;
        let size = number(size)?;
        if size == 0.0 || name.len() > 128 {
            return Err(PdfError::Invalid("Invalid PDF redaction font"));
        }
        if !self.fonts.contains_key(name) {
            if self.fonts.len() == MAX_PAGE_FONTS {
                return Err(PdfError::Limit);
            }
            let metrics = StandardFont::load(document, fonts, name, font_document)?;
            self.fonts.insert(name.to_vec(), metrics);
        }
        self.graphics.font = Some(name.to_vec());
        self.graphics.size = size;
        Ok(())
    }

    fn text_state(&mut self, operation: &Operation) -> Result<(), PdfError> {
        let [value] = values(&operation.operands)?;
        match operation.operator.as_str() {
            "Tc" => self.graphics.char_space = value,
            "Tw" => self.graphics.word_space = value,
            "Tz" if value != 0.0 => self.graphics.scale = value / 100.0,
            "TL" => self.graphics.leading = value,
            "Ts" => self.graphics.rise = value,
            "Tr" if matches!(value, 0.0 | 3.0) => {}
            _ => {
                return Err(PdfError::Invalid(
                    "PDF redaction cannot verify this text state",
                ));
            }
        }
        Ok(())
    }

    fn text_boundary(&mut self, operation: &Operation) -> Result<(), PdfError> {
        values::<0>(&operation.operands)?;
        match operation.operator.as_str() {
            "BT" if self.text.is_none() => {
                self.text = Some(TextPosition::from_line(Transform::IDENTITY));
            }
            "ET" if self.text.is_some() => self.text = None,
            _ => return Err(PdfError::Invalid("Unbalanced PDF redaction text object")),
        }
        Ok(())
    }

    fn text_position(&mut self, operation: &Operation) -> Result<(), PdfError> {
        let position = self
            .text
            .ok_or(PdfError::Invalid("PDF positioning outside a text object"))?;
        let line = match operation.operator.as_str() {
            "Tm" => Transform(values(&operation.operands)?),
            "Td" | "TD" => {
                let [x, y] = values(&operation.operands)?;
                if operation.operator == "TD" {
                    self.graphics.leading = -y;
                    // TD changes the persistent leading as well as the line position.
                    self.emit(Operation::new("TL", vec![Object::Real(-y)]))?;
                }
                position.line.translated(x, y)?
            }
            _ => {
                values::<0>(&operation.operands)?;
                position.line.translated(0.0, -self.graphics.leading)?
            }
        };
        self.text = Some(TextPosition::from_line(line));
        Ok(())
    }

    fn show(&mut self, operation: &Operation, glyphs_left: &mut usize) -> Result<(), PdfError> {
        const INVALID_TEXT: PdfError = PdfError::Invalid("Invalid PDF redaction text operator");
        let mut position = self.text.ok_or(INVALID_TEXT)?;
        match (operation.operator.as_str(), operation.operands.as_slice()) {
            ("Tj", [string]) => {
                self.show_string(string.as_str()?, &mut position.text, glyphs_left)?
            }
            ("TJ", [array]) => {
                for element in array.as_array()? {
                    if let Object::String(bytes, _) = element {
                        self.show_string(bytes, &mut position.text, glyphs_left)?;
                    } else {
                        let dx =
                            -number(element)? / 1000.0 * self.graphics.size * self.graphics.scale;
                        position.text = position.text.translated(dx, 0.0)?;
                    }
                }
            }
            ("'", [string]) => {
                position =
                    TextPosition::from_line(position.line.translated(0.0, -self.graphics.leading)?);
                self.show_string(string.as_str()?, &mut position.text, glyphs_left)?;
            }
            ("\"", [word_space, char_space, string]) => {
                self.graphics.word_space = number(word_space)?;
                self.graphics.char_space = number(char_space)?;
                self.emit(Operation::new("Tw", vec![word_space.clone()]))?;
                self.emit(Operation::new("Tc", vec![char_space.clone()]))?;
                position =
                    TextPosition::from_line(position.line.translated(0.0, -self.graphics.leading)?);
                self.show_string(string.as_str()?, &mut position.text, glyphs_left)?;
            }
            _ => return Err(INVALID_TEXT),
        }
        self.text = Some(position);
        Ok(())
    }

    fn show_string(
        &mut self,
        text: &[u8],
        position: &mut Transform,
        glyphs_left: &mut usize,
    ) -> Result<(), PdfError> {
        if text.is_empty() {
            return Ok(());
        }
        *glyphs_left = glyphs_left.checked_sub(text.len()).ok_or(PdfError::Limit)?;
        if text.len() > MAX_SHOW_BYTES {
            return Err(PdfError::Limit);
        }
        let font = match &self.graphics.font {
            Some(name) => self.fonts.get(name),
            None => self.inherited_font.as_ref(),
        }
        .ok_or(PdfError::Invalid("Missing verified PDF redaction font"))?;
        let mut runs: Vec<(Transform, Vec<u8>)> = Vec::new();
        let mut current = None;
        let size = self.graphics.size;
        let scale = self.graphics.scale;
        let render = Transform([size * scale, 0.0, 0.0, size, 0.0, self.graphics.rise]);
        for &code in text {
            let width = font.width(code)?;
            let transform = render.then(*position)?.then(self.graphics.ctm)?;
            let word_space = if code == 32 {
                self.graphics.word_space
            } else {
                0.0
            };
            let advance = (width * size + self.graphics.char_space + word_space) * scale;
            let mut remove = false;
            if !self.area_regions.is_empty() {
                let mut bounds = None;
                let [left, right] = [-0.35, width + 0.5];
                // Account for possible ink overhang on area marks.
                for [x, y] in [[left, -0.4], [left, 1.25], [right, -0.4], [right, 1.25]] {
                    include(&mut bounds, transform.point(x, y))?;
                }
                let bounds = bounds.ok_or(PdfError::Invalid("Missing PDF glyph bounds"))?;
                remove = overlaps(&self.area_regions, &rect(bounds, 0.125), self.crop);
            }
            if !self.text_regions.is_empty() {
                // RedactOutputDev::drawChar tests the midpoint of the glyph's advance.
                let [x, y] = position
                    .then(self.graphics.ctm)?
                    .point(advance / 2.0, self.graphics.rise);
                if ![x, y].into_iter().all(valid_coordinate) {
                    return Err(PdfError::Invalid("Invalid PDF glyph position"));
                }
                let center = Point::new(x as f32, y as f32);
                for (region, hit) in &mut self.text_regions {
                    if region.rect().contains_point(&center) {
                        *hit = true;
                        remove = true;
                    }
                }
            }
            if remove {
                if let Some(run) = current.take() {
                    runs.push(run);
                }
            } else {
                current
                    .get_or_insert_with(|| (*position, Vec::new()))
                    .1
                    .push(code);
            }
            *position = position.translated(advance, 0.0)?;
        }
        for (position, bytes) in runs.into_iter().chain(current) {
            let anchor = position.0.map(Object::Real);
            self.emit(Operation::new("Tm", anchor.into()))?;
            self.emit(Operation::new(
                "Tj",
                vec![Object::String(bytes, StringFormat::Hexadecimal)],
            ))?;
        }
        Ok(())
    }

    fn emit(&mut self, operation: Operation) -> Result<(), PdfError> {
        let content = Content {
            operations: [operation],
        };
        self.append(&content.encode()?)?;
        self.append(b"\n")
    }

    fn remaining_bytes(&self) -> usize {
        self.total_limit
            .saturating_sub(self.resource_bytes)
            .saturating_sub(self.output.len())
    }

    /// Sibling Forms and images share the page's remaining output budget.
    /// Child rewrites receive only the budget still available at their call site.
    fn retain_object(&mut self, name: &[u8], object: RewrittenXObject) -> Result<(), PdfError> {
        if let Some(previous) = self.rewritten_objects.get(name) {
            // Re-evaluate every placement using its own inherited graphics state.
            // Equal replacements share one binding and retain each Do operation.
            if previous != &object {
                return Err(PdfError::Invalid("Inconsistent PDF redaction of a repeated XObject"));
            }
            return Ok(());
        }
        let bytes = object.encoded_bytes();
        if bytes > self.remaining_bytes() {
            return Err(PdfError::Limit);
        }
        self.resource_bytes += bytes;
        self.rewritten_objects.insert(name.to_vec(), object);
        Ok(())
    }

    fn append(&mut self, bytes: &[u8]) -> Result<(), PdfError> {
        let needed = self.output.len().saturating_add(bytes.len());
        if needed > self.output_limit || bytes.len() > self.remaining_bytes() {
            return Err(PdfError::Limit);
        }
        let capacity = self.output.capacity();
        if needed > capacity {
            let capacity = needed
                .max(capacity.saturating_mul(2))
                .min(self.output_limit)
                .min(self.total_limit.saturating_sub(self.resource_bytes));
            self.output
                .try_reserve_exact(capacity - self.output.len())
                .map_err(|_| PdfError::Limit)?;
        }
        self.output.extend_from_slice(bytes);
        Ok(())
    }

    fn complete_content(&mut self) -> Result<(), PdfError> {
        if self.text.is_some()
            || !self.graphics_stack.is_empty()
            || self.path.bounds.is_some()
            || self.marked_content != 0
        {
            return Err(PdfError::Invalid("Unbalanced PDF redaction page content"));
        }
        // Restore the entry CTM, clip and color state before drawing the fills.
        self.append(b"Q\n")
    }

    fn finish_content(mut self) -> Result<Vec<u8>, PdfError> {
        self.complete_content()?;
        Ok(self.output)
    }

    fn finish(mut self) -> Result<Vec<u8>, PdfError> {
        if self.text_regions.iter().any(|(_, hit)| !hit) {
            return Err(PdfError::Invalid(
                "PDF redaction text selection does not match the page",
            ));
        }
        self.complete_content()?;
        let options = RedactionOptions::default();
        let regions = self.regions;
        for region in &regions.regions {
            self.append(&overlay::region_overlay_ops(region, &options))?;
        }
        Ok(self.output)
    }
}

fn name_operand(operands: &[Object]) -> Result<&[u8], PdfError> {
    let [value] = operands else {
        return Err(PdfError::Invalid("Invalid PDF redaction name operand"));
    };
    Ok(value.as_name()?)
}

#[cfg(test)]
mod tests {
    use lopdf::content::Content;
    use lopdf::{Dictionary, Document, IncrementalDocument, Object, ObjectId, Stream, dictionary};

    use super::{PdfRedactionPage, PdfRedactionRect, redact_pdf};
    use crate::document::page_tree::PdfError;

    const WORKING_BYTES: usize = 16 * 1024 * 1024;
    const OUTPUT_BYTES: usize = 256 * 1024;

    struct Fixture {
        document: Document,
        first: ObjectId,
        second: ObjectId,
        first_content: ObjectId,
        second_content: ObjectId,
    }

    fn fixture(first_body: &[u8]) -> Fixture {
        let mut document = Document::with_version("1.7");
        let pages = document.new_object_id();
        let font = document.add_object(dictionary! {
            "Type" => "Font",
            "Subtype" => "Type1",
            "BaseFont" => "Courier",
            "Encoding" => "WinAnsiEncoding",
        });
        let first_content =
            document.add_object(Stream::new(Dictionary::new(), first_body.to_vec()));
        let second_content = document.add_object(Stream::new(
            Dictionary::new(),
            b"q BT /F1 10 Tf 50 200 Td (OTHER-PAGE) Tj ET Q".to_vec(),
        ));
        let first = document.add_object(dictionary! {
            "Type" => "Page",
            "Parent" => pages,
            "CropBox" => vec![50.into(), 20.into(), 350.into(), 260.into()],
            "Rotate" => 90,
            "Contents" => first_content,
        });
        let second = document.add_object(dictionary! {
            "Type" => "Page",
            "Parent" => pages,
            "Contents" => second_content,
            "PrivateLayout" => dictionary! { "Version" => 2 },
        });
        document.objects.insert(
            pages,
            dictionary! {
                "Type" => "Pages",
                "Kids" => vec![Object::Reference(first), Object::Reference(second)],
                "Count" => 2,
                "MediaBox" => vec![0.into(), 0.into(), 400.into(), 300.into()],
                "Resources" => dictionary! { "Font" => dictionary! { "F1" => font } },
            }
            .into(),
        );
        let catalog = document.add_object(dictionary! { "Type" => "Catalog", "Pages" => pages });
        document.trailer.set("Root", catalog);
        Fixture {
            document,
            first,
            second,
            first_content,
            second_content,
        }
    }

    fn serialize(document: &mut Document) -> Vec<u8> {
        let mut data = Vec::new();
        document.save_to(&mut data).expect("write the fixture PDF");
        data
    }

    #[test]
    fn native_crop_rotates_and_inverts_raw_mask_without_retaining_shared_alpha() {
        use crate::security::sanitize::{self, PdfSanitizeOptions};
        // Image x decreases along page y, image y increases along page x.
        // Clip the upper source row to its middle two samples.
        let mut input = fixture(b"q 101 101 1 2 re W n 0 -4 2 0 100 104 cm /Im Do Q");
        let gray = |data| Stream::new(dictionary! {
            "Type" => "XObject", "Subtype" => "Image", "ColorSpace" => "DeviceGray",
            "Width" => 4, "Height" => 2, "BitsPerComponent" => 8,
        }, data);
        let doc = &mut input.document;
        let alpha = doc.add_object(gray(vec![13, 25, 37, 49, 51, 63, 75, 87]));
        let mut source = gray(vec![91, 82, 73, 64, 55, 46, 37, 28]);
        source.dict.set("SMask", alpha);
        let image = doc.add_object(source);
        doc.get_dictionary_mut(input.first).unwrap().set("Resources",
            dictionary! {"XObject" => dictionary! {"Im" => image}});
        let clean = |doc: &mut Document, limit| sanitize::sanitize_pdf(&serialize(doc), PdfSanitizeOptions {
            native_cropped_image_pixels: true, ..Default::default()
        }, WORKING_BYTES, limit);
        assert!(clean(doc, 8).is_err());
        let result = Document::load_mem(&clean(doc, OUTPUT_BYTES).unwrap()).unwrap();
        assert!(!result.objects.contains_key(&image) && !result.objects.contains_key(&alpha));
        let samples = result.get_dictionary(input.first).unwrap().get(b"Resources").unwrap().as_dict().unwrap()
            .get(b"XObject").unwrap().as_dict().unwrap().get_deref(b"Im", &result).unwrap().as_stream().unwrap();
        let mask = samples.dict.get_deref(b"SMask", &result).unwrap().as_stream().unwrap();
        assert_eq!(samples.get_plain_content_with_limit(16).unwrap(), [0, 82, 73, 0, 0, 0, 0, 0]);
        assert_eq!(mask.get_plain_content_with_limit(16).unwrap(), [0, 25, 37, 0, 0, 0, 0, 0]);
        let mut shared = doc.clone();
        shared.get_dictionary_mut(input.second).unwrap().set("Other", alpha);
        assert!(clean(&mut shared, OUTPUT_BYTES).is_err());
        // Set /Length too, otherwise the newline before endstream is an eighth sample.
        doc.get_object_mut(alpha).unwrap().as_stream_mut().unwrap()
            .set_content(vec![13, 25, 37, 49, 51, 63, 75]);
        assert!(clean(doc, OUTPUT_BYTES).is_err());
    }

    #[test]
    fn native_crop_preserves_fractional_samples_and_refuses_other_uses() {
        use crate::security::sanitize::{self, PdfSanitizeOptions};
        let body = b"q 101 101 2 1 re W* n 101 101 1.25 1 re W n 4 0 0 2 100 100 cm /Im Do Q";
        let mut input = fixture(body);
        let image = input.document.add_object(Stream::new(dictionary! {
            "Type" => "XObject", "Subtype" => "Image", "ColorSpace" => "DeviceGray",
            "Width" => 4, "Height" => 2, "BitsPerComponent" => 8,
        }, vec![1,2,3,4,5,6,7,8]));
        input.document.get_dictionary_mut(input.first).unwrap().set("Resources",
            dictionary! {"XObject" => dictionary! {"Im" => image}});
        let clean = |doc: &mut Document| sanitize::sanitize_pdf(&serialize(doc), PdfSanitizeOptions {
            native_cropped_image_pixels: true, ..Default::default()
        }, WORKING_BYTES, OUTPUT_BYTES);
        let result = Document::load_mem(&clean(&mut input.document).unwrap()).unwrap();
        assert!(!result.objects.contains_key(&image));
        let samples = result.get_dictionary(input.first).unwrap().get(b"Resources").unwrap().as_dict().unwrap()
            .get(b"XObject").unwrap().as_dict().unwrap().get_deref(b"Im", &result).unwrap().as_stream().unwrap();
        assert_eq!(samples.get_plain_content_with_limit(16).unwrap(), [0,2,3,0,0,0,0,0]);
        assert!(!samples.dict.has(b"OfficeViewerImage"));
        assert_eq!(result.get_object(input.first_content).unwrap().as_stream().unwrap().get_plain_content_with_limit(1024).unwrap(), body);
        let mut aliased = input.document.clone();
        aliased.get_dictionary_mut(input.second).unwrap().set("Other",image);
        assert!(clean(&mut aliased).is_err());
        // Different clip windows may round to the same samples. Check the
        // source identity and the original bounds, not just replacement bytes.
        let mut conflicting = input.document.clone();
        conflicting.get_dictionary_mut(input.first).unwrap().set(
            "Resources",
            dictionary! {"XObject" => dictionary! {"Im" => image, "Alias" => image}},
        );
        let mut draws = body.to_vec();
        draws.extend_from_slice(b" q 101 101 1.5 1 re W n 4 0 0 2 100 100 cm /Alias Do Q");
        conflicting
            .get_object_mut(input.first_content)
            .unwrap()
            .as_stream_mut()
            .unwrap()
            .set_plain_content(draws);
        assert!(clean(&mut conflicting).is_err());
        let mut skew = input.document.clone();
        skew.get_object_mut(input.first_content)
            .expect("page content")
            .as_stream_mut()
            .expect("stream")
            .set_plain_content(b"q 0 0 1 1 re W n 2 1 0 2 0 0 cm /Im Do Q".to_vec());
        let result =
            Document::load_mem(&clean(&mut skew).expect("clean skewed image")).expect("reopen");
        let samples = result
            .get_dictionary(input.first)
            .expect("page")
            .get(b"Resources")
            .and_then(Object::as_dict)
            .expect("resources")
            .get(b"XObject")
            .and_then(Object::as_dict)
            .expect("objects")
            .get_deref(b"Im", &result)
            .and_then(Object::as_stream)
            .expect("image");
        assert_eq!(
            samples.get_plain_content_with_limit(16).expect("samples"),
            [0, 0, 0, 0, 5, 6, 0, 0],
            "only the bottom left samples overlap the tilted crop"
        );
        for bad in [
            b"q 0 0 1 1 re W n 2 0 0 2 0 0 cm /Im Do Q /Im Do".as_slice(),
            b"q 0 0 m 1 1 l W n /Im Do Q",
            b"q 0 0 1 1 re W n 2 1 4 2 0 0 cm /Im Do Q",
            b"BT 7 Tr (A) Tj ET /Im Do",
        ] {
            input
                .document
                .get_object_mut(input.first_content)
                .unwrap()
                .as_stream_mut()
                .unwrap()
                .set_plain_content(bad.to_vec());
            assert!(clean(&mut input.document).is_err());
        }
    }

    #[test]
    fn affine_fill_subtraction_keeps_only_the_two_outer_triangles() {
        let matrix = super::Transform([1.,1.,-1.,1.,1.,0.]);
        let inverse = super::path_inverse(matrix).expect("invertible rotation");
        let result = super::affine_fragments([0.,0.,1.,1.], matrix, inverse,
            [[0.5,0.,1.5,2.]].into_iter()).expect("cut the middle band");
        assert_eq!(result.iter().filter(|op| op.operator == "h").count(),2,"separate pieces");
        for op in result.iter().filter(|op| op.operator != "h") {
            let [x,y] = super::values(&op.operands).expect("fragment point");
            let [u,_] = matrix.point(x,y);
            assert!(u <= 0.5 || u >= 1.5, "no vertices inside the removed band");
        }
    }

    #[test]
    fn crop_cleanup_erases_exterior_text_without_adding_a_redaction_overlay() {
        use crate::security::sanitize::{self, PdfSanitizeOptions};
        let mut input = fixture(
            b"BT /F1 10 Tf 5 160 Td (HIDE) Tj ET BT /F1 10 Tf 120 160 Td (KEEP) Tj ET",
        );
        let bytes = serialize(&mut input.document);
        let selected = PdfSanitizeOptions { cropped_content: true, ..Default::default() };
        let output = sanitize::sanitize_pdf(&bytes, selected, WORKING_BYTES, OUTPUT_BYTES).unwrap();
        let document = Document::load_mem(&output).unwrap();
        assert!(!document.objects.contains_key(&input.first_content));
        assert!(document.objects.contains_key(&input.second_content));
        let data = document.get_page_content_with_limit(input.first, 16 * 1024 * 1024).unwrap();
        let content = Content::decode_strict(&data).unwrap();
        let mut text = Vec::new();
        for op in content.operations {
            assert_ne!(op.operator, "re");
            if op.operator == "Tj" {
                text.extend_from_slice(op.operands[0].as_str().unwrap());
            }
        }
        assert_eq!(text, b"KEEP");
        assert!(!output.windows(4).any(|bytes| bytes == b"HIDE"));
        input.document.get_dictionary_mut(input.second).unwrap().set("Contents", input.first_content);
        let shared = serialize(&mut input.document);
        assert!(sanitize::sanitize_pdf(&shared, selected, WORKING_BYTES, OUTPUT_BYTES).is_err());
    }

    #[test]
    fn layer_cleanup_retains_visible_artwork_and_refuses_unresolved_originals() {
        use crate::security::sanitize::{self, PdfSanitizeOptions};
        let mut input = fixture(
            b"/OC /Private BDC q BT /F1 10 Tf 100 120 Td (SECRET) Tj ET Q EMC\n\
              /OC /Public BDC q BT /F1 10 Tf 100 160 Td (VISIBLE) Tj ET Q EMC",
        );
        let doc = &mut input.document;
        let hidden = doc.add_object(dictionary! { "Type" => "OCG", "Name" => Object::string_literal("CONFIDENTIAL") });
        let shown = doc.add_object(dictionary! { "Type" => "OCG", "Name" => Object::string_literal("Public") });
        doc.catalog_mut().unwrap().set("OCProperties", dictionary! {
            "OCGs" => vec![Object::Reference(hidden), Object::Reference(shown)],
            "D" => dictionary! { "BaseState" => "OFF", "ON" => vec![Object::Reference(shown)] },
        });
        let parent = doc.get_dictionary(input.first).unwrap().get(b"Parent").unwrap().as_reference().unwrap();
        let mut resources = doc.get_dictionary(parent).unwrap().get(b"Resources").unwrap().as_dict().unwrap().clone();
        resources.set("Properties", dictionary! { "Private" => hidden, "Public" => shown });
        doc.get_dictionary_mut(input.first).unwrap().set("Resources", resources);
        let selected = PdfSanitizeOptions { hidden_layers: true, ..Default::default() };
        let bytes = serialize(doc);
        let output = sanitize::sanitize_pdf(&bytes, selected, WORKING_BYTES, OUTPUT_BYTES).unwrap();
        let cleaned = Document::load_mem(&output).unwrap();
        assert!(!cleaned.objects.contains_key(&hidden));
        assert!(cleaned.objects.contains_key(&shown));
        assert!(!cleaned.objects.contains_key(&input.first_content));
        let data = cleaned.get_page_content_with_limit(input.first, 16 * 1024 * 1024).unwrap();
        assert!(data.windows(7).any(|bytes| bytes == b"VISIBLE"));
        assert!(!data.windows(6).any(|bytes| bytes == b"SECRET"));
        assert!(!output.windows(12).any(|bytes| bytes == b"CONFIDENTIAL"));
        doc.get_dictionary_mut(input.second).unwrap().set("Alias", hidden);
        let bytes = serialize(doc);
        assert!(sanitize::sanitize_pdf(&bytes, selected, WORKING_BYTES, OUTPUT_BYTES).is_err());
        doc.get_dictionary_mut(input.second).unwrap().remove(b"Alias");
        doc.get_dictionary_mut(hidden).unwrap().set("Usage", Dictionary::new());
        let bytes = serialize(doc);
        assert!(sanitize::sanitize_pdf(&bytes, selected, WORKING_BYTES, OUTPUT_BYTES).is_err());
    }

    #[test]
    fn layer_cleanup_keeps_explicit_visible_order_and_rejects_cross_boundary_state() {
        use crate::security::sanitize::{self, PdfSanitizeOptions};
        let selected = PdfSanitizeOptions { hidden_layers: true, ..Default::default() };
        let mut input = fixture(b"/OC /Hidden BDC q 1 0 0 1 20 0 cm 2 2 4 4 re f Q EMC");
        let doc = &mut input.document;
        let [a, b, hidden] = ["A", "B", "Hidden"].map(|name| {
            doc.add_object(dictionary! { "Type" => "OCG", "Name" => Object::string_literal(name) })
        });
        doc.catalog_mut().unwrap().set("OCProperties", dictionary! {
            "OCGs" => vec![Object::Reference(a), Object::Reference(b), Object::Reference(hidden)],
            "D" => dictionary! {
                "OFF" => vec![Object::Reference(hidden)],
                "Order" => vec![Object::Reference(b), Object::Reference(hidden), Object::Reference(a)],
            },
        });
        doc.get_dictionary_mut(input.first).unwrap().set("Resources", dictionary! {
            "Properties" => dictionary! { "Hidden" => hidden },
        });
        let output = sanitize::sanitize_pdf(&serialize(doc), selected, WORKING_BYTES, OUTPUT_BYTES).unwrap();
        let clean = Document::load_mem(&output).unwrap();
        let settings = clean.catalog().unwrap().get(b"OCProperties").unwrap().as_dict().unwrap()
            .get(b"D").unwrap().as_dict().unwrap();
        assert_eq!(settings.get(b"Order").unwrap().as_array().unwrap(),
            &vec![Object::Reference(b), Object::Reference(a)]);
        for body in [
            "/OC /Hidden BDC 1 0 0 1 20 0 cm EMC 0 0 1 1 re f",
            "0 0 m /OC /Hidden BDC 1 1 l S EMC",
            "/OC /Hidden BDC q 0 0 m Q EMC 1 1 l S",
            "/OC /Hidden BDC q 0 0 1 1 re W Q EMC n",
            "/OC /Unknown BDC q Q EMC",
            "/OC /Hidden BDC q Q EMC /OC <</Type /OCMD>> BDC EMC",
        ] {
            let stream = doc.add_object(Stream::new(Dictionary::new(), body.as_bytes().to_vec()));
            doc.get_dictionary_mut(input.first).unwrap().set("Contents", stream);
            let bytes = serialize(doc);
            assert!(sanitize::sanitize_pdf(&bytes, selected, WORKING_BYTES, OUTPUT_BYTES).is_err(), "{body}");
        }
    }

    #[test]
    fn layer_cleanup_preserves_locks_hierarchy_and_alternate_presentations() {
        use crate::security::sanitize::{self, PdfSanitizeOptions};
        let selected = PdfSanitizeOptions { hidden_layers: true, ..Default::default() };
        let mut input = fixture(b"/OC /Private BDC q 2 2 4 4 re f Q EMC");
        let doc = &mut input.document;
        let [a, b, hidden, other] = ["A", "B", "Private", "Secret"].map(|name| {
            doc.add_object(dictionary! { "Type" => "OCG", "Name" => Object::string_literal(name) })
        });
        let reference = Object::Reference;
        let usage = |state: &str| dictionary! { "Print" => dictionary! { "PrintState" => state } };
        doc.get_dictionary_mut(hidden).unwrap().set("Usage", usage("OFF"));
        doc.get_dictionary_mut(a).unwrap().set("Usage", usage("ON"));
        doc.get_dictionary_mut(input.first).unwrap().set("Resources", dictionary! {
            "Properties" => dictionary! { "Private" => hidden },
        });
        let alternate = doc.add_object(dictionary! {
            "Name" => Object::string_literal("Slide"), "BaseState" => "OFF", "ON" => vec![reference(b)],
            "RBGroups" => vec![Object::Array(vec![reference(a), reference(b), reference(hidden)])],
        });
        let mut settings = dictionary! {
            "OFF" => vec![reference(hidden), reference(other)],
            "Intent" => vec![Object::Name(b"View".to_vec())], "ListMode" => "VisiblePages",
            "Locked" => vec![reference(hidden), reference(a)],
            "Order" => vec![
                Object::Array(vec![Object::string_literal("Visible"), reference(a), reference(hidden)]),
                Object::Array(vec![Object::string_literal("Empty"), reference(other)]), reference(b),
            ],
            "RBGroups" => vec![Object::Array(vec![reference(a), reference(hidden)])],
            "AS" => vec![Object::Dictionary(dictionary! {
                "Event" => "Export", "Category" => vec![Object::Name(b"Print".to_vec())],
                "OCGs" => vec![reference(a), reference(hidden)],
            })],
        };
        let cleanup = |doc: &mut Document, settings: &Dictionary| {
            doc.catalog_mut().unwrap().set("OCProperties", dictionary! {
                "OCGs" => vec![reference(a), reference(b), reference(hidden), reference(other)],
                "D" => settings.clone(), "Configs" => vec![reference(alternate)],
            });
            sanitize::sanitize_pdf(&serialize(doc), selected, WORKING_BYTES, OUTPUT_BYTES)
        };
        let clean = Document::load_mem(&cleanup(doc, &settings).unwrap()).unwrap();
        for id in [hidden, other, alternate] { assert!(!clean.objects.contains_key(&id)); }
        let props = clean.catalog().unwrap().get(b"OCProperties").unwrap().as_dict().unwrap();
        let default = props.get(b"D").unwrap().as_dict().unwrap();
        assert_eq!(default.get(b"Locked").unwrap().as_array().unwrap(), &vec![reference(a)]);
        assert_eq!(default.get(b"Order").unwrap().as_array().unwrap(), &vec![
            Object::Array(vec![Object::string_literal("Visible"), reference(a)]), reference(b),
        ]);
        let rule = default.get(b"AS").unwrap().as_array().unwrap()[0].as_dict().unwrap();
        assert_eq!(rule.get(b"OCGs").unwrap().as_array().unwrap(), &vec![reference(a)]);
        let slide = props.get(b"Configs").unwrap().as_array().unwrap()[0].as_dict().unwrap();
        assert_eq!(slide.get(b"RBGroups").unwrap().as_array().unwrap(),
            &vec![Object::Array(vec![reference(a), reference(b)])]);
        doc.get_dictionary_mut(hidden).unwrap().set("Usage", usage("ON"));
        assert!(cleanup(doc, &settings).is_err());
        doc.get_dictionary_mut(hidden).unwrap().set("Usage", usage("OFF"));
        doc.get_dictionary_mut(alternate).unwrap().set("BaseState", "Unchanged");
        assert!(cleanup(doc, &settings).is_err());
        doc.get_dictionary_mut(alternate).unwrap().set("BaseState", "OFF");
        doc.get_dictionary_mut(input.first).unwrap().set("Alternate", alternate);
        assert!(cleanup(doc, &settings).is_err());
        doc.get_dictionary_mut(input.first).unwrap().remove(b"Alternate");
        for (key, invalid) in [
            ("RBGroups", vec![Object::Array(vec![reference(a), reference(b)])]),
            ("Order", vec![reference(hidden), Object::Array(vec![reference(a)])]),
            ("Locked", vec![reference(input.first)]),
            ("AS", vec![Object::Dictionary(dictionary! {
                "Event" => "View", "Category" => vec![Object::Name(b"Zoom".to_vec())], "OCGs" => vec![reference(hidden)],
            })]),
        ] {
            let original = settings.remove(key.as_bytes()).unwrap();
            settings.set(key, invalid);
            assert!(cleanup(doc, &settings).is_err(), "{key}");
            settings.set(key, original);
        }
        let dynamic = |id| Object::Dictionary(dictionary! {
            "Event" => "View", "OCGs" => vec![reference(id)],
            "Category" => ["Zoom", "User", "Language"].map(|name| Object::Name(name.as_bytes().to_vec())).to_vec(),
        });
        let context = |max: i64| dictionary! {
            "Zoom" => dictionary! { "min" => 1, "max" => max },
            "Language" => dictionary! { "Lang" => Object::string_literal("zh-CN"), "Preferred" => "ON" },
            "User" => dictionary! { "Type" => "Org", "Name" => vec![Object::string_literal("Example")] },
        };
        settings.set("AS", vec![dynamic(a)]);
        doc.get_dictionary_mut(a).unwrap().set("Usage", context(4));
        let cleaned = Document::load_mem(&cleanup(doc, &settings).unwrap()).unwrap();
        assert_eq!(cleaned.get_dictionary(a).unwrap().get(b"Usage").unwrap().as_dict().unwrap(), &context(4));
        let props = cleaned.catalog().unwrap().get(b"OCProperties").unwrap().as_dict().unwrap();
        assert_eq!(props.get(b"D").unwrap().as_dict().unwrap().get(b"AS").unwrap().as_array().unwrap(), &vec![dynamic(a)]);
        doc.get_dictionary_mut(a).unwrap().set("Usage", context(1));
        assert!(cleanup(doc, &settings).is_err());
        settings.set("AS", vec![dynamic(hidden)]);
        doc.get_dictionary_mut(hidden).unwrap().set("Usage", context(4));
        assert!(cleanup(doc, &settings).is_err());
        let mut usage = context(4);
        usage.set("View", dictionary! { "ViewState" => "OFF" });
        doc.get_dictionary_mut(hidden).unwrap().set("Usage", usage);
        let off = |event: &str| Object::Dictionary(dictionary! {
            "Event" => event, "Category" => vec![Object::Name(b"View".to_vec())],
            "OCGs" => vec![reference(hidden)],
        });
        // A different event cannot suppress an otherwise possible View.
        settings.set("AS", vec![dynamic(hidden), off("Print")]);
        assert!(cleanup(doc, &settings).is_err());
        for rules in [vec![dynamic(hidden), off("View")], vec![off("View"), dynamic(hidden)]] {
            settings.set("AS", rules);
            let cleaned = Document::load_mem(&cleanup(doc, &settings).unwrap()).unwrap();
            let props = cleaned.catalog().unwrap().get(b"OCProperties").unwrap().as_dict().unwrap();
            let config = props.get(b"D").unwrap().as_dict().unwrap();
            assert!(config.get(b"AS").unwrap().as_array().unwrap().is_empty());
            assert!(cleaned.get_dictionary(hidden).is_err());
        }
    }

    fn rotated_region() -> PdfRedactionPage {
        // On the rotated CropBox this is x=101..192 and y=159..188 in PDF user space.
        PdfRedactionPage::new(0, 90, vec![PdfRedactionRect::new(0.58, 0.17, 0.12, 0.30)])
    }

    fn annotated_fixture() -> (Fixture, ObjectId, ObjectId, ObjectId) {
        let mut input = fixture(b"q Q");
        let appearance = input.document.add_object(Stream::new(dictionary! {
            "Type" => "XObject", "Subtype" => "Form",
            "BBox" => vec![0.into(), 0.into(), 40.into(), 10.into()],
            "Resources" => Dictionary::new(),
        }, b"% PRIVATE-AP\nq Q".to_vec()));
        let annotation = input.document.add_object(dictionary! {
            "Type" => "Annot", "Subtype" => "Square", "P" => input.first, "F" => 4,
            "Rect" => vec![110.into(), 165.into(), 150.into(), 175.into()],
            "Contents" => Object::string_literal("PRIVATE-NOTE"),
            "AP" => dictionary! { "N" => appearance },
        });
        let list = input.document.add_object(vec![Object::Reference(annotation)]);
        input.document.get_dictionary_mut(input.first).unwrap().set("Annots", list);
        (input, annotation, appearance, list)
    }

    #[test]
    fn covered_annotation_is_opt_in_and_removes_old_references_on_reopen() {
        for keep_neighbours in [false, true] {
            let (mut input, annotation, appearance, list) = annotated_fixture();
            let mut kept = Vec::new();
            if keep_neighbours {
                for x in [220, 260] {
                    kept.push(Object::Reference(input.document.add_object(dictionary! {
                        "Subtype" => "Text", "P" => input.first,
                        "Rect" => vec![x.into(), 165.into(), (x + 15).into(), 175.into()],
                    })));
                }
                input.document.objects.insert(list, Object::Array(vec![
                    kept[0].clone(), Object::Reference(annotation), kept[1].clone(),
                ]));
            }
            let bytes = serialize(&mut input.document);
            assert!(redact_pdf(&bytes, &[rotated_region()], WORKING_BYTES, OUTPUT_BYTES).is_err());
            let mut page = rotated_region();
            page.remove_covered_annotations = true;
            let output = redact_pdf(&bytes, &[page], WORKING_BYTES, OUTPUT_BYTES).unwrap();
            let saved = Document::load_mem(&output).unwrap();
            let page = saved.get_dictionary(input.first).unwrap();
            if keep_neighbours {
                assert_eq!(page.get(b"Annots").unwrap().as_array().unwrap(), &kept);
            } else {
                assert!(!page.has(b"Annots"));
            }
            for id in [annotation, appearance, list] {
                assert!(!saved.objects.contains_key(&id));
            }
            assert!(!output.windows(8).any(|window| window == b"PRIVATE-"));
        }
    }

    #[test]
    fn covered_native_note_icon_requires_the_exact_writer_marker() {
        for case in [
            "native",
            "other-type",
            "false",
            "string",
            "reference",
            "unknown",
        ] {
            let (mut input, annotation, appearance, list) = annotated_fixture();
            let note = input
                .document
                .get_dictionary_mut(annotation)
                .expect("fixture annotation");
            if case != "other-type" {
                note.set("Subtype", "Text");
            }
            note.set("Name", "Comment");
            note.set("Open", false);
            note.set(
                "OfficeViewerNoteIcon",
                match case {
                    "false" => Object::Boolean(false),
                    "string" => Object::string_literal("true"),
                    "reference" => Object::Reference(appearance),
                    _ => Object::Boolean(true),
                },
            );
            if case == "unknown" {
                note.set("OfficeViewerUnknown", true);
            }
            let mut target = rotated_region();
            target.remove_covered_annotations = true;
            let bytes = serialize(&mut input.document);
            let result = redact_pdf(&bytes, &[target], WORKING_BYTES, OUTPUT_BYTES);
            if case != "native" {
                assert!(
                    result.is_err(),
                    "unrecognized annotation metadata must fail for {case}"
                );
                continue;
            }
            let output = result.expect("the generated note icon is safe to remove");
            let saved = Document::load_mem(&output).expect("reopen redacted PDF");
            for id in [annotation, appearance, list] {
                assert!(
                    !saved.objects.contains_key(&id),
                    "retired note object {id:?}"
                );
            }
            assert!(
                !output.windows(8).any(|window| window == b"PRIVATE-"),
                "the note and its private appearance must both be gone"
            );
        }
    }

    #[test]
    fn covered_object_requires_no_gaps_between_the_authorized_marks() {
        let bounds = [0., 0., 10., 20.];
        let a = [0., 0., 5., 20.];
        let b = [5., 0., 10., 10.];
        let c = [5., 10., 10., 20.];
        assert!(super::fully_covered(bounds, &[c, a, b]), "three tiled areas");
        assert!(!super::fully_covered(bounds, &[a, a, c]), "duplicate does not cover the gap");
        assert!(!super::fully_covered(bounds, &[a, b, [5., 10.000001, 10., 20.]]), "retain even a narrow gap");
    }

    #[test]
    fn redact_complete_reply_threads_only() {
        for case in ["covered", "outside", "cycle", "group", "locked"] {
            let (mut input, note, appearance, list) = annotated_fixture();
            let doc = &mut input.document;
            let rect = doc.get_dictionary(note).expect("owner").get(b"Rect").expect("area").clone();
            let reply = doc.add_object(dictionary! {
                "Subtype" => "Text", "P" => input.first, "Rect" => rect.clone(),
                "IRT" => note, "RT" => if case == "group" { "Group" } else { "R" },
            });
            let child = doc.add_object(dictionary! {
                "Subtype" => "Text", "P" => input.first, "IRT" => reply,
                "F" => if case == "locked" { 128 } else { 0 },
                "Rect" => if case == "outside" {
                    Object::Array(vec![220.into(), 165.into(), 235.into(), 175.into()])
                } else { rect },
            });
            if case == "cycle" {
                doc.get_dictionary_mut(reply).expect("reply").set("IRT", child);
            }
            doc.objects.insert(list, Object::Array(vec![child.into(), note.into(), reply.into()]));
            let mut page = rotated_region();
            page.remove_covered_annotations = true;
            let result = redact_pdf(&serialize(doc), &[page], WORKING_BYTES, OUTPUT_BYTES);
            if case != "covered" {
                assert!(result.is_err(), "reject incomplete or invalid reply tree for {case}");
                continue;
            }
            let saved = Document::load_mem(&result.expect("redact complete thread")).expect("reopen");
            for id in [list, note, reply, child, appearance] {
                assert!(!saved.objects.contains_key(&id), "retire thread object {id:?}");
            }
        }
    }

    #[test]
    fn redaction_removes_a_closed_popup_only_with_its_covered_owner() {
        for case in ["covered", "outside", "locked", "wrong-owner", "missing"] {
            let (mut input, note, appearance, list) = annotated_fixture();
            let doc = &mut input.document;
            let owner = doc.get_dictionary(note).expect("note");
            let rect = if case == "outside" {
                Object::Array(vec![220.into(), 165.into(), 235.into(), 175.into()])
            } else {
                owner.get(b"Rect").expect("note rect").clone()
            };
            let popup = doc.add_object(dictionary! {
                "Subtype" => "Popup", "P" => input.first, "Rect" => rect,
                "Parent" => if case == "wrong-owner" { appearance } else { note },
                "F" => if case == "locked" { 128 } else { 0 },
            });
            doc.get_dictionary_mut(note)
                .expect("owner")
                .set("Popup", popup);
            if case != "missing" {
                doc.objects
                    .insert(list, Object::Array(vec![popup.into(), note.into()]));
            }
            let mut page = rotated_region();
            page.remove_covered_annotations = true;
            let result = redact_pdf(&serialize(doc), &[page], WORKING_BYTES, OUTPUT_BYTES);
            if case != "covered" {
                assert!(result.is_err(), "refuse partial popup removal for {case}");
                continue;
            }
            let output = result.expect("remove the complete pair");
            let saved = Document::load_mem(&output).expect("reopen redacted file");
            for id in [note, popup, list, appearance] {
                assert!(!saved.objects.contains_key(&id), "retired object {id:?}");
            }
        }
    }

    #[test]
    fn annotation_removal_rejects_partial_text_locked_linked_or_shared_targets() {
        for case in ["partial", "text", "readonly", "locked", "contents", "popup", "reply",
            "widget", "link", "stack", "shared-note", "shared-appearance", "shared-list"] {
            let (mut input, annotation, appearance, list) = annotated_fixture();
            let mut target = rotated_region();
            target.remove_covered_annotations = true;
            let document = &mut input.document;
            let note = document.get_dictionary_mut(annotation).unwrap();
            match case {
                "partial" => target.regions[0].height = 0.1,
                "text" => target.regions[0].text_selection = true,
                "readonly" => note.set("F", 64),
                "locked" => note.set("F", 128),
                "contents" => note.set("F", 512),
                "popup" => note.set("Popup", appearance),
                "reply" => note.set("IRT", annotation),
                "widget" => note.set("Subtype", "Widget"),
                "link" => note.set("Subtype", "Link"),
                "stack" => document.get_dictionary_mut(input.first).unwrap()
                    .set("OfficeViewerElementStack", Object::string_literal("AC")),
                _ => {
                    let reference = match case {
                        "shared-note" => annotation,
                        "shared-appearance" => appearance,
                        _ => list,
                    };
                    document.get_dictionary_mut(input.second).unwrap().set("Existing", reference);
                }
            }
            let bytes = serialize(document);
            assert!(redact_pdf(&bytes, &[target], WORKING_BYTES, OUTPUT_BYTES).is_err(), "{case}");
        }
    }

    fn attach_form(input: &mut Fixture, body: &[u8], inherited_font: bool) -> (ObjectId, ObjectId) {
        let parent_font = input.document.add_object(dictionary! {
            "Type" => "Font", "Subtype" => "Type1", "BaseFont" => "Helvetica",
        });
        let child_font = input.document.add_object(dictionary! {
            "Type" => "Font", "Subtype" => "Type1", "BaseFont" => "Courier",
        });
        let mut dictionary = dictionary! {
            "Type" => "XObject", "Subtype" => "Form", "FormType" => 1,
            "BBox" => vec![0.into(), 0.into(), 200.into(), 100.into()],
            "Matrix" => vec![1.into(), 0.into(), 0.into(), 1.into(), 100.into(), 150.into()],
        };
        if !inherited_font {
            dictionary.set(
                "Resources",
                dictionary! { "Font" => dictionary! { "F1" => child_font } },
            );
        }
        let inner = input
            .document
            .add_object(Stream::new(dictionary, body.to_vec()));
        let outer = input.document.add_object(Stream::new(
            dictionary! {
                "Type" => "XObject", "Subtype" => "Form", "FormType" => 1,
                "BBox" => vec![0.into(), 0.into(), 400.into(), 300.into()],
            },
            b"/Inner Do".to_vec(),
        ));
        input
            .document
            .get_dictionary_mut(input.first)
            .expect("target page")
            .set(
                "Resources",
                dictionary! {
                    "Font" => dictionary! { "F1" => parent_font },
                    "XObject" => dictionary! { "Outer" => outer, "Inner" => inner },
                },
            );
        (outer, inner)
    }

    #[test]
    fn nested_forms_keep_local_matrices_font_scopes_and_retire_old_streams() {
        for inherited_font in [false, true] {
            let mut input = fixture(b"BT /F1 10 Tf ET /Outer Do");
            let body = if inherited_font {
                b"BT 12 20 Td (SECRET) Tj 0 30 Td (PUBLIC) Tj ET".as_slice()
            } else {
                b"BT /F1 10 Tf 12 20 Td (SECRET) Tj 0 30 Td (PUBLIC) Tj ET".as_slice()
            };
            let (outer, inner) = attach_form(&mut input, body, inherited_font);
            let group = input.document.add_object(dictionary! {
                "Type" => "Group", "S" => "Transparency", "I" => true, "K" => false, "CS" => "DeviceRGB",
            });
            let Object::Stream(form) = input.document.get_object_mut(outer).unwrap() else { unreachable!() };
            form.dict.set("Group", group);
            let Object::Stream(form) = input.document.get_object_mut(inner).unwrap() else { unreachable!() };
            form.dict.set("Group", dictionary! { "S" => "Transparency", "K" => true });
            let source = serialize(&mut input.document);
            let output = redact_pdf(&source, &[rotated_region()], WORKING_BYTES, OUTPUT_BYTES)
                .expect("rewrite nested local and inherited Form resources");
            let reopened = Document::load_mem(&output).expect("reopen the replacement graph");
            for retired in [input.first_content, outer, inner] {
                assert!(
                    !reopened.objects.contains_key(&retired),
                    "a rewritten source Form cannot remain recoverable"
                );
            }
            let resources = reopened
                .get_dictionary(input.first)
                .expect("target page")
                .get_deref(b"Resources", &reopened)
                .expect("page resources")
                .as_dict()
                .expect("resources dictionary");
            let outer = resources
                .get_deref(b"XObject", &reopened)
                .expect("xobjects")
                .as_dict()
                .expect("bindings")
                .get_deref(b"Outer", &reopened)
                .expect("new outer Form")
                .as_stream()
                .expect("outer stream");
            let inner = outer
                .dict
                .get_deref(b"Resources", &reopened)
                .expect("outer resources")
                .as_dict()
                .expect("dictionary")
                .get_deref(b"XObject", &reopened)
                .expect("outer bindings")
                .as_dict()
                .expect("dictionary")
                .get_deref(b"Inner", &reopened)
                .expect("new inner Form")
                .as_stream()
                .expect("inner stream");
            let outer_group = outer.dict.get(b"Group").unwrap().as_dict().unwrap();
            assert_eq!(outer_group.get(b"CS").unwrap().as_name().unwrap(), b"DeviceRGB");
            assert!(outer_group.get(b"I").unwrap().as_bool().unwrap());
            assert!(!outer_group.get(b"K").unwrap().as_bool().unwrap());
            let inner_group = inner.dict.get(b"Group").unwrap().as_dict().unwrap();
            assert!(inner_group.get(b"K").unwrap().as_bool().unwrap());
            assert!(!inner_group.has(b"CS") && !inner_group.has(b"I"));
            let operations = Content::decode_strict(&inner.content)
                .expect("verified rewritten Form")
                .operations;
            let text: Vec<u8> = operations
                .iter()
                .filter(|operation| operation.operator == "Tj")
                .flat_map(|operation| {
                    operation.operands[0]
                        .as_str()
                        .expect("text operand")
                        .iter()
                        .copied()
                })
                .collect();
            assert_eq!(
                text, b"PUBLIC",
                "local text must be redacted with the composed page CTM"
            );
            assert_eq!(
                super::values::<6>(
                    inner
                        .dict
                        .get(b"Matrix")
                        .expect("matrix")
                        .as_array()
                        .expect("array")
                )
                .expect("matrix values"),
                [1.0, 0.0, 0.0, 1.0, 100.0, 150.0],
                "writing must preserve local Form placement"
            );
            assert!(
                !operations
                    .iter()
                    .any(|operation| operation.operator == "re"),
                "page overlays belong only in the page coordinate space"
            );
            assert_eq!(
                reopened.get_page_content(input.second),
                input.document.get_page_content(input.second),
                "unrelated page stays byte-identical"
            );
        }
    }

    #[test]
    fn form_text_selection_propagates_matches_to_the_page() {
        let mut input = fixture(b"/Outer Do");
        attach_form(
            &mut input,
            b"BT /F1 10 Tf 12 20 Td (SECRET) Tj 0 30 Td (PUBLIC) Tj ET",
            false,
        );
        let mut target = rotated_region();
        target.regions[0].text_selection = true;
        let source = serialize(&mut input.document);
        let output = redact_pdf(&source, &[target], WORKING_BYTES, OUTPUT_BYTES)
            .expect("a matching glyph in a child Form satisfies the page's selection mark");
        assert!(
            !output.windows(6).any(|bytes| bytes == b"SECRET"),
            "source Form bytes must be absent"
        );
    }

    #[test]
    fn sibling_form_outputs_share_the_page_budget_before_installation() {
        let mut input = fixture(b"/Outer Do /Other Do");
        let (outer, _) = attach_form(
            &mut input,
            b"BT /F1 10 Tf 12 20 Td (SECRET) Tj 0 30 Td (PUBLIC) Tj ET",
            false,
        );
        input
            .document
            .get_dictionary_mut(input.first)
            .expect("page")
            .get_mut(b"Resources")
            .expect("resources")
            .as_dict_mut()
            .expect("direct resources")
            .get_mut(b"XObject")
            .expect("bindings")
            .as_dict_mut()
            .expect("direct bindings")
            .set("Other", outer);
        let source = serialize(&mut input.document);
        let fonts = super::PdfDocument::from_bytes(source).expect("font reader");
        let mut retired = std::collections::BTreeSet::new();
        let mut images = super::ImageBudget::new(WORKING_BYTES);
        let full = super::rewrite_page(
            &input.document,
            &fonts,
            input.first,
            &rotated_region(),
            super::MAX_PAGE_CONTENT,
            OUTPUT_BYTES,
            &mut retired,
            &mut images,
        )
        .expect("both aliases are rewritten without a retained original binding");
        assert_eq!(
            full.objects.len(),
            2,
            "both sibling Forms have replacements"
        );
        let required = full.data.len()
            + full
                .objects
                .values()
                .map(super::RewrittenXObject::encoded_bytes)
                .sum::<usize>();
        retired.clear();
        let mut images = super::ImageBudget::new(WORKING_BYTES);
        assert!(
            matches!(
                super::rewrite_page(
                    &input.document,
                    &fonts,
                    input.first,
                    &rotated_region(),
                    super::MAX_PAGE_CONTENT,
                    required - 1,
                    &mut retired,
                    &mut images,
                ),
                Err(PdfError::Limit)
            ),
            "combined child streams and page overlay must fit before resource installation"
        );
        assert!(
            input.document.objects.contains_key(&outer),
            "a rejected rewrite cannot mutate its source graph"
        );
    }

    #[test]
    fn form_alias_cycle_and_unverified_payloads_reject_atomically() {
        for kind in ["alias", "cycle", "group", "group-payload", "group-space", "metadata", "budget"] {
            let mut input = fixture(b"/Outer Do");
            let (outer, inner) =
                attach_form(&mut input, b"BT /F1 10 Tf 12 20 Td (SECRET) Tj ET", false);
            if kind == "alias" {
                input
                    .document
                    .get_dictionary_mut(input.second)
                    .expect("unrelated page")
                    .set("PrivateForm", inner);
            } else {
                let Object::Stream(form) =
                    input.document.get_object_mut(outer).expect("outer Form")
                else {
                    panic!("fixture must be a Form stream");
                };
                match kind {
                    "cycle" => form.set_content(b"/Outer Do".to_vec()),
                    "group" => {
                        form.dict.set("Group", dictionary! { "S" => "Transparency", "CS" => "DeviceRGB" });
                    }
                    "group-payload" => {
                        form.dict.set("Group", dictionary! { "S" => "Transparency", "Private" => inner });
                    }
                    "group-space" => {
                        form.dict.set("Group", dictionary! { "S" => "Transparency", "I" => true, "CS" => "Lab" });
                    }
                    "metadata" => {
                        form.dict.set("Metadata", inner);
                    }
                    "budget" => form.set_content(vec![b' '; super::MAX_PAGE_CONTENT]),
                    _ => unreachable!(),
                }
            }
            let source = serialize(&mut input.document);
            assert!(
                redact_pdf(&source, &[rotated_region()], WORKING_BYTES, OUTPUT_BYTES).is_err(),
                "{kind} must fail without publishing a partly redacted PDF"
            );
            let original = Document::load_mem(&source).expect("source remains valid");
            assert!(
                original.objects.contains_key(&inner),
                "a rejected transaction must leave the caller's bytes intact"
            );
        }
    }

    #[test]
    fn full_opaque_image_removal_retires_the_source_object_and_rejects_shared_references() {
        let mut input = fixture(b"q 20 0 0 10 135 170 cm /Im0 Do Q");
        let image = input.document.add_object(Stream::new(
            dictionary! {
                "Type" => "XObject", "Subtype" => "Image", "Width" => 1, "Height" => 1,
                "ColorSpace" => "DeviceRGB", "BitsPerComponent" => 8,
            },
            vec![106, 157, 231],
        ));
        input
            .document
            .get_dictionary_mut(input.first)
            .expect("source page")
            .set(
                "Resources",
                dictionary! { "XObject" => dictionary! { "Im0" => image } },
            );
        let source = serialize(&mut input.document);
        let result = redact_pdf(&source, &[rotated_region()], WORKING_BYTES, OUTPUT_BYTES)
            .expect("remove the entire opaque image");
        let saved = Document::load_mem(&result).expect("reopen the redacted PDF");
        assert!(
            !saved.objects.contains_key(&image),
            "complete coverage must retire the source image bytes"
        );
        assert!(
            !saved
                .get_dictionary(input.first)
                .expect("redacted page")
                .get(b"Resources")
                .and_then(Object::as_dict)
                .expect("redacted page resources")
                .has(b"XObject"),
            "the removed image must have no exported resource binding"
        );

        input
            .document
            .get_dictionary_mut(input.second)
            .expect("retained page")
            .set(
                "Resources",
                dictionary! { "XObject" => dictionary! { "Shared" => image } },
            );
        let shared = serialize(&mut input.document);
        assert!(
            matches!(
                redact_pdf(&shared, &[rotated_region()], WORKING_BYTES, OUTPUT_BYTES),
                Err(PdfError::Invalid(
                    "PDF redaction content is referenced elsewhere"
                ))
            ),
            "the operation must fail when source image bytes remain reachable"
        );
    }

    #[test]
    fn retains_disjoint_images_and_rejects_retired_images_in_inherited_resources() {
        for (translation, intersects) in [("240 200", false), ("135 170", true)] {
            let body = format!(
                "q 25 0 0 30 {translation} cm /Im0 Do Q\nBT /F1 10 Tf 125 176 Td (REMOVE) Tj ET"
            );
            let mut fixture = fixture(body.as_bytes());
            let sample = vec![255, 0, 0];
            let image = fixture.document.add_object(Stream::new(
                dictionary! {
                    "Type" => "XObject", "Subtype" => "Image", "Width" => 1, "Height" => 1,
                    "ColorSpace" => "DeviceRGB", "BitsPerComponent" => 8,
                },
                sample.clone(),
            ));
            let pages = fixture
                .document
                .get_dictionary(fixture.first)
                .expect("image source page")
                .get(b"Parent")
                .and_then(Object::as_reference)
                .expect("source page tree");
            fixture
                .document
                .get_dictionary_mut(pages)
                .expect("source page tree")
                .get_mut(b"Resources")
                .and_then(Object::as_dict_mut)
                .expect("inherited page resources")
                .set("XObject", dictionary! { "Im0" => image });
            let source = serialize(&mut fixture.document);
            let result = redact_pdf(&source, &[rotated_region()], WORKING_BYTES, OUTPUT_BYTES);
            if intersects {
                assert!(
                    matches!(
                        result,
                        Err(PdfError::Invalid(
                            "PDF redaction content is referenced elsewhere"
                        ))
                    ),
                    "the inherited source binding cannot remain recoverable after pixel rewriting"
                );
            } else {
                let output = result.expect("redact text while retaining a disjoint image");
                let saved = Document::load_mem(&output).expect("read the redacted PDF");
                let image = saved
                    .get_object(image)
                    .and_then(Object::as_stream)
                    .expect("preserve image stream");
                assert_eq!(image.content, sample);
                let content = saved
                    .get_dictionary(fixture.first)
                    .expect("redacted page")
                    .get_deref(b"Contents", &saved)
                    .and_then(Object::as_stream)
                    .expect("new content stream");
                let content =
                    Content::decode_strict(&content.content).expect("native redacted content");
                assert!(
                    content.operations.iter().any(|op| op.operator == "Do"),
                    "the disjoint image still draws"
                );
                assert!(
                    content
                        .operations
                        .iter()
                        .all(|op| op.operator != "Tj" && op.operator != "TJ"),
                    "the requested text was removed"
                );
            }
        }
    }

    #[test]
    fn partial_image_redaction_rewrites_pixels_and_retires_original_resource() {
        let mut input = fixture(b"q 100 0 0 100 100 100 cm /Im0 Do Q");
        let samples: Vec<u8> = (1..=100).collect();
        let source_image = input.document.add_object(Stream::new(
            dictionary! {
                "Type" => "XObject", "Subtype" => "Image", "Width" => 10, "Height" => 10,
                "BitsPerComponent" => 8, "ColorSpace" => "DeviceGray",
            },
            samples.clone(),
        ));
        input
            .document
            .get_dictionary_mut(input.first)
            .expect("target page")
            .set(
                "Resources",
                dictionary! { "XObject" => dictionary! { "Im0" => source_image } },
            );
        let source = serialize(&mut input.document);
        let output = redact_pdf(&source, &[rotated_region()], WORKING_BYTES, OUTPUT_BYTES)
            .expect("redact a band of image pixels on the rotated crop box");
        let reopened = Document::load_mem(&output).expect("reopen rewritten PDF");
        assert!(
            !reopened.objects.contains_key(&source_image),
            "the encoded original must be unreachable and removed"
        );
        let replacement = reopened
            .get_dictionary(input.first)
            .expect("output page")
            .get_deref(b"Resources", &reopened)
            .and_then(Object::as_dict)
            .expect("page resources")
            .get_deref(b"XObject", &reopened)
            .and_then(Object::as_dict)
            .expect("image resources")
            .get_deref(b"Im0", &reopened)
            .and_then(Object::as_stream)
            .expect("replacement image");
        let mut expected = samples;
        expected[10..50].fill(0);
        assert_eq!(
            replacement
                .get_plain_content_with_limit(100)
                .expect("replacement samples"),
            expected,
            "redaction must remove covered samples while preserving both unselected bands"
        );
        assert!(
            reopened
                .get_dictionary(input.second)
                .expect("untouched page")
                .has(b"PrivateLayout"),
            "an image edit must not flatten or discard unrelated page semantics"
        );

        input
            .document
            .get_dictionary_mut(input.second)
            .expect("other page")
            .set("PrivateImage", source_image);
        let shared = serialize(&mut input.document);
        assert!(
            matches!(
                redact_pdf(&shared, &[rotated_region()], WORKING_BYTES, OUTPUT_BYTES),
                Err(PdfError::Invalid(
                    "PDF redaction content is referenced elsewhere"
                ))
            ),
            "a surviving alias must reject the entire rewrite"
        );
    }

    #[test]
    fn repeated_image_uses_one_replacement_only_for_identical_surviving_samples() {
        for alias in [false, true] {
            for offset in [100, 120] {
                let name = if alias { "Alias" } else { "Im0" };
                let body = format!("q 100 0 0 100 100 100 cm /Im0 Do Q q 100 0 0 100 100 {offset} cm /{name} Do Q");
                let mut input = fixture(body.as_bytes());
                let image = input.document.add_object(Stream::new(dictionary! {
                    "Type" => "XObject", "Subtype" => "Image", "Width" => 10, "Height" => 10,
                    "BitsPerComponent" => 8, "ColorSpace" => "DeviceGray",
                }, vec![127; 100]));
                let mut bindings = dictionary! { "Im0" => image };
                if alias { bindings.set("Alias", image); }
                input.document.get_dictionary_mut(input.first).unwrap().set("Resources",
                    dictionary! { "XObject" => bindings });
                let source = serialize(&mut input.document);
                let result = redact_pdf(&source, &[rotated_region()], WORKING_BYTES, OUTPUT_BYTES);
                if offset != 100 {
                    assert!(result.is_err(), "two different projections would expose original samples");
                    continue;
                }
                let saved = Document::load_mem(&result.unwrap()).unwrap();
                assert!(!saved.objects.contains_key(&image));
                let resources = saved.get_dictionary(input.first).unwrap()
                    .get_deref(b"Resources", &saved).unwrap().as_dict().unwrap();
                let bound = resources.get_deref(b"XObject", &saved).unwrap().as_dict().unwrap();
                assert_eq!(bound.get(b"Im0").unwrap(), bound.get(name.as_bytes()).unwrap());
                let data = saved.get_page_content_with_limit(input.first, 16 * 1024 * 1024).unwrap();
                let content = Content::decode_strict(&data).unwrap();
                assert_eq!(content.operations.iter().filter(|op| op.operator == "Do").count(), 2);
            }
        }
    }

    #[test]
    fn calibrated_rgb_survives_palette_scrubbing_and_icc_alternate_reopen() {
        const SRGB: &[u8] = include_bytes!("../../../../third_party/icc/sRGB2014.icc");
        for (icc, lab) in [(false, false), (true, false), (false, true)] {
            let mut input = fixture(b"q 100 0 0 100 100 100 cm /Im0 Do Q");
            let calibrated = Object::Array(vec![Object::Name(b"CalRGB".to_vec()), Object::Dictionary(dictionary! {
                "WhitePoint" => vec![1.into(), 1.into(), 1.into()],
                "Gamma" => vec![2.into(), 2.into(), 2.into()],
            })]);
            let base = if lab {
                Object::Array(vec![Object::Name(b"Lab".to_vec()), Object::Dictionary(dictionary! {
                    "WhitePoint" => vec![1.into(), 1.into(), 1.into()],
                })])
            } else if icc {
                let id = input.document.add_object(Stream::new(dictionary! {
                    "N" => 3, "Alternate" => calibrated.clone(),
                }, SRGB.to_vec()));
                Object::Array(vec![Object::Name(b"ICCBased".to_vec()), Object::Reference(id)])
            } else {
                calibrated.clone()
            };
            let space = Object::Array(vec![Object::Name(b"Indexed".to_vec()), base.clone(),
                Object::Integer(1), Object::string_literal(vec![88, 55, 33, 1, 2, 3])]);
            let mut pixels = vec![1; 100];
            pixels[10..50].fill(0);
            let id = input.document.add_object(Stream::new(dictionary! {
                "Type" => "XObject", "Subtype" => "Image", "Width" => 10, "Height" => 10,
                "BitsPerComponent" => 8, "ColorSpace" => space,
            }, pixels));
            input.document.get_dictionary_mut(input.first).unwrap().set("Resources",
                dictionary! { "XObject" => dictionary! { "Im0" => id } });
            let source = serialize(&mut input.document);
            let output = redact_pdf(&source, &[rotated_region()], WORKING_BYTES, OUTPUT_BYTES).unwrap();
            let saved = Document::load_mem(&output).unwrap();
            let image = saved.get_dictionary(input.first).unwrap()
                .get_deref(b"Resources", &saved).unwrap().as_dict().unwrap()
                .get_deref(b"XObject", &saved).unwrap().as_dict().unwrap()
                .get_deref(b"Im0", &saved).unwrap().as_stream().unwrap();
            let palette = image.dict.get(b"ColorSpace").unwrap().as_array().unwrap();
            assert_eq!(palette[1], base);
            let neutral = if lab { 128 } else { 0 };
            assert_eq!(palette[3].as_str().unwrap(), &[0, neutral, neutral, 1, 2, 3]);
            if icc {
                let profile = saved.get_object(base.as_array().unwrap()[1].as_reference().unwrap()).unwrap().as_stream().unwrap();
                assert_eq!(profile.dict.get(b"Alternate").unwrap(), &calibrated);
            }
        }
    }

    #[test]
    fn embedded_srgb_survives_native_redaction_for_direct_and_indexed_images() {
        const SRGB: &[u8] = include_bytes!("../../../../third_party/icc/sRGB2014.icc");
        for indexed in [false, true] {
            let mut input = fixture(b"q 100 0 0 100 100 100 cm /Im0 Do Q");
            let mut profile = Stream::new(dictionary! {
                "N" => 3, "Alternate" => "DeviceRGB",
                "Range" => vec![0.into(),1.into(),0.into(),1.into(),0.into(),1.into()],
            }, SRGB.to_vec());
            if indexed { profile.compress().unwrap(); }
            let id = input.document.add_object(profile);
            let icc = Object::Array(vec![Object::Name(b"ICCBased".to_vec()), Object::Reference(id)]);
            let space = if indexed {
                Object::Array(vec![Object::Name(b"Indexed".to_vec()), icc.clone(),
                    Object::Integer(2), Object::string_literal(vec![20,30,40,50,60,70,80,90,100])])
            } else {
                icc.clone()
            };
            let channels = if indexed { 1 } else { 3 };
            let mut samples = vec![1; 100 * channels];
            samples[10 * channels..50 * channels].fill(2);
            let image = input.document.add_object(Stream::new(dictionary! {
                "Type" => "XObject", "Subtype" => "Image", "Width" => 10, "Height" => 10,
                "BitsPerComponent" => 8, "ColorSpace" => space,
            }, samples.clone()));
            input.document.get_dictionary_mut(input.first).unwrap().set("Resources",
                dictionary! { "XObject" => dictionary! { "Im0" => image } });
            let source = serialize(&mut input.document);
            let output = redact_pdf(&source, &[rotated_region()], WORKING_BYTES, OUTPUT_BYTES).unwrap();
            let saved = Document::load_mem(&output).unwrap();
            assert!(!saved.objects.contains_key(&image));
            let kept = saved.get_object(id).unwrap().as_stream().unwrap();
            assert_eq!(kept.get_plain_content_with_limit(SRGB.len() + 1).unwrap(), SRGB);
            let replacement = saved.get_dictionary(input.first).unwrap()
                .get_deref(b"Resources", &saved).unwrap().as_dict().unwrap()
                .get_deref(b"XObject", &saved).unwrap().as_dict().unwrap()
                .get_deref(b"Im0", &saved).unwrap().as_stream().unwrap();
            samples[10 * channels..50 * channels].fill(0);
            assert_eq!(replacement.get_plain_content_with_limit(301).unwrap(), samples);
            let space = replacement.dict.get(b"ColorSpace").unwrap();
            if indexed {
                let palette = space.as_array().unwrap();
                assert_eq!(palette[1], icc);
                assert_eq!(palette[3].as_str().unwrap(), &[0,0,0,50,60,70,0,0,0]);
            } else {
                assert_eq!(space, &icc);
            }
        }
    }

    #[test]
    fn lab_profile_and_neutral_samples_survive_native_redaction_and_reopen() {
        let profile = super::redaction_images::lab_test_profile();
        for indexed in [false, true] {
            let mut input = fixture(b"q 100 0 0 100 100 100 cm /Im0 Do Q");
            let range = [0, 100, -128, 127, -128, 127].map(Object::Integer).to_vec();
            let mut stream = Stream::new(dictionary! { "N" => 3, "Range" => range }, profile.clone());
            stream.compress().unwrap();
            let id = input.document.add_object(stream);
            let icc = Object::Array(vec![Object::Name(b"ICCBased".to_vec()), Object::Reference(id)]);
            let space = if indexed {
                Object::Array(vec![
                    Object::Name(b"Indexed".to_vec()),
                    icc.clone(),
                    Object::Integer(1),
                    Object::string_literal(vec![19, 22, 65, 71, 22, 90]),
                ])
            } else {
                icc.clone()
            };
            let channels = if indexed { 1 } else { 3 };
            let mut samples = vec![1; 100 * channels];
            samples[10 * channels..50 * channels].fill(0);
            let image = input.document.add_object(Stream::new(dictionary! {
                "Type" => "XObject", "Subtype" => "Image", "Width" => 10, "Height" => 10,
                "BitsPerComponent" => 8, "ColorSpace" => space,
            }, samples.clone()));
            input.document.get_dictionary_mut(input.first).unwrap().set("Resources",
                dictionary! { "XObject" => dictionary! { "Im0" => image } });
            let source = serialize(&mut input.document);
            let output = redact_pdf(&source, &[rotated_region()], WORKING_BYTES, OUTPUT_BYTES).unwrap();
            let saved = Document::load_mem(&output).unwrap();
            assert!(!saved.objects.contains_key(&image));
            let retained = saved.get_object(id).unwrap().as_stream().unwrap();
            assert_eq!(retained.get_plain_content_with_limit(profile.len() + 1).unwrap(), profile);
            let replaced = saved.get_dictionary(input.first).unwrap()
                .get_deref(b"Resources", &saved).unwrap().as_dict().unwrap()
                .get_deref(b"XObject", &saved).unwrap().as_dict().unwrap()
                .get_deref(b"Im0", &saved).unwrap().as_stream().unwrap();
            let space = replaced.dict.get(b"ColorSpace").unwrap();
            if indexed {
                let palette = space.as_array().unwrap();
                assert_eq!(palette[1], icc);
                assert_eq!(palette[3].as_str().unwrap(), &[0, 128, 128, 71, 22, 90]);
            } else {
                assert_eq!(space, &icc);
                for triple in samples[30..150].chunks_exact_mut(3) {
                    triple.copy_from_slice(&[0, 128, 128]);
                }
            }
            assert_eq!(replaced.get_plain_content_with_limit(301).unwrap(), samples);
        }
    }

    #[test]
    fn indexed_image_retires_stream_palette_and_rejects_a_surviving_lookup() {
        let mut input = fixture(b"q 100 0 0 100 100 100 cm /Im0 Do Q");
        let table = input.document.add_object(Stream::new(Dictionary::new(), vec![24, 63, 157]));
        let space = input.document.add_object(Object::Array(vec![Object::Name(b"Indexed".to_vec()),
            Object::Name(b"DeviceGray".to_vec()), Object::Integer(2), Object::Reference(table)]));
        let mut samples = vec![1; 100];
        samples[10..50].fill(2);
        let image = input.document.add_object(Stream::new(dictionary! {
            "Type" => "XObject", "Subtype" => "Image", "Width" => 10, "Height" => 10,
            "BitsPerComponent" => 8, "ColorSpace" => space,
        }, samples.clone()));
        input.document.get_dictionary_mut(input.first).unwrap().set("Resources",
            dictionary! { "XObject" => dictionary! { "Im0" => image } });
        let source = serialize(&mut input.document);
        let output = redact_pdf(&source, &[rotated_region()], WORKING_BYTES, OUTPUT_BYTES).unwrap();
        let saved = Document::load_mem(&output).unwrap();
        for retired in [table, space, image] { assert!(!saved.objects.contains_key(&retired)); }
        let replacement = saved.get_dictionary(input.first).unwrap()
            .get_deref(b"Resources", &saved).unwrap().as_dict().unwrap()
            .get_deref(b"XObject", &saved).unwrap().as_dict().unwrap()
            .get_deref(b"Im0", &saved).unwrap().as_stream().unwrap();
        samples[10..50].fill(0);
        assert_eq!(replacement.get_plain_content_with_limit(100).unwrap(), samples);
        let palette = replacement.dict.get(b"ColorSpace").unwrap().as_array().unwrap();
        assert_eq!(palette[3].as_str().unwrap(), &[0, 63, 0]);
        input.document.get_dictionary_mut(input.second).unwrap().set("PrivateLookup", table);
        let shared = serialize(&mut input.document);
        assert!(matches!(redact_pdf(&shared, &[rotated_region()], WORKING_BYTES, OUTPUT_BYTES),
            Err(PdfError::Invalid("PDF redaction content is referenced elsewhere"))));
    }

    #[test]
    fn explicit_mask_keeps_its_own_grid_and_rejects_a_surviving_alias() {
        let mut input = fixture(b"q 100 0 0 100 100 100 cm /Im0 Do Q");
        let mask = input.document.add_object(Stream::new(dictionary! {
            "Type" => "XObject", "Subtype" => "Image", "Width" => 5, "Height" => 5, "ImageMask" => true,
        }, vec![0; 5]));
        let image = input.document.add_object(Stream::new(dictionary! {
            "Type" => "XObject", "Subtype" => "Image", "Width" => 10, "Height" => 10,
            "BitsPerComponent" => 8, "ColorSpace" => "DeviceRGB", "Mask" => mask,
        }, vec![128; 300]));
        input.document.get_dictionary_mut(input.first).unwrap().set("Resources",
            dictionary! { "XObject" => dictionary! { "Im0" => image } });
        let source = serialize(&mut input.document);
        let output = redact_pdf(&source, &[rotated_region()], WORKING_BYTES, OUTPUT_BYTES).unwrap();
        let saved = Document::load_mem(&output).unwrap();
        assert!(!saved.objects.contains_key(&mask) && !saved.objects.contains_key(&image));
        let replacement = saved.get_dictionary(input.first).unwrap()
            .get_deref(b"Resources", &saved).unwrap().as_dict().unwrap()
            .get_deref(b"XObject", &saved).unwrap().as_dict().unwrap()
            .get_deref(b"Im0", &saved).unwrap().as_stream().unwrap();
        assert!(!replacement.dict.has(b"SMask"));
        let stencil = replacement.dict.get_deref(b"Mask", &saved).unwrap().as_stream().unwrap();
        assert_eq!(stencil.get_plain_content_with_limit(8).unwrap(), vec![248, 248, 248, 0, 0]);
        let colors = replacement.get_plain_content_with_limit(300).unwrap();
        assert!(colors[30..150].iter().all(|&sample| sample == 0));
        assert!(colors[150..].iter().all(|&sample| sample == 128));
        input.document.get_dictionary_mut(input.second).unwrap().set("PrivateStencil", mask);
        let shared = serialize(&mut input.document);
        assert!(matches!(redact_pdf(&shared, &[rotated_region()], WORKING_BYTES, OUTPUT_BYTES),
            Err(PdfError::Invalid("PDF redaction content is referenced elsewhere"))));
    }

    #[test]
    fn partial_masked_image_rewrites_both_resources_and_rejects_a_surviving_alpha_alias() {
        let mut input = fixture(b"q 100 0 0 100 100 100 cm /Im0 Do Q");
        let mask = input.document.add_object(Stream::new(
            dictionary! {
                "Type" => "XObject", "Subtype" => "Image", "Width" => 5, "Height" => 5,
                "BitsPerComponent" => 8, "ColorSpace" => "DeviceGray",
            },
            vec![255; 25],
        ));
        let image = input.document.add_object(Stream::new(
            dictionary! {
                "Type" => "XObject", "Subtype" => "Image", "Width" => 10, "Height" => 10,
                "BitsPerComponent" => 8, "ColorSpace" => "DeviceRGB", "SMask" => mask,
            },
            vec![128; 300],
        ));
        input
            .document
            .get_dictionary_mut(input.first)
            .expect("source page")
            .set(
                "Resources",
                dictionary! { "XObject" => dictionary! { "Im0" => image } },
            );
        let source = serialize(&mut input.document);
        let output = redact_pdf(&source, &[rotated_region()], WORKING_BYTES, OUTPUT_BYTES)
            .expect("redact partial color and alpha samples");
        let reopened = Document::load_mem(&output).expect("reopen masked image rewrite");
        assert!(
            !reopened.objects.contains_key(&mask) && !reopened.objects.contains_key(&image),
            "neither the encoded colors nor alpha may survive in the object graph"
        );
        let replacement = reopened
            .get_dictionary(input.first)
            .expect("output page")
            .get_deref(b"Resources", &reopened)
            .and_then(Object::as_dict)
            .expect("resources")
            .get_deref(b"XObject", &reopened)
            .and_then(Object::as_dict)
            .expect("images")
            .get_deref(b"Im0", &reopened)
            .and_then(Object::as_stream)
            .expect("replacement");
        let colors = replacement
            .get_plain_content_with_limit(300)
            .expect("color samples");
        assert!(
            colors[30..150].iter().all(|value| *value == 0),
            "covered color samples must be erased even behind alpha"
        );
        assert!(
            colors[150..].iter().all(|value| *value == 128),
            "unselected colors retain their values"
        );
        let replacement_mask = replacement
            .dict
            .get_deref(b"SMask", &reopened)
            .and_then(Object::as_stream)
            .expect("fresh mask resource");
        let mut expected_mask = vec![255; 25];
        expected_mask[..15].fill(0);
        assert_eq!(
            replacement_mask
                .get_plain_content_with_limit(25)
                .expect("alpha samples"),
            expected_mask,
            "mask uses its own dimensions and retains unselected transparency"
        );

        input
            .document
            .get_dictionary_mut(input.second)
            .expect("untouched page")
            .set("PrivateAlpha", mask);
        let shared = serialize(&mut input.document);
        assert!(
            matches!(
                redact_pdf(&shared, &[rotated_region()], WORKING_BYTES, OUTPUT_BYTES),
                Err(PdfError::Invalid(
                    "PDF redaction content is referenced elsewhere"
                ))
            ),
            "a shared original alpha resource must reject the atomic operation"
        );
    }

    #[test]
    fn search_mark_removes_only_the_matching_glyphs() {
        check_search_mark(0);
        check_search_mark(90);
    }

    fn check_search_mark(rotation: i32) {
        let mut pdf = fixture(b"BT /F1 20 Tf 80 160 Td (Public Secret Confidential) Tj ET");
        pdf.document
            .get_dictionary_mut(pdf.first)
            .expect("set the display rotation for the search fixture")
            .set("Rotate", rotation);
        let source = serialize(&mut pdf.document);
        let mut search = crate::content::search::PdfSearch::new(
            source.clone(),
            "Secret",
            true,
            true,
            WORKING_BYTES,
            OUTPUT_BYTES,
        )
        .expect("index the source page");
        search
            .scan_page(crate::content::search::PdfSearchPage {
                source_index: 0,
                rotation,
            })
            .expect("find the protected text");
        let matches = search.finish().matches;
        assert_eq!(matches.len(), 1);
        let marks = matches[0]
            .rectangles
            .iter()
            .map(|hit| PdfRedactionRect {
                text_selection: true,
                ..PdfRedactionRect::new(hit.x, hit.y, hit.width, hit.height)
            })
            .collect();
        let output = redact_pdf(
            &source,
            &[PdfRedactionPage::new(0, rotation, marks)],
            WORKING_BYTES,
            OUTPUT_BYTES,
        )
        .expect("apply the native match");
        let reopened = Document::load_mem(&output).expect("open the redacted file");
        let text = reopened
            .extract_text(&[1])
            .expect("extract rewritten glyphs");
        assert!(
            text.contains("Public") && text.contains("Confidential"),
            "{text}"
        );
        assert!(!text.contains("Secret"), "{text}");
    }

    #[test]
    fn rewrite_removes_rotated_region_and_incremental_revisions() {
        let mut fixture = fixture(b"BT /F1 10 Tf 112 170 Td (HISTORICPRIVATE) Tj ET");
        let old_bytes = serialize(&mut fixture.document);
        let old_document = Document::load_mem(&old_bytes).expect("reopen the first revision");
        let original_second_bytes = old_document.get_page_content(fixture.second);
        let mut revised = IncrementalDocument::create_from(old_bytes, old_document);
        // The two streams share logical graphics and text state, but each stream
        // is independently well-formed at operator boundaries.
        let second_stream = revised.new_document.add_object(Stream::new(
            Dictionary::new(),
            b"[-6000 (AFTER) -750 (ROW)] TJ (NEXTLINE) ' ET Q\n300 80 20 10 re f\n".to_vec(),
        ));
        let mut updated_content = Stream::new(
            Dictionary::new(),
            b"109 168 20 6 re f\nq BT /F1 10 Tf 50 TL 112 170 Td (PRIVATEX) Tj\n".to_vec(),
        );
        updated_content
            .compress()
            .expect("compress the target stream");
        revised
            .new_document
            .set_object(fixture.first_content, updated_content);
        revised
            .opt_clone_object_to_new_document(fixture.first)
            .expect("stage the newer page revision");
        revised
            .new_document
            .get_dictionary_mut(fixture.first)
            .expect("edit the staged page")
            .set(
                "Contents",
                vec![
                    Object::Reference(fixture.first_content),
                    Object::Reference(second_stream),
                ],
            );
        let mut input = Vec::new();
        revised
            .save_to(&mut input)
            .expect("write both fixture revisions");
        assert_eq!(
            input
                .windows(5)
                .filter(|window| *window == b"%%EOF")
                .count(),
            2
        );

        let output = redact_pdf(&input, &[rotated_region()], WORKING_BYTES, OUTPUT_BYTES)
            .expect("apply the normalized region and fully rewrite the PDF");
        assert_eq!(
            output
                .windows(5)
                .filter(|window| *window == b"%%EOF")
                .count(),
            1
        );
        assert!(
            !output
                .windows(15)
                .any(|window| window == b"HISTORICPRIVATE"),
            "the historical cleartext payload must be absent from the full rewrite",
        );
        let reopened = Document::load_mem(&output).expect("open the redacted PDF");
        assert!(
            !reopened.trailer.has(b"Prev"),
            "the new xref cannot link an earlier revision"
        );
        assert!(
            !reopened.objects.contains_key(&fixture.first_content),
            "discard compressed old content"
        );
        assert!(
            !reopened.objects.contains_key(&second_stream),
            "discard the rest of the old content array"
        );
        assert_eq!(
            reopened.get_page_content(fixture.second),
            original_second_bytes,
            "the unaffected page content is preserved byte for byte",
        );
        assert!(
            reopened
                .get_dictionary(fixture.second)
                .expect("read the second page")
                .has(b"PrivateLayout"),
            "preserve an unaffected private dictionary",
        );
        let extracted = reopened
            .extract_text(&[1])
            .expect("extract text from the redacted page");
        for survivor in ["AFTER", "ROW", "NEXTLINE"] {
            assert!(
                extracted.contains(survivor),
                "preserve {survivor} outside the region"
            );
        }
        assert!(
            !extracted.contains("PRIVATEX"),
            "remove the current encoded text bytes"
        );
        let content = Content::decode_strict(&reopened.get_page_content(fixture.first))
            .expect("decode the redacted PDF's replacement content");
        let mut rectangles = Vec::new();
        let mut positions = Vec::new();
        for operation in content.operations {
            if operation.operator == "re" {
                rectangles.push(
                    operation.operands[0]
                        .as_float_f64()
                        .expect("read path origin"),
                );
            }
            if operation.operator == "Tm" {
                positions.push([
                    operation.operands[4].as_float_f64().expect("read text x"),
                    operation.operands[5].as_float_f64().expect("read text y"),
                ]);
            }
        }
        assert_eq!(
            rectangles.len(),
            2,
            "only the outside path and visible fill remain"
        );
        assert_eq!(rectangles[0], 300.0, "retain the disjoint native vector");
        assert!(
            (rectangles[1] - 101.0).abs() < 0.01,
            "apply the rotation and crop to the fill"
        );
        assert_eq!(
            positions,
            [[220.0, 170.0], [257.5, 170.0], [112.0, 120.0]],
            "preserve original text position, kerning and relative line position after erasure"
        );
    }

    #[test]
    fn repeated_redaction_trims_existing_rectangles_without_recovering_the_original_path() {
        let mut fixture = fixture(b"0 1 0 rg 100 120 200 100 re f");
        let input = serialize(&mut fixture.document);
        let mut first_area = PdfRedactionRect::new(0.5, 0.25, 0.25, 0.5);
        first_area.fill = Some([255, 255, 255]);
        let first = PdfRedactionPage::new(0, 90, vec![first_area]);
        let first_output = redact_pdf(&input, &[first], WORKING_BYTES, OUTPUT_BYTES)
            .expect("rewrite a rectangle intersecting the first region");
        let second =
            PdfRedactionPage::new(0, 90, vec![PdfRedactionRect::new(0.625, 0.35, 0.25, 0.55)]);
        let output = redact_pdf(&first_output, &[second], WORKING_BYTES, OUTPUT_BYTES)
            .expect("rewrite the remaining vector and the partially covered previous fill");
        let reopened = Document::load_mem(&output).expect("reopen the twice-redacted PDF");
        let content = Content::decode_strict(&reopened.get_page_content(fixture.first))
            .expect("decode the surviving rectangle pieces");
        let mut rectangles = Vec::new();
        for operation in content.operations {
            if operation.operator == "re" {
                let [x, y, w, h] =
                    super::values(&operation.operands).expect("read the rectangle geometry");
                assert!(w > 0.0 && h > 0.0, "preserve nonempty path fragments");
                rectangles.push([x, y, x + w, y + h]);
            }
        }
        let last_fill = rectangles.pop().expect("draw the second redaction fill");
        assert_eq!(last_fill, [155.0, 170.0, 320.0, 230.0]);
        assert!(
            !rectangles.is_empty(),
            "outside vector geometry is preserved"
        );
        for [x, y, right, top] in rectangles {
            assert!(
                x >= 320.0 || y >= 230.0 || right <= 155.0 || top <= 170.0,
                "a retained path cannot paint under the newly applied area",
            );
        }
    }

    #[test]
    fn refusing_aliased_content_leaves_the_original_readable() {
        let mut fixture = fixture(b"BT /F1 10 Tf 112 170 Td (SHAREDPRIVATE) Tj ET");
        fixture
            .document
            .get_dictionary_mut(fixture.second)
            .expect("open second page")
            .set("PrivateStream", Object::Reference(fixture.first_content));
        let source = serialize(&mut fixture.document);
        assert!(
            matches!(
                redact_pdf(&source, &[rotated_region()], WORKING_BYTES, OUTPUT_BYTES),
                Err(PdfError::Invalid(
                    "PDF redaction content is referenced elsewhere"
                ))
            ),
            "an unknown object's surviving reference cannot retain redacted bytes",
        );
        let original = Document::load_mem(&source).expect("the caller's source remains valid");
        assert!(original.objects.contains_key(&fixture.first_content));
        assert!(original.objects.contains_key(&fixture.second_content));
    }

    #[test]
    fn rejects_paths_and_unparsed_or_marked_content_that_cannot_be_verified() {
        let cases: [&[u8]; 4] = [
            b"50 150 m 300 150 l 300 200 l h f",
            b"/Span <</ActualText (PRIVATE)>> BDC EMC",
            b"BT /F1 10 Tf 112 170 Td (PRIVATE) Tj ET )",
            b"/Unknown Do",
        ];
        for body in cases {
            let source = serialize(&mut fixture(body).document);
            assert!(
                redact_pdf(&source, &[rotated_region()], WORKING_BYTES, OUTPUT_BYTES).is_err(),
                "unsupported content must refuse the transaction: {body:?}",
            );
        }
    }

    #[test]
    fn replacement_bytes_are_bounded() {
        let mut fixture = fixture(b"BT /F1 10 Tf 112 170 Td (PRIVATE) Tj ET");
        let source = serialize(&mut fixture.document);
        assert!(
            matches!(
                redact_pdf(&source, &[rotated_region()], WORKING_BYTES, 64),
                Err(PdfError::Limit)
            ),
            "the full document cannot escape the output budget",
        );
    }
}
