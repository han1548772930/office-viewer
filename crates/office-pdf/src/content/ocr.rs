//! Add positioned, invisible native text to a scanned PDF page.
//!
//! Behavior reference: ONLYOFFICE x2t 17bd0351,
//! core/PdfFile/SrcReader/RendererOutputDev.cpp (drawChar) and
//! core/PdfFile/SrcWriter/FontCidTT.cpp (WriteToUnicode).

use std::collections::{BTreeMap, BTreeSet};
use std::fmt::Write as _;

use lopdf::{Dictionary, Document, Object, ObjectId, Stream, dictionary};
use serde::Deserialize;

use crate::document::page_boxes;
use crate::document::page_tree::{self, PdfError};

const PRIVATE_KEY: &[u8] = b"OfficeViewerOCR";
const STREAM_VERSION: &[u8] = b"OfficeViewerOCRVersion";
const FONT_NAME: &str = "OfficeViewerOCR";
const MAX_PAGES: usize = 4_000;
const MAX_SPANS: usize = 64_000;
const MAX_SPANS_PER_PAGE: usize = 4_096;
const MAX_SPAN_BYTES: usize = 16 * 1024;
const MAX_TEXT_BYTES: usize = 4 * 1024 * 1024;
const MAX_PAGE_RESOURCES: usize = 32_000;
const MAX_PAGE_CONTENT_STREAMS: usize = 4_096;
const MAX_COORDINATE: f64 = 1_000_000.0;
const FONT_ASCENT: i32 = 800;
const FONT_DESCENT: i32 = -200;
const FONT_EM: i32 = 1_000;

/// A recognized text run in the displayed page's upper-left normalized coordinates.
#[derive(Clone, Debug, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfOcrSpan {
    pub text: String,
    pub x: f64,
    pub y: f64,
    pub width: f64,
    pub height: f64,
    pub line: u32,
    pub order: u32,
    #[serde(default)]
    pub confidence: Option<f64>,
}

impl PdfOcrSpan {
    /// Construct a run from normalized [x, y, width, height] and its reading order.
    pub fn new(text: String, [x, y, width, height]: [f64; 4], line: u32, order: u32) -> Self {
        Self {
            text,
            x,
            y,
            width,
            height,
            line,
            order,
            confidence: None,
        }
    }

    fn validate(&self) -> Result<(), PdfError> {
        const BOUNDS: std::ops::RangeInclusive<f64> = 0.0..=1.0;
        if !BOUNDS.contains(&self.x)
            || !BOUNDS.contains(&self.y)
            || !BOUNDS.contains(&self.width)
            || !BOUNDS.contains(&self.height)
            || self.x + self.width > 1.0 + f64::EPSILON
            || self.y + self.height > 1.0 + f64::EPSILON
            || self.width == 0.0
            || self.height == 0.0
            || self
                .confidence
                .is_some_and(|value| !BOUNDS.contains(&value))
        {
            return Err(PdfError::Invalid(
                "Invalid PDF OCR run geometry or confidence",
            ));
        }
        if self.text.len() > MAX_SPAN_BYTES {
            return Err(PdfError::Limit);
        }
        if self.text.trim().is_empty() || self.text.chars().any(char::is_control) {
            return Err(PdfError::Invalid("Invalid PDF OCR run text"));
        }
        Ok(())
    }
}

/// Recognition results for one page. The order of runs is defined by line and order.
#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfOcrPage {
    pub source_index: usize,
    pub rotation: i32,
    pub spans: Vec<PdfOcrSpan>,
}

impl PdfOcrPage {
    /// Bind recognition results to the currently displayed rotation of a source page.
    pub fn new(source_index: usize, rotation: i32, spans: Vec<PdfOcrSpan>) -> Self {
        Self {
            source_index,
            rotation,
            spans,
        }
    }
}

/// Write Unicode searchable text and preserve existing page streams and resources.
/// Applying OCR again replaces the previous layer written by this function.
/// A page with no runs clears its existing layer, if present.
pub fn apply_pdf_ocr(
    bytes: &[u8],
    pages: &[PdfOcrPage],
    working_bytes: usize,
    output_bytes: usize,
) -> Result<Vec<u8>, PdfError> {
    let output_limit = output_bytes.min(working_bytes / 6);
    let mut layer_budget = output_limit.min(working_bytes / 32);
    let alphabet = validate_plan(pages, layer_budget)?;
    let mut document = page_tree::load_pdf(bytes, working_bytes)?;
    if page_tree::has_signatures(&document) {
        return Err(PdfError::Signed);
    }
    if !write_layers(&mut document, pages, &alphabet, &mut layer_budget)? {
        if bytes.len() > output_limit {
            return Err(PdfError::Limit);
        }
        return Ok(bytes.to_vec());
    }
    document.trailer.remove(b"Prev");
    document.trailer.remove(b"XRefStm");
    document.prune_objects();
    page_tree::serialize(&mut document, output_limit)
}

/// Add positioned Unicode text while the destination PDF object graph is still in memory.
pub(crate) fn write_pdf_text_layers(
    document: &mut Document,
    pages: &[PdfOcrPage],
    mut layer_budget: usize,
) -> Result<(), PdfError> {
    let alphabet = validate_plan(pages, layer_budget)?;
    write_layers(document, pages, &alphabet, &mut layer_budget)?;
    Ok(())
}

fn write_layers(
    document: &mut Document,
    pages: &[PdfOcrPage],
    alphabet: &BTreeMap<char, u16>,
    layer_budget: &mut usize,
) -> Result<bool, PdfError> {
    let page_ids = page_tree::source_pages(document, page_tree::page_root(document)?)?;
    if pages.iter().any(|page| page.source_index >= page_ids.len()) {
        return Err(PdfError::Invalid("PDF OCR page is outside the document"));
    }
    let font = (!alphabet.is_empty())
        .then(|| write_font(document, alphabet, layer_budget))
        .transpose()?;
    let mut changed = false;
    for page in pages {
        let page_id = page_ids[page.source_index];
        let page_font = font.filter(|_| !page.spans.is_empty());
        if page_font.is_none() && !document.get_dictionary(page_id)?.has(PRIVATE_KEY) {
            continue;
        }
        write_page(document, page_id, page, page_font, alphabet, layer_budget)?;
        changed = true;
    }
    let version = document
        .version
        .split_once('.')
        .and_then(|(major, minor)| Some((major.parse::<u32>().ok()?, minor.parse::<u32>().ok()?)));
    if font.is_some() && version.is_none_or(|version| version < (1, 3)) {
        document.version = "1.3".into();
    }
    Ok(changed)
}

fn validate_plan(pages: &[PdfOcrPage], budget: usize) -> Result<BTreeMap<char, u16>, PdfError> {
    if pages.is_empty() {
        return Err(PdfError::Invalid("No PDF OCR pages supplied"));
    }
    if pages.len() > MAX_PAGES {
        return Err(PdfError::Limit);
    }
    let mut seen_pages = BTreeSet::new();
    let mut alphabet = BTreeSet::new();
    let mut text_bytes = 0usize;
    let mut spans = 0usize;
    for page in pages {
        if !seen_pages.insert(page.source_index) || ![0, 90, 180, 270].contains(&page.rotation) {
            return Err(PdfError::Invalid("Invalid PDF OCR page"));
        }
        spans = spans.saturating_add(page.spans.len());
        if page.spans.len() > MAX_SPANS_PER_PAGE || spans > MAX_SPANS {
            return Err(PdfError::Limit);
        }
        let mut positions = BTreeSet::new();
        for span in &page.spans {
            span.validate()?;
            if !positions.insert((span.line, span.order)) {
                return Err(PdfError::Invalid("Duplicate PDF OCR reading order"));
            }
            text_bytes = text_bytes.saturating_add(span.text.len());
            if text_bytes > MAX_TEXT_BYTES || text_bytes.saturating_add(spans * 80) > budget {
                return Err(PdfError::Limit);
            }
            for character in span.text.chars() {
                alphabet.insert(character);
                if alphabet.len() > usize::from(u16::MAX) {
                    return Err(PdfError::Limit);
                }
            }
        }
    }
    Ok(alphabet.into_iter().zip(1..=u16::MAX).collect())
}

fn write_page(
    document: &mut Document,
    id: ObjectId,
    plan: &PdfOcrPage,
    font: Option<ObjectId>,
    alphabet: &BTreeMap<char, u16>,
    budget: &mut usize,
) -> Result<(), PdfError> {
    let mut resources = page_tree::inherited(document, id, b"Resources")?
        .map(|value| clone_resources(document, value, budget))
        .transpose()?
        .unwrap_or_default();
    let mut fonts = match resources.remove(b"Font") {
        Some(Object::Dictionary(fonts)) => fonts,
        Some(object) => clone_resources(document, &object, budget)?,
        None => Dictionary::new(),
    };
    if fonts.len() > MAX_PAGE_RESOURCES {
        return Err(PdfError::Limit);
    }
    let page = document.get_dictionary(id)?;
    let mut contents = page_contents(document, page, budget)?;
    if let Ok(marker) = page.get(PRIVATE_KEY) {
        remove_previous_layer(document, marker, &mut contents, &mut fonts)?;
    }
    let marker = if let Some(font) = font {
        let bounds = page_tree::visible_page_box(document, id)?;
        if contents.len() == MAX_PAGE_CONTENT_STREAMS || fonts.len() == MAX_PAGE_RESOURCES {
            return Err(PdfError::Limit);
        }
        let (marker, stream) =
            write_layer(document, plan, bounds, font, alphabet, budget, &mut fonts)?;
        contents.insert(0, Object::Reference(stream));
        Some(marker)
    } else {
        None
    };
    if !fonts.is_empty() {
        resources.set("Font", fonts);
    }
    let page = document.get_dictionary_mut(id)?;
    if let Some(marker) = marker {
        page.set(PRIVATE_KEY, marker);
    } else {
        page.remove(PRIVATE_KEY);
    }
    match contents.len() {
        0 => {
            page.remove(b"Contents");
        }
        1 => {
            page.set("Contents", contents.remove(0));
        }
        _ => page.set("Contents", contents),
    }
    page.set("Resources", resources);
    Ok(())
}

fn write_layer(
    document: &mut Document,
    plan: &PdfOcrPage,
    bounds: [f64; 4],
    font: ObjectId,
    alphabet: &BTreeMap<char, u16>,
    budget: &mut usize,
    fonts: &mut Dictionary,
) -> Result<(Dictionary, ObjectId), PdfError> {
    let name = match (0..=fonts.len()).find_map(|suffix| {
        let name = if suffix == 0 {
            FONT_NAME.into()
        } else {
            format!("{FONT_NAME}{suffix}")
        };
        (!fonts.has(name.as_bytes())).then_some(name)
    }) {
        Some(name) => name,
        None => return Err(PdfError::Limit),
    };
    fonts.set(name.as_bytes(), Object::Reference(font));

    let (stream_bytes, confidences) = encode_runs(plan, bounds, &name, alphabet, budget)?;
    let stream = document.try_add_object(Stream::new(
        dictionary! { STREAM_VERSION => 1 },
        stream_bytes,
    ))?;
    let mut marker = dictionary! {
        "Version" => 1,
        "Stream" => Object::Reference(stream),
        "FontName" => Object::Name(name.into_bytes()),
        "Font" => Object::Reference(font),
    };
    if !confidences.is_empty() {
        marker.set("Confidences", confidences);
    }
    Ok((marker, stream))
}

fn clone_resources(
    document: &Document,
    object: &Object,
    budget: &mut usize,
) -> Result<Dictionary, PdfError> {
    let object = document.dereference(object)?.1;
    let dictionary = object.as_dict()?;
    if dictionary.len() > MAX_PAGE_RESOURCES {
        return Err(PdfError::Limit);
    }
    charge_object(object, budget, 0)?;
    Ok(dictionary.clone())
}

fn charge_object(object: &Object, budget: &mut usize, depth: usize) -> Result<(), PdfError> {
    if depth == 100 {
        return Err(PdfError::Limit);
    }
    charge(budget, 128)?;
    let dictionary = match object {
        Object::Name(bytes) | Object::String(bytes, _) => return charge(budget, bytes.len()),
        Object::Array(values) => {
            for value in values {
                charge_object(value, budget, depth + 1)?;
            }
            return Ok(());
        }
        Object::Dictionary(value) => value,
        Object::Stream(stream) => {
            charge(budget, stream.content.len())?;
            &stream.dict
        }
        _ => return Ok(()),
    };
    for (name, value) in dictionary.iter() {
        charge(budget, name.len())?;
        charge_object(value, budget, depth + 1)?;
    }
    Ok(())
}

fn page_contents(
    document: &Document,
    page: &Dictionary,
    budget: &mut usize,
) -> Result<Vec<Object>, PdfError> {
    let Ok(value) = page.get(b"Contents") else {
        return Ok(Vec::new());
    };
    let (_, target) = document.dereference(value)?;
    match target {
        Object::Null => Ok(Vec::new()),
        Object::Stream(_) if matches!(value, Object::Reference(_)) => Ok(vec![value.clone()]),
        Object::Array(values) => {
            if values.len() > MAX_PAGE_CONTENT_STREAMS {
                return Err(PdfError::Limit);
            }
            charge(budget, (values.len() + 1) * std::mem::size_of::<Object>())?;
            for entry in values {
                if !matches!(entry, Object::Reference(_))
                    || !matches!(document.dereference(entry)?.1, Object::Stream(_))
                {
                    return Err(PdfError::Invalid("Invalid PDF content array for OCR"));
                }
            }
            Ok(values.clone())
        }
        _ => Err(PdfError::Invalid("Invalid PDF contents for OCR")),
    }
}

fn remove_previous_layer(
    document: &Document,
    marker: &Object,
    contents: &mut Vec<Object>,
    fonts: &mut Dictionary,
) -> Result<(), PdfError> {
    let layer = read_layer(document, marker)?;
    if fonts.get(layer.name)?.as_reference()? != layer.font {
        return Err(PdfError::Invalid("Invalid page OCR font registration"));
    }
    let old = contents.len();
    contents.retain(|value| !matches!(value, Object::Reference(id) if *id == layer.stream));
    if contents.len() + 1 != old {
        return Err(PdfError::Invalid("Invalid page OCR content registration"));
    }
    // Other page OCR layers may still reference the font.
    fonts.remove(layer.name);
    Ok(())
}

struct LayerRegistration<'document> {
    name: &'document [u8],
    font: ObjectId,
    stream: ObjectId,
}

fn read_layer<'document>(
    document: &'document Document,
    marker: &'document Object,
) -> Result<LayerRegistration<'document>, PdfError> {
    let marker = document.dereference(marker)?.1.as_dict()?;
    if marker.get(b"Version")?.as_i64()? != 1 {
        return Err(PdfError::Invalid("Unsupported PDF OCR layer version"));
    }
    let stream = marker.get(b"Stream")?.as_reference()?;
    let font = marker.get(b"Font")?.as_reference()?;
    let name = marker.get(b"FontName")?.as_name()?;
    let stream_object = document.get_object(stream)?.as_stream()?;
    let font_object = document.get_dictionary(font)?;
    if !name.starts_with(FONT_NAME.as_bytes())
        || font_object.get(b"BaseFont")?.as_name()? != FONT_NAME.as_bytes()
        || font_object.get(b"Subtype")?.as_name()? != b"Type0"
        || font_object.get(b"Encoding")?.as_name()? != b"Identity-H"
        || stream_object.dict.get(STREAM_VERSION)?.as_i64()? != 1
    {
        return Err(PdfError::Invalid("Invalid page OCR font registration"));
    }
    Ok(LayerRegistration { name, font, stream })
}

/// Identify the active OCR stream and font registration written by this module.
pub(crate) fn has_ocr_layer(document: &Document, page: ObjectId) -> bool {
    fn inspect(document: &Document, page: ObjectId) -> Result<bool, PdfError> {
        let dictionary = document.get_dictionary(page)?;
        let layer = read_layer(document, dictionary.get(PRIVATE_KEY)?)?;
        let Some(resources) = page_tree::inherited(document, page, b"Resources")? else {
            return Ok(false);
        };
        let resources = document.dereference(resources)?.1.as_dict()?;
        let fonts = document.dereference(resources.get(b"Font")?)?.1.as_dict()?;
        if fonts.get(layer.name)?.as_reference()? != layer.font {
            return Ok(false);
        }
        let original = dictionary.get(b"Contents")?;
        let is_layer =
            |entry: &Object| matches!(entry, Object::Reference(id) if *id == layer.stream);
        match document.dereference(original)?.1 {
            Object::Stream(_) => Ok(is_layer(original)),
            Object::Array(contents) if contents.len() <= MAX_PAGE_CONTENT_STREAMS => Ok(contents
                .iter()
                .filter(|entry| is_layer(entry))
                .take(2)
                .count()
                == 1),
            _ => Ok(false),
        }
    }

    inspect(document, page).unwrap_or(false)
}

fn encode_runs(
    page: &PdfOcrPage,
    bounds: [f64; 4],
    font_key: &str,
    alphabet: &BTreeMap<char, u16>,
    budget: &mut usize,
) -> Result<(Vec<u8>, Vec<Object>), PdfError> {
    let mut spans: Vec<_> = page.spans.iter().collect();
    spans.sort_unstable_by_key(|span| (span.line, span.order));
    let capacity = spans.iter().fold(64usize, |length, span| {
        length.saturating_add(190 + span.text.len() * 4)
    });
    charge(budget, capacity)?;
    let mut content = String::new();
    content
        .try_reserve_exact(capacity)
        .map_err(|_| PdfError::Limit)?;
    content.push_str("q\nBT\n3 Tr\n0 Tc\n0 Tw\n100 Tz\n0 Ts\n");
    let mut confidence = Vec::new();
    let ascent = f64::from(FONT_ASCENT) / f64::from(FONT_EM);
    for span in spans {
        let baseline = span.y + span.height * ascent;
        let start = page_boxes::user_point(bounds, page.rotation, [span.x, baseline]);
        let right = page_boxes::user_point(bounds, page.rotation, [span.x + span.width, baseline]);
        let upper = page_boxes::user_point(bounds, page.rotation, [span.x, span.y]);
        let lower = page_boxes::user_point(bounds, page.rotation, [span.x, span.y + span.height]);
        let vertical = [upper[0] - lower[0], upper[1] - lower[1]];
        let count = span.text.chars().count();
        let size = vertical[0].hypot(vertical[1]);
        let horizontal = [
            (right[0] - start[0]) / count as f64,
            (right[1] - start[1]) / count as f64,
        ];
        let [a, b] = horizontal.map(|value| value / size);
        let [c, d] = vertical.map(|value| value / size);
        let [e, f] = start;
        if ![size, a, b, c, d, e, f]
            .into_iter()
            .all(|value| value.abs() <= MAX_COORDINATE)
            || size < 1e-5
            || a.abs().max(b.abs()) < 1e-8
        {
            return Err(PdfError::Invalid(
                "PDF OCR box has unusable physical dimensions",
            ));
        }
        writeln!(
            content,
            "/{font_key} {size:.8} Tf\n{a:.8} {b:.8} {c:.8} {d:.8} {e:.8} {f:.8} Tm",
        )
        .expect("writing a String cannot fail");
        content.push('<');
        for character in span.text.chars() {
            let cid = alphabet
                .get(&character)
                .ok_or(PdfError::Invalid("Missing PDF OCR character"))?;
            write!(content, "{cid:04X}").expect("writing a String cannot fail");
        }
        content.push_str("> Tj\n");
        if let Some(value) = span.confidence {
            charge(budget, 4 * std::mem::size_of::<Object>())?;
            confidence.push(Object::Array(vec![
                Object::Integer(i64::from(span.line)),
                Object::Integer(i64::from(span.order)),
                Object::Real(value),
            ]));
        }
    }
    content.push_str("ET\nQ\n");
    Ok((content.into_bytes(), confidence))
}

fn charge(budget: &mut usize, bytes: usize) -> Result<(), PdfError> {
    *budget = budget.checked_sub(bytes).ok_or(PdfError::Limit)?;
    Ok(())
}

fn write_font(
    document: &mut Document,
    alphabet: &BTreeMap<char, u16>,
    budget: &mut usize,
) -> Result<ObjectId, PdfError> {
    let cmap_capacity = 512 + alphabet.len() * 24;
    charge(budget, cmap_capacity + (alphabet.len() + 1) * 2 + 3_072)?;
    let mut cmap = String::new();
    cmap.try_reserve_exact(cmap_capacity)
        .map_err(|_| PdfError::Limit)?;
    cmap.push_str(concat!(
        "/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n",
        "/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n",
        "/CMapName /OfficeViewerOCR-UCS def\n/CMapType 2 def\n",
        "1 begincodespacerange\n<0000> <FFFF>\nendcodespacerange\n",
    ));
    let mut mappings = alphabet.iter();
    for count in (0..alphabet.len())
        .step_by(100)
        .map(|offset| (alphabet.len() - offset).min(100))
    {
        writeln!(cmap, "{count} beginbfchar").expect("writing a String cannot fail");
        for (&character, &cid) in mappings.by_ref().take(count) {
            write!(cmap, "<{cid:04X}> <").expect("writing a String cannot fail");
            for unit in character.encode_utf16(&mut [0u16; 2]) {
                write!(cmap, "{unit:04X}").expect("writing a String cannot fail");
            }
            cmap.push_str(">\n");
        }
        cmap.push_str("endbfchar\n");
    }
    cmap.push_str("endcmap\nCMapName currentdict /CMap defineresource pop\nend\nend\n");
    let unicode = document.try_add_object(Stream::new(Dictionary::new(), cmap.into_bytes()))?;

    // CID 0 is .notdef. Every positioned character points at the same
    // empty glyph. The CMap and PDF advance carry the recognized characters.
    let mut cid_bytes = vec![0; (alphabet.len() + 1) * 2];
    for pair in cid_bytes[2..].chunks_exact_mut(2) {
        pair[1] = 1;
    }
    let cid_to_gid = document.try_add_object(Stream::new(Dictionary::new(), cid_bytes))?;
    let font_bytes = empty_font();
    let program = document.try_add_object(Stream::new(
        dictionary! { "Length1" => font_bytes.len() as i64 },
        font_bytes,
    ))?;
    let descriptor = document.try_add_object(dictionary! {
        "Type" => "FontDescriptor",
        "FontName" => FONT_NAME,
        "Flags" => 33,
        "FontBBox" => vec![0.into(), FONT_DESCENT.into(), FONT_EM.into(), FONT_ASCENT.into()],
        "ItalicAngle" => 0,
        "Ascent" => FONT_ASCENT,
        "Descent" => FONT_DESCENT,
        "CapHeight" => FONT_ASCENT,
        "StemV" => 80,
        "FontFile2" => Object::Reference(program),
    })?;
    let descendant = document.try_add_object(dictionary! {
        "Type" => "Font",
        "Subtype" => "CIDFontType2",
        "BaseFont" => FONT_NAME,
        "CIDSystemInfo" => dictionary! {
            "Registry" => Object::string_literal("Adobe"),
            "Ordering" => Object::string_literal("Identity"),
            "Supplement" => 0,
        },
        "FontDescriptor" => Object::Reference(descriptor),
        "DW" => FONT_EM,
        "CIDToGIDMap" => Object::Reference(cid_to_gid),
    })?;
    Ok(document.try_add_object(dictionary! {
        "Type" => "Font",
        "Subtype" => "Type0",
        "BaseFont" => FONT_NAME,
        "Encoding" => "Identity-H",
        "DescendantFonts" => vec![Object::Reference(descendant)],
        "ToUnicode" => Object::Reference(unicode),
    })?)
}

fn empty_font() -> Vec<u8> {
    const CHECKSUM: u32 = 0xB1B0_AFBA;
    let ascent = FONT_ASCENT as u16;
    let descent = FONT_DESCENT as i16 as u16;
    let em = FONT_EM as u16;

    let mut os2 = vec![0; 78];
    for (offset, value) in [
        (2, em),
        (4, 400),   // Weight
        (6, 5),     // Width
        (62, 0x40), // Regular
        (64, 0x20),
        (66, 0x20),
        (68, ascent),
        (70, descent),
        (74, ascent),
        (76, (-FONT_DESCENT) as u16),
    ] {
        os2[offset..offset + 2].copy_from_slice(&value.to_be_bytes());
    }
    os2[45] = 1; // Basic Latin
    os2[58..62].copy_from_slice(b"NONE");

    // Store a Microsoft Unicode subtable mapping U+0020 to the empty glyph.
    let cmap = be_words([
        0,
        1,
        3,
        1,
        0,
        12,
        4,
        32,
        0,
        4,
        4,
        1,
        0,
        0x20,
        0xffff,
        0,
        0x20,
        0xffff,
        (-31i16) as u16,
        1,
        0,
        0,
    ]);
    // Glyph 0 is the required .notdef outline; glyph 1 is an empty space.
    let mut glyf = be_words([1, 100, 0, 500, 700, 3, 0]);
    glyf.extend_from_slice(&[1; 4]);
    glyf.extend_from_slice(&be_words([100, 0, 400, 0, 0, 700, 0, (-700i16) as u16]));
    let empty_offset = (glyf.len() / 2) as u16;
    let mut head = vec![0; 54];
    head[0..4].copy_from_slice(&0x0001_0000u32.to_be_bytes());
    head[4..8].copy_from_slice(&0x0001_0000u32.to_be_bytes());
    head[12..16].copy_from_slice(&0x5F0F_3CF5u32.to_be_bytes());
    head[16..20].copy_from_slice(&be_words([3, em]));
    head[36..44].copy_from_slice(&be_words([100, 0, 500, 700]));
    head[46..50].copy_from_slice(&be_words([6, 2]));

    let hhea = be_words([
        1, 0, ascent, descent, 0, em, 0, 500, 500, 1, 0, 0, 0, 0, 0, 0, 0, 2,
    ]);
    let hmtx = be_words([em, 100, em, 0]);
    let loca = be_words([0, empty_offset, empty_offset]);
    let maxp = be_words([1, 0, 2, 4, 1, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0]);
    let names = font_names();
    let mut post = vec![0; 32];
    post[..4].copy_from_slice(&0x0003_0000u32.to_be_bytes());
    post[12..16].copy_from_slice(&1u32.to_be_bytes());
    let tables = [
        (b"OS/2", os2),
        (b"cmap", cmap),
        (b"glyf", glyf),
        (b"head", head),
        (b"hhea", hhea),
        (b"hmtx", hmtx),
        (b"loca", loca),
        (b"maxp", maxp),
        (b"name", names),
        (b"post", post),
    ];
    let count = tables.len() as u16;
    let search_tables = 1u16 << count.ilog2();
    let mut bytes = be_words([
        1,
        0,
        count,
        search_tables * 16,
        count.ilog2() as u16,
        (count - search_tables) * 16,
    ]);
    bytes.resize(12 + usize::from(count) * 16, 0);
    let mut head_offset = 0;
    for (index, (tag, table)) in tables.iter().enumerate() {
        let offset = bytes.len();
        let record = 12 + index * 16;
        bytes[record..record + 4].copy_from_slice(*tag);
        bytes[record + 4..record + 8].copy_from_slice(&table_checksum(table).to_be_bytes());
        bytes[record + 8..record + 12].copy_from_slice(&(offset as u32).to_be_bytes());
        bytes[record + 12..record + 16].copy_from_slice(&(table.len() as u32).to_be_bytes());
        bytes.extend_from_slice(table);
        bytes.resize(bytes.len().next_multiple_of(4), 0);
        if *tag == b"head" {
            head_offset = offset;
        }
    }
    let adjustment = CHECKSUM.wrapping_sub(table_checksum(&bytes));
    bytes[head_offset + 8..head_offset + 12].copy_from_slice(&adjustment.to_be_bytes());
    bytes
}

fn font_names() -> Vec<u8> {
    let entries = [
        (1, FONT_NAME),
        (2, "Regular"),
        (3, "OfficeViewerOCR-1"),
        (4, FONT_NAME),
        (5, "Version 1.0"),
        (6, FONT_NAME),
    ];
    let count = entries.len() as u16;
    let mut directory = be_words([0, count, 6 + count * 12]);
    let mut strings = Vec::new();
    for (id, text) in entries {
        let length = text.encode_utf16().count() as u16 * 2;
        directory.extend_from_slice(&be_words([3, 1, 0x0409, id, length, strings.len() as u16]));
        strings.extend(text.encode_utf16().flat_map(u16::to_be_bytes));
    }
    directory.extend_from_slice(&strings);
    directory
}

fn be_words<const N: usize>(words: [u16; N]) -> Vec<u8> {
    words.into_iter().flat_map(u16::to_be_bytes).collect()
}

fn table_checksum(bytes: &[u8]) -> u32 {
    let (words, rest) = bytes.as_chunks::<4>();
    let mut last = [0; 4];
    last[..rest.len()].copy_from_slice(rest);
    words.iter().fold(u32::from_be_bytes(last), |sum, word| {
        sum.wrapping_add(u32::from_be_bytes(*word))
    })
}

#[cfg(test)]
mod tests {
    use lopdf::content::Content;
    use lopdf::{Dictionary, Document, Object, ObjectId, Stream, dictionary};
    use pdf_oxide::fonts::truetype_parser::TrueTypeFont;

    use super::{
        FONT_NAME, PRIVATE_KEY, PdfOcrPage, PdfOcrSpan, apply_pdf_ocr, empty_font, has_ocr_layer,
        table_checksum,
    };
    use crate::content::search::{PdfSearch, PdfSearchPage};
    use crate::document::page_tree::{PdfError, PdfPageSpec};
    use crate::rendering::render;

    const WORKING_BYTES: usize = 16 * 1024 * 1024;
    const OUTPUT_BYTES: usize = 256 * 1024;

    struct Fixture {
        document: Document,
        page: ObjectId,
        neighbor: ObjectId,
        source_streams: Vec<Object>,
        source_font: ObjectId,
        source_image: ObjectId,
    }

    fn fixture() -> Fixture {
        let mut document = Document::with_version("1.7");
        let pages = document.new_object_id();
        let source_font = document.add_object(dictionary! {
            "Type" => "Font",
            "Subtype" => "Type1",
            "BaseFont" => "Courier",
            "Encoding" => "WinAnsiEncoding",
        });
        let source_image = document.add_object(Stream::new(
            dictionary! {
                "Type" => "XObject",
                "Subtype" => "Image",
                "Width" => 2,
                "Height" => 2,
                "ColorSpace" => "DeviceRGB",
                "BitsPerComponent" => 8,
            },
            vec![255, 0, 0, 0, 255, 0, 255, 0, 0, 0, 0, 255],
        ));
        let resources = document.add_object(dictionary! {
            "Font" => dictionary! { FONT_NAME => Object::Reference(source_font) },
            "XObject" => dictionary! { "Im0" => Object::Reference(source_image) },
        });
        let first = document.add_object(Stream::new(
            Dictionary::new(),
            b"q 280 0 0 200 60 35 cm /Im0 Do Q".to_vec(),
        ));
        let second = document.add_object(Stream::new(
            Dictionary::new(),
            b"0.1 0.2 0.3 rg 55 55 20 30 re f".to_vec(),
        ));
        let source_streams = vec![Object::Reference(first), Object::Reference(second)];
        let contents = document.add_object(Object::Array(source_streams.clone()));
        let page = document.add_object(dictionary! {
            "Type" => "Page",
            "Parent" => pages,
            "CropBox" => vec![50.into(), 20.into(), 350.into(), 260.into()],
            "Rotate" => 90,
            "Contents" => Object::Reference(contents),
        });
        let neighbor = document.add_object(dictionary! {
            "Type" => "Page",
            "Parent" => pages,
            "Contents" => Object::Reference(second),
            "PrivatePageData" => true,
        });
        document.objects.insert(
            pages,
            dictionary! {
                "Type" => "Pages",
                "Count" => 2,
                "Kids" => vec![Object::Reference(page), Object::Reference(neighbor)],
                "Resources" => Object::Reference(resources),
                "MediaBox" => vec![0.into(), 0.into(), 400.into(), 300.into()],
            }
            .into(),
        );
        let catalog = document.add_object(dictionary! {
            "Type" => "Catalog",
            "Pages" => Object::Reference(pages),
        });
        document.trailer.set("Root", Object::Reference(catalog));
        Fixture {
            document,
            page,
            neighbor,
            source_streams,
            source_font,
            source_image,
        }
    }

    fn serialize(document: &mut Document) -> Vec<u8> {
        let mut bytes = Vec::new();
        document
            .save_to(&mut bytes)
            .expect("serialize a scanned PDF fixture");
        bytes
    }

    fn plan(text: &str) -> PdfOcrPage {
        let span = PdfOcrSpan::new(text.into(), [0.12, 0.20, 0.28, 0.06], 1, 1);
        PdfOcrPage::new(0, 90, vec![span])
    }

    #[test]
    fn written_layer_preserves_raster_inheritance_and_unicode_search() {
        let mut fixture = fixture();
        let source = serialize(&mut fixture.document);
        let recognized = "\u{626b}\u{63cf}\u{1f4c4}";
        let mut result = plan(recognized);
        result.spans[0].confidence = Some(0.98);
        result.spans.insert(
            0,
            PdfOcrSpan::new("last".into(), [0.12, 0.45, 0.14, 0.06], 2, 0),
        );
        let bytes = apply_pdf_ocr(&source, &[result], WORKING_BYTES, OUTPUT_BYTES)
            .expect("write the recognized Unicode layer");
        let reopened = Document::load_mem(&bytes).expect("open the rewritten PDF");
        assert!(
            has_ocr_layer(&reopened, fixture.page) && !has_ocr_layer(&reopened, fixture.neighbor),
            "only the active OCR stream should count as a recognized page",
        );
        let page = reopened
            .get_dictionary(fixture.page)
            .expect("read the rotated page");
        let content = page.get(b"Contents").unwrap().as_array().unwrap();
        assert_eq!(
            &content[1..],
            fixture.source_streams.as_slice(),
            "retain both original content streams"
        );
        let resources = page.get(b"Resources").unwrap().as_dict().unwrap();
        let fonts = resources.get(b"Font").unwrap().as_dict().unwrap();
        assert_eq!(
            fonts
                .get(FONT_NAME.as_bytes())
                .unwrap()
                .as_reference()
                .unwrap(),
            fixture.source_font,
            "write a new font key when the source already uses the requested name"
        );
        let images = resources.get(b"XObject").unwrap().as_dict().unwrap();
        assert_eq!(
            images.get(b"Im0").unwrap().as_reference().unwrap(),
            fixture.source_image,
            "preserve inherited image resources"
        );
        let neighbor = reopened
            .get_dictionary(fixture.neighbor)
            .expect("read the untouched page");
        assert!(
            neighbor.has(b"PrivatePageData") && !neighbor.has(b"Resources"),
            "preserve the other page and its original inheritance"
        );

        let marker = page.get(PRIVATE_KEY).unwrap().as_dict().unwrap();
        let confidence = marker.get(b"Confidences").unwrap().as_array().unwrap();
        assert_eq!(
            confidence,
            &[Object::Array(vec![
                Object::Integer(1),
                Object::Integer(1),
                Object::Real(0.98)
            ])],
            "associate confidence with the original line and order",
        );
        let stream = reopened
            .dereference(&content[0])
            .unwrap()
            .1
            .as_stream()
            .unwrap();
        let layer = Content::decode_strict(&stream.content).expect("decode the positioned text");
        assert!(
            layer
                .operations
                .iter()
                .any(|op| op.operator == "Tr" && op.operands == [Object::Integer(3)]),
            "keep the recognized text invisible"
        );
        let matrices: Vec<_> = layer
            .operations
            .iter()
            .filter(|op| op.operator == "Tm")
            .collect();
        assert_eq!(matrices.len(), 2, "write both OCR runs");
        let initial_baseline = matrices[0].operands[4].as_float_f64().unwrap();
        assert!(
            (initial_baseline - 124.4).abs() < 0.01,
            "position the first run by line and crop"
        );
        assert!(
            matrices[0].operands[1].as_float_f64().unwrap() > 0.0,
            "map the horizontal baseline to the rotated user-space axis"
        );

        let mut search = PdfSearch::new(
            bytes.clone(),
            recognized,
            true,
            false,
            WORKING_BYTES,
            OUTPUT_BYTES,
        )
        .expect("initialize search for CJK and supplementary-plane characters");
        search
            .scan_page(PdfSearchPage::new(0, 90))
            .expect("search the native text layer");
        let matches = search.finish().matches;
        assert_eq!(matches.len(), 1, "find the exact OCR run after reopening");
        let region = matches[0].rectangles[0];
        assert!(
            (region.x - 0.12).abs() < 0.08 && (region.y - 0.20).abs() < 0.08,
            "locate the search hit in the corresponding displayed crop"
        );

        let page = PdfPageSpec::new(Some(0), 300.0, 240.0, 90);
        let before =
            render::render_pdf_page(Some(source), &page, 36, true, WORKING_BYTES, OUTPUT_BYTES)
                .expect("render the original scan");
        let after =
            render::render_pdf_page(Some(bytes), &page, 36, true, WORKING_BYTES, OUTPUT_BYTES)
                .expect("render with the native OCR layer");
        assert_eq!((before.width, before.height), (after.width, after.height));
        assert_eq!(
            before.pixels, after.pixels,
            "searchable text must not modify painted pixels"
        );
    }

    #[test]
    fn applying_ocr_again_replaces_the_previous_native_stream_and_font() {
        let mut fixture = fixture();
        let source = serialize(&mut fixture.document);
        let previous = apply_pdf_ocr(&source, &[plan("Previous")], WORKING_BYTES, OUTPUT_BYTES)
            .expect("write the first OCR layer");
        let old_document = Document::load_mem(&previous).expect("reopen the first layer");
        let marker = old_document
            .get_dictionary(fixture.page)
            .unwrap()
            .get(PRIVATE_KEY)
            .unwrap()
            .as_dict()
            .unwrap();
        let old_stream = marker.get(b"Stream").unwrap().as_reference().unwrap();
        let old_font = marker.get(b"Font").unwrap().as_reference().unwrap();

        let newer = apply_pdf_ocr(&previous, &[plan("Corrected")], WORKING_BYTES, OUTPUT_BYTES)
            .expect("replace the first OCR layer");
        let document = Document::load_mem(&newer).expect("open the corrected file");
        assert!(
            !document.objects.contains_key(&old_stream),
            "prune the detached text stream"
        );
        assert!(
            !document.objects.contains_key(&old_font),
            "prune the detached font and mapping"
        );
        let mut search =
            PdfSearch::new(newer, "Corrected", true, false, WORKING_BYTES, OUTPUT_BYTES)
                .expect("initialize corrected text search");
        search
            .scan_page(PdfSearchPage::new(0, 90))
            .expect("search the corrected OCR layer");
        assert_eq!(
            search.finish().matches.len(),
            1,
            "the corrected run occurs once"
        );
    }

    #[test]
    fn empty_recognition_clears_only_an_existing_native_layer() {
        let mut fixture = fixture();
        let source = serialize(&mut fixture.document);
        let empty = [PdfOcrPage::new(0, 90, Vec::new())];
        let unchanged = apply_pdf_ocr(&source, &empty, WORKING_BYTES, OUTPUT_BYTES)
            .expect("accept a blank scan");
        assert_eq!(
            unchanged, source,
            "leave a page with no existing OCR unchanged"
        );

        let recognized = apply_pdf_ocr(&source, &[plan("Obsolete")], WORKING_BYTES, OUTPUT_BYTES)
            .expect("add a native text layer");
        let cleared = apply_pdf_ocr(&recognized, &empty, WORKING_BYTES, OUTPUT_BYTES)
            .expect("clear a previous recognition result");
        let document = Document::load_mem(&cleared).expect("reopen the cleared PDF");
        assert!(
            !has_ocr_layer(&document, fixture.page),
            "forget the cleared OCR layer"
        );
        let page = document.get_dictionary(fixture.page).unwrap();
        assert!(!page.has(PRIVATE_KEY), "remove the old OCR registration");
        assert_eq!(
            page.get(b"Contents").unwrap().as_array().unwrap(),
            &fixture.source_streams,
            "retain every original drawing stream",
        );
    }

    #[test]
    fn invalid_results_and_insufficient_budget_are_rejected() {
        let mut fixture = fixture();
        let source = serialize(&mut fixture.document);
        let mut result = plan("Valid");
        result.spans.push(result.spans[0].clone());
        assert!(
            matches!(
                apply_pdf_ocr(&source, &[result], WORKING_BYTES, OUTPUT_BYTES),
                Err(PdfError::Invalid(_))
            ),
            "reject ambiguous reading order"
        );
        assert!(
            matches!(
                apply_pdf_ocr(&source, &[plan("Valid")], WORKING_BYTES, 64),
                Err(PdfError::Limit)
            ),
            "bound the written OCR output"
        );
        let mut result = plan("Valid");
        result.spans[0].confidence = Some(f64::NAN);
        assert!(
            matches!(
                apply_pdf_ocr(&source, &[result], WORKING_BYTES, OUTPUT_BYTES),
                Err(PdfError::Invalid(_))
            ),
            "reject invalid confidence"
        );
    }

    #[test]
    fn embedded_empty_font_has_a_valid_sfnt_checksum() {
        let bytes = empty_font();
        assert_eq!(
            table_checksum(&bytes),
            0xB1B0_AFBA,
            "record the sfnt checksum adjustment in the font header"
        );
        let font = TrueTypeFont::parse(&bytes).expect("parse the embedded TrueType program");
        assert_eq!(font.postscript_name().as_deref(), Some(FONT_NAME));
        assert_eq!(
            font.glyph_id(0x20),
            Some(1),
            "the font maps its space character to the empty glyph",
        );
        assert_eq!(font.glyph_width(1), 1000, "retain one em of advance");
    }
}
