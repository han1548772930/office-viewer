//! Font decoding and metrics for editable source operations. Only the font's
//! reachable object graph is passed to the pinned pdf_oxide reader; page
//! extraction's reading-order spans are never used as source operation IDs.
use std::collections::{BTreeMap, BTreeSet};

use lopdf::{Dictionary, Document, Object, ObjectId, dictionary};
use pdf_oxide::PdfDocument;
use pdf_oxide::fonts::FontInfo;
use pdf_oxide::fonts::cid_mappings;
use pdf_oxide::object::ObjectRef;

use crate::document::page_tree::{self, PdfError};
use crate::navigation::link_write;

const MAX_FONT_BYTES: usize = 8 * 1024 * 1024;
const MAX_FONT_OBJECTS: usize = 4096;

/// Source font measurements in em units. Only retain glyphs used by this
/// target. Char spacing and horizontal scale stay in the PDF text state.
#[derive(Debug, Clone, PartialEq, serde::Serialize, serde::Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct NativeTextMetrics {
    pub font_name: String,
    pub bold: bool,
    pub italic: bool,
    pub ascent: f64,
    pub descent: f64,
    pub widths: Vec<(u32, f64)>,
}

impl NativeTextMetrics {
    pub(super) fn width(&self, ch: char) -> Option<f64> {
        let index = self.widths.binary_search_by_key(&(ch as u32), |entry| entry.0).ok()?;
        Some(self.widths[index].1)
    }

    pub(super) fn valid(&self) -> bool {
        self.ascent.is_finite() && self.descent.is_finite() && (self.ascent + self.descent).is_finite()
            && self.ascent + self.descent > 0.0
            && self.widths.len() <= 65_536
            && self.widths.windows(2).all(|w| w[0].0 < w[1].0)
            && self.widths.iter().all(|&(code, width)| char::from_u32(code).is_some() && width.is_finite())
    }
}

/// The source code is the CID for the Identity-H fonts admitted by load_font.
/// Use an explicit Unicode entry first, then a collection identified by the
/// descendant dictionary as specified in ISO 32000-1 section 9.10.2.
pub(super) fn horizontal_cid_text(font: &FontInfo, cid: u16) -> Option<String> {
    if let Some(text) = font
        .to_unicode
        .as_ref()
        .and_then(|map| map.get())
        .and_then(|map| map.get(&u32::from(cid)).map(|text| text.into_owned()))
    {
        return Some(text);
    }
    let collection = font.cid_system_info.as_ref()?;
    if collection.registry != "Adobe" {
        return None;
    }
    let scalar = match collection.ordering.as_str() {
        "GB1" => cid_mappings::lookup_adobe_gb1(cid),
        "CNS1" => cid_mappings::lookup_adobe_cns1(cid),
        "Japan1" => cid_mappings::lookup_adobe_japan1(cid),
        "Korea1" => cid_mappings::lookup_adobe_korea1(cid),
        _ => None,
    }?;
    char::from_u32(scalar).map(|value| value.to_string())
}

pub(super) struct NativeFonts {
    entries: BTreeMap<usize, Option<FontInfo>>,
    remaining: usize,
    incomplete: bool,
}

impl NativeFonts {
    pub(super) fn new(working_bytes: usize) -> Self {
        Self {
            entries: BTreeMap::new(),
            remaining: MAX_FONT_BYTES.min(working_bytes / 8),
            incomplete: false,
        }
    }

    pub(super) fn incomplete(&self) -> bool {
        self.incomplete
    }

    pub(super) fn get<'cache>(
        &'cache mut self,
        document: &Document,
        font: &Dictionary,
    ) -> Result<Option<&'cache FontInfo>, PdfError> {
        // Dictionaries belong to the immutable source for this reader's lifetime.
        // Inline fonts therefore have distinct keys even when aliases are reused.
        let key = std::ptr::from_ref(font) as usize;
        if !self.entries.contains_key(&key) {
            if self.entries.len() >= 128 {
                self.incomplete = true;
                return Ok(None);
            }
            let value = match load_font(document, font, &mut self.remaining) {
                Ok(value) => Some(value),
                // An unreadable font keeps its native appearance. Do not invent
                // a Unicode text object for a source that cannot be decoded.
                Err(_) => {
                    self.incomplete = true;
                    None
                }
            };
            self.entries.insert(key, value);
        }
        Ok(self.entries.get(&key).and_then(Option::as_ref))
    }
}

fn references(object: &Object, pending: &mut Vec<ObjectId>, depth: usize) -> Result<(), PdfError> {
    if depth > 32 || pending.len() > MAX_FONT_OBJECTS {
        return Err(PdfError::Limit);
    }
    match object {
        Object::Reference(id) => pending.push(*id),
        Object::Array(values) => {
            for value in values {
                references(value, pending, depth + 1)?;
            }
        }
        Object::Dictionary(owner) => {
            for (_, value) in owner.iter() {
                references(value, pending, depth + 1)?;
            }
        }
        Object::Stream(stream) => {
            for (_, value) in stream.dict.iter() {
                references(value, pending, depth + 1)?;
            }
        }
        _ => {}
    }
    Ok(())
}

fn load_font(
    document: &Document,
    font: &Dictionary,
    remaining: &mut usize,
) -> Result<FontInfo, PdfError> {
    if font.get(b"Subtype").and_then(Object::as_name).ok() == Some(b"Type3".as_slice()) {
        return Err(PdfError::Invalid(
            "Native Type3 text requires glyph-program editing",
        ));
    }
    if font.get(b"Subtype").and_then(Object::as_name).ok() == Some(b"Type0".as_slice())
        && font
            .get_deref(b"Encoding", document)
            .and_then(Object::as_name)
            .ok()
            != Some(b"Identity-H".as_slice())
    {
        return Err(PdfError::Invalid(
            "Native composite text requires its source CMap adapter",
        ));
    }
    let mut budget = (*remaining).min(MAX_FONT_BYTES);
    let mut mini = Document::with_version(document.version.clone());
    mini.max_id = document.max_id;
    let mut pending = Vec::new();
    let mut seen = BTreeSet::new();
    let mut root = Object::Dictionary(font.clone());
    link_write::charge_inline(&root, &mut budget, 0)?;
    references(&root, &mut pending, 0)?;
    while let Some(id) = pending.pop() {
        if !seen.insert(id) {
            continue;
        }
        if seen.len() > MAX_FONT_OBJECTS {
            return Err(PdfError::Limit);
        }
        let object = document.get_object(id)?;
        link_write::charge_inline(object, &mut budget, 0)?;
        references(object, &mut pending, 0)?;
        mini.objects.insert(id, object.clone());
    }
    // The pinned reader only follows indirect FontDescriptor references.
    // Normalize a direct descriptor in the isolated font document as well.
    if let Ok(Object::Dictionary(descriptor)) = font.get(b"FontDescriptor") {
        let id = mini.try_add_object(descriptor.clone())?;
        root.as_dict_mut()?.set("FontDescriptor", id);
    }
    let font_id = mini.try_add_object(root)?;
    let pages = mini.try_add_object(
        dictionary! {"Type" => "Pages", "Count" => 0, "Kids" => Vec::<Object>::new()},
    )?;
    let catalog = mini.try_add_object(dictionary! {"Type" => "Catalog", "Pages" => pages})?;
    mini.trailer.set("Root", catalog);
    let bytes = page_tree::serialize(&mut mini, *remaining)?;
    *remaining = remaining.checked_sub(bytes.len()).ok_or(PdfError::Limit)?;
    let engine = PdfDocument::from_bytes(bytes).map_err(PdfError::Render)?;
    let object = engine
        .load_object(ObjectRef::new(font_id.0, font_id.1))
        .map_err(PdfError::Render)?;
    FontInfo::from_dict(&object, &engine).map_err(PdfError::Render)
}
