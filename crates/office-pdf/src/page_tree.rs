use std::collections::BTreeSet;
use std::fmt;
use std::io::{self, Write};

use lopdf::{Dictionary, Document, LoadOptions, Object, ObjectId, dictionary};
use serde::{Deserialize, Serialize};

const MAX_PAGES: usize = 4_000;
const MAX_TREE_DEPTH: usize = 100;

#[derive(Debug)]
#[non_exhaustive]
pub enum PdfError {
    Invalid(&'static str),
    Protected,
    Signed,
    Limit,
    Native(lopdf::Error),
}

impl fmt::Display for PdfError {
    fn fmt(&self, output: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Invalid(message) => output.write_str(message),
            Self::Protected => output.write_str("PDF requires password or file permissions"),
            Self::Signed => {
                output.write_str("Editing this PDF would invalidate a digital signature")
            }
            Self::Limit => output.write_str("PDF exceeds the configured resource budget"),
            Self::Native(error) => fmt::Display::fmt(error, output),
        }
    }
}

impl From<lopdf::Error> for PdfError {
    fn from(error: lopdf::Error) -> Self {
        Self::Native(error)
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Serialize)]
#[non_exhaustive]
pub struct PdfPageGeometry {
    pub width: f64,
    pub height: f64,
    pub rotation: i32,
}

/// A physical page in the requested order. A missing source index creates a blank page.
#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfPageSpec {
    pub source_index: Option<usize>,
    pub width: f64,
    pub height: f64,
    pub rotation: i32,
}

impl PdfPageSpec {
    pub fn new(source_index: Option<usize>, width: f64, height: f64, rotation: i32) -> Self {
        Self {
            source_index,
            width,
            height,
            rotation,
        }
    }
}

fn check_dimension(value: f64) -> Result<f64, PdfError> {
    if value.is_finite() && value > 0.0 {
        Ok(value)
    } else {
        Err(PdfError::Invalid("Invalid PDF page dimension"))
    }
}

fn load_pdf(bytes: &[u8], working_bytes: usize) -> Result<Document, PdfError> {
    if bytes.len() > working_bytes / 6 {
        return Err(PdfError::Limit);
    }
    let options = LoadOptions::with_max_decompressed_size(working_bytes / 8);
    let document = Document::load_mem_with_options(bytes, options).map_err(|error| {
        if matches!(error, lopdf::Error::Decryption(_)) {
            PdfError::Protected
        } else {
            error.into()
        }
    })?;
    if document.is_encrypted() || document.encryption_state.is_some() {
        return Err(PdfError::Protected);
    }
    Ok(document)
}

fn page_root(document: &Document) -> Result<ObjectId, PdfError> {
    Ok(document.catalog()?.get(b"Pages")?.as_reference()?)
}

/// Walk actual Kids in order. Count is descriptive and cannot allocate the result.
fn source_pages(document: &Document, root: ObjectId) -> Result<Vec<ObjectId>, PdfError> {
    fn visit(
        document: &Document,
        id: ObjectId,
        parent: Option<ObjectId>,
        depth: usize,
        visited: &mut BTreeSet<ObjectId>,
        output: &mut Vec<ObjectId>,
    ) -> Result<(), PdfError> {
        if depth >= MAX_TREE_DEPTH || visited.len() >= MAX_PAGES * 4 {
            return Err(PdfError::Limit);
        }
        if !visited.insert(id) {
            return Err(PdfError::Invalid("Repeated PDF page tree node"));
        }
        let entry = document.get_dictionary(id)?;
        if let Some(parent) = parent
            && entry.get(b"Parent")?.as_reference()? != parent
        {
            return Err(PdfError::Invalid("Invalid PDF page parent"));
        }
        if parent.is_some() && entry.has_type(b"Page") {
            if output.len() >= MAX_PAGES {
                return Err(PdfError::Limit);
            }
            output.push(id);
        } else if entry.has_type(b"Pages") {
            let kids = document.dereference(entry.get(b"Kids")?)?.1.as_array()?;
            for child in kids {
                visit(
                    document,
                    child.as_reference()?,
                    Some(id),
                    depth + 1,
                    visited,
                    output,
                )?;
            }
        } else {
            return Err(PdfError::Invalid("Invalid PDF page tree node type"));
        }
        Ok(())
    }

    let mut output = Vec::new();
    visit(document, root, None, 0, &mut BTreeSet::new(), &mut output)?;
    if output.is_empty() {
        return Err(PdfError::Invalid("PDF source contains no pages"));
    }
    Ok(output)
}

fn inherited<'a>(
    document: &'a Document,
    mut id: ObjectId,
    property: &[u8],
) -> Result<Option<&'a Object>, PdfError> {
    for _ in 0..MAX_TREE_DEPTH {
        let dictionary = document.get_dictionary(id)?;
        if let Ok(value) = dictionary.get(property)
            && !matches!(document.dereference(value)?.1, Object::Null)
        {
            return Ok(Some(value));
        }
        match dictionary.get(b"Parent") {
            Ok(parent) => id = parent.as_reference()?,
            Err(_) => return Ok(None),
        }
    }
    Err(PdfError::Limit)
}

fn box_coordinates(document: &Document, source: &Object) -> Result<[f64; 4], PdfError> {
    let values = document.dereference(source)?.1.as_array()?;
    let [left, bottom, right, top] = values.as_slice() else {
        return Err(PdfError::Invalid("Invalid PDF page box"));
    };
    let coordinate = |value| Ok::<_, PdfError>(document.dereference(value)?.1.as_float_f64()?);
    let (left, bottom, right, top) = (
        coordinate(left)?,
        coordinate(bottom)?,
        coordinate(right)?,
        coordinate(top)?,
    );
    if [left, bottom, right, top]
        .iter()
        .any(|value| !value.is_finite())
    {
        return Err(PdfError::Invalid("Invalid PDF page box coordinate"));
    }
    Ok([
        left.min(right),
        bottom.min(top),
        right.max(left),
        bottom.max(top),
    ])
}

fn rotation(document: &Document, page: ObjectId) -> Result<i32, PdfError> {
    let Some(value) = inherited(document, page, b"Rotate")? else {
        return Ok(0);
    };
    let degrees = document.dereference(value)?.1.as_float_f64()?;
    let normalized = degrees.rem_euclid(360.0);
    if [0.0, 90.0, 180.0, 270.0].contains(&normalized) {
        Ok(normalized as i32)
    } else {
        Err(PdfError::Invalid(
            "PDF rotation is not a multiple of 90 degrees",
        ))
    }
}

fn page_geometry(document: &Document, page: ObjectId) -> Result<PdfPageGeometry, PdfError> {
    let media = inherited(document, page, b"MediaBox")?
        .ok_or(PdfError::Invalid("PDF page is missing MediaBox"))?;
    let media = box_coordinates(document, media)?;
    let visible = match inherited(document, page, b"CropBox")? {
        Some(crop) => {
            let crop = box_coordinates(document, crop)?;
            [
                media[0].max(crop[0]),
                media[1].max(crop[1]),
                media[2].min(crop[2]),
                media[3].min(crop[3]),
            ]
        }
        None => media,
    };
    Ok(PdfPageGeometry {
        width: check_dimension(visible[2] - visible[0])?,
        height: check_dimension(visible[3] - visible[1])?,
        rotation: rotation(document, page)?,
    })
}

pub fn inspect_pdf(bytes: &[u8], working_bytes: usize) -> Result<Vec<PdfPageGeometry>, PdfError> {
    let document = load_pdf(bytes, working_bytes)?;
    source_pages(&document, page_root(&document)?)?
        .into_iter()
        .map(|page| page_geometry(&document, page))
        .collect()
}

struct BoundedFile {
    bytes: Vec<u8>,
    limit: usize,
    exhausted: bool,
}

impl Write for BoundedFile {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        let required = self.bytes.len().saturating_add(bytes.len());
        let capacity = self.bytes.capacity();
        let reserve = required.max(capacity.saturating_mul(2)).min(self.limit);
        if required > self.limit
            || (required > capacity
                && self
                    .bytes
                    .try_reserve_exact(reserve - self.bytes.len())
                    .is_err())
        {
            self.exhausted = true;
            return Err(io::Error::new(
                io::ErrorKind::OutOfMemory,
                "PDF output budget exceeded",
            ));
        }
        self.bytes.extend_from_slice(bytes);
        Ok(bytes.len())
    }

    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}

fn serialize(document: &mut Document, limit: usize) -> Result<Vec<u8>, PdfError> {
    let mut file = BoundedFile {
        bytes: Vec::new(),
        limit,
        exhausted: false,
    };
    let result = document.save_to(&mut file);
    if file.exhausted {
        return Err(PdfError::Limit);
    }
    result?;
    Ok(file.bytes)
}

/// Page organization follows ONLYOFFICE x2t 17bd0351, core/PdfFile/PdfEditor.cpp
/// DeletePage/AddPage/MovePage. This writer keeps source leaf object references so
/// native annotations, links and resources on retained pages remain addressable.
pub fn write_pdf(
    source: Option<&[u8]>,
    pages: &[PdfPageSpec],
    working_bytes: usize,
    output_bytes: usize,
) -> Result<Vec<u8>, PdfError> {
    if pages.is_empty() {
        return Err(PdfError::Invalid("A PDF requires at least one page"));
    }
    if pages.len() > MAX_PAGES {
        return Err(PdfError::Limit);
    }
    let limit = output_bytes.min(working_bytes / 6);
    let (mut document, root, original) = match source {
        Some(bytes) => {
            let document = load_pdf(bytes, working_bytes)?;
            let root = page_root(&document)?;
            let original = source_pages(&document, root)?;
            (document, root, original)
        }
        None => {
            let mut document = Document::with_version("1.7");
            let root = document.add_object(dictionary! { "Type" => "Pages" });
            let catalog = document.add_object(dictionary! { "Type" => "Catalog", "Pages" => root });
            document.trailer.set("Root", catalog);
            (document, root, Vec::new())
        }
    };

    let mut retained = BTreeSet::new();
    let mut unchanged = source.is_some() && original.len() == pages.len();
    for (position, page) in pages.iter().enumerate() {
        check_dimension(page.width)?;
        check_dimension(page.height)?;
        if ![0, 90, 180, 270].contains(&page.rotation) {
            return Err(PdfError::Invalid("Invalid requested page rotation"));
        }
        if let Some(index) = page.source_index {
            let id = *original
                .get(index)
                .ok_or(PdfError::Invalid("Unknown source page"))?;
            if !retained.insert(id) {
                return Err(PdfError::Invalid("A source page cannot appear twice"));
            }
            let geometry = page_geometry(&document, id)?;
            if geometry.width != page.width || geometry.height != page.height {
                return Err(PdfError::Invalid(
                    "Source page size differs from the imported geometry",
                ));
            }
            unchanged &= index == position && page.rotation == geometry.rotation;
        } else {
            unchanged = false;
        }
    }

    if let Some(bytes) = source.filter(|_| unchanged) {
        if bytes.len() > limit {
            return Err(PdfError::Limit);
        }
        return Ok(bytes.to_vec());
    }
    if document.objects.values().any(|object| {
        object
            .as_dict()
            .is_ok_and(|dict| dict.has_type(b"Sig") || dict.has(b"ByteRange"))
    }) {
        return Err(PdfError::Signed);
    }

    let mut children = Vec::with_capacity(pages.len());
    for page in pages {
        let id = if let Some(index) = page.source_index {
            let id = original[index];
            // Reparenting to a flat tree changes inheritance. Materialize the original values.
            let keys: [&[u8]; 3] = [b"MediaBox", b"CropBox", b"Resources"];
            let properties = keys
                .into_iter()
                .map(|key| Ok((key, inherited(&document, id, key)?.cloned())))
                .collect::<Result<Vec<_>, PdfError>>()?;
            let leaf = document.get_dictionary_mut(id)?;
            for (key, value) in properties {
                if let Some(value) = value {
                    leaf.set(key, value);
                }
            }
            leaf.set("Parent", root);
            leaf.set("Rotate", page.rotation);
            id
        } else {
            let bounds = vec![
                Object::Integer(0),
                Object::Integer(0),
                Object::Real(page.width),
                Object::Real(page.height),
            ];
            document.add_object(dictionary! {
                "Type" => "Page",
                "Parent" => root,
                "MediaBox" => bounds.clone(),
                "CropBox" => bounds,
                "Resources" => Dictionary::new(),
                "Rotate" => page.rotation,
            })
        };
        children.push(Object::Reference(id));
    }
    let tree = document.get_dictionary_mut(root)?;
    tree.set("Count", children.len() as i64);
    tree.set("Kids", children);
    document.prune_objects();
    serialize(&mut document, limit)
}
