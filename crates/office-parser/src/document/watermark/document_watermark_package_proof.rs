//! Build a single verified package before the existing native inverse runs.

use std::collections::BTreeSet;
use std::io::{Cursor, Read, Seek, Write};

use office_io_common::conditional_format_xml;
use office_io_common::document_custom_xml as opc;
use office_io_common::document_watermark::Source;
use office_io_common::document_watermark_package_equivalence::{
    self as equivalence, VerifiedPackage,
};
use office_io_common::document_watermark_package_proof::{self as proof, PackageProof, Part};
use office_io_common::sheet_watermark;
use zip::write::FileOptions;
use zip::{ZipArchive, ZipWriter};

use crate::document_custom_xml::ContentTypes;

use super::{MAX_PACKAGE_BYTES, Names};

fn observed<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    names: &Names,
) -> Result<Vec<Part>, String> {
    let types_xml = names
        .xml(archive, "[Content_Types].xml", opc::MAX_PART_BYTES)?
        .ok_or("DOCX_WATERMARK_PACKAGE_PROOF_INVALID: content types missing")?;
    let types = ContentTypes::from_xml(&types_xml)?;
    let mut parts = Vec::new();
    let mut total = 0u64;
    for index in 0..archive.len() {
        let entry = archive.by_index(index).map_err(|error| error.to_string())?;
        if entry.is_dir() {
            continue;
        }
        let name = opc::part_name_from_zip(&entry.name().map_err(|error| error.to_string())?)?;
        let key = opc::part_name_key(&name)?;
        if names.values.get(&key) != Some(&Some(index)) {
            return Err("DOCX_WATERMARK_PACKAGE_PROOF_INVALID: ambiguous package entry".into());
        }
        total = total
            .checked_add(entry.size())
            .filter(|size| *size <= MAX_PACKAGE_BYTES)
            .ok_or("DOCX_WATERMARK_PACKAGE_PROOF_LIMIT: package exceeds 256 MiB")?;
        drop(entry);
        let content_type = if key == "%5bcontent_types%5d.xml" {
            "application/xml".into()
        } else {
            types.for_part(&name)?
        };
        let xml = content_type.eq_ignore_ascii_case("application/xml")
            || content_type.eq_ignore_ascii_case("text/xml")
            || content_type.to_ascii_lowercase().ends_with("+xml");
        let part = if xml {
            let value = names
                .xml(archive, &name, proof::MAX_XML_BYTES)?
                .ok_or("DOCX_WATERMARK_PACKAGE_PROOF_INVALID: observed XML disappeared")?;
            Part::from_xml(name, content_type, value)
        } else {
            let bytes = names
                .bytes(archive, &name, MAX_PACKAGE_BYTES as usize)?
                .ok_or("DOCX_WATERMARK_PACKAGE_PROOF_INVALID: observed media disappeared")?;
            Part::from_media(name, content_type, &bytes)
        };
        parts.push(part);
        if parts.len() > proof::MAX_PARTS + 256 {
            return Err("DOCX_WATERMARK_PACKAGE_PROOF_LIMIT: package part count".into());
        }
    }
    Ok(parts)
}

fn unchanged<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    names: &Names,
    proof: &PackageProof,
) -> Result<bool, String> {
    for part in &proof.parts {
        if let Some(expected) = &part.xml {
            let Some(current) = names.xml(archive, &part.part_name, proof::MAX_XML_BYTES)? else {
                return Ok(false);
            };
            if conditional_format_xml::parse(&current)?.fingerprint()
                != conditional_format_xml::parse(expected)?.fingerprint()
            {
                return Ok(false);
            }
        } else {
            let Some(bytes) = names.bytes(archive, &part.part_name, MAX_PACKAGE_BYTES as usize)?
            else {
                return Ok(false);
            };
            if bytes.len() as u64 != part.byte_length
                || Some(sheet_watermark::media_fingerprint(&bytes)).as_ref()
                    != part.media_signature.as_ref()
            {
                return Ok(false);
            }
        }
    }
    Ok(true)
}

fn temporary_package<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    names: &Names,
    verified: VerifiedPackage,
) -> Result<Vec<u8>, String> {
    let mut output = ZipWriter::new(Cursor::new(Vec::new()));
    let options = FileOptions::<()>::default().compression_method(zip::CompressionMethod::Deflated);
    let mut keys = BTreeSet::new();
    let mut total = 0u64;
    for (key, name) in &verified.part_names {
        if !keys.insert(opc::part_name_key(name)?) {
            return Err("DOCX_WATERMARK_PACKAGE_PROOF_INVALID: restored name alias".into());
        }
        let xml = verified.xml_replacements.get(key);
        let media = verified.binary_aliases.get(key);
        let media_index = media
            .map(|name| {
                names
                    .values
                    .get(&opc::part_name_key(name)?)
                    .copied()
                    .flatten()
                    .ok_or_else(|| {
                        "DOCX_WATERMARK_PACKAGE_PROOF_INVALID: verified media alias disappeared"
                            .to_owned()
                    })
            })
            .transpose()?;
        let size = if let Some(xml) = xml {
            xml.len() as u64
        } else if let Some(index) = media_index {
            archive
                .by_index(index)
                .map_err(|error| error.to_string())?
                .size()
        } else {
            return Err(
                "DOCX_WATERMARK_PACKAGE_PROOF_INVALID: restored part has no owned bytes".into(),
            );
        };
        total = total
            .checked_add(size)
            .filter(|size| *size <= MAX_PACKAGE_BYTES)
            .ok_or("DOCX_WATERMARK_PACKAGE_PROOF_LIMIT: temporary package exceeds 256 MiB")?;
        output
            .start_file(opc::zip_part_name(name)?, options)
            .map_err(|error| error.to_string())?;
        if let Some(xml) = xml {
            output.write_all(xml).map_err(|error| error.to_string())?;
        } else if let Some(index) = media_index {
            let mut entry = archive.by_index(index).map_err(|error| error.to_string())?;
            let copied = std::io::copy(&mut entry.by_ref().take(size + 1), &mut output)
                .map_err(|error| error.to_string())?;
            if copied != size {
                return Err(
                    "DOCX_WATERMARK_PACKAGE_PROOF_INVALID: restored media length changed".into(),
                );
            }
        }
    }
    let result = output
        .finish()
        .map_err(|error| error.to_string())?
        .into_inner();
    if result.len() as u64 > MAX_PACKAGE_BYTES {
        return Err("DOCX_WATERMARK_PACKAGE_PROOF_LIMIT: compressed package".into());
    }
    Ok(result)
}

pub(super) fn normalize<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    names: &Names,
    proof: &PackageProof,
    main_part: &str,
    source_part: &str,
    proof_part: &str,
    source: &Source,
) -> Result<Option<Vec<u8>>, String> {
    if proof::source_signature(source)? != proof.source_signature {
        return Err("DOCX_WATERMARK_PACKAGE_NOT_EQUIVALENT: current source changed".into());
    }
    if unchanged(archive, names, proof)? {
        return Ok(None);
    }
    let parts = observed(archive, names)?;
    let verified = equivalence::verify(proof, &parts, main_part, source_part, proof_part, source)?;
    temporary_package(archive, names, verified).map(Some)
}

pub(super) fn invert<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    names: &Names,
    proof: &PackageProof,
    main_part: &str,
    source: &Source,
) -> Result<super::DocumentWatermarkRestoration, String> {
    let parts = observed(archive, names)?;
    let replacements = equivalence::invert_projection(proof, &parts, main_part, source)?;
    let bytes = super::sanitize_package(archive, names, &replacements)?;
    let story_links = source
        .story_associations
        .iter()
        .map(|story| {
            serde_json::json!({
                "sectionIndex": story.section_index,
                "story": story.story,
                "linkedToPrevious": story.linked_to_previous,
            })
        })
        .collect::<Vec<_>>();
    Ok(super::DocumentWatermarkRestoration {
        watermark: Some(serde_json::json!({
            "version": 1,
            "author": source.author,
            "sectionIndices": source.section_indices,
            "projections": [],
            "storyLinks": story_links,
        })),
        native_guards_accepted: true,
        sanitized_package: Some(bytes),
        ..super::DocumentWatermarkRestoration::default()
    })
}
