//! Resolve only the internal OPC part addressed by the main Word document.

use std::{collections::BTreeMap, io::Cursor};

use office_io_common::conditional_format_xml as xml;
use office_io_common::document_custom_xml as opc;
use office_io_common::office_embed::{
    BOOKMARK_PREFIX, DOCX_RELATIONSHIP, EmbeddedAnchor, NAMESPACE,
};
use zip::ZipArchive;

use crate::document_custom_xml::{self, PackageNames};

const MAX_PART_BYTES: usize = 16 * 1024 * 1024;

pub(crate) fn read(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
) -> Result<BTreeMap<String, EmbeddedAnchor>, String> {
    read_registry(archive, true)
}

pub(crate) fn read_workbook(bytes: &[u8]) -> Result<BTreeMap<String, EmbeddedAnchor>, String> {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).map_err(|error| error.to_string())?;
    read_registry(&mut archive, false)
}

fn read_registry(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    word: bool,
) -> Result<BTreeMap<String, EmbeddedAnchor>, String> {
    let names = PackageNames::read(archive)?;
    let owner = if word {
        document_custom_xml::main_part(archive, &names)?
    } else {
        let Some(bytes) =
            document_custom_xml::bytes(archive, &names, "_rels/.rels", MAX_PART_BYTES)?
        else {
            return Ok(BTreeMap::new());
        };
        let (text, _, _) = opc::decode_xml(&bytes)?;
        let links = opc::relationships(&text)?;
        let mut mains = links
            .iter()
            .filter(|link| opc::relationship_is(&link.kind, "officeDocument"));
        let Some(main) = mains.next() else {
            return Ok(BTreeMap::new());
        };
        if main.external || mains.next().is_some() {
            return Err("Invalid workbook root relationship.".into());
        }
        opc::resolve_target("", &main.target)?
    };
    let Some((_, relationships)) = document_custom_xml::related(archive, &names, &owner)? else {
        return Ok(BTreeMap::new());
    };
    let mut relationships = relationships
        .into_iter()
        .filter(|link| link.kind == DOCX_RELATIONSHIP);
    let Some(relationship) = relationships.next() else {
        return Ok(BTreeMap::new());
    };
    if relationship.external || relationships.next().is_some() {
        return Err("Word embed markers require one internal package relationship.".into());
    }
    let part = opc::resolve_target(&owner, &relationship.target)?;
    let bytes = document_custom_xml::bytes(archive, &names, &part, MAX_PART_BYTES)?
        .ok_or("Missing DOCX embed anchor part.")?;
    let (text, _, _) = opc::decode_xml_text(&bytes, MAX_PART_BYTES)?;
    let root = xml::parse(&text)?;
    if !root.is(NAMESPACE, "anchors") || root.children.len() > 4096 {
        return Err("Invalid DOCX embed anchor registry.".into());
    }
    let mut result = BTreeMap::new();
    for element in &root.children {
        let marker = element
            .attribute_ns("", "marker")
            .filter(|value| {
                if !word {
                    return !value.is_empty()
                        && value.chars().count() <= 31
                        && !value.chars().any(char::is_control);
                }
                value.len() <= 40
                    && value.strip_prefix(BOOKMARK_PREFIX).is_some_and(|suffix| {
                        !suffix.is_empty() && suffix.bytes().all(|byte| byte.is_ascii_digit())
                    })
            })
            .ok_or("Invalid DOCX embed bookmark name.")?;
        if result
            .insert(marker.to_owned(), EmbeddedAnchor::from_element(element)?)
            .is_some()
        {
            return Err("Duplicate DOCX embed bookmark name.".into());
        }
    }
    Ok(result)
}
