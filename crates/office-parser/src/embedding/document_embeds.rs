//! Resolve only the internal OPC part addressed by the main Word document.

use std::{collections::BTreeMap, io::Cursor};

use office_io_common::conditional_format_xml as xml;
use office_io_common::document_custom_xml as opc;
use office_io_common::office_embed::{
    BOOKMARK_PREFIX, DOCX_RELATIONSHIP, EmbeddedAnchor, NAMESPACE,
};
use office_io_common::office_ole::{self, Occurrence};
use zip::ZipArchive;

use crate::document_custom_xml::{self, PackageNames};

const MAX_PART_BYTES: usize = office_io_common::office_embed::REGISTRY_BYTES;

#[derive(Default)]
pub(crate) struct Registry {
    pub anchors: BTreeMap<String, EmbeddedAnchor>,
    pub ole_occurrences: BTreeMap<String, Occurrence>,
}

pub(crate) fn read_all(archive: &mut ZipArchive<Cursor<&[u8]>>) -> Result<Registry, String> {
    read_registry(archive, true)
}

pub(crate) fn read(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
) -> Result<BTreeMap<String, EmbeddedAnchor>, String> {
    read_registry(archive, true).map(|registry| registry.anchors)
}

pub(crate) fn read_workbook(bytes: &[u8]) -> Result<BTreeMap<String, EmbeddedAnchor>, String> {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).map_err(|error| error.to_string())?;
    read_registry(&mut archive, false).map(|registry| registry.anchors)
}

fn read_registry(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    word: bool,
) -> Result<Registry, String> {
    let names = PackageNames::read(archive)?;
    let owner = if word {
        document_custom_xml::main_part(archive, &names)?
    } else {
        let Some(bytes) =
            document_custom_xml::bytes(archive, &names, "_rels/.rels", MAX_PART_BYTES)?
        else {
            return Ok(Registry::default());
        };
        let (text, _, _) = opc::decode_xml(&bytes)?;
        let links = opc::relationships(&text)?;
        let mut mains = links
            .iter()
            .filter(|link| opc::relationship_is(&link.kind, "officeDocument"));
        let Some(main) = mains.next() else {
            return Ok(Registry::default());
        };
        if main.external || mains.next().is_some() {
            return Err("Invalid workbook root relationship.".into());
        }
        opc::resolve_target("", &main.target)?
    };
    let Some((_, relationships)) = document_custom_xml::related(archive, &names, &owner)? else {
        return Ok(Registry::default());
    };
    let mut relationships = relationships
        .into_iter()
        .filter(|link| link.kind == DOCX_RELATIONSHIP);
    let Some(relationship) = relationships.next() else {
        return Ok(Registry::default());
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
    let mut result = Registry::default();
    for element in &root.children {
        if word && element.is(NAMESPACE, "oleOccurrence") {
            let marker = element.attribute_ns("", "marker").filter(|value| office_ole::valid_bookmark(value))
                .ok_or("Invalid DOCX attachment bookmark name.")?;
            if result.ole_occurrences.insert(marker.to_owned(), Occurrence::from_element(element)?).is_some() {
                return Err("Duplicate DOCX attachment bookmark name.".into());
            }
            continue;
        }
        let marker = element
            .attribute_ns("", "marker")
            .filter(|value| {
                if !word {
                    return !value.is_empty()
                        && value.chars().count() <= 31
                        && !value.chars().any(char::is_control);
                }
                value.len() <= 40
                    && value.strip_prefix(BOOKMARK_PREFIX).or_else(|| value.strip_prefix("office_embed_inline_v1_")).is_some_and(|suffix| {
                        !suffix.is_empty() && suffix.bytes().all(|byte| byte.is_ascii_digit())
                    })
            })
            .ok_or("Invalid DOCX embed bookmark name.")?;
        if result.anchors
            .insert(marker.to_owned(), EmbeddedAnchor::from_element(element)?)
            .is_some()
        {
            return Err("Duplicate DOCX embed bookmark name.".into());
        }
    }
    Ok(result)
}
