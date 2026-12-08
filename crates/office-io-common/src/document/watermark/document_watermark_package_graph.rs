//! Match native content and every resource edge before restoring old OPC names.

use std::collections::{BTreeMap, BTreeSet};

use quick_xml::Reader;
use quick_xml::events::Event;

use crate::conditional_format_xml::{self as native, Element};
use crate::document_custom_xml as opc;
use crate::document_watermark::{self as watermark, Source};
use crate::document_watermark_package_proof::{self as proof, PackageProof, Part};
use crate::sheet_watermark;

use super::markup;
use super::styles::Styles;
use super::xml::{self, Context};

const WORD: &str = watermark::WORD_NS;
const MAX_CURRENT_BYTES: u64 = 256 * 1024 * 1024;

/// XML evidence and verified media aliases for one atomic temporary package.
/// The existing page-flow/drawing guards still run against that package.
#[derive(Debug)]
#[non_exhaustive]
pub struct VerifiedPackage {
    pub xml_replacements: BTreeMap<String, Vec<u8>>,
    pub binary_aliases: BTreeMap<String, String>,
    pub part_names: BTreeMap<String, String>,
}

struct Graph<'parts> {
    parts: BTreeMap<String, &'parts Part>,
    xml: BTreeMap<String, Element>,
    relationships: BTreeMap<String, Vec<opc::CustomXmlRelationship>>,
    styles: Styles,
    notes: BTreeMap<(String, String), String>,
    main: String,
    proof_part: String,
    source_signature: String,
    fingerprints: BTreeMap<String, String>,
    active: BTreeSet<String>,
    page_borders: bool,
}

fn mismatch(detail: impl AsRef<str>) -> String {
    format!("DOCX_WATERMARK_PACKAGE_NOT_EQUIVALENT: {}", detail.as_ref())
}

fn metadata(node: &Element) -> bool {
    node.is(
        "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
        "coreProperties",
    ) || node.is(
        "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
        "Properties",
    )
}

fn empty_numbering(node: &Element) -> bool {
    node.is(WORD, "numbering") && node.children.is_empty() && markup::plain_container(node, &[])
}

fn automatic_note_paragraph(paragraph: &Element, role: &str) -> bool {
    if !paragraph.is(WORD, "p") || !markup::plain_container(paragraph, &[]) {
        return false;
    }
    let run = match paragraph.children.as_slice() {
        [run] => run,
        [properties, run]
            if properties.is(WORD, "pPr")
                && markup::plain_container(properties, &[])
                && properties.children.len() == 1 =>
        {
            let spacing = &properties.children[0];
            if !spacing.is(WORD, "spacing")
                || !markup::plain_leaf(spacing, &["line", "lineRule"])
                || spacing.attribute_ns(WORD, "line") != Some("240")
                || spacing.attribute_ns(WORD, "lineRule") != Some("auto")
            {
                return false;
            }
            run
        }
        _ => return false,
    };
    run.is(WORD, "r")
        && markup::plain_container(run, &[])
        && run.children.len() == 1
        && run.children[0].is(WORD, role)
        && markup::plain_leaf(&run.children[0], &[])
}

fn automatic_note_part(node: &Element) -> bool {
    let kind = if node.is(WORD, "footnotes") {
        "footnote"
    } else if node.is(WORD, "endnotes") {
        "endnote"
    } else {
        return false;
    };
    if !markup::plain_container(node, &[]) || node.children.is_empty() {
        return false;
    }
    let mut roles = BTreeSet::new();
    node.children.iter().all(|note| {
        let role = note.attribute_ns(WORD, "type");
        note.is(WORD, kind)
            && markup::plain_container(note, &[(WORD, "id"), (WORD, "type")])
            && note
                .attribute_ns(WORD, "id")
                .is_some_and(|id| id.parse::<i32>().is_ok())
            && role.is_some_and(|role| roles.insert(role))
            && matches!(
                note.attribute_ns(WORD, "type"),
                Some("separator" | "continuationSeparator")
            )
            && note.children.len() == 1
            && role.is_some_and(|role| automatic_note_paragraph(&note.children[0], role))
    })
}

fn font_hints(node: &Element) -> bool {
    if !node.is(WORD, "fonts") || !markup::plain_container(node, &[]) {
        return false;
    }
    node.children.iter().all(|font| {
        font.is(WORD, "font")
            && markup::plain_container(font, &[(WORD, "name")])
            && font
                .attribute_ns(WORD, "name")
                .is_some_and(|name| !name.is_empty())
            && font.children.iter().all(|node| {
                if node.namespace != WORD {
                    return false;
                }
                match node.name.as_str() {
                    "sig" => {
                        markup::plain_leaf(node, &["usb0", "usb1", "usb2", "usb3", "csb0", "csb1"])
                    }
                    "panose1" | "charset" | "family" | "notTrueType" | "pitch" | "altName" => {
                        markup::plain_leaf(node, &["val"])
                    }
                    _ => false,
                }
            })
    })
}

fn internal_source(node: &Element) -> bool {
    matches!(
        (node.namespace.as_str(), node.name.as_str()),
        ("urn:office-studio:numbering:1", "officeNumbering")
            | ("urn:office-studio:document-fields:1", "fields")
            | ("urn:office-studio:document-bookmarks:1", "bookmarks")
            | ("urn:office-studio:document-story-owners:1", "stories")
            | ("urn:office-studio:document-tables:1", "tables")
            | (
                "urn:office-studio:document-watermark:1",
                "documentWatermarks"
            )
            | ("urn:office-studio:document-shapes:1", "documentShapes")
            | ("urn:office-studio:content-controls:1", "controls")
    )
}

fn plain_relationships(node: &Element, xml: &str) -> bool {
    let structural = matches!(
        node.namespace.as_str(),
        opc::RELATIONSHIP_NAMESPACE | opc::STRICT_RELATIONSHIP_NAMESPACE
    ) && node.name == "Relationships"
        && markup::plain_container(node, &[])
        && node.children.iter().all(|relationship| {
            relationship.is(&node.namespace, "Relationship")
                && relationship.children.is_empty()
                && markup::plain_container(
                    relationship,
                    &[("", "Id"), ("", "Type"), ("", "Target"), ("", "TargetMode")],
                )
        });
    if !structural {
        return false;
    }
    // The tree does not include markup before/after the root. Keep that
    // envelope from silently losing authored comments or instructions too.
    let mut reader = Reader::from_str(xml);
    loop {
        match reader.read_event() {
            Ok(Event::Comment(_) | Event::PI(_) | Event::DocType(_)) | Err(_) => return false,
            Ok(Event::Eof) => return true,
            Ok(_) => {}
        }
    }
}

impl<'parts> Graph<'parts> {
    fn new(
        parts: &'parts [Part],
        main: &str,
        proof_part: &str,
        source_signature: &str,
    ) -> Result<Self, String> {
        if parts.len() > proof::MAX_PARTS + 256 {
            return Err("DOCX_WATERMARK_PACKAGE_PROOF_INVALID: current part budget".into());
        }
        let mut owners = BTreeMap::new();
        let mut documents = BTreeMap::new();
        let mut relationships = BTreeMap::new();
        let mut total = 0u64;
        let mut store_ids = BTreeSet::new();
        for part in parts {
            let key = opc::part_name_key(&part.part_name)?;
            if owners.insert(key.clone(), part).is_some() {
                return Err("DOCX_WATERMARK_PACKAGE_PROOF_INVALID: aliased current part".into());
            }
            total = total
                .checked_add(part.byte_length)
                .filter(|total| *total <= MAX_CURRENT_BYTES)
                .ok_or("DOCX_WATERMARK_PACKAGE_PROOF_INVALID: current byte budget")?;
            if let Some(xml) = &part.xml {
                if xml.len() > proof::MAX_XML_BYTES || part.media_signature.is_some() {
                    return Err("DOCX_WATERMARK_PACKAGE_PROOF_INVALID: current XML identity".into());
                }
                let root = native::parse(xml)?;
                if part
                    .content_type
                    .eq_ignore_ascii_case(opc::CUSTOM_XML_PROPERTIES_CONTENT_TYPE)
                {
                    let id = opc::properties_store_id(xml)?.to_ascii_lowercase();
                    if !store_ids.insert(id) {
                        return Err(
                            "DOCX_WATERMARK_PACKAGE_PROOF_INVALID: duplicate current bound store"
                                .into(),
                        );
                    }
                }
                if (key == "_rels/.rels" || opc::relationship_owner(&part.part_name).is_some())
                    && (!part
                        .content_type
                        .eq_ignore_ascii_case(opc::RELATIONSHIP_CONTENT_TYPE)
                        || !plain_relationships(&root, xml))
                {
                    return Err(mismatch("unverified relationship markup or content type"));
                }
                if key == "_rels/.rels" {
                    relationships.insert(String::new(), opc::relationships(xml)?);
                } else if let Some(owner) = opc::relationship_owner(&part.part_name) {
                    relationships.insert(opc::part_name_key(&owner)?, opc::relationships(xml)?);
                }
                documents.insert(key, root);
            } else if part.media_signature.is_none() {
                return Err("DOCX_WATERMARK_PACKAGE_PROOF_INVALID: current media identity".into());
            }
        }
        let main = opc::part_name_key(main)?;
        let main_relations = relationships.get(&main).cloned().unwrap_or_default();
        let resource = |kind: &str| -> Result<Option<&Element>, String> {
            let matching = main_relations
                .iter()
                .filter(|relation| opc::relationship_is(&relation.kind, kind))
                .collect::<Vec<_>>();
            match matching.as_slice() {
                [] => Ok(None),
                [relation] if !relation.external => {
                    let key = opc::part_name_key(&opc::resolve_target(&main, &relation.target)?)?;
                    documents
                        .get(&key)
                        .map(Some)
                        .ok_or_else(|| mismatch(format!("missing {kind} resource")))
                }
                _ => Err("DOCX_WATERMARK_PACKAGE_PROOF_INVALID: ambiguous global resource".into()),
            }
        };
        let styles = Styles::load(resource("styles")?, resource("theme")?)?;
        let page_borders = documents.get(&main).is_some_and(|document| {
            document
                .descendants("pgBorders")
                .iter()
                .any(|node| node.is(WORD, "pgBorders"))
        });
        let mut notes = BTreeMap::new();
        for kind in ["footnote", "endnote"] {
            if let Some(root) = resource(&format!("{kind}s"))? {
                let mut counts = BTreeMap::<String, usize>::new();
                for note in root.children.iter().filter(|node| node.is(WORD, kind)) {
                    let id = note
                        .attribute_ns(WORD, "id")
                        .ok_or("DOCX_WATERMARK_PACKAGE_PROOF_INVALID: native note ID")?;
                    let role = note
                        .attribute_ns(WORD, "type")
                        .unwrap_or("normal")
                        .to_owned();
                    let index = counts.entry(role.clone()).or_default();
                    let token = format!("{kind}:{role}:{index}");
                    *index += 1;
                    if notes.insert((kind.into(), id.into()), token).is_some() {
                        return Err(
                            "DOCX_WATERMARK_PACKAGE_PROOF_INVALID: duplicate native note ID".into(),
                        );
                    }
                }
            }
        }
        Ok(Self {
            parts: owners,
            xml: documents,
            relationships,
            styles,
            notes,
            main,
            proof_part: opc::part_name_key(proof_part)?,
            source_signature: source_signature.into(),
            fingerprints: BTreeMap::new(),
            active: BTreeSet::new(),
            page_borders,
        })
    }

    fn optional_relationship(
        &self,
        owner: &str,
        relation: &opc::CustomXmlRelationship,
        key: &str,
    ) -> bool {
        let Some(node) = self.xml.get(key) else {
            return false;
        };
        if opc::relationship_is(&relation.kind, "numbering") && empty_numbering(node) {
            return true;
        }
        if owner == self.main
            && (opc::relationship_is(&relation.kind, "fontTable") && font_hints(node)
                || ["footnotes", "endnotes"]
                    .iter()
                    .any(|kind| opc::relationship_is(&relation.kind, kind))
                    && automatic_note_part(node))
        {
            return true;
        }
        if opc::relationship_is(&relation.kind, "customXmlProps") {
            let source = self.xml.get(owner);
            let has_internal_source =
                owner == self.proof_part || source.is_some_and(internal_source);
            return has_internal_source
                && self.relationships.get(owner).is_some_and(|relationships| {
                    relationships
                        .iter()
                        .filter(|relationship| {
                            opc::relationship_is(&relationship.kind, "customXmlProps")
                        })
                        .count()
                        == 1
                })
                && self.relationships.get(key).is_none_or(Vec::is_empty)
                && node.is(opc::CUSTOM_XML_NAMESPACE, "datastoreItem")
                && markup::plain_container(node, &[(opc::CUSTOM_XML_NAMESPACE, "itemID")])
                && node.children.len() <= 1
                && node.children.iter().all(|node| {
                    node.is(opc::CUSTOM_XML_NAMESPACE, "schemaRefs")
                        && markup::plain_container(node, &[])
                        && node.children.iter().all(|node| {
                            node.is(opc::CUSTOM_XML_NAMESPACE, "schemaRef")
                                && node.children.is_empty()
                                && markup::plain_container(
                                    node,
                                    &[(opc::CUSTOM_XML_NAMESPACE, "uri")],
                                )
                                && node.attribute_ns(opc::CUSTOM_XML_NAMESPACE, "uri")
                                    == source.map(|source| source.namespace.as_str())
                        })
                });
        }
        false
    }

    fn relationship_tokens(&mut self, owner: &str) -> Result<BTreeMap<String, String>, String> {
        let relations = self.relationships.get(owner).cloned().unwrap_or_default();
        let mut result = BTreeMap::new();
        for relation in relations {
            let token = if relation.external {
                format!("{}:external:{}", relation.kind, relation.target)
            } else {
                let target = opc::resolve_target(owner, &relation.target)?;
                let key = opc::part_name_key(&target)?;
                if self.optional_relationship(owner, &relation, &key) {
                    continue;
                }
                format!("{}:internal:{}", relation.kind, self.fingerprint(&key)?)
            };
            if result.insert(relation.id, token).is_some() {
                return Err(
                    "DOCX_WATERMARK_PACKAGE_PROOF_INVALID: duplicate relationship ID".into(),
                );
            }
        }
        Ok(result)
    }

    fn fingerprint(&mut self, key: &str) -> Result<String, String> {
        if key == self.proof_part {
            return Ok(format!("office-proof:{}", self.source_signature));
        }
        if let Some(value) = self.fingerprints.get(key) {
            return Ok(value.clone());
        }
        if self.active.len() >= 128 || !self.active.insert(key.into()) {
            return Err(
                "DOCX_WATERMARK_PACKAGE_PROOF_INVALID: cyclic native dependency graph".into(),
            );
        }
        let part = self
            .parts
            .get(key)
            .ok_or_else(|| mismatch(format!("missing part {key}")))?;
        let mut value = part.content_type.to_ascii_lowercase();
        if let Some(signature) = &part.media_signature {
            value.push_str(&format!(":{}:{signature}", part.byte_length));
        } else if key == "%5bcontent_types%5d.xml" {
            value.push_str(":content-types");
        } else if key == "_rels/.rels" || opc::relationship_owner(&part.part_name).is_some() {
            let owner = if key == "_rels/.rels" {
                String::new()
            } else {
                opc::part_name_key(
                    &opc::relationship_owner(&part.part_name)
                        .ok_or("DOCX_WATERMARK_PACKAGE_PROOF_INVALID: relation owner")?,
                )?
            };
            let mut tokens = self
                .relationship_tokens(&owner)?
                .into_values()
                .collect::<Vec<_>>();
            tokens.sort();
            for token in tokens {
                value.push_str(&format!("{}:{token}", token.len()));
            }
        } else {
            let node = self
                .xml
                .get(key)
                .ok_or("DOCX_WATERMARK_PACKAGE_PROOF_INVALID: missing native XML")?
                .clone();
            if metadata(&node) {
                value.push_str(&format!(":mutable:{}:{}", node.namespace, node.name));
            } else if node.is(WORD, "styles") {
                // Every original style and both effective defaults have already
                // been compared. Word's added latent/UI styles do not replace them.
                value.push_str(":verified-styles");
            } else {
                let relationships = self.relationship_tokens(key)?;
                let context = Context {
                    relationships: &relationships,
                    notes: &self.notes,
                    styles: &self.styles,
                    page_borders: self.page_borders,
                };
                value.push_str(&xml::canonical(&node, &context)?);
                let mut edges = relationships.into_values().collect::<Vec<_>>();
                edges.sort();
                for edge in edges {
                    value.push_str(&format!("{}:{edge}", edge.len()));
                }
            }
        }
        let fingerprint = sheet_watermark::media_fingerprint(value.as_bytes());
        self.active.remove(key);
        self.fingerprints.insert(key.into(), fingerprint.clone());
        Ok(fingerprint)
    }
}

/// Verify native content, effective styles, source identity, media and all OPC
/// edges. A mismatch leaves current Office content authoritative.
pub fn verify(
    proof: &PackageProof,
    current: &[Part],
    main_part: &str,
    source_part: &str,
    proof_part: &str,
    source: &Source,
) -> Result<VerifiedPackage, String> {
    proof.validate()?;
    if proof::source_signature(source)? != proof.source_signature {
        return Err(mismatch("current author source identity"));
    }
    let mut original = Graph::new(
        &proof.parts,
        &proof.main_part,
        proof::PART_NAME,
        &proof.source_signature,
    )?;
    let mut observed = Graph::new(current, main_part, proof_part, &proof.source_signature)?;
    if !original.styles.equivalent(&observed.styles)? {
        return Err(mismatch("effective style/default properties"));
    }
    let original_main = original.main.clone();
    let current_main = observed.main.clone();
    if original.fingerprint(&original_main)? != observed.fingerprint(&current_main)? {
        return Err(mismatch("main content or resource graph"));
    }
    let original_source = opc::part_name_key(&proof.source_part)?;
    let current_source = opc::part_name_key(source_part)?;
    if original.fingerprint(&original_source)? != observed.fingerprint(&current_source)? {
        return Err(mismatch("author envelope"));
    }
    let observed_keys = observed.parts.keys().cloned().collect::<Vec<_>>();
    let mut candidates = BTreeMap::<String, Vec<String>>::new();
    for key in &observed_keys {
        if key == &observed.proof_part {
            continue;
        }
        let fingerprint = observed.fingerprint(key)?;
        candidates.entry(fingerprint).or_default().push(key.clone());
    }
    let mut result = VerifiedPackage {
        xml_replacements: BTreeMap::new(),
        binary_aliases: BTreeMap::new(),
        part_names: BTreeMap::new(),
    };
    let mut used = BTreeSet::new();
    for part in &proof.parts {
        let key = opc::part_name_key(&part.part_name)?;
        result
            .part_names
            .insert(key.clone(), part.part_name.clone());
        let fingerprint = original.fingerprint(&key)?;
        let matching = candidates.get(&fingerprint);
        let selected = matching.and_then(|values| {
            values
                .iter()
                .find(|candidate| *candidate == &key)
                .or_else(|| {
                    if let [candidate] = values.as_slice() {
                        Some(candidate)
                    } else {
                        None
                    }
                })
        });
        let Some(selected) = selected else {
            if part
                .xml
                .as_deref()
                .and_then(|xml| native::parse(xml).ok())
                .is_some_and(|node| empty_numbering(&node))
            {
                result.xml_replacements.insert(
                    key,
                    part.xml
                        .as_ref()
                        .expect("this is an XML part")
                        .as_bytes()
                        .to_vec(),
                );
                continue;
            }
            return Err(mismatch(format!(
                "unmatched native part {}",
                part.part_name
            )));
        };
        used.insert(selected.clone());
        if let Some(xml) = &part.xml {
            let data = if original.xml.get(&key).is_some_and(metadata) {
                observed.parts[selected]
                    .xml
                    .as_deref()
                    .ok_or("DOCX_WATERMARK_PACKAGE_PROOF_INVALID: metadata changed type")?
            } else {
                xml
            };
            result
                .xml_replacements
                .insert(key, data.as_bytes().to_vec());
        } else {
            result
                .binary_aliases
                .insert(key, observed.parts[selected].part_name.clone());
        }
    }
    let mut optional_parts = BTreeSet::new();
    for (owner, relationships) in &observed.relationships {
        for relationship in relationships {
            if !relationship.external {
                let key = opc::part_name_key(&opc::resolve_target(owner, &relationship.target)?)?;
                if observed.optional_relationship(owner, relationship, &key) {
                    optional_parts.insert(key);
                }
            }
        }
        // Word may add a properties edge for one already matched internal
        // source. Its entire new relationship part must be accounted for;
        // arbitrary proof/source outgoing edges are never disposable.
        if (owner == &observed.proof_part
            || used.contains(owner) && observed.xml.get(owner).is_some_and(internal_source))
            && relationships.len() == 1
            && relationships.iter().all(|relationship| {
                !relationship.external
                    && opc::relationship_is(&relationship.kind, "customXmlProps")
                    && opc::resolve_target(owner, &relationship.target)
                        .and_then(|target| opc::part_name_key(&target))
                        .is_ok_and(|key| observed.optional_relationship(owner, relationship, &key))
            })
        {
            optional_parts.insert(opc::part_name_key(&opc::relationship_part(owner))?);
        }
    }
    for key in observed_keys {
        if used.contains(&key) || key == observed.proof_part || key == "%5bcontent_types%5d.xml" {
            continue;
        }
        let node = observed.xml.get(&key);
        if optional_parts.contains(&key)
            || node.is_some_and(|node| metadata(node) || empty_numbering(node))
        {
            continue;
        }
        return Err(mismatch(format!(
            "additional native part {}",
            observed.parts[&key].part_name
        )));
    }
    result.xml_replacements.insert(
        opc::part_name_key(proof::PART_NAME)?,
        proof.to_xml()?.into_bytes(),
    );
    result.part_names.insert(
        opc::part_name_key(proof::PART_NAME)?,
        proof::PART_NAME.into(),
    );
    Ok(result)
}

#[cfg(test)]
#[path = "document_watermark_package_graph_tests.rs"]
mod tests;
