//! Retain the actual Word glossary and every OPC part it addresses.

use std::{cell::RefCell, collections::HashMap, fmt::Write, io::Cursor};

use duke_pages::{
    DocModel, DocModelMetadata, DocumentBlock, NumberingDefinitionSet, OoxmlPackage, OoxmlPart,
    parse,
};
use office_io_common::{
    conditional_format_xml::{self as xml, Element},
    document_content_controls::{STRICT_WORD_NAMESPACE, WORD_NAMESPACE, validate_glossary_part},
    document_custom_xml as opc, document_drawing_package as native,
};
use serde::Serialize;
use zip::ZipArchive;

use crate::document_custom_xml::{ContentTypes, PackageNames, bytes, main_part, related};
use crate::document_native_xml::standard_word_namespaces;

#[derive(Debug, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct GlossaryEntry {
    id: String,
    native_index: usize,
    name: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    gallery: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    category: Option<String>,
    #[serde(skip_serializing_if = "Option::is_none")]
    description: Option<String>,
    blocks: Vec<DocumentBlock>,
}

#[derive(Default)]
pub(crate) struct GlossaryProjection {
    pub entries: Vec<GlossaryEntry>,
    pub numbering: Option<NumberingDefinitionSet>,
}

pub(crate) fn read(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    docx: &OoxmlPackage,
    field_identities: &HashMap<String, String>,
    warnings: &mut Vec<String>,
) -> Result<Option<(native::Package, GlossaryProjection)>, String> {
    let names = PackageNames::read(archive)?;
    let owner = main_part(archive, &names)?;
    let Some((_, relationships)) = related(archive, &names, &owner)? else {
        return Ok(None);
    };
    let mut roots = relationships
        .iter()
        .filter(|relationship| opc::relationship_is(&relationship.kind, "glossaryDocument"))
        .cloned()
        .map(native::Relationship::from)
        .collect::<Vec<_>>();
    let Some(root) = roots.pop() else {
        return Ok(None);
    };
    if !roots.is_empty() || root.external {
        return Err("The Word document must address one internal glossary".into());
    }
    let glossary = opc::resolve_target(&owner, &root.target)?;
    if opc::part_name_key(&glossary)? == opc::part_name_key(&owner)? {
        return Err("The Word glossary cannot be the main story".into());
    }
    let mime = ContentTypes::read(archive, &names)?;
    let mut projection = GlossaryProjection::default();
    let glossary_key = opc::part_name_key(&glossary)?;
    let package = native::capture_relationships(&owner, vec![root], |path| {
        let mime_type = mime.for_part(path)?;
        let data = bytes(archive, &names, path, native::MAX_PART_BYTES)?
            .ok_or_else(|| format!("Missing related Word glossary part {path:?}"))?;
        if opc::part_name_key(path)? == glossary_key {
            validate_glossary_part(&mime_type, &data)?;
            let (text, _, _) = opc::decode_xml_text(&data, native::MAX_PART_BYTES)?;
            projection = read_entries(&text, docx, path, field_identities, warnings)?;
        }
        let mut links: Vec<native::Relationship> = related(archive, &names, path)?
            .map(|(_, relationships)| {
                relationships
                    .into_iter()
                    .map(native::Relationship::from)
                    .collect()
            })
            .unwrap_or_default();
        if opc::part_name_key(path)? == glossary_key {
            retain_inherited_resources(&owner, &relationships, &mut links)?;
        }
        Ok((mime_type, data, links))
    })?;
    Ok(Some((package, projection)))
}

/// Styles, numbering and themes are selected by relationship type. A
/// fallback used by this catalog becomes an explicit dependency of its
/// retained package, with ownership resolved relative to the main story.
fn retain_inherited_resources(
    owner: &str,
    relationships: &[opc::CustomXmlRelationship],
    glossary: &mut Vec<native::Relationship>,
) -> Result<(), String> {
    for kind in ["styles", "numbering", "theme"] {
        if glossary
            .iter()
            .any(|link| opc::relationship_is(&link.kind, kind))
        {
            continue;
        }
        let Some(link) = relationships
            .iter()
            .find(|link| !link.external && opc::relationship_is(&link.kind, kind))
        else {
            continue;
        };
        let target = opc::resolve_target(owner, &link.target)?;
        let mut sequence = 0;
        let id = loop {
            let id = format!("rIdOfficeInheritedGlossary{kind}{sequence}");
            if glossary.iter().all(|link| link.id != id) {
                break id;
            }
            sequence += 1;
        };
        glossary.push(native::Relationship {
            id,
            kind: link.kind.clone(),
            target: format!("/{target}"),
            external: false,
        });
    }
    Ok(())
}

fn word<'a>(node: &'a Element, name: &str) -> Option<&'a Element> {
    node.children.iter().find(|item| {
        item.name == name
            && matches!(
                item.namespace.as_str(),
                WORD_NAMESPACE | STRICT_WORD_NAMESPACE
            )
    })
}

fn value(node: &Element) -> Option<String> {
    node.attribute_ns(WORD_NAMESPACE, "val")
        .or_else(|| node.attribute_ns(STRICT_WORD_NAMESPACE, "val"))
        .filter(|text| !text.trim().is_empty())
        .map(str::to_owned)
}

fn normalize_prefixes(node: &mut Element, prefixes: &HashMap<String, String>) {
    if let Some(prefix) = prefixes.get(&node.namespace) {
        node.qualified_name = format!("{prefix}:{}", node.name);
    }
    let names = node
        .attribute_namespaces
        .iter()
        .filter_map(|(key, namespace)| prefixes.get(namespace).map(|prefix| (key.clone(), prefix)))
        .collect::<Vec<_>>();
    for (key, prefix) in names {
        let local = key.rsplit(':').next().unwrap_or(&key);
        let name = format!("{prefix}:{local}");
        if name != key {
            if let Some(attribute) = node.attrs.remove(&key) {
                node.attrs.insert(name.clone(), attribute);
                if let Some(namespace) = node.attribute_namespaces.remove(&key) {
                    node.attribute_namespaces.insert(name, namespace);
                }
            }
        }
    }
    for child in &mut node.children {
        normalize_prefixes(child, prefixes);
    }
}

const PACKAGE_REL_NAMESPACE: &str = "http://schemas.openxmlformats.org/package/2006/relationships";

fn glossary_resources(package: &OoxmlPackage, part: &str) -> OoxmlPackage {
    // Scope Duke's document resource lookup to this glossary. The document
    // resources provide the existing fallback if the glossary omits a kind.
    let mut parts = HashMap::new();
    let mut binary_assets = HashMap::new();
    let mut relationships = format!(r#"<Relationships xmlns="{PACKAGE_REL_NAMESPACE}">"#);
    for (index, kind) in ["styles", "theme", "numbering"].into_iter().enumerate() {
        let owner = duke_pages::relationship_target(package, part, kind)
            .unwrap_or_else(|| duke_pages::related_document_part_name(package, kind));
        if let Some(resource) = package.parts.get(&owner) {
            parts.insert(owner.clone(), resource.clone());
            let _ = write!(
                relationships,
                r#"<Relationship Id="rId{index}" Type="{}/{kind}" Target="/{}"/>"#,
                native::REL_NS,
                xml::escape(&owner),
            );
            if kind == "numbering" {
                if let Some(rels) = package.parts.get(&opc::relationship_part(&owner)) {
                    parts.insert(rels.name.clone(), rels.clone());
                }
                for target in parse::parse_part_relationships(package, &owner).into_values() {
                    if let Some(bytes) = package.binary_assets.get(&target) {
                        binary_assets.entry(target).or_insert_with(|| bytes.clone());
                    }
                }
            }
        }
    }
    relationships.push_str("</Relationships>");
    let name = opc::relationship_part(part);
    parts.insert(
        name.clone(),
        OoxmlPart {
            name,
            content: relationships,
        },
    );
    let name = "_rels/.rels".to_owned();
    let content = format!(
        r#"<Relationships xmlns="{PACKAGE_REL_NAMESPACE}"><Relationship Id="rId1" Type="{}/officeDocument" Target="/{}"/></Relationships>"#,
        native::REL_NS,
        xml::escape(part)
    );
    parts.insert(name.clone(), OoxmlPart { name, content });
    OoxmlPackage {
        parts,
        binary_assets,
        warnings: Vec::new(),
    }
}

fn read_entries(
    text: &str,
    package: &OoxmlPackage,
    part: &str,
    field_identities: &HashMap<String, String>,
    warnings: &mut Vec<String>,
) -> Result<GlossaryProjection, String> {
    let root = xml::parse(text)?;
    let Some(collection) = word(&root, "docParts") else {
        return Ok(GlossaryProjection::default());
    };
    let resources = glossary_resources(package, part);
    let content_types = parse::parse_content_types(package);
    let style_sheet = parse::parse_style_sheet(&resources);
    let numbering = parse::parse_numbering_definitions(&resources, &content_types);
    let context = parse::ParseContext {
        relationships: parse::parse_part_relationships(package, part),
        content_types,
        parts: &package.parts,
        binary_assets: &package.binary_assets,
        style_sheet,
        warnings: RefCell::new(Vec::new()),
    };
    let mut entries = Vec::new();
    let namespaces = standard_word_namespaces();
    let mut prefixes = namespaces
        .iter()
        .map(|(prefix, namespace)| (namespace.clone(), prefix.clone()))
        .collect::<HashMap<_, _>>();
    prefixes.insert(STRICT_WORD_NAMESPACE.into(), "w".into());
    prefixes.insert(native::STRICT_REL_NS.into(), "r".into());
    prefixes.insert(
        office_io_common::document_math_source::STRICT_OMML_NAMESPACE.into(),
        "m".into(),
    );
    let mut metadata: DocModelMetadata = serde_json::from_str(r#"{"sourceParts":1,"warnings":[],"headerSections":[],"footerSections":[],"paragraphStyles":[]}"#)
        .map_err(|error| error.to_string())?;
    metadata.default_paragraph_style_id = context.style_sheet.default_paragraph_style_id.clone();
    metadata.paragraph_styles = context.style_sheet.paragraph_styles.clone();
    metadata.numbering_definitions = numbering;
    metadata.source_part_names = Some(std::collections::BTreeMap::from([(
        "document".into(),
        part.into(),
    )]));
    for (index, item) in collection.children.iter().enumerate() {
        let Some(properties) = word(item, "docPartPr") else {
            continue;
        };
        let Some(name) = word(properties, "name").and_then(value) else {
            continue;
        };
        let Some(body) = word(item, "docPartBody") else {
            continue;
        };
        if word(properties, "types").is_some_and(|types| {
            !types.children.is_empty()
                && types.children.iter().all(|child| {
                    child.name == "type" && value(child).as_deref() == Some("bbPlcHdr")
                })
        }) {
            continue;
        }
        let category = word(properties, "category");
        let identity = format!("glossary-entry-{}", index + 1);
        let mut body = body.clone();
        for owner in [item, collection, &root] {
            for (key, value) in owner
                .attrs
                .iter()
                .filter(|(key, _)| *key == "xmlns" || key.starts_with("xmlns:"))
            {
                body.attrs
                    .entry(key.clone())
                    .or_insert_with(|| value.clone());
            }
        }
        body.name = "body".into();
        normalize_prefixes(&mut body, &prefixes);
        for (prefix, namespace) in &namespaces {
            body.attrs
                .insert(format!("xmlns:{prefix}"), namespace.clone());
        }
        let math = crate::document_shapes::project_glossary_equations(&mut body, part)?;
        metadata.document_id = Some(identity.clone());
        let model = DocModel {
            metadata,
            nodes: parse::parse_document_xml(&body.render(), &context),
        };
        let mut document = duke_pages::extract_document_blocks(&model);
        let fields =
            crate::document_text_fields::restore(&mut document, &model, field_identities);
        warnings.extend(fields.warnings);
        crate::document_shapes::restore_markers(&mut document, &model, &math)?;
        metadata = model.metadata;
        warnings.extend(math.warnings);
        entries.push(GlossaryEntry {
            id: identity,
            native_index: index,
            name,
            gallery: category
                .and_then(|node| word(node, "gallery"))
                .and_then(value),
            category: category.and_then(|node| word(node, "name")).and_then(value),
            description: word(properties, "description").and_then(value),
            blocks: document.blocks,
        });
    }
    warnings.extend(context.warnings.into_inner());
    Ok(GlossaryProjection {
        entries,
        numbering: metadata.numbering_definitions,
    })
}
