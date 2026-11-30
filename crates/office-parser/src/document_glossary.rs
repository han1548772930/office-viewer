//! Retain the actual Word glossary and every OPC part it addresses.

use std::{cell::RefCell, collections::HashMap, io::Cursor};

use duke_pages::{DocModel, DocModelMetadata, DocumentBlock, OoxmlPackage, OoxmlPart, parse};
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

pub(crate) fn read(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    docx: &OoxmlPackage,
    warnings: &mut Vec<String>,
) -> Result<Option<(native::Package, Vec<GlossaryEntry>)>, String> {
    let names = PackageNames::read(archive)?;
    let owner = main_part(archive, &names)?;
    let Some((_, relationships)) = related(archive, &names, &owner)? else {
        return Ok(None);
    };
    let mut roots = relationships
        .into_iter()
        .filter(|relationship| opc::relationship_is(&relationship.kind, "glossaryDocument"))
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
    let mut entries = Vec::new();
    let package = native::capture_relationships(&owner, vec![root], |path| {
        let mime_type = mime.for_part(path)?;
        let data = bytes(archive, &names, path, native::MAX_PART_BYTES)?
            .ok_or_else(|| format!("Missing related Word glossary part {path:?}"))?;
        if path == glossary {
            validate_glossary_part(&mime_type, &data)?;
            let (text, _, _) = opc::decode_xml_text(&data, native::MAX_PART_BYTES)?;
            entries = read_entries(&text, docx, path, warnings)?;
        }
        let links = related(archive, &names, path)?
            .map(|(_, relationships)| {
                relationships
                    .into_iter()
                    .map(native::Relationship::from)
                    .collect()
            })
            .unwrap_or_default();
        Ok((mime_type, data, links))
    })?;
    Ok(Some((package, entries)))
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
                node.attrs.insert(name, attribute);
            }
        }
    }
    for child in &mut node.children {
        normalize_prefixes(child, prefixes);
    }
}

fn glossary_styles(package: &OoxmlPackage, part: &str) -> parse::ParsedStyleSheet {
    if duke_pages::relationship_target(package, part, "styles").is_none() {
        return parse::parse_style_sheet(package);
    }
    let owners = ["styles", "theme"]
        .into_iter()
        .filter_map(|kind| duke_pages::relationship_target(package, part, kind))
        .chain(std::iter::once(part.to_owned()));
    let mut parts = HashMap::new();
    for owner in owners {
        for name in [&owner, &opc::relationship_part(&owner)] {
            if name != part {
                if let Some(source) = package.parts.get(name) {
                    parts.insert(name.to_owned(), source.clone());
                }
            }
        }
    }
    // Scope style and theme resolution to the glossary's actual relationships.
    let name = "_rels/.rels".to_owned();
    let content = format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="/{}"/></Relationships>"#,
        xml::escape(part)
    );
    parts.insert(name.clone(), OoxmlPart { name, content });
    parse::parse_style_sheet(&OoxmlPackage {
        parts,
        binary_assets: HashMap::new(),
        warnings: Vec::new(),
    })
}

fn read_entries(
    text: &str,
    package: &OoxmlPackage,
    part: &str,
    warnings: &mut Vec<String>,
) -> Result<Vec<GlossaryEntry>, String> {
    let root = xml::parse(text)?;
    let Some(collection) = word(&root, "docParts") else {
        return Ok(Vec::new());
    };
    let context = parse::ParseContext {
        relationships: parse::parse_part_relationships(package, part),
        content_types: parse::parse_content_types(package),
        parts: &package.parts,
        binary_assets: &package.binary_assets,
        style_sheet: glossary_styles(package, part),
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
    let metadata: DocModelMetadata = serde_json::from_str(r#"{"sourceParts":1,"warnings":[],"headerSections":[],"footerSections":[],"paragraphStyles":[]}"#)
        .map_err(|error| error.to_string())?;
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
        let model = DocModel {
            metadata: DocModelMetadata {
                document_id: Some(identity.clone()),
                ..metadata.clone()
            },
            nodes: parse::parse_document_xml(&body.render(), &context),
        };
        let mut document = duke_pages::extract_document_blocks(&model);
        crate::document_shapes::restore_markers(&mut document, &model, &math)?;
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
    Ok(entries)
}
