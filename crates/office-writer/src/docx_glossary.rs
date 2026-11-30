//! Publish the retained glossary as a real Word part. Each original XML or
//! media payload keeps its relationship IDs under the new package names.

use std::collections::{BTreeMap, BTreeSet};

use office_io_common::{
    conditional_format_xml as native_xml,
    document_content_controls::{
        GLOSSARY_CONTENT_TYPE, GLOSSARY_RELATIONSHIP, WORD_NAMESPACE, validate_glossary_part,
    },
    document_custom_xml as opc, document_drawing_package as native,
    document_table_source::TABLE_SOURCE_NAMESPACE,
};
use serde_json::Value;

use super::{
    CONTENT_NAMESPACES, REL_NUMBERING, REL_STYLES, REL_THEME, WriteContext, get, xml_attribute,
};
use crate::ExportError;

#[path = "docx_glossary_resources.rs"]
mod resources;

const GLOSSARY_PART: &str = "word/glossary/document.xml";

fn edited_entries(model: &Value) -> Result<Option<&[Value]>, ExportError> {
    let metadata = get(model, "metadata");
    if get(metadata, "documentGlossaryModified").as_bool() != Some(true) {
        return Ok(None);
    }
    get(metadata, "documentGlossaryEntries")
        .as_array()
        .map(|entries| Some(entries.as_slice()))
        .ok_or_else(|| ExportError::invalid("Edited Word glossary has no entry list"))
}

pub(super) fn authored_block_groups(model: &Value) -> Result<Vec<&[Value]>, ExportError> {
    edited_entries(model)?
        .into_iter()
        .flatten()
        .filter(|entry| get(entry, "nativeIndex").is_null())
        .map(|entry| {
            get(entry, "blocks")
                .as_array()
                .filter(|blocks| !blocks.is_empty())
                .map(Vec::as_slice)
                .ok_or_else(|| {
                    ExportError::invalid("Authored Word glossary entry requires document blocks")
                })
        })
        .collect()
}

#[derive(Default)]
struct RestoredGlossary {
    bytes: Vec<u8>,
    resources: resources::Resources,
    has_theme: bool,
    highest_relationship: u32,
}

fn restore(
    context: &mut WriteContext<'_>,
    source: &Value,
    has_authored_entries: bool,
) -> Result<RestoredGlossary, ExportError> {
    let source = serde_json::from_value::<native::Package>(source.clone())
        .map_err(|error| ExportError::invalid(format!("Invalid Word glossary package: {error}")))?;
    source.validate().map_err(ExportError::invalid)?;
    let [root] = source.relationships.as_slice() else {
        return Err(ExportError::invalid(
            "The Word glossary needs one root relationship",
        ));
    };
    if root.external || !opc::relationship_is(&root.kind, "glossaryDocument") {
        return Err(ExportError::invalid(
            "The Word glossary relationship must be internal",
        ));
    }
    let root_part = opc::resolve_target(&source.owner_part, &root.target)
        .and_then(|name| opc::part_name_key(&name))
        .map_err(ExportError::invalid)?;
    let mut destinations = BTreeMap::new();
    for (index, part) in source.parts.iter().enumerate() {
        let key = opc::part_name_key(&part.part_name).map_err(ExportError::invalid)?;
        let name = if key == root_part {
            GLOSSARY_PART.to_owned()
        } else {
            let basename = part.part_name.rsplit('/').next().unwrap_or("resource");
            let extension = basename
                .rsplit_once('.')
                .map_or("", |(_, extension)| extension);
            let path = format!("word/glossary/resources/part-{index:04}");
            if extension.is_empty() {
                path
            } else {
                format!("{path}.{extension}")
            }
        };
        destinations.insert(key, name);
    }
    let mut result = RestoredGlossary::default();
    let mut styles = None;
    let mut numbering = None;
    let mut theme = None;
    if has_authored_entries {
        let part = source
            .parts
            .iter()
            .find(|part| opc::part_name_key(&part.part_name).is_ok_and(|name| name == root_part))
            .ok_or_else(|| ExportError::invalid("Missing Word glossary document part"))?;
        for link in &part.relationships {
            let target = if opc::relationship_is(&link.kind, "styles") {
                &mut styles
            } else if opc::relationship_is(&link.kind, "numbering") {
                &mut numbering
            } else if opc::relationship_is(&link.kind, "theme") {
                &mut theme
            } else {
                continue;
            };
            let key = opc::resolve_target(&part.part_name, &link.target)
                .and_then(|name| opc::part_name_key(&name))
                .map_err(ExportError::invalid)?;
            if link.external || key == root_part || target.replace(key).is_some() {
                return Err(ExportError::invalid("Invalid Word glossary resource owner"));
            }
        }
        if styles.is_some() && (styles == numbering || styles == theme)
            || numbering.is_some() && numbering == theme
        {
            return Err(ExportError::invalid(
                "Word glossary styles and numbering require separate parts",
            ));
        }
    }
    for part in &source.parts {
        let key = opc::part_name_key(&part.part_name).map_err(ExportError::invalid)?;
        let output = &destinations[&key];
        let data = native::decode(&part.data_base64).map_err(ExportError::invalid)?;
        if key == root_part {
            validate_glossary_part(&part.content_type, &data).map_err(ExportError::invalid)?;
            result.bytes = data;
        } else if styles.as_ref() == Some(&key) || numbering.as_ref() == Some(&key) {
            let resource = resources::Part {
                path: output.clone(),
                content_type: part.content_type.clone(),
                bytes: data,
            };
            if styles.as_ref() == Some(&key) {
                result.resources.styles = Some(resource);
            } else {
                result.resources.numbering = Some(resource);
            }
        } else {
            if theme.as_ref() == Some(&key) {
                result.resources.original_theme = Some(resources::theme_fingerprint(&data)?);
            }
            context
                .package
                .add_binary(output, &part.content_type, data)?;
        }
        for link in &part.relationships {
            if key == root_part {
                result.has_theme |= opc::relationship_is(&link.kind, "theme");
                if let Some(index) = link
                    .id
                    .strip_prefix("rId")
                    .and_then(|value| value.parse::<u32>().ok())
                {
                    result.highest_relationship = result.highest_relationship.max(index);
                }
            }
            let target = if link.external {
                link.target.clone()
            } else {
                let key = opc::resolve_target(&part.part_name, &link.target)
                    .and_then(|name| opc::part_name_key(&name))
                    .map_err(ExportError::invalid)?;
                let target = destinations
                    .get(&key)
                    .ok_or_else(|| ExportError::invalid("Missing Word glossary resource"))?;
                format!("/{target}")
            };
            context.package.add_relationship(
                Some(output),
                &link.id,
                &link.kind,
                &target,
                link.external,
            )?;
        }
    }
    Ok(result)
}

fn word_gallery(value: &str) -> Option<&'static str> {
    let key = value
        .chars()
        .filter(|c| !c.is_whitespace() && !matches!(c, '-' | '_'))
        .flat_map(char::to_lowercase)
        .collect::<String>();
    let canonical = match key.as_str() {
        "" | "quickparts" => "docparts",
        "autotext" => "autotxt",
        "coverpages" => "coverpg",
        "equations" => "eq",
        "footers" => "ftrs",
        "headers" => "hdrs",
        "pagenumbers" => "pgnum",
        "tables" => "tbls",
        value => value,
    };
    [
        "placeholder",
        "any",
        "default",
        "docParts",
        "coverPg",
        "eq",
        "ftrs",
        "hdrs",
        "pgNum",
        "tbls",
        "watermarks",
        "autoTxt",
        "txtBox",
        "pgNumT",
        "pgNumB",
        "pgNumMargins",
        "tblOfContents",
        "bib",
        "custQuickParts",
        "custCoverPg",
        "custEq",
        "custFtrs",
        "custHdrs",
        "custPgNum",
        "custTbls",
        "custWatermarks",
        "custAutoTxt",
        "custTxtBox",
        "custPgNumT",
        "custPgNumB",
        "custPgNumMargins",
        "custTblOfContents",
        "custBib",
        "custom1",
        "custom2",
        "custom3",
        "custom4",
        "custom5",
    ]
    .into_iter()
    .find(|gallery| gallery.eq_ignore_ascii_case(canonical))
}

fn entry_name(entry: &Value) -> Result<&str, ExportError> {
    get(entry, "name")
        .as_str()
        .filter(|value| !value.trim().is_empty() && value.len() <= 16_384)
        .ok_or_else(|| ExportError::invalid("Word glossary entry requires a valid name"))
}

fn author_entry(
    context: &mut WriteContext<'_>,
    entry: &Value,
    word_namespace: &str,
) -> Result<native_xml::Element, ExportError> {
    let name = xml_attribute(entry_name(entry)?);
    let authored_gallery = get(entry, "gallery").as_str().unwrap_or("docParts");
    let gallery = word_gallery(authored_gallery).ok_or_else(|| {
        ExportError::invalid(format!(
            "Word glossary gallery is unknown: {authored_gallery:?}"
        ))
    })?;
    let category = xml_attribute(get(entry, "category").as_str().unwrap_or("General"));
    let blocks = get(entry, "blocks")
        .as_array()
        .ok_or_else(|| ExportError::invalid("Word glossary entry has no content"))?;
    let contents = context.blocks(blocks, None)?;
    let namespaces = CONTENT_NAMESPACES.replace(WORD_NAMESPACE, word_namespace);
    let xml = format!(
        r#"<w:docPart {namespaces} xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:ov="{TABLE_SOURCE_NAMESPACE}" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" mc:Ignorable="ov w14 w15"><w:docPartPr><w:name w:val="{name}"/><w:category><w:name w:val="{category}"/><w:gallery w:val="{gallery}"/></w:category></w:docPartPr><w:docPartBody>{contents}</w:docPartBody></w:docPart>"#
    );
    native_xml::parse(&xml).map_err(ExportError::invalid)
}

fn word_child_mut<'a>(
    node: &'a mut native_xml::Element,
    namespace: &str,
    name: &str,
) -> Option<&'a mut native_xml::Element> {
    node.children
        .iter_mut()
        .find(|child| child.is(namespace, name))
}

fn rename_part(
    part: &mut native_xml::Element,
    name: &str,
    namespace: &str,
) -> Result<(), ExportError> {
    let native_name = word_child_mut(part, namespace, "docPartPr")
        .and_then(|properties| word_child_mut(properties, namespace, "name"))
        .ok_or_else(|| {
            ExportError::invalid("The original Word glossary entry has no editable name")
        })?;
    let key = native_name
        .attribute_namespaces
        .iter()
        .find(|(key, ns)| *ns == namespace && key.rsplit(':').next() == Some("val"))
        .map(|(key, _)| key.clone())
        .ok_or_else(|| {
            ExportError::invalid("The original Word glossary name has no native value")
        })?;
    native_name.set_attr_ns(namespace, &key, name);
    Ok(())
}

fn edit_native(
    context: &mut WriteContext<'_>,
    source: &RestoredGlossary,
    model: &Value,
    entries: &[Value],
) -> Result<EditedGlossary, ExportError> {
    let managed = get(get(model, "metadata"), "documentGlossaryNativeIndices")
        .as_array()
        .into_iter()
        .flatten()
        .map(|value| {
            value
                .as_u64()
                .and_then(|index| usize::try_from(index).ok())
                .ok_or_else(|| ExportError::invalid("Invalid native Word glossary index"))
        })
        .collect::<Result<BTreeSet<_>, _>>()?;
    let mut native_entries = BTreeMap::new();
    let mut authored = Vec::new();
    for entry in entries {
        let index = get(entry, "nativeIndex");
        if index.is_null() {
            authored.push(entry);
        } else {
            let index = index
                .as_u64()
                .and_then(|index| usize::try_from(index).ok())
                .filter(|index| managed.contains(index))
                .ok_or_else(|| ExportError::invalid("Edited glossary entry has no native owner"))?;
            if native_entries.insert(index, entry_name(entry)?).is_some() {
                return Err(ExportError::invalid("Duplicate native Word glossary entry"));
            }
        }
    }
    let mut root = if source.bytes.is_empty() {
        native_xml::parse(&format!(
            r#"<w:glossaryDocument xmlns:w="{WORD_NAMESPACE}"><w:docParts/></w:glossaryDocument>"#
        ))
    } else {
        opc::decode_xml_text(&source.bytes, native::MAX_PART_BYTES)
            .and_then(|(text, _, _)| native_xml::parse(&text))
    }
    .map_err(ExportError::invalid)?;
    let namespace = root.namespace.clone();
    if word_child_mut(&mut root, &namespace, "docParts").is_none() {
        let prefix = root
            .qualified_name
            .split_once(':')
            .map(|(prefix, _)| prefix);
        let collection = prefix.map_or_else(
            || native_xml::Element::new(&namespace, "docParts"),
            |prefix| native_xml::Element::prefixed(&namespace, prefix, "docParts"),
        );
        root.push(collection);
    }
    let parts = word_child_mut(&mut root, &namespace, "docParts")
        .ok_or_else(|| ExportError::invalid("Word glossary has no writable collection"))?;
    for index in &managed {
        if !parts
            .children
            .get(*index)
            .is_some_and(|part| part.is(&namespace, "docPart"))
        {
            return Err(ExportError::invalid(
                "Managed glossary entry no longer addresses a native Word part",
            ));
        }
    }
    let mut updated = Vec::with_capacity(parts.children.len() + authored.len());
    for (index, native) in parts.children.iter().enumerate() {
        if managed.contains(&index) {
            if let Some(name) = native_entries.get(&index) {
                let mut native = native.clone();
                rename_part(&mut native, name, &namespace)?;
                updated.push(native);
            }
        } else {
            updated.push(native.clone());
        }
    }
    let first_authored = updated.len();
    let mut theme_relationship = None;
    if !authored.is_empty() {
        let next = source
            .highest_relationship
            .checked_add(1)
            .ok_or_else(|| ExportError::invalid("Word glossary relationship ID overflow"))?;
        let owner = std::mem::replace(&mut context.relationship_owner, GLOSSARY_PART.to_owned());
        let prior_relationship = std::mem::replace(&mut context.next_relationship, next);
        let tables = std::mem::take(&mut context.tables);
        let generated = (|| {
            if source.resources.styles.is_none() {
                let target = format!("/{}", source.resources.styles_path());
                context.relationship(REL_STYLES, &target, false)?;
            }
            if source.resources.numbering.is_none() {
                let target = format!("/{}", source.resources.numbering_path());
                context.relationship(REL_NUMBERING, &target, false)?;
            }
            authored
                .into_iter()
                .map(|entry| author_entry(context, entry, &namespace))
                .collect::<Result<Vec<_>, _>>()
        })();
        if !source.has_theme {
            theme_relationship = Some(format!("rId{}", context.next_relationship));
        }
        context.tables = tables;
        context.next_relationship = prior_relationship;
        context.relationship_owner = owner;
        updated.extend(generated?);
    }
    parts.replace_children(|_| true, updated);
    Ok(EditedGlossary {
        root,
        first_authored,
        theme_relationship,
    })
}

struct EditedGlossary {
    root: native_xml::Element,
    first_authored: usize,
    theme_relationship: Option<String>,
}

enum GlossaryDocument {
    Original(Vec<u8>),
    Edited(EditedGlossary),
}

pub(super) struct PendingGlossary {
    document: GlossaryDocument,
    resources: resources::Resources,
}

pub(super) fn prepare(
    context: &mut WriteContext<'_>,
    model: &Value,
) -> Result<Option<PendingGlossary>, ExportError> {
    let source = get(get(get(model, "metadata"), "source"), "nativeGlossary");
    let entries = edited_entries(model)?;
    if source.is_null() && entries.is_none_or(<[Value]>::is_empty) {
        return Ok(None);
    }
    let has_authored_entries = entries.is_some_and(|entries| {
        entries
            .iter()
            .any(|entry| get(entry, "nativeIndex").is_null())
    });
    let source = if source.is_null() {
        RestoredGlossary::default()
    } else {
        restore(context, source, has_authored_entries)?
    };
    let document = if let Some(entries) = entries {
        GlossaryDocument::Edited(edit_native(context, &source, model, entries)?)
    } else {
        GlossaryDocument::Original(source.bytes)
    };
    context.relationship(GLOSSARY_RELATIONSHIP, "glossary/document.xml", false)?;
    Ok(Some(PendingGlossary {
        document,
        resources: source.resources,
    }))
}

impl PendingGlossary {
    pub(super) fn write(
        self,
        package: &mut crate::opc::Package,
        styles: &str,
        numbering: &str,
        document_theme: Option<&str>,
    ) -> Result<(), ExportError> {
        let bytes = match self.document {
            GlossaryDocument::Original(bytes) => bytes,
            GlossaryDocument::Edited(mut edited) => {
                let namespace = edited.root.namespace.clone();
                let parts =
                    word_child_mut(&mut edited.root, &namespace, "docParts").ok_or_else(|| {
                        ExportError::invalid("Word glossary has no writable collection")
                    })?;
                self.resources.write(
                    package,
                    &mut parts.children[edited.first_authored..],
                    styles,
                    numbering,
                    document_theme,
                )?;
                if document_theme.is_some()
                    && let Some(id) = edited.theme_relationship
                {
                    package.add_relationship(
                        Some(GLOSSARY_PART),
                        &id,
                        REL_THEME,
                        "/word/theme/theme1.xml",
                        false,
                    )?;
                }
                edited
                    .root
                    .validate_fragment()
                    .map_err(ExportError::invalid)?;
                edited.root.render().into_bytes()
            }
        };
        package.add_binary(GLOSSARY_PART, GLOSSARY_CONTENT_TYPE, bytes)
    }
}
