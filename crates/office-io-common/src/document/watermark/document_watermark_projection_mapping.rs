//! Resolve current OPC, style and note identities without replacing their owners.

use std::collections::BTreeMap;

use crate::conditional_format_xml::{self as native, Element};
use crate::document_custom_xml::{self as opc, CustomXmlRelationship};
use crate::document_watermark;
use crate::document_watermark_package_proof::Part;

use super::styles::Styles;

pub(super) const WORD: &str = document_watermark::WORD_NS;
const REL: &str = document_watermark::REL_NS;

pub(super) fn changed(detail: impl AsRef<str>) -> String {
    format!("DOCX_WATERMARK_PROJECTION_CHANGED: {}", detail.as_ref())
}

pub(super) struct Package<'parts> {
    pub(super) parts: BTreeMap<String, &'parts Part>,
    pub(super) xml: BTreeMap<String, Element>,
    pub(super) relations: BTreeMap<String, Vec<CustomXmlRelationship>>,
    pub(super) styles: Styles,
    pub(super) notes: BTreeMap<(String, String), String>,
    pub(super) main: String,
}

impl<'parts> Package<'parts> {
    pub(super) fn new(parts: &'parts [Part], main: &str) -> Result<Self, String> {
        let mut owners = BTreeMap::new();
        let mut xml = BTreeMap::new();
        let mut relations = BTreeMap::new();
        let mut bytes = 0u64;
        if parts.len() > crate::document_watermark_package_proof::MAX_PARTS + 256 {
            return Err(changed("part budget"));
        }
        for part in parts {
            bytes = bytes
                .checked_add(part.byte_length)
                .filter(|bytes| *bytes <= 256 * 1024 * 1024)
                .ok_or_else(|| changed("package byte budget"))?;
            let key = opc::part_name_key(&part.part_name)?;
            if owners.insert(key.clone(), part).is_some() {
                return Err(changed("ambiguous part name"));
            }
            if let Some(value) = &part.xml {
                xml.insert(key, native::parse(value)?);
                if let Some(owner) = opc::relationship_owner(&part.part_name) {
                    relations.insert(opc::part_name_key(&owner)?, opc::relationships(value)?);
                }
            }
        }
        let main = opc::part_name_key(main)?;
        let resource = |kind: &str| -> Result<Option<&Element>, String> {
            let matches = relations
                .get(&main)
                .into_iter()
                .flatten()
                .filter(|relation| opc::relationship_is(&relation.kind, kind))
                .collect::<Vec<_>>();
            match matches.as_slice() {
                [] => Ok(None),
                [relation] if !relation.external => {
                    let target =
                        opc::part_name_key(&opc::resolve_target(&main, &relation.target)?)?;
                    xml.get(&target)
                        .map(Some)
                        .ok_or_else(|| changed("missing global resource"))
                }
                _ => Err(changed("ambiguous global resource")),
            }
        };
        let styles = Styles::load(resource("styles")?, resource("theme")?)?;
        let mut notes = BTreeMap::new();
        for kind in ["footnote", "endnote"] {
            if let Some(root) = resource(&format!("{kind}s"))? {
                let mut counts = BTreeMap::<String, usize>::new();
                for note in root.children.iter().filter(|node| node.is(WORD, kind)) {
                    let role = note.attribute_ns(WORD, "type").unwrap_or("normal");
                    let id = note
                        .attribute_ns(WORD, "id")
                        .ok_or_else(|| changed("note identity"))?;
                    let index = counts.entry(role.into()).or_default();
                    let token = format!("{kind}:{role}:{index}");
                    *index += 1;
                    if notes.insert((kind.into(), id.into()), token).is_some() {
                        return Err(changed("duplicate note identity"));
                    }
                }
            }
        }
        Ok(Self {
            parts: owners,
            xml,
            relations,
            styles,
            notes,
            main,
        })
    }

    fn relation(&self, owner: &str, id: &str) -> Result<&CustomXmlRelationship, String> {
        let found = self
            .relations
            .get(owner)
            .into_iter()
            .flatten()
            .filter(|relation| relation.id == id)
            .collect::<Vec<_>>();
        match found.as_slice() {
            [relation] => Ok(relation),
            _ => Err(changed("missing or duplicate relationship identity")),
        }
    }

    pub(super) fn target(
        &self,
        owner: &str,
        relation: &CustomXmlRelationship,
    ) -> Result<String, String> {
        if relation.external {
            return Err(changed("external structural owner"));
        }
        opc::part_name_key(&opc::resolve_target(owner, &relation.target)?)
    }
}

pub(super) struct Mapping {
    pub(super) owners: BTreeMap<String, Vec<String>>,
}

fn section_links(node: &Element, output: &mut Vec<BTreeMap<String, String>>) -> Result<(), String> {
    if node.is(WORD, "sectPrChange") {
        return Ok(());
    }
    if node.is(WORD, "sectPr") {
        let mut links = BTreeMap::new();
        for reference in &node.children {
            if reference.namespace != WORD
                || !matches!(
                    reference.name.as_str(),
                    "headerReference" | "footerReference"
                )
            {
                continue;
            }
            let role = reference
                .attribute_ns(WORD, "type")
                .ok_or_else(|| changed("story role"))?;
            let id = reference
                .attribute_ns(REL, "id")
                .ok_or_else(|| changed("story relationship"))?;
            if links
                .insert(format!("{}:{role}", reference.name), id.into())
                .is_some()
            {
                return Err(changed("duplicate story role"));
            }
        }
        output.push(links);
        return Ok(());
    }
    for child in &node.children {
        section_links(child, output)?;
    }
    Ok(())
}

impl Mapping {
    pub(super) fn new(original: &Package<'_>, current: &Package<'_>) -> Result<Self, String> {
        let mut result = Self {
            owners: BTreeMap::from([(original.main.clone(), vec![current.main.clone()])]),
        };
        let mut original_links = Vec::new();
        let mut current_links = Vec::new();
        section_links(
            original
                .xml
                .get(&original.main)
                .ok_or_else(|| changed("original main"))?,
            &mut original_links,
        )?;
        section_links(
            current
                .xml
                .get(&current.main)
                .ok_or_else(|| changed("current main"))?,
            &mut current_links,
        )?;
        if original_links.len() != current_links.len() {
            return Err(changed("section count"));
        }
        for (original_links, current_links) in original_links.iter().zip(&current_links) {
            if original_links.len() != current_links.len() {
                return Err(changed("section story count"));
            }
            for (role, id) in original_links {
                let current_id = current_links
                    .get(role)
                    .ok_or_else(|| changed("section story role"))?;
                let before = original.relation(&original.main, id)?;
                let observed = current.relation(&current.main, current_id)?;
                if before.kind != observed.kind {
                    return Err(changed("story relationship type"));
                }
                result.insert(
                    original.target(&original.main, before)?,
                    current.target(&current.main, observed)?,
                )?;
            }
        }
        for kind in [
            "styles",
            "theme",
            "settings",
            "numbering",
            "footnotes",
            "endnotes",
            "comments",
            "fontTable",
        ] {
            let before = original
                .relations
                .get(&original.main)
                .into_iter()
                .flatten()
                .filter(|relation| opc::relationship_is(&relation.kind, kind))
                .collect::<Vec<_>>();
            let observed = current
                .relations
                .get(&current.main)
                .into_iter()
                .flatten()
                .filter(|relation| opc::relationship_is(&relation.kind, kind))
                .collect::<Vec<_>>();
            if let ([before], [observed]) = (before.as_slice(), observed.as_slice()) {
                result.insert(
                    original.target(&original.main, before)?,
                    current.target(&current.main, observed)?,
                )?;
            } else if !before.is_empty() {
                return Err(changed(format!("global {kind} owner")));
            }
        }
        Ok(result)
    }

    fn insert(&mut self, original: String, current: String) -> Result<(), String> {
        if self
            .owners
            .iter()
            .any(|(owner, targets)| owner != &original && targets.contains(&current))
        {
            return Err(changed(
                "different author owners collapsed into one current owner",
            ));
        }
        let targets = self.owners.entry(original).or_default();
        if !targets.contains(&current) {
            targets.push(current);
        }
        Ok(())
    }

    pub(super) fn tokens(
        &self,
        package: &Package<'_>,
        owner: &str,
        original: bool,
    ) -> Result<BTreeMap<String, String>, String> {
        let mut result = BTreeMap::new();
        for relation in package.relations.get(owner).into_iter().flatten() {
            let target = if relation.external {
                format!("external:{}", relation.target)
            } else {
                let key = package.target(owner, relation)?;
                if original
                    && key
                        == opc::part_name_key(crate::document_watermark_package_proof::PART_NAME)?
                {
                    result.insert(relation.id.clone(), "internal-package-proof".into());
                    continue;
                }
                let part = package
                    .parts
                    .get(&key)
                    .ok_or_else(|| changed(format!("dangling native resource {key}")))?;
                if let Some(signature) = &part.media_signature {
                    format!(
                        "media:{}:{}:{signature}",
                        part.content_type, part.byte_length
                    )
                } else if original && self.owners.contains_key(&key) {
                    format!("owner:{key}")
                } else if let Some((owner, _)) = self
                    .owners
                    .iter()
                    .find(|(_, values)| !original && values.contains(&key))
                {
                    format!("owner:{owner}")
                } else {
                    format!(
                        "xml:{}:{}",
                        part.content_type,
                        package
                            .xml
                            .get(&key)
                            .ok_or_else(|| changed("XML resource"))?
                            .fingerprint()
                    )
                }
            };
            if result
                .insert(relation.id.clone(), format!("{}:{target}", relation.kind))
                .is_some()
            {
                return Err(changed("duplicate relationship ID"));
            }
        }
        Ok(result)
    }

    pub(super) fn rebase(
        &self,
        node: &mut Element,
        original: &Package<'_>,
        current: &Package<'_>,
        owner: &str,
        current_owner: &str,
    ) -> Result<(), String> {
        let before = self.tokens(original, owner, true)?;
        let observed = self.tokens(current, current_owner, false)?;
        fn visit(
            node: &mut Element,
            before: &BTreeMap<String, String>,
            observed: &BTreeMap<String, String>,
            original: &Package<'_>,
            current: &Package<'_>,
        ) -> Result<(), String> {
            for (qualified, value) in &mut node.attrs {
                let namespace = node
                    .attribute_namespaces
                    .get(qualified)
                    .map_or("", String::as_str);
                let local = qualified.rsplit(':').next().unwrap_or(qualified);
                if namespace == REL && matches!(local, "id" | "embed" | "link") {
                    let token = before
                        .get(value)
                        .ok_or_else(|| changed("restored relationship"))?;
                    *value = observed
                        .iter()
                        .find(|(_, candidate)| *candidate == token)
                        .map(|(id, _)| id.clone())
                        .ok_or_else(|| {
                            changed("current relationship for restored author content")
                        })?;
                } else if namespace == WORD
                    && local == "val"
                    && matches!(node.name.as_str(), "pStyle" | "rStyle" | "tblStyle")
                {
                    *value = current.styles.current_id(&original.styles, value)?;
                } else if namespace == WORD
                    && local == "id"
                    && matches!(
                        node.name.as_str(),
                        "footnote" | "footnoteReference" | "endnote" | "endnoteReference"
                    )
                {
                    let kind = if node.name.starts_with("footnote") {
                        "footnote"
                    } else {
                        "endnote"
                    };
                    let token = original
                        .notes
                        .get(&(kind.into(), value.clone()))
                        .ok_or_else(|| changed("restored note identity"))?;
                    *value = current
                        .notes
                        .iter()
                        .find(|(_, candidate)| *candidate == token)
                        .map(|((_, id), _)| id.clone())
                        .ok_or_else(|| changed("current note for restored author content"))?;
                }
            }
            for child in &mut node.children {
                visit(child, before, observed, original, current)?;
            }
            Ok(())
        }
        visit(node, &before, &observed, original, current)
    }
}
