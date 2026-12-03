use crate::error::ExportError;
use crate::xml;
use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::io::Cursor;
use zip::write::FileOptions;

#[derive(Debug, Clone)]
struct Relationship {
    id: String,
    kind: String,
    target: String,
    external: bool,
}
pub(crate) struct XmlPartSnapshot {
    directory: String,
    content_type: String,
    bytes: Vec<u8>,
    relationships: Vec<Relationship>,
    preserved_relationships: Option<Vec<u8>>,
}

#[derive(Debug, Default)]
pub(crate) struct Package {
    parts: BTreeMap<String, (String, Vec<u8>)>,
    part_keys: BTreeSet<String>,
    part_names: BTreeMap<String, String>,
    relationships: HashMap<Option<String>, Vec<Relationship>>,
    preserved_relationships: HashMap<Option<String>, BTreeSet<String>>,
}

impl Package {
    pub(crate) fn new() -> Self {
        Self::default()
    }

    pub(crate) fn contains_part(&self, path: &str) -> bool {
        office_io_common::document_custom_xml::part_name_key(path.trim_start_matches('/'))
            .is_ok_and(|key| self.part_keys.contains(&key))
    }
    /// Borrow current XML bytes; graph guards need no copy of an entire part.
    pub(crate) fn xml_parts(&self) -> impl Iterator<Item = (&str, &str, &[u8])> {
        self.parts
            .iter()
            .filter(|(_, (kind, _))| {
                kind.eq_ignore_ascii_case("application/xml")
                    || kind.eq_ignore_ascii_case("text/xml")
                    || kind.to_ascii_lowercase().ends_with("+xml")
            })
            .map(|(name, (kind, bytes))| (name.as_str(), kind.as_str(), bytes.as_slice()))
    }
    /// A package proof hashes binary resources and retains XML from the same
    /// current package. Borrowing avoids cloning media into its control DTO.
    pub(crate) fn proof_parts(&self) -> impl Iterator<Item = (&str, &str, &[u8])> {
        self.parts
            .iter()
            .map(|(name, (kind, bytes))| (name.as_str(), kind.as_str(), bytes.as_slice()))
    }
    /// Include generated relationship XML before finish consumes the package.
    /// Preserved owners are already present in proof_parts and are not repeated.
    pub(crate) fn proof_relationships(
        &self,
    ) -> impl Iterator<Item = Result<(String, String), ExportError>> + '_ {
        self.relationships.iter().map(|(owner, entries)| {
            let name = owner
                .as_ref()
                .map(|key| {
                    self.part_names.get(key).map(String::as_str).ok_or_else(|| {
                        ExportError::invalid(format!("missing OPC relationship owner: {key}"))
                    })
                })
                .transpose()?;
            Ok((relationship_path(name), relationship_xml(entries)))
        })
    }
    pub(crate) fn xml_bytes(&self, path: &str) -> Result<Option<&[u8]>, ExportError> {
        let key = office_io_common::document_custom_xml::part_name_key(path)
            .map_err(ExportError::invalid)?;
        let Some(name) = self.part_names.get(&key) else {
            return Ok(None);
        };
        let Some((kind, bytes)) = self.parts.get(name) else {
            return Ok(None);
        };
        if !kind.eq_ignore_ascii_case("application/xml")
            && !kind.eq_ignore_ascii_case("text/xml")
            && !kind.to_ascii_lowercase().ends_with("+xml")
        {
            return Err(ExportError::invalid("XML dependency requires an XML part"));
        }
        Ok(Some(bytes))
    }
    /// Generated relationships are serialized with exactly the same writer
    /// used by finish. Preserved owners expose their real mixed XML content.
    pub(crate) fn relationships_xml(&self, owner: &str) -> Result<Option<String>, ExportError> {
        use office_io_common::document_custom_xml as opc;
        let key = opc::part_name_key(owner).map_err(ExportError::invalid)?;
        if self
            .preserved_relationships
            .contains_key(&Some(key.clone()))
        {
            let path = opc::relationship_part(owner);
            let bytes = self.xml_bytes(&path)?.ok_or_else(|| {
                ExportError::invalid("Preserved XML dependency relationships are missing")
            })?;
            return Ok(Some(
                opc::decode_xml(bytes).map_err(ExportError::invalid)?.0,
            ));
        }
        Ok(self
            .relationships
            .get(&Some(key))
            .map(|relationships| relationship_xml(relationships)))
    }
    pub(crate) fn drawing_dependencies(
        &self,
        owner: &str,
        drawing: &office_io_common::conditional_format_xml::Element,
    ) -> Result<office_io_common::document_drawing_package::Package, ExportError> {
        use office_io_common::{document_custom_xml as opc, document_drawing_package as native};
        let relationships = |path: &str| -> Result<Vec<native::Relationship>, String> {
            let key = opc::part_name_key(path)?;
            if self
                .preserved_relationships
                .contains_key(&Some(key.clone()))
            {
                let relation_path = opc::relationship_part(path);
                let relation_key = opc::part_name_key(&relation_path)?;
                let name = self
                    .part_names
                    .get(&relation_key)
                    .ok_or("Native dependency relationship part is missing")?;
                let (_, bytes) = self
                    .parts
                    .get(name)
                    .ok_or("Native dependency relationship part is missing")?;
                let (text, _, _) = opc::decode_xml(bytes)?;
                return Ok(opc::relationships(&text)?
                    .into_iter()
                    .map(native::Relationship::from)
                    .collect());
            }
            Ok(self
                .relationships
                .get(&Some(key))
                .into_iter()
                .flatten()
                .map(|relation| native::Relationship {
                    id: relation.id.clone(),
                    kind: relation.kind.clone(),
                    target: relation.target.clone(),
                    external: relation.external,
                })
                .collect())
        };
        native::capture(
            owner,
            drawing,
            &relationships(owner).map_err(ExportError::invalid)?,
            |path| {
                let key = opc::part_name_key(path)?;
                let name = self
                    .part_names
                    .get(&key)
                    .ok_or_else(|| format!("Native drawing dependency is missing: {path}"))?;
                let (mime, bytes) = self
                    .parts
                    .get(name)
                    .ok_or_else(|| format!("Native drawing dependency is missing: {path}"))?;
                Ok((mime.clone(), bytes.clone(), relationships(name)?))
            },
        )
        .map_err(ExportError::invalid)
    }
    pub(crate) fn materialize_drawing_dependencies(
        &mut self,
        owner: &str,
        drawing: &mut office_io_common::conditional_format_xml::Element,
        source: &office_io_common::document_drawing_package::Package,
        prefix: &str,
        id_prefix: &str,
    ) -> Result<office_io_common::document_drawing_package::Package, ExportError> {
        use office_io_common::{document_custom_xml as opc, document_drawing_package as native};
        source.validate().map_err(ExportError::invalid)?;
        let names = source
            .parts
            .iter()
            .map(|part| {
                Ok((
                    opc::part_name_key(&part.part_name).map_err(ExportError::invalid)?,
                    opc::canonical_part_name(&format!(
                        "{}/{}",
                        prefix.trim_end_matches('/'),
                        part.part_name
                    ))
                    .map_err(ExportError::invalid)?,
                ))
            })
            .collect::<Result<BTreeMap<_, _>, ExportError>>()?;
        let target = |part: &str, relation: &native::Relationship| -> Result<String, ExportError> {
            if relation.external {
                return Ok(relation.target.clone());
            }
            let name = opc::resolve_target(part, &relation.target).map_err(ExportError::invalid)?;
            let key = opc::part_name_key(&name).map_err(ExportError::invalid)?;
            names
                .get(&key)
                .map(|name| format!("/{name}"))
                .ok_or_else(|| ExportError::invalid("Native drawing dependency target is missing"))
        };
        let mut parts = Vec::new();
        for part in &source.parts {
            let name =
                &names[&opc::part_name_key(&part.part_name).map_err(ExportError::invalid)?];
            self.add_binary(
                name,
                &part.content_type,
                native::decode(&part.data_base64).map_err(ExportError::invalid)?,
            )?;
            let mut relationships = Vec::new();
            for relation in &part.relationships {
                let destination = target(&part.part_name, relation)?;
                self.add_relationship(
                    Some(name),
                    &relation.id,
                    &relation.kind,
                    &destination,
                    relation.external,
                )?;
                relationships.push(native::Relationship {
                    target: destination,
                    ..relation.clone()
                });
            }
            parts.push(native::Part {
                part_name: name.clone(),
                content_type: part.content_type.clone(),
                data_base64: part.data_base64.clone(),
                relationships,
            });
        }
        let mut mapping = BTreeMap::new();
        let mut relationships = Vec::new();
        for (index, relation) in source.relationships.iter().enumerate() {
            let id = format!("{id_prefix}Resource{index}");
            let destination = target(&source.owner_part, relation)?;
            self.add_relationship(
                Some(owner),
                &id,
                &relation.kind,
                &destination,
                relation.external,
            )?;
            mapping.insert(relation.id.clone(), id.clone());
            relationships.push(native::Relationship {
                id,
                target: destination,
                ..relation.clone()
            });
        }
        fn rewrite(
            node: &mut office_io_common::conditional_format_xml::Element,
            mapping: &BTreeMap<String, String>,
        ) {
            let names = node
                .attribute_namespaces
                .iter()
                .filter(|(name, namespace)| native::relationship_attribute(namespace, name))
                .map(|(name, _)| name.clone())
                .collect::<Vec<_>>();
            for name in names {
                if let Some(value) = node.attrs.get_mut(&name) {
                    if let Some(next) = mapping.get(value) {
                        *value = next.clone();
                    }
                }
            }
            for child in &mut node.children {
                rewrite(child, mapping);
            }
        }
        rewrite(drawing, &mapping);
        let result = native::Package {
            version: 1,
            owner_part: owner.into(),
            relationships,
            parts,
        };
        result.validate().map_err(ExportError::invalid)?;
        Ok(result)
    }

    pub(crate) fn contains_relationship(&self, source: Option<&str>, id: &str) -> bool {
        let source = source
            .map(|source| {
                office_io_common::document_custom_xml::part_name_key(source.trim_start_matches('/'))
            })
            .transpose();
        let Ok(source) = source else {
            return false;
        };
        self.relationships
            .get(&source)
            .is_some_and(|entries| entries.iter().any(|entry| entry.id == id))
            || self
                .preserved_relationships
                .get(&source)
                .is_some_and(|ids| ids.contains(id))
    }

    pub(crate) fn alias_generated_relationship(
        &mut self,
        source: &str,
        id: &str,
        owner: &str,
        alias: &str,
    ) -> Result<(), ExportError> {
        use office_io_common::document_custom_xml as opc;
        let key = opc::part_name_key(source).map_err(ExportError::invalid)?;
        let link = self
            .relationships
            .get(&Some(key))
            .and_then(|links| links.iter().find(|link| link.id == id))
            .ok_or_else(|| {
                ExportError::invalid(format!(
                    "Missing generated OPC relationship {id:?} on {source}"
                ))
            })?;
        let target = if link.external {
            link.target.clone()
        } else {
            let name = opc::resolve_target(source, &link.target).map_err(ExportError::invalid)?;
            format!("/{name}")
        };
        let kind = link.kind.clone();
        let external = link.external;
        self.add_relationship(Some(owner), alias, &kind, &target, external)
    }

    pub(crate) fn add_xml(
        &mut self,
        path: &str,
        content_type: &str,
        content: String,
    ) -> Result<(), ExportError> {
        self.add_part(path, content_type, content.into_bytes())
    }

    pub(crate) fn add_binary(
        &mut self,
        path: &str,
        content_type: &str,
        bytes: Vec<u8>,
    ) -> Result<(), ExportError> {
        self.add_part(path, content_type, bytes)
    }

    /// Remove a reserved, untouched XML leaf only when its one generated edge
    /// still owns it. Every identity is checked before any package mutation.
    /// Preserved relationships and shared resources cannot be removed here.
    pub(crate) fn remove_reserved_xml_leaf(
        &mut self,
        owner: &str,
        relationship_id: &str,
        relationship_kind: &str,
        path: &str,
        reserved_xml: &str,
    ) -> Result<(), ExportError> {
        use office_io_common::document_custom_xml as opc;
        let part_key = opc::part_name_key(path).map_err(ExportError::invalid)?;
        let owner_key = opc::part_name_key(owner).map_err(ExportError::invalid)?;
        let owner_slot = Some(owner_key.clone());
        let name = self
            .part_names
            .get(&part_key)
            .ok_or_else(|| ExportError::invalid("Reserved XML leaf disappeared"))?;
        let (kind, bytes) = self
            .parts
            .get(name)
            .ok_or_else(|| ExportError::invalid("Reserved XML leaf has no owned content"))?;
        if kind != "application/xml"
            || bytes.as_slice() != reserved_xml.as_bytes()
            || self.preserved_relationships.contains_key(&owner_slot)
            || self
                .preserved_relationships
                .contains_key(&Some(part_key.clone()))
            || self.relationships.contains_key(&Some(part_key.clone()))
            || self.contains_part(&opc::relationship_part(name))
        {
            return Err(ExportError::invalid(
                "Reserved XML leaf changed or has dependencies",
            ));
        }
        let link = self
            .relationships
            .get(&owner_slot)
            .and_then(|links| links.iter().find(|link| link.id == relationship_id))
            .ok_or_else(|| ExportError::invalid("Reserved XML leaf has no generated owner"))?;
        if link.external
            || link.kind != relationship_kind
            || opc::part_name_key(
                &opc::resolve_target(owner, &link.target).map_err(ExportError::invalid)?,
            )
            .map_err(ExportError::invalid)?
                != part_key
        {
            return Err(ExportError::invalid("Reserved XML leaf owner edge changed"));
        }
        for (source, links) in &self.relationships {
            let source_name = source
                .as_ref()
                .map(|key| {
                    self.part_names
                        .get(key)
                        .map(String::as_str)
                        .ok_or_else(|| ExportError::invalid("OPC edge owner disappeared"))
                })
                .transpose()?
                .unwrap_or("");
            for link in links.iter().filter(|link| !link.external) {
                let target = opc::part_name_key(
                    &opc::resolve_target(source_name, &link.target)
                        .map_err(ExportError::invalid)?,
                )
                .map_err(ExportError::invalid)?;
                if target == part_key && (source != &owner_slot || link.id != relationship_id) {
                    return Err(ExportError::invalid(
                        "Reserved XML leaf has another generated owner",
                    ));
                }
            }
        }
        for source in self.preserved_relationships.keys() {
            let source_name = source
                .as_ref()
                .and_then(|key| self.part_names.get(key))
                .ok_or_else(|| ExportError::invalid("Preserved OPC edge owner disappeared"))?;
            let xml = self
                .relationships_xml(source_name)?
                .ok_or_else(|| ExportError::invalid("Preserved OPC edge content disappeared"))?;
            for link in opc::relationships(&xml).map_err(ExportError::invalid)? {
                if !link.external
                    && opc::part_name_key(
                        &opc::resolve_target(source_name, &link.target)
                            .map_err(ExportError::invalid)?,
                    )
                    .map_err(ExportError::invalid)?
                        == part_key
                {
                    return Err(ExportError::invalid(
                        "Reserved XML leaf has a preserved owner",
                    ));
                }
            }
        }
        let name = name.clone();
        // The package is exclusively borrowed; validated ownership cannot change
        // between these checks and the atomic removal below.
        if let Some(links) = self.relationships.get_mut(&owner_slot) {
            links.retain(|link| link.id != relationship_id);
        }
        self.parts.remove(&name);
        self.part_names.remove(&part_key);
        self.part_keys.remove(&part_key);
        Ok(())
    }

    /// Rewrite an already-owned XML part without changing its OPC identity or
    /// relationships. Used by native page decorations after story generation.
    pub(crate) fn rewrite_xml(
        &mut self,
        path: &str,
        rewrite: impl FnOnce(&str) -> Result<String, ExportError>,
    ) -> Result<(), ExportError> {
        let key = office_io_common::document_custom_xml::part_name_key(path)
            .map_err(ExportError::invalid)?;
        let name = self
            .part_names
            .get(&key)
            .ok_or_else(|| ExportError::invalid("XML rewrite owner does not exist"))?;
        let (kind, bytes) = self
            .parts
            .get_mut(name)
            .ok_or_else(|| ExportError::invalid("XML rewrite source does not exist"))?;
        if !kind.eq_ignore_ascii_case("application/xml")
            && !kind.eq_ignore_ascii_case("text/xml")
            && !kind.to_ascii_lowercase().ends_with("+xml")
        {
            return Err(ExportError::invalid("XML rewrite requires an XML part"));
        }
        let source =
            std::str::from_utf8(bytes).map_err(|error| ExportError::invalid(error.to_string()))?;
        let next = rewrite(source)?;
        if next.len() > office_io_common::chart_xml::MAX_XML_BYTES {
            return Err(ExportError::invalid("XML rewrite exceeds 16 MiB"));
        }
        *bytes = next.into_bytes();
        Ok(())
    }

    /// Replace an ASCII marker owned by the writer without reallocating an XML part.
    pub(crate) fn replace_xml_marker(
        &mut self, path: &str, marker: &str, replacement: &str,
    ) -> Result<(), ExportError> {
        if marker.is_empty() || !marker.is_ascii() || !replacement.is_ascii()
            || marker.len() != replacement.len()
        {
            return Err(ExportError::invalid("Invalid fixed-width XML marker replacement"));
        }
        let (kind, bytes) = self.parts.get_mut(path)
            .ok_or_else(|| ExportError::invalid("XML marker owner does not exist"))?;
        if kind != "application/xml" && !kind.ends_with("+xml") {
            return Err(ExportError::invalid("XML marker replacement requires an XML part"));
        }
        let start = bytes.windows(marker.len()).position(|text| text == marker.as_bytes())
            .ok_or_else(|| ExportError::invalid("Owned XML marker disappeared"))?;
        bytes[start..start + marker.len()].copy_from_slice(replacement.as_bytes());
        Ok(())
    }

    /// A materialized inherited header reuses its complete native text/fields,
    /// control wrappers and relationships before page decorations are appended.
    /// Re-running destructive field/event planners would consume them twice.
    pub(crate) fn snapshot_xml_part(&self, path: &str) -> Result<XmlPartSnapshot, ExportError> {
        let key = office_io_common::document_custom_xml::part_name_key(path)
            .map_err(ExportError::invalid)?;
        let name = self
            .part_names
            .get(&key)
            .ok_or_else(|| ExportError::invalid("XML snapshot owner does not exist"))?;
        let (content_type, bytes) = self
            .parts
            .get(name)
            .ok_or_else(|| ExportError::invalid("XML snapshot source does not exist"))?;
        if bytes.len() > office_io_common::chart_xml::MAX_XML_BYTES {
            return Err(ExportError::invalid("XML snapshot exceeds 16 MiB"));
        }
        let relation_path = office_io_common::document_custom_xml::relationship_part(name);
        Ok(XmlPartSnapshot {
            directory: name
                .rsplit_once('/')
                .map_or("", |(directory, _)| directory)
                .into(),
            content_type: content_type.clone(),
            bytes: bytes.clone(),
            relationships: self
                .relationships
                .get(&Some(key.clone()))
                .cloned()
                .unwrap_or_default(),
            preserved_relationships: self
                .preserved_relationships
                .contains_key(&Some(key))
                .then(|| {
                    self.parts
                        .get(&relation_path)
                        .map(|(_, bytes)| bytes.clone())
                })
                .flatten(),
        })
    }
    pub(crate) fn copy_xml_snapshot(
        &mut self,
        snapshot: &XmlPartSnapshot,
        path: &str,
    ) -> Result<(), ExportError> {
        let name = office_io_common::document_custom_xml::canonical_part_name(path)
            .map_err(ExportError::invalid)?;
        if name.rsplit_once('/').map_or("", |(directory, _)| directory) != snapshot.directory {
            return Err(ExportError::invalid(
                "XML part copies must retain their native relationship base",
            ));
        }
        self.add_part(&name, &snapshot.content_type, snapshot.bytes.clone())?;
        if let Some(bytes) = &snapshot.preserved_relationships {
            self.add_preserved_relationships(&name, bytes.clone())?;
        } else {
            for relationship in &snapshot.relationships {
                self.add_relationship(
                    Some(&name),
                    &relationship.id,
                    &relationship.kind,
                    &relationship.target,
                    relationship.external,
                )?;
            }
        }
        Ok(())
    }

    fn add_part(
        &mut self,
        path: &str,
        content_type: &str,
        content: Vec<u8>,
    ) -> Result<(), ExportError> {
        let normalized = office_io_common::document_custom_xml::canonical_part_name(
            path.trim_start_matches('/'),
        )
        .map_err(ExportError::invalid)?;
        let key = normalized.to_ascii_lowercase();
        if !office_io_common::document_custom_xml::valid_content_type(content_type) {
            return Err(ExportError::invalid("invalid OPC MIME content type"));
        }
        if key.starts_with("_rels/") || key.ends_with(".rels") || key == "%5bcontent_types%5d.xml" {
            return Err(ExportError::invalid(format!(
                "invalid OPC part path: {path}"
            )));
        }
        if self.part_keys.contains(&key) {
            return Err(ExportError::invalid(format!(
                "duplicate OPC part: {normalized}"
            )));
        }
        self.part_names.insert(key.clone(), normalized.clone());
        self.part_keys.insert(key);
        self.parts
            .insert(normalized, (content_type.to_string(), content));
        Ok(())
    }

    /// Preserve a relationship owner's actual XML only when no generated owner
    /// exists. Later additions are rejected instead of silently replacing it.
    pub(crate) fn add_preserved_relationships(
        &mut self,
        source: &str,
        bytes: Vec<u8>,
    ) -> Result<(), ExportError> {
        use office_io_common::document_custom_xml::{
            RELATIONSHIP_CONTENT_TYPE, canonical_part_name, decode_xml, relationship_part,
            relationships,
        };
        let source = canonical_part_name(source).map_err(ExportError::invalid)?;
        let source_key = source.to_ascii_lowercase();
        if !self.part_keys.contains(&source_key) {
            return Err(ExportError::invalid(
                "DOCX_CUSTOM_XML_MISSING_PART: preserved relationship owner does not exist",
            ));
        }
        let key = Some(source_key);
        let path = relationship_part(&source);
        let path_key = path.to_ascii_lowercase();
        if self.relationships.contains_key(&key)
            || self.preserved_relationships.contains_key(&key)
            || self.part_keys.contains(&path_key)
        {
            return Err(ExportError::invalid(
                "DOCX_CUSTOM_XML_RELATIONSHIP_CONFLICT: relationship owner already exists",
            ));
        }
        let (xml, _, _) = decode_xml(&bytes).map_err(ExportError::invalid)?;
        let ids = relationships(&xml)
            .map_err(ExportError::invalid)?
            .into_iter()
            .map(|relationship| relationship.id)
            .collect();
        self.part_names.insert(path_key.clone(), path.clone());
        self.part_keys.insert(path_key);
        self.parts
            .insert(path, (RELATIONSHIP_CONTENT_TYPE.into(), bytes));
        self.preserved_relationships.insert(key, ids);
        Ok(())
    }

    pub(crate) fn add_relationship(
        &mut self,
        source: Option<&str>,
        id: &str,
        kind: &str,
        target: &str,
        external: bool,
    ) -> Result<(), ExportError> {
        if id.is_empty() || kind.is_empty() || target.is_empty() {
            return Err(ExportError::invalid(
                "relationship id, type and target are required",
            ));
        }
        let source = source
            .map(|value| {
                office_io_common::document_custom_xml::part_name_key(value.trim_start_matches('/'))
            })
            .transpose()
            .map_err(ExportError::invalid)?;
        if self.preserved_relationships.contains_key(&source) {
            return Err(ExportError::invalid(
                "A preserved OPC relationship owner cannot receive generated relationships.",
            ));
        }
        let entries = self.relationships.entry(source).or_default();
        if entries.iter().any(|entry| entry.id == id) {
            return Err(ExportError::invalid(format!(
                "duplicate relationship id: {id}"
            )));
        }
        entries.push(Relationship {
            id: id.to_string(),
            kind: kind.to_string(),
            target: target.to_string(),
            external,
        });
        Ok(())
    }

    pub(crate) fn finish(self) -> Result<Vec<u8>, ExportError> {
        let mut package = self;
        let content_types = package.content_types();
        package.parts.insert(
            "[Content_Types].xml".to_string(),
            ("application/xml".to_string(), content_types.into_bytes()),
        );
        let relationships = std::mem::take(&mut package.relationships);
        for (source, entries) in relationships {
            let source_name = source
                .as_ref()
                .map(|key| {
                    package.part_names.get(key).ok_or_else(|| {
                        ExportError::invalid(format!("missing OPC relationship owner: {key}"))
                    })
                })
                .transpose()?;
            let path = relationship_path(source_name.map(String::as_str));
            for entry in entries.iter().filter(|entry| !entry.external) {
                let target = office_io_common::document_custom_xml::resolve_target(
                    source_name.map_or("", String::as_str),
                    &entry.target,
                )
                .map_err(ExportError::invalid)?;
                if !package.contains_part(&target) {
                    return Err(ExportError::invalid(format!(
                        "missing OPC relationship target: {target}"
                    )));
                }
            }
            let body = relationship_xml(&entries);
            if package.part_keys.contains(&path.to_ascii_lowercase()) {
                return Err(ExportError::invalid(format!(
                    "duplicate OPC relationship part: {path}"
                )));
            }
            package.part_keys.insert(path.to_ascii_lowercase());
            package.parts.insert(
                path,
                (
                    "application/vnd.openxmlformats-package.relationships+xml".to_string(),
                    body.into_bytes(),
                ),
            );
        }
        let mut output = Cursor::new(Vec::new());
        let options =
            FileOptions::<()>::default().compression_method(zip::CompressionMethod::Deflated);
        let mut archive = zip::ZipWriter::new(&mut output);
        for (path, (_, bytes)) in package.parts {
            let zip_name = office_io_common::document_custom_xml::zip_part_name(&path)
                .map_err(ExportError::invalid)?;
            archive
                .start_file(zip_name, options)
                .map_err(|error| ExportError::package(error.to_string()))?;
            std::io::Write::write_all(&mut archive, &bytes)
                .map_err(|error| ExportError::package(error.to_string()))?;
        }
        archive
            .finish()
            .map_err(|error| ExportError::package(error.to_string()))?;
        Ok(output.into_inner())
    }

    pub(crate) fn content_types(&self) -> String {
        let mut by_extension = BTreeMap::<String, Vec<(String, String)>>::new();
        for (path, (content_type, _)) in &self.parts {
            if path == "[Content_Types].xml" {
                continue;
            }
            if let Some(extension) = path.rsplit('.').next().filter(|value| !value.is_empty()) {
                by_extension
                    .entry(extension.to_ascii_lowercase())
                    .or_default()
                    .push((path.clone(), content_type.clone()));
            } else {
                by_extension
                    .entry(String::new())
                    .or_default()
                    .push((path.clone(), content_type.clone()));
            }
        }

        // The package content-types part itself is XML, so retain the standard
        // XML default and add overrides for the OOXML parts with specialised
        // content types. Relationship parts are generated after this method and
        // therefore need their required default declared here as well.
        let mut defaults = BTreeMap::<String, String>::from([
            (
                "rels".to_owned(),
                "application/vnd.openxmlformats-package.relationships+xml".to_owned(),
            ),
            ("xml".to_owned(), "application/xml".to_owned()),
        ]);
        let mut overrides = BTreeMap::<String, String>::new();
        for (extension, entries) in by_extension {
            if extension.is_empty() {
                for (path, content_type) in entries {
                    overrides.insert(format!("/{path}"), content_type);
                }
                continue;
            }
            let first_type = entries
                .first()
                .map(|(_, content_type)| content_type.clone());
            let all_same = first_type
                .as_ref()
                .is_some_and(|content_type| entries.iter().all(|(_, value)| value == content_type));
            let reserved_default = defaults.get(&extension).cloned();
            if all_same && reserved_default.is_none() {
                if let Some(content_type) = first_type {
                    defaults.insert(extension, content_type);
                }
            } else {
                for (path, content_type) in entries {
                    if reserved_default
                        .as_ref()
                        .is_none_or(|default| default != &content_type)
                    {
                        overrides.insert(format!("/{path}"), content_type);
                    }
                }
            }
        }
        let mut body = format!(
            "{}<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">",
            xml::DECL
        );
        for (extension, content_type) in defaults {
            body.push_str(&format!(
                "<Default Extension=\"{}\" ContentType=\"{}\"/>",
                xml::escape(&extension),
                xml::escape(&content_type)
            ));
        }
        for (part, content_type) in overrides {
            body.push_str(&format!(
                "<Override PartName=\"{}\" ContentType=\"{}\"/>",
                xml::escape(&part),
                xml::escape(&content_type)
            ));
        }
        body.push_str("</Types>");
        body
    }
}

fn relationship_path(source: Option<&str>) -> String {
    match source {
        None => "_rels/.rels".to_string(),
        Some(path) => {
            let (directory, file) = path.rsplit_once('/').unwrap_or(("", path));
            if directory.is_empty() {
                format!("_rels/{file}.rels")
            } else {
                format!("{directory}/_rels/{file}.rels")
            }
        }
    }
}

fn relationship_xml(entries: &[Relationship]) -> String {
    let mut body = format!(
        "{}<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">",
        xml::DECL
    );
    for entry in entries {
        body.push_str(&format!(
            "<Relationship Id=\"{}\" Type=\"{}\" Target=\"{}\"{} />",
            xml::escape(&entry.id),
            xml::escape(&entry.kind),
            xml::escape(&entry.target),
            if entry.external {
                " TargetMode=\"External\""
            } else {
                ""
            }
        ));
    }
    body.push_str("</Relationships>");
    body
}

#[cfg(test)]
mod tests {
    use super::Package;

    #[test]
    fn writes_deterministic_zip_entries_without_a_host_clock() {
        let create = || {
            let mut package = Package::new();
            package
                .add_xml("word/document.xml", "application/xml", "<document/>".into())
                .unwrap();
            package
                .add_relationship(None, "rId1", "officeDocument", "word/document.xml", false)
                .unwrap();
            package.finish().unwrap()
        };
        let first = create();
        assert_eq!(first, create());
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(first)).unwrap();
        for index in 0..archive.len() {
            let entry = archive.by_index(index).unwrap();
            assert_eq!(entry.last_modified(), Some(zip::DateTime::default()));
        }
    }

    #[test]
    fn creates_root_relationships_and_content_types() {
        let mut package = Package::new();
        package
            .add_xml(
                "xl/workbook.xml",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                "<workbook/>".into(),
            )
            .unwrap();
        package
            .add_relationship(None, "rId1", "type", "xl/workbook.xml", false)
            .unwrap();
        let bytes = package.finish().unwrap();
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
        assert!(archive.by_name("[Content_Types].xml").is_ok());
        assert!(archive.by_name("_rels/.rels").is_ok());
        let mut content_types = String::new();
        std::io::Read::read_to_string(
            &mut archive.by_name("[Content_Types].xml").unwrap(),
            &mut content_types,
        )
        .unwrap();
        assert!(content_types.contains("Extension=\"rels\""));
        assert!(content_types.contains("PartName=\"/xl/workbook.xml\""));
    }

    #[test]
    fn emits_overrides_for_mixed_xml_content_types() {
        let mut package = Package::new();
        package
            .add_xml(
                "xl/workbook.xml",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                "<workbook/>".into(),
            )
            .unwrap();
        package
            .add_xml(
                "xl/styles.xml",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml",
                "<styleSheet/>".into(),
            )
            .unwrap();
        package
            .add_relationship(None, "rId1", "type", "xl/workbook.xml", false)
            .unwrap();
        let bytes = package.finish().unwrap();
        let mut archive = zip::ZipArchive::new(std::io::Cursor::new(bytes)).unwrap();
        let mut content_types = String::new();
        std::io::Read::read_to_string(
            &mut archive.by_name("[Content_Types].xml").unwrap(),
            &mut content_types,
        )
        .unwrap();
        assert!(content_types.contains("PartName=\"/xl/workbook.xml\""));
        assert!(content_types.contains("PartName=\"/xl/styles.xml\""));
        assert!(!content_types.contains("Extension=\"xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\""));
    }
}
