//! Bounded, byte-preserving OPC edits for Office certificate signatures.
//!
//! Source behavior: ONLYOFFICE OOXMLSigner.cpp / OOXMLVerifier.cpp at
//! 17bd0351dd86be42e98382086938e18969a4e7ab. Original part bytes survive ZIP
//! repackaging; only the signature origin graph and content types are changed.

use std::collections::{BTreeMap, BTreeSet};
use std::io::{Cursor, Read, Write};

use office_io_common::conditional_format_xml;
use office_io_common::conditional_format_xml::Element;
use office_io_common::opc_signature;
use office_io_common::opc_signature::{
    ArchiveEvidence, ArchiveTimestampPreparation, ExternalReferences, SignatureVerificationPlan,
    TimestampKind,
};
use office_io_common::opc_signature_certificate;
use office_io_common::opc_signature_parts;
use office_io_common::opc_signature_parts::ContentTypes;
use office_io_common::opc_signature_signing;
use office_io_common::opc_signature_signing::{SignatureCreationOptions, SignatureTemplate};
use office_io_common::opc_signature_timestamp::TIMESTAMP_NONCE_BYTES;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

#[derive(Debug)]
#[non_exhaustive]
pub struct SignaturePackage {
    pub parts: BTreeMap<String, Vec<u8>>,
    original_bytes: usize,
    maximum_working: usize,
    maximum_output: usize,
}

impl SignaturePackage {
    /// Read each part once, reject duplicate/path-ambiguous/encrypted entries,
    /// and bound decompression before allocating its actual uncompressed size.
    pub fn read(
        bytes: &[u8],
        maximum_working: usize,
        maximum_output: usize,
    ) -> Result<Self, String> {
        if bytes.is_empty() || bytes.len() > maximum_working {
            return Err("SIGNATURE_MEMORY_LIMIT: input package exceeds its budget".into());
        }
        let mut archive = ZipArchive::new(Cursor::new(bytes))
            .map_err(|error| format!("SIGNATURE_INVALID_PACKAGE: {error}"))?;
        if archive.len() > opc_signature_parts::MAXIMUM_REFERENCES {
            return Err("SIGNATURE_MEMORY_LIMIT: ZIP part count exceeds its budget".into());
        }
        let mut parts = BTreeMap::new();
        let mut retained = bytes.len();
        for index in 0..archive.len() {
            let mut entry = archive
                .by_index(index)
                .map_err(|error| format!("SIGNATURE_INVALID_PACKAGE: {error}"))?;
            if entry.is_dir() {
                continue;
            }
            let name = entry
                .name()
                .map_err(|error| format!("SIGNATURE_INVALID_PACKAGE: {error}"))?
                .into_owned();
            opc_signature_parts::validate_part_name(&name)?;
            if parts.contains_key(&name) {
                return Err(format!(
                    "SIGNATURE_INVALID_PACKAGE: duplicate ZIP entry {name}"
                ));
            }
            let size = usize::try_from(entry.size())
                .map_err(|_| "SIGNATURE_MEMORY_LIMIT: ZIP entry is too large")?;
            retained = retained
                .checked_add(size)
                .and_then(|total| {
                    total.checked_add(name.len().saturating_mul(2).saturating_add(256))
                })
                .ok_or("SIGNATURE_MEMORY_LIMIT: uncompressed ZIP size overflow")?;
            // Keep room for bounded XML trees/hash inputs and the final ZIP.
            if retained > maximum_working / 2 {
                return Err(
                    "SIGNATURE_MEMORY_LIMIT: decompressed package exceeds its working budget"
                        .into(),
                );
            }
            let mut data = Vec::new();
            data.try_reserve_exact(size)
                .map_err(|error| format!("SIGNATURE_MEMORY_LIMIT: {error}"))?;
            data.resize(size, 0);
            entry
                .read_exact(&mut data)
                .map_err(|error| format!("SIGNATURE_INVALID_PACKAGE: {name}: {error}"))?;
            let mut tail = [0];
            if entry
                .read(&mut tail)
                .map_err(|error| format!("SIGNATURE_INVALID_PACKAGE: {name}: {error}"))?
                != 0
            {
                return Err(
                    "SIGNATURE_INVALID_PACKAGE: ZIP entry exceeds its declared size".into(),
                );
            }
            parts.insert(name, data);
        }
        ContentTypes::parse(opc_signature_parts::part_xml(
            &parts,
            "[Content_Types].xml",
        )?)?;
        Ok(Self {
            parts,
            original_bytes: bytes.len(),
            maximum_working,
            maximum_output,
        })
    }

    pub fn retained_bytes(&self) -> usize {
        self.parts
            .iter()
            .fold(self.original_bytes, |total, (name, bytes)| {
                total
                    .saturating_add(bytes.capacity())
                    .saturating_add(name.capacity().saturating_mul(2))
                    .saturating_add(256)
            })
    }

    pub fn inspect(&self) -> Result<Vec<SignatureVerificationPlan>, String> {
        self.inspect_with_external_references(&ExternalReferences::default())
    }

    pub fn inspect_with_external_references(
        &self,
        external: &ExternalReferences<'_>,
    ) -> Result<Vec<SignatureVerificationPlan>, String> {
        let maximum = self
            .maximum_working
            .saturating_sub(self.retained_bytes())
            .saturating_sub(external.retained_bytes())
            .min(office_io_common::opc_signature_xml::SIGNATURE_XML_LIMIT);
        opc_signature::inspect_package_with_external_references(&self.parts, external, maximum)
    }

    /// Retain the original parts and a single archive insertion point across the TSA request.
    pub fn prepare_archive(self, part: String) -> Result<PreparedPackageArchiveTimestamp, String> {
        self.prepare_archive_with_evidence(part, &[], 0)
    }

    /// Retain a copy of the package with the selected public validation values.
    pub fn prepare_archive_with_evidence(
        self,
        part: String,
        values: &[ArchiveEvidence<'_>],
        evidence_bytes: usize,
    ) -> Result<PreparedPackageArchiveTimestamp, String> {
        self.prepare_archive_with_inputs(
            part,
            values,
            evidence_bytes,
            &ExternalReferences::default(),
        )
    }

    pub fn prepare_archive_with_inputs(
        mut self,
        part: String,
        values: &[ArchiveEvidence<'_>],
        evidence_bytes: usize,
        external: &ExternalReferences<'_>,
    ) -> Result<PreparedPackageArchiveTimestamp, String> {
        if !values.is_empty() {
            let maximum = self
                .maximum_working
                .saturating_sub(self.retained_bytes())
                .saturating_sub(evidence_bytes)
                .saturating_sub(external.retained_bytes());
            let part_xml = self
                .parts
                .get_mut(&part)
                .ok_or("SIGNATURE_INVALID_PACKAGE: archive signature part is missing")?;
            if let Some(updated) =
                ArchiveTimestampPreparation::with_evidence(part_xml, values, maximum)?
            {
                *part_xml = updated;
            }
        }
        let maximum = self
            .maximum_working
            .saturating_sub(self.retained_bytes())
            .saturating_sub(evidence_bytes)
            .saturating_sub(external.retained_bytes())
            .min(office_io_common::opc_signature_xml::SIGNATURE_XML_LIMIT);
        let archive = ArchiveTimestampPreparation::prepare_with_external_references(
            &self.parts,
            &part,
            external,
            maximum,
        )?;
        Ok(PreparedPackageArchiveTimestamp {
            package: self,
            archive,
            part,
        })
    }

    /// Allocate the graph slot before constructing Manifest. The new origin and
    /// signature entries are excluded from existing content signatures.
    pub fn prepare(
        mut self,
        certificates: &[u8],
        options: &SignatureCreationOptions,
    ) -> Result<PreparedPackageSignature, String> {
        let previous = self.inspect()?;
        if previous.len() >= opc_signature_parts::MAXIMUM_SIGNATURES {
            return Err(
                "SIGNATURE_MEMORY_LIMIT: package already has the maximum signature count".into(),
            );
        }
        let mut content = ContentTypes::parse(opc_signature_parts::part_xml(
            &self.parts,
            "[Content_Types].xml",
        )?)?;
        let mut root = if self.parts.contains_key("_rels/.rels") {
            conditional_format_xml::parse(opc_signature_parts::part_xml(
                &self.parts,
                "_rels/.rels",
            )?)?
        } else {
            let mut root = Element::new(
                opc_signature_parts::RELATIONSHIPS_NAMESPACE,
                "Relationships",
            );
            root.set_attr("xmlns", opc_signature_parts::RELATIONSHIPS_NAMESPACE);
            root
        };
        let root_rels = opc_signature_parts::relationships(&root.render())?;
        let origins: Vec<_> = root_rels
            .iter()
            .filter(|entry| entry.kind == opc_signature_parts::ORIGIN_RELATIONSHIP)
            .collect();
        if origins.len() > 1 || origins.iter().any(|origin| origin.external) {
            return Err("SIGNATURE_INVALID_PACKAGE: ambiguous signature origin".into());
        }
        let origin = if let Some(existing) = origins.first() {
            let name = opc_signature_parts::resolve_relationship_target("", &existing.target)?;
            if !self.parts.contains_key(&name)
                || content.for_part(&name)? != opc_signature_parts::ORIGIN_CONTENT_TYPE
            {
                return Err("SIGNATURE_INVALID_PACKAGE: invalid existing signature origin".into());
            }
            name
        } else {
            if self.parts.contains_key(opc_signature_parts::ORIGIN_PART) {
                return Err("SIGNATURE_INVALID_PACKAGE: unowned signature origin part".into());
            }
            let id = unique_relationship_id(&root_rels, "rIdSignatureOrigin");
            root.push(relationship_node(
                &id,
                opc_signature_parts::ORIGIN_RELATIONSHIP,
                opc_signature_parts::ORIGIN_PART,
            ));
            self.parts
                .insert(opc_signature_parts::ORIGIN_PART.into(), Vec::new());
            set_override(
                &mut content.root,
                opc_signature_parts::ORIGIN_PART,
                opc_signature_parts::ORIGIN_CONTENT_TYPE,
            )?;
            opc_signature_parts::ORIGIN_PART.into()
        };
        let origin_rels_part = opc_signature_parts::relationships_part(&origin)?;
        let mut origin_rels = if self.parts.contains_key(&origin_rels_part) {
            conditional_format_xml::parse(opc_signature_parts::part_xml(
                &self.parts,
                &origin_rels_part,
            )?)?
        } else {
            let mut node = Element::new(
                opc_signature_parts::RELATIONSHIPS_NAMESPACE,
                "Relationships",
            );
            node.set_attr("xmlns", opc_signature_parts::RELATIONSHIPS_NAMESPACE);
            node
        };
        let entries = opc_signature_parts::relationships(&origin_rels.render())?;
        let mut number = 1_usize;
        let signature_part = loop {
            let name = format!("_xmlsignatures/sig{number}.xml");
            if !self.parts.contains_key(&name) {
                break name;
            }
            number += 1;
            if number > opc_signature_parts::MAXIMUM_REFERENCES {
                return Err("SIGNATURE_MEMORY_LIMIT: no free signature part name".into());
            }
        };
        // Use an absolute OPC target so nonstandard origin locations are safe.
        let id = unique_relationship_id(&entries, "rIdSignature");
        origin_rels.push(relationship_node(
            &id,
            opc_signature_parts::SIGNATURE_RELATIONSHIP,
            &opc_signature_parts::encode_part_uri(&signature_part)?,
        ));
        set_override(
            &mut content.root,
            &signature_part,
            opc_signature_parts::SIGNATURE_CONTENT_TYPE,
        )?;
        ensure_relationship_content_type(&mut content.root)?;
        self.parts
            .insert("_rels/.rels".into(), root.render().into_bytes());
        self.parts
            .insert(origin_rels_part, origin_rels.render().into_bytes());
        self.parts.insert(
            "[Content_Types].xml".into(),
            content.root.render().into_bytes(),
        );
        // This empty slot exists only in the retained preparation. It makes
        // graph validation independent of the asynchronous SignatureValue; no
        // package with a placeholder can leave finish().
        self.parts.insert(signature_part.clone(), Vec::new());
        let certificates = opc_signature_certificate::parse_certificate_chain(certificates)?;
        let maximum = self
            .maximum_working
            .saturating_sub(self.retained_bytes())
            .min(office_io_common::opc_signature_xml::SIGNATURE_XML_LIMIT);
        let template =
            opc_signature_signing::prepare_template(&self.parts, certificates, options, maximum)?;
        // A valid previous signature must remain intact after origin edits.
        let after = self.inspect()?;
        for prior in &previous {
            if prior.report.integrity_valid && prior.report.coverage_complete {
                let current = after
                    .iter()
                    .find(|entry| entry.report.part_name == prior.report.part_name);
                if !current.is_some_and(|entry| {
                    entry.report.integrity_valid && entry.report.coverage_complete
                }) {
                    return Err("SIGNATURE_EXISTING_SIGNATURE_CHANGED: adding a signature would invalidate an existing signature".into());
                }
            }
        }
        Ok(PreparedPackageSignature {
            package: self,
            template: Some(template),
            signature_part,
        })
    }

    /// Remove the selected signatures and their graph links. Unknown content
    /// and all remaining signature XML bytes are retained exactly.
    pub fn remove(mut self, selected: Option<&BTreeSet<String>>) -> Result<Vec<u8>, String> {
        let content = ContentTypes::parse(opc_signature_parts::part_xml(
            &self.parts,
            "[Content_Types].xml",
        )?)?;
        if selected.is_none() {
            // Remove by actual OPC types/relationships, including empty,
            // orphaned and malformed origins. No directory-wide deletion and
            // no successful XMLDSIG inspection is required to enter editing.
            let mut removed = BTreeSet::new();
            for name in self.parts.keys() {
                if name == "[Content_Types].xml" {
                    continue;
                }
                if matches!(
                    content.for_part(name)?,
                    opc_signature_parts::SIGNATURE_CONTENT_TYPE
                        | opc_signature_parts::ORIGIN_CONTENT_TYPE
                ) {
                    removed.insert(name.clone());
                    removed.insert(opc_signature_parts::relationships_part(name)?);
                }
            }
            if self.parts.contains_key("_rels/.rels") {
                let mut root = conditional_format_xml::parse(opc_signature_parts::part_xml(
                    &self.parts,
                    "_rels/.rels",
                )?)?;
                // Validate unrelated relationships before editing the graph.
                opc_signature_parts::relationships(&root.render())?;
                root.replace_children(
                    |node| {
                        node.is(opc_signature_parts::RELATIONSHIPS_NAMESPACE, "Relationship")
                            && node.attribute_ns("", "Type")
                                == Some(opc_signature_parts::ORIGIN_RELATIONSHIP)
                    },
                    Vec::new(),
                );
                self.parts
                    .insert("_rels/.rels".into(), root.render().into_bytes());
            }
            for name in &removed {
                self.parts.remove(name);
            }
            let mut root = content.root;
            root.replace_children(
                |node| {
                    node.is(opc_signature_parts::CONTENT_TYPES_NAMESPACE, "Override")
                        && node
                            .attribute_ns("", "PartName")
                            .and_then(|uri| opc_signature_parts::decode_part_uri(uri).ok())
                            .is_some_and(|name| removed.contains(&name))
                        || node.is(opc_signature_parts::CONTENT_TYPES_NAMESPACE, "Default")
                            && matches!(
                                node.attribute_ns("", "ContentType"),
                                Some(
                                    opc_signature_parts::SIGNATURE_CONTENT_TYPE
                                        | opc_signature_parts::ORIGIN_CONTENT_TYPE
                                )
                            )
                },
                Vec::new(),
            );
            self.parts
                .insert("[Content_Types].xml".into(), root.render().into_bytes());
            return self.finish();
        }
        let (names, _) = opc_signature_parts::signature_parts(&self.parts, &content)?;
        let names: BTreeSet<String> = names.into_iter().collect();
        let selected = selected.unwrap_or(&names);
        if selected.is_empty() || !selected.is_subset(&names) {
            return Err(
                "SIGNATURE_INVALID_INPUT: removal names do not identify existing signatures".into(),
            );
        }
        let mut removed = selected.clone();
        for name in selected {
            self.parts.remove(name);
            let rels = opc_signature_parts::relationships_part(name)?;
            self.parts.remove(&rels);
            removed.insert(rels);
        }
        let mut root = conditional_format_xml::parse(opc_signature_parts::part_xml(
            &self.parts,
            "_rels/.rels",
        )?)?;
        let roots = opc_signature_parts::relationships(&root.render())?;
        let mut removed_origin_ids = BTreeSet::new();
        for origin in roots
            .iter()
            .filter(|entry| entry.kind == opc_signature_parts::ORIGIN_RELATIONSHIP)
        {
            if origin.external {
                continue;
            }
            let name = opc_signature_parts::resolve_relationship_target("", &origin.target)?;
            let rels_part = opc_signature_parts::relationships_part(&name)?;
            if !self.parts.contains_key(&rels_part) {
                continue;
            }
            let mut rels = conditional_format_xml::parse(opc_signature_parts::part_xml(
                &self.parts,
                &rels_part,
            )?)?;
            let entries = opc_signature_parts::relationships(&rels.render())?;
            let remove_ids: BTreeSet<String> = entries
                .iter()
                .filter(|entry| {
                    entry.kind == opc_signature_parts::SIGNATURE_RELATIONSHIP
                        && !entry.external
                        && opc_signature_parts::resolve_relationship_target(&name, &entry.target)
                            .is_ok_and(|target| selected.contains(&target))
                })
                .map(|entry| entry.id.clone())
                .collect();
            rels.replace_children(
                |node| {
                    node.is(opc_signature_parts::RELATIONSHIPS_NAMESPACE, "Relationship")
                        && node
                            .attribute_ns("", "Id")
                            .is_some_and(|id| remove_ids.contains(id))
                },
                Vec::new(),
            );
            let remaining = opc_signature_parts::relationships(&rels.render())?;
            if remaining
                .iter()
                .any(|entry| entry.kind == opc_signature_parts::SIGNATURE_RELATIONSHIP)
            {
                self.parts.insert(rels_part, rels.render().into_bytes());
            } else {
                self.parts.remove(&name);
                self.parts.remove(&rels_part);
                removed.insert(name);
                removed.insert(rels_part);
                removed_origin_ids.insert(origin.id.clone());
            }
        }
        root.replace_children(
            |node| {
                node.is(opc_signature_parts::RELATIONSHIPS_NAMESPACE, "Relationship")
                    && node
                        .attribute_ns("", "Id")
                        .is_some_and(|id| removed_origin_ids.contains(id))
            },
            Vec::new(),
        );
        self.parts
            .insert("_rels/.rels".into(), root.render().into_bytes());
        let mut content_root = content.root;
        content_root.replace_children(
            |node| {
                node.is(opc_signature_parts::CONTENT_TYPES_NAMESPACE, "Override")
                    && node
                        .attribute_ns("", "PartName")
                        .and_then(|uri| opc_signature_parts::decode_part_uri(uri).ok())
                        .is_some_and(|name| removed.contains(&name))
            },
            Vec::new(),
        );
        self.parts.insert(
            "[Content_Types].xml".into(),
            content_root.render().into_bytes(),
        );
        self.finish()
    }

    fn finish(self) -> Result<Vec<u8>, String> {
        let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
        let options = SimpleFileOptions::default()
            .compression_method(CompressionMethod::Deflated)
            .last_modified_time(zip::DateTime::default());
        let mut written_input = 0_usize;
        let header_bytes = self.parts.keys().fold(1024_usize, |total, name| {
            total
                .saturating_add(name.len().saturating_mul(2))
                .saturating_add(256)
        });
        for (name, bytes) in &self.parts {
            written_input = written_input.saturating_add(bytes.len());
            // The compression stream is bounded by a conservative ZIP expansion
            // allowance, including incompressible inputs and per-entry headers.
            let projected_output = written_input
                .saturating_add(written_input / 50)
                .saturating_add(header_bytes);
            if projected_output > self.maximum_output
                || projected_output
                    .saturating_mul(2)
                    .saturating_add(self.retained_bytes())
                    > self.maximum_working
            {
                return Err("SIGNATURE_MEMORY_LIMIT: signed ZIP output exceeds its budget".into());
            }
            writer
                .start_file(name, options)
                .map_err(|error| format!("SIGNATURE_INVALID_PACKAGE: {error}"))?;
            writer
                .write_all(bytes)
                .map_err(|error| format!("SIGNATURE_INVALID_PACKAGE: {error}"))?;
        }
        let bytes = writer
            .finish()
            .map_err(|error| format!("SIGNATURE_INVALID_PACKAGE: {error}"))?
            .into_inner();
        if bytes.len() > self.maximum_output {
            return Err("SIGNATURE_MEMORY_LIMIT: signed ZIP exceeds output budget".into());
        }
        Ok(bytes)
    }
}

#[derive(Debug)]
pub struct PreparedPackageArchiveTimestamp {
    package: SignaturePackage,
    archive: ArchiveTimestampPreparation,
    part: String,
}

impl PreparedPackageArchiveTimestamp {
    pub fn retained_bytes(&self) -> usize {
        self.package.retained_bytes()
    }

    pub fn request(&self, nonce: &[u8; TIMESTAMP_NONCE_BYTES]) -> Result<Vec<u8>, String> {
        self.archive.request(nonce)
    }

    /// Append the nonce-bound token and confirm native reference and archive digest checks.
    pub fn finish(
        self,
        response: &[u8],
        nonce: &[u8; TIMESTAMP_NONCE_BYTES],
    ) -> Result<Vec<u8>, String> {
        self.finish_with_external_references(response, nonce, &ExternalReferences::default())
    }

    pub fn finish_with_external_references(
        mut self,
        response: &[u8],
        nonce: &[u8; TIMESTAMP_NONCE_BYTES],
        external: &ExternalReferences<'_>,
    ) -> Result<Vec<u8>, String> {
        let maximum = self
            .package
            .maximum_working
            .saturating_sub(self.package.retained_bytes())
            .saturating_sub(response.len().saturating_mul(2))
            .saturating_sub(external.retained_bytes());
        let token = self.archive.checked_token(response, nonce, maximum)?;
        let xml = self
            .package
            .parts
            .get_mut(&self.part)
            .ok_or("SIGNATURE_INVALID_OWNER: archive signature part is missing")?;
        self.archive.append(xml, token, maximum)?;
        let reports = self.package.inspect_with_external_references(external)?;
        let target = reports
            .iter()
            .find(|entry| entry.report.part_name == self.part)
            .ok_or("SIGNATURE_INVALID_PACKAGE: archive target disappeared from its origin graph")?;
        if !target.report.integrity_valid
            || !target.report.coverage_complete
            || !target.validation_timestamp_problems.is_empty()
            || !target
                .validation_timestamps
                .last()
                .is_some_and(|last| last.kind == TimestampKind::Archive && last.token == token)
        {
            return Err(
                "SIGNATURE_VERIFICATION_FAILED: appended archive timestamp failed native checks"
                    .into(),
            );
        }
        drop(reports);
        self.package.finish()
    }
}

#[derive(Debug)]
#[non_exhaustive]
pub struct PreparedPackageSignature {
    pub package: SignaturePackage,
    pub template: Option<SignatureTemplate>,
    pub signature_part: String,
}

impl PreparedPackageSignature {
    pub fn finish(self, signature: &[u8]) -> Result<Vec<u8>, String> {
        self.finish_with(|template, maximum| template.finish(signature, maximum))
    }

    pub fn finish_timestamped(
        self,
        response: &[u8],
        nonce: &[u8; TIMESTAMP_NONCE_BYTES],
    ) -> Result<Vec<u8>, String> {
        self.finish_with(|template, maximum| {
            template.finish_timestamped(
                response,
                nonce,
                maximum.saturating_sub(response.len().saturating_mul(2)),
            )
        })
    }

    fn finish_with(
        mut self,
        render: impl FnOnce(SignatureTemplate, usize) -> Result<Vec<u8>, String>,
    ) -> Result<Vec<u8>, String> {
        let template = self
            .template
            .take()
            .ok_or("SIGNATURE_INVALID_OWNER: signature preparation was already consumed")?;
        let maximum = self
            .package
            .maximum_working
            .saturating_sub(self.package.retained_bytes());
        let xml = render(template, maximum)?;
        self.package.parts.insert(self.signature_part.clone(), xml);
        let inspected = self.package.inspect()?;
        let created = inspected
            .iter()
            .find(|entry| entry.report.part_name == self.signature_part)
            .ok_or(
                "SIGNATURE_INVALID_PACKAGE: completed signature is absent from its origin graph",
            )?;
        if !created.report.integrity_valid || !created.report.coverage_complete {
            return Err(format!(
                "SIGNATURE_INVALID_PACKAGE: completed signature failed reference checks: {:?}",
                created.report
            ));
        }
        self.package.finish()
    }
}

fn relationship_node(id: &str, kind: &str, target: &str) -> Element {
    let mut node = Element::new(opc_signature_parts::RELATIONSHIPS_NAMESPACE, "Relationship");
    node.set_attr("Id", id);
    node.set_attr("Type", kind);
    node.set_attr("Target", target);
    node
}

fn unique_relationship_id(entries: &[opc_signature_parts::Relationship], prefix: &str) -> String {
    let mut number = 1_usize;
    loop {
        let id = format!("{prefix}{number}");
        if entries.iter().all(|entry| entry.id != id) {
            return id;
        }
        number += 1;
    }
}

fn set_override(root: &mut Element, part: &str, content_type: &str) -> Result<(), String> {
    let existing = root.children.iter().find(|node| {
        node.is(opc_signature_parts::CONTENT_TYPES_NAMESPACE, "Override")
            && node
                .attribute_ns("", "PartName")
                .and_then(|uri| opc_signature_parts::decode_part_uri(uri).ok())
                .is_some_and(|name| name == part)
    });
    if let Some(node) = existing {
        if node.attribute_ns("", "ContentType") != Some(content_type) {
            return Err("SIGNATURE_INVALID_PACKAGE: signature part content-type collision".into());
        }
        return Ok(());
    }
    let mut node = Element::new(opc_signature_parts::CONTENT_TYPES_NAMESPACE, "Override");
    node.set_attr("PartName", opc_signature_parts::encode_part_uri(part)?);
    node.set_attr("ContentType", content_type);
    root.push(node);
    Ok(())
}

fn ensure_relationship_content_type(root: &mut Element) -> Result<(), String> {
    if let Some(node) = root.children.iter().find(|node| {
        node.is(opc_signature_parts::CONTENT_TYPES_NAMESPACE, "Default")
            && node
                .attribute_ns("", "Extension")
                .is_some_and(|extension| extension.eq_ignore_ascii_case("rels"))
    }) {
        if node.attribute_ns("", "ContentType")
            != Some(opc_signature_parts::RELATIONSHIPS_CONTENT_TYPE)
        {
            return Err("SIGNATURE_INVALID_PACKAGE: relationships content-type collision".into());
        }
    } else {
        let mut node = Element::new(opc_signature_parts::CONTENT_TYPES_NAMESPACE, "Default");
        node.set_attr("Extension", "rels");
        node.set_attr(
            "ContentType",
            opc_signature_parts::RELATIONSHIPS_CONTENT_TYPE,
        );
        root.push(node);
    }
    Ok(())
}

#[cfg(test)]
#[path = "package_signature_tests.rs"]
pub(crate) mod tests;
