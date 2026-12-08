//! Restore author configuration only while every associated native drawing and
//! image still agrees. Changed/deleted native content wins over stale source.
use std::{collections::{BTreeMap, BTreeSet}, io::{Read, Seek, Cursor, Write}};
use office_io_common::{chart_xml::{self, Node}, document_custom_xml as opc, document_watermark as contract, sheet_watermark::media_fingerprint};
use serde_json::{Value, json};
use zip::{ZipArchive, ZipWriter, write::FileOptions};
use crate::document_format_sidecar::{Element, parse_xml};
#[cfg(test)]
#[path = "document_watermark_tests.rs"]
mod tests;
#[path = "document_watermark_page_flow.rs"]
mod page_flow;
#[path = "document_watermark_package_proof.rs"]
mod package_proof;

#[derive(Clone, Copy, PartialEq, Eq)]
enum RestorationPhase { Native, Verified, Authored }

const MAX_RETAINED_BYTES: usize = 64 * 1024 * 1024;
const MAX_PACKAGE_BYTES: u64 = 256 * 1024 * 1024;

#[derive(Default)]
pub(crate) struct DocumentWatermarkRestoration {
    pub watermark: Option<Value>,
    pub warnings: Vec<String>,
    /// Auxiliary OPC equivalence is needed only after the original native
    /// guards reject the current serialization.
    pub(crate) native_guards_accepted: bool,
    /// A rejected main-document inverse leaves the current native sectPr in force.
    pub(crate) main_page_flow_changed: bool,
    /// Owned temporary source for the one Duke parse and all later story readers.
    /// No application/source model may observe a mixture of these two packages.
    pub sanitized_package: Option<Vec<u8>>,
    /// Sidecar-owned art remains native if its author proof is stale. It must
    /// not be imported a second time as a new independent author rule.
    pub native_projection_owners: BTreeSet<(String, String)>,
}
pub(crate) struct Names { values: BTreeMap<String, Option<usize>> }
impl Names {
    pub(crate) fn read<R: Read + Seek>(archive: &mut ZipArchive<R>) -> Result<Self, String> {
        if archive.len() > 50_000 { return Err("DOCX_WATERMARK_LIMIT: too many ZIP parts".into()); }
        let mut values = BTreeMap::new();
        for index in 0..archive.len() {
            let entry = archive.by_index(index).map_err(|error| error.to_string())?;
            if entry.is_dir() { continue; }
            let name = entry.name().map_err(|error| error.to_string())?;
            for key in [opc::part_name_from_zip(&name), opc::canonical_part_name(&name)].into_iter().filter_map(Result::ok).map(|name| name.to_ascii_lowercase()) {
                let previous = values.entry(key).or_insert(Some(index));
                if *previous != Some(index) { *previous = None; }
            }
        }
        Ok(Self { values })
    }
    pub(crate) fn bytes<R: Read + Seek>(&self, archive: &mut ZipArchive<R>, part: &str, maximum: usize) -> Result<Option<Vec<u8>>, String> {
        let index = match self.values.get(&opc::part_name_key(part)?) {
            Some(Some(index)) => *index,
            Some(None) => return Err(format!("DOCX_WATERMARK_AMBIGUOUS_PART: {part}")),
            None => return Ok(None),
        };
        let entry = archive.by_index(index).map_err(|error| error.to_string())?;
        if entry.size() > maximum as u64 { return Err(format!("DOCX_WATERMARK_LIMIT: {part} exceeds its source budget")); }
        let mut bytes = Vec::new();
        bytes.try_reserve_exact(entry.size() as usize).map_err(|_| "DOCX_WATERMARK_LIMIT: source allocation failed")?;
        entry.take(maximum as u64 + 1).read_to_end(&mut bytes).map_err(|error| error.to_string())?;
        if bytes.len() > maximum { return Err("DOCX_WATERMARK_LIMIT: package part exceeds its source budget".into()); }
        Ok(Some(bytes))
    }
    pub(crate) fn xml<R: Read + Seek>(&self, archive: &mut ZipArchive<R>, part: &str, maximum: usize) -> Result<Option<String>, String> {
        self.bytes(archive, part, maximum)?.map(|bytes| opc::decode_xml_text(&bytes, maximum).map(|(xml, _, _)| opc::normalize_xml_encoding(xml))).transpose()
    }
    pub(crate) fn relationships<R: Read + Seek>(&self, archive: &mut ZipArchive<R>, owner: &str) -> Result<Vec<opc::CustomXmlRelationship>, String> {
        self.xml(archive, &opc::relationship_part(owner), opc::MAX_PART_BYTES)?.map(|xml| opc::relationships(&xml)).transpose().map(Option::unwrap_or_default)
    }
}

struct NativeDrawing { part: String, id: String, relationship: String, native: String, media: String, start: usize, end: usize }
fn dedicated_projection_run_attributes(native: &Node) -> bool {
    // Namespace declarations are excluded by chart_xml. A copied fragment may
    // also carry MCE Ignorable without introducing author run properties.
    native.expanded_attrs.iter().all(|(namespace, attributes)| {
        namespace == "http://schemas.openxmlformats.org/markup-compatibility/2006"
            && attributes.keys().all(|name| name == "Ignorable")
    })
}
fn drawing_ranges(source: &Element, native: &Node, result: &mut Vec<(usize, usize, String, String, String)>) -> Result<(), String> {
    // The writer uses a dedicated run containing only its drawing. Removing
    // that exact unchanged run leaves no derived empty header paragraph/run.
    if native.name == "r" && native.namespace.as_deref() == Some(contract::WORD_NS) && dedicated_projection_run_attributes(native)
        && native.text.trim().is_empty() && native.children.len() == 1 {
        if let Some((id, relationship)) = contract::drawing_identity(&native.children[0]) {
            result.push((source.start, source.end, id.into(), relationship.into(), contract::native_signature(&native.children[0])));
            return Ok(());
        }
    }
    if let Some((id, relationship)) = contract::drawing_identity(native) {
        result.push((source.start, source.end, id.into(), relationship.into(), contract::native_signature(native)));
        return Ok(());
    }
    if source.children.len() != native.children.len() { return Err("DOCX_WATERMARK_INVALID: native/source XML trees disagree".into()); }
    for (source, native) in source.children.iter().zip(&native.children) { drawing_ranges(source, native, result)?; }
    Ok(())
}
fn remove_image_relationships(xml: &str, ids: &BTreeSet<String>) -> Result<String, String> {
    let native = chart_xml::parse(xml)?; let source = parse_xml(xml)?;
    if native.name != "Relationships" || native.namespace.as_deref() != Some(opc::RELATIONSHIP_NAMESPACE) || source.children.len() != native.children.len() {
        return Err("DOCX_WATERMARK_INVALID: native image relationship owner".into());
    }
    let mut ranges = Vec::new();
    for (raw, node) in source.children.iter().zip(&native.children) {
        if node.name == "Relationship" && node.namespace == native.namespace && node.attribute_ns("", "Id").is_some_and(|id| ids.contains(id))
            && node.attribute_ns("", "Type").is_some_and(|kind| opc::relationship_is(kind, "image"))
            && node.attribute_ns("", "TargetMode") != Some("External") { ranges.push((raw.start, raw.end)); }
    }
    let mut result = xml.to_owned();
    for (start, end) in ranges.into_iter().rev() { result.replace_range(start..end, ""); }
    Ok(result)
}
fn remove_materialized_header_refs(xml: &str, links: &BTreeSet<(u32, String)>) -> Result<String, String> {
    fn visit(source: &Element, native: &Node, index: &mut u32, links: &BTreeSet<(u32, String)>, ranges: &mut Vec<(usize, usize)>) -> Result<(), String> {
        if native.name == "sectPrChange" && native.namespace.as_deref() == Some(contract::WORD_NS) { return Ok(()); }
        if source.children.len() != native.children.len() { return Err("DOCX_WATERMARK_INVALID: section source trees disagree".into()); }
        if native.name == "sectPr" && native.namespace.as_deref() == Some(contract::WORD_NS) {
            for (raw, reference) in source.children.iter().zip(&native.children) {
                if reference.name != "headerReference" || reference.namespace.as_deref() != Some(contract::WORD_NS) { continue; }
                let story = match reference.attribute_ns(contract::WORD_NS, "type") { Some("default") => "header", Some("first") => "firstPageHeader", Some("even") => "evenPageHeader", _ => continue };
                if links.contains(&(*index, story.into())) { ranges.push((raw.start, raw.end)); }
            }
            *index += 1; return Ok(());
        }
        for (source, native) in source.children.iter().zip(&native.children) { visit(source, native, index, links, ranges)?; }
        Ok(())
    }
    let mut ranges = Vec::new();
    visit(&parse_xml(xml)?, &chart_xml::parse(xml)?, &mut 0, links, &mut ranges)?;
    let mut result = xml.to_owned();
    for (start, end) in ranges.into_iter().rev() { result.replace_range(start..end, ""); }
    Ok(result)
}

pub(crate) fn sanitize_package<R: Read + Seek>(archive: &mut ZipArchive<R>, names: &Names, replacements: &BTreeMap<String, Vec<u8>>) -> Result<Vec<u8>, String> {
    let mut output = ZipWriter::new(Cursor::new(Vec::new()));
    let options = FileOptions::<()>::default().compression_method(zip::CompressionMethod::Deflated);
    let mut uncompressed = 0u64;
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).map_err(|error| error.to_string())?;
        if entry.is_dir() { continue; }
        let name = entry.name().map_err(|error| error.to_string())?.to_owned();
        let key = opc::part_name_key(&opc::part_name_from_zip(&name)?)?;
        if names.values.get(&key) != Some(&Some(index)) { return Err("DOCX_WATERMARK_AMBIGUOUS_PART: temporary source cannot merge aliased ZIP entries".into()); }
        let replacement = replacements.get(&key);
        let size = replacement.map_or(entry.size(), |value| value.len() as u64);
        uncompressed = uncompressed.checked_add(size).filter(|bytes| *bytes <= MAX_PACKAGE_BYTES).ok_or("DOCX_WATERMARK_LIMIT: temporary package exceeds 256 MiB uncompressed")?;
        output.start_file(name, options).map_err(|error| error.to_string())?;
        if let Some(bytes) = replacement { output.write_all(bytes).map_err(|error| error.to_string())?; }
        else {
            let copied = std::io::copy(&mut entry.by_ref().take(size + 1), &mut output).map_err(|error| error.to_string())?;
            if copied != size { return Err("DOCX_WATERMARK_INVALID: temporary package part size disagrees".into()); }
        }
    }
    let bytes = output.finish().map_err(|error| error.to_string())?.into_inner();
    if bytes.len() as u64 > MAX_PACKAGE_BYTES { return Err("DOCX_WATERMARK_LIMIT: temporary package exceeds compressed budget".into()); }
    Ok(bytes)
}

fn restore_authored<R: Read + Seek>(archive: &mut ZipArchive<R>, phase: RestorationPhase) -> Result<DocumentWatermarkRestoration, String> {
    let names = Names::read(archive)?;
    let root_relations = names.xml(archive, "_rels/.rels", opc::MAX_PART_BYTES)?.map(|xml| opc::relationships(&xml)).transpose()?.unwrap_or_default();
    let mains = root_relations.iter().filter(|relation| opc::relationship_is(&relation.kind, "officeDocument")).collect::<Vec<_>>();
    let main = match mains.as_slice() {
        [] => "word/document.xml".into(),
        [relation] if !relation.external => opc::resolve_target("", &relation.target)?,
        _ => return Err("DOCX_WATERMARK_INVALID: document OPC root must identify one internal main part".into()),
    };
    let relations = names.relationships(archive, &main)?;
    let mut source = None;
    let mut source_part = None;
    let mut package_proof_source = None;
    let mut package_proof_part = None;
    let mut package_proof_warning = None;
    let mut retained = 0usize;
    for relation in relations.iter().filter(|relation| opc::relationship_is(&relation.kind, "customXml") && !relation.external) {
        let part = opc::resolve_target(&main, &relation.target)?;
        let Some(xml) = names.xml(archive, &part, office_io_common::document_watermark_package_proof::MAX_XML_BYTES)? else { continue; };
        retained = retained.checked_add(xml.len()).filter(|value| *value <= MAX_RETAINED_BYTES).ok_or("DOCX_WATERMARK_LIMIT: source classification exceeds 64 MiB")?;
        let (root, namespace) = opc::xml_root_identity(&xml)?;
        if root == "documentWatermarks" && namespace.as_deref() == Some(contract::NAMESPACE) {
            if source.is_some() { return Err("DOCX_WATERMARK_INVALID: multiple authored watermark sources".into()); }
            source = Some(contract::Source::from_xml(&xml)?);
            source_part = Some(part);
        } else if root == "documentWatermarkPackageProof" && namespace.as_deref() == Some(office_io_common::document_watermark_package_proof::NAMESPACE) {
            if package_proof_part.is_some() { return Err("DOCX_WATERMARK_PACKAGE_PROOF_INVALID: multiple native package proofs".into()); }
            package_proof_part = Some(part);
            match office_io_common::document_watermark_package_proof::PackageProof::from_xml(&xml) {
                Ok(proof) => package_proof_source = Some(proof),
                Err(error) => package_proof_warning = Some(error),
            }
        }
    }
    let Some(mut source) = source else { return Ok(DocumentWatermarkRestoration::default()); };
    if phase == RestorationPhase::Native {
        if let (Some(proof), Some(proof_part), Some(source_part)) = (&package_proof_source, &package_proof_part, &source_part) {
            let mut native = restore_authored(archive, RestorationPhase::Verified)?;
            if native.native_guards_accepted {
                return Ok(native);
            }
            match package_proof::normalize(archive, &names, proof, &main, source_part, proof_part, &source) {
                Ok(Some(bytes)) => {
                    let mut current = ZipArchive::new(Cursor::new(bytes.as_slice())).map_err(|error| error.to_string())?;
                    let mut result = restore_authored(&mut current, RestorationPhase::Verified)?;
                    drop(current);
                    if !result.native_guards_accepted {
                        native.warnings.push("DOCX_WATERMARK_PACKAGE_NOT_EQUIVALENT: recorded package failed its original native guards".into());
                        return Ok(native);
                    }
                    if result.sanitized_package.is_none() { result.sanitized_package = Some(bytes); }
                    return Ok(result);
                }
                Ok(None) => {}
                Err(error) => {
                    match package_proof::invert(archive, &names, proof, &main, &source) {
                        Ok(result) => return Ok(result),
                        Err(detail) => native.warnings.push(detail),
                    }
                    native.warnings.push(error);
                }
            }
            return Ok(native);
        }
    }
    let mut stale_page_flow = false;
    if phase != RestorationPhase::Authored && (!source.page_flows.is_empty() || !source.page_flow_dependencies.is_empty()) {
        if let Some(mut replacements) = page_flow::restore(archive, &names, &source)? {
            let derived = source.page_flows.iter().flat_map(|flow| flow.derived_drawing_ids.iter().map(move |id| (flow.part_name.as_str(), id.as_str())))
                .collect::<BTreeSet<_>>();
            let mut restored_source = source.clone();
            restored_source.projections.retain(|projection| !derived.contains(&(projection.part_name.as_str(), projection.drawing_id.as_str())));
            restored_source.page_flows.clear(); restored_source.page_flow_dependencies.clear();
            let part = source_part.as_ref().ok_or("DOCX_WATERMARK_PAGE_FLOW_INVALID: verified author source part disappeared")?;
            replacements.insert(opc::part_name_key(part)?, restored_source.to_xml()?.into_bytes());
            let bytes = sanitize_package(archive, &names, &replacements)?;
            let mut current = ZipArchive::new(Cursor::new(bytes.as_slice())).map_err(|error| error.to_string())?;
            let mut result = restore_authored(&mut current, RestorationPhase::Authored)?;
            drop(current);
            if result.sanitized_package.is_none() { result.sanitized_package = Some(bytes); }
            if let Some(error) = package_proof_warning { result.warnings.push(error); }
            return Ok(result);
        }
        stale_page_flow = true;
    }
    let document_xml = names.xml(archive, &main, chart_xml::MAX_XML_BYTES)?.ok_or("DOCX_WATERMARK_INVALID: main part is missing")?;
    let document = chart_xml::parse(&document_xml)?;
    let referenced = document.descendants("headerReference").into_iter().filter(|node| node.namespace.as_deref() == Some(contract::WORD_NS))
        .filter_map(|node| node.attribute_ns(contract::REL_NS, "id")).collect::<BTreeSet<_>>();
    let mut parts = BTreeSet::from([main.clone()]);
    let mut relation_parts = BTreeMap::new();
    for relation in relations.iter().filter(|relation| referenced.contains(relation.id.as_str()) && opc::relationship_is(&relation.kind, "header") && !relation.external) {
        let part = opc::resolve_target(&main, &relation.target)?;
        parts.insert(part.clone()); relation_parts.insert(relation.id.as_str(), part);
    }
    let has_settings_source = source.physical_layout_sources.contains_key("word/settings.xml");
    for relation in relations.iter().filter(|relation| !relation.external && (["footnotes", "endnotes"].iter().any(|kind| opc::relationship_is(&relation.kind, kind))
        || has_settings_source && opc::relationship_is(&relation.kind, "settings"))) {
        parts.insert(opc::resolve_target(&main, &relation.target)?);
    }
    let mut section_stories = BTreeMap::<(u32, String), String>::new();
    let mut sections = Vec::new();
    fn current_sections<'a>(node: &'a Node, result: &mut Vec<&'a Node>) {
        if node.namespace.as_deref() != Some(contract::WORD_NS) || node.name == "sectPrChange" { return; }
        if node.name == "sectPr" { result.push(node); return; }
        for child in &node.children { current_sections(child, result); }
    }
    current_sections(&document, &mut sections);
    for (index, section) in sections.iter().enumerate() {
        for reference in section.children.iter().filter(|node| node.name == "headerReference" && node.namespace.as_deref() == Some(contract::WORD_NS)) {
            let story = match reference.attribute_ns(contract::WORD_NS, "type") { Some("default") => "header", Some("first") => "firstPageHeader", Some("even") => "evenPageHeader", _ => continue };
            if let Some(part) = reference.attribute_ns(contract::REL_NS, "id").and_then(|id| relation_parts.get(id)) {
                section_stories.insert((index as u32, story.into()), opc::part_name_key(part)?);
            }
        }
    }
    let mut documents = BTreeMap::new();
    let mut drawings = Vec::new();
    let mut media = BTreeMap::<String, String>::new();
    let expected = source.projections.iter().map(|proof| (proof.drawing_id.as_str(), proof.relationship_id.as_str(), proof.native_signature.as_str())).collect::<BTreeSet<_>>();
    for part in parts {
        let Some(xml) = names.xml(archive, &part, chart_xml::MAX_XML_BYTES)? else { continue; };
        retained = retained.checked_add(xml.len()).filter(|value| *value <= MAX_RETAINED_BYTES).ok_or("DOCX_WATERMARK_LIMIT: native stories exceed 64 MiB")?;
        let native = chart_xml::parse(&xml)?;
        if !["hdr", "document", "footnotes", "endnotes", "settings"].contains(&native.name.as_str()) || native.namespace.as_deref() != Some(contract::WORD_NS) { continue; }
        let mut ranges = Vec::new();
        drawing_ranges(&parse_xml(&xml)?, &native, &mut ranges)?;
        let relations = names.relationships(archive, &part)?;
        for (start, end, id, relationship, signature) in ranges {
            if !expected.contains(&(id.as_str(), relationship.as_str(), signature.as_str())) { continue; }
            let candidates = relations.iter().filter(|relation| relation.id == relationship && opc::relationship_is(&relation.kind, "image") && !relation.external).collect::<Vec<_>>();
            let [relation] = candidates.as_slice() else { continue; };
            let target = opc::resolve_target(&part, &relation.target)?;
            let key = opc::part_name_key(&target)?;
            let fingerprint = if let Some(value) = media.get(&key) { value.clone() } else {
                let Some(bytes) = names.bytes(archive, &target, opc::MAX_PART_BYTES)? else { continue; };
                retained = retained.checked_add(bytes.len()).filter(|value| *value <= MAX_RETAINED_BYTES).ok_or("DOCX_WATERMARK_LIMIT: native media exceeds 64 MiB")?;
                let fingerprint = media_fingerprint(&bytes); media.insert(key, fingerprint.clone()); fingerprint
            };
            drawings.push(NativeDrawing { part: part.clone(), id, relationship, native: signature, media: fingerprint, start, end });
        }
        documents.insert(opc::part_name_key(&part)?, xml);
    }
    let mut stale = BTreeSet::new(); let mut matches = Vec::new();
    if stale_page_flow {
        stale.extend(source.author.rules.iter().filter(|rule| matches!(rule.scope, contract::Scope::Pages { .. })).map(|rule| rule.id.clone()));
        for flow in &source.page_flows {
            stale.extend(source.projections.iter().filter(|projection| projection.part_name == flow.part_name && flow.derived_drawing_ids.contains(&projection.drawing_id)).map(|projection| projection.rule_id.clone()));
        }
    }
    for proof in &source.projections {
        let candidates = drawings.iter().enumerate().filter(|(_, native)| native.id == proof.drawing_id && native.relationship == proof.relationship_id
            && native.native == proof.native_signature && native.media == proof.media_signature).collect::<Vec<_>>();
        // Resolve the declared current part first. A relocated OPC part can be
        // discovered only by an otherwise unique, complete structural proof.
        let key = opc::part_name_key(&proof.part_name)?;
        let direct = candidates.iter().filter(|(_, native)| opc::part_name_key(&native.part).is_ok_and(|value| value == key)).collect::<Vec<_>>();
        let chosen = if direct.len() == 1 { Some(direct[0].0) } else if direct.is_empty() && candidates.len() == 1 { Some(candidates[0].0) } else { None };
        if let Some(index) = chosen { matches.push((proof, index)); } else { stale.insert(proof.rule_id.clone()); }
    }
    // Native section edits can reorder/delete the original sections. Resolve a
    // section-scoped rule through its verified current header references.
    for rule in &source.author.rules {
        if !matches!(rule.scope, contract::Scope::Section { .. }) || stale.contains(&rule.id) { continue; }
        let owners = matches.iter().filter(|(proof, _)| proof.rule_id == rule.id).map(|(_, index)| opc::part_name_key(&drawings[*index].part)).collect::<Result<BTreeSet<_>, _>>()?;
        if owners.is_empty() { continue; }
        let indices = section_stories.iter().filter(|(_, owner)| owners.contains(*owner)).map(|((index, _), _)| *index).collect::<BTreeSet<_>>();
        if indices.len() == 1 { source.section_indices.insert(rule.id.clone(), *indices.first().ok_or("DOCX_WATERMARK_INVALID: section index vanished")?); }
        else { stale.insert(rule.id.clone()); }
    }
    if source.author.rules.iter().any(|rule| matches!(rule.scope, contract::Scope::Pages { .. })) {
        let verified = matches.iter().map(|(proof, index)| {
            let mut proof = (*proof).clone(); proof.part_name.clone_from(&drawings[*index].part); proof
        }).collect::<Vec<_>>();
        let mut current_layout = Vec::new();
        for (part, xml) in &documents {
            let root = chart_xml::parse(xml)?;
            if ["document", "footnotes", "endnotes", "settings"].contains(&root.name.as_str()) {
                let proofs = verified.iter().filter(|proof| opc::part_name_key(&proof.part_name).is_ok_and(|key| &key == part)).cloned().collect::<Vec<_>>();
                current_layout.push(contract::layout_source_signature(&root, &proofs));
            }
        }
        let mut previous_layout = source.physical_layout_sources.values().cloned().collect::<Vec<_>>();
        current_layout.sort(); previous_layout.sort();
        if previous_layout.is_empty() || previous_layout != current_layout {
            for rule in &source.author.rules { if matches!(rule.scope, contract::Scope::Pages { .. }) { stale.insert(rule.id.clone()); } }
        }
    }
    let main_key = opc::part_name_key(&main)?;
    let main_page_flow_changed = stale_page_flow
        && source.page_flows.iter().any(|flow| {
            opc::part_name_key(&flow.part_name).is_ok_and(|part| part == main_key)
        });
    let mut restoration = DocumentWatermarkRestoration {
        native_guards_accepted: stale.is_empty() && !stale_page_flow,
        main_page_flow_changed,
        native_projection_owners: source.projections.iter().map(|proof| {
            Ok((opc::part_name_key(&proof.part_name)?, proof.drawing_id.clone()))
        }).collect::<Result<_, String>>()?,
        ..DocumentWatermarkRestoration::default()
    };
    if stale_page_flow {
        restoration.warnings.push(
            concat!(
                "DOCX_WATERMARK_PAGE_FLOW_NATIVE_CHANGED: current native page flow is authoritative; ",
                "stale source inverse was not applied."
            )
            .into(),
        );
    }
    for id in &stale { restoration.warnings.push(format!("DOCX_WATERMARK_NATIVE_CHANGED: {id}; current native drawing/media or deletion is authoritative; stale author configuration was not applied.")); }
    if let Some(error) = package_proof_warning { restoration.warnings.push(error); }
    for id in &source.unprojected_rules { restoration.warnings.push(format!("DOCX_WATERMARK_UNPROJECTED_SCOPE: {id}; authored scope is retained, but this source declared no equivalent native page projection.")); }
    let mut removals = BTreeMap::<String, Vec<(usize, usize)>>::new();
    let mut derived_relationships = BTreeMap::<String, BTreeSet<String>>::new();
    let mut projections = Vec::new(); let mut used = BTreeSet::new();
    for (proof, index) in matches {
        if stale.contains(&proof.rule_id) { continue; }
        if !used.insert(index) { return Err("DOCX_WATERMARK_INVALID: two authored projections claim one native drawing".into()); }
        let native = &drawings[index];
        removals.entry(opc::part_name_key(&native.part)?).or_default().push((native.start, native.end));
        derived_relationships.entry(opc::part_name_key(&native.part)?).or_default().insert(native.relationship.clone());
        projections.push(json!({ "partName": native.part, "drawingId": native.id, "relationshipId": native.relationship,
            "nativeSignature": native.native, "mediaSignature": native.media }));
    }
    let mut replacements = BTreeMap::new();
    for (part, mut ranges) in removals {
        let mut xml = documents.remove(&part).ok_or("DOCX_WATERMARK_INVALID: verified drawing owner vanished")?;
        ranges.sort_unstable();
        if ranges.windows(2).any(|pair| pair[0].1 > pair[1].0) { return Err("DOCX_WATERMARK_INVALID: overlapping native projection ranges".into()); }
        for (start, end) in ranges.into_iter().rev() { xml.replace_range(start..end, ""); }
        let remaining = chart_xml::parse(&xml)?;
        let mut references = BTreeSet::new();
        fn referenced_relations(node: &Node, result: &mut BTreeSet<String>) {
            if let Some(attributes) = node.expanded_attrs.get(contract::REL_NS) { result.extend(attributes.values().cloned()); }
            for child in &node.children { referenced_relations(child, result); }
        }
        referenced_relations(&remaining, &mut references);
        if let Some(ids) = derived_relationships.get_mut(&part) {
            ids.retain(|id| !references.contains(id));
            if !ids.is_empty() {
                let path = opc::relationship_part(&part);
                if let Some(relations) = names.xml(archive, &path, opc::MAX_PART_BYTES)? {
                    replacements.insert(opc::part_name_key(&path)?, remove_image_relationships(&relations, ids)?.into_bytes());
                }
            }
        }
        replacements.insert(part.clone(), xml.as_bytes().to_vec());
        documents.insert(part, xml);
    }
    let mut content_signatures = BTreeMap::<String, Vec<String>>::new();
    for (part, xml) in &documents { content_signatures.entry(contract::native_signature(&chart_xml::parse(xml)?)).or_default().push(part.clone()); }
    let mut story_links = Vec::new(); let mut restored_stories = BTreeSet::new();
    let mut native_links = BTreeSet::new();
    for association in &source.story_associations {
        let expected = opc::part_name_key(&association.part_name)?;
        let choices = content_signatures.get(&association.content_signature).map(Vec::as_slice).unwrap_or_default();
        let part = if choices.contains(&expected) { Some(&expected) } else if choices.len() == 1 { Some(&choices[0]) } else { None };
        let Some(part) = part else { continue; };
        let indices = section_stories.iter().filter(|((_, story), owner)| story == &association.story && *owner == part).map(|((index, _), _)| *index).collect::<Vec<_>>();
        let index = if indices.contains(&association.section_index) { Some(association.section_index) } else if indices.len() == 1 { Some(indices[0]) } else { None };
        let Some(index) = index else { continue; };
        if index == 0 && association.linked_to_previous || !restored_stories.insert((index, association.story.clone())) { continue; }
        if association.linked_to_previous {
            let previous = (0..index).rev().find_map(|position| section_stories.get(&(position, association.story.clone())));
            let previous_signature = previous.and_then(|part| documents.get(part)).map(|xml| chart_xml::parse(xml).map(|node| contract::native_signature(&node))).transpose()?;
            // A source declaration alone never relinks two edited native stories.
            if previous_signature.as_deref() != Some(association.content_signature.as_str()) { continue; }
            native_links.insert((index, association.story.clone()));
        }
        story_links.push(json!({ "sectionIndex": index, "story": association.story, "linkedToPrevious": association.linked_to_previous }));
    }
    if !native_links.is_empty() {
        let key = opc::part_name_key(&main)?;
        let xml = documents.get(&key).ok_or("DOCX_WATERMARK_INVALID: main source disappeared during link restoration")?;
        replacements.insert(key, remove_materialized_header_refs(xml, &native_links)?.into_bytes());
    }
    let has_authored_watermark = !source.author.rules.is_empty()
        || !source.projections.is_empty()
        || !source.story_associations.is_empty();
    source.author.rules.retain(|rule| !stale.contains(&rule.id));
    source.section_indices.retain(|id, _| !stale.contains(id));
    if has_authored_watermark {
        restoration.watermark = Some(json!({ "version": 1, "author": source.author, "sectionIndices": source.section_indices, "projections": projections, "storyLinks": story_links }));
    }
    if !replacements.is_empty() { restoration.sanitized_package = Some(sanitize_package(archive, &names, &replacements)?); }
    Ok(restoration)
}

pub(crate) fn restore<R: Read + Seek>(archive: &mut ZipArchive<R>) -> Result<DocumentWatermarkRestoration, String> {
    let mut authored = restore_authored(archive, RestorationPhase::Native)?;
    let authored_rules = authored.watermark.as_ref().and_then(|value| value["author"]["rules"].as_array()).map_or(0, Vec::len);
    let available = 256usize.saturating_sub(authored_rules);
    let native = if let Some(bytes) = authored.sanitized_package.take() {
        let mut current = ZipArchive::new(Cursor::new(bytes.as_slice())).map_err(|error| error.to_string())?;
        let native = crate::document_native_watermark::restore_with_owned(&mut current, available, &authored.native_projection_owners)?;
        drop(current);
        authored.sanitized_package = Some(bytes);
        native
    } else { crate::document_native_watermark::restore_with_owned(archive, available, &authored.native_projection_owners)? };
    crate::document_native_watermark::merge(authored, native)
}
