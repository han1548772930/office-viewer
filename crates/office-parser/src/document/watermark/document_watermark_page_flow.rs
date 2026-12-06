//! Verify current native parts and media before undoing a disposable physical
//! page projection. No stale fragment is replayed into externally edited Word.
use std::{collections::{BTreeMap, BTreeSet}, io::{Read, Seek}};
use office_io_common::{
    chart_xml, conditional_format_xml as native, document_custom_xml as opc,
    document_watermark::{self as contract, Source},
    document_watermark_page_flow as flow, sheet_watermark::media_fingerprint,
};
use zip::ZipArchive;
use super::Names;

const MAX_BYTES: usize = 64 * 1024 * 1024;
fn account(bytes: &mut usize, count: usize) -> Result<(), String> {
    *bytes = bytes.checked_add(count).filter(|value| *value <= MAX_BYTES).ok_or("DOCX_WATERMARK_PAGE_FLOW_LIMIT: current XML/media exceed 64 MiB")?; Ok(())
}
pub(crate) fn restore<R: Read + Seek>(archive: &mut ZipArchive<R>, names: &Names, source: &Source) -> Result<Option<BTreeMap<String, Vec<u8>>>, String> {
    let mut paths = BTreeSet::new();
    for flow in &source.page_flows {
        paths.insert(flow.part_name.clone());
        if !flow.derived_links.is_empty() { paths.insert(opc::relationship_part(&flow.part_name)); }
        paths.extend(flow.derived_links.iter().map(|link| link.part_name.clone()));
    }
    paths.extend(source.page_flow_dependencies.keys().cloned());
    paths.extend(source.physical_layout_sources.keys().cloned());
    paths.extend(source.projections.iter().map(|proof| proof.part_name.clone()));
    let mut documents = BTreeMap::new(); let mut bytes = 0usize;
    for path in paths {
        let Some(xml) = names.xml(archive, &path, chart_xml::MAX_XML_BYTES)? else { return Ok(None); };
        account(&mut bytes, xml.len())?; documents.insert(opc::part_name_key(&path)?, xml);
    }
    // These include dedicated page drawings and every generated header tile.
    // An edited relation, media, wrapper or duplicate native ID rejects inverse.
    let mut media = BTreeMap::<String, String>::new();
    for proof in &source.projections {
        let key = opc::part_name_key(&proof.part_name)?;
        let Some(xml) = documents.get(&key) else { return Ok(None); };
        let root = chart_xml::parse(xml)?;
        let choices = root.descendants("drawing").into_iter().filter(|node|
            contract::drawing_identity(node) == Some((proof.drawing_id.as_str(), proof.relationship_id.as_str()))).collect::<Vec<_>>();
        let [drawing] = choices.as_slice() else { return Ok(None); };
        if contract::native_signature(drawing) != proof.native_signature { return Ok(None); }
        let relationships = names.relationships(archive, &proof.part_name)?;
        let choices = relationships.iter().filter(|relation| relation.id == proof.relationship_id && !relation.external && opc::relationship_is(&relation.kind, "image")).collect::<Vec<_>>();
        let [relationship] = choices.as_slice() else { return Ok(None); };
        let target = opc::resolve_target(&proof.part_name, &relationship.target)?; let target_key = opc::part_name_key(&target)?;
        let signature = if let Some(signature) = media.get(&target_key) { signature.clone() } else {
            let Some(data) = names.bytes(archive, &target, opc::MAX_PART_BYTES)? else { return Ok(None); };
            account(&mut bytes, data.len())?; let signature = media_fingerprint(&data); media.insert(target_key, signature.clone()); signature
        };
        if signature != proof.media_signature { return Ok(None); }
    }
    for (part, expected) in &source.page_flow_dependencies {
        let Some(xml) = documents.get(&opc::part_name_key(part)?) else { return Ok(None); };
        if flow::signature(&native::parse(xml)?) != *expected { return Ok(None); }
    }
    for part in &source.page_flows {
        if part.derived_links.is_empty() { continue; }
        let relationship_part = opc::relationship_part(&part.part_name);
        let Some(xml) = documents.get(&opc::part_name_key(&relationship_part)?) else { return Ok(None); };
        let root = native::parse(xml)?;
        for link in &part.derived_links {
            let choices = root.children.iter().filter(|node| node.is(opc::RELATIONSHIP_NAMESPACE, "Relationship") && node.attribute_ns("", "Id") == Some(link.relationship_id.as_str())).collect::<Vec<_>>();
            let [relation] = choices.as_slice() else { return Ok(None); };
            if flow::signature(relation) != link.relationship_signature || relation.attribute_ns("", "TargetMode").is_some()
                || relation.attribute_ns("", "Type").is_none_or(|kind| !opc::relationship_is(kind, &link.kind)) { return Ok(None); }
            let Some(target) = relation.attribute_ns("", "Target") else { return Ok(None); };
            if opc::part_name_key(&opc::resolve_target(&part.part_name, target)?)? != opc::part_name_key(&link.part_name)? { return Ok(None); }
            let Some(xml) = documents.get(&opc::part_name_key(&link.part_name)?) else { return Ok(None); };
            if flow::signature(&native::parse(xml)?) != link.part_signature { return Ok(None); }
        }
    }
    let mut replacements = BTreeMap::new();
    for part in &source.page_flows {
        let key = opc::part_name_key(&part.part_name)?;
        let Some(xml) = documents.get(&key) else { return Ok(None); };
        let Some(original) = flow::restore(xml, part)? else { return Ok(None); };
        replacements.insert(key, original.into_bytes());
    }
    // The same settings/body/notes used to compute physical pages must still
    // agree after inverse. This is checked before any replacement is published.
    for (part, expected) in &source.physical_layout_sources {
        let key = opc::part_name_key(part)?;
        let xml = if let Some(data) = replacements.get(&key) { std::str::from_utf8(data).map_err(|error| error.to_string())? }
            else { documents.get(&key).map(String::as_str).ok_or("DOCX_WATERMARK_PAGE_FLOW_INVALID: layout part vanished")? };
        let proofs = source.projections.iter().filter(|proof| opc::part_name_key(&proof.part_name).is_ok_and(|part| part == key)).cloned().collect::<Vec<_>>();
        if contract::layout_source_signature(&chart_xml::parse(xml)?, &proofs) != *expected { return Ok(None); }
    }
    for part in &source.page_flows {
        if part.derived_links.is_empty() { continue; }
        let owner_key = opc::part_name_key(&part.part_name)?;
        let owner = replacements.get(&owner_key).ok_or("DOCX_WATERMARK_PAGE_FLOW_INVALID: derived story links have no inverse owner")?;
        let native = chart_xml::parse(std::str::from_utf8(owner).map_err(|error| error.to_string())?)?;
        fn referenced(node: &chart_xml::Node, id: &str) -> bool {
            node.expanded_attrs.get(contract::REL_NS).is_some_and(|attributes| attributes.values().any(|value| value == id))
                || node.children.iter().any(|node| referenced(node, id))
        }
        if part.derived_links.iter().any(|link| referenced(&native, &link.relationship_id)) { return Ok(None); }
        let path = opc::relationship_part(&part.part_name); let key = opc::part_name_key(&path)?;
        let mut relationships = native::parse(documents.get(&key).ok_or("DOCX_WATERMARK_PAGE_FLOW_INVALID: derived relationship owner vanished")?)?;
        relationships.replace_children(|node| node.is(opc::RELATIONSHIP_NAMESPACE, "Relationship") && part.derived_links.iter().any(|link|
            node.attribute_ns("", "Id") == Some(link.relationship_id.as_str()) && flow::signature(node) == link.relationship_signature), Vec::new());
        replacements.insert(key, relationships.render().into_bytes());
    }
    Ok(Some(replacements))
}
