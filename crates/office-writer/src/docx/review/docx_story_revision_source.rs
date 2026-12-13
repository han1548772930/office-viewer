//! Check imported inline revision evidence against the original story XML.
//! The editable model writes the final revision state, including decisions;
//! source evidence only proves which native wrappers may be replaced.

use std::collections::BTreeMap;

use serde_json::Value;

use super::super::{get, paragraph_tabs, source_xml, table_writer};
use crate::ExportError;

fn invalid() -> ExportError {
    ExportError::invalid(
        "DOCX_STORY_REVISION_SOURCE: native revision evidence does not match its source",
    )
}

fn path(part: &str, node: &str) -> Option<String> {
    let (_, path) = node.split_once(&format!("/{part}/"))?;
    Some(path.strip_prefix("story/").unwrap_or(path).to_owned())
}

fn collect_owners<'a>(
    blocks: &'a [Value],
    owners: &mut BTreeMap<&'a str, &'a Value>,
    depth: usize,
) -> Result<(), ExportError> {
    if depth > 64 {
        return Err(invalid());
    }
    for block in blocks {
        let id = get(block, "id").as_str().ok_or_else(invalid)?;
        if owners.insert(id, block).is_some() {
            return Err(invalid());
        }
        if get(block, "type").as_str() == Some("table") {
            for group in table_writer::content_groups(get(get(block, "metadata"), "table"))? {
                collect_owners(group.blocks, owners, depth + 1)?;
            }
        }
    }
    Ok(())
}

struct Proof<'a> {
    path: String,
    source_row: Option<usize>,
    cell_texts: Option<&'a Value>,
    cell_revisions: Option<&'a Value>,
    cell_formats: Option<&'a Value>,
    structure_xml: Option<&'a str>,
    revision: &'a Value,
    used: bool,
}

fn proofs(content: &Value) -> Result<Vec<Proof<'_>>, ExportError> {
    let source = get(get(content, "metadata"), "officeStoryRevisionSource");
    if source.is_null() {
        return Ok(Vec::new());
    }
    if get(source, "version").as_u64() != Some(1) {
        return Err(invalid());
    }
    let part = get(source, "partName").as_str().ok_or_else(invalid)?;
    let owner_part = get(
        get(get(content, "metadata"), "officeStoryBlockSource"),
        "partName",
    );
    if owner_part.as_str() != Some(part) {
        return Err(invalid());
    }
    let mut owners = BTreeMap::new();
    collect_owners(
        get(content, "blocks").as_array().ok_or_else(invalid)?,
        &mut owners,
        0,
    )?;
    let records = get(source, "revisions")
        .as_array()
        .filter(|records| records.len() <= 20_000)
        .ok_or_else(invalid)?;
    let mut result = Vec::with_capacity(records.len());
    for record in records {
        let block = owners.get(get(record, "blockId").as_str().ok_or_else(invalid)?);
        let revision = get(record, "revision");
        let refs = get(revision, "sourceRefs")
            .as_array()
            .filter(|refs| !refs.is_empty())
            .ok_or_else(invalid)?;
        let reference = &refs[0];
        let mut node = get(reference, "nodeId").as_str().ok_or_else(invalid)?;
        let target = get(revision, "scope").as_str();
        let table_row = target == Some("table_row");
        let table_cell = target == Some("table_cell");
        let deleted_row = table_row && get(revision, "kind").as_str() == Some("deletion");
        let mut property_suffix = String::new();
        let source_row = if table_row {
            let row = get(record, "sourceRow")
                .as_u64()
                .and_then(|row| usize::try_from(row).ok())
                .ok_or_else(invalid)?;
            if deleted_row {
                if refs.len() != 1
                    || get(revision, "sourceIndex").as_u64() != Some(row as u64)
                    || !get(reference, "start").is_null()
                    || !get(reference, "end").is_null()
                    || get(record, "cellTexts")
                        .as_array()
                        .is_none_or(Vec::is_empty)
                {
                    return Err(invalid());
                }
            } else {
                node = node
                    .strip_suffix(&format!("/row/{row}/cell/0"))
                    .ok_or_else(invalid)?;
                if !refs.iter().enumerate().all(|(cell, source)| {
                    get(source, "partName") == get(reference, "partName")
                        && get(source, "story") == get(reference, "story")
                        && get(source, "offsetEncoding").as_str() == Some("utf-16")
                        && get(source, "nodeId").as_str()
                            == Some(format!("{node}/row/{row}/cell/{cell}").as_str())
                        && get(source, "start").is_null()
                        && get(source, "end").is_null()
                }) {
                    return Err(invalid());
                }
                if get(revision, "kind").as_str() == Some("formatting") {
                    property_suffix = format!("/row/{row}");
                }
            }
            Some(row)
        } else if table_cell {
            let row = get(record, "sourceRow").as_u64().ok_or_else(invalid)?;
            let cell = get(record, "sourceCell").as_u64().ok_or_else(invalid)?;
            if refs.len() != 1
                || !get(reference, "start").is_null()
                || !get(reference, "end").is_null()
                || get(revision, "kind").as_str() != Some("formatting")
            {
                return Err(invalid());
            }
            property_suffix = format!("/row/{row}/cell/{cell}");
            node = node.strip_suffix(&property_suffix).ok_or_else(invalid)?;
            None
        } else {
            if refs.len() != 1 {
                return Err(invalid());
            }
            None
        };
        if get(reference, "partName").as_str() != Some(part)
            || !matches!(get(reference, "story").as_str(), Some("header" | "footer"))
            || get(reference, "offsetEncoding").as_str() != Some("utf-16")
            || !matches!(
                get(revision, "scope").as_str(),
                Some(
                    "text"
                        | "paragraph_mark"
                        | "paragraph"
                        | "table_row"
                        | "table"
                        | "table_grid"
                        | "table_cell"
                )
            )
        {
            return Err(invalid());
        }
        // A complete deleted paragraph is no longer in the live story; its
        // import-time ownership evidence remains independently auditable.
        let owned = if let Some(block) = block {
            let metadata = get(block, "metadata");
            metadata
                .get("sourceRefs")
                .unwrap_or_else(|| get(get(metadata, "source"), "sourceRefs"))
        } else {
            get(record, "ownerRefs")
        };
        if !owned.as_array().into_iter().flatten().any(|owner| {
            get(owner, "partName") == get(reference, "partName")
                && get(owner, "story") == get(reference, "story")
                && get(owner, "nodeId").as_str() == Some(node)
        }) {
            return Err(invalid());
        }
        result.push(Proof {
            path: path(part, node).ok_or_else(invalid)? + &property_suffix,
            source_row,
            cell_texts: deleted_row.then(|| get(record, "cellTexts")),
            cell_revisions: record.get("cellRevisions"),
            cell_formats: record.get("cellFormats"),
            structure_xml: record.get("structureXml").and_then(Value::as_str),
            revision,
            used: false,
        });
    }
    Ok(result)
}

struct ArchivedRowEvidence {
    texts: Value,
    revisions: Option<Value>,
    formats: Option<Value>,
}

fn archived_row_cells(node: &source_xml::Element) -> Option<ArchivedRowEvidence> {
    fn allowed_properties(node: &source_xml::Element) -> bool {
        !node.local.ends_with("Change")
            && ![
                "ins",
                "del",
                "moveTo",
                "moveFrom",
                "cellIns",
                "cellDel",
                "cellMerge",
                "sectPr",
                "numPr",
            ]
            .iter()
            .any(|tag| node.is_word(tag))
            && !node
                .attributes
                .iter()
                .any(|attribute| attribute.namespace.ends_with("/relationships"))
            && node.children().all(allowed_properties)
    }
    fn ordinary_run(node: &source_xml::Element, deleted: bool) -> bool {
        let visible = if deleted { "delText" } else { "t" };
        node.is_word("r")
            && node.children().all(|prop| {
                prop.is_word("rPr") && allowed_properties(prop)
                    || !deleted && paragraph_tabs::supported_positioned_source(prop)
                    || [visible, "tab", "br", "cr", "noBreakHyphen", "softHyphen"]
                        .iter()
                        .any(|tag| prop.is_word(tag))
                        && prop.children().next().is_none()
            })
    }
    fn paragraph_format(properties: &source_xml::Element) -> Option<Value> {
        let mut markers = properties
            .children()
            .filter(|prop| prop.is_word("pPrChange"));
        let Some(marker) = markers.next() else {
            return allowed_properties(properties).then_some(Value::Null);
        };
        let previous = marker.child("pPr")?;
        if markers.next().is_some()
            || marker.children().count() != 1
            || !supported_change_attributes(marker)
            || !allowed_properties(previous)
            || properties
                .children()
                .any(|prop| !prop.is_word("pPrChange") && !allowed_properties(prop))
        {
            return None;
        }
        Some(serde_json::json!({
            "sourceId": marker.attribute("id")?, "author": marker.attribute("author"), "date": marker.attribute("date"),
            "sourceAuthorId": source_author_id(marker),
            "properties": { "before": format_properties(previous, "pPrChange"), "after": format_properties(properties, "pPrChange") }
        }))
    }
    let mut cells = Vec::new();
    let mut revisions_by_cell = Vec::new();
    let mut formats_by_cell = Vec::new();
    let mut has_revisions = false;
    let mut has_formats = false;
    for child in node.children() {
        if child.is_word("trPr") {
            if !child
                .children()
                .all(|prop| prop.is_word("del") || allowed_properties(prop))
            {
                return None;
            }
            continue;
        }
        if !child.is_word("tc") {
            return None;
        }
        let mut paragraphs = Vec::new();
        let mut revisions_by_paragraph = Vec::new();
        let mut formats_by_paragraph = Vec::new();
        for paragraph in child.children() {
            if paragraph.is_word("tcPr") && allowed_properties(paragraph) {
                continue;
            }
            if !paragraph.is_word("p") {
                return None;
            }
            let mut captured = String::new();
            let mut revisions = Vec::new();
            let mut format = None;
            for run in paragraph.children() {
                if run.is_word("pPr") {
                    if format.is_some() {
                        return None;
                    }
                    format = Some(paragraph_format(run)?);
                    continue;
                }
                if ordinary_run(run, false) {
                    captured.push_str(&text(run, false)?.replace("\r\n", " ").replace('\r', " "));
                    continue;
                }
                let deleted = run.is_word("del");
                if !deleted && !run.is_word("ins")
                    || !supported_change_attributes(run)
                    || !run.text().trim().is_empty()
                    || run.children().next().is_none()
                    || !run.children().all(|child| ordinary_run(child, deleted))
                {
                    return None;
                }
                let marker_text = text(run, deleted)?;
                let source_id = run.attribute("id")?;
                if marker_text.is_empty() || source_id.parse::<i64>().is_err() {
                    return None;
                }
                let start = captured.encode_utf16().count();
                if !deleted {
                    captured.push_str(&marker_text);
                }
                let end = start
                    + if deleted {
                        0
                    } else {
                        marker_text.encode_utf16().count()
                    };
                revisions.push(serde_json::json!({
                    "kind": if deleted { "deletion" } else { "insertion" },
                    "sourceId": source_id, "author": run.attribute("author"), "date": run.attribute("date"),
                    "sourceAuthorId": source_author_id(run), "startOffset": start, "endOffset": end, "text": marker_text
                }));
                has_revisions = true;
            }
            paragraphs.push(captured);
            revisions_by_paragraph.push(revisions);
            let format = format.unwrap_or(Value::Null);
            has_formats |= !format.is_null();
            formats_by_paragraph.push(format);
        }
        cells.push(paragraphs);
        revisions_by_cell.push(revisions_by_paragraph);
        formats_by_cell.push(formats_by_paragraph);
    }
    Some(ArchivedRowEvidence {
        texts: serde_json::json!(cells),
        revisions: has_revisions.then(|| serde_json::json!(revisions_by_cell)),
        formats: has_formats.then(|| serde_json::json!(formats_by_cell)),
    })
}

fn mapped_deleted_table_row(
    node: &source_xml::Element,
    marker: &source_xml::Element,
    path: &str,
    row: usize,
    proofs: &mut [Proof<'_>],
) -> bool {
    if !supported_change_attributes(marker)
        || marker.children().next().is_some()
        || !marker.text().trim().is_empty()
        || node.child("trPr").is_none_or(|props| {
            props
                .children()
                .filter(|child| child.is_word("del"))
                .count()
                != 1
        })
    {
        return false;
    }
    let evidence = archived_row_cells(node);
    let proof = proofs.iter_mut().find(|proof| {
        let revision = proof.revision;
        !proof.used
            && proof.path == path
            && proof.source_row == Some(row)
            && (if let Some(xml) = proof.structure_xml {
                matching_archived_row_structure(node, xml)
            } else {
                evidence.as_ref().is_some_and(|evidence| {
                    proof.cell_texts == Some(&evidence.texts)
                        && proof.cell_revisions == evidence.revisions.as_ref()
                        && proof.cell_formats == evidence.formats.as_ref()
                })
            })
            && get(revision, "kind").as_str() == Some("deletion")
            && get(revision, "sourceId").as_str() == marker.attribute("id")
            && get(revision, "author").as_str() == marker.attribute("author")
            && get(revision, "date").as_str() == marker.attribute("date")
            && get(revision, "sourceAuthorId").as_str() == source_author_id(marker)
    });
    if let Some(proof) = proof {
        proof.used = true;
        true
    } else {
        false
    }
}

fn matching_archived_row_structure(node: &source_xml::Element, xml: &str) -> bool {
    if xml.len() > 2_000_000 {
        return false;
    }
    let Ok(mut source) = source_xml::parse_xml(xml, false) else {
        return false;
    };
    if source_xml::canonicalize_office_namespaces(&mut source).is_err() {
        return false;
    }
    fn equal(left: &source_xml::Element, right: &source_xml::Element) -> bool {
        let attributes = |node: &source_xml::Element| {
            node.attributes
                .iter()
                .filter(|attribute| attribute.namespace != source_xml::XMLNS_NAMESPACE)
                .map(|attribute| {
                    (
                        (attribute.namespace.clone(), attribute.local.clone()),
                        attribute.value.clone(),
                    )
                })
                .collect::<BTreeMap<_, _>>()
        };
        if left.namespace != right.namespace
            || left.local != right.local
            || attributes(left) != attributes(right)
        {
            return false;
        }
        left.content.len() == right.content.len()
            && left
                .content
                .iter()
                .zip(&right.content)
                .all(|(left, right)| match (left, right) {
                    (source_xml::Content::Element(left), source_xml::Content::Element(right)) => {
                        equal(left, right)
                    }
                    (source_xml::Content::Text(left), source_xml::Content::Text(right)) => {
                        left == right
                    }
                    _ => false,
                })
    }
    equal(node, &source)
}

fn mapped_table_row(
    node: &mut source_xml::Element,
    path: &str,
    row: usize,
    proofs: &mut [Proof<'_>],
) {
    let cells = node.children().filter(|cell| cell.is_word("tc")).count();
    let Some(properties) = node.content.iter_mut().find_map(|child| match child {
        source_xml::Content::Element(child) if child.is_word("trPr") => Some(child),
        _ => None,
    }) else {
        return;
    };
    properties.content.retain(|content| {
        let source_xml::Content::Element(marker) = content else {
            return true;
        };
        if !marker.is_word("ins")
            || !supported_change_attributes(marker)
            || marker.children().next().is_some()
            || !marker.text().trim().is_empty()
        {
            return true;
        }
        let proof = proofs.iter_mut().find(|proof| {
            let revision = proof.revision;
            !proof.used
                && proof.path == path
                && proof.source_row == Some(row)
                && get(revision, "kind").as_str() == Some("insertion")
                && get(revision, "sourceId").as_str() == marker.attribute("id")
                && get(revision, "author").as_str() == marker.attribute("author")
                && get(revision, "date").as_str() == marker.attribute("date")
                && get(revision, "sourceAuthorId").as_str() == source_author_id(marker)
                && get(revision, "sourceRefs")
                    .as_array()
                    .is_some_and(|refs| refs.len() == cells)
        });
        if let Some(proof) = proof {
            proof.used = true;
            false
        } else {
            true
        }
    });
}

fn text(node: &source_xml::Element, deleted: bool) -> Option<String> {
    if node.namespace != source_xml::WORD_NAMESPACE {
        return None;
    }
    match node.local.as_str() {
        "t" => Some(node.text()),
        "delText" if deleted => Some(node.text()),
        "tab" => Some("\t".into()),
        "ptab" if !deleted && paragraph_tabs::supported_positioned_source(node) => Some("\t".into()),
        "cr" => Some("\n".into()),
        "br" if node
            .attribute("type")
            .is_none_or(|kind| kind == "textWrapping") =>
        {
            Some("\n".into())
        }
        "noBreakHyphen" => Some("\u{2011}".into()),
        "softHyphen" => Some("\u{ad}".into()),
        "rPr" | "pPr" | "proofErr" | "lastRenderedPageBreak" => Some(String::new()),
        "del" if !deleted => Some(String::new()),
        "r" | "ins" | "del" => {
            let mut result = String::new();
            for child in node.children() {
                result.push_str(&text(child, deleted)?);
            }
            Some(result)
        }
        _ => None,
    }
}

fn source_author_id(node: &source_xml::Element) -> Option<&str> {
    node.attributes
        .iter()
        .find(|attribute| attribute.namespace.is_empty() && attribute.local == "oouserid")
        .map(|attribute| attribute.value.as_str())
}

fn supported_change_attributes(node: &source_xml::Element) -> bool {
    node.attributes.iter().all(|attribute| {
        attribute.namespace == source_xml::XMLNS_NAMESPACE
            || attribute.namespace.is_empty() && attribute.local == "oouserid"
            || attribute.namespace == source_xml::WORD_NAMESPACE
                && matches!(attribute.local.as_str(), "id" | "author" | "date")
    })
}

fn check_wrapper(
    node: &source_xml::Element,
    path: &str,
    offset: usize,
    proofs: &mut [Proof<'_>],
    allow_nested: bool,
    archived: bool,
) -> bool {
    let deleted = node.is_word("del");
    if !supported_change_attributes(node)
        || node.children().any(|child| {
            !child.is_word("r") && !(allow_nested && (child.is_word("ins") || child.is_word("del")))
        })
    {
        return false;
    }
    let nested = node
        .children()
        .any(|child| child.is_word("ins") || child.is_word("del"));
    let hidden = archived || deleted;
    let Some(captured) = text(node, hidden).filter(|text| !text.is_empty() || nested) else {
        return false;
    };
    let end = offset
        + if hidden {
            0
        } else {
            captured.encode_utf16().count()
        };
    let expected_kind = if deleted { "deletion" } else { "insertion" };
    let matched = proofs.iter().position(|proof| {
        let revision = proof.revision;
        let reference = &get(revision, "sourceRefs")[0];
        !proof.used
            && proof.path == path
            && get(revision, "scope").as_str() == Some("text")
            && get(revision, "kind").as_str() == Some(expected_kind)
            && get(revision, "sourceId").as_str() == node.attribute("id")
            && get(revision, "author").as_str() == node.attribute("author")
            && get(revision, "date").as_str() == node.attribute("date")
            && get(revision, "sourceAuthorId").as_str() == source_author_id(node)
            && get(revision, "text").as_str() == Some(captured.as_str())
            && get(reference, "start").as_u64() == Some(offset as u64)
            && get(reference, "end").as_u64() == Some(end as u64)
    });
    let Some(index) = matched else {
        return false;
    };
    if nested {
        let mut child_offset = offset;
        for child in node.children() {
            let child_deleted = child.is_word("del");
            if (child_deleted || child.is_word("ins"))
                && !check_wrapper(child, path, child_offset, proofs, false, hidden)
            {
                return false;
            }
            if !hidden && !child_deleted {
                let Some(value) = text(child, false) else {
                    return false;
                };
                child_offset += value.encode_utf16().count();
            }
        }
    }
    proofs[index].used = true;
    true
}

fn check_mark(
    node: &source_xml::Element,
    path: &str,
    offset: usize,
    proofs: &mut [Proof<'_>],
) -> bool {
    if !node.is_word("ins") && !node.is_word("del")
        || node.children().next().is_some()
        || !node.text().trim().is_empty()
        || !supported_change_attributes(node)
    {
        return false;
    }
    let kind = if node.is_word("del") {
        "deletion"
    } else {
        "insertion"
    };
    let matched = proofs.iter_mut().find(|proof| {
        let revision = proof.revision;
        let reference = &get(revision, "sourceRefs")[0];
        !proof.used
            && proof.path == path
            && get(revision, "scope").as_str() == Some("paragraph_mark")
            && get(revision, "kind").as_str() == Some(kind)
            && get(revision, "sourceId").as_str() == node.attribute("id")
            && get(revision, "author").as_str() == node.attribute("author")
            && get(revision, "date").as_str() == node.attribute("date")
            && get(revision, "sourceAuthorId").as_str() == source_author_id(node)
            && get(reference, "start").as_u64() == Some(offset as u64)
            && get(reference, "end").as_u64() == Some(offset as u64)
    });
    if let Some(proof) = matched {
        proof.used = true;
        true
    } else {
        false
    }
}

fn normalize_deleted_text(node: &mut source_xml::Element) {
    if node.is_word("delText") {
        node.local = "t".into();
        node.name = "w:t".into();
    }
    for content in &mut node.content {
        if let source_xml::Content::Element(child) = content {
            normalize_deleted_text(child);
        }
    }
}

fn format_properties(node: &source_xml::Element, tag: &str) -> Value {
    Value::Array(node.children().filter(|child| !child.is_word(tag)).map(|child| {
        let attributes: BTreeMap<_, _> = child.attributes.iter()
            .filter(|attribute| attribute.namespace != source_xml::XMLNS_NAMESPACE)
            .map(|attribute| (if attribute.namespace == source_xml::WORD_NAMESPACE {
                format!("w:{}", attribute.local)
            } else { attribute.name.clone() }, attribute.value.clone())).collect();
        let name = if child.namespace == source_xml::WORD_NAMESPACE { format!("w:{}", child.local) } else { child.name.clone() };
        serde_json::json!({ "name": name, "attributes": attributes, "children": format_properties(child, tag) })
    }).collect())
}

fn normalized_proof_properties(value: &Value) -> Option<Value> {
    value
        .as_array()?
        .iter()
        .map(|property| {
            let empty = Value::Array(Vec::new());
            let children = normalized_proof_properties(property.get("children").unwrap_or(&empty))?;
            Some(serde_json::json!({
                "name": get(property, "name").as_str()?,
                "attributes": property.get("attributes").cloned().unwrap_or_else(|| serde_json::json!({})),
                "children": children
            }))
        })
        .collect::<Option<Vec<_>>>()
        .map(Value::Array)
}

fn check_format(
    properties: &source_xml::Element,
    path: &str,
    proofs: &mut [Proof<'_>],
    scope: &str,
    tag: &str,
) -> bool {
    fn nested_revision(node: &source_xml::Element) -> bool {
        (node.namespace == source_xml::WORD_NAMESPACE
            && (node.local.ends_with("Change")
                || matches!(node.local.as_str(), "ins" | "del" | "moveFrom" | "moveTo")))
            || node.children().any(nested_revision)
    }
    let changes: Vec<_> = properties
        .children()
        .filter(|node| node.is_word(tag))
        .collect();
    let [change] = changes.as_slice() else {
        return false;
    };
    let Some(previous) = change.child(&properties.local) else {
        return false;
    };
    if change.children().count() != 1
        || nested_revision(previous)
        || properties
            .children()
            .any(|child| !child.is_word(tag) && nested_revision(child))
        || !supported_change_attributes(change)
    {
        return false;
    }
    let before = format_properties(previous, tag);
    let after = format_properties(properties, tag);
    let matched = proofs.iter_mut().find(|proof| {
        let revision = proof.revision;
        !proof.used
            && proof.path == path
            && get(revision, "scope").as_str() == Some(scope)
            && get(revision, "kind").as_str() == Some("formatting")
            && get(revision, "sourceId").as_str() == change.attribute("id")
            && get(revision, "author").as_str() == change.attribute("author")
            && get(revision, "date").as_str() == change.attribute("date")
            && get(revision, "sourceAuthorId").as_str() == source_author_id(change)
            && normalized_proof_properties(get(get(revision, "properties"), "before")).as_ref()
                == Some(&before)
            && normalized_proof_properties(get(get(revision, "properties"), "after")).as_ref()
                == Some(&after)
    });
    if let Some(proof) = matched {
        proof.used = true;
        true
    } else {
        false
    }
}

fn strip_proven_format(
    properties: &mut source_xml::Element,
    path: &str,
    proofs: &mut [Proof<'_>],
    scope: &str,
    tag: &str,
) {
    if check_format(properties, path, proofs, scope, tag) {
        properties.content.retain(
            |content| !matches!(content, source_xml::Content::Element(change) if change.is_word(tag)),
        );
    }
}

fn flatten_wrapper(node: &mut source_xml::Element) {
    let mut contents = Vec::new();
    for mut content in std::mem::take(&mut node.content) {
        if let source_xml::Content::Element(child) = &mut content {
            if child.is_word("ins") || child.is_word("del") {
                if child.is_word("del") {
                    normalize_deleted_text(child);
                }
                contents.append(&mut child.content);
                continue;
            }
        }
        contents.push(content);
    }
    node.content = contents;
}

fn paragraph(node: &mut source_xml::Element, path: &str, proofs: &mut [Proof<'_>]) {
    let mut offset = Some(0usize);
    let mut contents = Vec::new();
    for mut content in std::mem::take(&mut node.content) {
        if let source_xml::Content::Element(child) = &mut content {
            if child.is_word("pPr") && check_format(child, path, proofs, "paragraph", "pPrChange") {
                child.content.retain(|item| !matches!(item, source_xml::Content::Element(change) if change.is_word("pPrChange")));
            }
            let deleted = child.is_word("del");
            let insertion = child.is_word("ins");
            let length = text(child, deleted).map(|text| {
                if deleted {
                    0
                } else {
                    text.encode_utf16().count()
                }
            });
            let mapped = (deleted || insertion)
                && offset
                    .is_some_and(|offset| check_wrapper(child, path, offset, proofs, true, false));
            offset = offset
                .zip(length)
                .and_then(|(start, length)| start.checked_add(length));
            if mapped {
                // Only the audit tree is flattened; the real output comes
                // from the current block/revision model in WriteContext.
                if deleted {
                    normalize_deleted_text(child);
                }
                flatten_wrapper(child);
                contents.append(&mut child.content);
                continue;
            }
        }
        contents.push(content);
    }
    node.content = contents;
    if let Some(offset) = offset {
        for content in &mut node.content {
            let source_xml::Content::Element(properties) = content else {
                continue;
            };
            if !properties.is_word("pPr") {
                continue;
            }
            for content in &mut properties.content {
                let source_xml::Content::Element(mark) = content else {
                    continue;
                };
                if !mark.is_word("rPr") {
                    continue;
                }
                mark.content.retain(|content| !matches!(content, source_xml::Content::Element(change) if check_mark(change, path, offset, proofs)));
            }
        }
    }
}

fn group(
    node: &mut source_xml::Element,
    prefix: &str,
    index: &mut usize,
    proofs: &mut [Proof<'_>],
    depth: usize,
) -> Result<(), ExportError> {
    if depth > 64 {
        return Err(invalid());
    }
    let mut removed_tables = Vec::new();
    for (position, content) in node.content.iter_mut().enumerate() {
        let source_xml::Content::Element(child) = content else {
            continue;
        };
        let path = if prefix.is_empty() {
            index.to_string()
        } else {
            format!("{prefix}/{index}")
        };
        if child.is_word("p") {
            paragraph(child, &path, proofs);
            *index += 1;
        } else if child.is_word("tbl") {
            for content in &mut child.content {
                if let source_xml::Content::Element(properties) = content {
                    if properties.is_word("tblPr") {
                        strip_proven_format(properties, &path, proofs, "table", "tblPrChange");
                    } else if properties.is_word("tblGrid") {
                        strip_proven_format(
                            properties,
                            &path,
                            proofs,
                            "table_grid",
                            "tblGridChange",
                        );
                    }
                }
            }
            let mut row = 0;
            let mut physical = 0;
            let mut deleted = 0;
            let contents = std::mem::take(&mut child.content);
            for mut content in contents {
                let source_xml::Content::Element(source_row) = &mut content else {
                    child.content.push(content);
                    continue;
                };
                if !source_row.is_word("tr") {
                    child.content.push(content);
                    continue;
                }
                let source_index = physical;
                physical += 1;
                if let Some(marker) = source_row
                    .child("trPr")
                    .and_then(|properties| properties.child("del"))
                {
                    if mapped_deleted_table_row(source_row, marker, &path, source_index, proofs) {
                        deleted += 1;
                    } else {
                        child.content.push(content);
                    }
                    continue;
                }
                mapped_table_row(source_row, &path, row, proofs);
                let row_path = format!("{path}/row/{row}");
                let mut cell = 0;
                for content in &mut source_row.content {
                    let source_xml::Content::Element(source_cell) = content else {
                        continue;
                    };
                    if source_cell.is_word("trPr") {
                        strip_proven_format(
                            source_cell,
                            &row_path,
                            proofs,
                            "table_row",
                            "trPrChange",
                        );
                    }
                    if !source_cell.is_word("tc") {
                        continue;
                    }
                    let cell_path = format!("{row_path}/cell/{cell}");
                    for content in &mut source_cell.content {
                        if let source_xml::Content::Element(properties) = content
                            && properties.is_word("tcPr")
                        {
                            strip_proven_format(
                                properties,
                                &cell_path,
                                proofs,
                                "table_cell",
                                "tcPrChange",
                            );
                        }
                    }
                    group(source_cell, &cell_path, &mut 0, proofs, depth + 1)?;
                    cell += 1;
                }
                row += 1;
                child.content.push(content);
            }
            if physical > 0
                && deleted == physical
                && child
                    .children()
                    .all(|node| node.is_word("tblPr") || node.is_word("tblGrid"))
            {
                removed_tables.push(position);
            }
            *index += 1;
        } else if child.is_word("sdt") || child.is_word("sdtContent") {
            // The production reader flattens block SDT wrappers in this order.
            group(child, prefix, index, proofs, depth + 1)?;
        }
    }
    for position in removed_tables.into_iter().rev() {
        node.content.remove(position);
    }
    Ok(())
}

pub(super) fn audit_mapped(
    content: &Value,
    source: &mut source_xml::Element,
) -> Result<(), ExportError> {
    let mut proofs = proofs(content)?;
    if proofs.is_empty() {
        return Ok(());
    }
    group(source, "", &mut 0, &mut proofs, 0)?;
    if proofs.iter().any(|proof| !proof.used) {
        return Err(invalid());
    }
    Ok(())
}

pub(super) fn requires_rewrite(
    content: &Value,
    plan: &super::super::revision_writer::Plan,
) -> Result<bool, ExportError> {
    if !get(get(content, "metadata"), "officeStoryRevisionSource").is_null() {
        return Ok(true);
    }
    let mut owners = BTreeMap::new();
    collect_owners(
        get(content, "blocks")
            .as_array()
            .map_or(&[][..], Vec::as_slice),
        &mut owners,
        0,
    )?;
    Ok(owners
        .keys()
        .any(|id| plan.needs_block(id) || plan.paragraphs.needs_block(id)))
}


#[test]
fn story_archived_row_counts_valid_positioned_tabs_before_text_revision() {
    let xml = r#"<w:tr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:tc><w:p><w:r><w:t>😀</w:t><w:ptab w:alignment="center" w:relativeTo="margin" w:leader="dot"/><w:tab/></w:r>
        <w:ins w:id="4" w:author="Editor"><w:r><w:t>B</w:t></w:r></w:ins></w:p></w:tc></w:tr>"#;
    let row = source_xml::parse_xml(xml, false).unwrap();
    let proof = archived_row_cells(&row).unwrap();
    assert_eq!(proof.texts, serde_json::json!([["😀\t\tB"]]));
    let changes = proof.revisions.unwrap();
    assert_eq!(changes[0][0][0]["startOffset"], 4);
    assert_eq!(changes[0][0][0]["endOffset"], 5);
    let unsupported = source_xml::parse_xml(&xml.replace("dot", "heavy"), false).unwrap();
    assert!(archived_row_cells(&unsupported).is_none());
}
