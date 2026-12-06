//! Reinsert only native objects whose complete source was proved. Their text
//! owners remain the current editable tree; dependency binding uses the same
//! OPC adapter as ordinary shapes and images.
use super::super::super::{WriteContext, shape_writer, table_writer, watermark_writer, xml};
use super::{ExportError, get, key, native_objects, source_xml};
use serde_json::{Value, json};
use std::collections::{BTreeMap, BTreeSet};

const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
type CellKey = (String, String, String);
#[path = "docx_story_legacy_cell_owners.rs"]
mod legacy_cells;
#[path = "docx_story_legacy_drawing_sources.rs"]
mod legacy_drawings;

struct Fragment {
    source_path: String,
    source_text: String,
    offset: usize,
    xml: String,
    whole: bool,
    paragraph_before: String,
    paragraph_after: String,
    cell: Option<(String, usize, usize)>,
}
struct Owner<'a> {
    block: &'a Value,
    path: String,
    group: String,
}

fn scope(
    node: &source_xml::Element,
    parent: &BTreeMap<String, String>,
) -> BTreeMap<String, String> {
    let mut result = parent.clone();
    for attribute in &node.attributes {
        if attribute.namespace == source_xml::XMLNS_NAMESPACE {
            result.insert(
                attribute.name.strip_prefix("xmlns:").unwrap_or("").into(),
                attribute.value.clone(),
            );
        }
    }
    result
}
fn carrier(node: &source_xml::Element) -> bool {
    node.is_word("pict")
        || node.is_word("drawing")
        || node.namespace == MC && node.local == "AlternateContent"
}
fn has_proof(node: &source_xml::Element, proofs: &[Value]) -> bool {
    if proofs.contains(&key(node)) {
        return true;
    }
    fn covered(node: &source_xml::Element, proofs: &[Value], seen: &mut bool) -> bool {
        if proofs.contains(&key(node)) {
            *seen = true;
            return true;
        }
        if node.is_word("drawing")
            || node.namespace == "urn:schemas-microsoft-com:vml" && node.local == "shape"
            || node.is_word("t") && !node.text().is_empty()
            || [
                "fldChar",
                "instrText",
                "tab",
                "br",
                "cr",
                "footnoteReference",
                "endnoteReference",
            ]
            .iter()
            .any(|name| node.is_word(name))
        {
            return false;
        }
        node.children().all(|child| covered(child, proofs, seen))
    }
    let mut seen = false;
    covered(node, proofs, &mut seen) && seen
}
fn visible_text(node: &source_xml::Element, result: &mut String) {
    if carrier(node) || node.is_word("pPr") || node.is_word("rPr") || node.is_word("instrText") {
        return;
    }
    if node.is_word("t") {
        result.push_str(&node.text());
        return;
    }
    if node.is_word("tab") {
        result.push('\t');
        return;
    }
    if node.is_word("br") || node.is_word("cr") {
        result.push('\n');
        return;
    }
    if node.is_word("noBreakHyphen") {
        result.push('\u{2011}');
        return;
    }
    if node.is_word("softHyphen") {
        result.push('\u{ad}');
        return;
    }
    for child in node.children() {
        visible_text(child, result);
    }
}
fn text(node: &source_xml::Element) -> String {
    let mut result = String::new();
    visible_text(node, &mut result);
    result
}
fn source_path(part: &str, node: &str) -> Option<String> {
    let (_, path) = node.split_once(&format!("/{part}/"))?;
    Some(path.strip_prefix("story/").unwrap_or(path).to_owned())
}
fn block_paths(block: &Value, part: &str) -> Result<Vec<String>, ExportError> {
    let metadata = get(block, "metadata");
    let refs = metadata
        .get("sourceRefs")
        .unwrap_or_else(|| get(get(metadata, "source"), "sourceRefs"));
    let canonical =
        office_io_common::document_custom_xml::part_name_key(part).map_err(ExportError::invalid)?;
    let mut result = Vec::new();
    for reference in refs.as_array().into_iter().flatten() {
        let (Some(source_part), Some(node)) = (
            get(reference, "partName").as_str(),
            get(reference, "nodeId").as_str(),
        ) else {
            continue;
        };
        if office_io_common::document_custom_xml::part_name_key(source_part)
            .map_err(ExportError::invalid)?
            == canonical
        {
            if let Some(path) = source_path(source_part, node) {
                if !result.contains(&path) {
                    result.push(path);
                }
            }
        }
    }
    Ok(result)
}
fn owners<'a>(
    blocks: &'a [Value],
    part: &str,
    result: &mut Vec<Owner<'a>>,
    cells: &mut BTreeSet<CellKey>,
    depth: usize,
) -> Result<(), ExportError> {
    if depth > 64 {
        return Err(ExportError::invalid("原生水印当前块树超过 64 层。"));
    }
    for block in blocks {
        for path in block_paths(block, part)? {
            let group = path
                .rsplit_once('/')
                .map_or("", |(group, _)| group)
                .to_owned();
            result.push(Owner { block, path, group });
        }
        if get(block, "type").as_str() == Some("table") {
            let id = get(block, "id")
                .as_str()
                .ok_or_else(|| ExportError::invalid("原生水印表格缺少当前身份。"))?;
            let table = get(get(block, "metadata"), "table");
            for (row_index, row) in get(table, "rows")
                .as_array()
                .into_iter()
                .flatten()
                .enumerate()
            {
                let row_id = get(row, "id")
                    .as_str()
                    .map(str::to_owned)
                    .unwrap_or_else(|| format!("{id}-row-{row_index}"));
                for cell in get(row, "cells").as_array().into_iter().flatten() {
                    if let Some(cell_id) = get(cell, "id").as_str() {
                        cells.insert((id.into(), row_id.clone(), cell_id.into()));
                    }
                }
            }
            // Includes real vMerge continuation groups and nested tables.
            for group in table_writer::content_groups(table)? {
                owners(group.blocks, part, result, cells, depth + 1)?;
            }
            for (row_index, row) in get(table, "rows")
                .as_array()
                .into_iter()
                .flatten()
                .enumerate()
            {
                for cell in get(row, "cells").as_array().into_iter().flatten() {
                    let span = get(cell, "rowSpan").as_u64().unwrap_or(1) as usize;
                    if let Some(cell_id) = get(cell, "id").as_str() {
                        let rows = get(table, "rows").as_array().map_or(&[][..], Vec::as_slice);
                        for next in row_index + 1..row_index.saturating_add(span).min(rows.len()) {
                            let row_id = get(&rows[next], "id")
                                .as_str()
                                .map(str::to_owned)
                                .unwrap_or_else(|| format!("{id}-row-{next}"));
                            cells.insert((id.into(), row_id, cell_id.into()));
                        }
                    }
                }
            }
        }
    }
    Ok(())
}

fn remove_projected(node: &mut source_xml::Element, projected: &[Value]) {
    node.content.retain_mut(|content| match content {
        source_xml::Content::Element(child) if projected.contains(&key(child)) => false,
        source_xml::Content::Element(child) => {
            remove_projected(child, projected);
            true
        }
        _ => true,
    });
}
fn projected_proofs(
    context: &WriteContext<'_>,
    content: &Value,
    part: &str,
) -> Result<Vec<Value>, ExportError> {
    fn collect<'source>(
        context: &'source WriteContext<'_>,
        blocks: &'source [Value],
        sources: &mut Vec<&'source Value>,
        depth: usize,
    ) -> Result<(), ExportError> {
        if depth > 64 {
            return Err(ExportError::invalid("原生绘图可编辑对象超过结构深度预算。"));
        }
        for block in blocks {
            if get(block, "type").as_str() == Some("image") {
                sources.push(get(block, "metadata"));
            }
            for run in get(block, "runs").as_array().into_iter().flatten() {
                let metadata = get(run, "metadata");
                if let Some(id) = get(get(metadata, "shapeAtom"), "shapeId").as_str() {
                    if let Some(author) = context.shapes.author(id) {
                        sources.push(get(author, "metadata"));
                    }
                }
                if let Some(id) = get(get(metadata, "chartAtom"), "chartId").as_str() {
                    if let Some(author) = context.shapes.chart_author(id) {
                        sources.push(get(author, "metadata"));
                    }
                }
                if !get(metadata, "imageAtom").is_null() {
                    sources.push(metadata);
                }
            }
            if let Some(children) = get(block, "children").as_array() {
                collect(context, children, sources, depth + 1)?;
            }
            if get(block, "type").as_str() == Some("table") {
                for group in table_writer::content_groups(get(get(block, "metadata"), "table"))? {
                    collect(context, group.blocks, sources, depth + 1)?;
                }
            }
        }
        Ok(())
    }
    let mut metadata = Vec::new();
    collect(
        context,
        get(content, "blocks")
            .as_array()
            .map_or(&[][..], Vec::as_slice),
        &mut metadata,
        0,
    )?;
    let part =
        office_io_common::document_custom_xml::part_name_key(part).map_err(ExportError::invalid)?;
    let mut result = Vec::new();
    let mut seen_carriers = BTreeSet::new();
    let mut legacy = None;
    for metadata in metadata {
        let source = get(metadata, "officeDocumentDrawingCarrierId")
            .as_str()
            .and_then(|id| context.shapes.carrier_source(id))
            .or_else(|| metadata.get("officeDocumentShapeSource"))
            .or_else(|| metadata.get("officeDocumentImageSource"))
            .or_else(|| metadata.get("officeDocumentChartSource"))
            .unwrap_or(&Value::Null);
        let (Some(owner), Some(xml)) = (
            get(source, "partName").as_str(),
            get(source, "drawingXml").as_str(),
        ) else {
            if legacy.is_none() {
                legacy = Some(legacy_drawings::LegacyDrawingSources::new(content, &part)?);
            }
            if let Some(proof) = legacy
                .as_ref()
                .and_then(Option::as_ref)
                .map(|legacy| legacy.proof(source))
                .transpose()?
                .flatten()
            {
                let identity = serde_json::to_string(&proof)
                    .map_err(|error| ExportError::invalid(error.to_string()))?;
                if seen_carriers.insert(identity) {
                    result.push(proof);
                }
            }
            continue;
        };
        if get(source, "version").as_u64() != Some(1)
            || office_io_common::document_custom_xml::part_name_key(owner)
                .map_err(ExportError::invalid)?
                != part
        {
            continue;
        }
        let mut root = source_xml::parse_xml(xml, true).map_err(ExportError::invalid)?;
        source_xml::canonicalize_office_namespaces(&mut root).map_err(ExportError::invalid)?;
        let mut objects = Vec::new();
        native_objects(&root, &mut objects);
        for object in objects {
            let identity = serde_json::to_string(&object)
                .map_err(|error| ExportError::invalid(error.to_string()))?;
            if seen_carriers.insert(identity) {
                result.push(object);
            }
        }
    }
    Ok(result)
}

fn strip_inline(
    node: &mut source_xml::Element,
    parent: &BTreeMap<String, String>,
    run: Option<&source_xml::Element>,
    proofs: &[Value],
    projected: &[Value],
    cursor: &mut String,
    fragments: &mut Vec<(usize, String)>,
) -> Result<(), ExportError> {
    let namespaces = scope(node, parent);
    let shell = node.is_word("r").then(|| {
        let mut shell = node.clone();
        shell.content.retain(
            |content| matches!(content,source_xml::Content::Element(child) if child.is_word("rPr")),
        );
        shell
    });
    let run = shell.as_ref().or(run);
    let mut retained = Vec::with_capacity(node.content.len());
    for mut content in std::mem::take(&mut node.content) {
        if let source_xml::Content::Element(child) = &mut content {
            if carrier(child) && (has_proof(child, proofs) || has_proof(child, projected)) {
                let mut native = child.clone();
                remove_projected(&mut native, projected);
                if !projected.contains(&key(child)) && has_proof(&native, proofs) {
                    let fragment = if let Some(run) = run {
                        let mut run = run.clone();
                        run.content.push(source_xml::Content::Element(native));
                        run.empty = false;
                        run.render(Some(&namespaces))
                    } else {
                        native.render(Some(&namespaces))
                    };
                    fragments.push((cursor.encode_utf16().count(), fragment));
                }
                continue;
            }
            if carrier(child) { /* unrelated native objects remain under the strict source audit */
            } else if child.is_word("t")
                || child.is_word("tab")
                || child.is_word("br")
                || child.is_word("cr")
                || child.is_word("noBreakHyphen")
                || child.is_word("softHyphen")
            {
                visible_text(child, cursor);
            } else if !child.is_word("pPr") && !child.is_word("rPr") && !child.is_word("instrText")
            {
                strip_inline(
                    child,
                    &namespaces,
                    run,
                    proofs,
                    projected,
                    cursor,
                    fragments,
                )?;
            }
        }
        retained.push(content);
    }
    node.content = retained;
    source_xml::validate_namespace_bindings(node, parent).map_err(ExportError::invalid)
}
fn pure_gallery(node: &source_xml::Element, proofs: &[Value], projected: &[Value]) -> bool {
    if !node.is_word("sdt") || !text(node).is_empty() {
        return false;
    }
    let gallery = node.child("sdtPr").is_some_and(|properties| {
        fn named(node: &source_xml::Element) -> bool {
            node.is_word("docPartGallery")
                && node
                    .attribute("val")
                    .is_some_and(|value| value.eq_ignore_ascii_case("watermarks"))
                || node.children().any(named)
        }
        named(properties)
    });
    let mut objects = Vec::new();
    native_objects(node, &mut objects);
    fn complete(node: &source_xml::Element, proofs: &[Value]) -> bool {
        if carrier(node) {
            return has_proof(node, proofs);
        }
        node.children().all(|child| complete(child, proofs))
    }
    gallery
        && !objects.is_empty()
        && !objects.iter().any(|object| projected.contains(object))
        && complete(node, proofs)
}
fn count_nodes(node: &source_xml::Element) -> usize {
    if node.is_word("p") || node.is_word("tbl") {
        1
    } else {
        node.children().map(count_nodes).sum()
    }
}
fn strip_group(
    node: &mut source_xml::Element,
    parent: &BTreeMap<String, String>,
    prefix: &str,
    cell: Option<(String, usize, usize)>,
    proofs: &[Value],
    projected: &[Value],
    fragments: &mut Vec<Fragment>,
    depth: usize,
) -> Result<(), ExportError> {
    if depth > 64 {
        return Err(ExportError::invalid("原生水印来源结构超过 64 层。"));
    }
    let namespaces = scope(node, parent);
    let mut index = 0usize;
    let mut contents = Vec::new();
    for mut content in std::mem::take(&mut node.content) {
        if let source_xml::Content::Element(child) = &mut content {
            let path = if prefix.is_empty() {
                index.to_string()
            } else {
                format!("{prefix}/{index}")
            };
            if pure_gallery(child, proofs, projected) {
                fragments.push(Fragment {
                    source_path: path,
                    source_text: String::new(),
                    offset: 0,
                    xml: child.render(Some(&namespaces)),
                    whole: true,
                    paragraph_before: String::new(),
                    paragraph_after: String::new(),
                    cell: cell.clone(),
                });
                index += count_nodes(child);
                continue;
            }
            if child.is_word("p") {
                let paragraph_scope = scope(child, &namespaces);
                let paragraph_before = format!(
                    "{}{}",
                    child.opening(Some(&namespaces), false),
                    child
                        .child("pPr")
                        .map(|properties| properties.render(Some(&paragraph_scope)))
                        .unwrap_or_default()
                );
                let paragraph_after = format!("</{}>", child.name);
                let source_text = text(child);
                let mut cursor = String::new();
                let mut inline = Vec::new();
                strip_inline(
                    child,
                    &namespaces,
                    None,
                    proofs,
                    projected,
                    &mut cursor,
                    &mut inline,
                )?;
                for (offset, xml) in inline {
                    fragments.push(Fragment {
                        source_path: path.clone(),
                        source_text: source_text.clone(),
                        offset,
                        xml,
                        whole: false,
                        paragraph_before: paragraph_before.clone(),
                        paragraph_after: paragraph_after.clone(),
                        cell: cell.clone(),
                    });
                }
                index += 1;
            } else if child.is_word("tbl") {
                let table_scope = scope(child, &namespaces);
                for (row_index, row) in child
                    .content
                    .iter_mut()
                    .filter_map(|content| match content {
                        source_xml::Content::Element(child) if child.is_word("tr") => Some(child),
                        _ => None,
                    })
                    .enumerate()
                {
                    let row_scope = scope(row, &table_scope);
                    let mut column = row
                        .child("trPr")
                        .and_then(|properties| properties.child("gridBefore"))
                        .and_then(|before| before.attribute("val"))
                        .and_then(|value| value.parse::<usize>().ok())
                        .unwrap_or(0);
                    for (cell_index, source_cell) in row
                        .content
                        .iter_mut()
                        .filter_map(|content| match content {
                            source_xml::Content::Element(child) if child.is_word("tc") => {
                                Some(child)
                            }
                            _ => None,
                        })
                        .enumerate()
                    {
                        let span = source_cell
                            .child("tcPr")
                            .and_then(|properties| properties.child("gridSpan"))
                            .and_then(|span| span.attribute("val"))
                            .and_then(|value| value.parse::<usize>().ok())
                            .unwrap_or(1);
                        strip_group(
                            source_cell,
                            &row_scope,
                            &format!("{path}/row/{row_index}/cell/{cell_index}"),
                            Some((path.clone(), row_index, column)),
                            proofs,
                            projected,
                            fragments,
                            depth + 1,
                        )?;
                        column = column
                            .checked_add(span)
                            .filter(|column| *column <= 512)
                            .ok_or_else(|| ExportError::invalid("原生水印表格网格超过列预算。"))?;
                    }
                }
                index += 1;
            } else if child.is_word("sdt") || child.is_word("sdtContent") {
                // Duke flattens SDT content into the same native node sequence.
                // Keep non-gallery wrappers for the ordinary control proof.
                fn flatten(
                    node: &mut source_xml::Element,
                    parent: &BTreeMap<String, String>,
                    prefix: &str,
                    cell: Option<(String, usize, usize)>,
                    index: &mut usize,
                    proofs: &[Value],
                    projected: &[Value],
                    fragments: &mut Vec<Fragment>,
                    depth: usize,
                ) -> Result<(), ExportError> {
                    let before = *index;
                    let total = count_nodes(node);
                    let mut extracted = Vec::new();
                    strip_group(
                        node,
                        parent,
                        prefix,
                        cell,
                        proofs,
                        projected,
                        &mut extracted,
                        depth + 1,
                    )?;
                    for mut fragment in extracted {
                        let base = if prefix.is_empty() {
                            fragment.source_path.as_str()
                        } else {
                            fragment
                                .source_path
                                .strip_prefix(&format!("{prefix}/"))
                                .unwrap_or(&fragment.source_path)
                        };
                        if let Some((first, tail)) = base
                            .split_once('/')
                            .map(|(first, tail)| (first, format!("/{tail}")))
                            .or_else(|| Some((base, String::new())))
                        {
                            if let Ok(first) = first.parse::<usize>() {
                                fragment.source_path = if prefix.is_empty() {
                                    format!("{}{tail}", before + first)
                                } else {
                                    format!("{prefix}/{}{tail}", before + first)
                                };
                            }
                        }
                        fragments.push(fragment);
                    }
                    *index = before + total;
                    Ok(())
                }
                flatten(
                    child,
                    &namespaces,
                    prefix,
                    cell.clone(),
                    &mut index,
                    proofs,
                    projected,
                    fragments,
                    depth,
                )?;
            }
        }
        contents.push(content);
    }
    node.content = contents;
    Ok(())
}
fn current_text(block: &Value) -> String {
    get(block, "runs")
        .as_array()
        .into_iter()
        .flatten()
        .filter_map(|run| get(run, "text").as_str())
        .collect()
}
fn edit_offset(old: &str, new: &str, offset: usize) -> usize {
    let old_chars = old.chars().collect::<Vec<_>>();
    let new_chars = new.chars().collect::<Vec<_>>();
    let prefix = old_chars
        .iter()
        .zip(&new_chars)
        .take_while(|(left, right)| left == right)
        .count();
    let suffix = old_chars[prefix..]
        .iter()
        .rev()
        .zip(new_chars[prefix..].iter().rev())
        .take_while(|(left, right)| left == right)
        .count();
    let prefix_units = old_chars[..prefix]
        .iter()
        .map(|value| value.len_utf16())
        .sum::<usize>();
    let suffix_units = old_chars[old_chars.len() - suffix..]
        .iter()
        .map(|value| value.len_utf16())
        .sum::<usize>();
    let old_length = old.encode_utf16().count();
    let new_length = new.encode_utf16().count();
    let candidate = if offset <= prefix_units {
        offset
    } else if offset >= old_length.saturating_sub(suffix_units) {
        new_length.saturating_sub(old_length.saturating_sub(offset))
    } else {
        prefix_units
    };
    let mut actual = 0;
    for value in new.chars() {
        let next = actual + value.len_utf16();
        if next > candidate.min(new_length) {
            break;
        }
        actual = next;
    }
    actual
}
fn order(path: &str) -> Vec<usize> {
    path.split('/')
        .filter_map(|value| value.parse().ok())
        .collect()
}

pub(in crate::docx) fn write_retained(
    context: &mut WriteContext<'_>,
    path: &str,
    content_type: &str,
    root_name: &str,
    content: &Value,
) -> Result<bool, ExportError> {
    let retained = context
        .native_watermark_stories
        .source(content, root_name)?;
    let (part, mut source, proofs) = if let Some(retained) = retained {
        retained
    } else {
        // An editable native drawing uses the same full-source proof even when
        // the story has no separately retained watermark carrier.
        let owner = get(get(content, "metadata"), "officeStoryBlockSource");
        let original = get(get(content, "metadata"), "officeSource");
        let (Some(part), Some(xml)) = (
            get(owner, "partName").as_str(),
            get(original, "xml").as_str(),
        ) else {
            return Ok(false);
        };
        let projected = projected_proofs(context, content, part)?;
        if projected.is_empty() {
            return Ok(false);
        }
        if get(owner, "version").as_u64() != Some(1) {
            return Err(ExportError::invalid("原生绘图内容区缺少完整块来源映射。"));
        }
        let mut source = source_xml::parse_xml(xml, true).map_err(ExportError::invalid)?;
        source_xml::canonicalize_office_namespaces(&mut source).map_err(ExportError::invalid)?;
        if !source.is_word(root_name) {
            return Err(ExportError::invalid("原生绘图来源内容区根节点无效。"));
        }
        super::verify_proofs(&source, &projected)?;
        (part.to_owned(), source, Vec::new())
    };
    let blocks = get(content, "blocks")
        .as_array()
        .ok_or_else(|| ExportError::invalid("原生水印内容区缺少当前块树。"))?;
    let projected = projected_proofs(context, content, &part)?;
    super::verify_proofs(&source, &projected)?;
    let mut fragments = Vec::new();
    strip_group(
        &mut source,
        &BTreeMap::new(),
        "",
        None,
        &proofs,
        &projected,
        &mut fragments,
        0,
    )?;
    let original = get(get(content, "metadata"), "officeSource");
    let features = get(original, "unsupportedFeatures")
        .as_array()
        .into_iter()
        .flatten()
        .filter(|feature| {
            // These flags describe carriers now audited and retained separately.
            !feature.as_str().is_some_and(|feature| {
                matches!(
                    feature,
                    "drawing"
                        | "drawings"
                        | "pict"
                        | "vml"
                        | "AlternateContent"
                        | "alternateContent"
                )
            })
        })
        .cloned()
        .collect::<Vec<_>>();
    let audit = json!({"version":get(original,"version"),"xml":source.render(None),"unsupportedFeatures":features,
        "relationshipsXml":get(original,"relationshipsXml")});
    let mut audit = audit;
    if get(original, "relationshipsXml").is_null() {
        audit.as_object_mut().unwrap().remove("relationshipsXml");
    }
    super::super::source_guard::validate_source_with_controls(
        content,
        root_name,
        &context.controls_by_block,
        &audit,
    )?;
    let mut current = Vec::new();
    let mut cells = BTreeSet::new();
    owners(blocks, &part, &mut current, &mut cells, 0)?;
    // An unprojected source paragraph may own several drawings. Preserve that
    // single paragraph rather than inserting a new paragraph for each object.
    let mut grouped = Vec::<Fragment>::new();
    let mut orphan_indices = BTreeMap::<String, usize>::new();
    for fragment in fragments {
        if !fragment.whole
            && !current
                .iter()
                .any(|owner| owner.path == fragment.source_path)
        {
            if let Some(index) = orphan_indices.get(&fragment.source_path).copied() {
                grouped[index].xml.push_str(&fragment.xml);
                continue;
            }
            orphan_indices.insert(fragment.source_path.clone(), grouped.len());
        }
        grouped.push(fragment);
    }
    for index in orphan_indices.into_values() {
        let fragment = &mut grouped[index];
        fragment.xml = format!(
            "{}{}{}",
            fragment.paragraph_before, fragment.xml, fragment.paragraph_after
        );
        fragment.whole = true;
    }
    let mut fragments = grouped;
    let owner = get(get(content, "metadata"), "officeStoryBlockSource");
    let mut baseline_cells = BTreeMap::<(String, usize, usize), CellKey>::new();
    let canonical_part = office_io_common::document_custom_xml::part_name_key(&part)
        .map_err(ExportError::invalid)?;
    let cell_owners = get(owner, "nativeWatermarkCellOwners");
    if cell_owners.is_null() {
        legacy_cells::infer(blocks, &part, &mut baseline_cells, 0)?;
    }
    if !cell_owners.is_null()
        && !cell_owners
            .as_array()
            .is_some_and(|owners| owners.len() <= 1_000_000)
    {
        return Err(ExportError::invalid("原生水印单元格来源映射超过预算。"));
    }
    for cell in cell_owners.as_array().into_iter().flatten() {
        let (
            Some(node),
            Some(source_part),
            Some(table_id),
            Some(row_id),
            Some(cell_id),
            Some(row),
            Some(column),
        ) = (
            get(cell, "tableNodeId").as_str(),
            get(cell, "partName").as_str(),
            get(cell, "tableId").as_str(),
            get(cell, "rowId").as_str(),
            get(cell, "cellId").as_str(),
            get(cell, "sourceRowIndex").as_u64(),
            get(cell, "columnIndex").as_u64(),
        )
        else {
            return Err(ExportError::invalid("原生水印单元格来源映射无效。"));
        };
        if row >= 1_000_000
            || column >= 512
            || office_io_common::document_custom_xml::part_name_key(source_part)
                .map_err(ExportError::invalid)?
                != canonical_part
        {
            return Err(ExportError::invalid("原生水印单元格来源坐标或内容区无效。"));
        }
        let source_path = source_path(source_part, node)
            .ok_or_else(|| ExportError::invalid("原生水印单元格来源节点无效。"))?;
        let key = (source_path, row as usize, column as usize);
        let value = (table_id.into(), row_id.into(), cell_id.into());
        if baseline_cells
            .insert(key, value.clone())
            .is_some_and(|previous| previous != value)
        {
            return Err(ExportError::invalid("原生水印单元格来源映射重复。"));
        }
    }
    context.with_relationship_owner(path, |context| {
        // Bind the complete dependency closure once for this story, then take
        // each independently namespaced carrier from the same bound owner.
        if !fragments.is_empty() {
            let mut body = String::new();
            for (index, fragment) in fragments.iter().enumerate() {
                let carried = if fragment.whole {
                    fragment.xml.clone()
                } else {
                    format!(
                        "{}{}{}",
                        fragment.paragraph_before, fragment.xml, fragment.paragraph_after
                    )
                };
                let mut node = source_xml::parse_xml(
                    &format!("<entry index=\"{index}\">{carried}</entry>"),
                    true,
                )
                .map_err(ExportError::invalid)?;
                context
                    .source_styles
                    .restore_story(&mut node)
                    .map_err(ExportError::invalid)?;
                body.push_str(&node.render(None));
            }
            let mut native = office_io_common::conditional_format_xml::parse(&format!(
                "<officeRetainedStory>{body}</officeRetainedStory>"
            ))
            .map_err(ExportError::invalid)?;
            if let Some(raw) = original.get("nativePackage") {
                let package: office_io_common::document_drawing_package::Package =
                    serde::Deserialize::deserialize(raw)
                        .map_err(|error| ExportError::invalid(error.to_string()))?;
                shape_writer::bind_story_resources(context, &mut native, &package)?;
            } else {
                let relationships = get(original, "relationshipsXml")
                    .as_str()
                    .map(office_io_common::document_custom_xml::relationships)
                    .transpose()
                    .map_err(ExportError::invalid)?
                    .unwrap_or_default();
                if relationships.iter().any(|relation| !relation.external) {
                    return Err(ExportError::invalid("原生水印内嵌媒体缺少已核实的资源包。"));
                }
                for relation in relationships {
                    context.package.add_relationship(
                        Some(path),
                        &relation.id,
                        &relation.kind,
                        &relation.target,
                        true,
                    )?;
                }
            }
            if native.children.len() != fragments.len() {
                return Err(ExportError::invalid("原生水印资源绑定改变了载体列表。"));
            }
            for (fragment, entry) in fragments.iter_mut().zip(&native.children) {
                if fragment.whole {
                    fragment.xml = entry.children.iter().map(|child| child.render()).collect();
                } else {
                    if entry.children.len() != 1 {
                        return Err(ExportError::invalid("原生水印行内载体缺少唯一原段落。"));
                    }
                    let paragraph = source_xml::parse_xml(&entry.children[0].render(), true)
                        .map_err(ExportError::invalid)?;
                    if !paragraph.is_word("p") {
                        return Err(ExportError::invalid("原生水印行内载体根节点不是段落。"));
                    }
                    fragment.paragraph_before = format!(
                        "{}{}",
                        paragraph.opening(None, false),
                        paragraph
                            .child("pPr")
                            .map(|properties| properties.render(None))
                            .unwrap_or_default()
                    );
                    fragment.paragraph_after = format!("</{}>", paragraph.name);
                    fragment.xml = paragraph
                        .children()
                        .filter(|child| !child.is_word("pPr"))
                        .map(|child| child.render(None))
                        .collect();
                }
            }
        }
        let mut prefix = String::new();
        for fragment in fragments {
            let matching = current
                .iter()
                .filter(|owner| owner.path == fragment.source_path)
                .collect::<Vec<_>>();
            if matching.len() > 1 {
                return Err(ExportError::invalid("原生水印来源段落对应多个当前块。"));
            }
            if let Some(owner) = matching.first() {
                let id = get(owner.block, "id")
                    .as_str()
                    .ok_or_else(|| ExportError::invalid("原生水印当前段落缺少身份。"))?;
                if !fragment.whole && get(owner.block, "type").as_str() != Some("table") {
                    let offset = edit_offset(
                        &fragment.source_text,
                        &current_text(owner.block),
                        fragment.offset,
                    );
                    context
                        .physical_watermarks
                        .entry(id.into())
                        .or_default()
                        .push(watermark_writer::PhysicalEvent {
                            owner: path.into(),
                            offset,
                            xml: fragment.xml,
                        });
                    continue;
                }
                if fragment.whole
                    && current_text(owner.block).is_empty()
                    && get(owner.block, "type").as_str() == Some("paragraph")
                {
                    context
                        .retained_story_replacements
                        .insert(id.into(), (path.into(), fragment.xml));
                    continue;
                }
            }
            let group = fragment
                .source_path
                .rsplit_once('/')
                .map_or("", |(group, _)| group);
            let mut neighbors = current
                .iter()
                .filter(|owner| owner.group == group)
                .collect::<Vec<_>>();
            neighbors.sort_by_key(|owner| order(&owner.path));
            let native = if fragment.whole {
                fragment.xml
            } else {
                format!(
                    "{}{}{}",
                    fragment.paragraph_before, fragment.xml, fragment.paragraph_after
                )
            };
            if let Some(next) = neighbors
                .iter()
                .find(|owner| order(&owner.path) > order(&fragment.source_path))
            {
                let id = get(next.block, "id")
                    .as_str()
                    .ok_or_else(|| ExportError::invalid("原生水印邻接块缺少身份。"))?;
                let boundary = context
                    .retained_story_boundaries
                    .entry(id.into())
                    .or_insert_with(|| (path.into(), String::new(), String::new()));
                boundary.1.push_str(&native);
            } else if let Some(previous) = neighbors.last() {
                let id = get(previous.block, "id")
                    .as_str()
                    .ok_or_else(|| ExportError::invalid("原生水印邻接块缺少身份。"))?;
                let boundary = context
                    .retained_story_boundaries
                    .entry(id.into())
                    .or_insert_with(|| (path.into(), String::new(), String::new()));
                boundary.2.push_str(&native);
            } else if let Some(cell) = fragment.cell {
                let key = baseline_cells.get(&cell).ok_or_else(|| {
                    ExportError::invalid("原生水印空单元格缺少稳定来源归属；不能移动到页眉根。")
                })?;
                // Deleting the actual original cell deletes its native contents.
                if cells.contains(key) {
                    context
                        .retained_story_cells
                        .entry(key.clone())
                        .or_default()
                        .push_str(&native);
                }
            } else if group.is_empty() {
                prefix.push_str(&native);
            } else {
                return Err(ExportError::invalid(
                    "原生水印来源容器没有当前可写入的归属。",
                ));
            }
        }
        let body = context.blocks(blocks, None)?;
        if context
            .retained_story_boundaries
            .values()
            .any(|(owner, _, _)| owner == path)
            || context
                .retained_story_replacements
                .values()
                .any(|(owner, _)| owner == path)
        {
            return Err(ExportError::invalid("原生水印保留段落未由当前内容区消费。"));
        }
        if !context.retained_story_cells.is_empty() {
            return Err(ExportError::invalid("原生水印保留单元格未由当前表格消费。"));
        }
        let empty = if prefix.is_empty() && body.is_empty() {
            "<w:p/>"
        } else {
            ""
        };
        context.package.add_xml(
            path,
            content_type,
            format!(
                "{}<w:{root_name} {}>{prefix}{body}{empty}</w:{root_name}>",
                xml::DECL,
                super::super::super::CONTENT_NAMESPACES
            ),
        )?;
        Ok(true)
    })
}
