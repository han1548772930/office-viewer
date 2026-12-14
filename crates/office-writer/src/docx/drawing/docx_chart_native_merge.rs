//! Update a Word chart through the shared three-way native chart patcher.
//! Original OPC styling, extensions and resources remain attached. The active
//! externalData relationship binds a real workbook with the current data.

use serde_json::Value;

use office_io_common::chart_native_merge;
use office_io_common::conditional_format_xml::{self as xml, Element};
use office_io_common::document_custom_xml;
use office_io_common::document_drawing_package;
use office_io_common::sheet_shape;

use super::Projection;
use crate::ExportError;

struct NativeSource {
    graphic: Element,
    package: document_drawing_package::Package,
    root: usize,
}

fn chart_index(
    package: &document_drawing_package::Package,
    graphic: &Element,
) -> Result<usize, ExportError> {
    let references = graphic.descendants("chart");
    let charts = references.iter().filter(|node| {
        matches!(
            node.namespace.as_str(),
            chart_native_merge::CHART_NS | chart_native_merge::STRICT_CHART_NS
        )
    });
    let mut charts = charts.peekable();
    let reference = charts
        .next()
        .ok_or_else(|| super::invalid("native Word chart has no actual graphical reference"))?;
    if charts.peek().is_some() {
        return Err(super::invalid(
            "native Word chart has competing graphical references",
        ));
    }
    let id = match (
        reference.attribute_ns(sheet_shape::REL_NS, "id"),
        reference.attribute_ns(document_drawing_package::STRICT_REL_NS, "id"),
    ) {
        (Some(id), None) | (None, Some(id)) if !id.trim().is_empty() => id,
        _ => {
            return Err(super::invalid(
                "native Word chart needs one typed graphical relationship",
            ));
        }
    };
    let relationship = package
        .relationships
        .iter()
        .find(|relationship| {
            relationship.id == id
                && !relationship.external
                && document_custom_xml::relationship_is(&relationship.kind, "chart")
        })
        .ok_or_else(|| super::invalid("native Word chart graphical relationship is invalid"))?;
    let target = document_custom_xml::resolve_target(&package.owner_part, &relationship.target)
        .map_err(ExportError::invalid)?;
    let key = document_custom_xml::part_name_key(&target).map_err(ExportError::invalid)?;
    package
        .parts
        .iter()
        .position(|part| {
            part.content_type == super::CHART_MIME
                && document_custom_xml::part_name_key(&part.part_name).is_ok_and(|name| name == key)
        })
        .ok_or_else(|| super::invalid("native Word chart root part is missing or has wrong type"))
}

fn chart_xml(part: &document_drawing_package::Part) -> Result<String, ExportError> {
    let bytes =
        document_drawing_package::decode(&part.data_base64).map_err(ExportError::invalid)?;
    document_custom_xml::decode_xml_text(&bytes, document_drawing_package::MAX_PART_BYTES)
        .map(|(text, _, _)| text)
        .map_err(ExportError::invalid)
}

/// Older snapshots may not name the workbook. When an owner is declared it
/// must be the one referenced by the chart, even if retired parts still exist.
fn validate_workbook_owner(
    value: &Value,
    chart: &Element,
    part: &document_drawing_package::Part,
) -> Result<(), ExportError> {
    let mut bindings = chart.children.iter().filter(|node| {
        node.is(super::CHART_NS, "externalData")
            || node.is(chart_native_merge::STRICT_CHART_NS, "externalData")
    });
    let claimed = value
        .get("embeddedWorkbookPartName")
        .filter(|name| !name.is_null());
    let claimed_id = value
        .get("embeddedWorkbookRelationshipId")
        .filter(|id| !id.is_null());
    let linked_id = value
        .get("linkedWorkbookRelationshipId")
        .filter(|id| !id.is_null());
    let Some(owner) = bindings.next() else {
        if claimed.is_some() || claimed_id.is_some() || linked_id.is_some() {
            return Err(super::invalid(
                "native Word chart workbook has no externalData owner",
            ));
        }
        return Ok(());
    };
    if bindings.next().is_some() {
        return Err(super::invalid(
            "native Word chart has competing externalData owners",
        ));
    }
    let id = match (
        owner.attribute_ns(sheet_shape::REL_NS, "id"),
        owner.attribute_ns(document_drawing_package::STRICT_REL_NS, "id"),
    ) {
        (Some(id), None) | (None, Some(id)) if !id.trim().is_empty() => id,
        _ => {
            return Err(super::invalid(
                "native Word chart needs one typed workbook relationship",
            ));
        }
    };
    if claimed_id.is_some_and(|claim| claim.as_str() != Some(id) || claimed.is_none()) {
        return Err(super::invalid(
            "declared Word chart relationship differs from externalData",
        ));
    }
    let relationship = part
        .relationships
        .iter()
        .find(|entry| entry.id == id)
        .ok_or_else(|| {
            super::invalid("native Word chart externalData is missing its relationship")
        })?;
    if linked_id.is_some_and(|claim| !relationship.external || claim.as_str() != Some(id)) {
        return Err(super::invalid(
            "declared Word chart link differs from externalData",
        ));
    }
    if relationship.external {
        if claimed.is_some() || claimed_id.is_some() {
            return Err(super::invalid(
                "linked Word chart cannot claim an embedded workbook",
            ));
        }
        return Ok(());
    }
    if !document_custom_xml::relationship_is(&relationship.kind, "package") {
        return Err(super::invalid(
            "native Word chart workbook relationship has the wrong type",
        ));
    }
    if let Some(name) = claimed {
        let claimed = name
            .as_str()
            .ok_or_else(|| super::invalid("invalid Word chart workbook name"))?;
        let target = document_custom_xml::resolve_target(&part.part_name, &relationship.target)
            .map_err(ExportError::invalid)?;
        if document_custom_xml::part_name_key(&target).map_err(ExportError::invalid)?
            != document_custom_xml::part_name_key(claimed).map_err(ExportError::invalid)?
        {
            return Err(super::invalid(
                "declared Word chart workbook differs from externalData",
            ));
        }
    }
    Ok(())
}

fn source(value: &Value) -> Result<NativeSource, ExportError> {
    let graphic = xml::parse(
        value
            .get("graphicDataXml")
            .and_then(Value::as_str)
            .ok_or_else(|| super::invalid("native Word chart has no graphical reference"))?,
    )
    .map_err(ExportError::invalid)?;
    if !sheet_shape::native::main(&graphic, "graphicData")
        || !graphic.attribute_ns("", "uri").is_some_and(|uri| {
            matches!(
                uri,
                chart_native_merge::CHART_NS | chart_native_merge::STRICT_CHART_NS
            )
        })
    {
        return Err(super::invalid(
            "native Word chart graphical source must be chart graphicData",
        ));
    }
    let package: document_drawing_package::Package = serde::Deserialize::deserialize(
        value
            .get("package")
            .ok_or_else(|| super::invalid("native Word chart has no relationship graph"))?,
    )
    .map_err(|error| super::invalid(&error.to_string()))?;
    package.validate().map_err(ExportError::invalid)?;
    let root = chart_index(&package, &graphic)?;
    if value
        .get("chartPartName")
        .and_then(Value::as_str)
        .is_some_and(|claimed| {
            !document_custom_xml::part_name_key(claimed).is_ok_and(|key| {
                document_custom_xml::part_name_key(&package.parts[root].part_name)
                    .is_ok_and(|actual| actual == key)
            })
        })
    {
        return Err(super::invalid(
            "claimed native Word chart differs from the actual graphical target",
        ));
    }
    let actual = xml::parse(&chart_xml(&package.parts[root])?).map_err(ExportError::invalid)?;
    let declared = xml::parse(
        value
            .get("nativeChartXml")
            .and_then(Value::as_str)
            .ok_or_else(|| super::invalid("native Word chart has no actual XML source"))?,
    )
    .map_err(ExportError::invalid)?;
    if actual.fingerprint() != declared.fingerprint() {
        return Err(super::invalid(
            "native Word chart XML does not match its OPC source part",
        ));
    }
    if actual.name != "chartSpace"
        || !matches!(
            actual.namespace.as_str(),
            chart_native_merge::CHART_NS | chart_native_merge::STRICT_CHART_NS
        )
    {
        return Err(super::invalid("native Word chart root must be chartSpace"));
    }
    validate_workbook_owner(value, &actual, &package.parts[root])?;
    Ok(NativeSource {
        graphic,
        package,
        root,
    })
}

pub(super) fn replay(value: &Value) -> Result<Projection, ExportError> {
    let source = source(value)?;
    Ok(Projection {
        graphic: source.graphic,
        package: source.package,
        warnings: Vec::new(),
    })
}

fn exclusive_workbook_owner(
    package: &document_drawing_package::Package,
    chart: &Element,
    id: &str,
    path: &str,
) -> Option<()> {
    let key = document_custom_xml::part_name_key(path).ok()?;
    fn references(node: &Element, id: &str) -> usize {
        let own = node
            .attrs
            .iter()
            .filter(|(name, value)| {
                value.as_str() == id
                    && node.attribute_namespaces.get(*name).is_some_and(|ns| {
                        document_drawing_package::relationship_attribute(ns, name)
                    })
            })
            .count();
        own + node
            .children
            .iter()
            .map(|child| references(child, id))
            .sum::<usize>()
    }
    if references(chart, id) != 1 {
        return None;
    }
    let mut owners = 0;
    for (name, links) in package
        .parts
        .iter()
        .map(|part| (&part.part_name, &part.relationships))
        .chain(std::iter::once((
            &package.owner_part,
            &package.relationships,
        )))
    {
        for other in links.iter().filter(|other| !other.external) {
            let path = document_custom_xml::resolve_target(name, &other.target).ok()?;
            if document_custom_xml::part_name_key(&path).ok()? == key {
                owners += 1;
            }
        }
    }
    if owners != 1 {
        return None;
    }
    Some(())
}

/// A document may contain vendor workbooks, other sheets or shared relationships.
/// Only update a generated dependency if it is byte-identical to the workbook
/// independently projected from the saved baseline and exclusively bound here.
fn reusable_workbook(
    package: &document_drawing_package::Package,
    root: usize,
    chart: &Element,
    baseline: &document_drawing_package::Package,
) -> Option<(usize, String)> {
    let mut bindings = chart.children.iter().filter(|node| {
        node.is(super::CHART_NS, "externalData")
            || node.is(chart_native_merge::STRICT_CHART_NS, "externalData")
    });
    let owner = bindings.next()?;
    if bindings.next().is_some() {
        return None;
    }
    let id = owner
        .attribute_ns(sheet_shape::REL_NS, "id")
        .or_else(|| owner.attribute_ns(document_drawing_package::STRICT_REL_NS, "id"))?;
    let suffix = id
        .strip_prefix("rIdOfficeEditedChartData")
        .or_else(|| id.strip_prefix("rIdWordChartData"))?;
    if !suffix.bytes().all(|byte| byte.is_ascii_digit()) {
        return None;
    }
    let source = &package.parts[root];
    let link = source
        .relationships
        .iter()
        .find(|relation| relation.id == id)?;
    if link.external || !document_custom_xml::relationship_is(&link.kind, "package") {
        return None;
    }
    let target = document_custom_xml::resolve_target(&source.part_name, &link.target).ok()?;
    exclusive_workbook_owner(package, chart, id, &target)?;
    let index = package
        .parts
        .iter()
        .position(|part| part.part_name == target)?;
    let part = &package.parts[index];
    let previous = baseline
        .parts
        .iter()
        .find(|item| item.part_name == "word/documentChartData.xlsx")?;
    if part.content_type != super::WORKBOOK_MIME
        || !part.relationships.is_empty()
        || part.data_base64 != previous.data_base64
    {
        return None;
    }
    Some((index, id.to_owned()))
}

#[path = "docx_chart_sheet_renames.rs"]
mod sheet_renames;

// Direct workbook edits preserve the native formulas (including sheet names
// and named ranges). Only the generated point caches belong to the projection.
fn workbook_formulas(root: &mut Element, source: &Element) -> Result<(), ExportError> {
    fn native(node: &Element) -> bool {
        matches!(
            node.namespace.as_str(),
            super::CHART_NS | chart_native_merge::STRICT_CHART_NS
        )
    }
    fn collect(node: &Element, path: &mut Vec<String>, out: &mut Vec<(Vec<String>, String)>) {
        if !native(node) || node.name == "extLst" {
            return;
        }
        path.push(node.name.clone());
        if node.name == "f" {
            out.push((path.clone(), node.text.clone()));
        }
        for child in &node.children {
            collect(child, path, out);
        }
        path.pop();
    }
    fn bind(
        node: &mut Element,
        path: &mut Vec<String>,
        formulas: &mut std::vec::IntoIter<(Vec<String>, String)>,
    ) -> Result<(), ExportError> {
        if !native(node) || node.name == "extLst" {
            return Ok(());
        }
        path.push(node.name.clone());
        if node.name == "f" {
            let (address, value) = formulas
                .next()
                .ok_or_else(|| super::invalid("embedded chart gained a formula"))?;
            if address != *path || value.trim().is_empty() {
                return Err(super::invalid("embedded chart changed its formula owners"));
            }
            node.set_text(value);
        }
        for child in &mut node.children {
            bind(child, path, formulas)?;
        }
        path.pop();
        Ok(())
    }
    let mut saved = Vec::new();
    collect(source, &mut Vec::new(), &mut saved);
    if saved.is_empty() {
        return Err(super::invalid("embedded chart has no formulas"));
    }
    let mut formulas = saved.into_iter();
    bind(root, &mut Vec::new(), &mut formulas)?;
    if formulas.next().is_some() {
        return Err(super::invalid("embedded chart lost a formula"));
    }
    Ok(())
}

pub(super) fn merge(author: &Value, value: &Value) -> Result<Projection, ExportError> {
    let baseline = value
        .get("baseline")
        .ok_or_else(|| super::invalid("native Word chart has no author baseline"))?;
    let source = source(value)?;
    let before = super::projected_source(baseline)?;
    let mut current = super::projected_source(author)?;
    let mut original = source.package;
    let root = source.root;
    let before_root = chart_index(&before.package, &before.graphic)?;
    let current_root = chart_index(&current.package, &current.graphic)?;
    let old_xml = chart_xml(&original.parts[root])?;
    let before_xml = chart_xml(&before.package.parts[before_root])?;
    let current_xml = chart_xml(&current.package.parts[current_root])?;
    let mut generated = xml::parse(&current_xml).map_err(ExportError::invalid)?;
    let data_equivalent = |left: &Element, right: &Element| {
        let references = |root: &Element| {
            root.descendants("errBars")
                .into_iter()
                .flat_map(|error| error.children.into_iter())
                .filter(|node| {
                    ["plus", "minus"]
                        .iter()
                        .any(|name| node.is(super::CHART_NS, name))
                })
                .map(|node| node.fingerprint())
                .collect::<Vec<_>>()
        };
        references(left) == references(right)
    };
    let equivalent = baseline.get("data") == author.get("data")
        && chart_native_merge::data_equivalent(&before_xml, &current_xml)
            .map_err(ExportError::invalid)?
        && data_equivalent(
            &xml::parse(&before_xml).map_err(ExportError::invalid)?,
            &generated,
        );
    let pending_edit = value
        .get("embeddedWorkbookEdit")
        .filter(|edit| edit.get("data") == author.get("data"));
    if equivalent
        && pending_edit
            .and_then(|edit| edit.get("formulaRenames"))
            .is_none()
    {
        let merged = chart_native_merge::merge(
            &old_xml,
            &before_xml,
            &current_xml,
            chart_native_merge::MergeOptions {
                refresh_data: false,
                replace_external_data: false,
            },
        )
        .map_err(ExportError::invalid)?;
        if merged.changed {
            original.parts[root].data_base64 =
                document_custom_xml::encode_resource(merged.xml.as_bytes());
        }
        current.graphic = source.graphic;
        current.package = original;
        return Ok(current);
    }

    let old_root = xml::parse(&old_xml).map_err(ExportError::invalid)?;
    let linked_refresh = value
        .get("linkedWorkbookRefresh")
        .filter(|edit| edit.get("data") == author.get("data"));
    if let Some(refresh) = linked_refresh {
        let relationship = original.parts[root].relationships.iter().find(|edge| {
            edge.external
                && refresh["relationshipId"].as_str() == Some(edge.id.as_str())
                && refresh["target"].as_str() == Some(edge.target.as_str())
                && document_custom_xml::relationship_is(&edge.kind, "package")
        });
        if refresh["version"] != 1
            || relationship.is_none()
            || pending_edit.is_some()
            || refresh["relationshipId"] != value["linkedWorkbookRelationshipId"]
        {
            return Err(super::invalid(
                "linked Word chart refresh has lost its native source",
            ));
        }
    }
    if pending_edit.is_some() || linked_refresh.is_some() {
        if let Some(edit) = pending_edit {
            let path = value
                .get("embeddedWorkbookPartName")
                .and_then(Value::as_str)
                .ok_or_else(|| super::invalid("edited embedded chart has no active workbook"))?;
            if edit["version"] != 1
                || edit["partName"] != path
                || !value["embeddedWorkbookRelationshipId"]
                    .as_str()
                    .is_some_and(|id| {
                        exclusive_workbook_owner(&original, &old_root, id, path).is_some()
                    })
                || !original.parts.iter().any(|part| {
                    part.part_name == path
                        && part.content_type == super::WORKBOOK_MIME
                        && part.relationships.is_empty()
                })
            {
                return Err(super::invalid(
                    "embedded edit has no matching XLSX dependency",
                ));
            }
        }
        for key in ["categoryField", "valueFields", "seriesToCategory"] {
            if baseline.get(key) != author.get(key) {
                return Err(super::invalid(
                    "embedded chart selectors changed during workbook edit",
                ));
            }
        }
        let merged = chart_native_merge::merge(
            &old_xml,
            &before_xml,
            &current_xml,
            chart_native_merge::MergeOptions {
                refresh_data: !equivalent,
                replace_external_data: false,
            },
        )
        .map_err(ExportError::invalid)?;
        let mut refreshed = xml::parse(&merged.xml).map_err(ExportError::invalid)?;
        if !equivalent {
            workbook_formulas(&mut refreshed, &old_root)?;
        }
        if let Some(renames) = pending_edit.and_then(|edit| edit.get("formulaRenames")) {
            let path = value["embeddedWorkbookPartName"]
                .as_str()
                .ok_or_else(|| super::invalid("missing edited chart workbook path"))?;
            sheet_renames::apply(&mut refreshed, renames, &value["dataReferences"], path)?;
        }
        let final_xml = chart_native_merge::refresh_manifest(&refreshed.render(), &current_xml)
            .map_err(ExportError::invalid)?;
        original.parts[root].data_base64 =
            document_custom_xml::encode_resource(final_xml.as_bytes());
        original.validate().map_err(ExportError::invalid)?;
        current.graphic = source.graphic;
        current.package = original;
        return Ok(current);
    }
    let reusable = reusable_workbook(&original, root, &old_root, &before.package);
    let relationship_id = if let Some((_, id)) = &reusable {
        id.clone()
    } else {
        let mut id = "rIdOfficeEditedChartData".to_owned();
        let mut suffix = 0usize;
        while original.parts[root]
            .relationships
            .iter()
            .any(|item| item.id == id)
        {
            suffix += 1;
            id = format!("rIdOfficeEditedChartData{suffix}");
        }
        id
    };
    let external = generated
        .children
        .iter_mut()
        .find(|node| node.is(super::CHART_NS, "externalData"))
        .ok_or_else(|| super::invalid("edited Word chart has no live workbook binding"))?;
    let old_id = external
        .attribute_ns(sheet_shape::REL_NS, "id")
        .ok_or_else(|| super::invalid("edited Word chart workbook relationship is missing"))?
        .to_owned();
    external.set_attr_ns(sheet_shape::REL_NS, "r:id", &relationship_id);
    let relation = current.package.parts[current_root]
        .relationships
        .iter()
        .find(|item| item.id == old_id && !item.external)
        .ok_or_else(|| super::invalid("edited Word chart workbook target is missing"))?;
    let target = document_custom_xml::resolve_target(
        &current.package.parts[current_root].part_name,
        &relation.target,
    )
    .map_err(ExportError::invalid)?;
    let target_key = document_custom_xml::part_name_key(&target).map_err(ExportError::invalid)?;
    let workbook = current
        .package
        .parts
        .iter()
        .find(|part| {
            document_custom_xml::part_name_key(&part.part_name).is_ok_and(|name| name == target_key)
        })
        .ok_or_else(|| super::invalid("edited Word chart workbook bytes are missing"))?;
    let merged = chart_native_merge::merge(
        &old_xml,
        &before_xml,
        &generated.render(),
        chart_native_merge::MergeOptions {
            refresh_data: true,
            replace_external_data: true,
        },
    )
    .map_err(ExportError::invalid)?;
    original.parts[root].data_base64 = document_custom_xml::encode_resource(merged.xml.as_bytes());
    if let Some((index, _)) = reusable {
        original.parts[index]
            .data_base64
            .clone_from(&workbook.data_base64);
    } else {
        let mut workbook_name = "word/embeddings/officeEditedChartData.xlsx".to_owned();
        let mut suffix = 0usize;
        while original
            .parts
            .iter()
            .any(|part| part.part_name.eq_ignore_ascii_case(&workbook_name))
        {
            suffix += 1;
            workbook_name = format!("word/embeddings/officeEditedChartData{suffix}.xlsx");
        }
        original.parts[root]
            .relationships
            .push(document_drawing_package::Relationship {
                id: relationship_id,
                kind: relation.kind.clone(),
                target: format!("/{workbook_name}"),
                external: false,
            });
        original.parts.push(document_drawing_package::Part {
            part_name: workbook_name,
            content_type: workbook.content_type.clone(),
            data_base64: workbook.data_base64.clone(),
            relationships: workbook.relationships.clone(),
        });
    }
    original.validate().map_err(ExportError::invalid)?;
    current.graphic = source.graphic;
    current.package = original;
    Ok(current)
}

#[cfg(test)]
#[path = "docx_chart_native_merge_tests.rs"]
mod tests;
