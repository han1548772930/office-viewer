//! Actual Word charts and their current embedded workbook/cache own the model.
//! Untouched OPC parts remain available for exact replay and selective updates.
use super::{DrawingArchive, Element, contract, graphic_uri, invalid, native_package, opc, shapes};
use office_io_common::{chart_native_merge, chart_xml};
use serde_json::{Value, json};

use crate::native_chart::data;
const CHART_MIME: &str = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";

fn typed_relationship<'a>(
    transitional: Option<&'a str>,
    strict: Option<&'a str>,
) -> Result<&'a str, String> {
    match (transitional, strict) {
        (Some(id), None) | (None, Some(id)) if !id.trim().is_empty() => Ok(id),
        _ => Err(invalid("Word chart needs one typed relationship")),
    }
}

fn root_part<'a>(
    package: &'a native_package::Package,
    graphic: &Element,
) -> Result<&'a native_package::Part, String> {
    if !shapes::native::main(graphic, "graphicData")
        || !graphic.attribute_ns("", "uri").is_some_and(|uri| {
            matches!(
                uri,
                chart_native_merge::CHART_NS | chart_native_merge::STRICT_CHART_NS
            )
        })
    {
        return Err(invalid(
            "Word chart graphical source must be chart graphicData",
        ));
    }
    let references = graphic.descendants("chart");
    let mut references = references.iter().filter(|node| {
        matches!(
            node.namespace.as_str(),
            chart_native_merge::CHART_NS | chart_native_merge::STRICT_CHART_NS
        )
    });
    let chart = references
        .next()
        .ok_or_else(|| invalid("Word chart has no actual chart reference"))?;
    if references.next().is_some() {
        return Err(invalid("Word chart has competing graphical references"));
    }
    let id = typed_relationship(
        chart.attribute_ns(shapes::REL_NS, "id"),
        chart.attribute_ns(native_package::STRICT_REL_NS, "id"),
    )?;
    let relation = package
        .relationships
        .iter()
        .find(|relation| {
            relation.id == id && !relation.external && opc::relationship_is(&relation.kind, "chart")
        })
        .ok_or_else(|| invalid("Word chart relationship has the wrong type or target"))?;
    let path = opc::resolve_target(&package.owner_part, &relation.target)?;
    let key = opc::part_name_key(&path)?;
    package
        .parts
        .iter()
        .find(|part| {
            part.content_type == CHART_MIME
                && opc::part_name_key(&part.part_name).is_ok_and(|name| name == key)
        })
        .ok_or_else(|| invalid("Word chart graphical target is missing or has wrong content type"))
}

fn source_xml(part: &native_package::Part) -> Result<String, String> {
    opc::decode_xml_text(
        &native_package::decode(&part.data_base64)?,
        native_package::MAX_PART_BYTES,
    )
    .map(|value| value.0)
}
fn theme_override(
    package: &native_package::Package,
    chart: &native_package::Part,
) -> Result<Option<String>, String> {
    let mut relations = chart
        .relationships
        .iter()
        .filter(|relation| opc::relationship_is(&relation.kind, "themeOverride"));
    let Some(relation) = relations.next() else {
        return Ok(None);
    };
    if relation.external || relations.next().is_some() {
        return Err(invalid(
            "Word chart has an invalid or competing theme override",
        ));
    }
    let target = opc::resolve_target(&chart.part_name, &relation.target)?;
    let key = opc::part_name_key(&target)?;
    let part = package
        .parts
        .iter()
        .find(|part| {
            part.content_type == "application/vnd.openxmlformats-officedocument.themeOverride+xml"
                && opc::part_name_key(&part.part_name).is_ok_and(|name| name == key)
        })
        .ok_or_else(|| invalid("Word chart theme override is missing or has wrong content type"))?;
    source_xml(part).map(Some)
}
fn embedded_workbook<'a>(
    package: &'a native_package::Package,
    part: &native_package::Part,
    root: &chart_xml::Node,
) -> Result<Option<&'a native_package::Part>, String> {
    let mut sources = root.children.iter().filter(|node| {
        node.name == "externalData"
            && matches!(
                node.namespace.as_deref(),
                Some(chart_xml::CHART_NS | chart_native_merge::STRICT_CHART_NS)
            )
    });
    let Some(source) = sources.next() else {
        return Ok(None);
    };
    if sources.next().is_some() {
        return Err(invalid("Word chart has competing external data owners"));
    }
    let id = typed_relationship(
        source.attribute_ns(shapes::REL_NS, "id"),
        source.attribute_ns(native_package::STRICT_REL_NS, "id"),
    )?;
    let relation = part
        .relationships
        .iter()
        .find(|relation| relation.id == id)
        .ok_or_else(|| invalid("Word chart external data relationship is missing"))?;
    // Linked data stays a link plus current native cache. Import never loads
    // a network resource or guesses a local workbook for that relationship.
    if relation.external {
        return Ok(None);
    }
    if !opc::relationship_is(&relation.kind, "package") {
        return Err(invalid(
            "Word chart external data relationship has the wrong type",
        ));
    }
    let target = opc::resolve_target(&part.part_name, &relation.target)?;
    let key = opc::part_name_key(&target)?;
    package
        .parts
        .iter()
        .find(|candidate| opc::part_name_key(&candidate.part_name).is_ok_and(|name| name == key))
        .map(Some)
        .ok_or_else(|| invalid("Word chart embedded workbook part is missing"))
}

pub(super) fn read(
    archive: &mut DrawingArchive<'_>,
    owner: &str,
    graphic: &Element,
    geometry: shapes::Affine,
    placement: Value,
    previous: Option<&Value>,
    theme_xml: Option<&String>,
) -> Result<Value, String> {
    let relations = super::relations(archive, owner)?;
    let package = super::package(archive, owner, graphic, &relations)?;
    let part = root_part(&package, graphic)?;
    let source = source_xml(part)?;
    let local_theme = theme_override(&package, part)?;
    let parsed = crate::native_chart::read_with_theme_xml(
        0,
        &source,
        theme_xml.map(String::as_str),
        local_theme.as_deref(),
    )?;
    let payload = parsed.payload;
    let mut root = chart_xml::parse(&source)?;
    crate::native_chart::normalize_native_vocabulary(&mut root);
    let embedded = embedded_workbook(&package, part, &root)?;
    let workbook_bytes = embedded
        .map(|part| native_package::decode(&part.data_base64))
        .transpose()?;
    let workbook = workbook_bytes
        .as_deref()
        .map(crate::workbook_reader::open)
        .transpose()
        .map_err(|failure| {
            invalid(&format!(
                "embedded chart workbook: {} ({})",
                failure.error.message,
                failure.error.details.unwrap_or_default()
            ))
        })?;
    let projected = data::project(&root, workbook.as_ref(), &payload)?;
    let mut diagnostics = payload.unsupported_reasons.clone();
    let data_references = match data::reference_plan(&root, &payload, &projected) {
        Ok(references) => references,
        Err(reason) => {
            diagnostics.push(reason);
            Vec::new()
        }
    };
    let formatted = workbook.as_ref().and_then(|book| {
        match data::formatted_document_chart_data(&root, book, &payload, &projected) {
            Ok(formatted) => Some(formatted),
            Err(reason) => {
                diagnostics.push(reason);
                None
            }
        }
    });
    // A literal/cache is fully owned by the document's editable data model.
    diagnostics.retain(|reason| reason != "CHART_LITERAL_OR_UNBOUND_SERIES");
    diagnostics.extend(projected.diagnostics);
    diagnostics.sort();
    diagnostics.dedup();
    let id = previous
        .and_then(|author| author.get("id"))
        .and_then(Value::as_str)
        .map(str::to_owned)
        .unwrap_or_else(|| format!("office-chart-{owner}-{}", geometry.matrix.e));
    let date1904 = workbook
        .as_ref()
        .map(|book| book.date1904)
        .unwrap_or_else(|| {
            root.value("date1904")
                .is_some_and(|value| matches!(value, "1" | "true"))
        });
    // Only the internal package relationship selected by this chart's c:externalData
    // identifies the active workbook. An edited chart can retain earlier parts.
    let embedded_part_name = embedded.map(|part| part.part_name.clone());
    let chart_part_name = part.part_name.clone();
    let workbook_relation_id = root
        .children
        .iter()
        .find(|node| {
            node.name == "externalData"
                && matches!(
                    node.namespace.as_deref(),
                    Some(chart_xml::CHART_NS | chart_native_merge::STRICT_CHART_NS)
                )
        })
        .map(|node| {
            typed_relationship(
                node.attribute_ns(shapes::REL_NS, "id"),
                node.attribute_ns(native_package::STRICT_REL_NS, "id"),
            )
        })
        .transpose()?;
    let mut author = json!({"id":id,"type":payload.kind,"data":{"fields":projected.fields,"records":projected.records,"date1904":date1904},
        "geometry":geometry,"placement":placement,"title":payload.title.unwrap_or_default(),"subtitle":payload.subtitle.unwrap_or_default(),"palette":[],
        "options":projected.options,"legend":{"visible":payload.legend,"position":payload.legend_position.unwrap_or_else(|| "bottom".into()),"font":payload.legend_font},
        "categoryField":projected.category_field,"valueFields":projected.value_fields,"seriesToCategory":projected.series_to_category,"xAxis":payload.x_axis,"yAxis":payload.y_axis,"revision":0,
        "metadata":{"officeDocumentChartSource":{"version":1,"graphicDataXml":graphic.render(),"package":package,"chartPartName":chart_part_name,"themeXml":theme_xml,"themeOverrideXml":local_theme,"nativeChartXml":source,"dataReferences":data_references,"unresolved":diagnostics}}});
    if let Some(id) = workbook_relation_id {
        let key = if embedded.is_some() {
            "embeddedWorkbookRelationshipId"
        } else {
            "linkedWorkbookRelationshipId"
        };
        author["metadata"]["officeDocumentChartSource"][key] = json!(id);
    }
    if let Some(name) = embedded_part_name {
        author["metadata"]["officeDocumentChartSource"]["embeddedWorkbookPartName"] = json!(name);
    }
    if let (Some(data), Some(formatted)) = (author["data"].as_object_mut(), formatted) {
        data.extend(formatted);
    }
    for key in ["xAxis", "yAxis"] {
        if author.get(key).is_some_and(Value::is_null) {
            author.as_object_mut().unwrap().remove(key);
        }
    }
    if author["legend"]["font"].is_null() {
        author["legend"].as_object_mut().unwrap().remove("font");
    }
    author["metadata"]["officeDocumentChartSource"]["baseline"] = contract::semantic(&author);
    if let Some(previous) = previous {
        author["metadata"]["retainedChartAuthors"] = json!([previous]);
    }
    Ok(author)
}

pub(super) enum SavedChartOwner {
    Standalone,
    GroupMember(Option<u32>),
}

/// A chart can be the sole member of an affine Word wrapper. Changes to its
/// dependency bytes do not change the identity or position of that wrapper.
pub(super) fn read_changed_chart(
    archive: &mut DrawingArchive<'_>,
    owner: &str,
    drawing: &Element,
    previous: &Value,
    theme_xml: Option<&String>,
) -> Result<Value, String> {
    let graphic = saved_graphic(drawing, SavedChartOwner::Standalone)?;
    let geometry = serde_json::from_value(previous["geometry"].clone())
        .map_err(|error| invalid(&error.to_string()))?;
    let mut current = read(
        archive,
        owner,
        &graphic,
        geometry,
        previous["placement"].clone(),
        Some(previous),
        theme_xml,
    )?;
    restore_chart_frame(&mut current, previous);
    Ok(current)
}

fn restore_chart_frame(current: &mut Value, previous: &Value) {
    for key in [
        "id",
        "name",
        "description",
        "visible",
        "selectable",
        "geometry",
        "placement",
    ] {
        if let Some(value) = previous.get(key) {
            current[key] = value.clone();
        }
    }
    let baseline = contract::semantic(current);
    current["metadata"]["officeDocumentChartSource"]["baseline"] = baseline;
}

fn saved_graphic(drawing: &Element, identity: SavedChartOwner) -> Result<Element, String> {
    let frames;
    let scope = if let SavedChartOwner::GroupMember(frame_id) = identity {
        let id = frame_id.ok_or_else(|| invalid("missing or ambiguous group chart mapping"))?;
        frames = drawing.descendants("graphicFrame");
        let mut matching = frames.iter().filter(|frame| {
            frame.namespace == contract::WPG_NS
                && frame.children.iter().any(|node| {
                    node.is(contract::WPG_NS, "cNvPr")
                        && node
                            .attribute_ns("", "id")
                            .and_then(|value| value.parse::<u32>().ok())
                            == Some(id)
                })
        });
        let frame = matching
            .next()
            .ok_or_else(|| invalid("saved chart frame is missing"))?;
        if matching.next().is_some() {
            return Err(invalid("saved chart has competing native frames"));
        }
        frame
    } else {
        drawing
    };
    let graphics = scope.descendants("graphicData");
    let mut matches = graphics.iter().filter(|graphic| {
        shapes::native::main(graphic, "graphicData")
            && graphic
                .attribute_ns("", "uri")
                .is_some_and(|uri| graphic_uri(uri, "chart"))
    });
    let graphic = matches
        .next()
        .ok_or_else(|| invalid("saved chart has no native graphic"))?;
    if matches.next().is_some() {
        return Err(invalid("saved chart has ambiguous native graphics"));
    }
    Ok(graphic.clone())
}

/// A matching author fingerprint restores editor-only fields. The active OPC
/// relationship still belongs to the saved drawing, including after a data edit.
/// A standalone chart may be wrapped by a Word affine group. Actual multi-chart
/// groups identify each frame through the saved native child ID.
fn rebind_saved_source(
    archive: &mut DrawingArchive<'_>,
    owner: &str,
    drawing: &Element,
    identity: SavedChartOwner,
    author: &mut Value,
    theme_xml: Option<&String>,
) -> Result<(), String> {
    let graphic = saved_graphic(drawing, identity)?;
    let geometry = serde_json::from_value(author["geometry"].clone())
        .map_err(|error| invalid(&error.to_string()))?;
    let mut current = read(
        archive,
        owner,
        &graphic,
        geometry,
        author["placement"].clone(),
        None,
        theme_xml,
    )?;
    let mut source = current["metadata"]["officeDocumentChartSource"].take();
    source["baseline"] = contract::semantic(author);
    let fields = author
        .as_object_mut()
        .ok_or_else(|| invalid("invalid chart author"))?;
    let metadata = fields.entry("metadata").or_insert_with(|| json!({}));
    if metadata.is_null() {
        *metadata = json!({});
    }
    metadata
        .as_object_mut()
        .ok_or_else(|| invalid("invalid chart metadata"))?
        .insert("officeDocumentChartSource".into(), source);
    Ok(())
}

pub(super) fn restore_saved_source(
    archive: &mut DrawingArchive<'_>,
    owner: &str,
    drawing: &Element,
    identity: SavedChartOwner,
    author: &mut Value,
    theme_xml: Option<&String>,
    warnings: &mut Vec<String>,
) {
    if let Err(error) = rebind_saved_source(archive, owner, drawing, identity, author, theme_xml) {
        // Preserve existing replay information but never refresh from obsolete bytes.
        if let Some(source) = author
            .get_mut("metadata")
            .and_then(|metadata| metadata.get_mut("officeDocumentChartSource"))
            .and_then(Value::as_object_mut)
        {
            // The writer validates the two claims together. Keeping just the
            // ID would also prevent replay of the preserved native package.
            source.remove("embeddedWorkbookPartName");
            source.remove("embeddedWorkbookRelationshipId");
            source.remove("linkedWorkbookRelationshipId");
            source.remove("linkedWorkbookRefresh");
        }
        warnings.push(format!("DOCUMENT_NATIVE_CHART_SOURCE: {owner}/{}; {error}; embedded refresh unavailable, linked refresh unavailable", author["id"]));
    }
}

#[cfg(test)]
#[path = "document_chart_source_tests.rs"]
mod tests;
