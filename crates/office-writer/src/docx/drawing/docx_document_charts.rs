//! Word charts reuse the project's actual XLSX chart/data writer. The embedded
//! workbook is a real editable XLSX, connected through c:externalData; there is
//! no second chart serializer or raster substitute in the document host.
use super::{WriteContext, groups, native_package};
use crate::{ExportError, ExportWarning};
use office_io_common::conditional_format_xml::{self as xml, Element};
use office_io_common::document_shape as contract;
use office_io_common::sheet_shape as shapes;
use office_io_common::{document_custom_xml as opc, document_drawing_package as package};
use serde_json::{Map, Value, json};
use std::io::{Cursor, Read};
use zip::ZipArchive;
const CHART_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const CHART_MIME: &str = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
const WORKBOOK_MIME: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
#[path = "docx_chart_native_merge.rs"]
mod native_merge;
struct Projection {
    graphic: Element,
    package: package::Package,
    warnings: Vec<ExportWarning>,
}

pub(super) fn proxy(author: &Value) -> Result<shapes::Shape, ExportError> {
    serde_json::from_value(json!({"id":author["id"],"name":author["name"],"description":author["description"],"visible":author["visible"],"selectable":author["selectable"],"geometry":author["geometry"],"placement":author["placement"],"source":{"kind":"preset","preset":"rect"}})).map_err(|error|invalid(&error.to_string()))
}
pub(super) fn content(author: &Value) -> Value {
    let mut value = contract::semantic(author);
    if let Some(values) = value.as_object_mut() {
        for key in [
            "geometry",
            "placement",
            "name",
            "description",
            "visible",
            "selectable",
            "revision",
        ] {
            values.remove(key);
        }
    }
    value
}
fn bytes(archive: &mut ZipArchive<Cursor<&[u8]>>, name: &str) -> Result<Vec<u8>, ExportError> {
    let file = archive
        .by_name(name)
        .map_err(|error| invalid(&error.to_string()))?;
    if file.size() > package::MAX_PART_BYTES as u64 {
        return Err(invalid("embedded chart resource exceeds its byte budget"));
    }
    let mut output = Vec::new();
    file.take(package::MAX_PART_BYTES as u64 + 1)
        .read_to_end(&mut output)
        .map_err(|error| invalid(&error.to_string()))?;
    if output.len() > package::MAX_PART_BYTES {
        return Err(invalid("embedded chart resource exceeds its byte budget"));
    }
    Ok(output)
}

fn worksheet_cell(
    value: &Value,
    display: Option<&str>,
    author: Option<&Value>,
) -> Result<Value, ExportError> {
    let mut cell = json!({"value":value});
    if let Some(display) = display.filter(|_| !value.is_null()) {
        cell["display"] = json!(display);
    }
    let Some(author) = author else {
        return Ok(cell);
    };
    let author = author
        .as_object()
        .ok_or_else(|| invalid("chart data cell author must be an object"))?;
    for (key, entry) in author {
        let text = entry
            .as_str()
            .ok_or_else(|| invalid("chart data cell author must contain text attributes"))?;
        match key.as_str() {
            "numberFormat" if !text.is_empty() && text.encode_utf16().count() <= 4096 => {
                cell["style"] = json!({"numberFormat":text});
            }
            "formula"
                if text.starts_with('=')
                    && text.len() > 1
                    && text.encode_utf16().count() <= 32768 =>
            {
                cell["formula"] = entry.clone();
            }
            "cachedDataType"
                if author.contains_key("formula")
                    && matches!(text, "string" | "number" | "boolean" | "error") =>
            {
                cell["cachedDataType"] = entry.clone();
            }
            _ => {
                return Err(invalid(
                    "chart data cell formula or number format is invalid",
                ));
            }
        }
    }
    Ok(cell)
}

fn workbook(author: &Value) -> Result<Value, ExportError> {
    let data = author
        .get("data")
        .ok_or_else(|| invalid("document chart has no independently editable data"))?;
    let fields = data
        .get("fields")
        .and_then(Value::as_array)
        .filter(|fields| !fields.is_empty() && fields.len() <= 1000)
        .ok_or_else(|| invalid("document chart fields exceed the typed document budget"))?;
    let records = data
        .get("records")
        .and_then(Value::as_array)
        .filter(|records| {
            records.len() <= 250000 && records.len().saturating_mul(fields.len()) <= 2_000_000
        })
        .ok_or_else(|| invalid("document chart records exceed the typed document budget"))?;
    let empty_cell_authors = Map::new();
    let cell_authors = match data.get("cells") {
        Some(Value::Object(cells)) => cells,
        Some(_) => return Err(invalid("chart data cell authors must be an object")),
        None => &empty_cell_authors,
    };
    let mut remaining_cell_authors = cell_authors.len();
    let mut cells = Map::new();
    let mut insert_cell = |row: usize, column: usize, value: &Value, display: Option<&str>| {
        let key = format!("{row}:{column}");
        let cell_author = cell_authors.get(&key);
        if cell_author.is_some() {
            remaining_cell_authors -= 1;
        }
        if !value.is_null() || cell_author.is_some() {
            cells.insert(key, worksheet_cell(value, display, cell_author)?);
        }
        Ok::<(), ExportError>(())
    };
    for (column, field) in fields.iter().enumerate() {
        if !field.is_string() {
            return Err(invalid("document chart field names must be text"));
        }
        insert_cell(0, column, field, None)?;
    }
    for (row, record) in records.iter().enumerate() {
        let record = record
            .as_array()
            .filter(|record| record.len() <= fields.len())
            .ok_or_else(|| invalid("invalid chart data record"))?;
        for (column, value) in record.iter().enumerate() {
            if value.is_array()
                || value.is_object()
                || value.as_f64().is_some_and(|value| !value.is_finite())
            {
                return Err(invalid("invalid chart scalar"));
            }
            let display = data
                .get("formattedRecords")
                .and_then(|rows| rows.get(row))
                .and_then(|row| row.get(column))
                .and_then(Value::as_str);
            insert_cell(row + 1, column, value, display)?;
        }
    }
    if remaining_cell_authors != 0 {
        return Err(invalid(
            "chart data cell authors are outside the editable grid",
        ));
    }
    let mut chart = author.clone();
    let values = chart
        .as_object_mut()
        .ok_or_else(|| invalid("invalid chart author"))?;
    for key in [
        "data",
        "geometry",
        "placement",
        "metadata",
        "name",
        "description",
        "visible",
        "selectable",
        "revision",
    ] {
        values.remove(key);
    }
    chart["sheetId"] = json!("document-chart-data");
    chart["source"] = json!({"sheetId":"document-chart-data","orientation":"columns","range":{"startRow":0,"startCol":0,"endRow":records.len().max(1),"endCol":fields.len()-1}});
    chart["position"] = json!({"x":0,"y":0});
    chart["size"] =
        json!({"width":author["geometry"]["width"],"height":author["geometry"]["height"]});
    Ok(
        json!({"kind":"workbook","name":"Chart data","date1904":data.get("date1904").and_then(Value::as_bool).unwrap_or(false),"sheets":[{"id":"document-chart-data","name":"Chart Data","visible":true,"cells":cells,"rowCount":records.len().max(1)+1,"columnCount":fields.len()}],"charts":[chart]}),
    )
}
fn projected_source(author: &Value) -> Result<Projection, ExportError> {
    let model = workbook(author)?;
    let (encoded, warnings) = crate::export_xlsx_bytes(&model.to_string())?;
    if encoded.len() > package::MAX_PART_BYTES {
        return Err(invalid("editable chart workbook exceeds its byte budget"));
    }
    let mut archive = ZipArchive::new(Cursor::new(encoded.as_slice()))
        .map_err(|error| invalid(&error.to_string()))?;
    let types = xml::parse(
        &opc::decode_xml_text(
            &bytes(&mut archive, "[Content_Types].xml")?,
            package::MAX_PART_BYTES,
        )
        .map_err(ExportError::invalid)?
        .0,
    )
    .map_err(ExportError::invalid)?;
    let chart = types
        .children
        .iter()
        .find(|node| node.attribute_ns("", "ContentType") == Some(CHART_MIME))
        .and_then(|node| node.attribute_ns("", "PartName"))
        .map(|name| name.trim_start_matches('/').to_owned())
        .ok_or_else(|| invalid("chart type requires its native Office adapter"))?;
    let host = "xl/documentChartHost.xml";
    let graphic=xml::parse(&format!("<a:graphicData xmlns:a=\"{}\" xmlns:c=\"{CHART_NS}\" xmlns:r=\"{}\" uri=\"{CHART_NS}\"><c:chart r:id=\"rIdDocumentChart\"/></a:graphicData>",shapes::MAIN_NS,shapes::REL_NS)).map_err(ExportError::invalid)?;
    let roots = [package::Relationship {
        id: "rIdDocumentChart".into(),
        kind: format!("{}/chart", shapes::REL_NS),
        target: format!("/{chart}"),
        external: false,
    }];
    let mut source = package::capture(host, &graphic, &roots, |name| {
        let mime = types
            .children
            .iter()
            .find(|node| {
                node.name == "Override"
                    && node
                        .attribute_ns("", "PartName")
                        .is_some_and(|part| part.trim_start_matches('/') == name)
            })
            .or_else(|| {
                types.children.iter().find(|node| {
                    node.name == "Default"
                        && node.attribute_ns("", "Extension").is_some_and(|extension| {
                            name.rsplit('.')
                                .next()
                                .is_some_and(|value| value.eq_ignore_ascii_case(extension))
                        })
                })
            })
            .and_then(|node| node.attribute_ns("", "ContentType"))
            .ok_or_else(|| "document chart dependency has no content type".to_owned())?;
        let data = bytes(&mut archive, name).map_err(|error| error.to_string())?;
        let rel_path = opc::relationship_part(name);
        let rel_bytes = match archive.by_name(&rel_path) {
            Ok(mut file) => {
                if file.size() > 8 * 1024 * 1024 {
                    return Err("document chart relationship part exceeds budget".into());
                }
                let mut data = Vec::new();
                file.read_to_end(&mut data)
                    .map_err(|error| error.to_string())?;
                Some(data)
            }
            Err(zip::result::ZipError::FileNotFound) => None,
            Err(error) => return Err(error.to_string()),
        };
        let relations = rel_bytes
            .map(|data| {
                opc::decode_xml_text(&data, 8 * 1024 * 1024)
                    .and_then(|(xml, _, _)| opc::relationships(&xml))
            })
            .transpose()?
            .unwrap_or_default()
            .into_iter()
            .map(package::Relationship::from)
            .collect();
        Ok((mime.into(), data, relations))
    })
    .map_err(ExportError::invalid)?;
    let embedded = "word/documentChartData.xlsx".to_owned();
    let part = source
        .parts
        .iter_mut()
        .find(|part| part.part_name == chart)
        .ok_or_else(|| invalid("native chart part is missing"))?;
    let mut chart_xml = xml::parse(
        &opc::decode_xml_text(
            &package::decode(&part.data_base64).map_err(ExportError::invalid)?,
            package::MAX_PART_BYTES,
        )
        .map_err(ExportError::invalid)?
        .0,
    )
    .map_err(ExportError::invalid)?;
    let mut relation = "rIdWordChartData".to_owned();
    let mut sequence = 0usize;
    while part
        .relationships
        .iter()
        .any(|existing| existing.id == relation)
    {
        sequence += 1;
        relation = format!("rIdWordChartData{sequence}");
    }
    let mut external = Element::prefixed(CHART_NS, "c", "externalData");
    external.set_attr_ns(shapes::REL_NS, "r:id", &relation);
    let mut update = Element::prefixed(CHART_NS, "c", "autoUpdate");
    update.set_attr("val", "0");
    external.push(update);
    chart_xml.replace_children(|node| node.is(CHART_NS, "externalData"), vec![external]);
    chart_xml.order_children(&[
        "date1904",
        "lang",
        "roundedCorners",
        "AlternateContent",
        "style",
        "clrMapOvr",
        "pivotSource",
        "protection",
        "chart",
        "spPr",
        "txPr",
        "externalData",
        "printSettings",
        "userShapes",
        "extLst",
    ]);
    chart_xml.set_attr("xmlns:r", shapes::REL_NS);
    part.data_base64 = opc::encode_resource(chart_xml.render().as_bytes());
    part.relationships.push(package::Relationship {
        id: relation,
        kind: format!("{}/package", shapes::REL_NS),
        target: format!("/{embedded}"),
        external: false,
    });
    source.parts.push(package::Part {
        part_name: embedded,
        content_type: WORKBOOK_MIME.into(),
        data_base64: opc::encode_resource(&encoded),
        relationships: Vec::new(),
    });
    drop(archive);
    Ok(Projection {
        graphic,
        package: source,
        warnings,
    })
}
pub(super) fn graphic(
    context: &mut WriteContext<'_>,
    author: &Value,
    native_id: u32,
) -> Result<Element, ExportError> {
    if let Some(source) = author
        .get("metadata")
        .and_then(|metadata| metadata.get("officeDocumentChartSource"))
    {
        if source.get("version").and_then(Value::as_u64) != Some(1) {
            return Err(invalid("invalid native document chart source version"));
        }
        if source.get("baseline").map(content) == Some(content(author))
            && source["embeddedWorkbookEdit"].get("formulaRenames").is_none()
        {
            let mut projection = native_merge::replay(source)?;
            native_package::bind(
                context,
                &mut projection.graphic,
                &projection.package,
                native_id,
            )?;
            return Ok(projection.graphic);
        }
        let mut projection = native_merge::merge(author, source)?;
        context.warnings.extend(projection.warnings);
        native_package::bind(
            context,
            &mut projection.graphic,
            &projection.package,
            native_id,
        )?;
        return Ok(projection.graphic);
    }
    let mut projection = projected_source(author)?;
    context.warnings.extend(projection.warnings);
    native_package::bind(
        context,
        &mut projection.graphic,
        &projection.package,
        native_id,
    )?;
    Ok(projection.graphic)
}
fn invalid(message: &str) -> ExportError {
    super::invalid(message)
}
pub(super) fn native_frame(
    context: &mut WriteContext<'_>,
    author: &Value,
    native_id: u32,
    graphic: &Element,
) -> Result<Element, ExportError> {
    let geometry: shapes::Affine = serde_json::from_value(author["geometry"].clone())
        .map_err(|error| invalid(&error.to_string()))?;
    let (child, parent) =
        shapes::geometry::split_affine(&geometry).map_err(ExportError::invalid)?;
    let transform = shapes::geometry::transform(&child).map_err(ExportError::invalid)?;
    let frame=xml::parse(&format!("<wpg:graphicFrame xmlns:wpg=\"{}\" xmlns:a=\"{}\"><wpg:cNvPr id=\"{native_id}\" name=\"{}\" descr=\"{}\" hidden=\"{}\"/><wpg:cNvFrPr><a:graphicFrameLocks noSelect=\"{}\"/></wpg:cNvFrPr>{}<a:graphic>{}</a:graphic></wpg:graphicFrame>",contract::WPG_NS,shapes::MAIN_NS,xml::escape(author.get("name").and_then(Value::as_str).or_else(||author["id"].as_str()).unwrap_or("Chart")),xml::escape(author.get("description").and_then(Value::as_str).unwrap_or("")),u8::from(author.get("visible").and_then(Value::as_bool)==Some(false)),u8::from(author.get("selectable").and_then(Value::as_bool)==Some(false)),transform.replace("a:xfrm","wpg:xfrm"),graphic.render())).map_err(ExportError::invalid)?;
    if let Some(parent) = parent {
        let group_id = context.shapes.next_id;
        context.shapes.next_id = group_id
            .checked_add(1)
            .ok_or_else(|| invalid("chart affine group ID overflow"))?;
        let xdr = shapes::geometry::affine_group(&parent, group_id, &frame.render())
            .map_err(ExportError::invalid)?;
        let xdr = xml::parse(&xdr).map_err(ExportError::invalid)?;
        let converted = super::to_word_object(&xdr, true)?;
        let root = xml::parse(&format!(
            "<root xmlns:wpg=\"{}\">{converted}</root>",
            contract::WPG_NS
        ))
        .map_err(ExportError::invalid)?;
        return Ok(root.detached_child(
            root.children
                .first()
                .ok_or_else(|| invalid("chart affine group is missing"))?,
        ));
    }
    Ok(frame)
}
pub(super) fn run(
    context: &mut WriteContext<'_>,
    run: &Value,
) -> Result<Option<String>, ExportError> {
    let Some(atom) = run
        .get("metadata")
        .and_then(|metadata| metadata.get("chartAtom"))
    else {
        return Ok(None);
    };
    let id = atom
        .get("chartId")
        .and_then(Value::as_str)
        .ok_or_else(|| invalid("chart atom has no identity"))?;
    if atom.get("version").and_then(Value::as_u64) != Some(1)
        || run.get("text").and_then(Value::as_str) != Some("\u{fffc}")
        || atom.get("runId") != run.get("id")
    {
        return Err(invalid("invalid actual chart reference atom"));
    }
    let author = context
        .shapes
        .chart_authors
        .get(id)
        .cloned()
        .ok_or_else(|| invalid("chart atom has no real document chart owner"))?;
    if !context.shapes.used_charts.insert(id.into()) {
        return Err(invalid("chart belongs to multiple actual reference atoms"));
    }
    if let Some(group) = groups::chart(context, id)? {
        return Ok(Some(group));
    }
    let native_id = context.shapes.chart_ids[id];
    let graphic = graphic(context, &author, native_id)?;
    let proxy = proxy(&author)?;
    let frame = &proxy.geometry;
    let width = shapes::emu(frame.width * frame.matrix.a.hypot(frame.matrix.b))
        .map_err(ExportError::invalid)?
        .max(1)
        .to_string();
    let height = shapes::emu(frame.height * frame.matrix.c.hypot(frame.matrix.d))
        .map_err(ExportError::invalid)?
        .max(1)
        .to_string();
    let child_id = context.shapes.next_id;
    context.shapes.next_id = child_id
        .checked_add(1)
        .ok_or_else(|| invalid("chart frame ID overflow"))?;
    let object = native_frame(context, &author, child_id, &graphic)?;
    let (w, h) = (
        shapes::emu(frame.width)
            .map_err(ExportError::invalid)?
            .max(1),
        shapes::emu(frame.height)
            .map_err(ExportError::invalid)?
            .max(1),
    );
    let object = format!(
        "<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{w}\" cy=\"{h}\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"{w}\" cy=\"{h}\"/></a:xfrm></wpg:grpSpPr>{}</wpg:wgp>",
        object.render()
    );
    let drawing = super::word_graphic(
        &proxy,
        native_id,
        &width,
        &height,
        &format!(
            "<a:graphicData uri=\"{}\">{object}</a:graphicData>",
            contract::WPG_NS
        ),
    )?;
    let node = xml::parse(&drawing).map_err(ExportError::invalid)?;
    let package = context
        .package
        .drawing_dependencies(&context.relationship_owner, &node)?;
    let resources = package.image_resources().map_err(ExportError::invalid)?;
    let fingerprint = shapes::fingerprint(&node, &resources).map_err(ExportError::invalid)?;
    context
        .shapes
        .source
        .projections
        .push(contract::Projection {
            part_name: context.relationship_owner.clone(),
            native_id,
            fingerprint,
            resources,
            author,
            theme_fingerprint: None,
            package_fingerprint: Some(package.fingerprint().map_err(ExportError::invalid)?),
        });
    Ok(Some(format!("<w:r>{drawing}</w:r>")))
}
