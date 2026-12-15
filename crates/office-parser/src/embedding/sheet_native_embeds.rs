//! Worksheet OLE objects follow their actual worksheet relationship and share
//! the drawing carrier, child decoder and recursion budget used by Word.

use std::collections::BTreeMap;
use std::io::{BufReader, Cursor};

use office_io_common::conditional_format_xml::{self as xml, Element, XmlSelectionLimits};
use office_io_common::document_custom_xml as opc;
use office_io_common::document_drawing_package as native;
use office_io_common::sheet_image;
use office_io_common::sheet_shape;
use serde_json::{Value, json};
use zip::ZipArchive;

use crate::document_custom_xml::{self, ContentTypes, PackageNames};
use crate::document_native_embeds::Budget;
use crate::embedded_office_input;
use crate::model::{SheetPayload, WorkbookPayload};
use crate::xlsx_parts;

const SHEET_NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const STRICT_SHEET_NS: &str = "http://purl.oclc.org/ooxml/spreadsheetml/main";
const VML_NS: &str = "urn:schemas-microsoft-com:vml";
const OFFICE_VML_NS: &str = "urn:schemas-microsoft-com:office:office";
const EXCEL_VML_NS: &str = "urn:schemas-microsoft-com:office:excel";

fn sheet(node: &Element, name: &str) -> bool {
    node.name == name && matches!(node.namespace.as_str(), SHEET_NS | STRICT_SHEET_NS)
}

fn marker(node: &Element, name: &str) -> Result<Option<Value>, String> {
    let Some(source) = node.descendants(name).into_iter().find(|node| sheet(node, name)) else { return Ok(None); };
    let number = |name: &str| -> Result<f64, String> {
        let source = source.children.iter().find(|node| sheet_shape::native::drawing(node, name))
            .ok_or("OFFICE_NATIVE_EMBED_INVALID: worksheet object marker is incomplete")?;
        source.text.trim().parse::<f64>().ok().filter(|number| number.is_finite())
            .ok_or_else(|| "OFFICE_NATIVE_EMBED_INVALID: worksheet object marker is invalid".into())
    };
    let column = number("col")?;
    let row = number("row")?;
    if column < 0.0 || column > 16383.0 || column.fract() != 0.0
        || row < 0.0 || row > 1048575.0 || row.fract() != 0.0 {
        return Err("OFFICE_NATIVE_EMBED_INVALID: worksheet object marker exceeds Office bounds".into());
    }
    Ok(Some(json!({"column":column as u32,"row":row as u32,
        "columnOffset":number("colOff")? / 9525.0,"rowOffset":number("rowOff")? / 9525.0})))
}

fn axis_position(input: &SheetPayload, index: u32, horizontal: bool) -> f64 {
    let (default, sizes, spans, hidden, hidden_spans) = if horizontal {
        (input.default_column_width.unwrap_or(64.0), &input.column_widths,
            &input.column_width_spans, input.hidden_columns.iter().map(|value| u32::from(*value)).collect::<Vec<_>>(),
            &input.column_hidden_spans)
    } else {
        (input.default_row_height.unwrap_or(20.0), &input.row_heights, &input.row_height_spans,
            input.hidden_rows.clone(), &input.row_hidden_spans)
    };
    let mut boundaries = std::collections::BTreeSet::from([0, index]);
    for span in spans { if span.start < index { boundaries.insert(span.start); boundaries.insert((span.end + 1).min(index)); } }
    for span in hidden_spans { if span.start < index { boundaries.insert(span.start); boundaries.insert((span.end + 1).min(index)); } }
    for point in sizes { if point.index < index { boundaries.insert(point.index); boundaries.insert(point.index + 1); } }
    for point in &hidden { if *point < index { boundaries.insert(*point); boundaries.insert(*point + 1); } }
    let boundaries = boundaries.into_iter().collect::<Vec<_>>();
    boundaries.windows(2).map(|window| {
        let start = window[0];
        if hidden.contains(&start) || hidden_spans.iter().any(|span| span.value && span.start <= start && start <= span.end) { return 0.0; }
        let size = sizes.iter().find(|point| point.index == start).map(|point| point.size)
            .or_else(|| spans.iter().find(|span| span.start <= start && start <= span.end).map(|span| span.value)).unwrap_or(default);
        f64::from(window[1] - start) * size
    }).sum()
}

fn point(input: &SheetPayload, marker: &Value) -> (f64, f64) {
    (axis_position(input, marker["column"].as_u64().unwrap_or(0) as u32, true) + marker["columnOffset"].as_f64().unwrap_or(0.0),
        axis_position(input, marker["row"].as_u64().unwrap_or(0) as u32, false) + marker["rowOffset"].as_f64().unwrap_or(0.0))
}

fn image_identity(image: &Value) -> Option<u32> {
    image.get("metadata").and_then(|metadata| metadata.get("officeNativeImageId")).and_then(Value::as_u64)
        .and_then(|value| u32::try_from(value).ok()).or_else(|| {
            let text = image.get("metadata")?.get("officeImageSource")?.get("anchorXml")?.as_str()?;
            xml::parse(text).ok()?.descendants("cNvPr").first()?.attribute_ns("", "id")?.parse().ok()
        })
}

fn replace_image_owner(node: &mut Value, old: &str, id: &str) {
    match node {
        Value::Array(values) => { for value in values { replace_image_owner(value, old, id); } }
        Value::Object(fields) => {
            if fields.get("kind").and_then(Value::as_str) == Some("image") && fields.get("id").and_then(Value::as_str) == Some(old) {
                fields.insert("kind".into(), json!("shape")); fields.insert("id".into(), json!(id));
            }
            for value in fields.values_mut() { replace_image_owner(value, old, id); }
        }
        _ => {}
    }
}

fn legacy_object(archive: &mut ZipArchive<Cursor<&[u8]>>, names: &PackageNames, types: &ContentTypes,
    owner: &str, selected: &[Element], links: &[opc::CustomXmlRelationship], id: u32) -> Result<Option<(Element, native::Package)>, String> {
    let Some(legacy) = selected.iter().find(|node| sheet(node, "legacyDrawing")) else { return Ok(None); };
    let relation = legacy.attribute_ns(native::REL_NS, "id").or_else(|| legacy.attribute_ns(native::STRICT_REL_NS, "id"))
        .and_then(|id| links.iter().find(|link| link.id == id)).filter(|link| !link.external && opc::relationship_is(&link.kind, "vmlDrawing"))
        .ok_or("OFFICE_NATIVE_EMBED_INVALID: legacy OLE drawing relationship is missing")?;
    let part = opc::resolve_target(owner, &relation.target)?;
    let bytes = document_custom_xml::bytes(archive, names, &part, native::MAX_PART_BYTES)?
        .ok_or("OFFICE_NATIVE_EMBED_INVALID: legacy OLE drawing is missing")?;
    let text = opc::decode_xml_text(&bytes, native::MAX_PART_BYTES)?.0;
    let root = xml::parse(&text)?;
    let mut shapes = root.descendants("shape").into_iter().filter(|node| node.is(VML_NS, "shape")
        && node.attribute_ns(OFFICE_VML_NS, "spid").or_else(|| node.attribute_ns("", "id"))
            .and_then(|value| value.strip_prefix("_x0000_s")).and_then(|value| value.parse::<u32>().ok()) == Some(id));
    let Some(shape) = shapes.next() else { return Ok(None); };
    if shapes.next().is_some() { return Err("OFFICE_NATIVE_EMBED_INVALID: legacy OLE shape identity is ambiguous".into()); }
    let mut selected = Element::new("", "xml");
    for node in &root.children {
        if node.is(VML_NS, "shapetype") || node.name == "shapelayout" { selected.push(node.clone()); }
    }
    selected.push(shape.clone());
    let relationships = document_custom_xml::related(archive, names, &part)?.map(|(_, links)| links).unwrap_or_default();
    let package = capture(archive, names, types, &part, &selected, &relationships)?;
    Ok(Some((selected, package)))
}

fn legacy_dimension(root: &Element, name: &str) -> Option<f64> {
    let shape = root.descendants("shape").into_iter().find(|node| node.is(VML_NS, "shape"))?;
    let style = shape.attribute_ns("", "style")?;
    let value = style.split(';').filter_map(|value| value.split_once(':'))
        .find(|(key, _)| key.trim() == name)?.1.trim();
    let (number, scale) = if let Some(value) = value.strip_suffix("pt") { (value, 4.0 / 3.0) }
        else if let Some(value) = value.strip_suffix("in") { (value, 96.0) }
        else if let Some(value) = value.strip_suffix("cm") { (value, 96.0 / 2.54) }
        else if let Some(value) = value.strip_suffix("mm") { (value, 96.0 / 25.4) }
        else { (value.strip_suffix("px").unwrap_or(value), 1.0) };
    number.parse::<f64>().ok().map(|value| value * scale).filter(|value| value.is_finite() && value.abs() <= 1e9)
}

fn placement_kind(object: &Element, legacy: Option<&Element>) -> &'static str {
    if let Some(anchor) = object.descendants("anchor").into_iter().find(|node| sheet(node, "anchor")) {
        let enabled = |name| anchor.attribute_ns("", name).is_some_and(|value| value == "1" || value == "true");
        if enabled("sizeWithCells") { "both" } else if enabled("moveWithCells") { "position" } else { "none" }
    } else if let Some(legacy) = legacy {
        if legacy.descendants("SizeWithCells").iter().any(|node| node.is(EXCEL_VML_NS, "SizeWithCells")) { "both" }
        else if legacy.descendants("MoveWithCells").iter().any(|node| node.is(EXCEL_VML_NS, "MoveWithCells")) { "position" }
        else { "none" }
    } else { "none" }
}

fn capture(archive: &mut ZipArchive<Cursor<&[u8]>>, names: &PackageNames, types: &ContentTypes,
    owner: &str, object: &Element, links: &[opc::CustomXmlRelationship]) -> Result<native::Package, String> {
    let links = links.iter().cloned().map(native::Relationship::from).collect::<Vec<_>>();
    native::capture(owner, object, &links, |part| {
        let bytes = document_custom_xml::bytes(archive, names, part, native::MAX_PART_BYTES)?
            .ok_or("OFFICE_NATIVE_EMBED_INVALID: worksheet object dependency is missing")?;
        let relationships = document_custom_xml::related(archive, names, part)?.map(|(_, links)| links).unwrap_or_default()
            .into_iter().map(native::Relationship::from).collect();
        Ok((types.for_part(part)?, bytes, relationships))
    })
}

pub(crate) fn restore(bytes: &[u8], workbook: &mut WorkbookPayload, budget: &mut Budget) -> Result<Vec<String>, String> {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).map_err(|error| error.to_string())?;
    let names = PackageNames::read(&mut archive)?;
    let types = ContentTypes::read(&mut archive, &names)?;
    let parts = xlsx_parts::workbook_parts(&mut archive)?;
    let (authors, _) = crate::sheet_shapes::sources(&mut archive, &parts)?;
    let mut warnings = Vec::new();
    for part in parts.sheets {
        let Some(index) = workbook.sheets.iter().position(|sheet| sheet.name == part.name) else { continue; };
        let input = archive.by_name(&part.path).map_err(|error| error.to_string())?;
        let selected = xml::extract(
            BufReader::new(input),
            XmlSelectionLimits::default(),
            |path, node| {
                Ok(path.len() == 2
                    && path[0].name == "worksheet"
                    && matches!(path[0].namespace.as_str(), SHEET_NS | STRICT_SHEET_NS)
                    && (sheet(node, "oleObjects") || sheet(node, "legacyDrawing")))
            },
        )?;
        if selected.fragments.iter().filter(|node| sheet(node, "oleObjects")).count() > 1 { return Err("OFFICE_NATIVE_EMBED_INVALID: worksheet has multiple OLE object collections".into()); }
        let Some(objects) = selected.fragments.iter().find(|node| sheet(node, "oleObjects")) else { continue; };
        let owner = opc::canonical_part_name(&part.path)?;
        let links = document_custom_xml::related(&mut archive, &names, &owner)?.map(|(_, links)| links).unwrap_or_default();
        let mut identities = BTreeMap::new();
        for object in objects.children.iter().filter(|node| sheet(node, "oleObject")) {
            budget.record_object()?;
            let native_id = object.attribute_ns("", "shapeId").and_then(|value| value.parse::<u32>().ok())
                .ok_or("OFFICE_NATIVE_EMBED_INVALID: worksheet OLE object has no shape identity")?;
            if identities.insert(native_id, ()).is_some() { return Err("OFFICE_NATIVE_EMBED_INVALID: worksheet OLE shape identity is duplicated".into()); }
            let relation_id = object.attribute_ns(native::REL_NS, "id").or_else(|| object.attribute_ns(native::STRICT_REL_NS, "id"));
            let relation = match relation_id {
                Some(id) => Some(links.iter().find(|link| link.id == id)
                    .filter(|link| opc::relationship_is(&link.kind, "oleObject") || opc::relationship_is(&link.kind, "package"))
                    .ok_or("OFFICE_NATIVE_EMBED_INVALID: worksheet OLE relationship is missing or has the wrong kind")?),
                None if object.attribute_ns("", "link").is_some() => None,
                None => return Err("OFFICE_NATIVE_EMBED_INVALID: worksheet OLE object has no relationship".into()),
            };
            let package = capture(&mut archive, &names, &types, &owner, object, &links)?;
            let author = authors.as_ref().and_then(|source| source.projections.iter().find(|projection|
                projection.office_sheet_id == part.office_sheet_id && projection.native_id == native_id));
            let existing = workbook.sheets[index].shapes.iter().position(|shape| {
                author.is_some_and(|author| shape.get("id").and_then(Value::as_str) == Some(author.author.id.as_str()))
                    || shape.get("metadata").and_then(|metadata| metadata.get("officeShapeSource"))
                        .and_then(|source| source.get("nativeId")).and_then(Value::as_u64) == Some(u64::from(native_id))
            });
            let program = object.attribute_ns("", "progId").unwrap_or("Office Object");
            let legacy = legacy_object(&mut archive, &names, &types, &owner, &selected.fragments, &links, native_id)?;
            let legacy_markers = legacy.as_ref().and_then(|(root, _)| crate::office_vml::sheet_anchor(root));
            let from = marker(object, "from")?.or_else(|| legacy_markers.as_ref().map(|markers| markers.0.clone()));
            let to = marker(object, "to")?.or_else(|| legacy_markers.as_ref().map(|markers| markers.1.clone()));
            let has_anchor = from.is_some();
            let from = from.unwrap_or_else(|| json!({"row":0,"column":0,"columnOffset":0,"rowOffset":0}));
            let to = to.unwrap_or_else(|| json!({"row":0,"column":0,"columnOffset":320,"rowOffset":128}));
            let picture = workbook.sheets[index].images.iter().position(|image| image_identity(image) == Some(native_id));
            let id = existing.and_then(|position| workbook.sheets[index].shapes[position].get("id").and_then(Value::as_str))
                .map(str::to_owned).or_else(|| author.map(|author| author.author.id.clone()))
                .unwrap_or_else(|| format!("native-office-{}-{native_id}", part.office_sheet_id));
            let start = point(&workbook.sheets[index], &from);
            let end = point(&workbook.sheets[index], &to);
            let kind = placement_kind(object, legacy.as_ref().map(|(root, _)| root));
            let mut shape = existing.map(|position| workbook.sheets[index].shapes[position].clone()).unwrap_or_else(|| {
                let width = if has_anchor { (end.0 - start.0).max(1.0) } else {
                    legacy.as_ref().and_then(|(root, _)| legacy_dimension(root, "width")).filter(|value| *value > 0.0).unwrap_or(320.0) };
                let height = if has_anchor { (end.1 - start.1).max(1.0) } else {
                    legacy.as_ref().and_then(|(root, _)| legacy_dimension(root, "height")).filter(|value| *value > 0.0).unwrap_or(128.0) };
                let x = if has_anchor { start.0 } else { legacy.as_ref().and_then(|(root, _)| legacy_dimension(root, "margin-left")).unwrap_or(start.0) };
                let y = if has_anchor { start.1 } else { legacy.as_ref().and_then(|(root, _)| legacy_dimension(root, "margin-top")).unwrap_or(start.1) };
                let mut shape = json!({"id":id,"sheetId":format!("office-sheet-{}",part.office_sheet_id),"name":program,"source":{"kind":"preset","preset":"rect"},
                    "geometry":{"width":width,"height":height,"matrix":{"a":1,"b":0,"c":0,"d":1,
                        "e":x,"f":y}},
                    "shapeData":{"version":1,"fill":{"kind":"solid","color":"#f5f5f5"},"stroke":{"fill":{"kind":"solid","color":"#d9d9d9"},"width":1.0}},"metadata":{}});
                if has_anchor {
                    match kind {
                        "position" => shape["placement"] = json!({"kind":kind,"from":from,"width":width,"height":height}),
                        "both" => shape["placement"] = json!({"kind":kind,"from":from,"to":to}),
                        _ => {}
                    }
                }
                shape
            });
            if !shape.get("metadata").is_some_and(Value::is_object) { shape["metadata"] = json!({}); }
            if !shape.get("shapeData").is_some_and(Value::is_object) { shape["shapeData"] = json!({"version":1}); }
            if let Some(picture) = picture {
                let image = workbook.sheets[index].images.remove(picture);
                shape["geometry"] = serde_json::to_value(sheet_image::geometry(&image)?).map_err(|error| error.to_string())?;
                shape["shapeData"]["fill"] = json!({"kind":"picture","picture":{"mode":"stretch","resource":image["resource"]}});
                shape["metadata"]["nativePresentationImage"] = image.clone();
                let image_marker = |value: &Value| json!({"column":value["column"],"row":value["row"],
                    "columnOffset":value["offsetX"],"rowOffset":value["offsetY"]});
                match image["anchorType"].as_str() {
                    Some("0") => shape["placement"] = json!({"kind":"position","from":image_marker(&image["anchor"]),
                        "width":shape["geometry"]["width"],"height":shape["geometry"]["height"]}),
                    Some("1") => shape["placement"] = json!({"kind":"both","from":image_marker(&image["anchor"]),"to":image_marker(&image["endAnchor"])}),
                    _ => { if let Some(shape) = shape.as_object_mut() { shape.remove("placement"); } }
                }
                if let Some(state) = &mut workbook.sheets[index].drawing_state {
                    if let Some(old) = image["id"].as_str() { replace_image_owner(state, old, &id); }
                }
                // Native group geometry is already flattened by the shared image adapter.
                if image["metadata"]["officeImageSource"]["flattenedGroup"] == true { if let Some(shape) = shape.as_object_mut() { shape.remove("placement"); } }
            }
            if !shape.get("metadata").is_some_and(Value::is_object) { shape["metadata"] = json!({}); }
            let prior = shape["metadata"].get("officeEmbeddedSheetDrawing").cloned()
                .or_else(|| author.and_then(|author| author.author.metadata.as_ref()?.get("officeEmbeddedSheetDrawing").cloned()));
            let parse_child = prior.as_ref().map(|value| office_io_common::office_embed::EmbeddedAnchor::from_metadata(
                &json!({"officeEmbeddedSheetDrawing":value}), "officeEmbeddedSheetDrawing")).transpose()?.flatten().is_some();
            budget.record_native_package(&package)?;
            if let Some((_, legacy_package)) = &legacy {
                budget.record_native_package(legacy_package)?;
            }
            let mut source = json!({"version":1,"objectXml":object.render(),"package":package,"program":program,
                "nativeShapeId":native_id,"partName":owner});
            if let Some(prior) = prior { source["anchor"] = prior; }
            if let Some((xml, package)) = &legacy { source["legacyDrawingXml"] = json!(xml.render()); source["legacyPackage"] = json!(package); }
            if relation.is_none_or(|relation| relation.external) || object.attribute_ns("", "link").is_some() {
                source["linkedTarget"] = json!(relation.map(|relation| relation.target.as_str())
                    .or_else(|| object.attribute_ns("", "link")).unwrap_or_default());
                warnings.push(format!("OFFICE_NATIVE_EMBED_LINKED: {owner}/{} retained without network loading", relation_id.unwrap_or("link-only")));
            } else {
                let relation = relation.ok_or("OFFICE_NATIVE_EMBED_INVALID: embedded worksheet object has no relationship")?;
                let relation_id = relation.id.as_str();
                let target = opc::resolve_target(&owner, &relation.target)?;
                let bytes = document_custom_xml::bytes(&mut archive, &names, &target, embedded_office_input::MAX_CHILD_BYTES)?
                    .ok_or("OFFICE_NATIVE_EMBED_INVALID: worksheet Office child is missing")?;
                match embedded_office_input::attachment(&bytes, target.rsplit('/').next().unwrap_or("attachment.bin"), &types.for_part(&target)?) {
                    Ok(input) => {
                        let projected = budget.project_attachment(
                            &input, &mut source, &mut warnings, &owner, relation_id,
                        )?;
                        if let Some(format) = input.office_format.filter(|_| projected && parse_child) {
                            match budget.parse_child(&input.bytes, format) {
                                Ok(envelope) => source["childEnvelope"] = envelope,
                                Err(error) => warnings.push(format!("OFFICE_NATIVE_EMBED_UNPROJECTED: {owner}/{relation_id}; {error}; complete source retained")),
                            }
                        }
                    }
                    Err(error) => {
                        let input = embedded_office_input::AttachmentInput { bytes, name: target.rsplit('/').next().unwrap_or("attachment.bin").into(),
                            mime_type: types.for_part(&target)?, office_format: None };
                        if budget.project_attachment(
                            &input, &mut source, &mut warnings, &owner, relation_id,
                        )? {
                            warnings.push(format!("OFFICE_NATIVE_ATTACHMENT_OPAQUE: {owner}/{relation_id}; {error}; raw file retained for download"));
                        }
                        source["extractionDiagnostic"] = json!(error);
                    }
                }
            }
            if existing.is_none() && picture.is_none() {
                let mut images = package.image_resources()?;
                if let Some((_, legacy_package)) = &legacy { images.extend(legacy_package.image_resources()?); }
                let dimension = |axis: &str| shape["geometry"][axis].as_f64().filter(|v| v.is_finite() && *v > 0.0);
                let width = dimension("width").unwrap_or(320.0);
                let height = dimension("height").unwrap_or(128.0);
                if let Some((mime, data)) = crate::ole_canvas_preview::select(images, &mut source, program, width, height, true) {
                    shape["shapeData"]["fill"] = json!({"kind":"picture","picture":{"mode":"stretch", "resource":{
                        "id":format!("ole-preview-{}-{native_id}",part.office_sheet_id),"name":program,
                        "mimeType":mime,"source":format!("data:{mime};base64,{data}"),
                        "width":shape["geometry"]["width"],"height":shape["geometry"]["height"],
                        "byteLength":opc::resource_byte_length(&data)?}}});
                }
            }
            shape["metadata"]["officeNativeEmbeddedSource"] = source;
            if let Some(position) = existing { workbook.sheets[index].shapes[position] = shape; }
            else { workbook.sheets[index].shapes.push(shape); }
        }
    }
    Ok(warnings)
}

#[cfg(test)]
mod tests {
    #[test]
    fn generated_ole_carrier_has_a_bound_sheet_and_single_anchor_dimensions() {
        let bytes = include_bytes!("../../../../tests/fixtures/office-ole-content.xlsx");
        let model = crate::parser::parse_office_bytes(bytes, "ole.xlsx").unwrap();
        let dto = serde_json::to_value(model).unwrap();
        let shape = &dto["payload"]["data"]["sheets"][0]["shapes"][0];
        assert_eq!(shape["sheetId"], "office-sheet-1");
        assert_eq!(shape["shapeData"]["version"], 1);
        assert_eq!(shape["shapeData"]["fill"]["picture"]["resource"]["mimeType"], "image/gif");
        assert_eq!(shape["placement"]["kind"], "position");
        assert!(shape["placement"].get("to").is_none());
        for axis in ["width", "height"] {
            assert!(shape["geometry"][axis].as_f64().unwrap() > 0.0);
            assert_eq!(shape["placement"][axis], shape["geometry"][axis]);
        }
    }
}
