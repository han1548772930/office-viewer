//! Inline cell pictures project through the real drawing owner. The body is retained once per cell.
use super::super::{cell_from_entry, WorkbookInput};
use crate::ExportError;
use office_io_common::{sheet_image as contract, sheet_shape as shapes};
use serde_json::{json, Value};
use std::collections::BTreeSet;

pub(super) fn prepare(workbook: &mut WorkbookInput) -> Result<Vec<contract::CellBodyProjection>, ExportError> {
    let mut bodies = Vec::new();
    for (sheet_index, sheet) in workbook.sheets.iter_mut().enumerate() {
        let mut pictures = Vec::new();
        let mut used_ids: BTreeSet<String> = sheet.images.iter().filter_map(|image| image["id"].as_str().map(str::to_owned)).collect();
        for (key, value) in &sheet.cells {
            let saved = value.get("metadata").and_then(|metadata| metadata.get("publicBody"));
            let drawing_count = saved.and_then(|body| body.get("drawings")).and_then(Value::as_object)
                .map(|drawings| drawings.values().filter(|drawing| drawing["drawingType"].as_u64() == Some(0)).count()).unwrap_or(0);
            if value.get("image").is_none_or(Value::is_null) && drawing_count == 0 { continue; }
            let cell = cell_from_entry(key, value).ok_or_else(|| ExportError::invalid("cell image has invalid cell coordinates"))?;
            if cell.formula.as_ref().is_some_and(|formula| !formula.is_empty()) { continue; }
            let projection = value["metadata"].get("officeSheetCellImageProjection")
                .filter(|projection| projection["version"].as_u64() == Some(1))
                .ok_or_else(|| ExportError::invalid("SHEET_CELL_IMAGE_LAYOUT_REQUIRED: prepare the detached cell image geometry before native export"))?;
            let entries = projection["pictures"].as_array().filter(|entries| !entries.is_empty())
                .ok_or_else(|| ExportError::invalid("cell image projection has no actual pictures"))?;
            let mut expected: BTreeSet<String> = saved.and_then(|body| body.get("drawings")).and_then(Value::as_object)
                .map(|drawings| drawings.iter().filter(|(_, drawing)| drawing["drawingType"].as_u64() == Some(0))
                    .map(|(id, _)| id.clone()).collect()).unwrap_or_default();
            if let Some(id) = value.get("image").and_then(|image| image.get("id")).and_then(Value::as_str) { expected.insert(id.into()); }
            if expected.len() != entries.len() || entries.len() > shapes::MAX_SHAPES { return Err(ExportError::invalid("cell image projection must cover every authored drawing exactly once")); }
            let mut projected = BTreeSet::new();
            let (row, col) = (cell.row.unwrap(), cell.col.unwrap());
            let mut author = value.clone();
            author["row"] = json!(row); author["col"] = json!(col);
            if let Some(metadata) = author.get_mut("metadata").and_then(Value::as_object_mut) { metadata.remove("officeSheetCellImageProjection"); }
            let native_value = if cell.rich_text.is_empty() { cell.value.unwrap_or(Value::Null) } else {
                json!(cell.rich_text.iter().filter_map(|run| run.get("text").and_then(Value::as_str)).collect::<String>())
            };
            bodies.push(contract::CellBodyProjection { office_sheet_id: (sheet_index + 1) as u32, row, col,
                native_value, native_formula: cell.formula, native_ids: Vec::new(), author });
            for (ordinal, entry) in entries.iter().enumerate() {
                let drawing_id = entry["drawingId"].as_str().filter(|id| !id.is_empty()).ok_or_else(|| ExportError::invalid("cell picture has no drawing identity"))?;
                if !expected.contains(drawing_id) || !projected.insert(drawing_id.to_owned()) { return Err(ExportError::invalid("cell image projection contains an unknown or repeated drawing")); }
                let drawing = saved.and_then(|body| body.get("drawings")).and_then(|drawings| drawings.get(drawing_id));
                let primary = value.get("image").filter(|image| image["id"].as_str() == Some(drawing_id));
                let resource = entry.get("resource").or_else(|| primary.and_then(|image| image.get("resource")))
                    .or_else(|| drawing.and_then(|drawing| drawing.get("officeSheetImageResource")))
                    .or_else(|| drawing.and_then(|drawing| drawing.get("officeSheetImage")).and_then(|image| image.get("resource")))
                    .ok_or_else(|| ExportError::invalid("cell picture has no prepared real media"))?;
                let geometry: shapes::Affine = serde_json::from_value(entry["geometry"].clone()).map_err(|error| ExportError::invalid(error.to_string()))?;
                geometry.validate().map_err(ExportError::invalid)?;
                let base_id = format!("cell-picture-{row}-{col}-{ordinal}");
                let mut native_author_id = base_id.clone(); let mut suffix = 0;
                while !used_ids.insert(native_author_id.clone()) { suffix += 1; native_author_id = format!("{base_id}-{suffix}"); }
                let mut image = json!({"id":native_author_id,"resource":resource,
                    "title":primary.and_then(|image| image.get("title")).or_else(|| drawing.and_then(|drawing| drawing.get("title"))).and_then(Value::as_str).unwrap_or(""),
                    "altText":primary.and_then(|image| image.get("altText")).or_else(|| drawing.and_then(|drawing| drawing.get("description"))).and_then(Value::as_str).unwrap_or(""),
                    "anchor":{"row":row,"column":col,"offsetX":0,"offsetY":0},"anchorType":"2",
                    "absolutePosition":{"left":geometry.matrix.e,"top":geometry.matrix.f},"size":{"width":geometry.width,"height":geometry.height},
                    "keepRatio":true,"opacity":entry["opacity"].as_f64().unwrap_or(1.0),"visible":entry["visible"].as_bool().unwrap_or(true),"drawingGeometry":geometry,
                    "metadata":{"officeCellBodyImage":{"row":row,"col":col,"drawingId":drawing_id,"ordinal":ordinal}}});
                if let Some(crop) = entry.get("crop") { image["crop"] = crop.clone(); }
                contract::validate(&image).map_err(ExportError::invalid)?;
                pictures.push(image);
            }
        }
        sheet.images.extend(pictures);
    }
    Ok(bodies)
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::{Cursor, Read};

    const PNG: &str = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=";

    fn input() -> Value {
        let resource = json!({"id":"shared-media","name":"actual.png","mimeType":"image/png","source":PNG,"width":1,"height":1});
        let geometry = |left| json!({"width":24,"height":16,"matrix":{"a":1,"b":0,"c":0,"d":1,"e":left,"f":20}});
        json!({"kind":"workbook","name":"Inline pictures","sheets":[{"id":"data","name":"Data","cells":{"0:0":{
            "id":"0:0","row":0,"col":0,"value":"ABCD","dataType":"text",
            "image":{"id":"first","resource":resource,"title":"First","altText":"First picture"},
            "metadata":{"publicBody":{"id":"body","body":{"dataStream":"A\u{0008}BC\u{0008}D\r\n",
                "customBlocks":[{"startIndex":1,"blockId":"first","blockType":0},{"startIndex":4,"blockId":"second","blockType":0}]},
                "drawings":{"first":{"drawingId":"first","drawingType":0,"officeSheetImageResource":resource},
                    "second":{"drawingId":"second","drawingType":0,"officeSheetImageResource":resource}},"drawingsOrder":["first","second"]},
                "officeSheetCellImageProjection":{"version":1,"pictures":[
                    {"drawingId":"first","resource":resource,"geometry":geometry(10),"visible":true,"opacity":0.25},
                    {"drawingId":"second","resource":resource,"geometry":geometry(50),"visible":false}]}}
        }}}]})
    }

    fn part(bytes: &[u8], path: &str) -> String {
        let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
        let mut text = String::new(); archive.by_name(path).unwrap().read_to_string(&mut text).unwrap(); text
    }

    #[test]
    fn native_picture_clicks_follow_utf16_blocks_and_original_targets() {
        let mut value = input();
        let cell = &mut value["sheets"][0]["cells"]["0:0"];
        cell["value"] = json!("😀BCD");
        let body = &mut cell["metadata"]["publicBody"]["body"];
        body["dataStream"] = json!("😀\u{0008}BC\u{0008}D\r\n");
        body["customBlocks"][0]["startIndex"] = json!(2);
        body["customBlocks"][1]["startIndex"] = json!(5);
        body["customRanges"] = json!([
            {"rangeType":0,"startIndex":0,"endIndex":5,"properties":{"url":"mailto:b@example.org"}},
            {"rangeType":0,"startIndex":2,"endIndex":2,"properties":{"url":"https://example.org/?a=1&b=2","_xlsxHyperlinkTooltip":"甲 & 乙"}},
            {"rangeType":0,"startIndex":3,"endIndex":4,"properties":{"url":"https://text.example.org"}}
        ]);
        let (bytes, _) = crate::export_xlsx_bytes(&value.to_string()).unwrap();
        let xml = part(&bytes, "xl/drawings/drawing1.xml");
        let rels = part(&bytes, "xl/drawings/_rels/drawing1.xml.rels");
        assert_eq!(xml.matches("<a:hlinkClick").count(), 2);
        assert!(xml.split("</xdr:pic>").next().unwrap().contains("tooltip=\"甲 &amp; 乙\""));
        assert!(rels.contains("https://example.org/?a=1&amp;b=2"));
        assert!(rels.contains("mailto:b@example.org"));
        assert!(!rels.contains("text.example.org"));
    }

    #[test]
    fn unsupported_picture_target_does_not_inherit_cell_link() {
        let mut value = input();
        let cell = &mut value["sheets"][0]["cells"]["0:0"];
        cell["hyperlink"] = json!("https://example.org");
        for url in ["javascript:noop", "#gid=data&range=A1", "https://user@example.org", "https://example.org/\n"] {
            cell["metadata"]["publicBody"]["body"]["customRanges"] = json!([
                {"rangeType":0,"startIndex":1,"endIndex":1,"properties":{"url":url}}]);
            let links = super::super::picture_links::picture_links(cell);
            assert!(!links.contains_key("first"));
            assert!(links.contains_key("second"));
        }
    }

    #[test]
    fn native_package_contains_two_real_pictures_media_and_one_complete_body_proof() {
        let (bytes, _) = crate::export_xlsx_bytes(&input().to_string()).unwrap();
        let drawing = part(&bytes, "xl/drawings/drawing1.xml");
        assert_eq!(drawing.matches("<xdr:pic>").count(), 2);
        assert!(drawing.contains("alphaModFix amt=\"25000\""));
        assert!(drawing.contains("hidden=\"1\""));
        let source = contract::Source::from_xml(&part(&bytes, contract::SOURCE_PART)).unwrap();
        assert_eq!(source.projections.len(), 2); assert_eq!(source.cell_bodies.len(), 1);
        assert_eq!(source.cell_bodies[0].native_ids.len(), 2);
        assert_eq!(source.cell_bodies[0].native_value, json!("ABCD"));
        assert_eq!(source.cell_bodies[0].author["metadata"]["publicBody"]["drawings"].as_object().unwrap().len(), 2);
        assert!(source.cell_bodies[0].author["metadata"].get("officeSheetCellImageProjection").is_none());
        let mut archive = zip::ZipArchive::new(Cursor::new(&bytes)).unwrap();
        let names: Vec<_> = archive
            .file_names()
            .map(|path| path.expect("valid native media path").into_owned())
            .filter(|path| path.starts_with("xl/media/"))
            .collect();
        assert!(!names.is_empty());
        for name in names { let mut media = Vec::new(); archive.by_name(&name).unwrap().read_to_end(&mut media).unwrap(); assert!(media.starts_with(b"\x89PNG\r\n\x1a\n")); }
    }

    #[test]
    fn native_cell_proof_uses_actual_written_rich_text_instead_of_a_stale_scalar() {
        let mut value = input();
        value["sheets"][0]["cells"]["0:0"]["value"] = json!("stale-scalar");
        value["sheets"][0]["cells"]["0:0"]["richText"] = json!([{"text":"A","font":{"bold":true}},{"text":"BCD","font":{"italic":true}}]);
        let (bytes, _) = crate::export_xlsx_bytes(&value.to_string()).unwrap();
        let source = contract::Source::from_xml(&part(&bytes, contract::SOURCE_PART)).unwrap();
        assert_eq!(source.cell_bodies[0].native_value, json!("ABCD"));
        assert_eq!(source.cell_bodies[0].author["value"], json!("stale-scalar"));
    }

    #[test]
    fn incomplete_unknown_or_repeated_picture_projections_reject_without_adding_images() {
        for variant in 0..3 {
            let mut value = input();
            let pictures = value["sheets"][0]["cells"]["0:0"]["metadata"]["officeSheetCellImageProjection"]["pictures"].as_array_mut().unwrap();
            if variant == 0 { pictures.pop(); }
            else { pictures[1]["drawingId"] = json!(if variant == 1 { "first" } else { "unknown" }); }
            let mut workbook: WorkbookInput = serde_json::from_value(value).unwrap();
            assert!(prepare(&mut workbook).is_err()); assert!(workbook.sheets[0].images.is_empty());
        }
    }

    #[test]
    fn generated_native_author_ids_remain_unique_when_a_floating_picture_uses_the_same_name() {
        let mut value = input();
        let mut existing = value["sheets"][0]["cells"]["0:0"]["image"].clone();
        existing["id"] = json!("cell-picture-0-0-0");
        value["sheets"][0]["images"] = json!([existing]);
        let mut workbook: WorkbookInput = serde_json::from_value(value).unwrap();
        prepare(&mut workbook).unwrap();
        let ids: BTreeSet<_> = workbook.sheets[0].images.iter().map(|image| image["id"].as_str().unwrap()).collect();
        assert_eq!(ids.len(), 3); assert!(ids.contains("cell-picture-0-0-0-1"));
    }
}
