//! A body returns only while all real pictures and the native cell text still prove the projection.
use std::collections::{BTreeMap, BTreeSet};
use serde_json::{json, Value};
use office_io_common::sheet_image as images;
use crate::model::{CellPayload, WorkbookPayload};

fn same_value(left: &Value, right: &Value) -> bool {
    left == right || left.as_f64().zip(right.as_f64()).is_some_and(|(left, right)| left == right)
        || (left.is_null() && right.as_str() == Some("")) || (right.is_null() && left.as_str() == Some(""))
}
pub(super) fn restore(workbook: &mut WorkbookPayload, source: Option<&images::Source>, fresh: &BTreeSet<(u32, u32)>, sheet_indices: &BTreeMap<u32, usize>) -> Result<Vec<String>, String> {
    let Some(source) = source else { return Ok(Vec::new()); };
    let mut warnings = Vec::new();
    for body in &source.cell_bodies {
        let Some(index) = sheet_indices.get(&body.office_sheet_id) else { continue; };
        let Some(sheet) = workbook.sheets.get_mut(*index) else { continue; };
        let position = sheet.cells.iter().position(|cell| cell.row == body.row && cell.col as u32 == body.col);
        let actual = position.map(|position| &sheet.cells[position]);
        let value_matches = actual.map(|cell| same_value(&cell.value, &body.native_value)
            && cell.formula.as_deref().map(|formula| formula.trim_start_matches('=')) == body.native_formula.as_deref().map(|formula| formula.trim_start_matches('=')))
            .unwrap_or(body.native_value.is_null() || body.native_value.as_str() == Some(""));
        let all_pictures = body.native_ids.iter().all(|id| fresh.contains(&(body.office_sheet_id, *id)));
        let position = if let Some(position) = position { position } else {
            sheet.cells.push(CellPayload { row: body.row, col: body.col as u16, data_type: "blank".into(), value: Value::Null, ..Default::default() });
            sheet.cells.len() - 1
        };
        let cell = &mut sheet.cells[position];
        if all_pictures && value_matches {
            let mut metadata = body.author.get("metadata").cloned().unwrap_or_else(|| json!({}));
            if !metadata.is_object() { return Err(images::invalid("cell image body metadata is invalid")); }
            metadata["officeCellBodySource"] = json!({"version":1,"nativeIds":body.native_ids});
            cell.metadata = Some(metadata);
            cell.image = body.author.get("image").cloned().filter(|image| !image.is_null());
            sheet.images.retain(|image| {
                let owner = &image["metadata"]["officeCellBodyImage"];
                !(owner["row"].as_u64() == Some(body.row as u64) && owner["col"].as_u64() == Some(body.col as u64)
                    && image["metadata"]["officeNativeImageId"].as_u64().is_some_and(|id| body.native_ids.contains(&(id as u32))))
            });
        } else {
            let mut metadata = cell.metadata.take().unwrap_or_else(|| json!({}));
            if !metadata.is_object() { metadata = json!({}); }
            metadata["retainedCellImageBodies"] = json!([body.author]);
            cell.metadata = Some(metadata);
            warnings.push(format!("SHEET_CELL_IMAGE_NATIVE_EDITS: {} / {}:{}; current native text/pictures take precedence", sheet.name, body.row, body.col));
        }
    }
    Ok(warnings)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::model::{FontPayload, RichTextRunPayload, SheetPayload};

    fn fixture() -> (WorkbookPayload, images::Source, BTreeMap<u32, usize>) {
        let native_picture = |id, drawing_id| json!({"id":format!("native-{id}"),"metadata":{"officeNativeImageId":id,
            "officeCellBodyImage":{"row":0,"col":0,"drawingId":drawing_id}}});
        let cell = CellPayload { row:0,col:0,value:json!("ABCD"),data_type:"text".into(),
            rich_text:vec![RichTextRunPayload{text:"ABCD".into(),font:FontPayload{name:Some("Current Native".into()),size_pt:Some(18),
                bold:false,italic:true,underline:false,strikethrough:false,color:None,script:None},hyperlink:None,hyperlink_id:None,hyperlink_tooltip:None}],..Default::default() };
        let workbook = WorkbookPayload { sheets:vec![SheetPayload{name:"Data".into(),cells:vec![cell],
            images:vec![native_picture(1,"first"),native_picture(2,"second"),json!({"id":"unrelated-floating"})],..Default::default()}],..Default::default() };
        let source = images::Source { version:1,cell_bodies:vec![images::CellBodyProjection{office_sheet_id:1,row:0,col:0,
            native_value:json!("ABCD"),native_formula:None,native_ids:vec![1,2],author:json!({"row":0,"col":0,"value":"ABCD",
                "image":{"id":"first"},"metadata":{"publicBody":{"id":"body","drawings":{"first":{"drawingType":0},"second":{"drawingType":0}}},"vendorAuthor":7}})}],..Default::default() };
        (workbook,source,BTreeMap::from([(1,0)]))
    }

    #[test]
    fn complete_picture_proofs_restore_body_without_overwriting_current_native_rich_formatting() {
        let(mut workbook,source,indices)=fixture();let fresh=BTreeSet::from([(1,1),(1,2)]);
        let warnings=restore(&mut workbook,Some(&source),&fresh,&indices).unwrap();assert!(warnings.is_empty());
        let cell=&workbook.sheets[0].cells[0];assert_eq!(cell.image.as_ref().unwrap()["id"],json!("first"));
        assert_eq!(cell.rich_text[0].font.name.as_deref(),Some("Current Native"));assert!(cell.rich_text[0].font.italic);
        assert_eq!(cell.metadata.as_ref().unwrap()["officeCellBodySource"]["nativeIds"],json!([1,2]));
        assert_eq!(workbook.sheets[0].images.len(),1);assert_eq!(workbook.sheets[0].images[0]["id"],json!("unrelated-floating"));
    }

    #[test]
    fn external_text_or_picture_edits_keep_native_content_and_retain_the_old_author_as_evidence() {
        for variant in 0..3{
            let(mut workbook,source,indices)=fixture();let mut fresh=BTreeSet::from([(1,1),(1,2)]);
            if variant==0{workbook.sheets[0].cells[0].value=json!("External text");}
            else if variant==1{fresh.remove(&(1,2));}else{workbook.sheets[0].cells[0].formula=Some("SUM(A2:A3)".into());}
            let before=serde_json::to_value(&workbook.sheets[0].images).unwrap();
            let warnings=restore(&mut workbook,Some(&source),&fresh,&indices).unwrap();assert_eq!(warnings.len(),1);
            assert!(workbook.sheets[0].cells[0].image.is_none());assert_eq!(serde_json::to_value(&workbook.sheets[0].images).unwrap(),before);
            let metadata=workbook.sheets[0].cells[0].metadata.as_ref().unwrap();assert!(metadata.get("publicBody").is_none());
            assert_eq!(metadata["retainedCellImageBodies"][0]["metadata"]["vendorAuthor"],json!(7));
        }
    }

    #[test]
    fn a_blank_cell_with_proven_pictures_can_be_restored_without_inventing_text() {
        let(mut workbook,mut source,indices)=fixture();workbook.sheets[0].cells.clear();source.cell_bodies[0].native_value=Value::Null;
        let warnings=restore(&mut workbook,Some(&source),&BTreeSet::from([(1,1),(1,2)]),&indices).unwrap();assert!(warnings.is_empty());
        assert_eq!(workbook.sheets[0].cells.len(),1);assert_eq!(workbook.sheets[0].cells[0].value,Value::Null);
        assert!(workbook.sheets[0].cells[0].image.is_some());
    }
}
