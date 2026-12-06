//! Save XML data sources as real OPC custom XML parts plus a small import registry.

use office_io_common::sheet_xml_data::{self, Import};
use serde_json::{Value, json};

use super::WorkbookInput;
use crate::ExportError;
use crate::opc::Package;
use crate::xml;

pub(super) fn write(
    workbook: &WorkbookInput,
    native_sheet_ids: &[u32],
    package: &mut Package,
) -> Result<(), ExportError> {
    let registry_path = "customXml/officeStudioXmlImports.xml";
    let mut entries = Vec::new();
    let mut total = 0usize;
    for (index, sheet) in workbook.sheets.iter().enumerate() {
        let Some(metadata) = &sheet.metadata else {
            continue;
        };
        let data = if let Some(imports) = metadata.get("xmlDataImports") {
            imports.clone()
        } else if let Some(import) = metadata.get("xmlDataImport") {
            json!([import])
        } else if let Some(source) = metadata.get("xmlDataSource") {
            let rows = metadata
                .pointer("/xmlDataExtent/rows")
                .and_then(Value::as_u64)
                .filter(|v| *v > 0)
                .ok_or_else(|| ExportError::invalid("Missing XML source rows"))?;
            let cols = metadata
                .pointer("/xmlDataExtent/columns")
                .and_then(Value::as_u64)
                .filter(|v| *v > 0)
                .ok_or_else(|| ExportError::invalid("Missing XML source columns"))?;
            json!([{"version":1,"range":{"startRow":0,"startCol":0,"endRow":rows-1,"endCol":cols-1},"source":source}])
        } else {
            continue;
        };
        let imports: Vec<Import> =
            serde_json::from_value(data).map_err(|e| ExportError::invalid(e.to_string()))?;
        if imports.len() > 4096 {
            return Err(ExportError::invalid("Too many XML data sources"));
        }
        for import in imports {
            import.validate().map_err(ExportError::invalid)?;
            let id = add_source(package, registry_path, entries.len(), &import.source, &mut total)?;
            let sheet_id = super::revisions::output_sheet_id(native_sheet_ids, index);
            entries.push(json!({"sheetId":sheet_id,"relationshipId":id,"range":import.range}));
        }
    }
    if let Some(source) = workbook.metadata.as_ref().and_then(|data| data.get("spreadsheetMlSource")) {
        let source = source.as_str().ok_or_else(|| ExportError::invalid("Invalid SpreadsheetML source"))?;
        sheet_xml_data::validate_spreadsheetml_source(source).map_err(ExportError::invalid)?;
        let id = add_source(package, registry_path, entries.len(), source, &mut total)?;
        entries.push(json!({"kind":"spreadsheetMl2003","relationshipId":id}));
    }
    if entries.is_empty() {
        return Ok(());
    }
    let data = serde_json::to_string(&entries).map_err(|e| ExportError::invalid(e.to_string()))?;
    if data.len() > sheet_xml_data::REGISTRY_LIMIT {
        return Err(ExportError::invalid("XML import registry exceeds 1 MiB"));
    }
    package.add_xml(
        registry_path,
        "application/xml",
        format!(
            "<ov:imports xmlns:ov=\"{}\" version=\"1\">{}</ov:imports>",
            sheet_xml_data::NAMESPACE,
            xml::escape(&data)
        ),
    )?;
    package.add_relationship(
        Some("xl/workbook.xml"),
        "rIdXmlDataImports",
        sheet_xml_data::SOURCE_RELATIONSHIP,
        "../customXml/officeStudioXmlImports.xml",
        false,
    )
}

fn add_source(
    package: &mut Package,
    registry: &str,
    index: usize,
    source: &str,
    total: &mut usize,
) -> Result<String, ExportError> {
    *total = total.saturating_add(source.len());
    if *total > sheet_xml_data::RETAINED_SOURCE_LIMIT {
        return Err(ExportError::invalid("XML source package exceeds 64 MiB"));
    }
    let id = format!("rIdSource{}", index + 1);
    let name = format!("officeStudioXmlSource{}.xml", index + 1);
    package.add_binary(
        &format!("customXml/{name}"),
        "application/xml",
        sheet_xml_data::source_bytes(source).map_err(ExportError::invalid)?,
    )?;
    package.add_relationship(Some(registry), &id, sheet_xml_data::SOURCE_RELATIONSHIP, &name, false)?;
    Ok(id)
}
