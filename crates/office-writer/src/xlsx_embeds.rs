//! Related author data keeps sheet-tab sources and copies out of short formula carriers.

use office_io_common::office_embed::{EmbeddedAnchor, NAMESPACE};

use super::WorkbookInput;
use crate::ExportError;
use crate::embedded_office_package;
use crate::opc::Package;

pub(super) fn write(
    workbook: &WorkbookInput,
    names: &[String],
    package: &mut Package,
) -> Result<(), ExportError> {
    let mut anchors = Vec::new();
    for (index, sheet) in workbook.sheets.iter().enumerate() {
        let anchor = sheet
            .metadata
            .as_ref()
            .map(|metadata| EmbeddedAnchor::from_metadata(metadata, "officeEmbeddedSheetTab"))
            .transpose()
            .map_err(ExportError::invalid)?
            .flatten();
        let Some(anchor) = anchor else { continue };
        let marker = names
            .get(index)
            .ok_or_else(|| ExportError::invalid("Missing embedded worksheet name."))?;
        anchors.push(anchor.element(Some(marker)).map_err(ExportError::invalid)?);
        let Some(model) = anchor.snapshot_model() else {
            continue;
        };
        let (path, _) = embedded_office_package::write(package, "xl", index + 1, model)?;
        package.add_relationship(
            Some("xl/officeStudioEmbeds.xml"),
            &format!("rIdChild{}", index + 1),
            embedded_office_package::PACKAGE_RELATIONSHIP,
            &format!("/{path}"),
            false,
        )?;
    }
    if anchors.is_empty() {
        return Ok(());
    }
    let text = format!(
        "<ov:anchors xmlns:ov=\"{NAMESPACE}\">{}</ov:anchors>",
        anchors.concat()
    );
    if text.len() > office_io_common::office_embed::REGISTRY_BYTES {
        return Err(ExportError::invalid(
            "Embedded worksheet registry exceeds 64 MiB.",
        ));
    }
    package.add_xml(
        "xl/officeStudioEmbeds.xml",
        "application/vnd.office-studio.embed-anchors+xml",
        text,
    )?;
    package.add_relationship(
        Some("xl/workbook.xml"),
        "rIdEmbeddedSnapshots",
        "urn:office-studio:relationships:embed-anchors:1",
        "officeStudioEmbeds.xml",
        false,
    )
}
