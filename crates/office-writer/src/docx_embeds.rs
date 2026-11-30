//! The native Word bookmark follows the edited paragraph. The OPC part carries
//! its workbench identity without storing server tokens or executable URLs.

use serde_json::Value;

use office_io_common::office_embed::{
    BOOKMARK_PREFIX, DOCX_CONTENT_TYPE, DOCX_PART, DOCX_RELATIONSHIP, DOCX_TARGET, EmbeddedAnchor,
    NAMESPACE,
};

use super::WriteContext;
use crate::ExportError;
use crate::embedded_office_package;

pub(super) fn bookmark(
    context: &mut WriteContext,
    block: &Value,
) -> Result<Option<String>, ExportError> {
    let Some(anchor) = block
        .get("metadata")
        .map(|metadata| EmbeddedAnchor::from_metadata(metadata, "officeEmbeddedDocBlock"))
        .transpose()
        .map_err(ExportError::invalid)?
        .flatten()
    else {
        return Ok(None);
    };
    if context.embedding_anchors.len() >= 4096 {
        return Err(ExportError::invalid("Too many DOCX embed anchors."));
    }
    let marker = format!("{BOOKMARK_PREFIX}{}", context.sequences.next_bookmark);
    context.embedding_anchors.push(
        anchor
            .element(Some(&marker))
            .map_err(ExportError::invalid)?,
    );
    Ok(Some(marker))
}

pub(super) fn write(context: &mut WriteContext) -> Result<(), ExportError> {
    if context.embedding_anchors.is_empty() {
        return Ok(());
    }
    let body = context.embedding_anchors.concat();
    if body.len() > 16 * 1024 * 1024 - 128 {
        return Err(ExportError::invalid(
            "DOCX embed anchor data exceeds 16 MiB.",
        ));
    }
    let part = format!("<ov:anchors xmlns:ov=\"{NAMESPACE}\">{body}</ov:anchors>");
    context
        .package
        .add_xml(DOCX_PART, DOCX_CONTENT_TYPE, part)?;
    context.relationship(DOCX_RELATIONSHIP, DOCX_TARGET, false)?;
    Ok(())
}

pub(super) fn object(context: &mut WriteContext, block: &Value) -> Result<String, ExportError> {
    let anchor = block
        .get("metadata")
        .map(|metadata| EmbeddedAnchor::from_metadata(metadata, "officeEmbeddedDocBlock"))
        .transpose()
        .map_err(ExportError::invalid)?
        .flatten();
    let Some(model) = anchor.as_ref().and_then(EmbeddedAnchor::snapshot_model) else {
        return Ok(String::new());
    };
    let index = context.embedding_anchors.len();
    let (path, program) = embedded_office_package::write(context.package, "word", index, model)?;
    let relation = context.relationship(
        embedded_office_package::PACKAGE_RELATIONSHIP,
        &format!("/{}", path),
        false,
    )?;
    Ok(format!(
        "<w:r><w:object xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:v=\"urn:schemas-microsoft-com:vml\" w:dxaOrig=\"4800\" w:dyaOrig=\"1920\"><v:shape id=\"_OfficeEmbedded{index}\" type=\"#_x0000_t75\" style=\"width:240pt;height:96pt\"/><o:OLEObject Type=\"Embed\" ProgID=\"{program}\" ShapeID=\"_OfficeEmbedded{index}\" DrawAspect=\"Content\" ObjectID=\"_OfficeEmbed{index}\" r:id=\"{relation}\"/></w:object></w:r>"
    ))
}
