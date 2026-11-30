//! The native Word bookmark follows the edited paragraph. The OPC part carries
//! its workbench identity without storing server tokens or executable URLs.

use serde_json::Value;

use office_io_common::office_embed::{
    BOOKMARK_PREFIX, DOCX_CONTENT_TYPE, DOCX_PART, DOCX_RELATIONSHIP, DOCX_TARGET, EmbeddedAnchor,
    NAMESPACE,
};

use super::WriteContext;
use crate::ExportError;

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
    context
        .embedding_anchors
        .push(anchor.element(Some(&marker)));
    Ok(Some(marker))
}

pub(super) fn write(context: &mut WriteContext) -> Result<(), ExportError> {
    if context.embedding_anchors.is_empty() {
        return Ok(());
    }
    let body = context.embedding_anchors.concat();
    if body.len() > 4 * 1024 * 1024 - 128 {
        return Err(ExportError::invalid(
            "DOCX embed anchor data exceeds 4 MiB.",
        ));
    }
    let part = format!("<ov:anchors xmlns:ov=\"{NAMESPACE}\">{body}</ov:anchors>");
    context
        .package
        .add_xml(DOCX_PART, DOCX_CONTENT_TYPE, part)?;
    context.relationship(DOCX_RELATIONSHIP, DOCX_TARGET, false)?;
    Ok(())
}
