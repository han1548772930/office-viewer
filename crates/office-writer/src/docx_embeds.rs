//! The native Word bookmark follows the edited paragraph. The OPC part carries
//! its workbench identity without storing server tokens or executable URLs.

use office_io_common::conditional_format_xml::{self as xml, Element};
use office_io_common::document_drawing_package as native;
use office_io_common::document_shape;
use office_io_common::office_ole::{self, Occurrence};
use serde_json::Value;

use office_io_common::office_embed::{
    BOOKMARK_PREFIX, DOCX_CONTENT_TYPE, DOCX_PART, DOCX_RELATIONSHIP, DOCX_TARGET, EmbeddedAnchor,
    NAMESPACE,
};

use super::{WriteContext, shape_writer};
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
    if body.len() > office_io_common::office_embed::REGISTRY_BYTES - 128 {
        return Err(ExportError::invalid(
            "DOCX embed anchor data exceeds 64 MiB.",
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

const OLE_NS: &str = "urn:schemas-microsoft-com:office:office";
const VML_NS: &str = "urn:schemas-microsoft-com:vml";
const INLINE_PREFIX: &str = "office_embed_inline_v1_";

fn rewrite_object(
    node: &mut Element,
    identity: u32,
    relationship: Option<(&str, &str)>,
    size: Option<(f64, f64)>,
) {
    if node.is(OLE_NS, "OLEObject") {
        node.set_attr("ShapeID", format!("_OfficeNativeEmbedded{identity}"));
        node.set_attr("ObjectID", format!("_OfficeNativeObject{identity}"));
        if let Some((relation, program)) = relationship {
            let keys = node
                .attrs
                .keys()
                .filter(|key| {
                    key.rsplit(':').next() == Some("id")
                        && node
                            .attribute_namespaces
                            .get(*key)
                            .is_some_and(|namespace| {
                                namespace == native::REL_NS || namespace == native::STRICT_REL_NS
                            })
                })
                .cloned()
                .collect::<Vec<_>>();
            for key in keys {
                node.remove_attr(&key);
            }
            node.set_attr_ns(native::REL_NS, "r:id", relation);
            node.set_attr("Type", "Embed");
            node.set_attr("ProgID", program);
            node.remove_attr("LinkType");
        }
    } else if node.is(VML_NS, "shape") {
        node.set_attr("id", format!("_OfficeNativeEmbedded{identity}"));
        if let Some((width, height)) = size {
            let style = node.attribute_ns("", "style").unwrap_or_default();
            let mut fragments = style
                .split(';')
                .filter(|fragment| {
                    !fragment
                        .split_once(':')
                        .is_some_and(|(name, _)| matches!(name.trim(), "width" | "height"))
                })
                .filter(|fragment| !fragment.trim().is_empty())
                .map(str::to_owned)
                .collect::<Vec<_>>();
            fragments.push(format!("width:{}pt", width * 0.75));
            fragments.push(format!("height:{}pt", height * 0.75));
            node.set_attr("style", fragments.join(";"));
        }
    }
    for child in &mut node.children {
        rewrite_object(child, identity, relationship, size);
    }
}

/// Native OLE precedes image output: the atom's preview is never written in
/// place of its actual Office child, and adjacent text remains in the paragraph.
pub(super) fn inline(
    context: &mut WriteContext<'_>,
    run: &Value,
) -> Result<Option<String>, ExportError> {
    let empty = Value::Null;
    let metadata = run.get("metadata").unwrap_or(&empty);
    let Some(source) = metadata.get("officeNativeEmbeddedSource") else {
        return Ok(None);
    };
    if source.get("version").and_then(Value::as_u64) != Some(1)
        || run.get("text").and_then(Value::as_str) != Some("\u{fffc}")
    {
        return Err(ExportError::invalid(
            "Native embedded Office atom has an invalid source or text.",
        ));
    }
    let data = source
        .get("objectXml")
        .and_then(Value::as_str)
        .filter(|value| value.len() <= native::MAX_PART_BYTES)
        .ok_or_else(|| {
            ExportError::invalid("Native Office object XML is missing or exceeds its budget.")
        })?;
    let mut root = xml::parse(data).map_err(ExportError::invalid)?;
    if root.name != "object"
        || !matches!(
            root.namespace.as_str(),
            document_shape::WORD_NS | "http://purl.oclc.org/ooxml/wordprocessingml/main"
        )
        || root
            .descendants("OLEObject")
            .iter()
            .filter(|node| node.is(OLE_NS, "OLEObject"))
            .count()
            != 1
    {
        return Err(ExportError::invalid(
            "Native Office source must contain one actual Word OLE object.",
        ));
    }
    let mut package: native::Package =
        serde::Deserialize::deserialize(source.get("package").unwrap_or(&Value::Null))
            .map_err(|error| ExportError::invalid(error.to_string()))?;
    crate::embedded_ole_workbook::apply(source, &root, &mut package)?;
    shape_writer::bind_story_resources(context, &mut root, &package)?;
    let anchor = EmbeddedAnchor::from_metadata(metadata, "officeEmbeddedDocInline")
        .map_err(ExportError::invalid)?;
    let identity = context.sequences.next_bookmark;
    context.sequences.next_bookmark = identity
        .checked_add(1)
        .ok_or_else(|| ExportError::invalid("Native Office object identity overflow."))?;
    let replacement = if let Some(model) = anchor.as_ref().and_then(EmbeddedAnchor::snapshot_model)
    {
        let (path, program) = embedded_office_package::write(
            context.package,
            "word/nativeObjects",
            identity as usize,
            model,
        )?;
        let relation = context.relationship(
            embedded_office_package::PACKAGE_RELATIONSHIP,
            &format!("/{path}"),
            false,
        )?;
        Some((relation, program))
    } else {
        None
    };
    let image = metadata
        .get("imageAtom")
        .and_then(|value| value.get("image"));
    let size = image
        .and_then(|image| {
            Some((
                image.get("width")?.as_f64()?,
                image.get("height")?.as_f64()?,
            ))
        })
        .filter(|(width, height)| {
            width.is_finite() && height.is_finite() && *width > 0.0 && *height > 0.0
        });
    rewrite_object(
        &mut root,
        identity,
        replacement
            .as_ref()
            .map(|(relation, program)| (relation.as_str(), *program)),
        size,
    );
    root.set_attr("xmlns:r", native::REL_NS);
    let properties = context.run_properties(run)?.render(None);
    let mut fragment = format!("<w:r>{properties}{}</w:r>", root.render());
    if let Some(occurrence) = Occurrence::from_metadata(metadata).map_err(ExportError::invalid)? {
        if context.embedding_anchors.len() >= 4096 {
            return Err(ExportError::invalid(
                "Too many Office attachment occurrences.",
            ));
        }
        let occurrence_id = context.sequences.next_bookmark;
        context.sequences.next_bookmark = occurrence_id
            .checked_add(1)
            .ok_or_else(|| ExportError::invalid("Office attachment bookmark identity overflow."))?;
        let marker = format!("{}{occurrence_id}", office_ole::BOOKMARK_PREFIX);
        context
            .embedding_anchors
            .push(occurrence.element(&marker).map_err(ExportError::invalid)?);
        fragment = format!(
            "<w:bookmarkStart w:id=\"{occurrence_id}\" w:name=\"{marker}\"/>{fragment}<w:bookmarkEnd w:id=\"{occurrence_id}\"/>"
        );
    }
    if let Some(anchor) = anchor {
        if context.embedding_anchors.len() >= 4096 {
            return Err(ExportError::invalid(
                "Too many native Office embed anchors.",
            ));
        }
        let marker = format!("{INLINE_PREFIX}{identity}");
        context.embedding_anchors.push(
            anchor
                .element(Some(&marker))
                .map_err(ExportError::invalid)?,
        );
        return Ok(Some(format!(
            "<w:bookmarkStart w:id=\"{identity}\" w:name=\"{marker}\"/>{fragment}<w:bookmarkEnd w:id=\"{identity}\"/>"
        )));
    }
    Ok(Some(fragment))
}
