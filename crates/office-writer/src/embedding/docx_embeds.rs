//! The native Word bookmark follows the edited paragraph. The OPC part carries
//! its workbench identity without storing server tokens or executable URLs.

use std::collections::BTreeMap;

use office_io_common::conditional_format_xml::{self as xml, Element};
use office_io_common::document_custom_xml as opc;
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

/// Match the parser's source-order selection. Word may identify a preview
/// by its Office spid while its VML id contains a human-readable name.
struct ObjectPreview {
    selected: Option<usize>,
    visited: usize,
}

impl ObjectPreview {
    fn resolve(root: &Element, ole: &Element) -> Self {
        let id = ole.attribute_ns("", "ShapeID").filter(|id| !id.is_empty());
        let mut preview = Self {
            selected: None,
            visited: 0,
        };
        preview.find_shape(root, id);
        if preview.selected.is_none() && preview.visited == 1 {
            preview.selected = Some(0);
        }
        preview.visited = 0;
        preview
    }

    fn find_shape(&mut self, node: &Element, id: Option<&str>) {
        if node.is(VML_NS, "shape") {
            if id.is_none()
                || node.attribute_ns("", "id") == id
                || node.attribute_ns(OLE_NS, "spid") == id
            {
                self.selected = Some(self.visited);
                return;
            }
            self.visited += 1;
        }
        for child in &node.children {
            self.find_shape(child, id);
            if self.selected.is_some() {
                return;
            }
        }
    }

    fn visit_shape(&mut self) -> bool {
        let active = self.selected == Some(self.visited);
        self.visited += 1;
        active
    }
}

fn rewrite_object(
    node: &mut Element,
    identity: u32,
    relationship: Option<(&str, &str)>,
    size: Option<(f64, f64)>,
    preview: &mut ObjectPreview,
) {
    if node.is(OLE_NS, "OLEObject") {
        if preview.selected.is_some() {
            node.set_attr("ShapeID", format!("_OfficeNativeEmbedded{identity}"));
        }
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
    } else if node.is(VML_NS, "shape") && preview.visit_shape() {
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
        rewrite_object(child, identity, relationship, size, preview);
    }
}

/// The native closure is the only copy of an unprojected attachment. Reject a
/// dangling reference before the destination story allocates new relationship IDs.
fn validate_retained_object(
    root: &Element,
    ole: &Element,
    package: &native::Package,
) -> Result<(), ExportError> {
    let kinds: BTreeMap<_, _> = package
        .relationships
        .iter()
        .map(|relation| (relation.id.as_str(), relation.kind.as_str()))
        .collect();
    if native::references(root)
        .iter()
        .any(|id| !kinds.contains_key(id.as_str()))
    {
        return Err(ExportError::invalid(
            "Retained Word object is missing a story relationship.",
        ));
    }
    for image in root
        .descendants("imagedata")
        .iter()
        .filter(|node| node.is(VML_NS, "imagedata"))
    {
        let ids = [
            image.attribute_ns(native::REL_NS, "id"),
            image.attribute_ns(native::STRICT_REL_NS, "id"),
            image.attribute_ns(OLE_NS, "relid"),
        ];
        if ids.into_iter().flatten().any(|id| {
            !kinds
                .get(id)
                .is_some_and(|kind| opc::relationship_is(kind, "image"))
        }) {
            return Err(ExportError::invalid(
                "Retained Word preview must reference an image.",
            ));
        }
    }
    let id = match (
        ole.attribute_ns(native::REL_NS, "id"),
        ole.attribute_ns(native::STRICT_REL_NS, "id"),
    ) {
        (None, None) if ole.attribute_ns("", "Type") == Some("Link") => return Ok(()),
        (Some(id), None) | (None, Some(id)) => id,
        _ => {
            return Err(ExportError::invalid(
                "Retained Word object has no unique relationship.",
            ));
        }
    };
    let matches = kinds.get(id).is_some_and(|kind| {
        opc::relationship_is(kind, "oleObject") || opc::relationship_is(kind, "package")
    });
    if !matches {
        return Err(ExportError::invalid(
            "Retained Word object must reference an Office package or OLE object.",
        ));
    }
    Ok(())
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
    let mut objects = root
        .descendants("OLEObject")
        .into_iter()
        .filter(|node| node.is(OLE_NS, "OLEObject"));
    let Some(ole) = objects.next() else {
        return Err(ExportError::invalid(
            "Native Office source is missing a Word OLE object.",
        ));
    };
    if root.name != "object"
        || !matches!(
            root.namespace.as_str(),
            document_shape::WORD_NS | "http://purl.oclc.org/ooxml/wordprocessingml/main"
        )
        || objects.next().is_some()
    {
        return Err(ExportError::invalid(
            "Native Office source must contain one actual Word OLE object.",
        ));
    }
    let mut package: native::Package =
        serde::Deserialize::deserialize(source.get("package").unwrap_or(&Value::Null))
            .map_err(|error| ExportError::invalid(error.to_string()))?;
    if source.get("nativePackageOnly").and_then(Value::as_bool) == Some(true) {
        validate_retained_object(&root, &ole, &package)?;
    }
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
    let mut preview = ObjectPreview::resolve(&root, &ole);
    rewrite_object(
        &mut root,
        identity,
        replacement
            .as_ref()
            .map(|(relation, program)| (relation.as_str(), *program)),
        size,
        &mut preview,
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

#[cfg(test)]
mod tests {
    use super::{OLE_NS, ObjectPreview, VML_NS, native, xml};

    #[test]
    fn retained_preview_relationship_must_not_point_to_the_payload() {
        let uri = native::STRICT_REL_NS;
        let source = format!(
            r#"<object xmlns:o="{OLE_NS}" xmlns:v="{VML_NS}" xmlns:r="{uri}">
            <v:shape><v:imagedata o:relid="icon"/></v:shape><o:OLEObject r:id="file"/>
            </object>"#
        );
        let root = xml::parse(&source).expect("valid retained object");
        let ole = root.descendants("OLEObject").remove(0);
        let relation = |id: &str, kind: &str| native::Relationship {
            id: id.into(),
            kind: format!("{uri}/{kind}"),
            target: id.into(),
            external: false,
        };
        let mut package = native::Package {
            version: 1,
            owner_part: "word/document.xml".into(),
            relationships: vec![relation("icon", "image"), relation("file", "package")],
            parts: Vec::new(),
        };
        super::validate_retained_object(&root, &ole, &package)
            .expect("Strict and VML references resolve");
        package.relationships[0] = relation("icon", "oleObject");
        assert!(
            super::validate_retained_object(&root, &ole, &package).is_err(),
            "a file cannot act as a VML image preview"
        );
    }

    #[test]
    fn vml_shape_alias_or_missing_id_selects_one_preview() {
        for (key, expected) in [
            ("slot", Some(1)),
            ("second", Some(1)),
            ("", Some(0)),
            ("missing", None),
        ] {
            let source = format!(
                r#"<object xmlns:o="{OLE_NS}" xmlns:v="{VML_NS}">
              <v:shape id="first" style="width:9pt"/>
              <v:group><v:shape id="second" o:spid="slot" style="width:10pt"/></v:group>
              <o:OLEObject ShapeID="{key}"/></object>"#
            );
            let mut root = xml::parse(&source).expect("valid Word object");
            let ole = root.descendants("OLEObject").remove(0);
            let mut preview = ObjectPreview::resolve(&root, &ole);
            assert_eq!(
                preview.selected, expected,
                "select a unique source-order preview"
            );
            super::rewrite_object(&mut root, 5, None, Some((40.0, 20.0)), &mut preview);
            let shapes = root.descendants("shape");
            let selected = shapes
                .iter()
                .position(|shape| shape.attribute_ns("", "id") == Some("_OfficeNativeEmbedded5"));
            assert_eq!(
                selected, expected,
                "the writer updates only the chosen preview"
            );
            for (index, shape) in shapes.iter().enumerate() {
                let style = shape.attribute_ns("", "style");
                assert_eq!(
                    style,
                    Some(if selected == Some(index) {
                        "width:30pt;height:15pt"
                    } else if index == 0 {
                        "width:9pt"
                    } else {
                        "width:10pt"
                    }),
                    "other shape sizes survive"
                );
            }
        }
    }
}
