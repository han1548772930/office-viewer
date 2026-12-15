//! Replace native Word OLE objects with the existing image/reference atom before
//! the single Duke parse. The actual native object and its OPC closure are owned
//! by that atom; Office children use the same recursively budgeted parser.

use std::collections::{BTreeMap, BTreeSet};
use std::io::{Cursor, Read, Write};

use office_io_common::conditional_format_xml::{self as xml, Element};
use office_io_common::document_custom_xml as opc;
use office_io_common::document_drawing_package as native;
use office_io_common::document_shape;
use office_io_common::office_ole::{self, Occurrence};
use serde_json::{Value, json};
use zip::write::FileOptions;
use zip::{ZipArchive, ZipWriter};

use crate::document_custom_xml::{self, ContentTypes, PackageNames};
use crate::embedded_office_input;

const OLE_NS: &str = "urn:schemas-microsoft-com:office:office";
const VML_NS: &str = "urn:schemas-microsoft-com:vml";
const STRICT_WORD_NS: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";
const INLINE_PREFIX: &str = "office_embed_inline_v1_";
const ATTACHMENT_LIMIT: &str = "OFFICE_NATIVE_EMBED_LIMIT: attachment files exceed 50 MiB";

#[derive(Default)]
pub(crate) struct Budget {
    depth: usize,
    objects: usize,
    bytes: usize,
    attachment_bytes: usize,
    native_bytes: usize,
    attachments: BTreeSet<String>,
}

impl Budget {
    /// Charge every retained occurrence, including previews and secondary drawings.
    /// Capture has already validated and encoded each part.
    pub(crate) fn record_native_package(
        &mut self,
        package: &native::Package,
    ) -> Result<(), String> {
        let mut total = self.native_bytes;
        for part in &package.parts {
            let data = &part.data_base64;
            let padding = usize::from(data.ends_with('=')) + usize::from(data.ends_with("=="));
            total = (data.len() / 4 * 3)
                .checked_sub(padding)
                .and_then(|size| total.checked_add(size))
                .filter(|size| *size <= native::MAX_TOTAL_BYTES)
                .ok_or("OFFICE_NATIVE_EMBED_LIMIT: native object parts exceed 64 MiB")?;
        }
        self.native_bytes = total;
        Ok(())
    }

    /// Keep the native relationship closure independent of the optional extracted file.
    pub(crate) fn project_attachment(
        &mut self,
        input: &embedded_office_input::AttachmentInput,
        source: &mut Value,
        warnings: &mut Vec<String>,
        owner: &str,
        relation_id: &str,
    ) -> Result<bool, String> {
        match embedded_office_input::attachment_metadata(input, self) {
            Ok(attachment) => {
                source["attachment"] = attachment;
                Ok(true)
            }
            Err(error) if error == ATTACHMENT_LIMIT => {
                source["nativePackageOnly"] = Value::Bool(true);
                warnings.push(format!(
                    "OFFICE_NATIVE_ATTACHMENT_RETAINED: {owner}/{relation_id} retained in the \
                     native package only, extracted files exceed 50 MiB"
                ));
                Ok(false)
            }
            Err(error) => Err(error),
        }
    }

    pub(crate) fn record_attachment(&mut self, hash: &str, size: usize) -> Result<(), String> {
        if !self.attachments.contains(hash) {
            self.attachment_bytes = self
                .attachment_bytes
                .checked_add(size)
                .filter(|bytes| *bytes <= 50 * 1024 * 1024)
                .ok_or(ATTACHMENT_LIMIT)?;
            // An embedded child can fail and fall back to its native package.
            // A rejected part must still be charged if it reappears later.
            self.attachments.insert(hash.into());
        }
        Ok(())
    }
    pub(crate) fn record_object(&mut self) -> Result<(), String> {
        self.objects = self
            .objects
            .checked_add(1)
            .filter(|count| *count <= 1024)
            .ok_or("OFFICE_NATIVE_EMBED_LIMIT: more than 1024 embedded objects")?;
        Ok(())
    }
    pub(crate) fn parse_child(&mut self, bytes: &[u8], format: &str) -> Result<Value, String> {
        if self.depth >= 4 {
            return Err("OFFICE_NATIVE_EMBED_LIMIT: nesting exceeds four Office children".into());
        }
        self.bytes = self
            .bytes
            .checked_add(bytes.len())
            .filter(|count| *count <= 64 * 1024 * 1024)
            .ok_or("OFFICE_NATIVE_EMBED_LIMIT: total child input exceeds 64 MiB")?;
        self.depth += 1;
        let result = crate::parser::parse_embedded_office(bytes, format, self);
        self.depth -= 1;
        result
            .and_then(|envelope| serde_json::to_value(envelope).map_err(|error| error.to_string()))
    }
}

#[cfg(test)]
mod budget_tests {
    use super::Budget;
    use crate::embedded_office_input::AttachmentInput;
    use serde_json::json;

    #[test]
    fn native_package_survives_rejected_attachment_projection() {
        let mut budget = Budget::default();
        budget
            .record_attachment("full", 50 * 1024 * 1024)
            .expect("exact quota");
        let input = AttachmentInput {
            bytes: vec![0],
            name: "data.bin".into(),
            mime_type: "application/octet-stream".into(),
            office_format: None,
        };
        let mut source = json!({"package":{"parts":[{"dataBase64":"AA=="}]}});
        let mut warnings = Vec::new();
        let projected = budget
            .project_attachment(
                &input,
                &mut source,
                &mut warnings,
                "word/document.xml",
                "rId5",
            )
            .expect("unprojected native package must not abort document import");
        assert!(
            !projected,
            "a rejected file cannot be parsed as an editable child"
        );
        assert_eq!(
            source["nativePackageOnly"], true,
            "preserve the native-only marker"
        );
        assert_eq!(
            source["package"]["parts"][0]["dataBase64"], "AA==",
            "retain raw bytes"
        );
        assert!(
            source.get("attachment").is_none(),
            "avoid dangling attachment metadata"
        );
        assert_eq!(warnings.len(), 1, "warn once for the rejected occurrence");
    }

    #[test]
    fn retry_of_an_oversize_child_cannot_bypass_the_shared_quota() {
        let mut budget = Budget::default();
        let limit = 50 * 1024 * 1024;
        budget.record_attachment("first", limit - 1).unwrap();
        budget.record_attachment("first", limit - 1).unwrap();
        assert!(budget.record_attachment("over", 2).is_err());
        assert!(budget.record_attachment("over", 2).is_err());
        budget.record_attachment("last", 1).unwrap();
        assert_eq!(budget.attachment_bytes, limit);
        assert_eq!(budget.attachments.len(), 2);
    }
}

#[derive(Default)]
pub(crate) struct Restoration {
    pub sanitized_package: Option<Vec<u8>>,
    pub markers: BTreeMap<String, Value>,
    pub warnings: Vec<String>,
}

fn word(node: &Element, name: &str) -> bool {
    node.name == name
        && matches!(
            node.namespace.as_str(),
            document_shape::WORD_NS | STRICT_WORD_NS
        )
}

/// Resolve dimensions and media together, using the same document order as
/// the writer. Nested shapes own their own image references.
fn preview_shape<'a>(root: &'a Element, id: Option<&str>) -> Option<&'a Element> {
    fn visit<'a>(
        node: &'a Element,
        id: Option<&str>,
        first: &mut Option<&'a Element>,
        count: &mut usize,
    ) -> Option<&'a Element> {
        if node.is(VML_NS, "shape") {
            first.get_or_insert(node);
            *count += 1;
            if id.is_none()
                || node.attribute_ns("", "id") == id
                || node.attribute_ns(OLE_NS, "spid") == id
            {
                return Some(node);
            }
        }
        node.children
            .iter()
            .find_map(|child| visit(child, id, first, count))
    }
    let mut first = None;
    let mut count = 0;
    visit(root, id, &mut first, &mut count).or_else(|| first.filter(|_| count == 1))
}

fn preview_reference(shape: &Element) -> Option<&str> {
    for node in &shape.children {
        if node.is(VML_NS, "shape") {
            continue;
        }
        if node.is(VML_NS, "imagedata") {
            if let Some(id) = node
                .attribute_ns(native::REL_NS, "id")
                .or_else(|| node.attribute_ns(native::STRICT_REL_NS, "id"))
                .or_else(|| node.attribute_ns(OLE_NS, "relid"))
            {
                return Some(id);
            }
        } else if let Some(id) = preview_reference(node) {
            return Some(id);
        }
    }
    None
}

#[cfg(test)]
mod preview_tests {
    use std::io::{Cursor, Read, Write};

    use zip::write::FileOptions;
    use zip::{ZipArchive, ZipWriter};

    use super::{OLE_NS, VML_NS, native, xml};

    #[test]
    fn image_and_size_share_the_same_vml_owner() {
        let rel = native::REL_NS;
        let strict = native::STRICT_REL_NS;
        let text = format!(
            r#"<object xmlns:o="{OLE_NS}" xmlns:v="{VML_NS}" xmlns:r="{rel}" xmlns:s="{strict}">
            <v:shape id="first" style="width:48pt">
                <v:shape id="child"><v:imagedata s:id="inner"/></v:shape>
                <v:imagedata o:relid="z"/>
            </v:shape>
            <v:shape id="second" o:spid="alias"><v:imagedata r:id="a"/></v:shape>
            <v:shape id="empty"><v:shape><v:imagedata r:id="other"/></v:shape></v:shape>
            </object>"#
        );
        let root = xml::parse(&text).expect("valid VML preview collection");
        let selected = |id| super::preview_shape(&root, id).and_then(super::preview_reference);
        assert_eq!(selected(None), Some("z"), "first shape wins over id order");
        assert_eq!(selected(Some("child")), Some("inner"), "strict child id");
        assert_eq!(selected(Some("alias")), Some("a"), "spid selects a sibling");
        assert_eq!(selected(Some("empty")), None, "children own their images");
        assert_eq!(
            selected(Some("missing")),
            None,
            "ambiguous source stays unbound"
        );
    }

    #[test]
    fn aliased_header_projects_once_and_keeps_its_own_image_and_zip_name() {
        let word = super::document_shape::WORD_NS;
        let rel = native::REL_NS;
        let links = "http://schemas.openxmlformats.org/package/2006/relationships";
        let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
        let mut write = |name: &str, bytes: &[u8]| {
            writer
                .start_file(name, FileOptions::<()>::default())
                .expect("start test part");
            writer.write_all(bytes).expect("write test part");
        };
        write(
            "[Content_Types].xml",
            br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
            <Default Extension="png" ContentType="image/png"/>
            </Types>"#,
        );
        write(
            "_rels/.rels",
            format!(
                r#"<Relationships xmlns="{links}">
                <Relationship Id="doc" Type="{rel}/officeDocument" Target="word/document.xml"/>
            </Relationships>"#
            )
            .as_bytes(),
        );
        write(
            "word/document.xml",
            format!(r#"<w:document xmlns:w="{word}"/>"#).as_bytes(),
        );
        write(
            "word/_rels/document.xml.rels",
            format!(
                r#"<Relationships xmlns="{links}">
                <Relationship Id="one" Type="{rel}/header" Target="HEADER%201.xml"/>
                <Relationship Id="two" Type="{rel}/header" Target="header%201.xml"/>
                <Relationship Id="three" Type="{rel}/header" Target="header%25201.xml"/>
            </Relationships>"#
            )
            .as_bytes(),
        );
        write(
            "word/Header%201.xml",
            format!(
                r#"<w:hdr xmlns:w="{word}" xmlns:o="{OLE_NS}" xmlns:v="{VML_NS}"
                xmlns:r="{rel}"><w:p><w:r><w:object>
                <v:shape style="width:48pt"><v:imagedata r:id="z"/></v:shape>
                <v:shape style="width:72pt"><v:imagedata r:id="a"/></v:shape>
                <o:OLEObject Type="Link" ProgID="Package"/>
                </w:object></w:r></w:p></w:hdr>"#
            )
            .as_bytes(),
        );
        write(
            "word/_rels/Header%201.xml.rels",
            format!(
                r#"<Relationships xmlns="{links}">
                <Relationship Id="a" Type="{rel}/image" Target="media/second.png"/>
                <Relationship Id="z" Type="{rel}/image" Target="media/first.png"/>
            </Relationships>"#
            )
            .as_bytes(),
        );
        write("word/media/first.png", &[1, 2]);
        write("word/media/second.png", &[3, 4]);
        let bytes = writer.finish().expect("close test package").into_inner();
        let output = super::prepare(&bytes, &mut super::Budget::default())
            .expect("header aliases refer to a single physical part");
        assert_eq!(output.markers.len(), 1, "one attachment in the header");
        let marker = output.markers.values().next().expect("one image marker");
        assert_eq!(marker["image"]["width"], 64.0, "source-order dimensions");
        assert_eq!(
            marker["image"]["src"], "data:image/png;base64,AQI=",
            "dimensions and source must come from the same VML shape"
        );
        let projected = output
            .sanitized_package
            .expect("replacement in the original ZIP");
        crate::document_shapes::prepare(&projected)
            .expect("subsequent drawing preparation must resolve the same header aliases");
        let mut archive = ZipArchive::new(Cursor::new(projected)).expect("read edited package");
        let mut header = String::new();
        archive
            .by_name("word/Header%201.xml")
            .expect("original case retained")
            .read_to_string(&mut header)
            .expect("read header");
        assert!(
            !header.contains("OLEObject"),
            "the actual story received the marker"
        );
    }
}

fn dimension(style: &str, key: &str, fallback: f64) -> f64 {
    let value = style
        .split(';')
        .filter_map(|entry| entry.split_once(':'))
        .find(|(name, _)| name.trim() == key)
        .map(|(_, value)| value.trim());
    value
        .and_then(|value| {
            let (number, scale) = if let Some(value) = value.strip_suffix("pt") {
                (value, 4.0 / 3.0)
            } else if let Some(value) = value.strip_suffix("in") {
                (value, 96.0)
            } else if let Some(value) = value.strip_suffix("cm") {
                (value, 96.0 / 2.54)
            } else if let Some(value) = value.strip_suffix("mm") {
                (value, 96.0 / 25.4)
            } else {
                (value.strip_suffix("px").unwrap_or(value), 1.0)
            };
            number
                .parse::<f64>()
                .ok()
                .map(|value| value * scale)
                .filter(|value| value.is_finite() && *value > 0.0 && *value <= 100_000.0)
        })
        .unwrap_or(fallback)
}

fn package(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    names: &PackageNames,
    types: &ContentTypes,
    owner: &str,
    object: &Element,
    relationships: &[opc::CustomXmlRelationship],
) -> Result<native::Package, String> {
    let links = relationships
        .iter()
        .cloned()
        .map(native::Relationship::from)
        .collect::<Vec<_>>();
    native::capture(owner, object, &links, |part| {
        let bytes = document_custom_xml::bytes(archive, names, part, native::MAX_PART_BYTES)?
            .ok_or("OFFICE_NATIVE_EMBED_INVALID: missing native relationship target")?;
        let links = document_custom_xml::related(archive, names, part)?
            .map(|(_, links)| links)
            .unwrap_or_default()
            .into_iter()
            .map(native::Relationship::from)
            .collect();
        Ok((types.for_part(part)?, bytes, links))
    })
}

struct Host<'a> {
    owner: &'a str,
    names: &'a PackageNames,
    types: &'a ContentTypes,
    links: &'a [opc::CustomXmlRelationship],
    registry: &'a BTreeMap<String, office_io_common::office_embed::EmbeddedAnchor>,
    occurrences: &'a BTreeMap<String, Occurrence>,
}

fn project(
    node: &mut Element,
    host: &Host<'_>,
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    budget: &mut Budget,
    output: &mut Restoration,
    bookmarks: &mut BTreeMap<String, String>,
) -> Result<bool, String> {
    if word(node, "bookmarkStart") {
        let id = node.attribute_ns(&node.namespace, "id");
        let name = node.attribute_ns(&node.namespace, "name");
        if let (Some(id), Some(name)) = (id, name) {
            bookmarks.insert(id.into(), name.into());
        }
    } else if word(node, "bookmarkEnd") {
        if let Some(id) = node.attribute_ns(&node.namespace, "id") {
            bookmarks.remove(id);
        }
    }
    if word(node, "object") {
        let objects = node
            .descendants("OLEObject")
            .into_iter()
            .filter(|element| element.is(OLE_NS, "OLEObject"))
            .collect::<Vec<_>>();
        if objects.len() != 1 {
            return Ok(false);
        }
        let ole = &objects[0];
        let relation_id = ole
            .attribute_ns(native::REL_NS, "id")
            .or_else(|| ole.attribute_ns(native::STRICT_REL_NS, "id"));
        let relation = match relation_id {
            Some(id) => Some(host.links.iter().find(|link| link.id == id).ok_or(
                "OFFICE_NATIVE_EMBED_INVALID: OLE relationship is missing from its owning story",
            )?),
            None if ole.attribute_ns("", "Type") == Some("Link") => None,
            None => {
                return Err(
                    "OFFICE_NATIVE_EMBED_INVALID: OLE object has no owning story relationship"
                        .into(),
                );
            }
        };
        if relation.is_some_and(|relation| {
            !opc::relationship_is(&relation.kind, "oleObject")
                && !opc::relationship_is(&relation.kind, "package")
        }) {
            return Err(
                "OFFICE_NATIVE_EMBED_INVALID: OLE object addresses a non-object relationship"
                    .into(),
            );
        }
        // Existing whole-block carriers already own their literal reference and
        // their registry. Only exact registered bookmarks select that path.
        if bookmarks.values().any(|name| {
            name.starts_with(office_io_common::office_embed::BOOKMARK_PREFIX)
                && host.registry.contains_key(name)
        }) {
            return Ok(false);
        }
        budget.record_object()?;
        let closure = package(
            archive, host.names, host.types, host.owner, node, host.links,
        )?;
        budget.record_native_package(&closure)?;
        let program = ole.attribute_ns("", "ProgID").unwrap_or("Office Object");
        let prior = bookmarks
            .values()
            .find(|name| name.starts_with(INLINE_PREFIX) && host.registry.contains_key(*name))
            .and_then(|name| host.registry.get(name))
            .map(serde_json::to_value)
            .transpose()
            .map_err(|error| error.to_string())?;
        let parse_child = prior.is_some();
        let occurrence = bookmarks
            .values()
            .find_map(|name| host.occurrences.get(name))
            .map(Occurrence::value)
            .transpose()?;
        let token = format!("native-embed-{}-{}", budget.depth, budget.objects);
        let id = format!(
            "office-native-embed-{}-{}",
            node.fingerprint(),
            budget.objects
        );
        let shape_id = ole.attribute_ns("", "ShapeID").filter(|id| !id.is_empty());
        let shape = preview_shape(node, shape_id);
        let style = shape
            .as_ref()
            .and_then(|shape| shape.attribute_ns("", "style"))
            .unwrap_or("");
        let width = dimension(style, "width", 320.0);
        let height = dimension(style, "height", 128.0);
        let mut source =
            json!({"version":1,"objectXml":node.render(),"package":closure,"program":program});
        let mut images = closure.image_resources()?;
        if shape.is_some() || shape_id.is_some() {
            let preview = shape.and_then(preview_reference);
            images.retain(|image| Some(image.id.as_str()) == preview);
        }
        let (mime, data) =
            crate::ole_canvas_preview::select(images, &mut source, program, width, height, false)
                .ok_or("OFFICE_NATIVE_EMBED_INVALID: missing document presentation")?;
        let preview = format!("data:{mime};base64,{data}");
        if let Some(prior) = prior {
            source["anchor"] = prior;
        }
        if relation.is_none_or(|relation| relation.external)
            || ole.attribute_ns("", "Type") == Some("Link")
        {
            let target = relation
                .map(|relation| relation.target.clone())
                .or_else(|| {
                    node.descendants("FieldCodes")
                        .into_iter()
                        .find(|node| node.is(OLE_NS, "FieldCodes"))
                        .map(|node| node.text)
                })
                .unwrap_or_default();
            source["linkedTarget"] = json!(target);
            output.warnings.push(format!(
                "OFFICE_NATIVE_EMBED_LINKED: {}/{} retained without network loading",
                host.owner,
                relation_id.unwrap_or("link-only")
            ));
        } else {
            let relation = relation
                .ok_or("OFFICE_NATIVE_EMBED_INVALID: embedded object has no relationship")?;
            let part = opc::resolve_target(host.owner, &relation.target)?;
            let bytes = document_custom_xml::bytes(
                archive,
                host.names,
                &part,
                embedded_office_input::MAX_CHILD_BYTES,
            )?
            .ok_or("OFFICE_NATIVE_EMBED_INVALID: missing embedded Office part")?;
            match embedded_office_input::attachment(
                &bytes,
                part.rsplit('/').next().unwrap_or("attachment.bin"),
                &host.types.for_part(&part)?,
            ) {
                Ok(input) => {
                    let projected = budget.project_attachment(
                        &input,
                        &mut source,
                        &mut output.warnings,
                        host.owner,
                        &relation.id,
                    )?;
                    if let Some(format) = input.office_format.filter(|_| parse_child && projected) {
                        match budget.parse_child(&input.bytes, format) {
                            Ok(envelope) => source["childEnvelope"] = envelope,
                            Err(error) => output.warnings.push(format!("OFFICE_NATIVE_EMBED_UNPROJECTED: {}/{}; {error}; complete native source retained", host.owner, relation.id)),
                        }
                    }
                }
                Err(error) => {
                    let input = embedded_office_input::AttachmentInput {
                        bytes,
                        name: part.rsplit('/').next().unwrap_or("attachment.bin").into(),
                        mime_type: host.types.for_part(&part)?,
                        office_format: None,
                    };
                    if budget.project_attachment(
                        &input,
                        &mut source,
                        &mut output.warnings,
                        host.owner,
                        &relation.id,
                    )? {
                        source["extractionDiagnostic"] = json!(error);
                        output.warnings.push(format!("OFFICE_NATIVE_ATTACHMENT_OPAQUE: {}/{}; {error}; raw file retained for download", host.owner, relation.id));
                    }
                }
            }
        }
        let mut metadata = json!({"officeNativeEmbeddedSource":source});
        if let Some(occurrence) = occurrence {
            metadata[office_ole::METADATA_KEY] = occurrence;
        }
        output.markers.insert(token.clone(), json!({"id":id,"placement":{"anchor":{"runId":format!("{id}-run")}},
            "image":{"src":preview,"alt":program,"width":width,"height":height},"metadata":metadata}));
        *node = crate::document_shapes::marker_atom(&token);
        return Ok(true);
    }
    let mut changed = false;
    // Content order matters when bookmarks surround an object in mixed XML.
    let indices = node
        .content
        .iter()
        .filter_map(|content| match content {
            xml::Content::Child(index) => Some(*index),
            _ => None,
        })
        .collect::<Vec<_>>();
    for index in indices {
        if let Some(child) = node.children.get_mut(index) {
            changed |= project(child, host, archive, budget, output, bookmarks)?;
        }
    }
    Ok(changed)
}

pub(crate) fn prepare(bytes: &[u8], budget: &mut Budget) -> Result<Restoration, String> {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).map_err(|error| error.to_string())?;
    let names = PackageNames::read(&mut archive)?;
    let main = document_custom_xml::main_part(&mut archive, &names)?;
    let types = ContentTypes::read(&mut archive, &names)?;
    let registry = crate::document_embeds::read_all(&mut archive)?;
    let mut parts = BTreeMap::from([(opc::part_name_key(&main)?, main.clone())]);
    let main_links = document_custom_xml::related(&mut archive, &names, &main)?
        .map(|(_, links)| links)
        .unwrap_or_default();
    for link in main_links.iter().filter(|link| {
        !link.external
            && ["header", "footer", "footnotes", "endnotes", "comments"]
                .iter()
                .any(|kind| opc::relationship_is(&link.kind, kind))
    }) {
        let part = opc::resolve_target(&main, &link.target)?;
        if names.index(&part)?.is_some() {
            parts.entry(opc::part_name_key(&part)?).or_insert(part);
        }
    }
    let stories = names.stories(parts.into_values())?;
    let mut output = Restoration::default();
    let mut replacements = BTreeMap::new();
    for (index, part) in stories {
        let Some(data) =
            document_custom_xml::bytes(&mut archive, &names, &part, native::MAX_PART_BYTES)?
        else {
            continue;
        };
        let (source, _, _) = opc::decode_xml_text(&data, native::MAX_PART_BYTES)?;
        if !source.contains("OLEObject") {
            continue;
        }
        let mut root = xml::parse(&source)?;
        let links = document_custom_xml::related(&mut archive, &names, &part)?
            .map(|(_, links)| links)
            .unwrap_or_default();
        let host = Host {
            owner: &part,
            names: &names,
            types: &types,
            links: &links,
            registry: &registry.anchors,
            occurrences: &registry.ole_occurrences,
        };
        if project(
            &mut root,
            &host,
            &mut archive,
            budget,
            &mut output,
            &mut BTreeMap::new(),
        )? {
            root.set_attr("xmlns:osDocShape", document_shape::SOURCE_NS);
            replacements.insert(index, root.render().into_bytes());
        }
    }
    if replacements.is_empty() {
        return Ok(output);
    }
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let options = FileOptions::<()>::default().compression_method(zip::CompressionMethod::Deflated);
    let mut total = 0usize;
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).map_err(|error| error.to_string())?;
        if entry.is_dir() {
            continue;
        }
        let name = entry
            .name()
            .map_err(|error| error.to_string())?
            .into_owned();
        let data = if let Some(data) = replacements.remove(&index) {
            data
        } else {
            if entry.size() > 256 * 1024 * 1024 {
                return Err(
                    "OFFICE_NATIVE_EMBED_LIMIT: source package part exceeds 256 MiB".into(),
                );
            }
            let mut data = Vec::new();
            (&mut entry)
                .take(256 * 1024 * 1024 + 1)
                .read_to_end(&mut data)
                .map_err(|error| error.to_string())?;
            data
        };
        total = total
            .checked_add(data.len())
            .filter(|total| *total <= 256 * 1024 * 1024)
            .ok_or("OFFICE_NATIVE_EMBED_LIMIT: sanitized package exceeds 256 MiB")?;
        writer
            .start_file(name, options)
            .map_err(|error| error.to_string())?;
        writer.write_all(&data).map_err(|error| error.to_string())?;
    }
    if !replacements.is_empty() {
        return Err(
            "OFFICE_NATIVE_EMBED_INVALID: replacement story has no unambiguous ZIP entry".into(),
        );
    }
    output.sanitized_package = Some(
        writer
            .finish()
            .map_err(|error| error.to_string())?
            .into_inner(),
    );
    Ok(output)
}
