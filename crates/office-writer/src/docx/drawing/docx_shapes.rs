//! Real WordprocessingShape/WordprocessingGroup objects at stable shape atoms.
use super::{WriteContext, get};
use crate::{ExportError, ExportWarning};
use office_io_common::conditional_format_xml::{self as xml, Element};
use office_io_common::{document_shape as contract, sheet_shape as shapes};
use serde_json::Value;
use std::collections::{BTreeMap, BTreeSet};
#[path = "docx_shape_groups.rs"]
mod groups;
#[path = "docx_drawing_package.rs"]
mod native_package;
pub(super) fn bind_story_resources(
    context: &mut WriteContext<'_>,
    root: &mut Element,
    source: &office_io_common::document_drawing_package::Package,
) -> Result<(), ExportError> {
    let native_id = context.shapes.next_id;
    context.shapes.next_id = native_id
        .checked_add(1)
        .ok_or_else(|| invalid("native story resource ID overflow"))?;
    native_package::bind(context, root, source, native_id)?;
    if root
        .descendants("docPr")
        .iter()
        .any(|node| node.is(contract::WP_NS, "docPr"))
    {
        native_package::identities(context, root, native_id, Some(&source.owner_part))?;
    }
    Ok(())
}
#[path = "docx_document_charts.rs"]
mod charts;
#[path = "docx_document_images.rs"]
mod images;
#[path = "docx_shape_native_merge.rs"]
mod native_merge;
#[path = "docx_shape_text.rs"]
mod text;
pub(super) fn image_run(
    context: &mut WriteContext<'_>,
    run: &Value,
) -> Result<Option<String>, ExportError> {
    images::run(context, run)
}
pub(super) fn image_block(
    context: &mut WriteContext<'_>,
    block: &Value,
) -> Result<Option<String>, ExportError> {
    images::block(context, block)
}
pub(super) fn chart_run(
    context: &mut WriteContext<'_>,
    run: &Value,
) -> Result<Option<String>, ExportError> {
    charts::run(context, run)
}
fn invalid(message: &str) -> ExportError {
    ExportError::invalid(format!("DOCUMENT_SHAPE_NATIVE_INVALID: {message}"))
}
pub(super) struct Plan {
    authors: BTreeMap<String, Value>,
    ids: BTreeMap<String, u32>,
    used: BTreeSet<String>,
    chart_authors: BTreeMap<String, Value>,
    chart_ids: BTreeMap<String, u32>,
    used_charts: BTreeSet<String>,
    source: contract::Source,
    groups: groups::Plan,
    next_id: u32,
    carrier_sources: BTreeMap<String, Value>,
}
impl Plan {
    pub(super) fn author(&self, id: &str) -> Option<&Value> {
        self.authors.get(id)
    }
    pub(super) fn chart_author(&self, id: &str) -> Option<&Value> {
        self.chart_authors.get(id)
    }
    pub(super) fn carrier_source(&self, id: &str) -> Option<&Value> {
        self.carrier_sources.get(id)
    }

    pub fn new(model: &Value) -> Result<Self, ExportError> {
        let mut plan = Self {
            authors: BTreeMap::new(),
            ids: BTreeMap::new(),
            used: BTreeSet::new(),
            chart_authors: BTreeMap::new(),
            chart_ids: BTreeMap::new(),
            used_charts: BTreeSet::new(),
            source: contract::Source {
                version: 1,
                drawing_state: model.get("drawingState").cloned(),
                ..Default::default()
            },
            groups: groups::Plan::default(),
            carrier_sources: BTreeMap::new(),
            next_id: 536_870_912,
        };
        let empty = Value::Array(Vec::new());
        let values = model
            .get("shapes")
            .unwrap_or(&empty)
            .as_array()
            .filter(|v| v.len() <= shapes::MAX_SHAPES)
            .ok_or_else(|| invalid("invalid shape collection"))?;
        let mut next = 536_870_912u32;
        let mut bytes = 0usize;
        fn allocate(
            shape: &shapes::Shape,
            next: &mut u32,
            ids: &mut BTreeMap<String, u32>,
        ) -> Result<(), ExportError> {
            shape.validate().map_err(ExportError::invalid)?;
            if shape.sheet_id.is_some() {
                return Err(invalid("Docs shape cannot own a worksheet"));
            }
            if ids.insert(shape.id.clone(), *next).is_some() {
                return Err(invalid("duplicate native shape/cache ID"));
            }
            *next = next
                .checked_add(1)
                .ok_or_else(|| invalid("native ID overflow"))?;
            for child in &shape.office_smart_art_shapes {
                allocate(child, next, ids)?;
            }
            Ok(())
        }
        for value in values {
            let shape: shapes::Shape =
                serde_json::from_value(value.clone()).map_err(|e| invalid(&e.to_string()))?;
            allocate(&shape, &mut next, &mut plan.ids)?;
            bytes = bytes.saturating_add(
                serde_json::to_vec(value)
                    .map_err(|e| invalid(&e.to_string()))?
                    .len(),
            );
            if bytes > shapes::MAX_BYTES {
                return Err(invalid("shape source exceeds 32 MiB"));
            }
            plan.authors.insert(shape.id.clone(), value.clone());
        }
        for legacy in model
            .get("metadata")
            .and_then(|metadata| metadata.get("nativeDocumentDrawings"))
            .and_then(Value::as_array)
            .into_iter()
            .flatten()
        {
            if !plan.authors.values().any(|author| {
                author
                    .get("metadata")
                    .and_then(|metadata| metadata.get("officeDocumentShapeSource"))
                    .is_some_and(|source| {
                        source.get("partName") == legacy.get("partName")
                            && source.get("nativeId") == legacy.get("nativeId")
                    })
            }) {
                return Err(invalid(
                    "legacy native drawing provenance has no actual paragraph reference; reopen the original Office package to bind its current native object",
                ));
            }
        }
        if let Some(charts) = model.get("charts") {
            let charts = charts
                .as_array()
                .filter(|charts| charts.len() <= shapes::MAX_SHAPES)
                .ok_or_else(|| invalid("invalid document chart collection"))?;
            for author in charts {
                let proxy = charts::proxy(author)?;
                proxy.geometry.validate().map_err(ExportError::invalid)?;
                if plan
                    .chart_authors
                    .insert(proxy.id.clone(), author.clone())
                    .is_some()
                {
                    return Err(invalid("duplicate document chart identity"));
                }
                plan.chart_ids.insert(proxy.id, next);
                next = next
                    .checked_add(1)
                    .ok_or_else(|| invalid("chart native ID overflow"))?;
            }
        }
        if let Some(sources) = model
            .get("metadata")
            .and_then(|metadata| metadata.get("documentDrawingCarrierSources"))
        {
            let sources = sources
                .as_object()
                .filter(|sources| sources.len() <= shapes::MAX_SHAPES)
                .ok_or_else(|| invalid("drawing carrier registry is invalid or exceeds budget"))?;
            let mut bytes = 0usize;
            for (id, source) in sources {
                let xml = source
                    .get("drawingXml")
                    .and_then(Value::as_str)
                    .ok_or_else(|| invalid("drawing carrier has no complete XML"))?;
                bytes = bytes
                    .checked_add(xml.len())
                    .filter(|bytes| *bytes <= shapes::MAX_BYTES)
                    .ok_or_else(|| invalid("drawing carrier registry exceeds byte budget"))?;
                if source.get("version").and_then(Value::as_u64) != Some(1)
                    || source.get("partName").and_then(Value::as_str).is_none()
                {
                    return Err(invalid(
                        "drawing carrier source version or owner is invalid",
                    ));
                }
                plan.carrier_sources.insert(id.clone(), source.clone());
            }
        }
        plan.groups = groups::Plan::new(model, &plan.authors, &plan.chart_authors, &mut next)?;
        plan.next_id = next;
        Ok(plan)
    }
}
fn replace_relationships(node: &mut Element, mapping: &BTreeMap<String, String>) {
    let names = node
        .attribute_namespaces
        .iter()
        .filter(|(name, ns)| {
            office_io_common::document_drawing_package::relationship_attribute(ns, name)
        })
        .map(|(name, _)| name.clone())
        .collect::<Vec<_>>();
    for name in names {
        if let Some(value) = node.attrs.get_mut(&name) {
            if let Some(id) = mapping.get(value) {
                *value = id.clone();
            }
        }
    }
    for child in &mut node.children {
        replace_relationships(child, mapping);
    }
}
fn word_text(body: &Element) -> String {
    let mut out = String::from("<wps:txbx><w:txbxContent>");
    for paragraph in body
        .children
        .iter()
        .filter(|n| shapes::native::main(n, "p"))
    {
        out.push_str("<w:p>");
        if let Some(props) = shapes::native::child(paragraph, "pPr") {
            let align = match props.attribute_ns("", "algn") {
                Some("ctr") => "center",
                Some("r") => "right",
                Some("just") => "both",
                Some("dist") => "distribute",
                _ => "left",
            };
            out.push_str(&format!("<w:pPr><w:jc w:val=\"{align}\"/></w:pPr>"));
        }
        for run in paragraph
            .children
            .iter()
            .filter(|n| shapes::native::main(n, "r"))
        {
            let hyperlink = shapes::native::child(run, "rPr")
                .and_then(|props| shapes::native::child(props, "hlinkClick"))
                .and_then(|link| link.attribute_ns(shapes::REL_NS, "id"));
            if let Some(id) = hyperlink {
                out.push_str(&format!(
                    "<w:hyperlink r:id=\"{}\" w:history=\"1\">",
                    xml::escape(id)
                ));
            }
            out.push_str("<w:r>");
            if let Some(props) = shapes::native::child(run, "rPr") {
                let mut effects = props
                    .children
                    .iter()
                    .find_map(contract::text_paint::word_fill);
                let solid = shapes::native::child(props, "solidFill")
                    .and_then(|fill| shapes::native::child(fill, "srgbClr"));
                if solid.is_some_and(|color| {
                    color.children.iter().all(|node| {
                        shapes::native::main(node, "alpha")
                            && node.attribute_ns("", "val") == Some("100000")
                    })
                }) {
                    effects = None;
                }
                let outline =
                    shapes::native::child(props, "ln").and_then(contract::text_paint::word_outline);
                if effects.is_some() || outline.is_some() {
                    out.push_str("<w:rPr xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"w14\">");
                } else {
                    out.push_str("<w:rPr>");
                }
                if let Some(font) = shapes::native::child(props, "latin")
                    .and_then(|n| n.attribute_ns("", "typeface"))
                {
                    let font = xml::escape(font);
                    out.push_str(&format!(
                        "<w:rFonts w:ascii=\"{font}\" w:hAnsi=\"{font}\" w:eastAsia=\"{font}\"/>"
                    ));
                }
                for key in ["b", "i"] {
                    if let Some(value) = props.attribute_ns("", key) {
                        out.push_str(&format!(
                            "<w:{key} w:val=\"{}\"/>",
                            if value == "1" || value == "true" {
                                "1"
                            } else {
                                "0"
                            }
                        ));
                    }
                }
                if let Some(value) = props.attribute_ns("", "strike") {
                    let flag = u8::from(value != "noStrike");
                    out.push_str(&format!("<w:strike w:val=\"{flag}\"/>"));
                }
                if let Some(rgb) = solid.and_then(|node| node.attribute_ns("", "val")) {
                    out.push_str(&format!("<w:color w:val=\"{}\"/>", xml::escape(rgb)));
                }
                if let Some(size) = props
                    .attribute_ns("", "sz")
                    .and_then(|s| s.parse::<f64>().ok())
                {
                    out.push_str(&format!(
                        "<w:sz w:val=\"{}\"/>",
                        (size / 50.0).round() as i64
                    ));
                }
                if let Some(value) = props.attribute_ns("", "u") {
                    let underlining = if value == "none" { "none" } else { "single" };
                    out.push_str(&format!("<w:u w:val=\"{underlining}\"/>"));
                }
                if let Some(outline) = outline {
                    out.push_str(&outline.render());
                }
                if let Some(effects) = effects {
                    out.push_str(&effects.render());
                }
                out.push_str("</w:rPr>");
            }
            if let Some(text) = shapes::native::child(run, "t") {
                for (index, line) in text.text.split('\n').enumerate() {
                    if index > 0 {
                        out.push_str("<w:br/>");
                    }
                    for (index, text) in line.split('\t').enumerate() {
                        if index > 0 {
                            out.push_str("<w:tab/>");
                        }
                        out.push_str(&format!(
                            "<w:t xml:space=\"preserve\">{}</w:t>",
                            xml::escape(text)
                        ));
                    }
                }
            }
            out.push_str("</w:r>");
            if hyperlink.is_some() {
                out.push_str("</w:hyperlink>");
            }
        }
        out.push_str("</w:p>");
    }
    out.push_str("</w:txbxContent></wps:txbx>");
    out
}
fn to_word(node: &Element) -> Result<String, ExportError> {
    to_word_object(node, false)
}
fn to_word_object(node: &Element, nested: bool) -> Result<String, ExportError> {
    if shapes::native::drawing(node, "grpSp") {
        let tag = if nested { "grpSp" } else { "wgp" };
        let mut out = format!("<wpg:{tag}>");
        if let Some(nv) = shapes::native::child(node, "nvGrpSpPr") {
            if nested {
                if let Some(props) = shapes::native::child(nv, "cNvPr") {
                    let mut props = props.clone();
                    props.namespace = contract::WPG_NS.into();
                    props.qualified_name = "wpg:cNvPr".into();
                    out.push_str(&props.render());
                }
            }
            let mut properties = shapes::native::child(nv, "cNvGrpSpPr")
                .cloned()
                .unwrap_or_else(|| Element::prefixed(contract::WPG_NS, "wpg", "cNvGrpSpPr"));
            properties.namespace = contract::WPG_NS.into();
            properties.qualified_name = "wpg:cNvGrpSpPr".into();
            out.push_str(&properties.render());
        }
        if let Some(props) = shapes::native::child(node, "grpSpPr") {
            let mut properties = props.clone();
            properties.namespace = contract::WPG_NS.into();
            properties.qualified_name = "wpg:grpSpPr".into();
            out.push_str(&properties.render());
        }
        for child in &node.children {
            if shapes::native::drawing(child, "sp")
                || shapes::native::drawing(child, "cxnSp")
                || shapes::native::drawing(child, "grpSp")
            {
                out.push_str(&to_word_object(child, true)?);
            } else if shapes::native::ink_content_part(child)
                || child.is(contract::WPS_NS, "wsp")
                || child.namespace == contract::WPG_NS
                    && ["grpSp", "graphicFrame"].contains(&child.name.as_str())
                || child.is(
                    "http://schemas.openxmlformats.org/drawingml/2006/picture",
                    "pic",
                )
            {
                out.push_str(&child.render());
            }
        }
        out.push_str(&format!("</wpg:{tag}>"));
        return Ok(out);
    }
    let connector = shapes::native::drawing(node, "cxnSp");
    let mut out = String::from("<wps:wsp>");
    if let Some(nv) = shapes::native::child(node, if connector { "nvCxnSpPr" } else { "nvSpPr" }) {
        if nested {
            if let Some(props) = shapes::native::child(nv, "cNvPr") {
                let mut props = props.clone();
                props.namespace = contract::WPS_NS.into();
                props.qualified_name = "wps:cNvPr".into();
                out.push_str(&props.render());
            }
        }
        let props = shapes::native::child(nv, if connector { "cNvCxnSpPr" } else { "cNvSpPr" });
        if let Some(props) = props {
            let mut props = props.clone();
            props.namespace = contract::WPS_NS.into();
            props.name = if connector { "cNvCnPr" } else { "cNvSpPr" }.into();
            props.qualified_name = format!("wps:{}", props.name);
            out.push_str(&props.render());
        }
    }
    if let Some(props) = shapes::native::child(node, "spPr") {
        let mut props = props.clone();
        props.namespace = contract::WPS_NS.into();
        props.qualified_name = "wps:spPr".into();
        out.push_str(&props.render());
    }
    if let Some(style) = shapes::native::child(node, "style") {
        let mut style = style.clone();
        style.namespace = contract::WPS_NS.into();
        style.qualified_name = "wps:style".into();
        out.push_str(&style.render());
    }
    let body = shapes::native::child(node, "txBody");
    if let Some(body) = body {
        out.push_str(&word_text(body));
    }
    if let Some(props) = body.and_then(|body| shapes::native::child(body, "bodyPr")) {
        let mut props = props.clone();
        props.namespace = contract::WPS_NS.into();
        props.qualified_name = "wps:bodyPr".into();
        if shapes::native::child(&props, "prstTxWarp")
            .is_some_and(|warp| warp.attribute_ns("", "prst") != Some("textNoShape"))
        {
            props.set_attr("fromWordArt", "1");
        }
        out.push_str(&props.render());
    } else {
        out.push_str("<wps:bodyPr/>");
    }
    out.push_str("</wps:wsp>");
    Ok(out)
}
fn position(value: &Value, vertical: bool, offset: f64) -> Result<String, ExportError> {
    if ["align", "posOffset", "percent"]
        .iter()
        .filter(|key| value.get(*key).is_some())
        .count()
        > 1
    {
        return Err(invalid("shape position has multiple competing values"));
    }
    let basis = value
        .get("relativeFrom")
        .and_then(Value::as_u64)
        .unwrap_or(if vertical { 1 } else { 0 }) as usize;
    let bases = if vertical {
        [
            "page",
            "paragraph",
            "line",
            "margin",
            "topMargin",
            "bottomMargin",
            "insideMargin",
            "outsideMargin",
        ]
    } else {
        [
            "page",
            "column",
            "character",
            "margin",
            "insideMargin",
            "outsideMargin",
            "leftMargin",
            "rightMargin",
        ]
    };
    let relative = bases
        .get(basis)
        .ok_or_else(|| invalid("invalid document shape position basis"))?;
    let tag = if vertical { "positionV" } else { "positionH" };
    let content = if let Some(align) = value.get("align").and_then(Value::as_u64) {
        let choices = if vertical {
            vec!["bottom", "center", "inside", "outside", "top"]
        } else {
            vec![
                "center", "inside", "left", "outside", "right", "center", "center",
            ]
        };
        let align = choices
            .get(align as usize)
            .ok_or_else(|| invalid("invalid document shape alignment"))?;
        format!("<wp:align>{align}</wp:align>")
    } else if value.get("percent").is_some() {
        let percent = shapes::number(value, "percent", 0.0).map_err(ExportError::invalid)?;
        if percent.abs() > 1000.0 {
            return Err(invalid("shape percentage exceeds positioning budget"));
        }
        let tag = if vertical {
            "pctPosVOffset"
        } else {
            "pctPosHOffset"
        };
        format!(
            "<wp14:{tag} xmlns:wp14=\"{}\">{}</wp14:{tag}>",
            contract::WP14_NS,
            (percent * 1000.0).round() as i64
        )
    } else {
        format!(
            "<wp:posOffset>{}</wp:posOffset>",
            shapes::emu(
                shapes::number(value, "posOffset", 0.0).map_err(ExportError::invalid)? + offset
            )
            .map_err(ExportError::invalid)?
        )
    };
    Ok(format!(
        "<wp:{tag} relativeFrom=\"{relative}\">{content}</wp:{tag}>"
    ))
}
fn replay(
    context: &mut WriteContext<'_>,
    author: &Value,
    id: &str,
    native_id: u32,
    record: bool,
) -> Result<Option<String>, ExportError> {
    let Some(source) = author
        .get("metadata")
        .and_then(|m| m.get("officeDocumentShapeSource"))
    else {
        return Ok(None);
    };
    if source.get("version").and_then(Value::as_u64) != Some(1) {
        return Err(invalid("invalid native Docs source version"));
    }
    let baseline = source
        .get("baseline")
        .ok_or_else(|| invalid("missing current native shape baseline"))?;
    if (source.get("inkMl").and_then(Value::as_bool) == Some(true)
        || baseline
            .get("shapeData")
            .and_then(|data| data.get("pathStrokes"))
            .is_some()
        || author
            .get("shapeData")
            .and_then(|data| data.get("pathStrokes"))
            .is_some())
        && baseline != &contract::semantic(author)
    {
        return Ok(None);
    }
    if author
        .get("shapeData")
        .and_then(|data| data.get("smartArt"))
        .is_some()
        && baseline != &contract::semantic(author)
    {
        return Ok(None);
    }
    let mut drawing = xml::parse(
        source
            .get("drawingXml")
            .and_then(Value::as_str)
            .ok_or_else(|| invalid("missing current native shape XML"))?,
    )
    .map_err(ExportError::invalid)?;
    if let Some(package) = source.get("package") {
        let package: office_io_common::document_drawing_package::Package =
            serde::Deserialize::deserialize(package)
                .map_err(|error| invalid(&error.to_string()))?;
        native_package::bind(context, &mut drawing, &package, native_id)?;
        if baseline != &contract::semantic(author)
            || source.get("flattenedGroup").and_then(Value::as_bool) == Some(true)
        {
            native_merge::merge(context, author, baseline, native_id, &mut drawing)?;
        }
        native_package::identities(
            context,
            &mut drawing,
            native_id,
            source.get("partName").and_then(Value::as_str),
        )?;
        update_identity(&mut drawing, author);
        let package = context
            .package
            .drawing_dependencies(&context.relationship_owner, &drawing)?;
        let resources = package.image_resources().map_err(ExportError::invalid)?;
        let fingerprint =
            shapes::fingerprint(&drawing, &resources).map_err(ExportError::invalid)?;
        if record {
            context
                .shapes
                .source
                .projections
                .push(contract::Projection {
                    part_name: context.relationship_owner.clone(),
                    native_id,
                    fingerprint,
                    resources,
                    author: author.clone(),
                    theme_fingerprint: None,
                    package_fingerprint: Some(package.fingerprint().map_err(ExportError::invalid)?),
                });
        }
        return Ok(Some(format!("<w:r>{}</w:r>", drawing.render())));
    }
    if baseline != &contract::semantic(author) {
        return Ok(None);
    }
    let mut resources: Vec<shapes::Resource> = serde_json::from_value(
        source
            .get("resources")
            .cloned()
            .ok_or_else(|| invalid("missing current shape resources"))?,
    )
    .map_err(|e| invalid(&e.to_string()))?;
    let mut mapping = BTreeMap::new();
    for (index, resource) in resources.iter_mut().enumerate() {
        let relation = if let Some(base64) = &resource.data_base64 {
            let mime = resource
                .mime_type
                .as_deref()
                .ok_or_else(|| invalid("missing current image MIME"))?;
            let extension = match mime {
                "image/png" => "png",
                "image/jpeg" => "jpg",
                "image/gif" => "gif",
                "image/bmp" => "bmp",
                "image/webp" => "webp",
                "image/x-emf" | "image/emf" => "emf",
                "image/x-wmf" | "image/wmf" => "wmf",
                "image/svg+xml" => "svg",
                _ => return Err(invalid("native resource needs a file type adapter")),
            };
            let file = format!("shape{native_id}Source{index}.{extension}");
            context.package.add_binary(
                &format!("word/media/{file}"),
                mime,
                office_io_common::document_custom_xml::decode_resource(base64)
                    .map_err(ExportError::invalid)?,
            )?;
            context.relationship(
                &format!("{}/image", shapes::REL_NS),
                &format!("/word/media/{file}"),
                false,
            )?
        } else {
            context.relationship(
                &format!("{}/{}", shapes::REL_NS, resource.kind),
                resource
                    .target
                    .as_deref()
                    .ok_or_else(|| invalid("missing native external target"))?,
                true,
            )?
        };
        mapping.insert(resource.id.clone(), relation.clone());
        resource.id = relation;
    }
    replace_relationships(&mut drawing, &mapping);
    native_package::identities(
        context,
        &mut drawing,
        native_id,
        source.get("partName").and_then(Value::as_str),
    )?;
    update_identity(&mut drawing, author);
    let fingerprint = shapes::fingerprint(&drawing, &resources).map_err(ExportError::invalid)?;
    if record {
        context
            .shapes
            .source
            .projections
            .push(contract::Projection {
                part_name: context.relationship_owner.clone(),
                native_id,
                fingerprint,
                resources,
                author: author.clone(),
                theme_fingerprint: None,
                package_fingerprint: None,
            });
    }
    context.warnings.push(ExportWarning::new(
        "DOCUMENT_SHAPE_NATIVE_SOURCE_REPLAY",
        format!("{id}: current untouched Word shape and its resources retained"),
    ));
    Ok(Some(format!("<w:r>{}</w:r>", drawing.render())))
}
pub(super) fn run(
    context: &mut WriteContext<'_>,
    run: &Value,
) -> Result<Option<String>, ExportError> {
    let atom = super::get(super::get(run, "metadata"), "shapeAtom");
    if atom.is_null() {
        return Ok(None);
    }
    let id = atom
        .get("shapeId")
        .and_then(Value::as_str)
        .ok_or_else(|| invalid("shape atom has no identity"))?;
    if atom.get("version").and_then(Value::as_u64) != Some(1)
        || super::get(run, "text").as_str() != Some("\u{fffc}")
        || atom.get("runId") != run.get("id")
    {
        return Err(invalid("invalid actual shape placeholder"));
    }
    let author = context
        .shapes
        .authors
        .get(id)
        .cloned()
        .ok_or_else(|| invalid("shape atom has no author owner"))?;
    if !context.shapes.used.insert(id.into()) {
        return Err(invalid("shape belongs to multiple real placeholders"));
    }
    if let Some(output) = groups::run(context, id)? {
        return Ok(Some(output));
    }
    let native_id = context.shapes.ids[id];
    let shape: shapes::Shape =
        serde_json::from_value(author.clone()).map_err(|e| invalid(&e.to_string()))?;
    if let Some(output) = replay(context, &author, id, native_id, true)? {
        return Ok(Some(output));
    }
    if let Some(diagram) = crate::smart_art_package::write(
        context.package,
        &context.relationship_owner,
        &shape,
        native_id,
    )? {
        let frame = shape
            .office_shape_transform
            .as_ref()
            .unwrap_or(&shape.geometry);
        let width = shapes::emu(frame.width * frame.matrix.a.hypot(frame.matrix.b))
            .map_err(ExportError::invalid)?
            .max(1)
            .to_string();
        let height = shapes::emu(frame.height * frame.matrix.c.hypot(frame.matrix.d))
            .map_err(ExportError::invalid)?
            .max(1)
            .to_string();
        let drawing = word_graphic(&shape, native_id, &width, &height, &diagram.graphic_data)?;
        let node = xml::parse(&drawing).map_err(ExportError::invalid)?;
        let package = context
            .package
            .drawing_dependencies(&context.relationship_owner, &node)?;
        let resources = package.image_resources().map_err(ExportError::invalid)?;
        let fingerprint = shapes::fingerprint(&node, &resources).map_err(ExportError::invalid)?;
        let mut author = author;
        for key in [
            "officeShapeGeometry",
            "officeShapeTransform",
            "officeShapeUnmapped",
            "officeSmartArtShapes",
        ] {
            author.as_object_mut().unwrap().remove(key);
        }
        context
            .shapes
            .source
            .projections
            .push(contract::Projection {
                part_name: context.relationship_owner.clone(),
                native_id,
                fingerprint,
                resources,
                author,
                theme_fingerprint: None,
                package_fingerprint: Some(package.fingerprint().map_err(ExportError::invalid)?),
            });
        for code in diagram.unmapped {
            context.warnings.push(ExportWarning::new(
                "DOCUMENT_SMART_ART_NATIVE_PROJECTION",
                format!("{id}: {code}"),
            ));
        }
        return Ok(Some(format!("<w:r>{drawing}</w:r>")));
    }
    let mut native = shapes::path_strokes::write(
        &shape,
        native_id,
        &context.shapes.ids,
        &mut context.shapes.next_id,
    )
    .map_err(ExportError::invalid)?;
    if shape
        .placement
        .as_ref()
        .and_then(|placement| placement.get("positionH"))
        .and_then(|position| position.get("align"))
        .and_then(Value::as_u64)
        .is_some_and(|align| align >= 5)
    {
        native
            .unmapped
            .push("DOCUMENT_SHAPE_NATIVE_HORIZONTAL_BOTH_DISTRIBUTE_CENTER".into());
    }
    let mut anchor = xml::parse(&native.anchor).map_err(ExportError::invalid)?;
    let mut mapping = BTreeMap::new();
    for (index, resource) in native.resources.iter_mut().enumerate() {
        let relationship = if let Some(base64) = &resource.data_base64 {
            let mime = resource
                .mime_type
                .as_deref()
                .ok_or_else(|| invalid("shape resource is missing a MIME type"))?;
            let extension = match mime {
                "image/png" => "png",
                "image/jpeg" => "jpg",
                "image/gif" => "gif",
                "image/bmp" => "bmp",
                "image/webp" => "webp",
                _ => return Err(invalid("shape image MIME requires a native adapter")),
            };
            let path = format!("word/media/shape{native_id}Image{index}.{extension}");
            let bytes = office_io_common::document_custom_xml::decode_resource(base64)
                .map_err(ExportError::invalid)?;
            context.package.add_binary(&path, mime, bytes)?;
            context.relationship(
                &format!("{}/image", shapes::REL_NS),
                &format!("/{path}"),
                false,
            )?
        } else {
            let target = resource
                .target
                .as_deref()
                .ok_or_else(|| invalid("shape external resource has no target"))?;
            context.relationship(
                &format!("{}/{}", shapes::REL_NS, resource.kind),
                target,
                true,
            )?
        };
        mapping.insert(resource.id.clone(), relationship.clone());
        resource.id = relationship;
    }
    replace_relationships(&mut anchor, &mapping);
    let drawing = word_drawing(&shape, native_id, &anchor)?;
    let mut node = xml::parse(&drawing).map_err(ExportError::invalid)?;
    text::apply(context, &mut node, &author)?;
    text::independent(context, &mut node, &author, native_id)?;
    let package = context
        .package
        .drawing_dependencies(&context.relationship_owner, &node)?;
    let resources = package.image_resources().map_err(ExportError::invalid)?;
    let fingerprint = shapes::fingerprint(&node, &resources).map_err(ExportError::invalid)?;
    let mut author = author;
    for key in [
        "officeShapeGeometry",
        "officeShapeTransform",
        "officeShapeUnmapped",
        "officeSmartArtShapes",
    ] {
        author.as_object_mut().unwrap().remove(key);
    }
    context
        .shapes
        .source
        .projections
        .push(contract::Projection {
            part_name: context.relationship_owner.clone(),
            native_id,
            fingerprint,
            resources,
            author,
            theme_fingerprint: None,
            package_fingerprint: Some(package.fingerprint().map_err(ExportError::invalid)?),
        });
    for code in native
        .unmapped
        .into_iter()
        .filter(|code| code != "SHEET_SHAPE_NATIVE_STRUCTURED_TEXT_PENDING")
    {
        context.warnings.push(ExportWarning::new(
            "DOCUMENT_SHAPE_NATIVE_PROJECTION",
            format!("{id}: {code}"),
        ));
    }
    Ok(Some(format!("<w:r>{}</w:r>", node.render())))
}
fn update_identity(drawing: &mut Element, author: &Value) {
    fn visit(node: &mut Element, author: &Value) -> bool {
        if node.is(contract::WP_NS, "docPr") {
            for (key, field) in [("name", "name"), ("descr", "description")] {
                if let Some(value) = author.get(field).and_then(Value::as_str) {
                    node.set_attr(key, value);
                }
            }
            if let Some(visible) = author.get("visible").and_then(Value::as_bool) {
                node.set_attr("hidden", if visible { "0" } else { "1" });
            }
            return true;
        }
        for child in &mut node.children {
            if visit(child, author) {
                return true;
            }
        }
        false
    }
    visit(drawing, author);
    if let Some(selectable) = author.get("selectable").and_then(Value::as_bool) {
        fn locks(node: &mut Element, selectable: bool) -> bool {
            if node.is(contract::WP_NS, "cNvGraphicFramePr") {
                if let Some(locks) = node
                    .children
                    .iter_mut()
                    .find(|node| shapes::native::main(node, "graphicFrameLocks"))
                {
                    locks.set_attr("noSelect", if selectable { "0" } else { "1" });
                } else {
                    let mut locks = Element::prefixed(shapes::MAIN_NS, "a", "graphicFrameLocks");
                    locks.set_attr("noSelect", if selectable { "0" } else { "1" });
                    node.push(locks);
                }
                return true;
            }
            for child in &mut node.children {
                if locks(child, selectable) {
                    return true;
                }
            }
            false
        }
        locks(drawing, selectable);
    }
}
fn word_drawing(
    shape: &shapes::Shape,
    native_id: u32,
    anchor: &Element,
) -> Result<String, ExportError> {
    let object = anchor
        .children
        .iter()
        .find(|n| {
            shapes::native::drawing(n, "sp")
                || shapes::native::drawing(n, "cxnSp")
                || shapes::native::drawing(n, "grpSp")
        })
        .ok_or_else(|| invalid("missing native shape body"))?;
    let object = to_word(object)?;
    let uri = if object.starts_with("<wpg:") {
        contract::WPG_NS
    } else {
        contract::WPS_NS
    };
    let extent = shapes::native::child(&anchor, "ext")
        .ok_or_else(|| invalid("missing native shape extent"))?;
    let width = extent.attribute_ns("", "cx").unwrap_or("1");
    let height = extent.attribute_ns("", "cy").unwrap_or("1");
    word_graphic(
        shape,
        native_id,
        width,
        height,
        &format!("<a:graphicData uri=\"{uri}\">{object}</a:graphicData>"),
    )
}
fn word_graphic(
    shape: &shapes::Shape,
    native_id: u32,
    width: &str,
    height: &str,
    graphic_data: &str,
) -> Result<String, ExportError> {
    let id = shape.id.as_str();
    let placement = shape
        .placement
        .as_ref()
        .ok_or_else(|| invalid("Docs shape has no paragraph placement"))?;
    let wrapping = shapes::string(placement, "wrappingStyle", "inline");
    let dimensions = format!(
        "<wp:extent cx=\"{width}\" cy=\"{height}\"/><wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/>"
    );
    let identity = format!(
        "<wp:docPr id=\"{native_id}\" name=\"{}\" descr=\"{}\" hidden=\"{}\"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect=\"0\" noSelect=\"{}\"/></wp:cNvGraphicFramePr><a:graphic>{graphic_data}</a:graphic>",
        xml::escape(shape.name.as_deref().unwrap_or(id)),
        xml::escape(shape.description.as_deref().unwrap_or("")),
        u8::from(shape.visible == Some(false)),
        u8::from(shape.selectable == Some(false))
    );
    let content = if wrapping == "inline" {
        format!(
            "<wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\">{dimensions}{identity}</wp:inline>"
        )
    } else {
        let side = shapes::string(&placement, "wrapSide", "both");
        let wrap = match wrapping {
            "wrapSquare" => format!(
                "<wp:wrapSquare wrapText=\"{}\"/>",
                if side == "both" { "bothSides" } else { side }
            ),
            "wrapTopAndBottom" => "<wp:wrapTopAndBottom/>".into(),
            "behindText" | "inFrontOfText" => "<wp:wrapNone/>".into(),
            _ => return Err(invalid("unknown document shape wrapping")),
        };
        let layer = placement
            .get("layer")
            .and_then(Value::as_i64)
            .unwrap_or(0)
            .clamp(0, 1_000_000);
        let mut distance = String::new();
        for (key, target) in [
            ("top", "distT"),
            ("bottom", "distB"),
            ("left", "distL"),
            ("right", "distR"),
        ] {
            distance.push_str(&format!(
                " {target}=\"{}\"",
                shapes::emu(
                    shapes::number(&placement["distances"], key, 0.0)
                        .map_err(ExportError::invalid)?
                )
                .map_err(ExportError::invalid)?
            ));
        }
        format!(
            "<wp:anchor simplePos=\"0\" relativeHeight=\"{layer}\" behindDoc=\"{}\" locked=\"{}\" layoutInCell=\"{}\" allowOverlap=\"{}\"{distance}><wp:simplePos x=\"0\" y=\"0\"/>{}{}{dimensions}{wrap}{identity}</wp:anchor>",
            u8::from(wrapping == "behindText"),
            u8::from(shapes::flag(&placement, "lockAnchor", false)),
            u8::from(shapes::flag(&placement, "layoutInCell", true)),
            u8::from(shapes::flag(&placement, "allowOverlap", true)),
            position(&placement["positionH"], false, 0.0)?,
            position(&placement["positionV"], true, 0.0)?
        )
    };
    let drawing = format!(
        "<w:drawing xmlns:w=\"{}\" xmlns:wp=\"{}\" xmlns:a=\"{}\" xmlns:r=\"{}\" xmlns:wps=\"{}\" xmlns:wpg=\"{}\">{content}</w:drawing>",
        contract::WORD_NS,
        contract::WP_NS,
        shapes::MAIN_NS,
        shapes::REL_NS,
        contract::WPS_NS,
        contract::WPG_NS
    );
    Ok(drawing)
}
pub(super) fn finish(context: &mut WriteContext<'_>) -> Result<(), ExportError> {
    groups::finish(context)?;
    if context.shapes.authors.len() != context.shapes.used.len() {
        return Err(invalid(
            "orphan shape authors have no emitted real placeholders",
        ));
    }
    if context.shapes.chart_authors.len() != context.shapes.used_charts.len() {
        return Err(invalid(
            "orphan chart authors have no emitted real placeholders",
        ));
    }
    if context.shapes.groups.skipped > 0 {
        context.warnings.push(ExportWarning::new("DOCUMENT_SHAPE_NATIVE_GROUP_HOST_PENDING",format!("{} drawing groups contain members with different positioning bases; their real individual drawings and complete author graph remain preserved",context.shapes.groups.skipped)));
    }
    if context.shapes.source.projections.is_empty() && context.shapes.source.groups.is_empty() {
        return Ok(());
    }
    let theme = context
        .source_styles
        .theme_xml()
        .map(xml::parse)
        .transpose()
        .map_err(ExportError::invalid)?
        .map(|node| node.fingerprint());
    for projection in &mut context.shapes.source.projections {
        projection.theme_fingerprint = theme.clone();
    }
    for group in &mut context.shapes.source.groups {
        group.theme_fingerprint = theme.clone();
    }
    context.package.add_xml(
        contract::SOURCE_PART,
        "application/xml",
        context
            .shapes
            .source
            .to_xml()
            .map_err(ExportError::invalid)?,
    )?;
    context.package.add_relationship(
        Some("word/document.xml"),
        "rIdDocumentShapes",
        office_io_common::document_custom_xml::CUSTOM_XML_RELATIONSHIP,
        &format!("../{}", contract::SOURCE_PART),
        false,
    )
}
