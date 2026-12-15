//! Native shape preparation before the one Duke parse. Actual WPS/WPG content
//! is verified first; its replacement is a real reference atom, not author text.
use crate::document_custom_xml::{self, ContentTypes, PackageNames};
use crate::document_math;
use crate::document_story_source::{self, SourceAddress};
use duke_pages::{BlockDetails, DocModel, DocumentBlock, StructuredDocument};
use office_io_common::conditional_format_xml::{self as xml, Element};
use office_io_common::{
    document_custom_xml as opc, document_drawing_package as native_package,
    document_shape as contract, sheet_shape as shapes,
};
use serde_json::{Value, json};
use std::collections::{BTreeMap, BTreeSet};
use std::io::{BufReader, Cursor, Read, Write};
use zip::write::FileOptions;
use zip::{ZipArchive, ZipWriter};
#[path = "../../drawing/chart/document_charts.rs"]
mod charts;
#[path = "document_shape_text.rs"]
mod text;
pub(crate) use text::restore_text_documents;
#[derive(Default)]
pub(crate) struct Restoration {
    pub sanitized_package: Option<Vec<u8>>,
    pub shapes: Vec<Value>,
    pub charts: Vec<Value>,
    pub drawing_state: Option<Value>,
    pub retained_native: Vec<Value>,
    pub warnings: Vec<String>,
    pub markers: BTreeMap<String, Value>,
    pub carrier_sources: BTreeMap<String, Value>,
    carrier_bytes: usize,
    equations: BTreeMap<String, Value>,
    equation_bytes: usize,
    fresh_count: usize,
    archived_image_count: usize,
    current_groups: Vec<Value>,
    current_roots: Vec<Value>,
}
fn word_namespace(namespace: &str) -> bool {
    matches!(
        namespace,
        contract::WORD_NS | "http://purl.oclc.org/ooxml/wordprocessingml/main"
    )
}
fn word(node: &Element, name: &str) -> bool {
    node.name == name && word_namespace(&node.namespace)
}
fn wp_namespace(namespace: &str) -> bool {
    matches!(
        namespace,
        contract::WP_NS | "http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing"
    )
}
fn is_word_drawing(node: &Element, name: &str) -> bool {
    node.name == name && wp_namespace(&node.namespace)
}
fn graphic_uri(value: &str, kind: &str) -> bool {
    value
        .strip_prefix("http://schemas.openxmlformats.org/drawingml/2006/")
        .or_else(|| value.strip_prefix("http://purl.oclc.org/ooxml/drawingml/"))
        .is_some_and(|suffix| suffix == kind)
}
fn invalid(message: &str) -> String {
    format!("DOCUMENT_SHAPE_NATIVE_INVALID: {message}")
}
struct DrawingArchive<'a> {
    zip: ZipArchive<Cursor<&'a [u8]>>,
    names: PackageNames,
    types: Option<ContentTypes>,
}

impl<'a> DrawingArchive<'a> {
    fn open(bytes: &'a [u8]) -> Result<Self, String> {
        let mut zip = ZipArchive::new(Cursor::new(bytes)).map_err(|e| invalid(&e.to_string()))?;
        let names = PackageNames::read(&mut zip)?;
        Ok(Self {
            zip,
            names,
            types: None,
        })
    }
}

fn read(archive: &mut DrawingArchive<'_>, path: &str, maximum: usize) -> Result<Vec<u8>, String> {
    document_custom_xml::bytes(&mut archive.zip, &archive.names, path, maximum)?
        .ok_or_else(|| invalid(&format!("missing native part {path}")))
}
fn text(archive: &mut DrawingArchive<'_>, path: &str) -> Result<String, String> {
    opc::decode_xml_text(&read(archive, path, 16 * 1024 * 1024)?, 16 * 1024 * 1024)
        .map(|value| value.0)
}
fn relations(
    archive: &mut DrawingArchive<'_>,
    part: &str,
) -> Result<Vec<opc::CustomXmlRelationship>, String> {
    let name = opc::relationship_part(part);
    if archive.names.index(&name)?.is_some() {
        opc::relationships(&text(archive, &name)?)
    } else {
        Ok(Vec::new())
    }
}
fn package(
    archive: &mut DrawingArchive<'_>,
    part: &str,
    drawing: &Element,
    relationships: &[opc::CustomXmlRelationship],
) -> Result<native_package::Package, String> {
    if archive.types.is_none() {
        archive.types = Some(ContentTypes::read(&mut archive.zip, &archive.names)?);
    }
    let relationships = relationships
        .iter()
        .cloned()
        .map(native_package::Relationship::from)
        .collect::<Vec<_>>();
    native_package::capture(part, drawing, &relationships, |path| {
        let mime = archive
            .types
            .as_ref()
            .ok_or_else(|| invalid("missing content type index"))?
            .for_part(path)?;
        let bytes = read(archive, path, native_package::MAX_PART_BYTES)?;
        let relationships = relations(archive, path)?
            .into_iter()
            .map(native_package::Relationship::from)
            .collect();
        Ok((mime, bytes, relationships))
    })
}
fn native_position(node: &Element, vertical: bool) -> Result<Value, String> {
    let values = if vertical {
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
    let basis = node
        .attribute_ns("", "relativeFrom")
        .and_then(|name| values.iter().position(|value| *value == name))
        .ok_or_else(|| invalid("unknown native shape positioning basis"))?;
    let mut value = json!({"relativeFrom":basis});
    if let Some(align) = node.children.iter().find(|n| n.name == "align") {
        let choices = if vertical {
            vec!["bottom", "center", "inside", "outside", "top"]
        } else {
            vec![
                "center",
                "inside",
                "left",
                "outside",
                "right",
                "both",
                "distribute",
            ]
        };
        let align = choices
            .iter()
            .position(|name| *name == align.text)
            .ok_or_else(|| invalid("unknown native shape alignment"))?;
        value["align"] = json!(align);
    } else if let Some(offset) = node.children.iter().find(|n| n.name == "posOffset") {
        let offset = offset
            .text
            .parse::<f64>()
            .ok()
            .filter(|value| value.is_finite() && value.abs() <= 9525.0 * 100000.0)
            .ok_or_else(|| invalid("invalid shape offset"))?;
        value["posOffset"] = json!(offset / 9525.0);
    } else if let Some(percent) = node.children.iter().find(|child| {
        child.is(
            contract::WP14_NS,
            if vertical {
                "pctPosVOffset"
            } else {
                "pctPosHOffset"
            },
        )
    }) {
        let (raw, scale) = percent
            .text
            .trim()
            .strip_suffix('%')
            .map(|raw| (raw, 1.0))
            .unwrap_or((percent.text.trim(), 1000.0));
        let percent = raw
            .parse::<f64>()
            .ok()
            .map(|value| value / scale)
            .filter(|value| value.is_finite() && value.abs() <= 1000.0)
            .ok_or_else(|| invalid("invalid native shape percentage"))?;
        value["percent"] = json!(percent);
    }
    Ok(value)
}
fn to_xdr_shape(node: &Element, identity: Option<&Element>) -> Result<Element, String> {
    let connector = node
        .children
        .iter()
        .any(|n| n.name == "cNvCnPr" || n.name == "cNvCxnSpPr");
    let mut shape = Element::prefixed(
        shapes::DRAWING_NS,
        "xdr",
        if connector { "cxnSp" } else { "sp" },
    );
    let mut nv = Element::prefixed(
        shapes::DRAWING_NS,
        "xdr",
        if connector { "nvCxnSpPr" } else { "nvSpPr" },
    );
    let mut props = node
        .children
        .iter()
        .find(|n| n.name == "cNvPr")
        .or(identity)
        .ok_or_else(|| invalid("native Word shape has no identity"))?
        .clone();
    props.name = "cNvPr".into();
    props.namespace = shapes::DRAWING_NS.into();
    props.qualified_name = "xdr:cNvPr".into();
    nv.push(props);
    if let Some(props) = node.children.iter().find(|n| {
        if connector {
            n.name == "cNvCnPr" || n.name == "cNvCxnSpPr"
        } else {
            n.name == "cNvSpPr"
        }
    }) {
        let mut props = props.clone();
        props.namespace = shapes::DRAWING_NS.into();
        props.name = if connector { "cNvCxnSpPr" } else { "cNvSpPr" }.into();
        props.qualified_name = format!("xdr:{}", props.name);
        nv.push(props);
    }
    shape.push(nv);
    let mut props = node
        .children
        .iter()
        .find(|n| n.name == "spPr")
        .ok_or_else(|| invalid("native WPS shape has no properties"))?
        .clone();
    props.namespace = shapes::DRAWING_NS.into();
    props.qualified_name = "xdr:spPr".into();
    shape.push(props);
    if let Some(style) = node.children.iter().find(|child| child.name == "style") {
        let mut style = style.clone();
        style.namespace = shapes::DRAWING_NS.into();
        style.qualified_name = "xdr:style".into();
        shape.push(style);
    }
    if let Some(body) = node
        .children
        .iter()
        .find(|n| n.name == "txbx")
        .and_then(|n| n.children.iter().find(|n| n.name == "txbxContent"))
    {
        let mut tx = Element::prefixed(shapes::DRAWING_NS, "xdr", "txBody");
        if let Some(props) = node.children.iter().find(|n| n.name == "bodyPr") {
            let mut props = props.clone();
            props.namespace = shapes::MAIN_NS.into();
            props.qualified_name = "a:bodyPr".into();
            tx.push(props);
        }
        for paragraph in body.children.iter().filter(|n| n.name == "p") {
            let mut p = Element::prefixed(shapes::MAIN_NS, "a", "p");
            if let Some(alignment) = paragraph
                .children
                .iter()
                .find(|node| word(node, "pPr"))
                .and_then(|props| props.children.iter().find(|node| word(node, "jc")))
                .and_then(|node| node.attribute_ns(&node.namespace, "val"))
            {
                let mut properties = Element::prefixed(shapes::MAIN_NS, "a", "pPr");
                properties.set_attr(
                    "algn",
                    match alignment {
                        "center" => "ctr",
                        "right" | "end" => "r",
                        "both" => "just",
                        "distribute" => "dist",
                        _ => "l",
                    },
                );
                p.push(properties);
            }
            fn word_runs<'a>(
                node: &'a Element,
                link: Option<&'a str>,
                output: &mut Vec<(&'a Element, Option<&'a str>)>,
            ) {
                if word(node, "r") {
                    output.push((node, link));
                    return;
                }
                let link = if word(node, "hyperlink") {
                    node.attribute_ns(shapes::REL_NS, "id")
                        .or_else(|| node.attribute_ns(native_package::STRICT_REL_NS, "id"))
                } else {
                    link
                };
                for child in &node.children {
                    word_runs(child, link, output);
                }
            }
            let mut runs = Vec::new();
            word_runs(paragraph, None, &mut runs);
            for (run, link) in runs {
                let mut r = Element::prefixed(shapes::MAIN_NS, "a", "r");
                let mut props = Element::prefixed(shapes::MAIN_NS, "a", "rPr");
                if let Some(style) = run.children.iter().find(|n| n.name == "rPr") {
                    if let Some(outline) = style
                        .children
                        .iter()
                        .find_map(contract::text_paint::drawing_outline)
                    {
                        props.push(outline);
                    }
                    for (key, target) in [("b", "b"), ("i", "i")] {
                        if let Some(flag) = style.children.iter().find(|n| n.name == key) {
                            props.set_attr(
                                target,
                                if flag
                                    .attribute_ns(&flag.namespace, "val")
                                    .is_some_and(|v| v == "0" || v == "false")
                                {
                                    "0"
                                } else {
                                    "1"
                                },
                            );
                        }
                    }
                    for (key, target, on, off) in [
                        ("u", "u", "sng", "none"),
                        ("strike", "strike", "sngStrike", "noStrike"),
                    ] {
                        if let Some(flag) = style.children.iter().find(|node| node.name == key) {
                            props.set_attr(
                                target,
                                if flag
                                    .attribute_ns(&flag.namespace, "val")
                                    .is_some_and(|value| {
                                        value == "0" || value == "false" || value == "none"
                                    })
                                {
                                    off
                                } else {
                                    on
                                },
                            );
                        }
                    }
                    if let Some(size) = style
                        .children
                        .iter()
                        .find(|n| n.name == "sz")
                        .and_then(|n| n.attribute_ns(&n.namespace, "val"))
                        .and_then(|s| s.parse::<f64>().ok())
                    {
                        props.set_attr("sz", (size * 50.0).round().to_string());
                    }
                    if let Some(font) = style
                        .children
                        .iter()
                        .find(|n| n.name == "rFonts")
                        .and_then(|n| n.attribute_ns(&n.namespace, "ascii"))
                    {
                        let mut latin = Element::prefixed(shapes::MAIN_NS, "a", "latin");
                        latin.set_attr("typeface", font);
                        props.push(latin);
                    }
                    if let Some(fill) = style
                        .children
                        .iter()
                        .find_map(contract::text_paint::drawing_fill)
                    {
                        props.push(fill);
                    } else if let Some(color) = style
                        .children
                        .iter()
                        .find(|n| word(n, "color"))
                        .and_then(|n| n.attribute_ns(&n.namespace, "val"))
                        .filter(|value| {
                            value.len() == 6 && value.bytes().all(|byte| byte.is_ascii_hexdigit())
                        })
                    {
                        let mut fill = Element::prefixed(shapes::MAIN_NS, "a", "solidFill");
                        let mut rgb = Element::prefixed(shapes::MAIN_NS, "a", "srgbClr");
                        rgb.set_attr("val", color);
                        fill.push(rgb);
                        props.push(fill);
                    }
                }
                if let Some(link) = link {
                    let mut hyperlink = Element::prefixed(shapes::MAIN_NS, "a", "hlinkClick");
                    hyperlink.set_attr_ns(shapes::REL_NS, "r:id", link);
                    props.push(hyperlink);
                }
                r.push(props);
                let mut content = String::new();
                for child in &run.children {
                    if word(child, "t") {
                        content.push_str(&child.text);
                    } else if word(child, "tab") {
                        content.push('\t');
                    } else if word(child, "br") || word(child, "cr") {
                        content.push('\n');
                    }
                }
                let mut t = Element::prefixed(shapes::MAIN_NS, "a", "t");
                t.set_text(content);
                r.push(t);
                p.push(r);
            }
            tx.push(p);
        }
        shape.push(tx);
    }
    Ok(shape)
}
fn to_xdr_group(node: &Element, identity: Option<&Element>) -> Result<Element, String> {
    let mut group = Element::prefixed(shapes::DRAWING_NS, "xdr", "grpSp");
    let mut nonvisual = Element::prefixed(shapes::DRAWING_NS, "xdr", "nvGrpSpPr");
    let props = node
        .children
        .iter()
        .find(|child| child.name == "cNvPr")
        .or(identity)
        .ok_or_else(|| invalid("Word group has no native identity"))?;
    let mut props = props.clone();
    props.name = "cNvPr".into();
    props.namespace = shapes::DRAWING_NS.into();
    props.qualified_name = "xdr:cNvPr".into();
    nonvisual.push(props);
    let mut properties = node
        .children
        .iter()
        .find(|child| child.is(contract::WPG_NS, "cNvGrpSpPr"))
        .cloned()
        .unwrap_or_else(|| Element::prefixed(shapes::DRAWING_NS, "xdr", "cNvGrpSpPr"));
    properties.namespace = shapes::DRAWING_NS.into();
    properties.qualified_name = "xdr:cNvGrpSpPr".into();
    nonvisual.push(properties);
    group.push(nonvisual);
    let mut properties = node
        .children
        .iter()
        .find(|child| child.name == "grpSpPr")
        .ok_or_else(|| invalid("Word group has no properties"))?
        .clone();
    properties.namespace = shapes::DRAWING_NS.into();
    properties.qualified_name = "xdr:grpSpPr".into();
    group.push(properties);
    for child in &node.children {
        if crate::office_ink::content_part(child) {
            group.push(node.detached_child(child));
        } else if child.is(contract::WPS_NS, "wsp") {
            group.push(to_xdr_shape(child, None)?);
        } else if child.namespace == contract::WPG_NS
            && ["wgp", "grpSp"].contains(&child.name.as_str())
        {
            group.push(to_xdr_group(child, None)?);
        } else if child.name == "pic" && graphic_uri(&child.namespace, "picture") {
            let mut child = node.detached_child(child);
            convert_word_picture(&mut child);
            group.push(child);
        } else if child.is(contract::WPG_NS, "graphicFrame") {
            let mut frame = Element::prefixed(shapes::DRAWING_NS, "xdr", "graphicFrame");
            let mut nv = Element::prefixed(shapes::DRAWING_NS, "xdr", "nvGraphicFramePr");
            for name in ["cNvPr", "cNvFrPr"] {
                if let Some(properties) = child.children.iter().find(|node| node.name == name) {
                    let mut properties = properties.clone();
                    properties.namespace = shapes::DRAWING_NS.into();
                    properties.name = if name == "cNvFrPr" {
                        "cNvGraphicFramePr"
                    } else {
                        name
                    }
                    .into();
                    properties.qualified_name = format!("xdr:{}", properties.name);
                    nv.push(properties);
                }
            }
            frame.push(nv);
            if let Some(transform) = child.children.iter().find(|node| node.name == "xfrm") {
                let mut transform = transform.clone();
                transform.namespace = shapes::DRAWING_NS.into();
                transform.qualified_name = "xdr:xfrm".into();
                frame.push(transform);
            }
            if let Some(graphic) = child
                .children
                .iter()
                .find(|node| shapes::native::main(node, "graphic"))
            {
                frame.push(graphic.clone());
            }
            group.push(frame);
        } else if !["cNvPr", "cNvGrpSpPr", "grpSpPr"].contains(&child.name.as_str()) {
            return Err(invalid(
                "Word group member requires another native drawing adapter",
            ));
        }
    }
    Ok(group)
}
fn current_placement(drawing: &Element, part: &str, id: u32) -> Result<Value, String> {
    let wp = drawing
        .children
        .iter()
        .find(|node| {
            wp_namespace(&node.namespace) && ["anchor", "inline"].contains(&node.name.as_str())
        })
        .ok_or_else(|| invalid("shape has no native placement"))?;
    let mut placement = json!({"anchor":{"paragraphId":"pending-native-paragraph","runId":format!("office-shape-run-{part}-{id}")},"wrappingStyle":"inline"});
    if wp.name == "anchor" {
        placement["wrappingStyle"] =
            json!(
                if wp.children.iter().any(|node| node.name == "wrapSquare") {
                    "wrapSquare"
                } else if wp
                    .children
                    .iter()
                    .any(|node| node.name == "wrapTopAndBottom")
                {
                    "wrapTopAndBottom"
                } else if wp
                    .attribute_ns("", "behindDoc")
                    .is_some_and(|value| value == "1" || value == "true")
                {
                    "behindText"
                } else {
                    "inFrontOfText"
                }
            );
        for (name, vertical) in [("positionH", false), ("positionV", true)] {
            if let Some(node) = wp.children.iter().find(|node| node.name == name) {
                placement[name] = native_position(node, vertical)?;
            }
        }
    }
    placement["distances"] = json!({});
    for (key, target) in [
        ("distT", "top"),
        ("distB", "bottom"),
        ("distL", "left"),
        ("distR", "right"),
    ] {
        placement["distances"][target] = json!(
            wp.attribute_ns("", key)
                .and_then(|value| value.parse::<f64>().ok())
                .unwrap_or(0.0)
                / 9525.0
        );
    }
    for (key, target, default) in [
        ("allowOverlap", "allowOverlap", true),
        ("layoutInCell", "layoutInCell", true),
        ("locked", "lockAnchor", false),
    ] {
        placement[target] = json!(
            wp.attribute_ns("", key)
                .map(|value| value == "1" || value == "true")
                .unwrap_or(default)
        );
    }
    if let Some(wrap) = wp.children.iter().find(|node| node.name == "wrapSquare") {
        placement["wrapSide"] = json!(match wrap.attribute_ns("", "wrapText") {
            Some("left") => "left",
            Some("right") => "right",
            Some("largest") => "largest",
            _ => "both",
        });
    }
    placement["layer"] = json!(
        wp.attribute_ns("", "relativeHeight")
            .and_then(|value| value.parse::<u32>().ok())
            .unwrap_or(0)
            .min(1_000_000)
    );
    Ok(placement)
}

fn document_picture(image: &Value, placement: &Value) -> Result<Value, String> {
    let frame = office_io_common::sheet_image::geometry(image)?;
    let (width, height) = (
        frame.width * frame.matrix.a.hypot(frame.matrix.b),
        frame.height * frame.matrix.c.hypot(frame.matrix.d),
    );
    let mut document = json!({"src":image["resource"]["source"],"alt":image["altText"],"width":width,"height":height,"drawingGeometry":frame,"angle":frame.matrix.b.atan2(frame.matrix.a).to_degrees().rem_euclid(360.0),"flipX":false,"flipY":frame.matrix.a*frame.matrix.d-frame.matrix.b*frame.matrix.c<0.0,"keepAspectRatio":image["keepRatio"],"wrappingStyle":placement["wrappingStyle"],"mimeType":image["resource"]["mimeType"],"resourceId":image["resource"]["id"],"byteLength":image["resource"]["byteLength"]});
    if document["byteLength"].as_u64() == Some(0) {
        document
            .as_object_mut()
            .expect("document picture object")
            .remove("byteLength");
    }
    for key in ["positionH", "positionV", "distances", "wrapSide", "layer"] {
        if let Some(value) = placement.get(key) {
            document[key] = value.clone();
        }
    }
    if let Some(crop) = image.get("crop") {
        let (left, right, top, bottom) = (
            crop["left"].as_f64().unwrap_or(0.0),
            crop["right"].as_f64().unwrap_or(0.0),
            crop["top"].as_f64().unwrap_or(0.0),
            crop["bottom"].as_f64().unwrap_or(0.0),
        );
        document["crop"] = json!({"left":left/(frame.width+left+right),"right":right/(frame.width+left+right),"top":top/(frame.height+top+bottom),"bottom":bottom/(frame.height+top+bottom)});
    }
    let id = &image["id"];
    let mut author = json!({"id":id,"image":document,"placement":placement,
        "metadata":{"officeDocumentImageGeometry":frame,"officeImportedImageId":id}});
    if let Some(source) = image
        .get("metadata")
        .and_then(|metadata| metadata.get("officeImageSource"))
    {
        author["metadata"]["officeDocumentImageSource"] =
            json!({"version":1,"sheetImageSource":source,"baseline":document});
    }
    Ok(author)
}

fn unmapped_word_text(drawing: &Element) -> Vec<String> {
    fn inspect(node: &Element, unmapped: &mut bool) {
        if contract::text_paint::drawing_fill(node).is_some()
            || contract::text_paint::drawing_outline(node).is_some()
        {
            return;
        }
        if !word_namespace(&node.namespace)
            || ![
                "txbxContent",
                "p",
                "r",
                "pPr",
                "rPr",
                "t",
                "tab",
                "br",
                "cr",
                "hyperlink",
                "b",
                "i",
                "u",
                "strike",
                "sz",
                "rFonts",
                "color",
                "jc",
            ]
            .contains(&node.name.as_str())
        {
            *unmapped = true;
        }
        if word(node, "u")
            && node
                .attribute_ns(&node.namespace, "val")
                .is_some_and(|value| !["single", "none", "0", "false"].contains(&value))
        {
            *unmapped = true;
        }
        if word(node, "hyperlink")
            && node
                .attribute_ns(shapes::REL_NS, "id")
                .or_else(|| node.attribute_ns(native_package::STRICT_REL_NS, "id"))
                .is_none()
        {
            *unmapped = true;
        }
        if word(node, "color")
            && node
                .attribute_ns(&node.namespace, "val")
                .is_none_or(|value| {
                    value.len() != 6 || !value.bytes().all(|byte| byte.is_ascii_hexdigit())
                })
        {
            *unmapped = true;
        }
        for child in &node.children {
            inspect(child, unmapped);
        }
    }
    let mut unmapped = false;
    for content in drawing.descendants("txbxContent") {
        inspect(&content, &mut unmapped);
    }
    if unmapped {
        vec!["DOCUMENT_SHAPE_NATIVE_STRUCTURED_TEXT_SOURCE".into()]
    } else {
        Vec::new()
    }
}
fn chart_frame(node: &Element) -> Result<shapes::Affine, String> {
    let transform = node
        .children
        .iter()
        .find(|node| node.name == "xfrm")
        .ok_or_else(|| invalid("chart frame has no transform"))?;
    let position = shapes::native::child(transform, "off")
        .ok_or_else(|| invalid("chart frame has no offset"))?;
    let extent = shapes::native::child(transform, "ext")
        .ok_or_else(|| invalid("chart frame has no extent"))?;
    let number = |node: &Element, key: &str, default: f64| {
        node.attribute_ns("", key)
            .map(|value| {
                value
                    .parse::<f64>()
                    .ok()
                    .filter(|value| value.is_finite() && value.abs() <= 1e16)
                    .ok_or_else(|| invalid("invalid chart transform coordinate"))
            })
            .transpose()
            .map(|value| value.unwrap_or(default))
    };
    let (width, height) = (
        number(extent, "cx", 0.0)? / 9525.0,
        number(extent, "cy", 0.0)? / 9525.0,
    );
    let (x, y) = (
        number(position, "x", 0.0)? / 9525.0,
        number(position, "y", 0.0)? / 9525.0,
    );
    let (sin, cos) = (number(transform, "rot", 0.0)? / 60000.0)
        .to_radians()
        .sin_cos();
    let sx = if transform
        .attribute_ns("", "flipH")
        .is_some_and(|value| value == "1" || value == "true")
    {
        -1.0
    } else {
        1.0
    };
    let sy = if transform
        .attribute_ns("", "flipV")
        .is_some_and(|value| value == "1" || value == "true")
    {
        -1.0
    } else {
        1.0
    };
    let (a, b, c, d) = (cos * sx, sin * sx, -sin * sy, cos * sy);
    let frame = shapes::Affine {
        width,
        height,
        matrix: shapes::Matrix {
            a,
            b,
            c,
            d,
            e: x + width / 2.0 - a * width / 2.0 - c * height / 2.0,
            f: y + height / 2.0 - b * width / 2.0 - d * height / 2.0,
        },
    };
    frame.validate()?;
    Ok(frame)
}
fn current_group(
    drawing: &Element,
    part: &str,
    id: u32,
    resources: Vec<shapes::Resource>,
    previous: Option<&contract::GroupProjection>,
    archive: &mut DrawingArchive<'_>,
    theme_xml: Option<&String>,
    relationships: &[opc::CustomXmlRelationship],
) -> Result<shapes::native_groups::GroupRead, String> {
    let source = drawing
        .descendants("wgp")
        .into_iter()
        .find(|node| node.namespace == contract::WPG_NS)
        .ok_or_else(|| invalid("Word group has no real root"))?;
    let identity = drawing
        .descendants("docPr")
        .into_iter()
        .find(|node| wp_namespace(&node.namespace))
        .ok_or_else(|| invalid("Word group has no drawing identity"))?;
    let mut anchor = Element::prefixed(shapes::DRAWING_NS, "xdr", "absoluteAnchor");
    anchor.push(to_xdr_group(&source, Some(&identity))?);
    let mut ids = previous
        .map(|group| {
            group
                .child_ids
                .iter()
                .chain(group.image_ids.iter())
                .chain(group.chart_ids.iter())
                .map(|(id, native_id)| (native_id.to_string(), id.clone()))
                .collect::<BTreeMap<_, _>>()
        })
        .unwrap_or_default();
    for native_id in shapes::native::anchor_ids(&anchor)? {
        ids.entry(native_id.to_string())
            .or_insert_with(|| format!("office-shape-{part}-{native_id}"));
    }
    let mut embedded = crate::office_ink::read_group_members(&source, &ids, |member| {
        package(archive, part, member, relationships)
    })?;
    for frame in source
        .descendants("graphicFrame")
        .into_iter()
        .filter(|frame| frame.is(contract::WPG_NS, "graphicFrame"))
    {
        let native_id = frame
            .children
            .iter()
            .find(|node| node.name == "cNvPr")
            .and_then(|node| node.attribute_ns("", "id"))
            .and_then(|id| id.parse::<u32>().ok())
            .ok_or_else(|| invalid("Word graphic frame has no actual identity"))?;
        let data = frame
            .children
            .iter()
            .find(|node| shapes::native::main(node, "graphic"))
            .and_then(|graphic| {
                graphic
                    .children
                    .iter()
                    .find(|node| shapes::native::main(node, "graphicData"))
            })
            .ok_or_else(|| invalid("Word graphic frame has no data"))?;
        if data
            .attribute_ns("", "uri")
            .is_some_and(|uri| graphic_uri(uri, "diagram"))
        {
            let transformed = anchor
                .descendants("graphicFrame")
                .into_iter()
                .find(|frame| {
                    frame
                        .descendants("cNvPr")
                        .first()
                        .and_then(|node| node.attribute_ns("", "id"))
                        == Some(native_id.to_string().as_str())
                })
                .ok_or_else(|| invalid("Word diagram frame conversion is missing"))?;
            let geometry = chart_frame(&transformed)?;
            if let Some(diagram) = crate::smart_art_package::read(
                &mut archive.zip,
                part,
                data,
                (geometry.width, geometry.height),
                theme_xml.cloned(),
            )? {
                let shape:shapes::Shape=serde_json::from_value(json!({"id":ids.get(&native_id.to_string()).cloned().unwrap_or_else(||format!("office-shape-{part}-{native_id}")),"geometry":geometry,"source":{"kind":"preset","preset":"smartArt"},"shapeData":{"version":1,"smartArt":diagram.smart_art},"metadata":{"officeSmartArtSource":diagram.source}})).map_err(|error|invalid(&error.to_string()))?;
                embedded.insert(native_id, shape);
            }
        }
    }
    let mut decoded = shapes::native_groups::read_with_embedded_shapes(
        &anchor,
        "native-docs",
        resources.clone(),
        &ids,
        &format!("office-doc-{part}-{id}"),
        &embedded,
    )?;
    for shape in &mut decoded.shapes {
        shape.sheet_id = None;
        let native_id = ids
            .iter()
            .find_map(|(native_id, shape_id)| {
                (shape_id == &shape.id)
                    .then(|| native_id.parse::<u32>().ok())
                    .flatten()
            })
            .ok_or_else(|| invalid("missing Word group member native ID"))?;
        let mut placement = current_placement(drawing, part, native_id)?;
        placement["anchor"]["runId"] = json!(format!("office-shape-run-{part}-{native_id}"));
        shape.placement = Some(placement);
        let baseline = shapes::semantic(shape)?;
        if let Some(source) = shape
            .metadata
            .as_mut()
            .and_then(|metadata| metadata.get_mut("officeGroupedInkSource"))
        {
            source["baseline"] = baseline.clone();
        }
        if let Some(source) = shape
            .metadata
            .as_mut()
            .and_then(|metadata| metadata.get_mut("officeShapeSource"))
        {
            source["baseline"] = baseline;
        }
        if let Some(mut object) = source.descendants("wsp").into_iter().find(|node| {
            node.is(contract::WPS_NS, "wsp")
                && node
                    .children
                    .iter()
                    .find(|node| node.name == "cNvPr")
                    .and_then(|node| node.attribute_ns("", "id"))
                    == Some(native_id.to_string().as_str())
        }) {
            object.replace_children(|node| node.is(contract::WPS_NS, "cNvPr"), Vec::new());
            let mut standalone = drawing.clone();
            if let Some(wp) = standalone.children.iter_mut().find(|node| {
                wp_namespace(&node.namespace) && ["inline", "anchor"].contains(&node.name.as_str())
            }) {
                if let Some(identity) = wp
                    .children
                    .iter_mut()
                    .find(|node| is_word_drawing(node, "docPr"))
                {
                    identity.set_attr("id", native_id.to_string());
                }
                if let Some(graphic) = wp
                    .children
                    .iter_mut()
                    .find(|node| shapes::native::main(node, "graphic"))
                {
                    if let Some(data) = graphic
                        .children
                        .iter_mut()
                        .find(|node| shapes::native::main(node, "graphicData"))
                    {
                        data.set_attr("uri", contract::WPS_NS);
                        data.replace_children(|_| true, vec![object]);
                    }
                }
            }
            let value =
                serde_json::to_value(&*shape).map_err(|error| invalid(&error.to_string()))?;
            let baseline = contract::semantic(&value);
            shape.metadata.get_or_insert_with(|| json!({}))["officeDocumentShapeSource"] = json!({"version":1,"partName":part,"nativeId":native_id,"drawingXml":standalone.render(),"resources":resources,"baseline":baseline,"flattenedGroup":true,"unresolved":unmapped_word_text(&standalone)});
        }
        if let Some(prior) = previous.and_then(|group| {
            group
                .authors
                .iter()
                .find(|author| author["id"].as_str() == Some(&shape.id))
        }) {
            shape.metadata.get_or_insert_with(|| json!({}))["retainedShapeAuthors"] =
                json!([prior]);
        }
    }
    for image in &mut decoded.images {
        let native_id = image
            .get("metadata")
            .and_then(|metadata| metadata.get("officeImageSource"))
            .and_then(|source| source.get("anchorXml"))
            .and_then(Value::as_str)
            .map(xml::parse)
            .transpose()?
            .and_then(|anchor| {
                anchor
                    .descendants("cNvPr")
                    .first()
                    .and_then(|node| node.attribute_ns("", "id"))
                    .and_then(|id| id.parse::<u32>().ok())
            })
            .ok_or_else(|| invalid("group picture has no real native identity"))?;
        let placement = current_placement(drawing, part, native_id)?;
        *image = document_picture(image, &placement)?;
    }
    for chart in &mut decoded.charts {
        let native_id = chart["nativeId"]
            .as_u64()
            .and_then(|id| u32::try_from(id).ok())
            .ok_or_else(|| invalid("Word group chart has no actual identity"))?;
        let frame = source
            .descendants("graphicFrame")
            .into_iter()
            .find(|frame| {
                frame
                    .children
                    .iter()
                    .find(|node| node.name == "cNvPr")
                    .and_then(|node| node.attribute_ns("", "id"))
                    == Some(native_id.to_string().as_str())
            })
            .ok_or_else(|| invalid("Word group chart has no actual frame"))?;
        let data = frame
            .descendants("graphicData")
            .into_iter()
            .find(|node| shapes::native::main(node, "graphicData"))
            .ok_or_else(|| invalid("Word group chart has no graphicData"))?;
        let geometry: shapes::Affine = serde_json::from_value(chart["geometry"].clone())
            .map_err(|error| invalid(&error.to_string()))?;
        let previous = previous.and_then(|group| {
            group
                .charts
                .iter()
                .find(|author| author.get("id") == chart.get("id"))
        });
        let mut author = charts::read(
            archive,
            part,
            &data,
            geometry,
            current_placement(drawing, part, native_id)?,
            previous,
            theme_xml,
        )?;
        author["id"] = chart["id"].clone();
        if let Some(identity) = frame
            .children
            .iter()
            .find(|node| node.is(contract::WPG_NS, "cNvPr"))
        {
            native_identity(&frame, identity, &mut author);
        }
        let baseline = contract::semantic(&author);
        author["metadata"]["officeDocumentChartSource"]["baseline"] = baseline;
        *chart = author;
    }
    let root_id = decoded.root["id"]
        .as_str()
        .ok_or_else(|| invalid("decoded group has no owner"))?
        .to_owned();
    if let Some(group) = decoded
        .groups
        .iter_mut()
        .find(|group| group["id"].as_str() == Some(&root_id))
    {
        native_identity(drawing, &identity, group);
    }
    let mut baseline = json!({"authors":decoded.shapes.iter().map(|shape|Ok((shape.id.clone(),contract::semantic(&serde_json::to_value(shape).map_err(|error|invalid(&error.to_string()))?)))).collect::<Result<BTreeMap<_,_>,String>>()?,"groups":decoded.groups.iter().map(|group|{let mut group=group.clone();let key=group["id"].as_str().unwrap().to_owned();group.as_object_mut().unwrap().remove("metadata");group.as_object_mut().unwrap().remove("host");(key,group)}).collect::<BTreeMap<_,_>>()});
    if !decoded.images.is_empty() {
        baseline["images"] = json!(
            decoded
                .images
                .iter()
                .map(|image| (
                    image["id"].as_str().unwrap().to_owned(),
                    contract::semantic(image)
                ))
                .collect::<BTreeMap<_, _>>()
        );
    }
    if !decoded.charts.is_empty() {
        baseline["charts"] = json!(
            decoded
                .charts
                .iter()
                .map(|chart| (
                    chart["id"].as_str().unwrap().to_owned(),
                    contract::semantic(chart)
                ))
                .collect::<BTreeMap<_, _>>()
        );
    }
    let image_ids = decoded
        .images
        .iter()
        .map(|image| {
            let id = image["id"].as_str().unwrap();
            let native_id = ids
                .iter()
                .find_map(|(native_id, domain_id)| (domain_id == id).then_some(native_id.clone()))
                .unwrap();
            (native_id, id.to_owned())
        })
        .collect::<BTreeMap<_, _>>();
    let chart_ids = decoded
        .charts
        .iter()
        .map(|chart| {
            let id = chart["id"].as_str().unwrap();
            let native_id = ids
                .iter()
                .find_map(|(native_id, domain_id)| (domain_id == id).then_some(native_id.clone()))
                .unwrap();
            (native_id, id.to_owned())
        })
        .collect::<BTreeMap<_, _>>();
    let group_ids = decoded
        .groups
        .iter()
        .filter_map(|group| {
            Some((
                group["metadata"]["nativeGroupId"].as_u64()?.to_string(),
                group["id"].as_str()?.to_owned(),
            ))
        })
        .collect::<BTreeMap<_, _>>();
    if let Some(group) = decoded
        .groups
        .iter_mut()
        .find(|group| group["id"].as_str() == Some(&root_id))
    {
        group["metadata"]["officeDocumentGroupSource"] = json!({"version":1,"drawingXml":drawing.render(),"resources":resources,"baseline":baseline,"childIds":ids,"imageIds":image_ids,"chartIds":chart_ids,"groupIds":group_ids,"unresolved":unmapped_word_text(drawing)});
    }
    Ok(decoded)
}
fn add_marker(
    output: &mut Restoration,
    mut author: Value,
    carrier: &str,
) -> Result<String, String> {
    if output.markers.len() >= shapes::MAX_SHAPES {
        return Err("DOCUMENT_SHAPE_LIMIT: too many native shapes".into());
    }
    if output
        .shapes
        .iter()
        .any(|shape| shape["id"] == author["id"])
    {
        return Err(invalid("shape has multiple native owners"));
    }
    let token = format!("shape-{}", output.markers.len());
    author["metadata"]["officeDocumentDrawingCarrierId"] = json!(carrier);
    output.shapes.push(author.clone());
    output.markers.insert(token.clone(), author);
    Ok(token)
}
fn add_image_marker(
    output: &mut Restoration,
    mut author: Value,
    carrier: &str,
) -> Result<String, String> {
    if output.markers.len() >= shapes::MAX_SHAPES
        || output
            .markers
            .values()
            .any(|current| current.get("image").is_some() && current.get("id") == author.get("id"))
    {
        return Err(invalid("duplicate or excessive actual picture owner"));
    }
    let token = format!("shape-{}", output.markers.len());
    author["metadata"]["officeDocumentDrawingCarrierId"] = json!(carrier);
    output.markers.insert(token.clone(), author);
    Ok(token)
}
fn add_chart_marker(
    output: &mut Restoration,
    mut author: Value,
    carrier: &str,
) -> Result<String, String> {
    if output.markers.len() >= shapes::MAX_SHAPES
        || output
            .charts
            .iter()
            .any(|current| current.get("id") == author.get("id"))
    {
        return Err(invalid("duplicate or excessive actual chart owner"));
    }
    let token = format!("shape-{}", output.markers.len());
    author["metadata"]["officeDocumentDrawingCarrierId"] = json!(carrier);
    output.charts.push(author.clone());
    output.markers.insert(token.clone(), author);
    Ok(token)
}
pub(crate) fn marker_atom(token: &str) -> Element {
    let mut atom = Element::prefixed(contract::WORD_NS, "w", "t");
    // Source stories may use another prefix or bind w to Strict OOXML.
    // The private parser marker must keep its declared vocabulary when rendered.
    atom.set_attr("xmlns:w", contract::WORD_NS);
    atom.set_attr_ns(contract::SOURCE_NS, "osDocShape:shapeRef", token);
    atom.set_attr("xmlns:osDocShape", contract::SOURCE_NS);
    atom.set_text("\u{fffc}");
    atom
}
fn add_equation_marker(output: &mut Restoration, formula: Value) -> Result<String, String> {
    let retained_source = formula["native"]["xml"].as_str();
    let bytes = retained_source.map_or(0, str::len)
        + formula["latex"]
            .as_str()
            .map_or(0, |source| source.len() * 2);
    output.equation_bytes = output
        .equation_bytes
        .checked_add(bytes)
        .filter(|bytes| *bytes <= 64 * 1024 * 1024)
        .ok_or("DOCX_MATH_LIMIT: retained OfficeMath exceeds the document memory budget")?;
    let token = format!("math-{}", output.equations.len());
    output.equations.insert(token.clone(), formula);
    Ok(token)
}

fn project_equation_marker(
    node: &mut Element,
    part: &str,
    scope: &BTreeMap<String, String>,
    in_word_run: bool,
    output: &mut Restoration,
) -> Result<bool, String> {
    let (formula, limitations) = match document_math::project(node, scope) {
        Ok(projected) => projected,
        Err(error) => {
            output
                .warnings
                .push(format!("DOCX_MATH_NATIVE_SOURCE: {part}: {error}"));
            return Ok(false);
        }
    };
    if !limitations.is_empty() {
        output.warnings.push(format!(
            "DOCX_MATH_NATIVE_SOURCE: {part}: {}",
            limitations.join(", ")
        ));
    }
    let token = add_equation_marker(output, formula)?;
    *node = document_math::placeholder(marker_atom(&token), in_word_run);
    Ok(true)
}

pub(crate) fn project_glossary_equations(
    root: &mut Element,
    part: &str,
) -> Result<Restoration, String> {
    fn walk(
        node: &mut Element,
        part: &str,
        inherited: &BTreeMap<String, String>,
        in_word_run: bool,
        output: &mut Restoration,
    ) -> Result<(), String> {
        let mut scope = inherited.clone();
        scope.extend(
            node.attrs
                .iter()
                .filter(|(key, _)| *key == "xmlns" || key.starts_with("xmlns:"))
                .map(|(key, value)| (key.clone(), value.clone())),
        );
        if document_math::is_equation(node) {
            project_equation_marker(node, part, &scope, in_word_run, output)?;
            return Ok(());
        }
        let in_word_run = in_word_run
            || node.name == "r"
                && matches!(
                    node.namespace.as_str(),
                    contract::WORD_NS
                        | office_io_common::document_content_controls::STRICT_WORD_NAMESPACE
                );
        for child in &mut node.children {
            walk(child, part, &scope, in_word_run, output)?;
        }
        Ok(())
    }
    let mut output = Restoration::default();
    walk(root, part, &BTreeMap::new(), false, &mut output)?;
    Ok(output)
}
fn supported_word_group(node: &Element) -> bool {
    if node.namespace != contract::WPG_NS || !["wgp", "grpSp"].contains(&node.name.as_str()) {
        return false;
    }
    node.children.iter().all(|child| {
        crate::office_ink::content_part(child)
            || child.is(contract::WPS_NS, "wsp")
            || (child.name == "pic" && graphic_uri(&child.namespace, "picture"))
            || child.namespace == contract::WPG_NS
                && match child.name.as_str() {
                    "wgp" | "grpSp" => supported_word_group(child),
                    "graphicFrame" => child.descendants("graphicData").iter().any(|node| {
                        shapes::native::main(node, "graphicData")
                            && node.attribute_ns("", "uri").is_some_and(|uri| {
                                graphic_uri(uri, "diagram") || graphic_uri(uri, "chart")
                            })
                    }),
                    "cNvPr" | "cNvGrpSpPr" => true,
                    "grpSpPr" => child
                        .children
                        .iter()
                        .all(|property| shapes::native::main(property, "xfrm")),
                    _ => false,
                }
    })
}
fn convert_word_picture(node: &mut Element) {
    if graphic_uri(&node.namespace, "picture") {
        node.namespace = shapes::DRAWING_NS.into();
        node.qualified_name = format!("xdr:{}", node.name);
    }
    for child in &mut node.children {
        convert_word_picture(child);
    }
}

// Only project frames with a single, representable placement. Unsupported
// contours or competing coordinates must stay in the source recovery path.
fn archived_picture_frame(node: &Element) -> Option<&Element> {
    let [frame] = node.children.as_slice() else { return None; };
    if !wp_namespace(&frame.namespace) || !matches!(frame.name.as_str(), "inline" | "anchor") {
        return None;
    }
    let mut horizontal = false;
    let mut vertical = false;
    let mut wrap = None;
    let mut identity = false;
    let mut graphic = false;
    for child in &frame.children {
        match child.name.as_str() {
            "positionH" | "positionV" => {
                let along_y = child.name == "positionV";
                let seen = if along_y { &mut vertical } else { &mut horizontal };
                if *seen || child.namespace != frame.namespace { return None; }
                *seen = true;
                let [coordinate] = child.children.as_slice() else { return None; };
                let percent = if along_y { "pctPosVOffset" } else { "pctPosHOffset" };
                if !(coordinate.namespace == frame.namespace && matches!(coordinate.name.as_str(), "align" | "posOffset"))
                    && !coordinate.is(contract::WP14_NS, percent) { return None; }
            }
            name if name.starts_with("wrap") => {
                if wrap.is_some() || child.namespace != frame.namespace
                    || !matches!(name, "wrapSquare" | "wrapTopAndBottom" | "wrapNone") { return None; }
                if name == "wrapSquare" && !matches!(child.attribute_ns("", "wrapText"),
                    Some("left" | "right" | "largest" | "bothSides")) { return None; }
                wrap = Some(name);
            }
            "docPr" => {
                if identity || child.namespace != frame.namespace { return None; }
                identity = true;
            }
            "graphic" => {
                if graphic || !shapes::native::main(child, "graphic") || child.children.len() != 1 { return None; }
                graphic = true;
            }
            _ => {}
        }
    }
    if !identity || !graphic { return None; }
    if frame.name == "inline" {
        return (!horizontal && !vertical && wrap.is_none()).then_some(frame);
    }
    if !horizontal || !vertical || wrap.is_none()
        || !matches!(frame.attribute_ns("", "simplePos"), None | Some("0" | "false"))
        || !matches!(frame.attribute_ns("", "behindDoc"), None | Some("0" | "1" | "false" | "true"))
        || (wrap != Some("wrapNone") && matches!(frame.attribute_ns("", "behindDoc"), Some("1" | "true"))) {
        return None;
    }
    for attr in ["distT", "distB", "distL", "distR"] {
        if let Some(raw) = frame.attribute_ns("", attr) {
            if raw.parse::<u32>().ok()? > 952_500_000 { return None; }
        }
    }
    Some(frame)
}

#[cfg(test)]
mod archived_picture_frame_tests {
    use super::*;

    #[test]
    fn rejects_ambiguous_anchor_geometry_and_unsupported_contours() {
        let source = format!(r#"<drawing xmlns:wp="{}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:x="urn:other">
            <wp:anchor simplePos="0"><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>
            <wp:positionV relativeFrom="paragraph"><wp:align>top</wp:align></wp:positionV>
            <wp:wrapSquare wrapText="largest"/><wp:docPr id="1"/><a:graphic><a:graphicData/></a:graphic></wp:anchor></drawing>"#, contract::WP_NS);
        assert!(archived_picture_frame(&xml::parse(&source).unwrap()).is_some());
        for invalid in [
            source.replace("wp:positionH", "x:positionH"),
            source.replace("wp:align", "x:align"),
            source.replace("wp:wrapSquare", "wp:wrapTight"),
            source.replace("wp:wrapSquare", "wp:wrapThrough"),
            source.replace("</wp:positionV>", "<wp:posOffset>1</wp:posOffset></wp:positionV>"),
            source.replace("</wp:anchor>", "<wp:wrapNone/></wp:anchor>"),
            source.replace("</drawing>", "<wp:inline/></drawing>"),
        ] {
            assert!(archived_picture_frame(&xml::parse(&invalid).unwrap()).is_none());
        }
    }
}

// Live pictures stay with Duke. Archived runs use a single real marker for
// either placement so floating images retain the source UTF-16 anchor.
fn archived_picture(
    node: &Element,
    part: &str,
    archive: &mut DrawingArchive<'_>,
    relations: &[opc::CustomXmlRelationship],
    scope: &BTreeMap<String, String>,
    output: &mut Restoration,
) -> Result<Option<String>, String> {
    let Some(frame) = archived_picture_frame(node) else {
        return Ok(None);
    };
    let Some(data) = frame.children.iter().find(|item| shapes::native::main(item, "graphic"))
        .and_then(|graphic| graphic.children.iter().find(|item| shapes::native::main(item, "graphicData")))
        .filter(|data| data.attribute_ns("", "uri").is_some_and(|uri| graphic_uri(uri, "picture"))) else {
        return Ok(None);
    };
    let [picture] = data.children.as_slice() else { return Ok(None); };
    if picture.name != "pic" || !graphic_uri(&picture.namespace, "picture") { return Ok(None); }
    let identity = frame.children.iter().find(|item| is_word_drawing(item, "docPr"))
        .ok_or_else(|| invalid("deleted row picture has no docPr"))?;
    let id = identity.attribute_ns("", "id").and_then(|value| value.parse::<u32>().ok())
        .ok_or_else(|| invalid("deleted row picture has no native ID"))?;
    let package = package(archive, part, node, relations)?;
    let resources = package.image_resources()?;
    if resources.len() != 1 || resources[0].data_base64.is_none() || resources[0].kind != "image" {
        return Ok(None);
    }
    let carrier = format!("{part}/{id}");
    let mut drawing = node.clone();
    for (key, value) in scope {
        if !drawing.attrs.contains_key(key) { drawing.set_attr(key, value); }
    }
    let mut anchor = Element::prefixed(shapes::DRAWING_NS, "xdr", "absoluteAnchor");
    anchor.set_attr("xmlns:xdr", shapes::DRAWING_NS);
    let mut picture = drawing.detached_child(picture);
    convert_word_picture(&mut picture);
    anchor.push(picture);
    let fallback = format!("office-row-image-{part}-{id}");
    let name = identity.attribute_ns("", "name").filter(|name| !name.trim().is_empty()
        && !output.markers.values().any(|value| value["id"].as_str() == Some(*name)))
        .unwrap_or(&fallback);
    let image = office_io_common::sheet_image::read(&anchor, resources, name)?;
    let mut author = document_picture(&image, &current_placement(node, part, id)?)?;
    author["metadata"]["officeDocumentImageSource"]["package"] = json!(package);
    let xml = drawing.render();
    let total = output.carrier_bytes.checked_add(xml.len())
        .and_then(|n| n.checked_add(image["resource"]["source"].as_str().map_or(0, str::len)))
        .filter(|n| *n <= shapes::MAX_BYTES)
        .ok_or_else(|| invalid("deleted row picture exceeds carrier budget"))?;
    if output.carrier_sources.contains_key(&carrier) {
        return Err(invalid("deleted row picture has duplicate carrier ID"));
    }
    let token = add_image_marker(output, author, &carrier)?;
    output.carrier_sources.insert(carrier, json!({"version":1,"partName":part,"drawingXml":xml}));
    output.carrier_bytes = total;
    output.archived_image_count += 1;
    Ok(Some(token))
}

fn drawing_host(node: &Element) -> bool {
    word(node, "drawing")
        && node.descendants("graphicData").iter().any(|data| {
            shapes::native::main(data, "graphicData")
                && data
                    .attribute_ns("", "uri")
                    .is_some_and(|uri| !graphic_uri(uri, "picture"))
        })
}

fn vml_shape_host(node: &Element) -> Option<&Element> {
    if !word(node, "pict") {
        return None;
    }
    let mut content = node
        .children
        .iter()
        .filter(|child| !child.is(crate::office_vml_geometry::NS, "shapetype"));
    let shape = content.next()?;
    (content.next().is_none()
        && (crate::office_vml::candidate(shape) || crate::office_vml::is_group(shape)))
    .then_some(shape)
}
fn native_identity(node: &Element, identity: &Element, author: &mut Value) {
    if let Some(name) = identity.attribute_ns("", "name") {
        author["name"] = json!(name);
    }
    if let Some(description) = identity.attribute_ns("", "descr") {
        author["description"] = json!(description);
    }
    author["visible"] = json!(
        !identity
            .attribute_ns("", "hidden")
            .is_some_and(|value| value == "1" || value == "true")
    );
    let properties = node
        .children
        .iter()
        .find(|node| ["cNvFrPr", "cNvGraphicFramePr", "cNvGrpSpPr"].contains(&node.name.as_str()))
        .or_else(|| {
            node.children
                .iter()
                .find(|node| {
                    wp_namespace(&node.namespace)
                        && ["inline", "anchor"].contains(&node.name.as_str())
                })
                .and_then(|wp| {
                    wp.children
                        .iter()
                        .find(|node| is_word_drawing(node, "cNvGraphicFramePr"))
                })
        });
    let locked = properties.is_some_and(|properties| {
        properties.children.iter().any(|locks| {
            ["graphicFrameLocks", "grpSpLocks"].contains(&locks.name.as_str())
                && locks
                    .attribute_ns("", "noSelect")
                    .is_some_and(|value| value == "1" || value == "true")
        })
    });
    author["selectable"] =
        json!(author.get("selectable").and_then(Value::as_bool) != Some(false) && !locked);
}
fn whole_native_author(
    drawing: &Element,
    part: &str,
    id: u32,
    resources: Vec<shapes::Resource>,
    package: &native_package::Package,
    previous: Option<&Value>,
) -> Result<Value, String> {
    let wp = drawing
        .children
        .iter()
        .find(|node| {
            wp_namespace(&node.namespace) && ["inline", "anchor"].contains(&node.name.as_str())
        })
        .ok_or_else(|| invalid("native Word drawing has no placement"))?;
    let extent = wp
        .children
        .iter()
        .find(|node| is_word_drawing(node, "extent"))
        .ok_or_else(|| invalid("native Word drawing has no actual extent"))?;
    let dimension = |name: &str| {
        extent
            .attribute_ns("", name)
            .and_then(|value| value.parse::<f64>().ok())
            .filter(|value| value.is_finite() && *value > 0.0 && *value <= 9525.0 * 1e9)
            .map(|value| value / 9525.0)
            .ok_or_else(|| invalid("invalid native Word drawing extent"))
    };
    let identity = wp
        .children
        .iter()
        .find(|node| is_word_drawing(node, "docPr"))
        .ok_or_else(|| invalid("native Word drawing has no identity"))?;
    let shape_id = previous
        .and_then(|author| author.get("id"))
        .and_then(Value::as_str)
        .map(str::to_owned)
        .unwrap_or_else(|| format!("office-native-drawing-{part}-{id}"));
    let (width, height) = (dimension("cx")?, dimension("cy")?);
    let ink = crate::office_ink::project(drawing, package, width, height);
    let projected = matches!(&ink, Ok(Some(_)));
    let unresolved = match &ink {
        Ok(Some(_)) => Vec::new(),
        Ok(None) => vec!["DOCUMENT_NATIVE_MEMBER_ADAPTER_REQUIRED"],
        Err(_) => vec!["DOCUMENT_NATIVE_INKML_PROJECTION_UNAVAILABLE"],
    };
    let (source, paint) = ink.ok().flatten().unwrap_or_else(|| {
        (
            json!({"kind":"preset","preset":"rect"}),
            json!({"version":1,"fill":{"kind":"none"}}),
        )
    });
    let mut author = json!({"id":shape_id,"name":identity.attribute_ns("","name").unwrap_or("Native Word drawing"),"description":identity.attribute_ns("","descr").unwrap_or(""),"geometry":{"width":width,"height":height,"matrix":{"a":1,"b":0,"c":0,"d":1,"e":0,"f":0}},"source":source,"shapeData":paint,"placement":current_placement(drawing,part,id)?,"metadata":{"officeNativeDrawing":{"version":1,"kind":"wordDrawing","nativeId":id,"partName":part}}});
    native_identity(drawing, identity, &mut author);
    let baseline = contract::semantic(&author);
    author["metadata"]["officeDocumentShapeSource"] = json!({"version":1,"partName":part,"nativeId":id,"drawingXml":drawing.render(),"resources":resources,"package":package,"baseline":baseline,"wholeNative":true,"unresolved":unresolved});
    if projected {
        author["metadata"]["officeDocumentShapeSource"]["inkMl"] = json!(true);
    }
    if let Some(previous) = previous {
        author["metadata"]["retainedShapeAuthors"] = json!([previous]);
    }
    Ok(author)
}
fn current_author(
    drawing: &Element,
    part: &str,
    id: u32,
    resources: Vec<shapes::Resource>,
    previous: Option<&Value>,
) -> Result<Value, String> {
    let wps = drawing
        .descendants("wsp")
        .into_iter()
        .find(|n| n.namespace == contract::WPS_NS)
        .ok_or_else(|| invalid("native group needs its full normalization adapter"))?;
    let wp = drawing
        .children
        .iter()
        .find(|n| wp_namespace(&n.namespace) && ["anchor", "inline"].contains(&n.name.as_str()))
        .ok_or_else(|| invalid("shape has no native placement"))?;
    let mut anchor = Element::prefixed(shapes::DRAWING_NS, "xdr", "absoluteAnchor");
    let mut pos = Element::prefixed(shapes::DRAWING_NS, "xdr", "pos");
    pos.set_attr("x", "0");
    pos.set_attr("y", "0");
    anchor.push(pos);
    let extent = wp
        .children
        .iter()
        .find(|n| n.name == "extent")
        .ok_or_else(|| invalid("shape has no native extent"))?;
    let mut ext = extent.clone();
    ext.namespace = shapes::DRAWING_NS.into();
    ext.qualified_name = "xdr:ext".into();
    anchor.push(ext);
    let identity = wp
        .children
        .iter()
        .find(|node| is_word_drawing(node, "docPr"))
        .ok_or_else(|| invalid("Word shape has no drawing identity"))?;
    anchor.push(to_xdr_shape(&wps, Some(identity))?);
    let mut shape = shapes::native::read(&anchor, "native-docs", resources, &BTreeMap::new())?;
    shape.sheet_id = None;
    shape.id = previous
        .and_then(|p| p.get("id"))
        .and_then(Value::as_str)
        .map(str::to_owned)
        .unwrap_or_else(|| format!("office-shape-{part}-{id}"));
    let mut value = serde_json::to_value(&shape).map_err(|e| invalid(&e.to_string()))?;
    native_identity(drawing, identity, &mut value);
    value["placement"] = current_placement(drawing, part, id)?;
    value["metadata"]
        .as_object_mut()
        .unwrap()
        .remove("officeShapeSource");
    let baseline = contract::semantic(&value);
    let mut unresolved = shape
        .metadata
        .as_ref()
        .and_then(|metadata| metadata.get("officeShapeSource"))
        .and_then(|source| source.get("unresolved"))
        .and_then(Value::as_array)
        .cloned()
        .unwrap_or_default();
    unresolved.extend(unmapped_word_text(drawing).into_iter().map(Value::String));
    value["metadata"]["officeDocumentShapeSource"] = json!({"version":1,"partName":part,"nativeId":id,"drawingXml":drawing.render(),"resources":shape.metadata.as_ref().and_then(|m|m.get("officeShapeSource")).and_then(|m|m.get("resources")).cloned().unwrap_or_else(||json!([])),"baseline":baseline,"unresolved":unresolved});
    if let Some(previous) = previous {
        value["metadata"]["retainedShapeAuthors"] = json!([previous]);
    }
    Ok(value)
}
pub(crate) fn prepare(bytes: &[u8]) -> Result<Restoration, String> {
    let mut archive = DrawingArchive::open(bytes)?;
    let root = opc::relationships(&text(&mut archive, "_rels/.rels")?)?;
    let main = root
        .iter()
        .find(|r| opc::relationship_is(&r.kind, "officeDocument") && !r.external)
        .ok_or_else(|| invalid("missing document part"))?;
    let main = opc::resolve_target("", &main.target)?;
    let main_relations = relations(&mut archive, &main)?;
    let mut parts = BTreeSet::from([main.clone()]);
    let mut saved = None;
    let mut theme = None;
    let mut theme_xml = None;
    for relation in &main_relations {
        if relation.external {
            continue;
        }
        let target = opc::resolve_target(&main, &relation.target)?;
        if ["header", "footer", "footnotes", "endnotes"]
            .iter()
            .any(|kind| opc::relationship_is(&relation.kind, kind))
        {
            parts.insert(target.clone());
        }
        if opc::relationship_is(&relation.kind, "theme") {
            let source = text(&mut archive, &target)?;
            if theme.replace(xml::parse(&source)?.fingerprint()).is_some() {
                return Err(invalid("multiple native themes"));
            }
            theme_xml = Some(source);
        }
        if opc::relationship_is(&relation.kind, "customXml") {
            let Some(index) = archive.names.index(&target)? else {
                if target == contract::SOURCE_PART {
                    return Err(invalid("missing declared document shape source"));
                }
                continue;
            };
            let mut file = archive
                .zip
                .by_index(index)
                .map_err(|error| invalid(&error.to_string()))?;
            let mut prefix = [0u8; 4096];
            let length = file
                .read(&mut prefix)
                .map_err(|e| invalid(&e.to_string()))?;
            if target != contract::SOURCE_PART
                && !String::from_utf8_lossy(&prefix[..length]).contains(contract::SOURCE_NS)
            {
                continue;
            }
            drop(file);
            let source = contract::Source::from_xml(
                &opc::decode_xml_text(
                    &read(&mut archive, &target, shapes::MAX_BYTES)?,
                    shapes::MAX_BYTES,
                )?
                .0,
            )?;
            if saved.replace(source).is_some() {
                return Err(invalid("duplicate document shape sources"));
            }
        }
    }
    let mut restoration = Restoration::default();
    let mut replacements = BTreeMap::new();
    for (index, part) in archive.names.stories(parts)? {
        let file = archive
            .zip
            .by_index(index)
            .map_err(|e| invalid(&format!("{part}: {e}")))?;
        if file.size() > 512 * 1024 * 1024 {
            return Err("DOCUMENT_SHAPE_LIMIT: native story scan exceeds 512 MiB".into());
        }
        let mut has_deleted_row = false;
        let selected = xml::extract(
            BufReader::new(file),
            xml::XmlSelectionLimits::default(),
            |path, node| {
                if word(node, "del") && path.iter().any(|item| item.name == "trPr" && word_namespace(&item.namespace)) {
                    has_deleted_row = true;
                }
                Ok(word(node, "drawing") || word(node, "pict") || document_math::is_equation(node))
            },
        )?;
        if !selected.fragments.iter().any(|node| {
            drawing_host(node) || vml_shape_host(node).is_some() || document_math::is_equation(node)
                || has_deleted_row && word(node, "drawing")
        }) {
            continue;
        }
        let source = text(&mut archive, &part)?;
        let mut root = xml::parse(&source)?;
        let mut vml_templates = BTreeMap::new();
        for fragment in &selected.fragments {
            for (id, template) in crate::office_vml::templates(fragment) {
                vml_templates.entry(id).or_insert(template);
            }
        }
        let part_relations = relations(&mut archive, &part)?;
        let mut bookmark_counts = BTreeMap::<String, usize>::new();
        for node in root.descendants("bookmarkStart") {
            if let Some(name) = node.attribute_ns(&node.namespace, "name") {
                *bookmark_counts.entry(name.into()).or_default() += 1;
            }
        }
        let mut bookmark_tokens = BTreeMap::<String, (String, String)>::new();
        fn walk(
            node: &mut Element,
            part: &str,
            archive: &mut DrawingArchive<'_>,
            relations: &[opc::CustomXmlRelationship],
            saved: Option<&contract::Source>,
            theme: Option<&String>,
            theme_xml: Option<&String>,
            output: &mut Restoration,
            bookmark_counts: &BTreeMap<String, usize>,
            bookmark_tokens: &mut BTreeMap<String, (String, String)>,
            inherited: &BTreeMap<String, String>,
            in_word_run: bool,
            deleted_row: bool,
            vml_templates: &BTreeMap<&str, &Element>,
        ) -> Result<bool, String> {
            let mut scope = inherited.clone();
            for (key, value) in &node.attrs {
                if key == "xmlns" || key.starts_with("xmlns:") {
                    scope.insert(key.clone(), value.clone());
                }
            }
            if document_math::is_equation(node) {
                return project_equation_marker(node, part, &scope, in_word_run, output);
            }
            let deleted_row = deleted_row || word(node, "tr") && node.children.iter().any(|props| {
                word(props, "trPr") && props.children.iter().any(|item| word(item, "del"))
            });
            if deleted_row && in_word_run && word(node, "drawing") && !drawing_host(node) {
                match archived_picture(node, part, archive, relations, &scope, output) {
                    Ok(Some(token)) => {
                        *node = marker_atom(&token);
                        return Ok(true);
                    }
                    Ok(None) => return Ok(false),
                    Err(error) => {
                        output.warnings.push(format!("DOCUMENT_ARCHIVED_PICTURE_SOURCE: {part}: {error}"));
                        return Ok(false);
                    }
                }
            }
            let local_templates = vml_shape_host(node).map(|_| crate::office_vml::templates(node));
            let combined_templates =
                local_templates
                    .filter(|local| !local.is_empty())
                    .map(|local| {
                        let mut combined = vml_templates.clone();
                        combined.extend(local);
                        combined
                    });
            let vml_templates_for_node = combined_templates.as_ref().unwrap_or(vml_templates);
            if let Some(group) =
                vml_shape_host(node).filter(|shape| crate::office_vml::is_group(shape))
                && let Some((mut frame, floating)) = crate::office_vml::group_frame(group)
            {
                let sequence = output.markers.len();
                let carrier_id = format!("{part}/vml-{sequence}");
                let placement =
                    crate::office_vml::document_placement(group, &mut frame, sequence, floating);
                let mut original = node.clone();
                for (key, value) in &scope {
                    if !original.attrs.contains_key(key) {
                        original.set_attr(key, value);
                    }
                }
                let prefix = format!("office-vml-{part}-{sequence}");
                let media =
                    if let Some(holder) = crate::office_vml::media::relationship_holder(group) {
                        match self::package(archive, part, &holder, relations)
                            .and_then(|package| package.image_resources())
                        {
                            Ok(media) => media,
                            Err(error) => {
                                output.warnings.push(format!(
                                    "DOCUMENT_VML_GROUP_IMAGE_SOURCE: {part}: {error}"
                                ));
                                Vec::new()
                            }
                        }
                    } else {
                        Vec::new()
                    };
                if let Some(group) = crate::office_vml::project_group(
                    group,
                    vml_templates_for_node,
                    &prefix,
                    frame,
                    original.render(),
                    &media,
                    shapes::MAX_BYTES.saturating_sub(output.carrier_bytes),
                ) {
                    output.current_roots.push(group.root);
                    output.current_groups.extend(group.groups);
                    let mut tokens = Vec::with_capacity(group.leaves.len());
                    for (index, member) in group.leaves.into_iter().enumerate() {
                        let mut member_placement = placement.clone();
                        member_placement["anchor"]["runId"] =
                            json!(format!("{carrier_id}-{index}"));
                        let token = match member {
                            crate::office_vml::GroupMember::Shape(mut shape) => {
                                shape.placement = Some(member_placement);
                                let author = serde_json::to_value(shape)
                                    .map_err(|error| invalid(&error.to_string()))?;
                                add_marker(output, author, &carrier_id)?
                            }
                            crate::office_vml::GroupMember::Image(image) => {
                                let length =
                                    image["resource"]["source"].as_str().map_or(0, str::len);
                                output.carrier_bytes += length;
                                add_image_marker(
                                    output,
                                    document_picture(&image, &member_placement)?,
                                    &carrier_id,
                                )?
                            }
                        };
                        tokens.push(token);
                    }
                    let mut atom = Element::prefixed(contract::WORD_NS, "w", "t");
                    atom.set_attr("xmlns:w", contract::WORD_NS);
                    atom.set_attr_ns(
                        contract::SOURCE_NS,
                        "osDocShape:shapeRefs",
                        serde_json::to_string(&tokens)
                            .map_err(|error| invalid(&error.to_string()))?,
                    );
                    atom.set_attr("xmlns:osDocShape", contract::SOURCE_NS);
                    atom.set_text("\u{fffc}".repeat(tokens.len()));
                    *node = document_math::placeholder(atom, in_word_run);
                    return Ok(true);
                }
                output.warnings.push(format!(
                    "DOCUMENT_VML_GROUP_SOURCE: {part}: group could not be projected"
                ));
            }
            if let Some(shape) = vml_shape_host(node)
                && let Some(projected) = crate::office_vml::project(shape, vml_templates_for_node)
            {
                let sequence = output.markers.len();
                let carrier_id = format!("{part}/vml-{sequence}");
                let mut original = node.clone();
                for (key, value) in &scope {
                    if !original.attrs.contains_key(key) {
                        original.set_attr(key, value);
                    }
                }
                let mut geometry = projected.frame;
                let placement = crate::office_vml::document_placement(
                    shape,
                    &mut geometry,
                    sequence,
                    projected.floating,
                );
                let prefix = if shape.name == "polyline" {
                    "office-vml-ink"
                } else {
                    "office-vml-shape"
                };
                let legacy = json!({"version":1,"xml":original.render()});
                let metadata = if shape.name == "polyline" {
                    json!({"officeVmlInkSource":legacy})
                } else {
                    json!({"officeVmlShapeSource":legacy})
                };
                let author = json!({"id":format!("{prefix}-{part}-{sequence}"),"name":shape.attribute_ns("", "id"),
                    "geometry":geometry,"source":projected.source,"shapeData":projected.paint,"placement":placement,
                    "visible":projected.visible,"metadata":metadata});
                output
                    .current_roots
                    .push(json!({"kind":"shape","id":author["id"]}));
                let token = add_marker(output, author, &carrier_id)?;
                *node = document_math::placeholder(marker_atom(&token), in_word_run);
                return Ok(true);
            }
            if drawing_host(node) {
                for (key, value) in &scope {
                    if !node.attrs.contains_key(key) {
                        node.set_attr(key, value);
                    }
                }
                let identity = node
                    .descendants("docPr")
                    .into_iter()
                    .find(|n| wp_namespace(&n.namespace))
                    .ok_or_else(|| invalid("shape is missing native docPr"))?;
                let id = identity
                    .attribute_ns("", "id")
                    .and_then(|s| s.parse::<u32>().ok())
                    .ok_or_else(|| invalid("invalid native docPr ID"))?;
                // One complete carrier per actual drawing. Group members refer
                // to this owner instead of duplicating its XML for every leaf.
                let carrier_id = format!("{part}/{id}");
                let carrier_xml = node.render();
                output.carrier_bytes = output
                    .carrier_bytes
                    .checked_add(carrier_xml.len())
                    .filter(|bytes| *bytes <= shapes::MAX_BYTES)
                    .ok_or_else(|| invalid("complete drawing carrier sources exceed budget"))?;
                if output
                    .carrier_sources
                    .insert(
                        carrier_id.clone(),
                        json!({
                            "version": 1, "partName": part, "drawingXml": carrier_xml,
                        }),
                    )
                    .is_some()
                {
                    return Err(invalid("drawing carrier has multiple native owners"));
                }
                let package = self::package(archive, part, node, relations)?;
                let package_fingerprint = package.fingerprint()?;
                let resources = package.image_resources()?;
                let prior = saved.and_then(|s| {
                    s.projections
                        .iter()
                        .find(|p| p.part_name == part && p.native_id == id)
                });
                let same_frame = prior.is_some_and(|p| {
                    shapes::fingerprint(node, &resources)
                        .is_ok_and(|fingerprint| fingerprint == p.fingerprint)
                });
                let fresh = same_frame && prior.is_some_and(|p| {
                    p.theme_fingerprint.as_ref().is_none_or(|expected| Some(expected) == theme)
                        && match &p.package_fingerprint {
                            Some(expected) => expected == &package_fingerprint,
                            None => p.author.get("data").is_none(),
                        }
                });
                if same_frame && !fresh {
                    if let Some(saved) = prior.filter(|p| p.author.get("data").is_some()) {
                        match charts::read_changed_chart(archive, part, node, &saved.author, theme_xml) {
                            Ok(author) => {
                                output.current_roots.push(json!({"kind":"chart","id":author["id"]}));
                                let token = add_chart_marker(output, author, &carrier_id)?;
                                *node = marker_atom(&token);
                                return Ok(true);
                            }
                            Err(error) => output.warnings.push(format!(
                                "DOCUMENT_NATIVE_CHART_CHANGED: {part}/{id}; {error}; using native drawing recovery"
                            )),
                        }
                    }
                }
                if fresh {
                    output.fresh_count += 1;
                }
                if fresh && prior.is_some_and(|projection| projection.author.get("data").is_some())
                {
                    let mut author = prior.unwrap().author.clone();
                    charts::restore_saved_source(
                        archive, part, node, charts::SavedChartOwner::Standalone,
                        &mut author, theme_xml, &mut output.warnings,
                    );
                    output
                        .current_roots
                        .push(json!({"kind":"chart","id":author["id"]}));
                    let token = add_chart_marker(output, author, &carrier_id)?;
                    *node = marker_atom(&token);
                    return Ok(true);
                }
                let top_graphic = node
                    .children
                    .iter()
                    .find(|child| {
                        wp_namespace(&child.namespace)
                            && ["inline", "anchor"].contains(&child.name.as_str())
                    })
                    .and_then(|wp| {
                        wp.children
                            .iter()
                            .find(|child| shapes::native::main(child, "graphic"))
                    })
                    .and_then(|graphic| {
                        graphic
                            .children
                            .iter()
                            .find(|child| shapes::native::main(child, "graphicData"))
                    });
                if let Some(graphic) = top_graphic.filter(|graphic| {
                    graphic
                        .attribute_ns("", "uri")
                        .is_some_and(|uri| graphic_uri(uri, "chart"))
                }) {
                    let author = {
                        let frame =
                            whole_native_author(node, part, id, resources.clone(), &package, None)?;
                        let geometry: shapes::Affine =
                            serde_json::from_value(frame["geometry"].clone())
                                .map_err(|error| invalid(&error.to_string()))?;
                        let mut author = match charts::read(
                            archive,
                            part,
                            graphic,
                            geometry,
                            current_placement(node, part, id)?,
                            prior.map(|projection| &projection.author),
                            theme_xml,
                        ) {
                            Ok(author) => author,
                            Err(error) => {
                                output.warnings.push(format!("DOCUMENT_NATIVE_CHART_SOURCE: {part}/{id}; {error}; complete native chart and related data are retained"));
                                let author = whole_native_author(
                                    node,
                                    part,
                                    id,
                                    resources.clone(),
                                    &package,
                                    prior.map(|projection| &projection.author),
                                )?;
                                output
                                    .current_roots
                                    .push(json!({"kind":"shape","id":author["id"]}));
                                let token = add_marker(output, author, &carrier_id)?;
                                *node = marker_atom(&token);
                                return Ok(true);
                            }
                        };
                        native_identity(node, &identity, &mut author);
                        if prior.is_none() {
                            author["id"] = json!(format!("office-chart-{part}-{id}"));
                        }
                        let baseline = contract::semantic(&author);
                        author["metadata"]["officeDocumentChartSource"]["baseline"] = baseline;
                        author
                    };
                    output
                        .current_roots
                        .push(json!({"kind":"chart","id":author["id"]}));
                    let token = add_chart_marker(output, author, &carrier_id)?;
                    *node = marker_atom(&token);
                    return Ok(true);
                }
                if !fresh
                    && top_graphic.is_some_and(|graphic| {
                        graphic.attribute_ns("", "uri") == Some(contract::WPG_NS)
                    })
                {
                    let previous = saved.and_then(|source| {
                        source
                            .groups
                            .iter()
                            .find(|group| group.part_name == part && group.native_id == id)
                    });
                    let group_fresh = previous.is_some_and(|group| {
                        shapes::fingerprint(node, &resources)
                            .is_ok_and(|fingerprint| fingerprint == group.fingerprint)
                            && group
                                .theme_fingerprint
                                .as_ref()
                                .is_none_or(|expected| Some(expected) == theme)
                            && group.package_fingerprint.as_ref().map_or(
                                group.charts.is_empty(), |expected| expected == &package_fingerprint,
                            )
                    });
                    let group = node
                        .descendants("wgp")
                        .into_iter()
                        .find(|group| group.namespace == contract::WPG_NS)
                        .unwrap();
                    let decoded = if !group_fresh && supported_word_group(&group) {
                        match current_group(
                            node,
                            part,
                            id,
                            resources.clone(),
                            previous,
                            archive,
                            theme_xml,
                            relations,
                        ) {
                            Ok(group) => Some(group),
                            Err(error) => {
                                output.warnings.push(format!("DOCUMENT_NATIVE_GROUP_SOURCE: {part}/{id}; {error}; complete current native group and related parts are retained"));
                                None
                            }
                        }
                    } else {
                        None
                    };
                    let (authors, images, charts, groups, roots) = if group_fresh {
                        let previous = previous.unwrap();
                        output.fresh_count +=
                            previous.authors.len() + previous.images.len() + previous.charts.len();
                        let mut charts = previous.charts.clone();
                        let mut seen = std::collections::BTreeSet::new();
                        let mut ambiguous = std::collections::BTreeSet::new();
                        for id in previous.chart_ids.values() {
                            if !seen.insert(*id) {
                                ambiguous.insert(*id);
                            }
                        }
                        for chart in &mut charts {
                            let frame_id = chart["id"].as_str()
                                .and_then(|id| previous.chart_ids.get(id)).copied()
                                .filter(|id| !ambiguous.contains(id));
                            charts::restore_saved_source(
                                archive, part, node, charts::SavedChartOwner::GroupMember(frame_id),
                                chart, theme_xml, &mut output.warnings,
                            );
                        }
                        (
                            previous.authors.clone(),
                            previous.images.clone(),
                            charts,
                            previous.state["groups"]
                                .as_array()
                                .cloned()
                                .ok_or_else(|| invalid("invalid native group source graph"))?,
                            previous.state["rootOrder"]
                                .as_array()
                                .cloned()
                                .ok_or_else(|| invalid("invalid native group roots"))?,
                        )
                    } else if let Some(mut decoded) = decoded {
                        for shape in &mut decoded.shapes {
                            if let Some(source) = shape
                                .metadata
                                .as_mut()
                                .and_then(|metadata| metadata.get_mut("officeDocumentShapeSource"))
                            {
                                source["package"] = json!(package);
                            }
                        }
                        for image in &mut decoded.images {
                            image["metadata"]["officeDocumentImageSource"]["package"] =
                                json!(package);
                        }
                        for entry in &mut decoded.groups {
                            if entry["metadata"]["officeDocumentGroupSource"].is_object() {
                                entry["metadata"]["officeDocumentGroupSource"]["package"] =
                                    json!(package);
                            }
                        }
                        (
                            decoded
                                .shapes
                                .into_iter()
                                .map(|shape| {
                                    serde_json::to_value(shape)
                                        .map_err(|error| invalid(&error.to_string()))
                                })
                                .collect::<Result<Vec<_>, _>>()?,
                            decoded.images,
                            decoded.charts,
                            decoded.groups,
                            vec![decoded.root],
                        )
                    } else {
                        let author = whole_native_author(
                            node,
                            part,
                            id,
                            resources,
                            &package,
                            prior.map(|projection| &projection.author),
                        )?;
                        output
                            .current_roots
                            .push(json!({"kind":"shape","id":author["id"]}));
                        let token = add_marker(output, author, &carrier_id)?;
                        *node = marker_atom(&token);
                        output.warnings.push(format!("DOCUMENT_NATIVE_MEMBER_ADAPTER_REQUIRED: {part}/{id}; complete editable native Word group and OPC dependencies remain bound to their actual reference"));
                        return Ok(true);
                    };
                    let mut authors = authors;
                    let mut groups = groups;
                    if let Some(theme) = theme_xml {
                        for author in &mut authors {
                            if author["metadata"]["officeDocumentShapeSource"].is_object() {
                                author["metadata"]["officeDocumentShapeSource"]["themeXml"] =
                                    json!(theme);
                            }
                        }
                        for group in &mut groups {
                            if group["metadata"]["officeDocumentGroupSource"].is_object() {
                                group["metadata"]["officeDocumentGroupSource"]["themeXml"] =
                                    json!(theme);
                            }
                        }
                    }
                    output.current_groups.extend(groups);
                    output.current_roots.extend(roots);
                    let use_bookmarks = previous.is_some_and(|group| {
                        authors.iter().all(|author| {
                            author["id"]
                                .as_str()
                                .and_then(|id| group.child_ids.get(id))
                                .is_some_and(|native_id| {
                                    bookmark_counts.get(&format!("_OfficeShapeRef{native_id}"))
                                        == Some(&1)
                                })
                        }) && images.iter().all(|image| {
                            image["id"]
                                .as_str()
                                .and_then(|id| group.image_ids.get(id))
                                .is_some_and(|native_id| {
                                    bookmark_counts.get(&format!("_OfficeShapeRef{native_id}"))
                                        == Some(&1)
                                })
                        }) && charts.iter().all(|chart| {
                            chart["id"]
                                .as_str()
                                .and_then(|id| group.chart_ids.get(id))
                                .is_some_and(|native_id| {
                                    bookmark_counts.get(&format!("_OfficeShapeRef{native_id}"))
                                        == Some(&1)
                                })
                        })
                    });
                    let mut tokens = Vec::new();
                    for author in authors {
                        let native_id = previous
                            .and_then(|group| {
                                author["id"].as_str().and_then(|id| group.child_ids.get(id))
                            })
                            .copied();
                        let token = add_marker(output, author, &carrier_id)?;
                        if use_bookmarks {
                            bookmark_tokens.insert(
                                format!("_OfficeShapeRef{}", native_id.unwrap()),
                                (token, format!("{part}/{id}")),
                            );
                        } else {
                            tokens.push(token);
                        }
                    }
                    for image in images {
                        let native_id = previous
                            .and_then(|group| {
                                image["id"].as_str().and_then(|id| group.image_ids.get(id))
                            })
                            .copied();
                        let token = add_image_marker(output, image, &carrier_id)?;
                        if use_bookmarks {
                            bookmark_tokens.insert(
                                format!("_OfficeShapeRef{}", native_id.unwrap()),
                                (token, format!("{part}/{id}")),
                            );
                        } else {
                            tokens.push(token);
                        }
                    }
                    for chart in charts {
                        let native_id = previous
                            .and_then(|group| {
                                chart["id"].as_str().and_then(|id| group.chart_ids.get(id))
                            })
                            .copied();
                        let token = add_chart_marker(output, chart, &carrier_id)?;
                        if use_bookmarks {
                            bookmark_tokens.insert(
                                format!("_OfficeShapeRef{}", native_id.unwrap()),
                                (token, format!("{part}/{id}")),
                            );
                        } else {
                            tokens.push(token);
                        }
                    }
                    let mut atom = Element::prefixed(contract::WORD_NS, "w", "t");
                    if !tokens.is_empty() {
                        atom.set_attr_ns(
                            contract::SOURCE_NS,
                            "osDocShape:shapeRefs",
                            serde_json::to_string(&tokens)
                                .map_err(|error| invalid(&error.to_string()))?,
                        );
                        atom.set_attr("xmlns:osDocShape", contract::SOURCE_NS);
                        atom.set_text("\u{fffc}".repeat(tokens.len()));
                    }
                    *node = atom;
                    return Ok(true);
                }
                let mut author = if fresh {
                    prior.unwrap().author.clone()
                } else if top_graphic
                    .is_none_or(|graphic| graphic.attribute_ns("", "uri") != Some(contract::WPS_NS))
                {
                    whole_native_author(
                        node,
                        part,
                        id,
                        resources,
                        &package,
                        prior.map(|projection| &projection.author),
                    )?
                } else {
                    let mut author =
                        current_author(node, part, id, resources, prior.map(|p| &p.author))?;
                    author["metadata"]["officeDocumentShapeSource"]["package"] = json!(package);
                    author
                };
                if !fresh {
                    let data = node
                        .children
                        .iter()
                        .find(|child| {
                            wp_namespace(&child.namespace)
                                && ["inline", "anchor"].contains(&child.name.as_str())
                        })
                        .and_then(|wp| {
                            wp.children
                                .iter()
                                .find(|child| shapes::native::main(child, "graphic"))
                        })
                        .and_then(|graphic| {
                            graphic
                                .children
                                .iter()
                                .find(|child| shapes::native::main(child, "graphicData"))
                        });
                    if let Some(data) = data.filter(|data| {
                        data.attribute_ns("", "uri")
                            .is_some_and(|uri| graphic_uri(uri, "diagram"))
                    }) {
                        let viewport = (
                            author["geometry"]["width"].as_f64().unwrap_or(1.0),
                            author["geometry"]["height"].as_f64().unwrap_or(1.0),
                        );
                        if let Some(diagram) = crate::smart_art_package::read(
                            &mut archive.zip,
                            part,
                            data,
                            viewport,
                            theme_xml.cloned(),
                        )? {
                            author["source"] = json!({"kind":"preset","preset":"smartArt"});
                            author["shapeData"] = json!({"version":1,"smartArt":diagram.smart_art});
                            author["metadata"]["officeSmartArtSource"] =
                                serde_json::to_value(diagram.source)
                                    .map_err(|error| invalid(&error.to_string()))?;
                            author["metadata"]
                                .as_object_mut()
                                .unwrap()
                                .remove("officeNativeDrawing");
                            let baseline = contract::semantic(&author);
                            author["metadata"]["officeDocumentShapeSource"]["baseline"] = baseline;
                            author["metadata"]["officeDocumentShapeSource"]["wholeNative"] =
                                json!(false);
                            author["metadata"]["officeDocumentShapeSource"]["unresolved"] =
                                json!([]);
                            output.warnings.extend(diagram.unmapped);
                        }
                    }
                }
                if !fresh && prior.is_some() {
                    output.warnings.push(format!("DOCUMENT_SHAPE_NATIVE_EDITS: {part}/{id}; current drawing takes precedence over previous author"));
                }
                if let Some(theme) = theme_xml {
                    if author["metadata"]["officeDocumentShapeSource"].is_object() {
                        author["metadata"]["officeDocumentShapeSource"]["themeXml"] = json!(theme);
                    }
                }
                output
                    .current_roots
                    .push(json!({"kind":"shape","id":author["id"]}));
                let token = add_marker(output, author, &carrier_id)?;
                *node = marker_atom(&token);
                return Ok(true);
            }
            let is_word_run = word(node, "r");
            let mut changed = false;
            for child in &mut node.children {
                changed |= walk(
                    child,
                    part,
                    archive,
                    relations,
                    saved,
                    theme,
                    theme_xml,
                    output,
                    bookmark_counts,
                    bookmark_tokens,
                    &scope,
                    is_word_run,
                    deleted_row,
                    vml_templates,
                )?;
            }
            Ok(changed)
        }
        if walk(
            &mut root,
            &part,
            &mut archive,
            &part_relations,
            saved.as_ref(),
            theme.as_ref(),
            theme_xml.as_ref(),
            &mut restoration,
            &bookmark_counts,
            &mut bookmark_tokens,
            &BTreeMap::new(),
            false,
            false,
            &vml_templates,
        )? {
            let known = saved
                .as_ref()
                .map(|source| {
                    source
                        .groups
                        .iter()
                        .filter(|group| group.part_name == part)
                        .flat_map(|group| {
                            group
                                .child_ids
                                .values()
                                .chain(group.image_ids.values())
                                .chain(group.chart_ids.values())
                        })
                        .map(|id| id.to_string())
                        .collect::<BTreeSet<_>>()
                })
                .unwrap_or_default();
            fn replace_bookmarks(
                node: &mut Element,
                tokens: &BTreeMap<String, (String, String)>,
                known: &BTreeSet<String>,
            ) {
                if word(node, "bookmarkStart") {
                    if let Some((token, owner)) = node
                        .attribute_ns(&node.namespace, "name")
                        .and_then(|name| tokens.get(name))
                    {
                        let mut run = Element::prefixed(contract::WORD_NS, "w", "r");
                        let mut atom = marker_atom(token);
                        atom.set_attr_ns(contract::SOURCE_NS, "osDocShape:objectOwner", owner);
                        run.push(atom);
                        *node = run;
                        return;
                    }
                    if node
                        .attribute_ns(&node.namespace, "id")
                        .is_some_and(|id| known.contains(id))
                        && node
                            .attribute_ns(&node.namespace, "name")
                            .is_some_and(|name| name.starts_with("_OfficeShapeRef"))
                    {
                        *node = Element::prefixed(contract::WORD_NS, "w", "r");
                        return;
                    }
                } else if word(node, "bookmarkEnd")
                    && node
                        .attribute_ns(&node.namespace, "id")
                        .is_some_and(|id| known.contains(id))
                {
                    *node = Element::prefixed(contract::WORD_NS, "w", "r");
                    return;
                }
                for child in &mut node.children {
                    replace_bookmarks(child, tokens, known);
                }
            }
            replace_bookmarks(&mut root, &bookmark_tokens, &known);
            // Duke retains extension attributes in paragraph source fragments
            // while hoisting their bindings only from the owning story root.
            // Keep the temporary reference vocabulary valid in those fragments.
            root.set_attr("xmlns:osDocShape", contract::SOURCE_NS);
            replacements.insert(index, root.render().into_bytes());
        }
    }
    if replacements.is_empty() {
        return Ok(restoration);
    }
    if let Some(saved) = saved {
        let expected = saved.projections.len()
            + saved
                .groups
                .iter()
                .map(|group| group.authors.len() + group.images.len() + group.charts.len())
                .sum::<usize>();
        if restoration.fresh_count == expected && restoration.markers.len() == expected + restoration.archived_image_count {
            restoration.drawing_state = saved.drawing_state;
        } else if saved.drawing_state.is_some() {
            restoration.warnings.push("DOCUMENT_SHAPE_NATIVE_GROUP_CHANGED: old drawing graph retained as source; current native shapes take precedence".into());
        }
    }
    if restoration.drawing_state.is_none() && !restoration.current_groups.is_empty() {
        restoration.drawing_state = Some(
            json!({"version":1,"revision":0,"groups":restoration.current_groups,"rootOrder":restoration.current_roots}),
        );
    }
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let options = FileOptions::<()>::default().compression_method(zip::CompressionMethod::Deflated);
    let mut total = 0usize;
    for index in 0..archive.zip.len() {
        let mut file = archive
            .zip
            .by_index(index)
            .map_err(|e| invalid(&e.to_string()))?;
        if file.is_dir() {
            continue;
        }
        let name = file
            .name()
            .map_err(|e| invalid(&e.to_string()))?
            .into_owned();
        let bytes = if let Some(bytes) = replacements.remove(&index) {
            bytes
        } else {
            if file.size() > 256 * 1024 * 1024 {
                return Err("DOCUMENT_SHAPE_LIMIT: native package part exceeds budget".into());
            }
            let mut bytes = Vec::new();
            file.read_to_end(&mut bytes)
                .map_err(|e| invalid(&e.to_string()))?;
            bytes
        };
        total = total.saturating_add(bytes.len());
        if total > 256 * 1024 * 1024 {
            return Err("DOCUMENT_SHAPE_LIMIT: sanitized package exceeds 256 MiB".into());
        }
        writer
            .start_file(name, options)
            .map_err(|e| invalid(&e.to_string()))?;
        writer
            .write_all(&bytes)
            .map_err(|e| invalid(&e.to_string()))?;
    }
    restoration.sanitized_package = Some(
        writer
            .finish()
            .map_err(|e| invalid(&e.to_string()))?
            .into_inner(),
    );
    Ok(restoration)
}
fn slice_utf16(value: &str, start: usize, end: usize) -> Option<String> {
    let values = value.encode_utf16().collect::<Vec<_>>();
    String::from_utf16(values.get(start..end)?).ok()
}
// Table sidecars own an independent block tree. Whole-table deletion can
// also promote these paragraphs into the extracted tree before this pass.
fn archived_pictures(details: &mut Value, restoration: &Restoration) -> Result<(), String> {
    fn archive(block: &mut Value, restoration: &Restoration) -> Result<(), String> {
        if let Some(details) = block.get_mut("details") {
            archived_pictures(details, restoration)?;
        }
        if let Some(children) = block.get_mut("children").and_then(Value::as_array_mut) {
            for child in children { archive(child, restoration)?; }
        }
        Ok(())
    }
    if let Some(rows) = details.get_mut("nativeTableProperties")
        .and_then(|table| table.get_mut("deletedRows")).and_then(Value::as_array_mut)
    {
        for row in rows { archive(&mut row["table"], restoration)?; }
    }
    let Some(tokens) = details.as_object_mut().and_then(|map| map.remove("archivedDrawingTokens")) else {
        return Ok(());
    };
    let tokens = tokens.as_array().ok_or_else(|| invalid("invalid archived drawing tokens"))?;
    let mut refs = tokens.iter();
    let mut result = Vec::new();
    let Some(inlines) = details.get_mut("inlines").and_then(Value::as_array_mut) else {
        return Err(invalid("archived picture has no inline owner"));
    };
    let mut offset = 0usize;
    for item in inlines.iter() {
        let text = item["text"].as_str().unwrap_or_default();
        if !text.contains('\u{fffc}') {
            offset += text.encode_utf16().count();
            result.push(item.clone());
            continue;
        }
        let mut start = 0;
        for (byte, ch) in text.match_indices('\u{fffc}') {
            if byte > start {
                let mut head = item.clone();
                head["text"] = json!(&text[start..byte]);
                head["start"] = json!(offset);
                offset += text[start..byte].encode_utf16().count();
                head["end"] = json!(offset);
                result.push(head);
            }
            let token = refs.next().and_then(Value::as_str)
                .ok_or_else(|| invalid("archived picture has no token"))?;
            let mut atom = item.clone();
            atom["text"] = json!(ch);
            atom["start"] = json!(offset);
            offset += 1;
            atom["end"] = json!(offset);
            attach_marker(&mut atom, token, restoration)?;
            result.push(atom);
            start = byte + ch.len();
        }
        if start < text.len() {
            let mut tail = item.clone();
            tail["text"] = json!(&text[start..]);
            tail["start"] = json!(offset);
            offset += text[start..].encode_utf16().count();
            tail["end"] = json!(offset);
            result.push(tail);
        }
    }
    if refs.next().is_some() { return Err(invalid("unbound archived picture")); }
    *inlines = result;
    Ok(())
}

pub(crate) fn restore_markers(
    document: &mut StructuredDocument,
    source: &DocModel,
    restoration: &Restoration,
) -> Result<(), String> {
    if restoration.markers.is_empty() && restoration.equations.is_empty() {
        return Ok(());
    }
    let paragraphs = document_story_source::stories(source)
        .iter()
        .flat_map(|story| document_story_source::collect(story).paragraphs)
        .collect::<std::collections::HashMap<_, _>>();
    fn visit(
        blocks: &mut [DocumentBlock],
        note: Option<i64>,
        paragraphs: &std::collections::HashMap<SourceAddress, &duke_pages::ParagraphNode>,
        restoration: &Restoration,
    ) -> Result<(), String> {
        for block in blocks {
            let note = block.note_id.or(note);
            if let BlockDetails::Raw(details) = &mut block.details {
                archived_pictures(details, restoration)?;
            }
            if let Some(paragraph) = block
                .source_refs
                .iter()
                .find_map(|r| paragraphs.get(&SourceAddress::from_ref(r, note)))
            {
                if let Some(source) = paragraph
                    .source_xml
                    .as_deref()
                    .filter(|s| s.contains("shapeRef"))
                {
                    let root = crate::document_format_sidecar::parse_xml(source)?;
                    let mut markers = Vec::<(usize, String)>::new();
                    let mut offset = 0usize;
                    fn walk(
                        node: &crate::document_format_sidecar::Element,
                        offset: &mut usize,
                        markers: &mut Vec<(usize, String)>,
                    ) {
                        if node.name == "t" {
                            if let Some(id) = node.attribute("shapeRef") {
                                markers.push((*offset, id.into()));
                            }
                            if let Some(ids) = node
                                .attribute("shapeRefs")
                                .and_then(|value| serde_json::from_str::<Vec<String>>(value).ok())
                            {
                                for (index, id) in ids.into_iter().enumerate() {
                                    markers.push((*offset + index, id));
                                }
                            }
                            *offset += node.text.encode_utf16().count();
                        } else if ["tab", "ptab", "br", "cr"].contains(&node.name.as_str()) {
                            *offset += 1;
                        } else {
                            for child in &node.children {
                                walk(child, offset, markers);
                            }
                        }
                    }
                    walk(&root, &mut offset, &mut markers);
                    let mut details = block.details.to_json_value();
                    let mut result = Vec::new();
                    let mut position = 0usize;
                    for inline in details
                        .get("inlines")
                        .and_then(Value::as_array)
                        .into_iter()
                        .flatten()
                    {
                        if !matches!(inline["type"].as_str(), Some("text" | "form_field")) {
                            result.push(inline.clone());
                            continue;
                        }
                        let text = inline["text"].as_str().unwrap_or("");
                        let start = inline["start"]
                            .as_u64()
                            .map(|value| value as usize)
                            .unwrap_or(position);
                        let end = start + text.encode_utf16().count();
                        position = end;
                        if start == end {
                            // Note references and source markers can own an empty
                            // text interval even when a drawing/equation is nearby.
                            result.push(inline.clone());
                            continue;
                        }
                        let mut boundaries = vec![start, end];
                        for (offset, _) in &markers {
                            if *offset >= start && *offset < end {
                                boundaries.extend([*offset, *offset + 1]);
                            }
                        }
                        boundaries.sort_unstable();
                        boundaries.dedup();
                        for pair in boundaries.windows(2) {
                            let mut item = inline.clone();
                            item["text"] = json!(
                                slice_utf16(text, pair[0] - start, pair[1] - start)
                                    .ok_or_else(|| invalid("object marker splits a surrogate"))?
                            );
                            item["start"] = json!(pair[0]);
                            item["end"] = json!(pair[1]);
                            if let Some((_, token)) = markers
                                .iter()
                                .find(|(offset, _)| *offset == pair[0] && pair[1] == pair[0] + 1)
                            {
                                attach_marker(&mut item, token, restoration)?;
                            }
                            result.push(item);
                        }
                    }
                    details["inlines"] = json!(result);
                    block.details = BlockDetails::Raw(details);
                }
            }
            visit(&mut block.children, note, paragraphs, restoration)?;
        }
        Ok(())
    }
    visit(&mut document.blocks, None, &paragraphs, restoration)
}

fn attach_marker(item: &mut Value, token: &str, restoration: &Restoration) -> Result<(), String> {
    if let Some(formula) = restoration.equations.get(token) {
        item["documentMathRef"] = formula.clone();
        return Ok(());
    }
    let author = restoration
        .markers
        .get(token)
        .ok_or_else(|| invalid("unknown parser drawing marker"))?;
    let run_id = &author["placement"]["anchor"]["runId"];
    if author.get("data").is_some() {
        item["documentChartRef"] = json!({"version": 1, "chartId": author["id"], "runId": run_id});
    } else if author.get("image").is_some() {
        item["documentImageRef"] = json!({"version": 1, "imageId": author["id"], "runId": run_id,
            "image": author["image"], "metadata": author["metadata"]});
    } else {
        item["documentShapeRef"] = json!({"version": 1, "shapeId": author["id"], "runId": run_id});
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::{contract, marker_atom, native_package, whole_native_author, xml};

    #[test]
    fn drawing_resources_use_opc_name_keys_for_parts_and_types() {
        use std::io::{Cursor, Write};

        use zip::write::FileOptions;
        use zip::ZipWriter;

        let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
        let rel = native_package::REL_NS;
        let links = format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                <Relationship Id="poster" Type="{rel}/image" Target="Media/file%20A.PNG"/>
            </Relationships>"#
        );
        let types = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
            <Override PartName="/WORD/media/file%20a.png" ContentType="image/png"/>
        </Types>"#;
        for (name, data) in [
            ("[Content_Types].xml", types.as_bytes()),
            ("word/_rels/Header.xml.rels", links.as_bytes()),
            ("word/MEDIA/File A.png", &[1u8, 2, 3][..]),
        ] {
            writer
                .start_file(name, FileOptions::<()>::default())
                .expect("open ZIP entry");
            writer.write_all(data).expect("write test entry");
        }
        let source = writer.finish().expect("complete ZIP").into_inner();
        let mut archive = super::DrawingArchive::open(&source).expect("valid drawing package");
        let part = "word/header.xml";
        let owner = xml::parse(&format!(r#"<image xmlns:r="{rel}" r:id="poster"/>"#))
            .expect("valid image reference");
        let relations = super::relations(&mut archive, part).expect("header relationships");
        let package = super::package(&mut archive, part, &owner, &relations)
            .expect("escaped URI and literal ZIP entry address one resource");
        let images = package
            .image_resources()
            .expect("image by current relationship");
        assert_eq!(images.len(), 1, "one referenced image");
        assert_eq!(
            images[0].mime_type.as_deref(),
            Some("image/png"),
            "override MIME"
        );
        assert_eq!(
            images[0].data_base64.as_deref(),
            Some("AQID"),
            "preserve native bytes"
        );
    }

    fn drawing_package() -> native_package::Package {
        native_package::Package {
            version: 1,
            owner_part: "word/document.xml".into(),
            relationships: Vec::new(),
            parts: Vec::new(),
        }
    }

    #[test]
    fn parser_markers_keep_their_namespace_under_strict_and_foreign_prefix_bindings() {
        for namespace in [
            "http://purl.oclc.org/ooxml/wordprocessingml/main",
            "urn:foreign-prefix-binding",
        ] {
            let marker = marker_atom("native-object-7");
            let rendered = format!("<story xmlns:w=\"{namespace}\">{}</story>", marker.render());
            let story = xml::parse(&rendered).expect("the marker is self-contained XML");
            let marker = &story.children[0];
            assert!(
                marker.is(contract::WORD_NS, "t"),
                "an inherited prefix must not change the private marker vocabulary"
            );
            assert_eq!(
                marker.attribute_ns(contract::SOURCE_NS, "shapeRef"),
                Some("native-object-7")
            );
            assert_eq!(marker.text, "\u{fffc}");
        }
    }

    #[test]
    fn strict_and_transitional_drawing_hosts_preserve_geometry_identity_and_lock() {
        for namespace in [
            contract::WP_NS,
            "http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing",
        ] {
            let drawing = xml::parse(&format!(
                r#"<w:drawing xmlns:w="{}" xmlns:wp="{namespace}"
                    xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                    xmlns:foreign="urn:foreign">
                    <wp:inline>
                        <foreign:extent cx="1" cy="1"/>
                        <wp:extent cx="1905000" cy="952500"/>
                        <foreign:docPr id="99" name="Decoy"/>
                        <wp:docPr id="7" name="Native shape" descr="Native description"/>
                        <foreign:cNvGraphicFramePr>
                            <a:graphicFrameLocks noSelect="0"/>
                        </foreign:cNvGraphicFramePr>
                        <wp:cNvGraphicFramePr>
                            <a:graphicFrameLocks noSelect="1"/>
                        </wp:cNvGraphicFramePr>
                    </wp:inline>
                </w:drawing>"#,
                contract::WORD_NS,
            ))
            .expect("drawing fixture must be valid XML");
            let author = whole_native_author(
                &drawing,
                "word/document.xml",
                7,
                Vec::new(),
                &drawing_package(),
                None,
            )
            .expect("both Word drawing namespaces must produce the native author");

            assert_eq!(author["geometry"]["width"], 200.0);
            assert_eq!(author["geometry"]["height"], 100.0);
            assert_eq!(author["name"], "Native shape");
            assert_eq!(author["description"], "Native description");
            assert_eq!(author["selectable"], false);
            assert_eq!(author["placement"]["wrappingStyle"], "inline");
        }
    }

    #[test]
    fn foreign_extent_and_identity_cannot_supply_native_drawing_properties() {
        for (extent_namespace, identity_namespace, expected_error) in [
            ("urn:foreign", contract::WP_NS, "actual extent"),
            (contract::WP_NS, "urn:foreign", "identity"),
        ] {
            let drawing = xml::parse(&format!(
                r#"<w:drawing xmlns:w="{}" xmlns:wp="{}"
                    xmlns:extent="{extent_namespace}" xmlns:identity="{identity_namespace}">
                    <wp:inline>
                        <extent:extent cx="1905000" cy="952500"/>
                        <identity:docPr id="7" name="Native shape"/>
                    </wp:inline>
                </w:drawing>"#,
                contract::WORD_NS,
                contract::WP_NS,
            ))
            .expect("foreign-namespace fixture must be valid XML");
            let error = whole_native_author(
                &drawing,
                "word/document.xml",
                7,
                Vec::new(),
                &drawing_package(),
                None,
            )
            .expect_err("foreign properties must not become native drawing metadata");

            assert!(
                error.contains(expected_error),
                "missing native {expected_error} must identify the rejected property: {error}",
            );
        }
    }
}
