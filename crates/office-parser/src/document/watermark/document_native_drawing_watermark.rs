//! DrawingML header watermarks use real anchor, content, media and page data.
//! Names/gallery mark intent; all observable geometry and paint must also map.
use super::*;

#[cfg(test)]
#[path = "document_native_drawing_watermark_tests.rs"]
mod tests;

#[path = "document_native_drawing_watermark_text.rs"]
mod text_style;
#[path = "document_native_drawing_watermark_text_layout.rs"]
mod text_layout;
#[path = "document_native_drawing_watermark_text_defaults.rs"]
mod text_defaults;
#[path = "document_native_drawing_watermark_text_content.rs"]
mod text_content;
#[path = "document_native_drawing_watermark_image.rs"]
mod image_style;
#[path = "document_native_drawing_watermark_paint.rs"]
mod shape_paint;

const DRAWING: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const PICTURE: &str = "http://schemas.openxmlformats.org/drawingml/2006/picture";
const STRICT_DRAWING: &str = "http://purl.oclc.org/ooxml/drawingml/main";
const STRICT_PICTURE: &str = "http://purl.oclc.org/ooxml/drawingml/picture";
const STRICT_WORD_DRAWING: &str = "http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing";
const WPS: &str = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
const WORD14: &str = "http://schemas.microsoft.com/office/word/2010/wordml";

fn main(node: &Node, name: &str) -> bool { node.name == name && matches!(node.namespace.as_deref(), Some(DRAWING | STRICT_DRAWING)) }
fn paint(node: &Node, name: &str) -> bool { main(node, name) || node.name == name && node.namespace.as_deref() == Some(WORD14) }
fn wp(node: &Node, name: &str) -> bool { node.name == name && (node.namespace.as_deref() == Some(contract::WORD_DRAWING_NS)
    || node.namespace.as_deref() == Some(STRICT_WORD_DRAWING)) }
fn main_child<'a>(node: &'a Node, name: &str) -> Option<&'a Node> { node.children.iter().find(|node| main(node, name)) }
fn wp_child<'a>(node: &'a Node, name: &str) -> Option<&'a Node> { node.children.iter().find(|node| wp(node, name)) }
fn numeric(node: &Node, name: &str, default: Option<f64>) -> Result<f64, String> {
    node.attribute_ns("", name).map(|value| if ["x","y","cx","cy","lIns","rIns","tIns","bIns","marL","marR","indent","pos","defTabSz","spcCol","tx","ty"].contains(&name) {
        measurement::coordinate(value)
    } else { measurement::decimal(value) }).transpose()?
        .or(default).filter(|value| value.is_finite() && value.abs() <= 1e12).ok_or_else(|| invalid("missingDrawingMeasurement"))
}
fn percentage(node: &Node, name: &str, default: Option<f64>) -> Result<f64, String> {
    node.attribute_ns("", name).map(measurement::percentage).transpose()?.or(default)
        .filter(|value| value.is_finite() && value.abs() <= 100_000.0).ok_or_else(|| invalid("drawingPercentageMeasurement"))
}
pub(super) fn is_drawing(node: &Node) -> bool { word(node, "drawing") }
fn anchor(node: &Node) -> Option<&Node> {
    let anchors = node.children.iter().filter(|node| wp(node, "anchor")).collect::<Vec<_>>();
    if anchors.len() == 1 && node.children.len() == 1 { Some(anchors[0]) } else { None }
}
pub(super) fn identity(node: &Node) -> Option<&str> {
    if !is_drawing(node) { return node.attribute_ns("", "id"); }
    wp_child(anchor(node)?, "docPr")?.attribute_ns("", "id")
}
pub(super) fn named(node: &Node) -> Option<&str> {
    wp_child(anchor(node)?, "docPr")?.attribute_ns("", "name")
}
fn position(node: &Node) -> Result<BTreeMap<String, String>, String> {
    let mut styles = BTreeMap::new();
    if true_value(node.attribute_ns("", "simplePos")) {
        let point = wp_child(node, "simplePos").ok_or_else(|| invalid("drawingSimplePosition"))?;
        for (axis, coordinate) in [("horizontal", "x"), ("vertical", "y")] {
            styles.insert(format!("mso-position-{axis}-relative"), "page".into());
            styles.insert(format!("mso-position-{axis}"), "absolute".into());
            styles.insert(if coordinate == "x" { "margin-left" } else { "margin-top" }.into(), format!("{}px", numeric(point, coordinate, None)? / 9525.0));
        }
        return Ok(styles);
    }
    for (name, axis, margin) in [("positionH", "horizontal", "margin-left"), ("positionV", "vertical", "margin-top")] {
        let position = wp_child(node, name).ok_or_else(|| invalid("drawingPositionMissing"))?;
        let relative = position.attribute_ns("", "relativeFrom").ok_or_else(|| invalid("drawingPositionBaseMissing"))?;
        if !(matches!(relative, "page" | "margin" | "insideMargin" | "outsideMargin") || axis == "horizontal" && matches!(relative, "leftMargin" | "rightMargin" | "column" | "character")
            || axis == "vertical" && matches!(relative, "topMargin" | "bottomMargin" | "paragraph" | "line")) { return Err(invalid("drawingRelativePositionBase")); }
        styles.insert(format!("mso-position-{axis}-relative"), relative.into());
        if position.children.len() != 1 { return Err(invalid("ambiguousDrawingPosition")); }
        let value = &position.children[0];
        if wp(value, "posOffset") {
            let value = measurement::coordinate(&value.text).ok().filter(|value| value.is_finite() && value.abs() / 9525.0 <= 100_000.0).ok_or_else(|| invalid("drawingPositionBudget"))?;
            styles.insert(format!("mso-position-{axis}"), "absolute".into()); styles.insert(margin.into(), format!("{}px", value / 9525.0));
        } else if wp(value, "align") && (matches!(value.text.as_str(),"center"|"inside"|"outside") || axis == "horizontal" && matches!(value.text.as_str(), "left" | "right")
            || axis == "vertical" && matches!(value.text.as_str(), "top" | "bottom")) {
            styles.insert(format!("mso-position-{axis}"), value.text.clone());
        } else { return Err(invalid("drawingAlignmentValue")); }
    }
    Ok(styles)
}
fn color(fill: &Node, theme: Option<&Node>) -> Result<(String, f64), String> {
    if fill.children.len() != 1 { return Err(invalid("ambiguousDrawingSolidFill")); }
    let palette = text_style::theme_colors(theme)?;
    office_io_common::drawingml_color::resolve_color(&fill.children[0], |key| palette.get(key).map(String::as_str))
        .map_err(|error| invalid(&format!("drawingTextColorTransform; {error}")))
}
fn rotation(properties: &Node) -> Result<f64, String> {
    let Some(transform) = main_child(properties, "xfrm") else { return Ok(0.0); };
    Ok(numeric(transform, "rot", Some(0.0))? / 60_000.0)
}
fn flips(properties: &Node, profile: &mut Value) -> Result<(),String> {
    if let Some(transform) = main_child(properties,"xfrm") {
        for (native,field) in [("flipH","flipX"),("flipV","flipY")] {
            if let Some(value) = transform.attribute_ns("",native) {
                if !true_value(Some(value)) && !false_value(Some(value)) { return Err(invalid("drawingWatermarkFlipValue")); }
                if true_value(Some(value)) { profile[field] = json!(true); }
            }
        }
    }
    Ok(())
}
pub(super) fn content<R: Read + Seek>(archive: &mut ZipArchive<R>, names: &Names, part: &str, shape: &Shape<'_>, theme: Option<&Node>, styles: Option<&Node>, default_tab_stop: f64) -> Result<Content, String> {
    compatibility::prove(shape)?;
    let anchor = anchor(shape.native).ok_or_else(|| invalid("nativeWatermarkNeedsOneFloatingDrawing"))?;
    if wp_child(anchor, "wrapNone").is_none() || anchor.children.iter().any(|node| wp(node, "wrapSquare") || wp(node, "wrapTight") || wp(node, "wrapThrough") || wp(node, "wrapTopAndBottom")) { return Err(invalid("drawingWatermarkWrapChangesBody")); }
    if wp_child(anchor, "docPr").is_some_and(|node| true_value(node.attribute_ns("", "hidden"))) { return Err(invalid("drawingHiddenWatermark")); }
    // effectExtent is a cached layout envelope. Actual alpha effects are
    // evaluated by the shared painter and never applied a second time here.
    if let Some(effect) = wp_child(anchor, "effectExtent") { for side in ["l", "t", "r", "b"] {
        if !(0.0..=1e9).contains(&numeric(effect, side, Some(0.0))?) { return Err(invalid("drawingWatermarkEffectExtent")); }
    } }
    let extent = wp_child(anchor, "extent").ok_or_else(|| invalid("drawingExtentMissing"))?;
    let width = numeric(extent, "cx", None)? / 9525.0; let height = numeric(extent, "cy", None)? / 9525.0;
    if !(1.0..=100_000.0).contains(&width) || !(1.0..=100_000.0).contains(&height) { return Err(invalid("drawingExtentBudget")); }
    let position = Some(position(anchor)?);
    let layer = if true_value(anchor.attribute_ns("", "behindDoc")) { "behindText" } else { "inFrontOfText" };
    let graphic = main_child(anchor, "graphic").and_then(|node| main_child(node, "graphicData")).ok_or_else(|| invalid("drawingGraphicDataMissing"))?;
    if graphic.children.len() != 1 { return Err(invalid("drawingMultipleWatermarkObjects")); }
    let object = &graphic.children[0];
    let palette = text_style::theme_colors(theme)?;
    let relations = names.relationships(archive, part)?;
    let mut resources = BTreeMap::<String, (Value, Vec<u8>)>::new();
    let mut resource_bytes = 0usize;
    let mut resolve_media = |id: &str| -> Result<Value, String> {
        if let Some((resource, _)) = resources.get(id) { return Ok(resource.clone()); }
        if resources.len() >= 1000 { return Err(invalid("drawingWatermarkPaintMediaBudget")); }
        let candidates = relations.iter().filter(|relation| relation.id == id && opc::relationship_is(&relation.kind, "image") && !relation.external).collect::<Vec<_>>();
        let [relation] = candidates.as_slice() else { return Err(invalid("drawingAmbiguousWatermarkMedia")); };
        let remaining = (64 * 1024 * 1024usize).checked_sub(resource_bytes).filter(|value| *value > 0).ok_or_else(|| invalid("drawingWatermarkPaintMediaBudget"))?;
        let bytes = names.bytes(archive, &opc::resolve_target(part, &relation.target)?, MAX_IMAGE.min(remaining))?.ok_or_else(|| invalid("drawingWatermarkMediaMissing"))?;
        resource_bytes = resource_bytes.checked_add(bytes.len()).filter(|value| *value <= 64 * 1024 * 1024).ok_or_else(|| invalid("drawingWatermarkPaintMediaBudget"))?;
        let (mime, width, height) = image_dimensions(&bytes)?; let signature = media_fingerprint(&bytes);
        let resource = json!({"id":format!("native-watermark-{signature}"),"name":named(shape.native).unwrap_or("Word watermark"),
            "mimeType":mime,"source":format!("data:{mime};base64,{}", opc::encode_resource(&bytes)),"width":width,"height":height,"byteLength":bytes.len()});
        resources.insert(id.into(), (resource.clone(), bytes)); Ok(resource)
    };
    if object.name == "pic" && matches!(object.namespace.as_deref(), Some(PICTURE | STRICT_PICTURE)) {
        let picture_namespace = object.namespace.as_deref().ok_or_else(|| invalid("drawingPictureNamespace"))?;
        if graphic.attribute_ns("", "uri") != Some(picture_namespace) { return Err(invalid("drawingPictureGraphicNamespace")); }
        let properties = child(object, picture_namespace, "spPr").ok_or_else(|| invalid("drawingPictureProperties"))?;
        let rotate = rotation(properties)?;
        let paint = shape_paint::shape(properties, &palette, &mut resolve_media)?;
        let fill = child(object, picture_namespace, "blipFill").ok_or_else(|| invalid("drawingPictureFill"))?;
        let blip = main_child(fill, "blip").ok_or_else(|| invalid("drawingPictureBlip"))?;
        let relationship = relationship_attribute(blip, "embed").ok_or_else(|| invalid("drawingPictureRelationship"))?;
        if relationship_attribute(blip, "link").is_some() { return Err(invalid("drawingExternalWatermarkImage")); }
        let mut alpha = 1.0;
        for effect in &blip.children {
            if main(effect, "alphaModFix") { alpha *= percentage(effect, "amt", None)?; }
            else { return Err(invalid("drawingPictureEffect")); }
        }
        if !(0.0..=1.0).contains(&alpha) { return Err(invalid("drawingPictureAlphaRange")); }
        let resource = resolve_media(relationship)?; drop(resolve_media);
        let bytes = &resources.get(relationship).ok_or_else(|| invalid("drawingWatermarkMediaOwner"))?.1;
        let signature = media_fingerprint(bytes);
        let mut profile = json!({ "x":0.0, "y":0.0, "repeat":false, "spacingX":0.0, "spacingY":0.0, "rotate":rotate, "opacity":alpha,
            "url":resource["source"], "width":width, "height":height, "maintainAspectRatio":false,
            "originRatio":resource["width"].as_f64().ok_or_else(|| invalid("drawingWatermarkMediaWidth"))?/resource["height"].as_f64().ok_or_else(|| invalid("drawingWatermarkMediaHeight"))?, "resource":resource });
        if let Some(paint) = paint { profile["shape"] = paint; }
        image_style::fill(fill,bytes,&mut profile)?; flips(properties,&mut profile)?;
        return Ok(Content { profile, kind:"image", relationship:relationship.into(), media_signature:paint_signature(&signature, &resources), width, height, rotate, layer, position });
    }
    let (properties, body, body_properties) = if object.name == "wsp" && object.namespace.as_deref() == Some(WPS) {
        if graphic.attribute_ns("", "uri") != Some(WPS) { return Err(invalid("drawingWordArtGraphicNamespace")); }
        (child(object, WPS, "spPr"), child(object, WPS, "txbx").and_then(|node| node.children.iter().find(|node| word(node, "txbxContent"))), child(object, WPS, "bodyPr"))
    } else if main(object, "sp") {
        let body = main_child(object, "txBody"); (main_child(object, "spPr"), body, body.and_then(|node| main_child(node, "bodyPr")))
    } else { return Err(invalid("drawingWatermarkObjectUnmapped")); };
    let properties = properties.ok_or_else(|| invalid("drawingWordArtProperties"))?;
    let rotate = rotation(properties)?;
    let paint = shape_paint::shape(properties, &palette, &mut resolve_media)?;
    let (mut profile, signature) = text_content::profile(properties, object, body.ok_or_else(|| invalid("drawingWordArtText"))?,
        body_properties.ok_or_else(|| invalid("drawingWordArtBodyProperties"))?, theme, styles, width, height, default_tab_stop, &palette, &mut resolve_media)?;
    drop(resolve_media);
    if let Some(paint) = paint { profile["shape"] = paint; }
    for (key, value) in [("x", 0.0), ("y", 0.0), ("spacingX", 0.0), ("spacingY", 0.0), ("rotate", rotate)] { profile[key] = json!(value); }
    profile["repeat"] = json!(false);
    flips(properties,&mut profile)?;
    Ok(Content { profile, kind:"text", relationship:"native-drawing-text".into(), media_signature:paint_signature(&signature, &resources), width, height, rotate, layer, position })
}

fn paint_signature(base: &str, resources: &BTreeMap<String, (Value, Vec<u8>)>) -> String {
    if resources.is_empty() { return base.into(); }
    let mut value = base.to_owned();
    for (id, (_, bytes)) in resources { value.push('\0'); value.push_str(id); value.push('\0'); value.push_str(&media_fingerprint(bytes)); }
    media_fingerprint(value.as_bytes())
}
