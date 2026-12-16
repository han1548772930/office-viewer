//! Native effects on shape properties shared by worksheet and Word drawings.

use std::collections::BTreeMap;

use serde_json::{Value, json};

use crate::chart_xml::{self, Node};
use crate::conditional_format_xml::Element;
use crate::drawingml_shape_paint;

const UNRESOLVED: &str = "SHEET_SHAPE_NATIVE_EFFECT_SOURCE";

pub(super) fn read(properties: &Element, unresolved: &mut Vec<String>) -> Option<Value> {
    let mut lists = properties
        .children
        .iter()
        .filter(|node| super::main(node, "effectLst"));
    let list = lists.next();
    let has = |name| {
        properties
            .children
            .iter()
            .any(|node| super::main(node, name))
    };
    // A graph and a list are alternative compositions. Never publish one chosen
    // arbitrarily. Independent 3D properties remain in the original XML.
    if lists.next().is_some() || has("effectDag") {
        unresolved.push(UNRESOLVED.into());
        return None;
    }
    let effects = list.map_or(Ok(None), read_list);
    if effects.is_err() || has("scene3d") || has("sp3d") {
        unresolved.push(UNRESOLVED.into());
    }
    effects.ok().flatten()
}

fn read_list(list: &Element) -> Result<Option<Value>, String> {
    if list.children.is_empty() {
        return Ok(None);
    }
    if list
        .children
        .iter()
        .any(|effect| !super::main(effect, &effect.name))
    {
        return Err("non-DrawingML effect".into());
    }
    // Adapt only the effect subtree. The bounded XML reader restores inherited
    // namespaces without copying the shape's geometry, text or media.
    let properties = Node {
        children: vec![chart_xml::parse(&list.render())?],
        ..Node::default()
    };
    let Some(effects) = drawingml_shape_paint::effects(&properties, &BTreeMap::new())? else {
        return Err("unrecognized native effect".into());
    };
    let mut paint = json!({});
    paint["effects"] = effects;
    drawingml_shape_paint::validate(&paint, false)?;
    Ok(Some(paint["effects"].take()))
}

#[cfg(test)]
mod tests {
    use std::collections::BTreeMap;

    use serde_json::json;

    use crate::conditional_format_xml as xml;
    use crate::sheet_shape::{self, DRAWING_NS, MAIN_NS, Shape, native};

    fn imported(effects: &str) -> Shape {
        let source = format!(
            r#"<xdr:absoluteAnchor xmlns:xdr="{DRAWING_NS}" xmlns:a="{MAIN_NS}" xmlns:v="urn:vendor">
                <xdr:sp>
                    <xdr:nvSpPr><xdr:cNvPr id="1" name="Native"/></xdr:nvSpPr>
                    <xdr:spPr>
                        <a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/></a:xfrm>
                        <a:prstGeom prst="rect"/><a:noFill/>{effects}
                    </xdr:spPr>
                </xdr:sp>
            </xdr:absoluteAnchor>"#
        );
        let anchor = xml::parse(&source).expect("parse native shape fixture");
        native::read(&anchor, "sheet", Vec::new(), &BTreeMap::new()).expect("read shape")
    }

    #[test]
    fn native_shadow_can_be_edited_without_losing_other_effects() {
        let mut shape = imported(concat!(
            r#"<a:effectLst><a:glow rad="9525"><a:srgbClr val="112233"/></a:glow>"#,
            r#"<a:outerShdw sx="40%" kx="-30000" ky="30000" rotWithShape="0">"#,
            r#"<a:srgbClr val="224466"><a:alpha val="50000"/></a:srgbClr>"#,
            "</a:outerShdw></a:effectLst>"
        ));
        let source = &shape.metadata.as_ref().expect("native metadata")["officeShapeSource"];
        assert_eq!(source["unresolved"], json!([]));
        let data = shape.shape_data.as_mut().expect("shape appearance");
        let shadow = &mut data["effects"]["shadow"];
        assert_eq!(shadow["scaleX"], 0.4);
        assert_eq!(shadow["scaleY"], 1.0);
        assert_eq!(shadow["skewX"], -0.5);
        assert_eq!(shadow["skewY"], 0.5);
        assert_eq!(shadow["rotateWithShape"], false);
        assert_eq!(shadow["opacity"], 0.5);
        shadow["scaleY"] = json!(0.75);
        let saved = sheet_shape::write(&shape, 1, &BTreeMap::new()).expect("save shadow edit");
        let root = xml::parse(&saved.anchor).expect("reopen native drawing");
        let outer = &root.descendants("outerShdw")[0];
        assert_eq!(outer.attribute_ns("", "sy"), Some("75000"));
        assert_eq!(outer.attribute_ns("", "sx"), Some("40%"));
        assert_eq!(
            root.descendants("glow")[0].attribute_ns("", "rad"),
            Some("9525")
        );
    }

    #[test]
    fn unsupported_or_ambiguous_effects_replay_with_diagnostics() {
        for effects in [
            "<a:effectLst><v:softEdge rad=\"9525\"/></a:effectLst>",
            "<a:effectLst><a:softEdge rad=\"-1\"/></a:effectLst>",
            "<a:effectLst><a:softEdge rad=\"9525\"/></a:effectLst><a:effectDag/>",
            "<a:effectLst><a:glow><a:schemeClr val=\"accent1\"/></a:glow></a:effectLst>",
        ] {
            let shape = imported(effects);
            let data = shape.shape_data.as_ref().expect("native appearance");
            assert!(
                data.get("effects").is_none(),
                "cannot guess effects for {effects}"
            );
            let source = &shape.metadata.as_ref().expect("native metadata")["officeShapeSource"];
            assert_eq!(source["unresolved"], json!([super::UNRESOLVED]));
            let saved = sheet_shape::write(&shape, 1, &BTreeMap::new()).expect("replay XML");
            assert!(
                saved.anchor.contains(effects),
                "retain native effect XML for {effects}"
            );
        }
    }
}
