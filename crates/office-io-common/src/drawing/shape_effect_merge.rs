//! Incremental DrawingML effect updates for native spreadsheet and document shapes.
use crate::conditional_format_xml::Element;
use crate::sheet_shape::MAIN_NS;
use serde_json::Value;

fn replace_properties(target: &mut Element, generated: &Element, names: &[&str]) {
    target.replace_children(
        |node| names.contains(&node.name.as_str()) && node.namespace == MAIN_NS,
        generated
            .children
            .iter()
            .filter(|node| names.contains(&node.name.as_str()) && node.namespace == MAIN_NS)
            .cloned()
            .collect(),
    );
}

/// Keep theme colours, unedited adjustment precision and vendor children of a
/// native effect. Replacing the entire node is necessary only for a kind change.
fn merge_effect_properties(
    target: &mut Element,
    generated: &Element,
    names: &[&str],
    before: &Value,
    after: &Value,
) {
    let selected =
        |node: &Element| node.namespace == MAIN_NS && names.contains(&node.name.as_str());
    let mut nodes = generated.children.iter().filter(|node| selected(node));
    let next = nodes.next();
    let sole =
        nodes.next().is_none() && target.children.iter().filter(|node| selected(node)).count() == 1;
    let Some(next) = next.filter(|_| sole && before.is_object() && after.is_object()) else {
        replace_properties(target, generated, names);
        return;
    };
    let Some(current) = target
        .children
        .iter_mut()
        .find(|node| node.is(MAIN_NS, &next.name))
    else {
        replace_properties(target, generated, names);
        return;
    };
    for (field, attr) in [
        ("distance", "dist"),
        ("direction", "dir"),
        ("angle", "dir"),
        ("radius", "rad"),
        ("blur", "blurRad"),
        ("scaleX", "sx"),
        ("scaleY", "sy"),
        ("skewX", "kx"),
        ("skewY", "ky"),
        ("alignment", "algn"),
        ("rotateWithShape", "rotWithShape"),
        ("preset", "prst"),
        ("startAlpha", "stA"),
        ("endAlpha", "endA"),
        ("startPosition", "stPos"),
        ("endPosition", "endPos"),
        ("fadeDirection", "fadeDir"),
        ("z", "z"),
        ("depth", "extrusionH"),
        ("contourWidth", "contourW"),
        ("material", "prstMaterial"),
    ] {
        if before.get(field) != after.get(field) {
            if let Some(value) = next.attribute_ns("", attr) {
                current.set_attr(attr, value);
            } else {
                current.remove_attr(attr);
            }
        }
    }
    for (field, child) in [
        ("camera", "camera"),
        ("light", "lightRig"),
        ("backdrop", "backdrop"),
        ("topBevel", "bevelT"),
        ("bottomBevel", "bevelB"),
        ("extrusionColor", "extrusionClr"),
        ("contourColor", "contourClr"),
    ] {
        if before.get(field) != after.get(field) {
            replace_properties(current, next, &[child]);
        }
    }
    let colors = [
        "scrgbClr",
        "srgbClr",
        "hslClr",
        "sysClr",
        "schemeClr",
        "prstClr",
    ];
    if before.get("color") != after.get("color") {
        replace_properties(current, next, &colors);
    } else if before.get("opacity") != after.get("opacity") {
        let color =
            |node: &Element| node.namespace == MAIN_NS && colors.contains(&node.name.as_str());
        if let (Some(native), Some(projected)) = (
            current.children.iter_mut().find(|node| color(node)),
            next.children.iter().find(|node| color(node)),
        ) {
            replace_properties(native, projected, &["alpha", "alphaOff", "alphaMod"]);
        } else {
            replace_properties(current, next, &colors);
        }
    }
    if current.name == "scene3d" {
        current.order_children(&["camera", "lightRig", "backdrop", "extLst"]);
    } else if current.name == "sp3d" {
        current.order_children(&["bevelT", "bevelB", "extrusionClr", "contourClr", "extLst"]);
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::conditional_format_xml as xml;
    use serde_json::json;

    #[test]
    fn changing_glow_opacity_preserves_the_theme_and_native_tint() {
        let properties = |color: &str| {
            xml::parse(&format!(
                r#"<spPr xmlns:a="{MAIN_NS}"><a:effectLst><a:glow rad="789">{color}</a:glow></a:effectLst></spPr>"#
            )).expect("native shape")
        };
        let mut source = properties(
            r#"<a:schemeClr val="accent3"><a:tint val="85000"/><a:alphaMod val="30000"/></a:schemeClr>"#,
        );
        let generated = properties(r#"<a:srgbClr val="aabbcc"><a:alpha val="70000"/></a:srgbClr>"#);
        merge(
            &mut source,
            &generated,
            &json!({"glow":{"opacity":0.3}}),
            &json!({"glow":{"opacity":0.7}}),
        );
        let output = source.render();
        for expected in ["accent3", "85000", "70000", "789"] {
            assert!(output.contains(expected));
        }
        assert!(!output.contains("alphaMod") && !output.contains("aabbcc"));
    }
}

/// Preserve native camera, bevel and effect extensions outside the edited family.
pub fn merge(target: &mut Element, generated: &Element, before: &Value, after: &Value) {
    if before == after {
        return;
    }
    for (field, node) in [("scene3d", "scene3d"), ("shape3d", "sp3d")] {
        if before.get(field) != after.get(field) {
            merge_effect_properties(target, generated, &[node], &before[field], &after[field]);
        }
    }
    let families: [(&str, &[&str]); 4] = [
        ("shadow", &["innerShdw", "outerShdw", "prstShdw"]),
        ("glow", &["glow"]),
        ("reflection", &["reflection"]),
        ("softEdge", &["softEdge"]),
    ];
    if before.get("list") != after.get("list") || before.get("graph") != after.get("graph") {
        replace_properties(target, generated, &["effectLst", "effectDag"]);
        return;
    }
    if !families
        .iter()
        .any(|(key, _)| before.get(*key) != after.get(*key))
    {
        return;
    }
    let effect_list = |node: &Element| node.is(MAIN_NS, "effectLst");
    let Some(current) = target.children.iter_mut().find(|node| effect_list(node)) else {
        replace_properties(target, generated, &["effectLst", "effectDag"]);
        return;
    };
    let next = generated.children.iter().find(|node| effect_list(node));
    for (key, names) in families {
        if before.get(key) == after.get(key) {
            continue;
        }
        if let Some(list) = next {
            merge_effect_properties(current, list, names, &before[key], &after[key]);
        } else {
            current.replace_children(
                |node| names.contains(&node.name.as_str()) && node.namespace == MAIN_NS,
                Vec::new(),
            );
        }
    }
    if current.children.is_empty() {
        target.replace_children(effect_list, Vec::new());
    } else {
        current.order_children(&[
            "blur",
            "fillOverlay",
            "glow",
            "innerShdw",
            "outerShdw",
            "prstShdw",
            "reflection",
            "softEdge",
            "extLst",
        ]);
    }
}
