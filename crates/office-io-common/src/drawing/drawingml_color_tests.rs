//! Deferred native paint contracts, including asymmetric tint and transform
//! order. These expected values are algorithm contracts, not Office acceptance.
use super::*;

fn source(choice: &str, operations: &str) -> Node {
    chart_xml::parse(&format!(
        "<a:{choice} xmlns:a=\"{}\">{operations}</a:{}>",
        chart_xml::DRAWING_NS,
        choice.split_whitespace().next().unwrap()
    ))
    .unwrap()
}
fn color(choice: &str, operations: &str) -> (String, f64) {
    resolve_color(&source(choice, operations), |_| None).unwrap()
}

#[test]
fn asymmetric_tint_and_shade_retain_the_declared_share_of_input_color() {
    for (operation, expected) in [("tint", "#ffe6e6"), ("shade", "#1a0000")] {
        assert_eq!(
            color(
                "srgbClr val=\"ff0000\"",
                &format!("<a:{operation} val=\"10000\"/>")
            )
            .0,
            expected
        );
        assert_eq!(
            color(
                "srgbClr val=\"ff0000\"",
                &format!("<a:{operation} val=\"10%\"/>")
            )
            .0,
            expected
        );
    }
}
#[test]
fn channels_and_alpha_are_clamped_between_operations_before_the_next_transform() {
    assert_eq!(
        color(
            "srgbClr val=\"800000\"",
            "<a:redOff val=\"100000\"/><a:shade val=\"50000\"/>"
        )
        .0,
        "#800000"
    );
    assert_eq!(
        color(
            "srgbClr val=\"800000\"",
            "<a:shade val=\"50000\"/><a:redOff val=\"100000\"/>"
        )
        .0,
        "#ff0000"
    );
    assert_eq!(
        color(
            "srgbClr val=\"800000\"",
            "<a:alpha val=\"20000\"/><a:alphaOff val=\"-50000\"/><a:alphaOff val=\"50000\"/>"
        )
        .1,
        0.5
    );
}
#[test]
fn luminance_and_saturation_change_hsl_components_instead_of_multiplying_rgb() {
    for (operations, expected) in [
        ("<a:lumMod val=\"50000\"/>", "#800000"),
        ("<a:lumOff val=\"25000\"/>", "#ff8080"),
        ("<a:sat val=\"0\"/>", "#808080"),
        ("<a:satMod val=\"50000\"/>", "#bf4040"),
        ("<a:satOff val=\"-100000\"/>", "#808080"),
    ] {
        assert_eq!(
            color("srgbClr val=\"ff0000\"", operations).0,
            expected,
            "{operations}"
        );
    }
}
#[test]
fn hue_angle_modulation_offset_and_complement_preserve_lightness_and_saturation() {
    for (operations, expected) in [
        ("<a:hue val=\"7200000\"/>", "#00ff00"),
        ("<a:hueOff val=\"14400000\"/>", "#0000ff"),
        ("<a:comp/>", "#00ffff"),
        ("<a:hueOff val=\"-7200000\"/>", "#0000ff"),
    ] {
        assert_eq!(
            color("srgbClr val=\"ff0000\"", operations).0,
            expected,
            "{operations}"
        );
    }
    assert_eq!(
        color("srgbClr val=\"00ff00\"", "<a:hueMod val=\"150000\"/>").0,
        "#00ffff"
    );
}
#[test]
fn primary_channel_set_modulation_and_offsets_use_independent_components() {
    assert_eq!(
        color(
            "srgbClr val=\"123456\"",
            "<a:red val=\"50000\"/><a:greenMod val=\"50000\"/><a:blueOff val=\"10000\"/>"
        )
        .0,
        "#801a70"
    );
    assert_eq!(
        color(
            "srgbClr val=\"123456\"",
            "<a:redMod val=\"200000\"/><a:greenOff val=\"-100000\"/><a:blue val=\"100%\"/>"
        )
        .0,
        "#2400ff"
    );
}
#[test]
fn hsl_scrgb_and_preset_color_choices_resolve_into_the_same_srgb_output() {
    assert_eq!(
        color("hslClr hue=\"14400000\" sat=\"100%\" lum=\"50%\"", "").0,
        "#0000ff"
    );
    assert_eq!(
        color("scrgbClr r=\"50000\" g=\"50%\" b=\"50000\"", "").0,
        "#bcbcbc"
    );
    assert_eq!(color("prstClr val=\"ltSkyBlue\"", "").0, "#87cefa");
    assert_eq!(color("prstClr val=\"dkRed\"", "").0, "#8b0000");
    assert_eq!(color("prstClr val=\"medPurple\"", "").0, "#9370db");
}
#[test]
fn inverse_and_gamma_transforms_have_real_ordered_effects_and_reversible_gamma_pairs() {
    assert_eq!(color("srgbClr val=\"204060\"", "<a:inv/>").0, "#dfbf9f");
    assert_eq!(
        color("srgbClr val=\"204060\"", "<a:invGamma/><a:gamma/>").0,
        "#204060"
    );
    assert_eq!(color("srgbClr val=\"ff0000\"", "<a:gray/>").0, "#383838");
    assert_ne!(color("srgbClr val=\"204060\"", "<a:gamma/>").0, "#204060");
}
#[test]
fn theme_bindings_accept_plain_and_prefixed_hex_and_preserve_fractional_palette_alpha() {
    let node = source("schemeClr val=\"tx1\"", "<a:tint val=\"25000\"/>");
    for value in ["204060", "#204060"] {
        assert_eq!(
            resolve_color(&node, |key| (key == "dk1").then_some(value))
                .unwrap()
                .0,
            "#c7cfd7"
        );
    }
    let node = source("schemeClr val=\"phClr\"", "<a:alphaMod val=\"50000\"/>");
    let (rgb, alpha) = resolve_color(&node, |key| {
        (key == "phClr").then_some("rgba(32, 64, 96, 0.4)")
    })
    .unwrap();
    assert_eq!(rgb, "#204060");
    assert!(
        (alpha - 0.2).abs() <= f64::from(f32::EPSILON),
        "the CSS parser stores f32 alpha; native transforms must retain its fractional precision"
    );
}
#[test]
fn strict_and_word14_namespaces_keep_the_same_percentages_without_ignoring_foreign_attributes() {
    for namespace in [chart_xml::DRAWING_NS, STRICT_DRAWING_NS] {
        let node = chart_xml::parse(&format!("<c:srgbClr xmlns:c=\"{namespace}\" val=\"ff0000\"><c:shade val=\"25%\"/><c:alpha val=\"50000\"/></c:srgbClr>")).unwrap();
        assert_eq!(
            resolve_color(&node, |_| None).unwrap(),
            ("#400000".into(), 0.5)
        );
    }
    let node = chart_xml::parse(&format!("<w14:srgbClr xmlns:w14=\"{WORD14_NS}\" w14:val=\"ff0000\"><w14:shade w14:val=\"25000\"/></w14:srgbClr>")).unwrap();
    assert_eq!(resolve_color(&node, |_| None).unwrap().0, "#400000");
    let node = chart_xml::parse(&format!(
        "<a:srgbClr xmlns:a=\"{}\" xmlns:x=\"urn:unknown\" x:val=\"ff0000\"/>",
        chart_xml::DRAWING_NS
    ))
    .unwrap();
    assert!(resolve_color(&node, |_| None).is_err());
}
#[test]
fn unknown_malformed_ambiguous_and_over_budget_transforms_never_publish_guessed_paint() {
    for operations in [
        "<a:unknown val=\"1\"/>",
        "<a:shade val=\"-1\"/>",
        "<a:alpha val=\"200000\"/>",
        "<a:lumMod val=\"NaN\"/>",
        "<a:redOff/>",
        "<a:gamma><a:inv/></a:gamma>",
        "<x:tint xmlns:x=\"urn:foreign\" val=\"50000\"/>",
    ] {
        let error =
            resolve_color(&source("srgbClr val=\"123456\"", operations), |_| None).unwrap_err();
        assert!(error.starts_with("DRAWINGML_COLOR_INVALID:"));
    }
    assert!(resolve_color(
        &source("srgbClr val=\"123456\"", &"<a:inv/>".repeat(65)),
        |_| None
    )
    .is_err());
    let node = chart_xml::parse(&format!(
        "<w14:srgbClr xmlns:w14=\"{WORD14_NS}\" val=\"123456\" w14:val=\"ffffff\"/>"
    ))
    .unwrap();
    assert!(resolve_color(&node, |_| None).is_err());
}
