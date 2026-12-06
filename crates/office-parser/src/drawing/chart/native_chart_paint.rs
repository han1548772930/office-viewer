//! DrawingML paints enter the same typed author model as editor colors.

use super::{boolean, color, css_color, number};
use office_io_common::chart_color::{
    ChartColor, ChartLinearGradient, ChartPathGradient, GradientFlip, GradientFocus, GradientKind,
    GradientPath, GradientPoint, GradientStop, PathGradientKind,
};
use office_io_common::chart_options::{FillPattern, PlotArea};
use office_io_common::chart_xml::{CHART_NS, DRAWING_NS, Node};

#[derive(Default)]
pub(super) struct NativePaint {
    pub color: Option<ChartColor>,
    pub opacity: Option<f64>,
    pub pattern: Option<FillPattern>,
}

fn drawing_child<'a>(node: &'a Node, name: &str) -> Option<&'a Node> {
    node.children
        .iter()
        .find(|child| child.name == name && child.namespace.as_deref() == Some(DRAWING_NS))
}
fn chart_child<'a>(node: &'a Node, name: &str) -> Option<&'a Node> {
    node.children
        .iter()
        .find(|child| child.name == name && child.namespace.as_deref() == Some(CHART_NS))
}
fn chart_value<'a>(node: &'a Node, name: &str) -> Option<&'a str> {
    chart_child(node, name)?
        .attrs
        .get("val")
        .map(String::as_str)
}
fn percentage(value: &str) -> Option<f64> {
    value
        .strip_suffix('%')
        .and_then(|value| number(Some(value)).map(|value| value / 100.0))
        .or_else(|| number(Some(value)).map(|value| value / 100_000.0))
}

fn rectangle(node: &Node) -> Result<GradientFocus, String> {
    let inset = |name: &str| {
        node.attrs
            .get(name)
            .map(|value| {
                percentage(value)
                    .ok_or_else(|| "chart gradient rectangle offset is invalid".to_owned())
            })
            .unwrap_or(Ok(0.0))
    };
    Ok(GradientFocus {
        left: inset("l")?,
        top: inset("t")?,
        right: inset("r")?,
        bottom: inset("b")?,
    })
}

pub(super) fn read(
    shape: Option<&Node>,
    theme: &super::theme::Theme<'_>,
) -> Result<NativePaint, String> {
    let Some(shape) = shape else {
        return Ok(NativePaint::default());
    };
    if drawing_child(shape, "noFill").is_some() {
        return Ok(NativePaint {
            color: Some(ChartColor::from("transparent")),
            ..Default::default()
        });
    }
    if let Some(pattern) = drawing_child(shape, "pattFill") {
        let pattern = FillPattern {
            preset: pattern
                .attrs
                .get("prst")
                .cloned()
                .unwrap_or_else(|| "pct5".into()),
            foreground_color: css_color(color(drawing_child(pattern, "fgClr"), theme))
                .unwrap_or_else(|| "#000000".into()),
            background_color: css_color(color(drawing_child(pattern, "bgClr"), theme))
                .unwrap_or_else(|| "#ffffff".into()),
        };
        pattern.validate()?;
        return Ok(NativePaint {
            color: Some(ChartColor::from(pattern.foreground_color.clone())),
            pattern: Some(pattern),
            opacity: None,
        });
    }
    if let Some(gradient) = drawing_child(shape, "gradFill") {
        let tile_rect = drawing_child(gradient, "tileRect")
            .map(rectangle)
            .transpose()?;
        let flip = gradient
            .attrs
            .get("flip")
            .map(|value| match value.as_str() {
                "none" => Ok(GradientFlip::None),
                "x" => Ok(GradientFlip::X),
                "y" => Ok(GradientFlip::Y),
                "xy" => Ok(GradientFlip::Xy),
                _ => Err("chart gradient tile flip is invalid".to_owned()),
            })
            .transpose()?;
        let list = drawing_child(gradient, "gsLst").ok_or("chart gradient is missing its stops")?;
        let stops = list
            .children
            .iter()
            .filter(|stop| stop.name == "gs" && stop.namespace.as_deref() == Some(DRAWING_NS))
            .map(|stop| {
                Ok(GradientStop {
                    offset: stop
                        .attrs
                        .get("pos")
                        .and_then(|value| percentage(value))
                        .ok_or("chart gradient is missing its stop offset")?,
                    color: css_color(color(Some(stop), theme))
                        .ok_or("chart gradient stop color could not be resolved")?,
                    opacity: None,
                })
            })
            .collect::<Result<Vec<_>, String>>()?;
        if let Some(path) = drawing_child(gradient, "path") {
            if drawing_child(gradient, "lin").is_some() {
                return Err("chart gradient has competing path and linear geometry".into());
            }
            let focus = drawing_child(path, "fillToRect");
            let inset = |name: &str| -> Result<f64, String> {
                focus
                    .and_then(|focus| focus.attrs.get(name))
                    .map(|value| {
                        percentage(value)
                            .ok_or_else(|| "chart gradient focus offset is invalid".to_owned())
                    })
                    .unwrap_or(Ok(0.0))
            };
            let gradient = ChartPathGradient {
                kind: PathGradientKind::Path,
                path: match path
                    .attrs
                    .get("path")
                    .map(String::as_str)
                    .unwrap_or("shape")
                {
                    "circle" => GradientPath::Circle,
                    "rect" => GradientPath::Rect,
                    "shape" => GradientPath::Shape,
                    _ => return Err("chart gradient path is invalid".into()),
                },
                focus: GradientFocus {
                    left: inset("l")?,
                    top: inset("t")?,
                    right: inset("r")?,
                    bottom: inset("b")?,
                },
                stops,
                tile_rect,
                flip,
            };
            gradient.validate()?;
            return Ok(NativePaint {
                color: Some(ChartColor::PathGradient(gradient)),
                ..Default::default()
            });
        }
        let linear =
            drawing_child(gradient, "lin").ok_or("chart gradient has no supported geometry")?;
        let angle = match linear.attrs.get("ang") {
            Some(value) => number(Some(value))
                .filter(|value| (0.0..21_600_000.0).contains(value))
                .ok_or("chart gradient angle is invalid")?,
            None => 0.0,
        } / 60_000.0;
        let angle = angle.to_radians();
        let snap = |value: f64| {
            if value.abs() < 1e-12 {
                0.0
            } else if (value.abs() - 1.0).abs() < 1e-12 {
                value.signum()
            } else {
                value
            }
        };
        let dx = snap(angle.cos());
        let dy = snap(angle.sin());
        let extent = dx.abs() + dy.abs();
        let gradient = ChartLinearGradient {
            kind: GradientKind::Linear,
            start: GradientPoint {
                x: 0.5 - dx * extent / 2.0,
                y: 0.5 - dy * extent / 2.0,
            },
            end: GradientPoint {
                x: 0.5 + dx * extent / 2.0,
                y: 0.5 + dy * extent / 2.0,
            },
            stops,
            tile_rect,
            flip,
            scaled: Some(match linear.attrs.get("scaled") {
                Some(value) => {
                    boolean(Some(value)).ok_or("chart gradient scaled flag is invalid")?
                }
                None => false,
            }),
        };
        gradient.validate()?;
        return Ok(NativePaint {
            color: Some(ChartColor::LinearGradient(gradient)),
            ..Default::default()
        });
    }
    let fill = color(drawing_child(shape, "solidFill"), theme);
    Ok(NativePaint {
        color: fill
            .as_ref()
            .map(|(color, _)| ChartColor::from(color.clone())),
        opacity: fill.map(|(_, opacity)| opacity),
        pattern: None,
    })
}

/// Edge-origin + factor-sized inner layouts share the editor's frame contract.
/// Default-relative or outer layouts require Office's automatic axis geometry.
pub(super) fn plot_area(plot: &Node) -> Result<Option<PlotArea>, String> {
    let Some(layout) =
        chart_child(plot, "layout").and_then(|layout| chart_child(layout, "manualLayout"))
    else {
        return Ok(None);
    };
    if chart_value(layout, "layoutTarget") != Some("inner")
        || chart_value(layout, "xMode") != Some("edge")
        || chart_value(layout, "yMode") != Some("edge")
        || chart_value(layout, "wMode").unwrap_or("factor") != "factor"
        || chart_value(layout, "hMode").unwrap_or("factor") != "factor"
    {
        return Ok(None);
    }
    let (Some(left), Some(top), Some(width), Some(height)) = (
        number(chart_value(layout, "x")),
        number(chart_value(layout, "y")),
        number(chart_value(layout, "w")),
        number(chart_value(layout, "h")),
    ) else {
        return Ok(None);
    };
    let area = PlotArea {
        left,
        top,
        width,
        height,
    };
    area.validate()?;
    Ok(Some(area))
}

pub(super) fn source_differences(root: &Node, mapped_area: bool) -> Vec<String> {
    let mut differences = Vec::new();
    for line in root
        .descendants("ln")
        .into_iter()
        .filter(|line| line.namespace.as_deref() == Some(DRAWING_NS))
    {
        if let Some(pattern) = drawing_child(line, "pattFill") {
            let pattern = FillPattern {
                preset: pattern
                    .attrs
                    .get("prst")
                    .cloned()
                    .unwrap_or_else(|| "pct5".into()),
                foreground_color: "#000000".into(),
                background_color: "#ffffff".into(),
            };
            if pattern.validate().is_err() {
                differences.push("CHART_NATIVE_LINE_PATTERN_INVALID".into());
            }
        }
    }
    if !mapped_area
        && chart_child(root, "chart")
            .and_then(|chart| chart_child(chart, "plotArea"))
            .and_then(|plot| chart_child(plot, "layout"))
            .and_then(|layout| chart_child(layout, "manualLayout"))
            .is_some()
    {
        differences.push("CHART_NATIVE_DEFAULT_RELATIVE_OR_OUTER_LAYOUT".into());
    }
    differences.sort();
    differences.dedup();
    differences
}

#[cfg(test)]
#[path = "native_chart_paint_tests.rs"]
mod tests;
