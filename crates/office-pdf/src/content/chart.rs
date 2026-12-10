//! The editable PDF chart data is painted as standard PDF paths and glyphs.

use std::f64::consts::TAU;
use std::fmt::Write;

use lopdf::{Dictionary, Document, ObjectId, dictionary};
use serde::{Deserialize, Serialize};

use super::content_objects::{self, FontStyle, PdfContentObjectSpec};
use crate::PdfError;
use crate::forms::form;

pub(crate) const MAX_CHART_BYTES: usize = 64 * 1024;
const COLORS: [[f64; 3]; 8] = [
    [0.18, 0.36, 0.72],
    [0.87, 0.38, 0.19],
    [0.18, 0.58, 0.44],
    [0.55, 0.35, 0.72],
    [0.75, 0.53, 0.08],
    [0.05, 0.58, 0.68],
    [0.65, 0.31, 0.43],
    [0.28, 0.42, 0.52],
];

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub enum PdfChartKind {
    Column,
    Line,
    Pie,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfChartSeries {
    pub name: String,
    pub values: Vec<f64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub color: Option<[f64; 3]>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct PdfChartSpec {
    pub kind: PdfChartKind,
    pub title: String,
    pub categories: Vec<String>,
    pub series: Vec<PdfChartSeries>,
}

fn label(value: &str, allow_empty: bool) -> bool {
    value.len() <= 256
        && (allow_empty || !value.trim().is_empty())
        && !value.chars().any(char::is_control)
}

impl PdfChartSpec {
    pub(crate) fn validate(&self) -> Result<(), PdfError> {
        if !label(&self.title, true)
            || !(1..=64).contains(&self.categories.len())
            || !(1..=8).contains(&self.series.len())
            || self.categories.iter().any(|name| !label(name, false))
            || matches!(self.kind, PdfChartKind::Pie) && self.series.len() != 1
        {
            return Err(PdfError::Invalid(
                "Invalid editable PDF chart dimensions or kind",
            ));
        }
        for series in &self.series {
            if !label(&series.name, false)
                || series.values.len() != self.categories.len()
                || series
                    .values
                    .iter()
                    .any(|value| !value.is_finite() || value.abs() > 1e12)
                || series
                    .color
                    .is_some_and(|color| color.iter().any(|value| !(0.0..=1.0).contains(value)))
                || matches!(self.kind, PdfChartKind::Pie)
                    && (series.values.iter().any(|value| *value < 0.0)
                        || !series.values.iter().any(|value| *value > 0.0))
            {
                return Err(PdfError::Invalid("Invalid editable PDF chart series"));
            }
        }
        Ok(())
    }
}

#[derive(Clone, Copy)]
struct Frame {
    x: f64,
    y: f64,
    width: f64,
    height: f64,
}

fn paint_color(output: &mut String, [red, green, blue]: [f64; 3], operator: &str) {
    writeln!(output, "{red:.6} {green:.6} {blue:.6} {operator}").expect("write PDF color");
}

fn paint_columns_or_lines(output: &mut String, chart: &PdfChartSpec, frame: Frame) {
    let (low, high) = chart
        .series
        .iter()
        .flat_map(|series| series.values.iter().copied())
        .fold((0.0_f64, 0.0_f64), |(low, high), value| {
            (low.min(value), high.max(value))
        });
    let range = if low == high { 1.0 } else { high - low };
    let position = |value: f64| frame.y + (value - low) / range * frame.height;
    let baseline = position(0.0);
    let left = frame.x;
    let right = left + frame.width;
    let axis = f64::max(0.02, frame.height * 0.01);
    writeln!(
        output,
        "0.45 0.48 0.52 RG {axis:.6} w {left:.6} {baseline:.6} m {right:.6} {baseline:.6} l S"
    )
    .expect("write PDF chart axes");
    let band = frame.width / chart.categories.len() as f64;
    let bar = band * 0.75 / chart.series.len() as f64;
    for (index, series) in chart.series.iter().enumerate() {
        let color = series.color.unwrap_or(COLORS[index % COLORS.len()]);
        let center = |item: usize| left + (item as f64 + 0.5) * band;
        match chart.kind {
            PdfChartKind::Column => {
                paint_color(output, color, "rg");
                for (item, &value) in series.values.iter().enumerate() {
                    let x = center(item) - band * 0.375 + index as f64 * bar;
                    let y = position(value);
                    let bottom = y.min(baseline);
                    let height = (y - baseline).abs();
                    writeln!(output, "{x:.6} {bottom:.6} {bar:.6} {height:.6} re f")
                        .expect("write PDF chart bar");
                }
            }
            PdfChartKind::Line => {
                paint_color(output, color, "RG");
                paint_color(output, color, "rg");
                for (item, &value) in series.values.iter().enumerate() {
                    let x = center(item);
                    let y = position(value);
                    let op = if item == 0 { "m" } else { "l" };
                    writeln!(output, "{x:.6} {y:.6} {op}").expect("write PDF chart line");
                }
                output.push_str("S\n");
                for (item, &value) in series.values.iter().enumerate() {
                    let x = center(item) - axis;
                    let y = position(value) - axis;
                    let marker = axis * 2.0;
                    writeln!(output, "{x:.6} {y:.6} {marker:.6} {marker:.6} re f")
                        .expect("write PDF chart marker");
                }
            }
            PdfChartKind::Pie => {}
        }
    }
}

fn paint_pie(output: &mut String, chart: &PdfChartSpec, frame: Frame) {
    let values = &chart.series[0].values;
    let total: f64 = values.iter().sum();
    let x = frame.x + frame.width * 0.32;
    let y = frame.y + frame.height * 0.5;
    let r = f64::min(frame.width * 0.29, frame.height * 0.48);
    let mut start = TAU / 4.0;
    for (index, &value) in values.iter().enumerate() {
        if value <= 0.0 {
            continue;
        }
        let sweep = TAU * value / total;
        let count = ((sweep * 64.0 / TAU).ceil() as u32).max(1);
        paint_color(output, COLORS[index % COLORS.len()], "rg");
        writeln!(output, "{x:.6} {y:.6} m").expect("write PDF chart center");
        for part in 0..=count {
            let angle = start - sweep * f64::from(part) / f64::from(count);
            let (sin, cos) = angle.sin_cos();
            writeln!(output, "{:.6} {:.6} l", x + r * cos, y + r * sin)
                .expect("write PDF chart slice");
        }
        output.push_str("h f\n");
        start -= sweep;
    }
}

pub(super) fn paint(
    document: &Document,
    page: ObjectId,
    spec: &PdfContentObjectSpec,
    chart: &PdfChartSpec,
    [width, height]: [f64; 2],
    output: &mut String,
    budget: &mut usize,
) -> Result<Dictionary, PdfError> {
    let frame = Frame {
        x: width * 0.1,
        y: height * 0.19,
        width: width * 0.8,
        height: height * 0.65,
    };
    match chart.kind {
        PdfChartKind::Pie => paint_pie(output, chart, frame),
        _ => paint_columns_or_lines(output, chart, frame),
    }

    let mut labels: Vec<(String, f64, f64, f64, f64)> = Vec::new();
    let mut add = |text: &str, x: f64, y: f64, available: f64, nominal: f64| {
        if !text.is_empty() {
            labels.push((text.to_owned(), x, y, available, nominal));
        }
    };
    add(
        &chart.title,
        width * 0.08,
        height * 0.89,
        width * 0.84,
        height * 0.073,
    );
    if chart.kind == PdfChartKind::Pie {
        let row_height = frame.height / chart.categories.len().max(8) as f64;
        for (i, category) in chart.categories.iter().enumerate() {
            let x = width * 0.64;
            let y = frame.y + frame.height - row_height * (i as f64 + 1.0);
            let swatch = row_height * 0.45;
            paint_color(output, COLORS[i % COLORS.len()], "rg");
            writeln!(output, "{x:.6} {y:.6} {swatch:.6} {swatch:.6} re f")
                .expect("write PDF chart legend");
            add(
                category,
                x + swatch * 1.5,
                y,
                width * 0.27 - swatch,
                row_height * 0.55,
            );
        }
    } else {
        let band = frame.width / chart.categories.len() as f64;
        for (i, category) in chart.categories.iter().enumerate() {
            add(
                category,
                frame.x + i as f64 * band,
                height * 0.12,
                band * 0.94,
                height * 0.045,
            );
        }
        let band = frame.width / chart.series.len() as f64;
        for (i, series) in chart.series.iter().enumerate() {
            let x = frame.x + i as f64 * band;
            let y = height * 0.035;
            let swatch = f64::min(height * 0.035, band * 0.2);
            paint_color(output, series.color.unwrap_or(COLORS[i]), "rg");
            writeln!(output, "{x:.6} {y:.6} {swatch:.6} {swatch:.6} re f")
                .expect("write PDF chart legend");
            add(
                &series.name,
                x + swatch * 1.4,
                y,
                band - swatch * 1.6,
                height * 0.045,
            );
        }
    }
    if labels.is_empty() {
        return Ok(Dictionary::new());
    }
    let text: Vec<String> = labels.iter().map(|(text, ..)| text.clone()).collect();
    let font = content_objects::choose_font(document, page, FontStyle::from(spec), &text, budget)?;
    paint_color(output, spec.text_color, "rg");
    for ((line, x, y, available, nominal), encoded) in labels.iter().zip(&font.encoded) {
        let estimate = form::approximate_width(line).max(1.0);
        let size = nominal.min(available / estimate).max(0.0001);
        content_objects::actual_text(output, line);
        content_objects::show_text(output, encoded, *x, *y, size, &font, "OF0", 0.0);
        output.push_str("EMC\n");
    }
    Ok(font.resources())
}
