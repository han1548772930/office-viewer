//! Stroke properties for editable PDF vector dividers.
use std::fmt::Write;

use lopdf::{Dictionary, Document, Object, dictionary};
use serde::{Deserialize, Serialize};

use crate::document::page_tree::PdfError;

const MAX_DASH_ENTRIES: usize = 32;
const MAX_STYLE_NUMBER: f64 = 1e6;

/// PDF line-cap style for a vector divider.
#[derive(Debug, Default, Clone, Copy, PartialEq, Eq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub enum PdfDividerLineCap {
    #[default]
    Butt = 0,
    Round = 1,
    Square = 2,
}

/// PDF line-join style for a vector divider.
#[derive(Debug, Default, Clone, Copy, PartialEq, Eq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub enum PdfDividerLineJoin {
    #[default]
    Miter = 0,
    Round = 1,
    Bevel = 2,
}

/// Styling for the divider's native stroke. Distances are physical PDF points.
#[derive(Debug, Clone, PartialEq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields, default)]
#[non_exhaustive]
pub struct PdfDividerStrokeStyle {
    pub opacity: f64,
    pub dash: Vec<f64>,
    pub dash_phase: f64,
    pub line_cap: PdfDividerLineCap,
    pub line_join: PdfDividerLineJoin,
    pub miter_limit: f64,
}

impl Default for PdfDividerStrokeStyle {
    fn default() -> Self {
        Self {
            opacity: 1.0,
            dash: Vec::new(),
            dash_phase: 0.0,
            line_cap: PdfDividerLineCap::Butt,
            line_join: PdfDividerLineJoin::Miter,
            miter_limit: 10.0,
        }
    }
}

impl PdfDividerStrokeStyle {
    pub(crate) fn validate(&self) -> Result<(), PdfError> {
        if !(0.0..=1.0).contains(&self.opacity)
            || !(0.0..=MAX_STYLE_NUMBER).contains(&self.dash_phase)
            || !(1.0..=MAX_STYLE_NUMBER).contains(&self.miter_limit)
            || self.dash.len() > MAX_DASH_ENTRIES
            || self
                .dash
                .iter()
                .any(|n| !(0.0..=MAX_STYLE_NUMBER).contains(n))
            || !self.dash.is_empty() && self.dash.iter().all(|n| *n == 0.0)
        {
            return Err(PdfError::Invalid("Invalid PDF divider stroke style"));
        }
        Ok(())
    }

    pub(crate) fn read(document: &Document, owner: &Dictionary) -> Result<Option<Self>, PdfError> {
        if !owner.has(b"DividerStyle") {
            return Ok(None);
        }
        let dictionary = owner.get_deref(b"DividerStyle", document)?.as_dict()?;
        let number = |key: &[u8]| dictionary.get_deref(key, document)?.as_float_f64();
        let dash = dictionary.get_deref(b"Dash", document)?.as_array()?;
        if dash.len() > MAX_DASH_ENTRIES {
            return Err(PdfError::Limit);
        }
        let line_cap = match dictionary.get_deref(b"LineCap", document)?.as_i64()? {
            0 => PdfDividerLineCap::Butt,
            1 => PdfDividerLineCap::Round,
            2 => PdfDividerLineCap::Square,
            _ => return Err(PdfError::Invalid("Invalid PDF divider line cap")),
        };
        let line_join = match dictionary.get_deref(b"LineJoin", document)?.as_i64()? {
            0 => PdfDividerLineJoin::Miter,
            1 => PdfDividerLineJoin::Round,
            2 => PdfDividerLineJoin::Bevel,
            _ => return Err(PdfError::Invalid("Invalid PDF divider line join")),
        };
        let style = Self {
            opacity: number(b"Opacity")?,
            dash: dash
                .iter()
                .map(Object::as_float_f64)
                .collect::<Result<_, _>>()?,
            dash_phase: number(b"DashPhase")?,
            line_cap,
            line_join,
            miter_limit: number(b"MiterLimit")?,
        };
        style.validate()?;
        Ok(Some(style))
    }

    pub(crate) fn metadata(&self) -> Dictionary {
        dictionary! {
            "Opacity" => self.opacity, "Dash" => self.dash.iter().copied().map(Object::Real).collect::<Vec<_>>(),
            "DashPhase" => self.dash_phase, "LineCap" => self.line_cap as i64,
            "LineJoin" => self.line_join as i64, "MiterLimit" => self.miter_limit,
        }
    }

    pub(crate) fn write_line_style(&self, output: &mut String, line_width: f64, user_unit: f64) {
        writeln!(
            output,
            "{line_width:.6} w {} J {} j {:.6} M",
            self.line_cap as i64, self.line_join as i64, self.miter_limit
        )
        .expect("writing a String cannot fail");
        if !self.dash.is_empty() {
            output.push('[');
            for length in &self.dash {
                write!(output, "{:.6} ", length / user_unit).expect("writing a String cannot fail");
            }
            writeln!(output, "] {:.6} d", self.dash_phase / user_unit)
                .expect("writing a String cannot fail");
        }
    }

    pub(crate) fn paint(
        &self,
        output: &mut String,
        resources: &mut Dictionary,
        extent: [f64; 2],
        line_width: f64,
        user_unit: f64,
        flip_x: bool,
    ) {
        if self.opacity < 1.0 {
            resources.set(
                "ExtGState",
                dictionary! { "GS0" => dictionary! { "Type" => "ExtGState", "CA" => self.opacity } },
            );
            output.push_str("/GS0 gs\n");
        }
        self.write_line_style(output, line_width, user_unit);
        let [width, height] = extent;
        let (from, to) = if flip_x { (width, 0.0) } else { (0.0, width) };
        let center = height / 2.0;
        writeln!(output, "{from:.6} {center:.6} m {to:.6} {center:.6} l S")
            .expect("writing a String cannot fail");
    }
}
