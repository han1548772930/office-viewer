//! Line spacing for durable PDF paragraph styles, independent of viewport scale.
use crate::content::structured_content::{PdfParagraphLineHeightMode, PdfParagraphStyle};

#[derive(Clone, Copy)]
pub(super) enum ParagraphLineSpacing {
    Natural,
    Exact(f64),
    Multiple(f64),
}

impl ParagraphLineSpacing {
    pub(super) fn from_style(style: &PdfParagraphStyle, user_unit: f64) -> Self {
        match style.line_height_mode {
            Some(PdfParagraphLineHeightMode::Multiple) => {
                Self::Multiple(style.line_height.unwrap_or(1.2))
            }
            _ => style
                .line_height
                .map_or(Self::Natural, |height| Self::Exact(height / user_unit)),
        }
    }

    pub(super) fn step(self, nominal_size: f64, natural_step: f64) -> f64 {
        match self {
            Self::Natural => natural_step,
            Self::Exact(height) => height,
            Self::Multiple(multiple) => nominal_size * multiple,
        }
    }
}

#[cfg(test)]
mod tests {
    use super::ParagraphLineSpacing;
    use crate::content::structured_content::{PdfParagraphLineHeightMode, PdfParagraphStyle};

    #[test]
    fn exact_points_keep_user_unit_and_natural_metrics_while_multiples_follow_each_line() {
        let legacy = PdfParagraphStyle {
            line_height: Some(18.0),
            ..PdfParagraphStyle::default()
        };
        let exact = ParagraphLineSpacing::from_style(&legacy, 2.0);
        assert_eq!(
            exact.step(6.0, 7.2),
            9.0,
            "legacy heights remain physical points"
        );
        assert_eq!(
            exact.step(12.0, 14.4),
            9.0,
            "an exact height does not track font changes"
        );
        let multiple = PdfParagraphStyle {
            line_height: Some(1.5),
            line_height_mode: Some(PdfParagraphLineHeightMode::Multiple),
            ..PdfParagraphStyle::default()
        };
        let spacing = ParagraphLineSpacing::from_style(&multiple, 2.0);
        assert_eq!(
            spacing.step(6.0, 7.2),
            9.0,
            "nominal size already incorporates UserUnit"
        );
        assert_eq!(
            spacing.step(12.0, 14.4),
            18.0,
            "the next line follows its own largest font"
        );
        let default = ParagraphLineSpacing::from_style(&PdfParagraphStyle::default(), 2.0);
        assert_eq!(
            default.step(6.0, 8.0),
            8.0,
            "old omitted styles retain baseline-aware metrics"
        );
    }
}
