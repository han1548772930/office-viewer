//! Semantic text baselines and explicit clearing of inherited text backgrounds.

use serde::{Deserialize, Deserializer, Serialize};

/// Resolved PDF text state. Character spacing uses the current page's user units;
/// horizontal scaling remains a percentage, independently of font size.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(super) struct PdfTextSpacing {
    pub horizontal_scale: f64,
    pub char_spacing: f64,
}

impl Default for PdfTextSpacing {
    fn default() -> Self {
        Self {
            horizontal_scale: 100.0,
            char_spacing: 0.0,
        }
    }
}

impl PdfTextSpacing {
    pub fn scale(self) -> f64 {
        self.horizontal_scale / 100.0
    }
    pub fn is_default(self) -> bool {
        self == Self::default()
    }
}

/// Authored text-box fitting choice retained independently of its derived layout.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub enum PdfTextAutoFit {
    None,
    ShrinkText,
    ResizeShape,
}

impl PdfTextAutoFit {
    pub(super) fn parse(name: &[u8]) -> Option<Self> {
        match name {
            b"none" => Some(Self::None),
            b"shrinkText" => Some(Self::ShrinkText),
            b"resizeShape" => Some(Self::ResizeShape),
            _ => None,
        }
    }

    pub(super) fn name(self) -> &'static str {
        match self {
            Self::None => "none",
            Self::ShrinkText => "shrinkText",
            Self::ResizeShape => "resizeShape",
        }
    }
}

/// Baseline choice used by the editable PDF text and native appearance writer.
#[derive(Debug, Default, Clone, Copy, PartialEq, Eq, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
#[non_exhaustive]
pub enum PdfTextBaseline {
    #[default]
    Normal,
    Subscript,
    Superscript,
}

impl PdfTextBaseline {
    pub(super) fn is_normal(&self) -> bool {
        *self == Self::Normal
    }

    /// Matches Univer 1.6.3 FontCache's fallback for an unmatched font family.
    /// Font-specific OS/2 script metrics require separate reference validation.
    pub(super) fn fallback_metrics(self, nominal_size: f64) -> (f64, f64) {
        match self {
            Self::Normal => (nominal_size, 0.0),
            Self::Subscript => (nominal_size * 0.6, -nominal_size),
            Self::Superscript => (nominal_size * 0.6, nominal_size),
        }
    }

    pub(super) fn parse(name: &[u8]) -> Option<Self> {
        match name {
            b"normal" => Some(Self::Normal),
            b"subscript" => Some(Self::Subscript),
            b"superscript" => Some(Self::Superscript),
            _ => None,
        }
    }

    pub(super) fn name(self) -> &'static str {
        match self {
            Self::Normal => "normal",
            Self::Subscript => "subscript",
            Self::Superscript => "superscript",
        }
    }
}

/// Missing means inherit; explicit null means clear. serde's ordinary Option
/// treats both identically, so present values retain a second Option layer.
pub(super) fn deserialize_present_option<'de, D, T>(
    deserializer: D,
) -> Result<Option<Option<T>>, D::Error>
where
    D: Deserializer<'de>,
    T: Deserialize<'de>,
{
    Option::<T>::deserialize(deserializer).map(Some)
}
