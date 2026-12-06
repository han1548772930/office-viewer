//! Preserve the inherited paragraph spacing independently of direct formatting.
//! Duke already resolves basedOn and docDefaults; reuse that parsed stylesheet.

use duke_pages::parse::ParsedStyleSheet;
use serde_json::{Value, json};

pub(super) fn inherited(styles: &ParsedStyleSheet, style_id: Option<&str>) -> Value {
    let style_id = style_id
        .filter(|id| !id.is_empty())
        .or(styles.default_paragraph_style_id.as_deref());
    let named = style_id.and_then(|id| styles.paragraph_style_by_id.get(id));
    let defaults = styles.default_paragraph_style.as_ref();
    let spacing = named.and_then(|style| style.spacing.as_ref());
    // An explicit paragraph style does not inherit an unrelated Normal style.
    // Duke keeps docDefaults spacing separately for this cascade.
    let fallback = styles.doc_default_paragraph_spacing.as_ref();
    let before = spacing
        .and_then(|value| value.before_twips)
        .or_else(|| fallback.and_then(|value| value.before_twips));
    let after = spacing
        .and_then(|value| value.after_twips)
        .or_else(|| fallback.and_then(|value| value.after_twips));
    let mut inherited = json!({
        "spaceBeforePx": before.unwrap_or(0).max(0) as f64 / 15.0,
        "spaceAfterPx": after.unwrap_or(0).max(0) as f64 / 15.0,
    });
    for (field, value) in [
        (
            "beforeAutoSpacing",
            spacing
                .and_then(|value| value.before_auto_spacing)
                .or_else(|| fallback.and_then(|value| value.before_auto_spacing)),
        ),
        (
            "afterAutoSpacing",
            spacing
                .and_then(|value| value.after_auto_spacing)
                .or_else(|| fallback.and_then(|value| value.after_auto_spacing)),
        ),
        (
            "contextualSpacing",
            named
                .and_then(|value| value.contextual_spacing)
                .or_else(|| defaults.and_then(|value| value.contextual_spacing)),
        ),
    ] {
        if let Some(value) = value {
            inherited[field] = json!(value);
        }
    }
    let mut result = json!({ "version": 1, "inherited": inherited });
    if let Some(style_id) = style_id {
        result["styleId"] = json!(style_id);
    }
    result
}

#[cfg(test)]
#[path = "document_paragraph_spacing_source_tests.rs"]
mod tests;
