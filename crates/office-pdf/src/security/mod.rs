//! Password protection, redaction, metadata editing, and sanitization.

mod hidden_layers;
pub(crate) mod protection;
pub(crate) mod redaction;
mod redaction_annotations;
pub(crate) mod redaction_images;
pub(crate) mod redaction_xobjects;
pub(crate) mod sanitize;
pub(crate) mod signatures;
pub(crate) mod signing;
