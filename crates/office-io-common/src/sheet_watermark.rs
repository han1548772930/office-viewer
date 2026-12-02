//! Workbook author watermarks and their current native DrawingML projection.
use serde::{Deserialize, Serialize};
use serde_json::{Map, Value};
use std::collections::BTreeSet;
use base64::{Engine, engine::general_purpose::STANDARD};
#[path = "sheet_watermark_image.rs"]
mod image;

pub const NAMESPACE: &str = "urn:office-studio:sheet-watermark:1";
pub const PART_NAME: &str = "customXml/officeSheetWatermark.xml";
pub const RELATIONSHIP: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml";
pub const DRAWING_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
pub const SHAPE_NAME: &str = "Office Studio Watermark";
const MAX_MODEL_BYTES: usize = 16 * 1024 * 1024;
const MAX_STATE_BYTES: usize = 24 * 1024 * 1024;
pub const MAX_SOURCE_BYTES: usize = 32 * 1024 * 1024;

#[derive(Debug, Clone, Copy, Serialize, Deserialize, PartialEq, Eq)]
#[serde(rename_all = "camelCase")]
pub enum WatermarkType { Text, Image, UserInfo }
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct WatermarkProfiles {
    #[serde(default, skip_serializing_if = "Option::is_none")] pub text: Option<Map<String, Value>>,
    #[serde(default, skip_serializing_if = "Option::is_none")] pub image: Option<Map<String, Value>>,
    #[serde(default, skip_serializing_if = "Option::is_none")] pub user_info: Option<Map<String, Value>>,
}
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Watermark { pub version: u32, #[serde(rename = "type")] pub kind: WatermarkType, pub config: WatermarkProfiles }

pub fn serialized_budget<T: Serialize + ?Sized>(value: &T, maximum: usize) -> Result<(), String> {
    struct Budget { used: usize, maximum: usize }
    impl std::io::Write for Budget {
        fn write(&mut self, bytes: &[u8]) -> std::io::Result<usize> {
            self.used = self.used.saturating_add(bytes.len());
            if self.used > self.maximum { return Err(std::io::Error::other("watermark JSON exceeds byte budget")); }
            Ok(bytes.len())
        }
        fn flush(&mut self) -> std::io::Result<()> { Ok(()) }
    }
    serde_json::to_writer(Budget { used: 0, maximum }, value).map_err(|error| format!("SHEET_WATERMARK_LIMIT: {error}"))
}
fn fail(detail: &str) -> String { format!("SHEET_WATERMARK_INVALID: {detail}") }
fn number(profile: &Map<String, Value>, key: &str, min: f64, max: f64) -> Result<f64, String> {
    profile.get(key).and_then(Value::as_f64).filter(|value| value.is_finite() && *value >= min && *value <= max).ok_or_else(|| fail(key))
}
fn boolean(profile: &Map<String, Value>, key: &str) -> Result<bool, String> { profile.get(key).and_then(Value::as_bool).ok_or_else(|| fail(key)) }
fn text<'a>(profile: &'a Map<String, Value>, key: &str, maximum: usize) -> Result<&'a str, String> {
    profile.get(key).and_then(Value::as_str).filter(|value| value.encode_utf16().count() <= maximum).ok_or_else(|| fail(key))
}
impl Watermark {
    pub fn validate(&self) -> Result<(), String> {
        serialized_budget(self, MAX_MODEL_BYTES)?;
        fn structure(value: &Value, depth: usize, count: &mut usize) -> Result<(), String> {
            *count += 1;
            if *count > 100_000 || depth > 32 { return Err("SHEET_WATERMARK_LIMIT: author structure exceeds its budget".into()); }
            match value {
                Value::Array(values) => for value in values { structure(value, depth + 1, count)?; },
                Value::Object(values) => for (key, value) in values { structure(&Value::String(key.clone()), depth + 1, count)?; structure(value, depth + 1, count)?; },
                _ => {},
            }
            Ok(())
        }
        structure(&serde_json::to_value(self).map_err(|error| fail(&error.to_string()))?, 0, &mut 0)?;
        if self.version != 1 { return Err(fail("unsupported author version")); }
        let active = match self.kind { WatermarkType::Text => &self.config.text, WatermarkType::Image => &self.config.image, WatermarkType::UserInfo => &self.config.user_info };
        if active.is_none() { return Err(fail("missing active profile")); }
        for (kind, profile) in [(WatermarkType::Text, &self.config.text), (WatermarkType::Image, &self.config.image), (WatermarkType::UserInfo, &self.config.user_info)] {
            let Some(profile) = profile else { continue; };
            let general = ["x", "y", "repeat", "spacingX", "spacingY", "rotate", "opacity", "flipX", "flipY", "shape"];
            let font = ["fontSize", "color", "bold", "italic", "direction", "fontFamily", "fitWidth", "fitHeight"];
            let image = ["url", "width", "height", "maintainAspectRatio", "originRatio", "resource", "crop", "fillRect", "tile"];
            if profile.keys().any(|key| !general.contains(&key.as_str()) && match kind {
                WatermarkType::Image => !image.contains(&key.as_str()), WatermarkType::Text => !font.contains(&key.as_str()) && !["content","richText"].contains(&key.as_str()),
                WatermarkType::UserInfo => !font.contains(&key.as_str()) && !["name", "email", "phone", "uid"].contains(&key.as_str()),
            }) { return Err(fail("unknown profile field")); }
            for key in ["x", "y"] { number(profile, key, -100_000.0, 100_000.0)?; }
            for key in ["spacingX", "spacingY"] { number(profile, key, 0.0, 100_000.0)?; }
            number(profile, "rotate", -360_000.0, 360_000.0)?; number(profile, "opacity", 0.0, 1.0)?; boolean(profile, "repeat")?;
            for key in ["flipX","flipY"] { if profile.contains_key(key) { boolean(profile,key)?; } }
            if let Some(value) = profile.get("shape") { crate::drawingml_shape_paint::validate(value, true)?; }
            if kind == WatermarkType::Image {
                let url = text(profile, "url", 8 * 1024 * 1024)?;
                let prefix = url.chars().take(40).collect::<String>().to_ascii_lowercase();
                if !url.is_empty() && !prefix.starts_with("http://") && !prefix.starts_with("https://")
                    && !["png", "jpeg", "jpg", "gif", "bmp", "webp"].iter().any(|mime| prefix.starts_with(&format!("data:image/{mime};base64,"))) { return Err(fail("invalid image source")); }
                let width = number(profile, "width", 1.0, 100_000.0)?; number(profile, "height", 1.0, 100_000.0)?;
                let ratio = number(profile, "originRatio", 0.000001, 1_000_000.0)?;
                if boolean(profile, "maintainAspectRatio")? && !(0.001..=100_000.0).contains(&(width / ratio)) { return Err(fail("aspect ratio exceeds bounds")); }
                if let Some(resource) = profile.get("resource") {
                    let resource = resource.as_object().ok_or_else(|| fail("invalid embedded resource"))?;
                    image::validate_resource(resource, url)?;
                }
                for key in ["crop","fillRect"] {
                    if let Some(value) = profile.get(key) {
                        let rect = value.as_object().ok_or_else(|| fail("invalid image rectangle"))?;
                        if rect.keys().any(|key| !["left","top","right","bottom"].contains(&key.as_str())) { return Err(fail("unknown image rectangle field")); }
                        let left = number(rect,"left",-100.0,100.0)?; let top = number(rect,"top",-100.0,100.0)?;
                        let right = number(rect,"right",-100.0,100.0)?; let bottom = number(rect,"bottom",-100.0,100.0)?;
                        if 1.0-left-right <= 0.0 || 1.0-top-bottom <= 0.0 { return Err(fail("image rectangle must have positive extents")); }
                    }
                }
                if let Some(value) = profile.get("tile") {
                    if profile.contains_key("fillRect") { return Err(fail("image tile and stretched fill are mutually exclusive")); }
                    let tile = value.as_object().ok_or_else(|| fail("invalid image tile"))?;
                    if tile.keys().any(|key| !["offsetX","offsetY","scaleX","scaleY","align","flip","dpi"].contains(&key.as_str())) { return Err(fail("unknown image tile field")); }
                    for key in ["offsetX","offsetY"] { number(tile,key,-100_000.0,100_000.0)?; }
                    for key in ["scaleX","scaleY"] { number(tile,key,0.000001,100_000.0)?; }
                    if !["tl","t","tr","l","ctr","r","bl","b","br"].contains(&text(tile,"align",3)?)
                        || !["none","x","y","xy"].contains(&text(tile,"flip",4)?) { return Err(fail("invalid image tile alignment or flip")); }
                    if tile.contains_key("dpi") { number(tile,"dpi",1.0,96000.0)?; }
                }
            } else {
                number(profile, "fontSize", 1.0, 512.0)?; let color = text(profile, "color", 128)?;
                if color.trim().is_empty() || color.chars().any(|value| value <= '\u{1f}') { return Err(fail("invalid color")); }
                boolean(profile, "bold")?; boolean(profile, "italic")?;
                if !["ltr", "rtl", "inherit"].contains(&text(profile, "direction", 7)?) { return Err(fail("invalid direction")); }
                if profile.contains_key("fontFamily") {
                    let family = text(profile, "fontFamily", 256)?;
                    if family.trim().is_empty() || family.chars().any(|ch| ch <= '\u{1f}' || ch == '\u{7f}') { return Err(fail("invalid font family")); }
                }
                if profile.contains_key("fitWidth") != profile.contains_key("fitHeight") { return Err(fail("text path bounds must be supplied together")); }
                if profile.contains_key("fitWidth") {
                    number(profile, "fitWidth", 1.0, 100_000.0)?;
                    number(profile, "fitHeight", 1.0, 100_000.0)?;
                }
                if kind == WatermarkType::Text {
                    if profile.contains_key("content") { text(profile, "content", 32_768)?; }
                    if let Some(rich) = profile.get("richText") {
                        if profile.contains_key("fitWidth") || profile.contains_key("fitHeight") { return Err(fail("rich text uses its own box and fit settings")); }
                        rich_text::validate(rich,profile.get("content"))?;
                    }
                }
                else { for key in ["name", "email", "phone", "uid"] { boolean(profile, key)?; } }
            }
        }
        Ok(())
    }
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct WatermarkTile { pub source: String, pub width: f64, pub height: f64, pub offset_x: f64, pub offset_y: f64, pub repeat: bool, pub author_fingerprint: String }
pub struct TilePng { pub bytes: Vec<u8>, pub width: u32, pub height: u32 }
impl WatermarkTile {
    pub fn png(&self) -> Result<TilePng, String> {
        if !self.width.is_finite() || !self.height.is_finite() || self.width <= 0.0 || self.height <= 0.0 || self.width > 16_777_216.0 || self.height > 16_777_216.0
            || !self.offset_x.is_finite() || !self.offset_y.is_finite() || self.offset_x.abs() > 16_877_216.0 || self.offset_y.abs() > 16_877_216.0 { return Err(fail("invalid raster tile geometry")); }
        let base64 = self.source.strip_prefix("data:image/png;base64,").ok_or_else(|| fail("prepared tile must be PNG"))?;
        let bytes = crate::document_custom_xml::decode_resource(base64).map_err(|error| fail(&error))?;
        let (width, height) = png_dimensions(&bytes)?;
        Ok(TilePng { bytes, width, height })
    }
}
pub fn png_dimensions(bytes: &[u8]) -> Result<(u32, u32), String> {
    if bytes.len() < 33 || &bytes[..8] != b"\x89PNG\r\n\x1a\n" || bytes[8..12] != [0, 0, 0, 13] || &bytes[12..16] != b"IHDR" { return Err(fail("invalid PNG tile header")); }
    let width = u32::from_be_bytes(bytes[16..20].try_into().map_err(|_| fail("invalid PNG width"))?);
    let height = u32::from_be_bytes(bytes[20..24].try_into().map_err(|_| fail("invalid PNG height"))?);
    if width == 0 || height == 0 || u64::from(width) * u64::from(height) > 16_777_216 { return Err(fail("PNG tile exceeds decoded pixel budget")); }
    Ok((width, height))
}
/// The same encoded-media dimensions and pixel budget apply to native imports
/// and authored resources.
pub fn image_dimensions(bytes: &[u8]) -> Result<(&'static str, u32, u32), String> { image::header(bytes) }
pub fn validate_image_resource(value: &Value) -> Result<(), String> {
    let map = value.as_object().ok_or_else(|| fail("invalid shape image resource"))?;
    if map.keys().any(|key| !["id", "name", "mimeType", "source", "width", "height", "byteLength", "scaleX", "scaleY", "metadata"].contains(&key.as_str())) { return Err(fail("unknown shape image resource field")); }
    image::validate_resource(map, text(map, "source", 8 * 1024 * 1024)?)
}
pub fn media_fingerprint(bytes: &[u8]) -> String { let mut hash = 0xcbf29ce484222325u64; for byte in bytes { hash ^= u64::from(*byte); hash = hash.wrapping_mul(0x100000001b3); } format!("{hash:016x}") }
/// A bounded, typed JSON fingerprint shared with the browser adapter. Numeric
/// values use IEEE754 bytes, avoiding JS/Rust JSON number spelling differences.
/// This detects stale preparation and is not an authenticity signature.
pub fn author_fingerprint(watermark: &Watermark) -> Result<String, String> {
    fn feed(hash: &mut u64, bytes: &[u8]) { for byte in bytes { *hash ^= u64::from(*byte); *hash = hash.wrapping_mul(0x100000001b3); } }
    fn visit(hash: &mut u64, value: &Value) -> Result<(), String> {
        match value {
            Value::Null => feed(hash, b"n"), Value::Bool(value) => feed(hash, if *value { b"t" } else { b"f" }),
            Value::Number(value) => {
                let value = value.as_f64().ok_or_else(|| fail("non-finite author number"))?;
                let value = if value == 0.0 { 0.0 } else { value };
                feed(hash, b"d"); feed(hash, &value.to_le_bytes());
            },
            Value::String(value) => { feed(hash, b"s"); feed(hash, &(value.len() as u64).to_le_bytes()); feed(hash, value.as_bytes()); },
            Value::Array(values) => { feed(hash, b"["); for value in values { visit(hash, value)?; } feed(hash, b"]"); },
            Value::Object(values) => { feed(hash, b"{"); let mut keys = values.keys().collect::<Vec<_>>(); keys.sort_by(|left, right| left.encode_utf16().cmp(right.encode_utf16()));
                for key in keys { visit(hash, &Value::String(key.clone()))?; visit(hash, &values[key])?; } feed(hash, b"}"); },
        }
        Ok(())
    }
    let value = serde_json::to_value(watermark).map_err(|error| fail(&error.to_string()))?;
    let mut hash = 0xcbf29ce484222325u64; visit(&mut hash, &value)?; Ok(format!("{hash:016x}"))
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct WatermarkProjection { pub office_sheet_id: u32, pub shape_id: u32, pub fingerprint: String, pub media_fingerprint: String }
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct WatermarkSource { pub version: u32, pub watermark: Watermark, pub projections: Vec<WatermarkProjection> }
impl WatermarkSource {
    pub fn validate(&self) -> Result<(), String> {
        self.watermark.validate()?;
        if self.version != 1 || self.projections.is_empty() || self.projections.len() > 16_384 { return Err(fail("invalid native projections")); }
        let mut sheets = BTreeSet::new();
        for projection in &self.projections {
            if projection.office_sheet_id == 0 || projection.shape_id == 0 || !sheets.insert(projection.office_sheet_id)
                || [&projection.fingerprint, &projection.media_fingerprint].iter().any(|value| value.len() != 16 || !value.bytes().all(|byte| byte.is_ascii_hexdigit())) { return Err(fail("invalid native projection identity")); }
        }
        serialized_budget(self, MAX_STATE_BYTES)
    }
    pub fn to_xml(&self) -> Result<String, String> {
        self.validate()?;
        let bytes = serde_json::to_vec(self).map_err(|error| fail(&error.to_string()))?;
        let text = format!("<sheetWatermark xmlns=\"{NAMESPACE}\" version=\"1\" encoding=\"base64\">{}</sheetWatermark>", STANDARD.encode(bytes));
        if text.len() > MAX_SOURCE_BYTES { return Err("SHEET_WATERMARK_LIMIT: source XML exceeds 32 MiB".into()); } Ok(text)
    }
    pub fn from_xml(text: &str) -> Result<Self, String> {
        if text.len() > MAX_SOURCE_BYTES { return Err("SHEET_WATERMARK_LIMIT: source XML exceeds 32 MiB".into()); }
        use quick_xml::{NsReader, events::Event, name::ResolveResult, XmlVersion};
        let mut reader = NsReader::from_str(text); reader.config_mut().enable_all_checks(true);
        let mut open = false; let mut closed = false; let mut encoded = String::new();
        loop {
            match reader.read_event().map_err(|error| fail(&error.to_string()))? {
                Event::Start(element) if !open && !closed => {
                    if element.local_name().as_ref() != "sheetWatermark" || !matches!(reader.resolver().resolve_element(element.name()).0,
                        ResolveResult::Bound(value) if value.as_ref() == NAMESPACE) { return Err(fail("invalid source XML root")); }
                    let mut attrs = Map::new();
                    for attr in element.attributes() { let attr = attr.map_err(|error| fail(&error.to_string()))?;
                        let key = attr.key.as_ref();
                        if key == "xmlns" || key.starts_with("xmlns:") { continue; }
                        if key != "version" && key != "encoding" || attrs.contains_key(key) { return Err(fail("invalid source XML attributes")); }
                        attrs.insert(key.into(), Value::String(attr.normalized_value(XmlVersion::Implicit1_0).map_err(|error| fail(&error.to_string()))?.into_owned()));
                    }
                    if attrs.get("version").and_then(Value::as_str) != Some("1") || attrs.get("encoding").and_then(Value::as_str) != Some("base64") { return Err(fail("unsupported source XML version")); }
                    open = true;
                }
                Event::Text(value) if open => encoded.push_str(&value.xml_content(XmlVersion::Implicit1_0)),
                Event::Text(value) if value.xml_content(XmlVersion::Implicit1_0).trim().is_empty() => {},
                Event::End(_) if open => { open = false; closed = true; }
                Event::Decl(_) | Event::Comment(_) => {},
                Event::Eof => break,
                _ => return Err(fail("invalid source XML content")),
            }
        }
        if open || !closed || encoded.len() / 4 * 3 > MAX_STATE_BYTES + 2 { return Err(fail("invalid or over-budget source JSON")); }
        let bytes = STANDARD.decode(encoded).map_err(|error| fail(&error.to_string()))?;
        let source: Self = serde_json::from_slice(&bytes).map_err(|error| fail(&error.to_string()))?; source.validate()?; Ok(source)
    }
}

#[cfg(test)]
#[path = "sheet_watermark_tests.rs"]
mod tests;

#[path = "sheet_watermark_rich_text.rs"]
mod rich_text;
