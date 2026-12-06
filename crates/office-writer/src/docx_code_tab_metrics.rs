//! Transient browser/host font measurements, bound to the current paragraph.
//! This DTO is not a font engine and is never written into an author SDT.
use std::collections::{HashMap, HashSet};

use serde::Deserialize;
use serde_json::Value;

use super::{error, get};
use crate::ExportError;

#[derive(Clone, Debug, Deserialize, PartialEq)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct Font {
    family: String,
    size_pt: f64,
    bold: bool,
    italic: bool,
    vertical_align: String,
}

fn font(block: &Value) -> Font {
    let run = get(block, "runs")
        .as_array()
        .and_then(|runs| runs.first())
        .unwrap_or(&Value::Null);
    run_font(run, get(block, "metadata"))
}
fn run_font(run: &Value, metadata: &Value) -> Font {
    Font {
        family: get(run, "fontFamily")
            .as_str()
            .filter(|family| !family.is_empty())
            .or_else(|| get(metadata, "documentCodeFontFamily").as_str())
            .unwrap_or("Consolas")
            .into(),
        size_pt: get(run, "fontSize").as_f64().unwrap_or(10.0),
        bold: get(run, "bold").as_bool() == Some(true),
        italic: get(run, "italic").as_bool() == Some(true),
        vertical_align: get(run, "verticalAlign")
            .as_str()
            .unwrap_or("baseline")
            .into(),
    }
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct Metric {
    paragraph_id: String,
    tab_size: u32,
    font: Font,
    advance_px: f64,
    extent_px: f64,
    text_hash: String,
    text_length: u64,
    run_fonts: Vec<RunFont>,
}

#[derive(Deserialize, PartialEq)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct RunFont {
    family: String,
    size_pt: f64,
    bold: bool,
    italic: bool,
    vertical_align: String,
    east_asia_family: Option<String>,
    text_length: u64,
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Source {
    kind: String,
    id: String,
}
#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Input {
    version: u32,
    source: Source,
    entries: Vec<Metric>,
}

#[derive(Default)]
pub(crate) struct Metrics {
    entries: HashMap<String, Metric>,
    used: HashSet<String>,
    stops: usize,
}

impl Metrics {
    pub(crate) fn read(model: &Value) -> Result<Self, ExportError> {
        let raw = get(get(model, "metadata"), "officeCodeTabMetrics");
        if raw.is_null() {
            return Ok(Self::default());
        }
        let input: Input = serde_json::from_value(raw.clone())
            .map_err(|cause| error(&format!("invalid code tab metric DTO: {cause}")))?;
        if input.version != 1
            || !matches!(input.source.kind.as_str(), "canvas2d" | "native")
            || input.source.id.trim().is_empty()
            || input.source.id.len() > 4096
            || input.entries.len() > 100_000
        {
            return Err(error(
                "invalid code tab metric version, source or entry budget",
            ));
        }
        let mut result = Self::default();
        for metric in input.entries {
            if metric.paragraph_id.trim().is_empty()
                || metric.paragraph_id.len() > 4096
                || !(1..=16).contains(&metric.tab_size)
                || metric.font.family.trim().is_empty()
                || metric.font.family.len() > 4096
                || !metric.font.size_pt.is_finite()
                || !(1.0..=4096.0).contains(&metric.font.size_pt)
                || !matches!(
                    metric.font.vertical_align.as_str(),
                    "baseline" | "subscript" | "superscript"
                )
                || !metric.advance_px.is_finite()
                || metric.advance_px <= 0.0
                || !metric.extent_px.is_finite()
                || metric.extent_px < metric.advance_px
                || metric.text_hash.len() != 8
                || !metric
                    .text_hash
                    .bytes()
                    .all(|byte| byte.is_ascii_hexdigit())
                || metric.text_length > 256 * 1024 * 1024
                || metric.run_fonts.len() > 100_000
            {
                return Err(error(
                    "invalid code font, tab advance, measured extent or text provenance",
                ));
            }
            if metric.run_fonts.iter().any(|font| {
                font.family.trim().is_empty()
                    || font.family.len() > 4096
                    || !font.size_pt.is_finite()
                    || !(1.0..=4096.0).contains(&font.size_pt)
                    || !matches!(
                        font.vertical_align.as_str(),
                        "baseline" | "subscript" | "superscript"
                    )
                    || font
                        .east_asia_family
                        .as_ref()
                        .is_some_and(|family| family.len() > 4096)
                    || font.text_length > 256 * 1024 * 1024
            }) {
                return Err(error("invalid code run font binding"));
            }
            let step = (metric.advance_px * 15.0).round();
            let count = (metric.extent_px / metric.advance_px).ceil();
            if step < 1.0
                || step > i32::MAX as f64
                || (metric.advance_px * 15.0 - step).abs() > 1e-6
                || !(1.0..=16_384.0).contains(&count)
                || step * count > i32::MAX as f64
            {
                return Err(error("code tab grid exceeds the finite twip/stop budget"));
            }
            result.stops = result
                .stops
                .checked_add(count as usize)
                .filter(|count| *count <= 1_000_000)
                .ok_or_else(|| error("code tab grids exceed the export stop budget"))?;
            let id = metric.paragraph_id.clone();
            if result.entries.insert(id, metric).is_some() {
                return Err(error("duplicate code tab metric paragraph owner"));
            }
        }
        Ok(result)
    }

    pub(crate) fn grid(
        &mut self,
        block: &Value,
        tab_size: u32,
    ) -> Result<Option<(i64, usize)>, ExportError> {
        let id = get(block, "id").as_str().unwrap_or_default();
        let Some(metric) = self.entries.get(id) else {
            return Ok(None);
        };
        if !self.used.insert(id.into()) {
            return Err(error(
                "a code tab measurement has multiple paragraph owners",
            ));
        }
        let mut hash = 2166136261u32;
        let mut length = 0u64;
        for text in get(block, "runs")
            .as_array()
            .into_iter()
            .flatten()
            .filter_map(|run| get(run, "text").as_str())
        {
            for unit in text.encode_utf16() {
                hash = (hash ^ u32::from(unit)).wrapping_mul(16777619);
                length += 1;
            }
        }
        let runs = get(block, "runs").as_array().map_or(&[][..], Vec::as_slice);
        let fonts_match = runs.len() == metric.run_fonts.len()
            && runs.iter().zip(&metric.run_fonts).all(|(run, binding)| {
                let actual = run_font(run, get(block, "metadata"));
                binding.family == actual.family
                    && binding.size_pt == actual.size_pt
                    && binding.bold == actual.bold
                    && binding.italic == actual.italic
                    && binding.vertical_align == actual.vertical_align
                    && binding.east_asia_family.as_deref()
                        == get(run, "eastAsiaFontFamily").as_str()
                    && binding.text_length
                        == get(run, "text")
                            .as_str()
                            .map_or(0, |text| text.encode_utf16().count() as u64)
            });
        if metric.tab_size != tab_size
            || metric.font != font(block)
            || !fonts_match
            || metric.text_length != length
            || metric.text_hash != format!("{hash:08x}")
        {
            return Err(error(
                "stale code tab measurement: paragraph text, font or tab configuration changed",
            ));
        }
        Ok(Some((
            (metric.advance_px * 15.0).round() as i64,
            (metric.extent_px / metric.advance_px).ceil() as usize,
        )))
    }

    pub(crate) fn finish(&self) -> Result<(), ExportError> {
        if self.used.len() != self.entries.len() {
            return Err(error(
                "code tab metrics include an unwritten or unchanged native paragraph",
            ));
        }
        Ok(())
    }
}

pub(super) fn native_is_current(block: &Value, tab_size: u32) -> bool {
    let source = get(get(block, "metadata"), "officeCodeTabSource");
    native_source_is_current(block)
        && get(source, "tabSize").as_u64() == Some(u64::from(tab_size))
        && serde_json::from_value::<Font>(get(source, "font").clone())
            .is_ok_and(|before| before == font(block))
}
pub(super) fn native_source_is_current(block: &Value) -> bool {
    let source = get(get(block, "metadata"), "officeCodeTabSource");
    let current = native_stops(block);
    let native = get(
        get(get(get(block, "metadata"), "source"), "details"),
        "sourceFormat",
    );
    get(source, "version").as_u64() == Some(1)
        && get(source, "stops").as_array().is_some_and(|stops| {
            current
                .as_array()
                .map_or(stops.is_empty(), |before| before == stops)
        })
        && get(source, "direction").as_str().unwrap_or("ltr") == native_direction(block)
        && get(source, "defaultStopTwips")
            .as_i64()
            .is_some_and(|step| (1..=31680).contains(&step))
        && get(native, "version").as_u64() == Some(1)
        && get(native, "propertiesXml").as_str().is_some()
}

pub(super) fn native_stops(block: &Value) -> &Value {
    let details = get(get(get(block, "metadata"), "source"), "details");
    let native = get(details, "officeParagraphTabs");
    if get(native, "version").as_u64() == Some(1) && get(native, "stops").is_array() {
        get(native, "stops")
    } else {
        get(get(details, "style"), "tabStops")
    }
}
pub(super) fn native_direction(block: &Value) -> &str {
    let native = get(
        get(get(get(block, "metadata"), "source"), "details"),
        "officeParagraphTabs",
    );
    if get(native, "version").as_u64() == Some(1)
        && get(native, "direction").as_str() == Some("rtl")
    {
        "rtl"
    } else {
        "ltr"
    }
}
