//! Workbook iteration settings and native SpreadsheetML calculation properties.

use serde::{Deserialize, Serialize};
use serde_json::Value;

use crate::conditional_format_xml::{self as xml, Element};

/// Fixed workbook iteration defaults, shared by the native reader and writer.
#[non_exhaustive]
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct WorkbookCalculationSettings {
    pub iterative_calculation: bool,
    pub max_iterations: u32,
    pub max_change: f64,
}

impl Default for WorkbookCalculationSettings {
    fn default() -> Self {
        Self { iterative_calculation: false, max_iterations: 100, max_change: 0.001 }
    }
}

/// Native properties remain available for attributes the author has not edited.
#[non_exhaustive]
#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct CalculationSource {
    pub version: u8,
    pub xml: String,
}

/// One native `calcPr` projection. The UI's automatic/manual mode is independent
/// of the initialization policy and of iterative calculation.
#[non_exhaustive]
pub struct WorkbookCalculationProperties {
    pub settings: WorkbookCalculationSettings,
    pub mode: String,
    pub source: CalculationSource,
}

fn invalid(message: &str) -> String {
    format!("WORKBOOK_CALCULATION_INVALID: {message}")
}

/// Normalize invalid fields independently, matching the fixed public model.
/// This function neither panics nor changes the input value.
pub fn normalize(value: Option<&Value>) -> WorkbookCalculationSettings {
    let mut settings = WorkbookCalculationSettings::default();
    if let Some(value) = value {
        if let Some(enabled) = value.get("iterativeCalculation").and_then(Value::as_bool) {
            settings.iterative_calculation = enabled;
        }
        if let Some(count) = value.get("maxIterations").and_then(Value::as_f64) {
            if count.is_finite() && count.fract() == 0.0 && (1.0..=32767.0).contains(&count) {
                settings.max_iterations = count as u32;
            }
        }
        if let Some(change) = value.get("maxChange").and_then(Value::as_f64) {
            if change.is_finite() && change > 0.0 {
                settings.max_change = change;
            }
        }
    }
    settings
}

/// Read a namespace-checked native `calcPr`, retaining its current XML.
/// Invalid scalar properties return a descriptive error instead of being lost.
pub fn read(node: &Element) -> Result<WorkbookCalculationProperties, String> {
    if !node.is_main("calcPr") {
        return Err(invalid("expected a SpreadsheetML calcPr element"));
    }
    let mut settings = WorkbookCalculationSettings::default();
    if let Some(value) = node.attribute_ns("", "iterate") {
        settings.iterative_calculation = match value {
            "1" | "true" => true,
            "0" | "false" => false,
            _ => return Err(invalid("native iteration switch is invalid")),
        };
    }
    if let Some(value) = node.attribute_ns("", "iterateCount") {
        settings.max_iterations = value.parse::<u32>().ok()
            .filter(|count| (1..=32767).contains(count))
            .ok_or_else(|| invalid("native iteration count is outside 1..32767"))?;
    }
    if let Some(value) = node.attribute_ns("", "iterateDelta") {
        settings.max_change = value.parse::<f64>().ok()
            .filter(|change| change.is_finite() && *change > 0.0)
            .ok_or_else(|| invalid("native convergence threshold must be positive and finite"))?;
    }
    let mode = match node.attribute_ns("", "calcMode") {
        None | Some("auto" | "autoNoTable") => "automatic",
        Some("manual") => "manual",
        _ => return Err(invalid("native calculation mode is invalid")),
    };
    Ok(WorkbookCalculationProperties {
        settings,
        mode: mode.into(),
        source: CalculationSource { version: 1, xml: node.render() },
    })
}

/// Update authored properties while keeping unrelated native attributes and
/// extension data. Missing author settings inherit the current native values.
pub fn write(mode: Option<&str>, settings: Option<&Value>, source: Option<&Value>) -> Result<String, String> {
    let mut node = if let Some(source) = source {
        let source: CalculationSource = serde_json::from_value(source.clone())
            .map_err(|error| invalid(&error.to_string()))?;
        if source.version != 1 || source.xml.len() > 1024 * 1024 {
            return Err(invalid("native property source version or byte budget is invalid"));
        }
        let node = xml::parse(&source.xml)?;
        read(&node)?;
        node
    } else {
        let mut node = Element::new("http://schemas.openxmlformats.org/spreadsheetml/2006/main", "calcPr");
        node.set_attr("calcId", "191029");
        node.set_attr("fullCalcOnLoad", if mode == Some("manual") { "0" } else { "1" });
        node.set_attr("forceFullCalc", if mode == Some("manual") { "0" } else { "1" });
        node
    };
    let native = read(&node)?;
    let settings = settings.map(|value| normalize(Some(value))).unwrap_or(native.settings);
    let mode = mode.unwrap_or(&native.mode);
    let native_mode = match mode {
        "manual" => "manual",
        "automatic" if node.attribute_ns("", "calcMode") == Some("autoNoTable") => "autoNoTable",
        "automatic" => "auto",
        _ => return Err(invalid("author calculation mode is invalid")),
    };
    node.set_attr("calcMode", native_mode);
    node.set_attr("iterate", if settings.iterative_calculation { "1" } else { "0" });
    node.set_attr("iterateCount", settings.max_iterations.to_string());
    node.set_attr("iterateDelta", settings.max_change.to_string());
    Ok(node.render())
}

#[cfg(test)]
#[path = "workbook_calculation_tests.rs"]
mod tests;
