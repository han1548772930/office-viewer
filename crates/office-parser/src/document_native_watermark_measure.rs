//! OOXML lexical measurements retain their declared unit before conversion.
//! ST_UniversalMeasure (22.9.2.15), ST_TwipsMeasure (22.9.2.14), and
//! ST_Percentage (22.9.2.9) are distinct from arbitrary floating-point input.
use super::invalid;

pub(super) fn decimal(raw: &str) -> Result<f64, String> {
    let raw = raw.trim();
    let unsigned = raw.strip_prefix('-').or_else(|| raw.strip_prefix('+')).unwrap_or(raw);
    let mut parts = unsigned.split('.');
    let integer = parts.next().unwrap_or(""); let fraction = parts.next();
    if integer.is_empty() || !integer.bytes().all(|value| value.is_ascii_digit())
        || fraction.is_some_and(|value| value.is_empty() || !value.bytes().all(|value| value.is_ascii_digit())) || parts.next().is_some() {
        return Err(invalid("invalidMeasurementLexicalValue"));
    }
    raw.parse::<f64>().ok().filter(|value| value.is_finite() && value.abs() <= 1e12)
        .ok_or_else(|| invalid("invalidMeasurementLexicalValue"))
}
fn universal(raw: &str) -> Result<Option<f64>, String> {
    let raw = raw.trim();
    for (unit, points) in [("cm", 72.0/2.54), ("mm", 72.0/25.4), ("in", 72.0), ("pt", 1.0), ("pc", 12.0), ("pi", 12.0)] {
        if let Some(value) = raw.strip_suffix(unit) {
            if value.starts_with('+') { return Err(invalid("invalidUniversalMeasurement")); }
            return Ok(Some(decimal(value)? * points));
        }
    }
    Ok(None)
}
pub(super) fn twips(raw: &str) -> Result<f64, String> {
    if let Some(points) = universal(raw)? { return Ok(points * 20.0); }
    let value = decimal(raw)?;
    if value.fract() != 0.0 { return Err(invalid("twipsRequireIntegerOrUniversalUnit")); }
    Ok(value)
}
pub(super) fn coordinate(raw: &str) -> Result<f64, String> {
    if let Some(points) = universal(raw)? { return Ok(points * 12_700.0); }
    let value = decimal(raw)?;
    if value.fract() != 0.0 { return Err(invalid("coordinateRequiresIntegerOrUniversalUnit")); }
    Ok(value)
}
pub(super) fn half_points(raw: &str) -> Result<f64, String> {
    if let Some(points) = universal(raw)? { return Ok(points * 2.0); }
    let value = decimal(raw)?;
    if value.fract() != 0.0 { return Err(invalid("halfPointsRequireIntegerOrUniversalUnit")); }
    Ok(value)
}
pub(super) fn percentage(raw: &str) -> Result<f64, String> {
    if let Some(value) = raw.trim().strip_suffix('%') { return Ok(decimal(value)? / 100.0); }
    let value = decimal(raw)?;
    if value.fract() != 0.0 { return Err(invalid("percentageRequiresIntegerOrPercentString")); }
    Ok(value / 100_000.0)
}
