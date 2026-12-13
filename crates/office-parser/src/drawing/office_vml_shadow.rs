//! VML shadow matrix to editable DrawingML parameters. Adapted from
//! CVml_Matrix and ASCOfficeDrawingConverter at 17bd0351dd86be42e98382086938e18969a4e7ab.

use serde_json::{Value, json};

fn components(input: &str) -> Option<[f64; 6]> {
    let mut matrix = [1.0, 0.0, 0.0, 1.0, 0.0, 0.0];
    for (index, field) in input.split(',').enumerate() {
        let slot = matrix.get_mut(index)?;
        let field = field.trim();
        if field.is_empty() {
            continue;
        }
        let number = field.strip_suffix(['f', 'F']).unwrap_or(field);
        let value = number.parse::<f64>().ok()?;
        if !value.is_finite() {
            return None;
        }
        *slot = value;
    }
    Some(matrix)
}

pub(super) fn apply(shadow: &mut Value, input: &str) {
    // The converter reads the translation separately from v:shadow/@offset.
    let Some([xx, xy, yx, yy, _, _]) = components(input) else {
        return;
    };
    let coefficient = |value: f64| (value / 65535.0 * 100000.0).trunc();
    let [sx, sy, kx, ky] = [xx, yy, yx, xy].map(coefficient);
    // Reject the matrix as a unit if DrawingML cannot represent it. Preserve
    // the color, offset and opacity of the original shadow in that case.
    if [sx, sy]
        .iter()
        .any(|v| !(i32::MIN as f64..=i32::MAX as f64).contains(v))
        || kx.abs() >= 90.0 * 60000.0
        || ky.abs() >= 90.0 * 60000.0
    {
        return;
    }
    for (key, raw, value) in [("scaleX", xx, sx), ("scaleY", yy, sy)] {
        if !(0.999..=1.001).contains(&raw) {
            shadow[key] = json!(value / 100000.0);
        }
    }
    for (key, raw, value) in [("skewX", yx, kx), ("skewY", xy, ky)] {
        if !(0.0..=0.001).contains(&raw) {
            shadow[key] = json!(value / 60000.0);
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn sparse_matrix_preserves_axis_defaults_and_uses_the_native_skew_order() {
        let mut shadow = json!({"distance":5});
        apply(&mut shadow, " , -13107f, 32768F, ,13,7");
        assert_eq!(
            shadow,
            json!({"distance":5, "skewX":50000.0/60000.0, "skewY":-20000.0/60000.0})
        );
    }

    #[test]
    fn malformed_or_unrepresentable_matrix_never_applies_a_partial_transform() {
        for matrix in [
            "1,,,1",
            "1,0,0,1,0,0,0",
            "32768f,NaN",
            "32768f,,,,inf",
            "32768f,1e8",
            "1e12",
        ] {
            let mut shadow = json!({"opacity":0.25});
            apply(&mut shadow, matrix);
            assert_eq!(shadow, json!({"opacity":0.25}));
        }
    }
}
