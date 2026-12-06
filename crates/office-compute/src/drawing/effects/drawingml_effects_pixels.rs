//! Straight RGBA storage, premultiplied filtering and source-over composition.

use super::drawingml_effects_plan::Operation;

pub(crate) type Pixel = [f64; 4];

pub(crate) fn read(bytes: &[u8], offset: usize) -> Pixel {
    [
        bytes[offset] as f64 / 255.0,
        bytes[offset + 1] as f64 / 255.0,
        bytes[offset + 2] as f64 / 255.0,
        bytes[offset + 3] as f64 / 255.0,
    ]
}

pub(crate) fn write(bytes: &mut [u8], offset: usize, pixel: Pixel) {
    for (index, value) in pixel.into_iter().enumerate() {
        bytes[offset + index] = (value.clamp(0.0, 1.0) * 255.0).round() as u8;
    }
}

pub(crate) fn sample(bytes: &[u8], width: usize, height: usize, x: f64, y: f64) -> Pixel {
    if !x.is_finite() || !y.is_finite() {
        return [0.0; 4];
    }
    let left = x.floor() as isize;
    let top = y.floor() as isize;
    let fx = x - left as f64;
    let fy = y - top as f64;
    let mut pixel = [0.0; 4];
    for (dx, dy, weight) in [
        (0, 0, (1.0 - fx) * (1.0 - fy)),
        (1, 0, fx * (1.0 - fy)),
        (0, 1, (1.0 - fx) * fy),
        (1, 1, fx * fy),
    ] {
        let (sx, sy) = (left + dx, top + dy);
        if sx < 0 || sy < 0 || sx >= width as isize || sy >= height as isize {
            continue;
        }
        let source = read(bytes, (sy as usize * width + sx as usize) * 4);
        for channel in 0..3 {
            pixel[channel] += source[channel] * source[3] * weight;
        }
        pixel[3] += source[3] * weight;
    }
    if pixel[3] > 0.0 {
        for channel in 0..3 {
            pixel[channel] /= pixel[3];
        }
    }
    pixel
}

pub(crate) fn over(background: Pixel, foreground: Pixel, mode: &str) -> Pixel {
    let alpha = foreground[3] + background[3] * (1.0 - foreground[3]);
    let mut output = [0.0, 0.0, 0.0, alpha];
    if alpha <= 0.0 {
        return output;
    }
    for channel in 0..3 {
        let (back, front) = (background[channel], foreground[channel]);
        let blend = match mode {
            "mult" => back * front,
            "screen" => 1.0 - (1.0 - back) * (1.0 - front),
            "darken" => back.min(front),
            "lighten" => back.max(front),
            _ => front,
        };
        output[channel] = ((1.0 - foreground[3]) * background[3] * back
            + (1.0 - background[3]) * foreground[3] * front
            + background[3] * foreground[3] * blend)
            / alpha;
    }
    output
}

fn premultiplied(pixel: Pixel) -> Pixel {
    [
        pixel[0] * pixel[3],
        pixel[1] * pixel[3],
        pixel[2] * pixel[3],
        pixel[3],
    ]
}

/// A separable box pass has constant work per pixel regardless of radius.
/// Three passes approximate a Gaussian; cancellation occurs between scanlines.
pub(crate) fn blur_row(
    input: &[u8],
    output: &mut [u8],
    width: usize,
    height: usize,
    row: usize,
    radius: usize,
    horizontal: bool,
) {
    let denominator = (radius * 2 + 1) as f64;
    if horizontal {
        let mut total = [0.0; 4];
        for x in 0..=radius.min(width.saturating_sub(1)) {
            let value = premultiplied(read(input, (row * width + x) * 4));
            for channel in 0..4 {
                total[channel] += value[channel];
            }
        }
        for x in 0..width {
            let mut pixel = [0.0, 0.0, 0.0, total[3] / denominator];
            if total[3] > 0.0 {
                for channel in 0..3 {
                    pixel[channel] = total[channel] / total[3];
                }
            }
            write(output, (row * width + x) * 4, pixel);
            if let Some(remove) = x.checked_sub(radius) {
                let value = premultiplied(read(input, (row * width + remove) * 4));
                for channel in 0..4 {
                    total[channel] -= value[channel];
                }
            }
            if let Some(add) = x.checked_add(radius + 1).filter(|add| *add < width) {
                let value = premultiplied(read(input, (row * width + add) * 4));
                for channel in 0..4 {
                    total[channel] += value[channel];
                }
            }
        }
    } else {
        let x = row;
        let mut total = [0.0; 4];
        for y in 0..=radius.min(height.saturating_sub(1)) {
            let value = premultiplied(read(input, (y * width + x) * 4));
            for channel in 0..4 {
                total[channel] += value[channel];
            }
        }
        for y in 0..height {
            let mut pixel = [0.0, 0.0, 0.0, total[3] / denominator];
            if total[3] > 0.0 {
                for channel in 0..3 {
                    pixel[channel] = total[channel] / total[3];
                }
            }
            write(output, (y * width + x) * 4, pixel);
            if let Some(remove) = y.checked_sub(radius) {
                let value = premultiplied(read(input, (remove * width + x) * 4));
                for channel in 0..4 {
                    total[channel] -= value[channel];
                }
            }
            if let Some(add) = y.checked_add(radius + 1).filter(|add| *add < height) {
                let value = premultiplied(read(input, (add * width + x) * 4));
                for channel in 0..4 {
                    total[channel] += value[channel];
                }
            }
        }
    }
}

fn hue_to_rgb(p: f64, q: f64, mut t: f64) -> f64 {
    t = t.rem_euclid(1.0);
    if t < 1.0 / 6.0 {
        p + (q - p) * 6.0 * t
    } else if t < 0.5 {
        q
    } else if t < 2.0 / 3.0 {
        p + (q - p) * (2.0 / 3.0 - t) * 6.0
    } else {
        p
    }
}

fn adjust_hsl(pixel: &mut Pixel, hue: f64, saturation: f64, luminance: f64) {
    let maximum = pixel[0].max(pixel[1]).max(pixel[2]);
    let minimum = pixel[0].min(pixel[1]).min(pixel[2]);
    let difference = maximum - minimum;
    let mut light = (maximum + minimum) / 2.0;
    let mut sat = if difference == 0.0 {
        0.0
    } else {
        difference / (1.0 - (2.0 * light - 1.0).abs()).max(1e-12)
    };
    let mut h = if difference == 0.0 {
        0.0
    } else if maximum == pixel[0] {
        ((pixel[1] - pixel[2]) / difference).rem_euclid(6.0)
    } else if maximum == pixel[1] {
        (pixel[2] - pixel[0]) / difference + 2.0
    } else {
        (pixel[0] - pixel[1]) / difference + 4.0
    } / 6.0;
    h = (h + hue / 360.0).rem_euclid(1.0);
    sat = (sat + saturation).clamp(0.0, 1.0);
    light = (light + luminance).clamp(0.0, 1.0);
    let q = if light < 0.5 {
        light * (1.0 + sat)
    } else {
        light + sat - light * sat
    };
    let p = 2.0 * light - q;
    pixel[0] = hue_to_rgb(p, q, h + 1.0 / 3.0);
    pixel[1] = hue_to_rgb(p, q, h);
    pixel[2] = hue_to_rgb(p, q, h - 1.0 / 3.0);
}

pub(crate) fn color_effect(operation: &Operation, mut pixel: Pixel) -> Pixel {
    let luminance = pixel[0] * 0.2126 + pixel[1] * 0.7152 + pixel[2] * 0.0722;
    let chosen = |index: usize| {
        operation
            .colors
            .get(index)
            .copied()
            .map(|value| value.map(f64::from))
            .unwrap_or([0.0; 4])
    };
    match operation.kind.as_str() {
        "alphaBiLevel" => {
            pixel[3] = if pixel[3] < operation.number("thresh") {
                0.0
            } else {
                1.0
            }
        }
        "alphaCeiling" => pixel[3] = if pixel[3] > 0.0 { 1.0 } else { 0.0 },
        "alphaFloor" => pixel[3] = if pixel[3] >= 1.0 { 1.0 } else { 0.0 },
        "alphaInv" => {
            pixel[3] = 1.0 - pixel[3];
            if !operation.colors.is_empty() {
                let color = chosen(0);
                pixel[..3].copy_from_slice(&color[..3]);
                pixel[3] *= color[3];
            }
        }
        "alphaModFix" => pixel[3] *= operation.number("amt"),
        "alphaRepl" => pixel[3] = operation.number("a"),
        "biLevel" => {
            let value = if luminance < operation.number("thresh") {
                0.0
            } else {
                1.0
            };
            pixel[..3].fill(value);
        }
        "grayscl" => pixel[..3].fill(luminance),
        "clrRepl" => {
            let color = chosen(0);
            pixel[..3].copy_from_slice(&color[..3]);
            pixel[3] *= color[3];
        }
        "clrChange" => {
            let from = chosen(0);
            if (0..3).all(|index| (pixel[index] - from[index]).abs() <= 1.0 / 255.0) {
                let color = chosen(1);
                pixel[..3].copy_from_slice(&color[..3]);
                if operation
                    .attributes
                    .get("useA")
                    .and_then(serde_json::Value::as_bool)
                    != Some(false)
                {
                    pixel[3] *= color[3];
                }
            }
        }
        "duotone" => {
            let low = chosen(0);
            let high = chosen(1);
            for index in 0..3 {
                pixel[index] = low[index] * (1.0 - luminance) + high[index] * luminance;
            }
            pixel[3] *= low[3] * (1.0 - luminance) + high[3] * luminance;
        }
        "hsl" => adjust_hsl(
            &mut pixel,
            operation.number("hue"),
            operation.number("sat"),
            operation.number("lum"),
        ),
        "lum" => {
            for value in &mut pixel[..3] {
                *value = (*value - 0.5) * (1.0 + operation.number("contrast"))
                    + 0.5
                    + operation.number("bright");
            }
        }
        "tint" => {
            let mut color = [1.0, 0.0, 0.0, 1.0];
            adjust_hsl(&mut color, operation.number("hue"), 0.0, 0.0);
            let amount = operation.number("amt");
            for index in 0..3 {
                pixel[index] = if amount >= 0.0 {
                    pixel[index] * (1.0 - amount) + color[index] * amount
                } else {
                    pixel[index] * (1.0 + amount)
                };
            }
        }
        _ => {}
    }
    pixel
}

pub(crate) fn affine_sample(
    operation: &Operation,
    input: &[u8],
    dimensions: (usize, usize),
    local: (f64, f64),
    shape: (f64, f64),
    origin: (f64, f64),
    ratio: (f64, f64),
    reflection: bool,
    rotation: f64,
) -> Pixel {
    let (width, height) = dimensions;
    let sx = operation
        .attributes
        .get("sx")
        .and_then(serde_json::Value::as_f64)
        .unwrap_or(1.0);
    let mut sy = operation
        .attributes
        .get("sy")
        .and_then(serde_json::Value::as_f64)
        .unwrap_or(1.0);
    if reflection {
        sy = -sy.abs();
    }
    let kx = operation.number("kx").to_radians().tan();
    let ky = operation.number("ky").to_radians().tan();
    let (mut a, mut b, mut c, mut d) = (sx, ky * sx, kx * sy, sy);
    let determinant = a * d - b * c;
    if determinant.abs() < 1e-12 {
        return [0.0; 4];
    }
    let alignment = operation.text("algn");
    let fixed_x = if operation.kind == "xfrm" || alignment.ends_with('l') || alignment == "l" {
        0.0
    } else if alignment.ends_with('r') || alignment == "r" {
        shape.0
    } else {
        shape.0 / 2.0
    };
    let fixed_y = if operation.kind == "xfrm" || alignment.starts_with('t') {
        0.0
    } else if alignment.starts_with('b') || alignment.is_empty() {
        shape.1
    } else {
        shape.1 / 2.0
    };
    let direction = operation.number("dir").to_radians();
    let mut tx = operation.number("tx") + direction.cos() * operation.number("dist");
    let mut ty = operation.number("ty") + direction.sin() * operation.number("dist");
    if operation
        .attributes
        .get("rotWithShape")
        .and_then(serde_json::Value::as_bool)
        == Some(false)
        && rotation != 0.0
    {
        let (sine, cosine) = rotation.to_radians().sin_cos();
        let (ra, rb, rc, rd) = (
            a * cosine + c * sine,
            b * cosine + d * sine,
            -a * sine + c * cosine,
            -b * sine + d * cosine,
        );
        (a, b, c, d) = (
            cosine * ra + sine * rb,
            -sine * ra + cosine * rb,
            cosine * rc + sine * rd,
            -sine * rc + cosine * rd,
        );
        (tx, ty) = (cosine * tx + sine * ty, -sine * tx + cosine * ty);
    }
    let e = fixed_x - a * fixed_x - c * fixed_y + tx;
    let f = fixed_y - b * fixed_x - d * fixed_y + ty;
    let source_x = (d * (local.0 - e) - c * (local.1 - f)) / determinant;
    let source_y = (-b * (local.0 - e) + a * (local.1 - f)) / determinant;
    let mut pixel = sample(
        input,
        width,
        height,
        (source_x - origin.0) * ratio.0 - 0.5,
        (source_y - origin.1) * ratio.1 - 0.5,
    );
    if reflection {
        let direction = operation.number("fadeDir").to_radians();
        let extent = shape.0 * direction.cos().abs() + shape.1 * direction.sin().abs();
        let projection = (source_x - shape.0 / 2.0) * direction.cos()
            + (source_y - shape.1 / 2.0) * direction.sin();
        let position = projection / extent.max(1e-12) + 0.5;
        let start = operation.number("stPos");
        let end = operation.number("endPos");
        let fraction = if (end - start).abs() < 1e-12 {
            if position < end { 0.0 } else { 1.0 }
        } else {
            ((position - start) / (end - start)).clamp(0.0, 1.0)
        };
        pixel[3] *=
            operation.number("stA") * (1.0 - fraction) + operation.number("endA") * fraction;
    }
    pixel
}
