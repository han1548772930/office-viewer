//! Bounded scanline execution of DrawingML effects over retained RGBA layers.

use office_wasm_bridge::RetainedBuffer;
use std::collections::BTreeMap;

use serde::{Deserialize, Serialize};

use crate::ComputeError;
use crate::drawingml_effects_pixels::{self as pixels, Pixel};
use crate::drawingml_effects_plan::{self as graph, EffectNode, Operation, Plan};

pub const DRAWINGML_EFFECT_ENGINE: &str = "drawingml-effects-1";
const MAX_PIXELS: usize = 16_000_000;

#[derive(Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct DrawingMLEffectParams {
    pub schema_version: u32,
    pub width: usize,
    pub height: usize,
    pub shape_width: f64,
    pub shape_height: f64,
    pub origin_x: f64,
    pub origin_y: f64,
    pub ratio_x: f64,
    pub ratio_y: f64,
    #[serde(default)]
    pub rotation: f64,
    /// Transient raster preparation; never part of a persisted DrawingML graph.
    #[serde(default)]
    pub source_transform: Option<String>,
    pub layer_count: usize,
    pub sources: BTreeMap<String, usize>,
    pub fills: BTreeMap<String, usize>,
    pub graph: EffectNode,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DrawingMLEffectMemory {
    pub input_bytes: usize,
    pub output_bytes: usize,
    pub estimated_peak_bytes: usize,
}

pub struct DrawingMLEffects {
    params: DrawingMLEffectParams,
    plan: Plan,
    layers: RetainedBuffer<u8>,
    retained: Vec<Option<Vec<u8>>>,
    cursor: usize,
    scanline: usize,
    stage: usize,
    source_scanline: usize,
    output: Vec<u8>,
    scratch: Vec<u8>,
    completed_units: usize,
    total_units: usize,
    surface_bytes: usize,
    maximum_bytes: usize,
}

fn invalid(message: &str) -> ComputeError {
    ComputeError::invalid(format!("DrawingML effects: {message}"))
}

fn surface(bytes: usize) -> Result<Vec<u8>, ComputeError> {
    let mut output = Vec::new();
    output
        .try_reserve_exact(bytes)
        .map_err(|_| ComputeError::memory())?;
    output.resize(bytes, 0);
    Ok(output)
}

fn blur_radius(operation: &Operation, ratio: f64) -> usize {
    let radius = match operation.kind.as_str() {
        "blur" | "glow" | "softEdge" => operation.number("rad"),
        "outerShdw" | "innerShdw" | "reflection" => operation.number("blurRad"),
        _ => 0.0,
    };
    (radius * ratio / 3.0).round().clamp(0.0, 32768.0) as usize
}

impl DrawingMLEffectParams {
    pub fn memory_estimate(&self) -> Result<DrawingMLEffectMemory, ComputeError> {
        if self.schema_version != 1
            || self.width == 0
            || self.height == 0
            || self.width > 16384
            || self.height > 16384
            || !(1..=graph::MAX_NODES + 5).contains(&self.layer_count)
            || [
                self.shape_width,
                self.shape_height,
                self.ratio_x,
                self.ratio_y,
            ]
            .iter()
            .any(|value| !value.is_finite() || *value <= 0.0 || *value > 1e6)
            || [self.origin_x, self.origin_y]
                .iter()
                .any(|value| !value.is_finite() || value.abs() > 1e9)
            || !self.rotation.is_finite()
            || self.rotation.abs() > 1e9
            || self
                .source_transform
                .as_deref()
                .is_some_and(|kind| kind != "signatureWhiteRemoval")
        {
            return Err(invalid("schema, dimensions or raster transform"));
        }
        let pixels = self
            .width
            .checked_mul(self.height)
            .filter(|pixels| {
                *pixels
                    <= if self.source_transform.is_some() {
                        4096 * 4096
                    } else {
                        MAX_PIXELS
                    }
            })
            .ok_or_else(ComputeError::memory)?;
        let output_bytes = pixels.checked_mul(4).ok_or_else(ComputeError::memory)?;
        let input_bytes = output_bytes
            .checked_mul(self.layer_count)
            .ok_or_else(ComputeError::memory)?;
        // Exact liveness is checked after compiling. This includes retained JS
        // inputs/output, linear-memory layers and two temporary pass surfaces.
        let estimated_peak_bytes = input_bytes
            .checked_mul(2)
            .and_then(|bytes| bytes.checked_add(output_bytes.checked_mul(4)?))
            .and_then(|bytes| bytes.checked_add(8 * 1024 * 1024))
            .ok_or_else(ComputeError::memory)?;
        Ok(DrawingMLEffectMemory {
            input_bytes,
            output_bytes,
            estimated_peak_bytes,
        })
    }
}

impl DrawingMLEffects {
    pub fn new(
        layers: impl Into<RetainedBuffer<u8>>,
        mut params: DrawingMLEffectParams,
        maximum_bytes: usize,
    ) -> Result<Self, ComputeError> {
        let layers = layers.into();
        let memory = params.memory_estimate()?;
        if layers.len() != memory.input_bytes {
            return Err(invalid("packed layer length"));
        }
        let placeholder = EffectNode {
            kind: "cont".into(),
            attributes: BTreeMap::new(),
            colors: Vec::new(),
            fill: None,
            children: Vec::new(),
        };
        let plan = graph::compile(
            std::mem::replace(&mut params.graph, placeholder),
            &params.sources,
            &params.fills,
            params.layer_count,
        )?;
        let retained_bytes = memory
            .output_bytes
            .checked_mul(plan.peak_surfaces + 2)
            .and_then(|bytes| bytes.checked_add(layers.len()))
            .ok_or_else(ComputeError::memory)?;
        if retained_bytes > maximum_bytes {
            return Err(ComputeError::memory());
        }
        let ratio = params.ratio_x.max(params.ratio_y);
        let total_units = plan
            .order
            .iter()
            .map(|id| {
                if plan.nodes[*id].kind == "source" {
                    1
                } else if blur_radius(&plan.nodes[*id], ratio) > 0 {
                    (params.width + params.height) * 3 + params.height
                } else {
                    params.height
                }
            })
            .sum::<usize>()
            .max(1)
            + if params.source_transform.is_some() {
                params.height
            } else {
                0
            };
        let retained = (0..plan.nodes.len()).map(|_| None).collect();
        Ok(Self {
            params,
            plan,
            layers,
            retained,
            cursor: 0,
            scanline: 0,
            stage: 0,
            source_scanline: 0,
            output: Vec::new(),
            scratch: Vec::new(),
            completed_units: 0,
            total_units,
            surface_bytes: memory.output_bytes,
            maximum_bytes,
        })
    }

    pub fn progress(&self) -> f64 {
        (self.completed_units as f64 / self.total_units as f64).min(1.0)
    }

    pub fn step(&mut self, scanlines: u32) -> Result<bool, ComputeError> {
        let mut budget = scanlines.clamp(1, 256) as usize;
        // ONLYOFFICE 9.4 sdkjs/word/sdk-all-min.js:1735-1736, Qkg, fixed
        // 99dbe255893b82fba46b82b337c571eb7d41f668: preserve RGB and existing
        // transparency; fade luminance 50..230 and remove brighter pixels.
        // Adapted to retained Rust input and scanline yields, without another
        // pixel buffer or a second JavaScript implementation.
        while budget > 0
            && self.params.source_transform.is_some()
            && self.source_scanline < self.params.height
        {
            let start = self.source_scanline * self.params.width * 4;
            for pixel in self.layers[start..start + self.params.width * 4].chunks_exact_mut(4) {
                let luminance = (299.0 * f64::from(pixel[0])
                    + 587.0 * f64::from(pixel[1])
                    + 114.0 * f64::from(pixel[2]))
                    / 1000.0;
                if luminance >= 230.0 {
                    pixel[3] = 0;
                } else if luminance > 50.0 {
                    pixel[3] = pixel[3].min((255.0 * (230.0 - luminance) / 180.0).round() as u8);
                }
            }
            self.source_scanline += 1;
            self.completed_units += 1;
            budget -= 1;
        }
        while budget > 0 && self.cursor < self.plan.order.len() {
            let id = self.plan.order[self.cursor];
            let operation = &self.plan.nodes[id];
            if operation.kind == "source" {
                self.cursor += 1;
                self.completed_units += 1;
                budget -= 1;
                continue;
            }
            if self.output.is_empty() {
                let resident = self
                    .retained
                    .iter()
                    .filter_map(Option::as_ref)
                    .map(Vec::len)
                    .sum::<usize>();
                if resident + self.layers.len() + self.surface_bytes * 2 > self.maximum_bytes {
                    return Err(ComputeError::memory());
                }
                self.output = surface(self.surface_bytes)?;
            }
            let width = self.params.width;
            let height = self.params.height;
            let radius = blur_radius(operation, self.params.ratio_x.max(self.params.ratio_y));
            if radius > 0 && self.stage < 6 {
                if self.scratch.is_empty() {
                    self.scratch = surface(self.surface_bytes)?;
                }
                let horizontal = self.stage % 2 == 0;
                if self.stage == 0 {
                    let input = source(
                        &self.plan,
                        &self.retained,
                        &self.layers,
                        self.surface_bytes,
                        operation.inputs[0],
                    )?;
                    pixels::blur_row(
                        input,
                        &mut self.output,
                        width,
                        height,
                        self.scanline,
                        radius,
                        horizontal,
                    );
                } else if horizontal {
                    pixels::blur_row(
                        &self.scratch,
                        &mut self.output,
                        width,
                        height,
                        self.scanline,
                        radius,
                        true,
                    );
                } else {
                    pixels::blur_row(
                        &self.output,
                        &mut self.scratch,
                        width,
                        height,
                        self.scanline,
                        radius,
                        false,
                    );
                }
                self.scanline += 1;
                self.completed_units += 1;
                budget -= 1;
                if self.scanline == if horizontal { height } else { width } {
                    self.stage += 1;
                    self.scanline = 0;
                }
                continue;
            }
            for x in 0..width {
                let offset = (self.scanline * width + x) * 4;
                let read = |index: usize| -> Result<&[u8], ComputeError> {
                    source(
                        &self.plan,
                        &self.retained,
                        &self.layers,
                        self.surface_bytes,
                        operation.inputs[index],
                    )
                };
                let input = read(0)?;
                let pixel = pixels::read(input, offset);
                let filtered = if radius > 0 {
                    self.scratch.as_slice()
                } else {
                    input
                };
                let local = (
                    self.params.origin_x + (x as f64 + 0.5) / self.params.ratio_x,
                    self.params.origin_y + (self.scanline as f64 + 0.5) / self.params.ratio_y,
                );
                let result = effect_pixel(
                    operation,
                    pixel,
                    input,
                    filtered,
                    &read,
                    &self.layers,
                    offset,
                    local,
                    &self.params,
                    self.surface_bytes,
                )?;
                pixels::write(&mut self.output, offset, result);
            }
            self.scanline += 1;
            self.completed_units += 1;
            budget -= 1;
            if self.scanline == height {
                self.retained[id] = Some(std::mem::take(&mut self.output));
                self.scratch = Vec::new();
                for input in &operation.inputs {
                    self.plan.uses[*input] -= 1;
                    if self.plan.uses[*input] == 0 {
                        self.retained[*input] = None;
                    }
                }
                self.cursor += 1;
                self.scanline = 0;
                self.stage = 0;
            }
        }
        Ok(self.cursor == self.plan.order.len())
    }

    pub fn take_result(&mut self) -> Result<Vec<u8>, ComputeError> {
        if self.cursor != self.plan.order.len() {
            return Err(invalid("result is not complete"));
        }
        self.retained[self.plan.output]
            .take()
            .ok_or_else(|| invalid("result already consumed"))
    }
}

fn source<'a>(
    plan: &Plan,
    retained: &'a [Option<Vec<u8>>],
    layers: &'a [u8],
    bytes: usize,
    id: usize,
) -> Result<&'a [u8], ComputeError> {
    if plan.nodes[id].kind == "source" {
        let layer = plan.nodes[id]
            .layer
            .ok_or_else(|| invalid("special source layer was not prepared"))?;
        return layers
            .get(layer * bytes..(layer + 1) * bytes)
            .ok_or_else(|| invalid("source layer bounds"));
    }
    retained[id]
        .as_deref()
        .ok_or_else(|| invalid("released dependency"))
}

fn effect_pixel<'a>(
    operation: &Operation,
    pixel: Pixel,
    input: &[u8],
    filtered: &[u8],
    read: &impl Fn(usize) -> Result<&'a [u8], ComputeError>,
    layers: &[u8],
    offset: usize,
    local: (f64, f64),
    params: &DrawingMLEffectParams,
    bytes: usize,
) -> Result<Pixel, ComputeError> {
    let color = || {
        operation
            .colors
            .first()
            .copied()
            .unwrap_or([0.0; 4])
            .map(f64::from)
    };
    let result = match operation.kind.as_str() {
        "cont" if operation.inputs.len() == 1 => pixel,
        "cont" => {
            let mut value = [0.0; 4];
            for index in 0..operation.inputs.len() {
                value = pixels::over(value, pixels::read(read(index)?, offset), "over");
            }
            value
        }
        "effect" => pixel,
        "alphaMod" => {
            let mut value = pixel;
            value[3] *= pixels::read(read(1)?, offset)[3];
            value
        }
        "blend" => pixels::over(
            pixel,
            pixels::read(read(1)?, offset),
            operation.text("blend"),
        ),
        "fill" | "fillOverlay" => {
            let layer = operation
                .layer
                .ok_or_else(|| invalid("effect fill layer"))?;
            let mut fill = pixels::read(&layers[layer * bytes..(layer + 1) * bytes], offset);
            fill[3] *= pixel[3];
            if operation.kind == "fill" {
                fill
            } else {
                pixels::over(pixel, fill, operation.text("blend"))
            }
        }
        "blur" => {
            if operation
                .attributes
                .get("grow")
                .and_then(serde_json::Value::as_bool)
                == Some(false)
                && (local.0 < 0.0
                    || local.1 < 0.0
                    || local.0 > params.shape_width
                    || local.1 > params.shape_height)
            {
                [0.0; 4]
            } else {
                pixels::read(filtered, offset)
            }
        }
        "softEdge" => {
            let mut value = pixel;
            if operation.number("rad") > 0.0 {
                value[3] *= pixels::read(filtered, offset)[3];
            }
            value
        }
        "glow" => {
            let mut glow = color();
            glow[3] *= pixels::read(filtered, offset)[3];
            pixels::over(glow, pixel, "over")
        }
        "relOff" => pixels::sample(
            input,
            params.width,
            params.height,
            (local.0 - params.origin_x - operation.number("tx") * params.shape_width)
                * params.ratio_x
                - 0.5,
            (local.1 - params.origin_y - operation.number("ty") * params.shape_height)
                * params.ratio_y
                - 0.5,
        ),
        "prstShdw" => preset_shadow(operation, pixel, filtered, local, params),
        "xfrm" | "reflection" | "outerShdw" | "innerShdw" => {
            let reflection = operation.kind == "reflection";
            let transformed = pixels::affine_sample(
                operation,
                filtered,
                (params.width, params.height),
                local,
                (params.shape_width, params.shape_height),
                (params.origin_x, params.origin_y),
                (params.ratio_x, params.ratio_y),
                reflection,
                params.rotation,
            );
            if operation.kind == "xfrm" {
                transformed
            } else if reflection {
                pixels::over(transformed, pixel, "over")
            } else {
                let mut shadow = color();
                shadow[3] *= if operation.kind == "innerShdw" {
                    (1.0 - transformed[3]) * pixel[3]
                } else {
                    transformed[3]
                };
                if operation.kind == "innerShdw" {
                    pixels::over(pixel, shadow, "over")
                } else {
                    pixels::over(shadow, pixel, "over")
                }
            }
        }
        "alphaOutset" => {
            let radius = (operation.number("rad").abs() * params.ratio_x.max(params.ratio_y)).ceil()
                as usize;
            let diameter = radius
                .checked_mul(2)
                .and_then(|value| value.checked_add(1))
                .ok_or_else(ComputeError::memory)?;
            if diameter
                .checked_mul(diameter)
                .and_then(|value| value.checked_mul(params.width))
                .and_then(|value| value.checked_mul(params.height))
                .is_none_or(|work| work > 32_000_000)
            {
                return Err(invalid(
                    "alpha morphology exceeds the admitted pixel work budget",
                ));
            }
            let x = offset / 4 % params.width;
            let y = offset / 4 / params.width;
            let dilate = operation.number("rad") >= 0.0;
            let mut value = pixel;
            for dy in -(radius as isize)..=radius as isize {
                for dx in -(radius as isize)..=radius as isize {
                    if dx * dx + dy * dy > (radius * radius) as isize {
                        continue;
                    }
                    let next = pixels::sample(
                        input,
                        params.width,
                        params.height,
                        x as f64 + dx as f64,
                        y as f64 + dy as f64,
                    );
                    if if dilate {
                        next[3] > value[3]
                    } else {
                        next[3] < value[3]
                    } {
                        value = next;
                    }
                }
            }
            value
        }
        _ => pixels::color_effect(operation, pixel),
    };
    Ok(result)
}

fn preset_shadow(
    operation: &Operation,
    pixel: Pixel,
    filtered: &[u8],
    local: (f64, f64),
    params: &DrawingMLEffectParams,
) -> Pixel {
    use serde_json::Value;
    let preset = operation
        .text("prst")
        .strip_prefix("shdw")
        .and_then(|value| value.parse::<u8>().ok())
        .unwrap_or(1);
    let mut shadow = operation.clone();
    shadow.kind = "outerShdw".into();
    if [3, 4, 7, 8, 11, 12, 15, 16, 19, 20].contains(&preset) {
        shadow.attributes.insert("algn".into(), Value::from("b"));
        shadow.attributes.insert(
            "sy".into(),
            Value::from(if [7, 8, 15, 16].contains(&preset) {
                -0.5
            } else if preset == 20 {
                -1.0
            } else {
                0.5
            }),
        );
        if preset == 3 {
            shadow.attributes.insert("ky".into(), Value::from(40.89));
        } else if [7, 11, 15].contains(&preset) {
            shadow.attributes.insert("kx".into(), Value::from(40.89));
        } else if [4, 8, 12, 16].contains(&preset) {
            shadow.attributes.insert("kx".into(), Value::from(-40.89));
        }
    } else if preset == 9 || preset == 10 {
        shadow.attributes.insert(
            "algn".into(),
            Value::from(if preset == 9 { "tl" } else { "br" }),
        );
        let scale = if preset == 9 { 0.75 } else { 1.25 };
        shadow.attributes.insert("sx".into(), Value::from(scale));
        shadow.attributes.insert("sy".into(), Value::from(scale));
    }
    let paint = |effect: &Operation, lighten: bool| {
        let sample = pixels::affine_sample(
            effect,
            filtered,
            (params.width, params.height),
            local,
            (params.shape_width, params.shape_height),
            (params.origin_x, params.origin_y),
            (params.ratio_x, params.ratio_y),
            false,
            params.rotation,
        );
        let mut color = effect
            .colors
            .first()
            .copied()
            .unwrap_or([0.0; 4])
            .map(f64::from);
        if lighten {
            for channel in &mut color[..3] {
                *channel = (*channel + 0.4).min(1.0);
            }
        }
        color[3] *= sample[3];
        color
    };
    let first = paint(&shadow, false);
    let behind = if [13, 17, 18].contains(&preset) {
        let key = if preset == 13 { "dist" } else { "dir" };
        let value = if preset == 13 {
            shadow.number(key) * 2.0
        } else {
            (shadow.number(key) + 180.0) % 360.0
        };
        shadow.attributes.insert(key.into(), Value::from(value));
        pixels::over(paint(&shadow, true), first, "over")
    } else {
        first
    };
    pixels::over(behind, pixel, "over")
}

#[cfg(test)]
mod tests {
    use super::{DrawingMLEffectParams, DrawingMLEffects};

    fn params(graph: serde_json::Value) -> DrawingMLEffectParams {
        serde_json::from_value(serde_json::json!({"schemaVersion":1,"width":2,"height":1,
            "shapeWidth":2,"shapeHeight":1,"originX":0,"originY":0,"ratioX":1,"ratioY":1,
            "layerCount":1,"sources":{"owner":0},"fills":{},"graph":graph}))
        .expect("effect fixture must match the shared schema")
    }

    #[test]
    fn scalar_alpha_and_duotone_process_pixels_in_the_retained_kernel() {
        let graph = serde_json::json!({"kind":"cont","attributes":{"type":"tree"},"children":[
            {"kind":"alphaModFix","attributes":{"amt":0.5}},
            {"kind":"duotone","attributes":{},"colors":[{"color":"#000000","opacity":1},{"color":"#ffffff","opacity":1}]}]});
        let mut kernel = DrawingMLEffects::new(
            vec![255, 0, 0, 255, 0, 255, 0, 128],
            params(graph),
            1_000_000,
        )
        .expect("bounded graph must initialize");
        while !kernel.step(1).expect("scanline should compute") {}
        let result = kernel
            .take_result()
            .expect("complete output must be owned once");
        assert_eq!(&result[..4], &[54, 54, 54, 128]);
        assert_eq!(&result[4..], &[182, 182, 182, 64]);
        assert!(
            kernel.take_result().is_err(),
            "consumed output must not be duplicated"
        );
    }

    #[test]
    fn signature_background_preserves_rgb_and_existing_alpha_with_bounded_progress() {
        let graph = serde_json::json!({"kind":"cont","attributes":{"type":"tree"},"children":[]});
        let mut parameters = params(graph);
        parameters.width = 4;
        parameters.height = 2;
        parameters.source_transform = Some("signatureWhiteRemoval".into());
        let input = vec![
            50, 50, 50, 100, 51, 51, 51, 255, 140, 140, 140, 255, 230, 230, 230, 255, 255, 255,
            255, 0, 0, 0, 0, 30, 255, 0, 0, 128, 250, 240, 235, 255,
        ];
        let mut kernel = DrawingMLEffects::new(input.clone(), parameters, 1_000_000)
            .expect("signature pixels must fit the retained input budget");
        assert!(
            !kernel
                .step(1)
                .expect("one signature scanline makes bounded progress"),
            "a partial source transform must not publish its output"
        );
        assert!(
            kernel.progress() > 0.0 && kernel.progress() < 1.0,
            "reported progress includes the actual source scanlines"
        );
        assert!(
            kernel.take_result().is_err(),
            "incomplete signature pixels cannot be published"
        );
        while !kernel
            .step(1)
            .expect("remaining signature scanlines must complete")
        {}
        let result = kernel
            .take_result()
            .expect("completed signature owns its output");
        for (index, alpha) in [100, 254, 128, 0, 0, 30, 128, 0].into_iter().enumerate() {
            assert_eq!(
                result[index * 4 + 3],
                alpha,
                "signature threshold or existing transparency changed"
            );
            assert_eq!(
                &result[index * 4..index * 4 + 3],
                &input[index * 4..index * 4 + 3],
                "background removal must retain original RGB channels"
            );
        }
        assert_eq!(
            kernel.progress(),
            1.0,
            "completed scanlines must report completion"
        );
    }

    #[test]
    fn unknown_signature_preparation_is_rejected_before_any_pixel_mutation() {
        let graph = serde_json::json!({"kind":"cont","attributes":{},"children":[]});
        let mut parameters = params(graph);
        parameters.source_transform = Some("unregistered".into());
        assert!(
            DrawingMLEffects::new(vec![0; 8], parameters, 1_000_000).is_err(),
            "unknown source transforms must never silently become no-ops"
        );
    }

    #[test]
    fn named_forward_cycles_and_memory_admission_are_rejected_before_pixels() {
        let graph = serde_json::json!({"kind":"cont","attributes":{"type":"tree","name":"loop"},"children":[{"kind":"effect","attributes":{"ref":"loop"}}]});
        assert!(
            DrawingMLEffects::new(vec![0; 8], params(graph), 1_000_000).is_err(),
            "a named input cycle must never run"
        );
        let graph = serde_json::json!({"kind":"cont","attributes":{},"children":[]});
        assert!(
            DrawingMLEffects::new(vec![0; 8], params(graph), 8).is_err(),
            "working surfaces must fit the explicit task budget"
        );
    }

    #[test]
    fn referenced_source_blends_use_the_prepared_layer_and_not_the_owner() {
        let graph = serde_json::json!({"kind":"cont","attributes":{"type":"tree"},"children":[
            {"kind":"blend","attributes":{"blend":"mult"},"children":[{"kind":"cont","attributes":{},"children":[{"kind":"effect","attributes":{"ref":"fill"}}]}]}]});
        let mut params = params(graph);
        params.layer_count = 2;
        params.sources.insert("fill".into(), 1);
        let layers = vec![
            255, 0, 0, 255, 0, 255, 0, 255, 0, 0, 255, 255, 255, 255, 255, 128,
        ];
        let mut kernel = DrawingMLEffects::new(layers, params, 1_000_000)
            .expect("two prepared layers must be accepted");
        while !kernel.step(1).expect("source-dependent graph must step") {}
        assert_eq!(
            kernel.take_result().expect("complete blend result"),
            [0, 0, 0, 255, 0, 255, 0, 255]
        );
    }

    #[test]
    fn affine_translation_moves_rgba_and_never_publishes_an_incomplete_pass() {
        let graph = serde_json::json!({"kind":"cont","attributes":{"type":"tree"},"children":[
            {"kind":"xfrm","attributes":{"tx":1,"ty":0}}]});
        let mut kernel = DrawingMLEffects::new(
            vec![255, 0, 0, 255, 0, 255, 0, 255],
            params(graph),
            1_000_000,
        )
        .expect("finite transform must initialize");
        assert!(!kernel.step(1).expect("first step admits the source"));
        assert!(
            kernel.take_result().is_err(),
            "partial pixels cannot be published on cancellation"
        );
        while !kernel
            .step(1)
            .expect("remaining transform scanlines must complete")
        {}
        assert_eq!(
            kernel.take_result().expect("complete shifted output"),
            [0, 0, 0, 0, 255, 0, 0, 255]
        );
    }

    #[test]
    fn blur_retains_red_at_translucent_edges_instead_of_darkening_straight_rgb() {
        let graph = serde_json::json!({"kind":"cont","attributes":{"type":"tree"},"children":[
            {"kind":"blur","attributes":{"rad":3}}]});
        let mut params = params(graph);
        params.width = 7;
        params.height = 7;
        params.shape_width = 7.0;
        params.shape_height = 7.0;
        let mut pixels = vec![0; 7 * 7 * 4];
        let center = (3 * 7 + 3) * 4;
        pixels[center..center + 4].copy_from_slice(&[255, 0, 0, 255]);
        let mut kernel =
            DrawingMLEffects::new(pixels, params, 1_000_000).expect("bounded blur must initialize");
        while !kernel
            .step(2)
            .expect("separable pass must make scanline progress")
        {}
        let result = kernel.take_result().expect("complete blur output");
        assert!(
            result.chunks_exact(4).filter(|pixel| pixel[3] > 0).count() > 1,
            "a real radius must spread alpha beyond its source pixel"
        );
        assert!(
            result
                .chunks_exact(4)
                .filter(|pixel| pixel[3] > 0)
                .all(|pixel| pixel[0] == 255 && pixel[1] == 0 && pixel[2] == 0),
            "premultiplied filtering preserves source hue at translucent edges"
        );
    }
}
