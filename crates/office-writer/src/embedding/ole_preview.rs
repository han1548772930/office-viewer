//! Convert a rendered, single-page preview without changing the OPC media type.
use crate::ExportError;
use image::{ImageFormat, ImageReader, Limits};
use std::io::{Cursor, Write};

const MAX_BYTES: usize = 3 * 1024 * 1024;
#[cfg(target_arch = "wasm32")]
const WORKING: usize = 64 * 1024 * 1024;

struct BoundedPreview {
    bytes: Vec<u8>,
    limit: usize,
    exceeded: bool,
}

impl Write for BoundedPreview {
    fn write(&mut self, data: &[u8]) -> std::io::Result<usize> {
        if data.len() > self.limit.saturating_sub(self.bytes.len()) {
            self.exceeded = true;
            return Err(std::io::Error::other("OLE preview exceeds output budget"));
        }
        self.bytes.extend_from_slice(data);
        Ok(data.len())
    }
    fn flush(&mut self) -> std::io::Result<()> {
        Ok(())
    }
}

fn encode(png: &[u8], mime: &str, limit: usize) -> Result<Vec<u8>, ExportError> {
    if !matches!(
        mime,
        "image/bmp" | "image/gif" | "image/emf" | "image/x-emf" | "image/wmf" | "image/x-wmf"
    ) || png.len() > MAX_BYTES
        || limit == 0
    {
        return Err(ExportError::invalid("Invalid OLE preview format or size"));
    }
    let mut reader = ImageReader::with_format(Cursor::new(png), ImageFormat::Png);
    let mut limits = Limits::default();
    limits.max_image_width = Some(8192);
    limits.max_image_height = Some(8192);
    limits.max_alloc = Some(16 * 1024 * 1024);
    reader.limits(limits);
    let invalid = |e: image::ImageError| ExportError::invalid(e.to_string());
    let frame = reader.decode().map_err(invalid)?;
    let (width, height) = (frame.width(), frame.height());
    if u64::from(width) * u64::from(height) > 3 * 1024 * 1024 {
        return Err(ExportError::invalid("OLE preview exceeds raster budget"));
    }
    // A static Office content preview is printed on white. Composite before
    // quantizing to GIF or exporting an opaque, widely supported 24-bit BMP.
    let mut pixels = frame.into_rgba8().into_raw();
    for i in 0..pixels.len() / 4 {
        let alpha = u32::from(pixels[4 * i + 3]);
        for channel in 0..3 {
            let value = u32::from(pixels[4 * i + channel]);
            pixels[3 * i + channel] = ((value * alpha + 255 * (255 - alpha) + 127) / 255) as u8;
        }
    }
    pixels.truncate(pixels.len() / 4 * 3);
    let mut out = BoundedPreview {
        bytes: Vec::new(),
        limit: limit.min(MAX_BYTES),
        exceeded: false,
    };
    if mime != "image/gif" && mime != "image/bmp" {
        return office_io_common::ole_metafile::encode(&pixels, width, height, mime, out.limit)
            .map_err(ExportError::invalid);
    }
    if mime == "image/bmp" {
        image::codecs::bmp::BmpEncoder::new(&mut out)
            .encode(&pixels, width, height, image::ExtendedColorType::Rgb8)
            .map_err(invalid)?;
    } else {
        image::codecs::gif::GifEncoder::new(&mut out)
            .encode(&pixels, width, height, image::ExtendedColorType::Rgb8)
            .map_err(invalid)?;
        // The encoder finalizes its trailer in Drop. Detect a short final write.
        if out.exceeded || out.bytes.last() != Some(&0x3b) {
            return Err(ExportError::invalid("Incomplete GIF preview"));
        }
    }
    Ok(out.bytes)
}

#[cfg(target_arch = "wasm32")]
#[wasm_bindgen::prelude::wasm_bindgen]
pub async fn write_ole_preview(
    input: js_sys::Uint8Array,
    mime: String,
    control: wasm_bindgen::JsValue,
) -> Result<crate::wasm_api::ExportResult, wasm_bindgen::JsValue> {
    use office_wasm_bridge::{self as bridge, BoundaryCopyStats, TaskControl, TaskKind};
    let context: TaskControl = bridge::from_control(control)?;
    context
        .validate(TaskKind::Export)
        .map_err(bridge::error_to_js)?;
    context
        .budget
        .check_working(WORKING)
        .map_err(bridge::error_to_js)?;
    let mut stats = BoundaryCopyStats {
        control_dto_conversions: 1,
        ..Default::default()
    };
    bridge::yield_to_browser().await?;
    let data = bridge::copy_bytes_in(
        &input,
        context.budget.max_input_bytes.min(MAX_BYTES as u32),
        &mut stats,
    )?;
    let bytes = encode(&data, &mime, context.budget.max_output_bytes as usize)
        .map_err(|error| wasm_bindgen::JsValue::from_str(&error.message))?;
    Ok(crate::wasm_api::ExportResult::from_parts(
        bytes,
        vec![],
        context,
        stats,
    ))
}

#[test]
fn previews_roundtrip_real_color_alpha_stride_and_limits() {
    use image::ImageEncoder;
    let mut png = Vec::new();
    image::codecs::png::PngEncoder::new(&mut png)
        .write_image(
            &[255, 0, 0, 255, 0, 0, 0, 128, 8, 9, 10, 0],
            3,
            1,
            image::ExtendedColorType::Rgba8,
        )
        .unwrap();
    for (mime, format) in [
        ("image/bmp", ImageFormat::Bmp),
        ("image/gif", ImageFormat::Gif),
    ] {
        let result = encode(&png, mime, MAX_BYTES).unwrap();
        assert_eq!(image::guess_format(&result).unwrap(), format);
        let decoded = image::load_from_memory_with_format(&result, format)
            .unwrap()
            .into_rgb8();
        assert_eq!(decoded.dimensions(), (3, 1));
        assert_eq!(
            decoded.into_raw(),
            [255, 0, 0, 127, 127, 127, 255, 255, 255]
        );
        assert!(encode(&png, mime, result.len() - 1).is_err());
        assert!(encode(&png[..12], mime, MAX_BYTES).is_err());
    }
    assert!(encode(&png, "application/octet-stream", MAX_BYTES).is_err());
    for (mime, dib, trailer) in [("emf", 168, 20), ("wmf", 96, 6)] {
        let name = format!("image/{mime}");
        let wrapped = encode(&png, &name, MAX_BYTES).unwrap();
        let end = wrapped.len() - trailer;
        assert_eq!(end - dib, 40 + 12);
        assert_eq!(
            &wrapped[dib + 40..end],
            &[0, 0, 255, 127, 127, 127, 255, 255, 255, 0, 0, 0]
        );
        assert_eq!(
            wrapped,
            encode(&png, &format!("image/x-{mime}"), wrapped.len()).unwrap()
        );
        assert!(encode(&png, &name, wrapped.len() - 1).is_err());
        let word = |at| u32::from_le_bytes(wrapped[at..at + 4].try_into().unwrap());
        if mime == "emf" {
            assert_eq!(word(48) as usize, wrapped.len());
            assert_eq!(word(92) as usize, end - 88);
            assert_eq!(word(end), 14);
        } else {
            assert_eq!(word(28) as usize * 2, wrapped.len() - 22);
            assert_eq!(word(68) as usize * 2, end - 68);
            assert_eq!(word(end), 3);
            assert_eq!(
                wrapped[..22]
                    .chunks_exact(2)
                    .fold(0, |a, v| a ^ u16::from_le_bytes([v[0], v[1]])),
                0
            );
        }
    }
}
