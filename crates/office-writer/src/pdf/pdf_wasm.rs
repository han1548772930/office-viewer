use crate::{pdf::PdfDocument, wasm_api::ExportResult};
use office_wasm_bridge::{self as bridge, BoundaryCopyStats, BridgeError, TaskControl, TaskKind};
use serde::{Deserialize, Serialize};
use wasm_bindgen::prelude::*;

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct Page {
    version: u32,
    index: usize,
    width: f64,
    height: f64,
    pixel_width: u32,
    pixel_height: u32,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct Progress {
    pages: usize,
    retained_bytes: usize,
    peak_working_bytes: usize,
    input_bytes: u64,
}

fn released() -> JsValue {
    bridge::error_to_js(BridgeError::new(
        "PDF_WRITER_RELEASED",
        "PDF writer was finished, released or failed",
    ))
}

#[wasm_bindgen]
pub struct PdfWriter {
    document: Option<PdfDocument>,
    context: TaskControl,
    transfer: BoundaryCopyStats,
}

#[wasm_bindgen]
pub fn create_pdf_writer_utf8(
    control: JsValue,
    title: js_sys::Uint8Array,
) -> Result<PdfWriter, JsValue> {
    let context: TaskControl = bridge::from_control(control)?;
    context
        .validate(TaskKind::Export)
        .map_err(bridge::error_to_js)?;
    let title_bytes = title.length() as usize;
    if title_bytes > 65_536 {
        return Err(bridge::error_to_js(BridgeError::new(
            "PDF_INVALID_INPUT",
            "PDF title exceeds 65536 UTF-8 bytes",
        )));
    }
    context
        .budget
        .check_input(title_bytes)
        .map_err(bridge::error_to_js)?;
    context
        .budget
        .check_working(title_bytes.saturating_mul(2))
        .map_err(bridge::error_to_js)?;
    let mut transfer = BoundaryCopyStats {
        control_dto_conversions: 1,
        ..Default::default()
    };
    let bytes = bridge::copy_bytes_in(
        &title,
        context
            .budget
            .max_input_bytes
            .min(context.budget.max_working_bytes / 2)
            .min(65_536),
        &mut transfer,
    )?;
    // Validate and move the existing allocation into String: there is one
    // boundary copy, with no additional Rust title buffer or hidden glue copy.
    let title = String::from_utf8(bytes.into_vec()).map_err(|_| {
        bridge::error_to_js(BridgeError::new(
            "PDF_INVALID_INPUT",
            "PDF title is not valid UTF-8",
        ))
    })?;
    let document = PdfDocument::new_with_external_input(
        title,
        context.budget.max_output_bytes as usize,
        context.budget.max_working_bytes as usize,
        title_bytes,
    )
    .map_err(|error| bridge::to_control(&error).unwrap_or_else(|error| error))?;
    Ok(PdfWriter {
        document: Some(document),
        context,
        transfer,
    })
}

#[wasm_bindgen]
impl PdfWriter {
    pub fn progress(&mut self) -> Result<JsValue, JsValue> {
        let document = self.document.as_ref().ok_or_else(released)?;
        self.transfer.control_dto_conversions += 1;
        bridge::to_control(&Progress {
            pages: document.page_count(),
            retained_bytes: document.retained_bytes(),
            peak_working_bytes: document.peak_working_bytes(),
            input_bytes: self.transfer.input_bytes,
        })
    }

    /// The page buffer is copied once into WASM, then written into the retained
    /// PDF stream. No linear-memory buffer or view escapes this owner.
    pub fn append_page(
        &mut self,
        page: JsValue,
        input: js_sys::Uint8Array,
    ) -> Result<JsValue, JsValue> {
        let mut document = self.document.take().ok_or_else(released)?;
        let page: Page = bridge::from_control(page)?;
        self.transfer.control_dto_conversions += 1;
        if page.version != 1 || page.index != document.page_count() {
            return Err(bridge::error_to_js(BridgeError::new(
                "WASM_CONTROL_INVALID",
                "PDF page sequence or version is invalid",
            )));
        }
        let input_bytes = input.length() as usize;
        let consumed = usize::try_from(self.transfer.input_bytes).unwrap_or(usize::MAX);
        self.context
            .budget
            .check_input(consumed.saturating_add(input_bytes))
            .map_err(bridge::error_to_js)?;
        self.context
            .budget
            .check_working(
                document
                    .retained_bytes()
                    .saturating_add(input_bytes.saturating_mul(2)),
            )
            .map_err(bridge::error_to_js)?;
        let remaining_input =
            (self.context.budget.max_input_bytes as usize).saturating_sub(consumed);
        let remaining_working = (self.context.budget.max_working_bytes as usize)
            .saturating_sub(document.retained_bytes())
            / 2;
        let bytes = bridge::copy_bytes_in(
            &input,
            remaining_input.min(remaining_working) as u32,
            &mut self.transfer,
        )?;
        document
            .append_page_with_external_input(
                page.width,
                page.height,
                page.pixel_width,
                page.pixel_height,
                &bytes,
                input_bytes,
            )
            .map_err(|error| bridge::to_control(&error).unwrap_or_else(|error| error))?;
        let value = Progress {
            pages: document.page_count(),
            retained_bytes: document.retained_bytes(),
            peak_working_bytes: document.peak_working_bytes(),
            input_bytes: self.transfer.input_bytes,
        };
        self.transfer.control_dto_conversions += 1;
        let output = bridge::to_control(&value)?;
        self.document = Some(document);
        Ok(output)
    }

    pub fn finish(&mut self) -> Result<ExportResult, JsValue> {
        let document = self.document.take().ok_or_else(released)?;
        let bytes = document
            .finish()
            .map_err(|error| bridge::to_control(&error).unwrap_or_else(|error| error))?;
        self.context
            .budget
            .check_output(bytes.len())
            .map_err(bridge::error_to_js)?;
        self.context
            .budget
            .check_working(bytes.capacity().saturating_add(bytes.len()))
            .map_err(bridge::error_to_js)?;
        Ok(ExportResult::from_parts(
            bytes,
            Vec::new(),
            self.context.clone(),
            self.transfer.clone(),
        ))
    }
}

#[cfg(test)]
#[path = "pdf_wasm_tests.rs"]
mod tests;
