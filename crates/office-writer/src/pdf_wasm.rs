use office_wasm_bridge::{BoundaryCopyStats, BridgeError, TaskControl, TaskKind, copy_bytes_in, error_to_js, from_control, to_control};
use serde::{Deserialize, Serialize};
use wasm_bindgen::prelude::*;
use crate::{pdf::PdfDocument, wasm_api::ExportResult};

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct Page { version: u32, index: usize, width: f64, height: f64, pixel_width: u32, pixel_height: u32 }

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct Progress { pages: usize, retained_bytes: usize, peak_working_bytes: usize, input_bytes: u64 }

fn released() -> JsValue {
    error_to_js(BridgeError::new("PDF_WRITER_RELEASED", "PDF writer was finished, released or failed"))
}

#[wasm_bindgen]
pub struct PdfWriter {
    document: Option<PdfDocument>, context: TaskControl, transfer: BoundaryCopyStats,
}

#[wasm_bindgen]
pub fn create_pdf_writer(control: JsValue, title: String) -> Result<PdfWriter, JsValue> {
    let context: TaskControl = from_control(control)?;
    context.validate(TaskKind::Export).map_err(error_to_js)?;
    context.budget.check_input(title.len()).map_err(error_to_js)?;
    context.budget.check_working(title.capacity()).map_err(error_to_js)?;
    let mut transfer = BoundaryCopyStats { control_dto_conversions: 1, ..Default::default() };
    // wasm-bindgen copies the UTF-8 String into this instance's memory.
    // This is separate from each transferable page's one buffer copy.
    transfer.input(title.len());
    let document = PdfDocument::new(title, context.budget.max_output_bytes as usize, context.budget.max_working_bytes as usize)
        .map_err(|error| to_control(&error).unwrap_or_else(|error| error))?;
    Ok(PdfWriter { document: Some(document), context, transfer })
}

#[wasm_bindgen]
impl PdfWriter {
    pub fn progress(&mut self) -> Result<JsValue, JsValue> {
        let document = self.document.as_ref().ok_or_else(released)?;
        self.transfer.control_dto_conversions += 1;
        to_control(&Progress { pages: document.page_count(), retained_bytes: document.retained_bytes(),
            peak_working_bytes: document.peak_working_bytes(), input_bytes: self.transfer.input_bytes })
    }

    /// The page buffer is copied once into WASM, then written into the retained
    /// PDF stream. No linear-memory buffer or view escapes this owner.
    pub fn append_page(&mut self, page: JsValue, input: js_sys::Uint8Array) -> Result<JsValue, JsValue> {
        let mut document = self.document.take().ok_or_else(released)?;
        let page: Page = from_control(page)?;
        self.transfer.control_dto_conversions += 1;
        if page.version != 1 || page.index != document.page_count() {
            return Err(error_to_js(BridgeError::new("WASM_CONTROL_INVALID", "PDF page sequence or version is invalid")));
        }
        self.context.budget.check_input(usize::try_from(self.transfer.input_bytes).unwrap_or(usize::MAX).saturating_add(input.length() as usize)).map_err(error_to_js)?;
        self.context.budget.check_working(document.retained_bytes().saturating_add(input.length() as usize)).map_err(error_to_js)?;
        let bytes = copy_bytes_in(&input, self.context.budget.max_input_bytes, &mut self.transfer)?;
        document.append_page(page.width, page.height, page.pixel_width, page.pixel_height, &bytes)
            .map_err(|error| to_control(&error).unwrap_or_else(|error| error))?;
        let value = Progress { pages: document.page_count(), retained_bytes: document.retained_bytes(),
            peak_working_bytes: document.peak_working_bytes(), input_bytes: self.transfer.input_bytes };
        self.transfer.control_dto_conversions += 1;
        let output = to_control(&value)?;
        self.document = Some(document); Ok(output)
    }

    pub fn finish(&mut self) -> Result<ExportResult, JsValue> {
        let document = self.document.take().ok_or_else(released)?;
        let bytes = document.finish().map_err(|error| to_control(&error).unwrap_or_else(|error| error))?;
        self.context.budget.check_output(bytes.len()).map_err(error_to_js)?;
        self.context.budget.check_working(bytes.capacity().saturating_add(bytes.len())).map_err(error_to_js)?;
        Ok(ExportResult::from_parts(bytes, Vec::new(), self.context.clone(), self.transfer.clone()))
    }
}

#[cfg(test)]
#[path = "pdf_wasm_tests.rs"]
mod tests;
