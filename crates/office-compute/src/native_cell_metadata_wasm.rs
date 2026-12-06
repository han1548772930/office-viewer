//! A bounded IO projection within the existing sheetRange clipboard task.
//! Each invocation owns one source; the Worker checks cancellation between sources
//! and uses the established kill/recreate path for a nonresponsive XML operation.

use std::io::{self, Write};

use js_sys::Uint8Array;
use office_io_common::conditional_format_xml::XML_FRAGMENT_ELEMENT_LIMIT;
use office_io_common::native_cell_metadata::{self as metadata, CellMetadataBinding, CellMetadataCatalog};
use office_wasm_bridge::{self as bridge, BoundaryCopyStats, BridgeError, TaskControl, TaskKind};
use serde::{Deserialize, Serialize};
use wasm_bindgen::prelude::{JsValue, wasm_bindgen};

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct Control { context: TaskControl, binding_count: usize, input_bytes: usize }

#[derive(Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
struct Input { catalog: CellMetadataCatalog, bindings: Vec<CellMetadataBinding> }

fn invalid(reason: impl Into<String>) -> JsValue {
    bridge::error_to_js(BridgeError::new("COMPUTE_INVALID_INPUT", reason))
}

fn xml_working(bytes: usize) -> usize {
    // A conservative planning allowance for Element/string/map overhead and two
    // live XML trees. This is an estimate, not measured JS/WASM heap usage.
    let elements = (bytes / 4).min(XML_FRAGMENT_ELEMENT_LIMIT);
    bytes.saturating_mul(8).saturating_add(elements.saturating_mul(1024))
}

fn working(input: &Input, bytes: usize) -> usize {
    let mut xml = input.catalog.sources.iter().map(|source| xml_working(source.xml.len())).sum::<usize>();
    for source in &input.catalog.sources {
        for package in [&source.package, &source.workbook_package].into_iter().flatten() {
            for part in &package.parts {
                if part.content_type.ends_with("+xml") || part.content_type.ends_with("/xml") {
                    xml = xml.saturating_add(xml_working(part.data_base64.len() / 4 * 3));
                }
            }
        }
    }
    bytes.saturating_mul(4).saturating_add(xml)
        .saturating_add(input.bindings.len().saturating_mul(256))
}

struct Count(usize);
impl Write for Count {
    fn write(&mut self, data: &[u8]) -> io::Result<usize> {
        self.0 = self.0.checked_add(data.len()).ok_or_else(|| io::Error::other("metadata output counter overflow"))?;
        Ok(data.len())
    }
    fn flush(&mut self) -> io::Result<()> { Ok(()) }
}

/// Independent output bytes; neither an input lease nor WASM linear memory is exposed.
#[wasm_bindgen]
pub struct SheetCellMetadataProjection {
    bytes: Vec<u8>, context: TaskControl, transfer: BoundaryCopyStats,
}

#[wasm_bindgen]
pub fn project_sheet_cell_metadata(input: Uint8Array, control: JsValue)
    -> Result<SheetCellMetadataProjection, JsValue> {
    bridge::reject_linear_memory_input(&input.buffer())?;
    let control: Control = bridge::from_control(control)?;
    control.context.validate(TaskKind::SheetRange).map_err(bridge::error_to_js)?;
    if input.length() as usize != control.input_bytes || !(1..=1_000_000).contains(&control.binding_count) {
        return Err(invalid("CELL_METADATA_INVALID: projection input size/count is invalid"));
    }
    control.context.budget.check_input(control.input_bytes).map_err(bridge::error_to_js)?;
    control.context.budget.check_working(control.input_bytes.saturating_mul(4)).map_err(bridge::error_to_js)?;
    let mut transfer = BoundaryCopyStats { control_dto_conversions: 1, json_conversions: 1, ..Default::default() };
    let bytes = bridge::copy_bytes_in(&input, control.context.budget.max_input_bytes, &mut transfer)?;
    let source: Input = serde_json::from_slice(&bytes).map_err(|error| invalid(error.to_string()))?;
    if source.catalog.sources.len() != 1 || source.bindings.len() != control.binding_count {
        return Err(invalid("CELL_METADATA_INVALID: each projection invocation must own one source"));
    }
    let allowance = working(&source, control.input_bytes);
    control.context.budget.check_working(allowance).map_err(bridge::error_to_js)?;
    let projection = metadata::project(&source.catalog, &source.bindings).map_err(invalid)?;
    let mut count = Count(0);
    serde_json::to_writer(&mut count, &projection).map_err(|error| invalid(error.to_string()))?;
    control.context.budget.check_output(count.0).map_err(bridge::error_to_js)?;
    control.context.budget.check_working(allowance.saturating_add(count.0.saturating_mul(2))).map_err(bridge::error_to_js)?;
    let mut output = Vec::new();
    output.try_reserve_exact(count.0).map_err(|_| bridge::error_to_js(BridgeError::new("WASM_MEMORY_LIMIT", "metadata output allocation failed")))?;
    serde_json::to_writer(&mut output, &projection).map_err(|error| invalid(error.to_string()))?;
    transfer.json_conversions += 1;
    Ok(SheetCellMetadataProjection { bytes: output, context: control.context, transfer })
}

#[wasm_bindgen]
impl SheetCellMetadataProjection {
    pub fn copy_bytes(&mut self) -> Result<Uint8Array, JsValue> {
        self.context.budget.check_output(self.bytes.len()).map_err(bridge::error_to_js)?;
        self.context.budget.check_working(self.bytes.capacity().saturating_add(self.bytes.len())).map_err(bridge::error_to_js)?;
        bridge::copy_bytes_out(&self.bytes, &mut self.transfer)
    }
    pub fn metadata(&mut self) -> Result<JsValue, JsValue> {
        #[derive(Serialize)]
        #[serde(rename_all = "camelCase")]
        struct Metadata<'owner> { context: &'owner TaskControl, bytes: usize, transfer: &'owner BoundaryCopyStats }
        self.transfer.control_dto_conversions += 1;
        bridge::to_control(&Metadata { context: &self.context, bytes: self.bytes.len(), transfer: &self.transfer })
    }
}
