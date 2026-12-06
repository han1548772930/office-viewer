//! Typed local grammar adapter. Text crosses JS/WASM once; diagnostics use a bounded DTO.

use js_sys::Uint16Array;
use office_wasm_bridge::{BoundaryCopyStats, BridgeError, TaskControl, TaskKind};
use serde::{Deserialize, Serialize};
use wasm_bindgen::prelude::{JsValue, wasm_bindgen};

use crate::ComputeError;
use crate::document_grammar::{
    DOCUMENT_GRAMMAR_MAX_OUTPUT, DOCUMENT_GRAMMAR_MAX_UNITS, DOCUMENT_GRAMMAR_WORKING_ESTIMATE,
    DocumentGrammar,
};

fn error(value: ComputeError) -> JsValue {
    office_wasm_bridge::error_to_js(BridgeError::new(value.code, value.message))
}

/// Owns a curated rule group; release on language eviction, cancellation or Worker disposal.
#[wasm_bindgen]
pub struct DocumentGrammarOwner {
    inner: DocumentGrammar,
    transfer: BoundaryCopyStats,
}

/// The host yields before constructing or invoking this synchronous upstream engine.
#[wasm_bindgen]
pub fn create_document_grammar(language: &str) -> Result<DocumentGrammarOwner, JsValue> {
    Ok(DocumentGrammarOwner {
        inner: DocumentGrammar::new(language).map_err(error)?,
        transfer: BoundaryCopyStats::default(),
    })
}

#[wasm_bindgen]
impl DocumentGrammarOwner {
    /// Analyze one bounded text unit. The main thread terminates the Worker on cancellation.
    pub fn check(&mut self, text: Uint16Array, control: JsValue) -> Result<JsValue, JsValue> {
        #[derive(Deserialize)]
        #[serde(deny_unknown_fields)]
        struct Control {
            context: TaskControl,
            #[serde(default)]
            exclusions: crate::document_grammar::DocumentGrammarExclusions,
        }
        let control: Control = office_wasm_bridge::from_control(control)?;
        control
            .context
            .validate(TaskKind::DocumentGrammar)
            .map_err(office_wasm_bridge::error_to_js)?;
        control
            .context
            .budget
            .check_input(text.length() as usize * 2)
            .map_err(office_wasm_bridge::error_to_js)?;
        control
            .context
            .budget
            .check_output(DOCUMENT_GRAMMAR_MAX_OUTPUT)
            .map_err(office_wasm_bridge::error_to_js)?;
        control
            .context
            .budget
            .check_working(DOCUMENT_GRAMMAR_WORKING_ESTIMATE)
            .map_err(office_wasm_bridge::error_to_js)?;
        if text.length() as usize > DOCUMENT_GRAMMAR_MAX_UNITS {
            return Err(error(ComputeError::invalid(
                "Grammar paragraph exceeds the job limit",
            )));
        }
        self.transfer.control_dto_conversions += 1;
        let text = office_wasm_bridge::copy_text_units_in(
            &text,
            control.context.budget.max_input_bytes,
            &mut self.transfer,
        )?;
        let result = self
            .inner
            .check_excluding(&text, &control.exclusions)
            .map_err(error)?;
        #[derive(Serialize)]
        struct Reply<'a> {
            context: &'a TaskControl,
            result: &'a crate::document_grammar::DocumentGrammarResult,
        }
        self.transfer.control_dto_conversions += 1;
        office_wasm_bridge::to_control(&Reply {
            context: &control.context,
            result: &result,
        })
    }

    /// DTO conversions are reported separately from binary copies. There is no zero-copy output.
    pub fn transfer_stats(&mut self) -> Result<JsValue, JsValue> {
        self.transfer.control_dto_conversions += 1;
        office_wasm_bridge::to_control(&self.transfer)
    }
}
