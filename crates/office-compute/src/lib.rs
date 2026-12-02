mod aggregate;
mod chart;
mod error;
mod filter;
mod sort;
mod slicer;
mod checkbox;
mod validation_list_query;
mod formula_numeric;
mod document_bidi;
mod document_shaping;
mod drawingml_effects;
mod drawingml_effects_plan;
mod drawingml_effects_pixels;
#[cfg(target_arch = "wasm32")]
mod drawingml_effects_wasm;
mod sheet_range;
mod pivot;
#[cfg(target_arch = "wasm32")]
mod pivot_wasm;
#[cfg(target_arch = "wasm32")]
mod wasm_api;
#[cfg(target_arch = "wasm32")]
mod chart_wasm;
#[cfg(target_arch = "wasm32")]
mod slicer_wasm;
#[cfg(target_arch = "wasm32")]
mod checkbox_wasm;
#[cfg(target_arch = "wasm32")]
mod validation_list_query_wasm;
#[cfg(target_arch = "wasm32")]
mod formula_numeric_wasm;
#[cfg(target_arch = "wasm32")]
mod document_bidi_wasm;
#[cfg(target_arch = "wasm32")]
mod document_shaping_wasm;
#[cfg(target_arch = "wasm32")]
mod sheet_range_wasm;

pub use aggregate::{NumericAggregate, NumericStatistics};
pub use pivot::{PivotAggregateParams, PivotAggregateTable, PivotAggregateBatch};
#[cfg(target_arch = "wasm32")]
pub use pivot_wasm::*;
pub use chart::{ChartJob, ChartMemoryEstimate, ChartSegment, ChartSeries, ChartStatistics,
    ChartStatisticsParams, ChartStatisticsResult, ChartTrendlineFit, ErrorDirection,
    ErrorSides, ErrorValueType, HistogramBinning, QuartileMethod, TrendType, WaterfallStackType};
pub use error::{ComputeError, MAX_ELEMENTS, MAX_KEYS, MAX_ROWS};
pub use filter::NumericFilter;
pub use checkbox::{CheckboxCells, CheckboxCellsParams, CheckboxCellsResult, CheckboxCellsMemory};
pub use validation_list_query::{ValidationListQuery, ValidationListQueryParams, ValidationListQueryResult, ValidationListQueryMemory};
pub use formula_numeric::{FormulaNumeric, FormulaNumericMemory, FormulaNumericOperation, FormulaNumericParams, FormulaNumericResult};
pub use document_bidi::{DocumentBidi, DocumentBidiParams, DocumentBidiResult, DocumentBidiMemory, DOCUMENT_BIDI_UNICODE_VERSION};
pub use document_shaping::{DocumentShaping, DocumentShapingParams, DocumentShapingResult, DocumentShapingMemory, DocumentShapingVariation, DOCUMENT_SHAPING_ENGINE_VERSION};
pub use drawingml_effects::{DrawingMLEffectMemory, DrawingMLEffectParams, DrawingMLEffects, DRAWINGML_EFFECT_ENGINE};
pub use drawingml_effects_plan::{EffectColor, EffectNode};
#[cfg(target_arch = "wasm32")]
pub use drawingml_effects_wasm::{create_drawingml_effects, DrawingMLEffectResult, DrawingMLEffectStepper};
pub use sort::StableNumericSort;
pub use sheet_range::{SheetRangeCursor, SheetRangeParams, SheetRangeDirection, SHEET_RANGE_POSITION_STRIDE, SHEET_RANGE_BATCH_CELLS};
pub use slicer::{SlicerMembers, SlicerMembersParams, SlicerMembersResult, SlicerMembersMemory,
    SlicerQueryMode, SlicerSortOrder, SlicerCrossFilter, SLICER_NO_TEXT, SLICER_BLANK, SLICER_NUMBER,
    SLICER_DATE, SLICER_STRING, SLICER_BOOLEAN, SLICER_ERROR};
#[cfg(target_arch = "wasm32")]
pub use wasm_api::*;
#[cfg(target_arch = "wasm32")]
pub use chart_wasm::*;
#[cfg(target_arch = "wasm32")]
pub use slicer_wasm::*;
#[cfg(target_arch = "wasm32")]
pub use checkbox_wasm::*;
#[cfg(target_arch = "wasm32")]
pub use validation_list_query_wasm::*;
#[cfg(target_arch = "wasm32")]
pub use formula_numeric_wasm::*;
#[cfg(target_arch = "wasm32")]
pub use document_bidi_wasm::*;
#[cfg(target_arch = "wasm32")]
pub use document_shaping_wasm::*;
#[cfg(target_arch = "wasm32")]
pub use sheet_range_wasm::*;

#[cfg(test)]
mod tests;
