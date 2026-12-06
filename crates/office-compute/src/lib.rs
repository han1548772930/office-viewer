mod office_password;
#[cfg(target_arch = "wasm32")]
mod office_password_wasm;
#[cfg(target_arch = "wasm32")]
pub use office_password_wasm::{create_office_password, OfficePasswordOwner, OfficePasswordResult};
mod aggregate;
mod chart;
#[cfg(target_arch = "wasm32")]
mod chart_wasm;
mod checkbox;
#[cfg(target_arch = "wasm32")]
mod checkbox_wasm;
mod document_bidi;
mod document_grammar;
#[cfg(target_arch = "wasm32")]
mod document_grammar_wasm;
pub use document_grammar::{DocumentGrammar, DocumentGrammarIssue, DocumentGrammarResult};
#[cfg(target_arch = "wasm32")]
pub use document_grammar_wasm::{DocumentGrammarOwner, create_document_grammar};
#[cfg(test)]
mod document_grammar_tests;
#[cfg(all(test, target_arch = "wasm32"))]
mod document_grammar_wasm_tests;
#[cfg(target_arch = "wasm32")]
mod document_spelling_wasm;
#[cfg(target_arch = "wasm32")]
pub use document_spelling_wasm::{DocumentSpellingDictionary, create_document_spelling_dictionary};
#[cfg(target_arch = "wasm32")]
mod document_bidi_wasm;
mod document_shaping;
#[cfg(target_arch = "wasm32")]
mod document_shaping_wasm;
mod drawingml_effects;
mod drawingml_effects_pixels;
mod drawingml_effects_plan;
#[cfg(target_arch = "wasm32")]
mod drawingml_effects_wasm;
mod error;
mod filter;
mod goal_seek;
#[cfg(target_arch = "wasm32")]
mod goal_seek_wasm;
mod linear_program;
#[cfg(target_arch = "wasm32")]
mod linear_program_wasm;
mod formula_numeric;
#[cfg(target_arch = "wasm32")]
mod formula_numeric_wasm;
mod pivot;
#[cfg(target_arch = "wasm32")]
mod pivot_wasm;
mod sheet_range;
#[cfg(target_arch = "wasm32")]
mod sheet_range_wasm;
#[cfg(target_arch = "wasm32")]
mod native_cell_metadata_wasm;
mod slicer;
#[cfg(target_arch = "wasm32")]
mod slicer_wasm;
mod sort;
mod remove_duplicates;
#[cfg(target_arch = "wasm32")]
mod remove_duplicates_wasm;
mod text_to_columns;
#[cfg(target_arch = "wasm32")]
mod text_to_columns_wasm;
mod sparkline;
#[cfg(target_arch = "wasm32")]
mod sparkline_wasm;
mod validation_list_query;
mod mail_merge_query;
mod mail_merge_query_plan;
#[cfg(target_arch = "wasm32")]
mod mail_merge_query_wasm;
#[cfg(target_arch = "wasm32")]
mod validation_list_query_wasm;
#[cfg(target_arch = "wasm32")]
mod wasm_api;

pub use aggregate::{NumericAggregate, NumericStatistics};
pub use chart::{
    ChartJob, ChartMemoryEstimate, ChartSegment, ChartSeries, ChartStatistics,
    ChartStatisticsParams, ChartStatisticsResult, ChartTrendlineFit, ErrorDirection, ErrorSides,
    ErrorValueType, HistogramBinning, QuartileMethod, TrendType, WaterfallStackType,
};
#[cfg(target_arch = "wasm32")]
pub use chart_wasm::*;
pub use checkbox::{CheckboxCells, CheckboxCellsMemory, CheckboxCellsParams, CheckboxCellsResult};
#[cfg(target_arch = "wasm32")]
pub use checkbox_wasm::*;
pub use document_bidi::{
    DOCUMENT_BIDI_UNICODE_VERSION, DocumentBidi, DocumentBidiMemory, DocumentBidiParams,
    DocumentBidiResult,
};
#[cfg(target_arch = "wasm32")]
pub use document_bidi_wasm::*;
pub use document_shaping::{
    DOCUMENT_SHAPING_ENGINE_VERSION, DocumentShaping, DocumentShapingMemory, DocumentShapingParams,
    DocumentShapingResult, DocumentShapingVariation,
};
#[cfg(target_arch = "wasm32")]
pub use document_shaping_wasm::*;
pub use drawingml_effects::{
    DRAWINGML_EFFECT_ENGINE, DrawingMLEffectMemory, DrawingMLEffectParams, DrawingMLEffects,
};
pub use drawingml_effects_plan::{EffectColor, EffectNode};
#[cfg(target_arch = "wasm32")]
pub use drawingml_effects_wasm::{
    DrawingMLEffectResult, DrawingMLEffectStepper, create_drawingml_effects,
};
pub use error::{ComputeError, MAX_ELEMENTS, MAX_KEYS, MAX_ROWS};
pub use filter::NumericFilter;
pub use goal_seek::{GoalSeek, GoalSeekParams, GoalSeekState, GoalSeekStatus};
#[cfg(target_arch = "wasm32")]
pub use goal_seek_wasm::{GoalSeekOwner, create_goal_seek};
pub use linear_program::{LinearProgram, LinearProgramParams, LinearProgramState, LinearProgramStatus};
#[cfg(target_arch = "wasm32")]
pub use linear_program_wasm::{LinearProgramOwner, create_linear_program};
pub use formula_numeric::{
    FormulaNumeric, FormulaNumericMemory, FormulaNumericOperation, FormulaNumericParams,
    FormulaNumericResult,
};
#[cfg(target_arch = "wasm32")]
pub use formula_numeric_wasm::*;
pub use pivot::{PivotAggregateBatch, PivotAggregateParams, PivotAggregateTable};
#[cfg(target_arch = "wasm32")]
pub use pivot_wasm::*;
pub use sheet_range::{
    SHEET_RANGE_BATCH_CELLS, SHEET_RANGE_POSITION_STRIDE, SheetRangeCursor, SheetRangeDirection,
    SheetRangeParams,
};
#[cfg(target_arch = "wasm32")]
pub use sheet_range_wasm::*;
#[cfg(target_arch = "wasm32")]
pub use native_cell_metadata_wasm::{SheetCellMetadataProjection, project_sheet_cell_metadata};
pub use slicer::{
    SLICER_BLANK, SLICER_BOOLEAN, SLICER_DATE, SLICER_ERROR, SLICER_NO_TEXT, SLICER_NUMBER,
    SLICER_STRING, SlicerCrossFilter, SlicerMembers, SlicerMembersMemory, SlicerMembersParams,
    SlicerMembersResult, SlicerQueryMode, SlicerSortOrder,
};
#[cfg(target_arch = "wasm32")]
pub use slicer_wasm::*;
pub use sort::StableNumericSort;
pub use remove_duplicates::{RemoveDuplicates, RemoveDuplicatesParams};
#[cfg(target_arch = "wasm32")]
pub use remove_duplicates_wasm::*;
pub use text_to_columns::{TextToColumns, TextToColumnsMemory, TextToColumnsParams, TextToColumnsResult};
#[cfg(target_arch = "wasm32")]
pub use text_to_columns_wasm::{create_text_to_columns, TextToColumnsOwnedResult, TextToColumnsStepper};
pub use sparkline::{
    SparklineSamples, SparklineSamplesMemory, SparklineSamplesParams, SparklineSamplesResult,
    SparklineSamplesSeries, SparklineSamplesSummary,
};
#[cfg(target_arch = "wasm32")]
pub use sparkline_wasm::*;
pub use validation_list_query::{
    ValidationListQuery, ValidationListQueryMemory, ValidationListQueryParams,
    ValidationListQueryResult,
};
pub use mail_merge_query::MailMergeQuery;
pub use mail_merge_query_plan::{MailMergeComparison, MailMergeInstruction, MailMergeOperand, MailMergeOrder, MailMergeQueryMemory, MailMergeQueryParams};
#[cfg(target_arch = "wasm32")]
pub use mail_merge_query_wasm::{create_mail_merge_query, TypedMailMergeQuery, TypedMailMergeQueryResult};
#[cfg(target_arch = "wasm32")]
pub use validation_list_query_wasm::*;
#[cfg(target_arch = "wasm32")]
pub use wasm_api::*;

#[cfg(test)]
mod tests;

#[cfg(all(test, target_arch = "wasm32"))]
mod office_password_wasm_tests;
#[cfg(all(test, target_arch = "wasm32"))]
mod mail_merge_query_wasm_tests;
