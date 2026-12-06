#[path = "protection/office_password.rs"]
mod office_password;
#[cfg(target_arch = "wasm32")]
#[path = "protection/office_password_wasm.rs"]
mod office_password_wasm;
#[cfg(target_arch = "wasm32")]
pub use office_password_wasm::{create_office_password, OfficePasswordOwner, OfficePasswordResult};
#[path = "spreadsheet/data/aggregate.rs"]
mod aggregate;
mod chart;
#[cfg(target_arch = "wasm32")]
#[path = "chart/chart_wasm.rs"]
mod chart_wasm;
#[path = "spreadsheet/checkbox/mod.rs"]
mod checkbox;
#[cfg(target_arch = "wasm32")]
#[path = "spreadsheet/checkbox/checkbox_wasm.rs"]
mod checkbox_wasm;
#[path = "document/layout/document_bidi.rs"]
mod document_bidi;
#[path = "document/proofing/document_grammar.rs"]
mod document_grammar;
#[cfg(target_arch = "wasm32")]
#[path = "document/proofing/document_grammar_wasm.rs"]
mod document_grammar_wasm;
pub use document_grammar::{DocumentGrammar, DocumentGrammarIssue, DocumentGrammarResult};
#[cfg(target_arch = "wasm32")]
pub use document_grammar_wasm::{DocumentGrammarOwner, create_document_grammar};
#[cfg(test)]
#[path = "document/proofing/document_grammar_tests.rs"]
mod document_grammar_tests;
#[cfg(all(test, target_arch = "wasm32"))]
#[path = "document/proofing/document_grammar_wasm_tests.rs"]
mod document_grammar_wasm_tests;
#[cfg(target_arch = "wasm32")]
#[path = "document/proofing/document_spelling_wasm.rs"]
mod document_spelling_wasm;
#[cfg(target_arch = "wasm32")]
pub use document_spelling_wasm::{DocumentSpellingDictionary, create_document_spelling_dictionary};
#[cfg(target_arch = "wasm32")]
#[path = "document/layout/document_bidi_wasm.rs"]
mod document_bidi_wasm;
#[path = "document/layout/document_shaping.rs"]
mod document_shaping;
#[cfg(target_arch = "wasm32")]
#[path = "document/layout/document_shaping_wasm.rs"]
mod document_shaping_wasm;
#[path = "drawing/effects/drawingml_effects.rs"]
mod drawingml_effects;
#[path = "drawing/effects/drawingml_effects_pixels.rs"]
mod drawingml_effects_pixels;
#[path = "drawing/effects/drawingml_effects_plan.rs"]
mod drawingml_effects_plan;
#[cfg(target_arch = "wasm32")]
#[path = "drawing/effects/drawingml_effects_wasm.rs"]
mod drawingml_effects_wasm;
#[path = "runtime/error.rs"]
mod error;
#[path = "spreadsheet/data/filter.rs"]
mod filter;
#[path = "spreadsheet/solver/goal_seek.rs"]
mod goal_seek;
#[cfg(target_arch = "wasm32")]
#[path = "spreadsheet/solver/goal_seek_wasm.rs"]
mod goal_seek_wasm;
#[path = "spreadsheet/solver/linear_program.rs"]
mod linear_program;
#[cfg(target_arch = "wasm32")]
#[path = "spreadsheet/solver/linear_program_wasm.rs"]
mod linear_program_wasm;
#[path = "spreadsheet/formula/mod.rs"]
mod formula_numeric;
#[cfg(target_arch = "wasm32")]
#[path = "spreadsheet/formula/formula_numeric_wasm.rs"]
mod formula_numeric_wasm;
#[path = "spreadsheet/pivot/pivot.rs"]
mod pivot;
#[cfg(target_arch = "wasm32")]
#[path = "spreadsheet/pivot/pivot_wasm.rs"]
mod pivot_wasm;
#[path = "spreadsheet/data/sheet_range.rs"]
mod sheet_range;
#[cfg(target_arch = "wasm32")]
#[path = "spreadsheet/data/sheet_range_wasm.rs"]
mod sheet_range_wasm;
#[cfg(target_arch = "wasm32")]
#[path = "spreadsheet/data/native_cell_metadata_wasm.rs"]
mod native_cell_metadata_wasm;
#[path = "spreadsheet/slicer/mod.rs"]
mod slicer;
#[cfg(target_arch = "wasm32")]
#[path = "spreadsheet/slicer/slicer_wasm.rs"]
mod slicer_wasm;
#[path = "spreadsheet/data/sort.rs"]
mod sort;
#[path = "spreadsheet/data/remove_duplicates.rs"]
mod remove_duplicates;
#[cfg(target_arch = "wasm32")]
#[path = "spreadsheet/data/remove_duplicates_wasm.rs"]
mod remove_duplicates_wasm;
#[path = "spreadsheet/data/text_to_columns.rs"]
mod text_to_columns;
#[cfg(target_arch = "wasm32")]
#[path = "spreadsheet/data/text_to_columns_wasm.rs"]
mod text_to_columns_wasm;
#[path = "spreadsheet/sparkline/sparkline.rs"]
mod sparkline;
#[cfg(target_arch = "wasm32")]
#[path = "spreadsheet/sparkline/sparkline_wasm.rs"]
mod sparkline_wasm;
#[path = "spreadsheet/validation/mod.rs"]
mod validation_list_query;
#[path = "document/mail_merge/mail_merge_query.rs"]
mod mail_merge_query;
#[path = "document/mail_merge/mail_merge_query_plan.rs"]
mod mail_merge_query_plan;
#[cfg(target_arch = "wasm32")]
#[path = "document/mail_merge/mail_merge_query_wasm.rs"]
mod mail_merge_query_wasm;
#[cfg(target_arch = "wasm32")]
#[path = "spreadsheet/validation/validation_list_query_wasm.rs"]
mod validation_list_query_wasm;
#[cfg(target_arch = "wasm32")]
#[path = "runtime/wasm_api.rs"]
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
#[path = "runtime/tests.rs"]
mod tests;

#[cfg(all(test, target_arch = "wasm32"))]
#[path = "protection/office_password_wasm_tests.rs"]
mod office_password_wasm_tests;
#[cfg(all(test, target_arch = "wasm32"))]
#[path = "document/mail_merge/mail_merge_query_wasm_tests.rs"]
mod mail_merge_query_wasm_tests;
