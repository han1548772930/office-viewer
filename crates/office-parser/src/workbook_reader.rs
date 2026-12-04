//! Completeness boundary shared by workbook imports and embedded chart workbooks.

use crate::model::{ParseErrorCode, ParseFailure};
use rxls::Workbook;

/// Opens the existing format reader without publishing a partial editable model.
///
/// rxls 0.1.4 can return `Ok` after its fixed 256 MiB text budget is exhausted.
/// Missing text cannot be reconstructed from that Workbook, including formula
/// caches and chart categories. Fail before projecting cells or native sidecars.
pub(crate) fn open(bytes: &[u8]) -> Result<Workbook, ParseFailure> {
    let workbook =
        Workbook::open(bytes).map_err(|error| ParseFailure::office_file(error.to_string()))?;
    require_complete(&workbook)?;
    Ok(workbook)
}

fn require_complete(workbook: &Workbook) -> Result<(), ParseFailure> {
    if workbook.text_truncated {
        return Err(ParseFailure::new(
            ParseErrorCode::ParserFailure,
            "Workbook text exceeds the reader allocation limit; no partial document was imported",
            Some("WORKBOOK_TEXT_LIMIT: rxls 0.1.4 reported incomplete text extraction".into()),
        ));
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::{open, require_complete};
    use crate::model::ParseErrorCode;
    use rxls::Workbook;

    #[test]
    fn a_partial_reader_result_is_an_error_even_when_other_cells_exist() {
        let mut workbook = Workbook::new();
        workbook.add_sheet("Data").write(0, 0, "retained text");
        workbook.text_truncated = true;
        let failure = require_complete(&workbook)
            .expect_err("partial extraction must never become an editable success result");
        assert!(
            matches!(failure.error.code, ParseErrorCode::ParserFailure),
            "resource exhaustion is not a corrupt source file"
        );
        assert!(
            failure
                .error
                .details
                .as_deref()
                .is_some_and(|value| value.starts_with("WORKBOOK_TEXT_LIMIT:")),
            "the resource failure must remain distinguishable in native and WASM diagnostics"
        );
    }

    #[test]
    fn complete_workbook_opens_with_unicode_text_intact() {
        let mut workbook = Workbook::new();
        workbook.add_sheet("Data").write(0, 0, "字形 😀");
        let bytes = workbook.to_xlsx();
        let reopened = open(&bytes).expect("complete workbook remains importable");
        assert!(
            !reopened.text_truncated,
            "a successful import must have complete text"
        );
        assert!(
            matches!(reopened.sheets[0].cell(0, 0), Some(rxls::Cell::Text(value)) if value == "字形 😀"),
            "native decoding must preserve the original Unicode text"
        );
    }

    #[test]
    fn malformed_source_retains_the_native_format_error() {
        let failure = open(b"not an office file").expect_err("invalid bytes cannot open");
        assert!(
            matches!(failure.error.code, ParseErrorCode::InvalidOfficeFile),
            "ordinary format errors must keep their existing classification"
        );
    }
}
