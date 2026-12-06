//! Incremental delimited text parsing for cells and file records. UTF-16 units preserve
//! spreadsheet strings, including unpaired surrogates, across the JS boundary.

use crate::ComputeError;
use office_wasm_bridge::RetainedBuffer;
use serde::Deserialize;
use std::mem;

#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct TextToColumnsParams {
    pub source_rows: usize,
    pub text_units: usize,
    pub delimiters: Vec<u32>,
    pub qualifier: u32,
    pub collapse: bool,
    pub max_columns: usize,
    pub max_output_cells: usize,
    /// File mode parses one source stream into at most this many records.
    /// Absent keeps the existing cell-local split contract.
    #[serde(default)]
    pub record_rows: Option<usize>,
}

#[derive(Debug)]
#[non_exhaustive]
pub struct TextToColumnsMemory {
    pub input_bytes: usize,
    pub output_bytes: usize,
    pub estimated_peak_bytes: usize,
}

impl TextToColumnsParams {
    /// Checks dimensions before any bulk allocation or boundary copy.
    pub fn memory_estimate(&self) -> Result<TextToColumnsMemory, ComputeError> {
        if self.source_rows > 1_048_576
            || self.text_units > 64 * 1024 * 1024
            || self.max_columns == 0
            || self.max_columns > 16_384
            || self.max_output_cells > 16_000_000
            || self.max_output_cells < self.source_rows
            || self.delimiters.len() > 6
            || self.delimiters.iter().any(|unit| *unit > 0xffff)
            || ![0, 34, 39].contains(&self.qualifier)
            || self.record_rows.is_some_and(|rows| {
                self.source_rows != 1
                    || rows == 0
                    || rows > 1_048_576
                    || self.delimiters.iter().any(|unit| [10, 13].contains(unit))
            })
        {
            return Err(ComputeError::invalid(
                "Invalid text-to-columns dimensions or options",
            ));
        }
        let input_bytes = (self.text_units + self.source_rows + 1) * 4;
        let output_rows = self
            .record_rows
            .unwrap_or(self.source_rows)
            .min(self.max_output_cells);
        let output_bytes = (self.text_units + self.max_output_cells + output_rows + 2) * 4;
        Ok(TextToColumnsMemory {
            input_bytes,
            output_bytes,
            estimated_peak_bytes: input_bytes * 2 + output_bytes * 2 + 8 * 1024 * 1024,
        })
    }
}

#[derive(Debug)]
#[non_exhaustive]
pub struct TextToColumnsResult {
    pub text: Vec<u32>,
    pub fields: Vec<u32>,
    pub rows: Vec<u32>,
}

/// Owns one unpublished result. Call `step` with a bounded code-unit budget,
/// then `take_result`; dropping the owner cancels without exposing partial data.
pub struct TextToColumns {
    source: RetainedBuffer<u32>,
    offsets: RetainedBuffer<u32>,
    params: TextToColumnsParams,
    text: Vec<u32>,
    fields: Vec<u32>,
    rows: Vec<u32>,
    row: usize,
    position: usize,
    quoted: bool,
    at_start: bool,
    skip_delimiters: bool,
    consumed: bool,
}

impl TextToColumns {
    /// Rejects invalid source slices and memory budgets before preparing output.
    pub fn new(
        source: impl Into<RetainedBuffer<u32>>,
        offsets: impl Into<RetainedBuffer<u32>>,
        params: TextToColumnsParams,
        budget: usize,
    ) -> Result<Self, ComputeError> {
        if params.memory_estimate()?.estimated_peak_bytes > budget {
            return Err(ComputeError::memory());
        }
        let source = source.into();
        let offsets = offsets.into();
        if source.len() != params.text_units
            || offsets.len() != params.source_rows + 1
            || offsets.first() != Some(&0)
            || offsets.last().copied() != Some(source.len() as u32)
            || offsets.windows(2).any(|pair| pair[0] > pair[1])
            || source.iter().any(|unit| *unit > 0xffff)
        {
            return Err(ComputeError::invalid("Invalid UTF-16 source offsets"));
        }
        let mut text = Vec::new();
        text.try_reserve_exact(params.text_units)
            .map_err(|_| ComputeError::memory())?;
        let mut fields = Vec::new();
        fields
            .try_reserve_exact(params.max_output_cells + 1)
            .map_err(|_| ComputeError::memory())?;
        fields.push(0);
        let mut rows = Vec::new();
        rows.try_reserve_exact(
            params
                .record_rows
                .unwrap_or(params.source_rows)
                .min(params.max_output_cells)
                + 1,
        )
        .map_err(|_| ComputeError::memory())?;
        rows.push(0);
        Ok(Self {
            source,
            offsets,
            params,
            text,
            fields,
            rows,
            row: 0,
            position: 0,
            quoted: false,
            at_start: true,
            skip_delimiters: false,
            consumed: false,
        })
    }

    fn finish_field(&mut self) -> Result<(), ComputeError> {
        if self.fields.len() - 1 >= self.params.max_output_cells {
            return Err(ComputeError::memory());
        }
        if self.fields.len() - 1 - *self.rows.last().expect("row sentinel exists") as usize
            >= self.params.max_columns
        {
            return Err(ComputeError::invalid(
                "Text output exceeds the last spreadsheet column",
            ));
        }
        self.fields.push(self.text.len() as u32);
        Ok(())
    }

    fn finish_record(&mut self) -> Result<(), ComputeError> {
        if self
            .params
            .record_rows
            .is_some_and(|limit| self.rows.len() > limit)
        {
            return Err(ComputeError::invalid(
                "Text output exceeds the last spreadsheet row",
            ));
        }
        self.finish_field()?;
        self.rows.push((self.fields.len() - 1) as u32);
        self.quoted = false;
        self.at_start = true;
        self.skip_delimiters = false;
        Ok(())
    }

    /// Advances a bounded number of UTF-16 units or empty-row boundaries;
    /// One escaped qualifier pair or CRLF may add one unit to the requested budget.
    pub fn step(&mut self, budget: u32) -> Result<bool, ComputeError> {
        if self.consumed || budget == 0 {
            return Err(ComputeError::invalid(
                "Text owner is consumed or step budget is zero",
            ));
        }
        let mut work = 0;
        while self.row < self.params.source_rows && work < budget {
            let end = self.offsets[self.row + 1] as usize;
            if self.position == end {
                if self.params.record_rows.is_some() && self.quoted {
                    return Err(ComputeError::invalid("Unterminated quoted text record"));
                }
                let trailing_break = self.params.record_rows.is_some()
                    && (end == 0
                        || self
                            .source
                            .get(end - 1)
                            .is_some_and(|unit| [10, 13].contains(unit)))
                    && self.at_start
                    && self.fields.len() - 1
                        == *self.rows.last().expect("row sentinel exists") as usize;
                if !trailing_break {
                    self.finish_record()?;
                }
                self.row += 1;
                self.quoted = false;
                self.at_start = true;
                self.skip_delimiters = false;
                work += 1;
                continue;
            }
            let unit = self.source[self.position];
            if self.params.record_rows.is_some() && !self.quoted && [10, 13].contains(&unit) {
                self.finish_record()?;
                self.position += 1;
                if unit == 13 && self.position < end && self.source[self.position] == 10 {
                    self.position += 1;
                }
                work += 1;
                continue;
            }
            let separator = self.params.delimiters.contains(&unit);
            if self.skip_delimiters && separator {
                self.position += 1;
                work += 1;
                continue;
            }
            self.skip_delimiters = false;
            if self.params.qualifier != 0
                && unit == self.params.qualifier
                && (self.quoted || self.at_start)
            {
                // Consume the escaped pair together without scanning a field.
                if self.quoted && self.position + 1 < end && self.source[self.position + 1] == unit
                {
                    self.text.push(unit);
                    self.position += 1;
                } else {
                    self.quoted = !self.quoted;
                }
                self.at_start = false;
            } else if !self.quoted && separator {
                self.finish_field()?;
                self.at_start = true;
                self.skip_delimiters = self.params.collapse;
            } else {
                self.text.push(unit);
                self.at_start = false;
            }
            self.position += 1;
            work += 1;
        }
        Ok(self.row == self.params.source_rows)
    }

    pub fn progress(&self) -> f64 {
        let total = self.params.text_units + self.params.source_rows;
        if total == 0 {
            1.0
        } else {
            (self.position + self.row) as f64 / total as f64
        }
    }

    /// Moves complete buffers out once; no result is available during parsing.
    pub fn take_result(&mut self) -> Result<TextToColumnsResult, ComputeError> {
        if self.consumed || self.row != self.params.source_rows {
            return Err(ComputeError::invalid(
                "Text result is incomplete or consumed",
            ));
        }
        self.consumed = true;
        Ok(TextToColumnsResult {
            text: mem::take(&mut self.text),
            fields: mem::take(&mut self.fields),
            rows: mem::take(&mut self.rows),
        })
    }
}

#[cfg(test)]
mod tests {
    use super::{TextToColumns, TextToColumnsParams};

    fn parse(input: &[&str], collapse: bool, qualifier: u32) -> Vec<Vec<String>> {
        let mut source = Vec::new();
        let mut offsets = vec![0];
        for text in input {
            source.extend(text.encode_utf16().map(u32::from));
            offsets.push(source.len() as u32);
        }
        let params = TextToColumnsParams {
            source_rows: input.len(),
            text_units: source.len(),
            delimiters: vec![44],
            qualifier,
            collapse,
            max_columns: 16_384,
            max_output_cells: source.len() + input.len(),
            record_rows: None,
        };
        let mut owner = TextToColumns::new(source, offsets, params, 256 * 1024 * 1024)
            .expect("small valid sample must create an owner");
        assert!(
            owner.take_result().is_err(),
            "incomplete rows must not escape the owner"
        );
        while !owner
            .step(1)
            .expect("one-unit steps must preserve parser state")
        {}
        let result = owner
            .take_result()
            .expect("completed result must be available");
        assert!(
            owner.take_result().is_err(),
            "results are moved out exactly once"
        );
        result
            .rows
            .windows(2)
            .map(|row| {
                (row[0] as usize..row[1] as usize)
                    .map(|index| {
                        let units: Vec<u16> = result.text
                            [result.fields[index] as usize..result.fields[index + 1] as usize]
                            .iter()
                            .map(|unit| *unit as u16)
                            .collect();
                        String::from_utf16(&units).expect("fixture contains valid UTF-16")
                    })
                    .collect()
            })
            .collect()
    }

    #[test]
    fn quotes_escapes_line_breaks_and_empty_rows_remain_cell_local() {
        assert_eq!(
            parse(&["\"北,京\",\"a\"\"b\"", "", "a,\n,b,"], false, 34),
            vec![vec!["北,京", "a\"b"], vec![""], vec!["a", "\n", "b", ""]]
        );
    }

    #[test]
    fn collapse_keeps_edge_fields_and_literal_mode_keeps_quotes() {
        assert_eq!(parse(&[",,a,,,b,,"], true, 0), vec![vec!["", "a", "b", ""]]);
        assert_eq!(parse(&["\"a,b\""], false, 0), vec![vec!["\"a", "b\""]]);
    }

    #[test]
    fn six_import_delimiters_preserve_all_fields() {
        let source: Vec<u32> = "a:b|c,d;e\tf g".encode_utf16().map(u32::from).collect();
        let params = TextToColumnsParams {
            source_rows: 1,
            text_units: source.len(),
            delimiters: vec![9, 44, 59, 32, 124, 58],
            qualifier: 0,
            collapse: false,
            max_columns: 16_384,
            max_output_cells: 7,
            record_rows: None,
        };
        let offsets = vec![0, source.len() as u32];
        let mut owner = TextToColumns::new(source, offsets, params, 256 * 1024 * 1024)
            .expect("six import delimiters must fit the bounded task");
        while !owner
            .step(1)
            .expect("field state must survive one-unit steps")
        {}
        let result = owner
            .take_result()
            .expect("all seven fields must be available");
        assert_eq!(result.text, vec![97, 98, 99, 100, 101, 102, 103]);
        assert_eq!(result.fields, vec![0, 1, 2, 3, 4, 5, 6, 7]);
        assert_eq!(result.rows, vec![0, 7]);
    }

    #[test]
    fn width_and_incomplete_offsets_fail_without_publication() {
        let params = TextToColumnsParams {
            source_rows: 1,
            text_units: 3,
            delimiters: vec![44],
            qualifier: 0,
            collapse: false,
            max_columns: 1,
            max_output_cells: 4,
            record_rows: None,
        };
        assert!(
            TextToColumns::new(vec![97, 44, 98], vec![0, 2], params.clone(), usize::MAX).is_err(),
            "offsets must cover the complete input"
        );
        let mut owner = TextToColumns::new(vec![97, 44, 98], vec![0, 3], params, usize::MAX)
            .expect("valid source must create an unpublished plan");
        assert!(
            owner.step(32).is_err(),
            "last-column overflow must be rejected"
        );
        assert!(
            owner.take_result().is_err(),
            "failed partial output must never be published"
        );
    }

    fn records(text: &str, max_rows: usize, max_columns: usize) -> TextToColumns {
        let source: Vec<u32> = text.encode_utf16().map(u32::from).collect();
        let params = TextToColumnsParams {
            source_rows: 1,
            text_units: source.len(),
            delimiters: vec![44],
            qualifier: 34,
            collapse: false,
            max_columns,
            max_output_cells: source.len() + 1,
            record_rows: Some(max_rows),
        };
        let offsets = vec![0, source.len() as u32];
        TextToColumns::new(source, offsets, params, 256 * 1024 * 1024)
            .expect("file fixture must fit its input budget")
    }

    #[test]
    fn file_records_preserve_multiline_quotes_escapes_and_empty_records() {
        let mut owner = records("a,\"北\r\n京\"\r\n\r\n\"x\"\"y\",z,\n", 10, 4);
        while !owner
            .step(1)
            .expect("record state survives every code-unit boundary")
        {}
        let result = owner
            .take_result()
            .expect("complete records are published together");
        assert_eq!(result.rows, vec![0, 2, 3, 6]);
        let fields: Vec<String> = result
            .fields
            .windows(2)
            .map(|field| {
                let units: Vec<u16> = result.text[field[0] as usize..field[1] as usize]
                    .iter()
                    .map(|unit| *unit as u16)
                    .collect();
                String::from_utf16(&units).expect("fixture is valid UTF-16")
            })
            .collect();
        assert_eq!(fields, vec!["a", "北\r\n京", "", "x\"y", "z", ""]);
    }

    #[test]
    fn file_empty_input_and_final_terminators_do_not_add_phantom_records() {
        for (source, expected) in [
            ("", 0),
            ("a\n", 1),
            ("\n", 1),
            ("\n\n", 2),
            ("\"\"", 1),
            (",", 1),
        ] {
            let mut owner = records(source, 10, 4);
            while !owner
                .step(1)
                .expect("empty and terminated records are valid")
            {}
            assert_eq!(
                owner
                    .take_result()
                    .expect("record result must finish")
                    .rows
                    .len()
                    - 1,
                expected
            );
        }
    }

    #[test]
    fn record_limits_and_unterminated_quotes_reject_without_partial_output() {
        for (source, rows, columns) in [("a\nb", 1, 2), ("a,b", 2, 1), ("\"a\nb", 2, 2)] {
            let mut owner = records(source, rows, columns);
            assert!(
                owner.step(100).is_err(),
                "invalid records cannot be partially imported"
            );
            assert!(
                owner.take_result().is_err(),
                "failed output must remain private"
            );
        }
    }
}
