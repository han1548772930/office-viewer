use crate::ComputeError;
use office_wasm_bridge::RetainedBuffer;
use serde::{Deserialize, Serialize};

pub const SHEET_RANGE_POSITION_STRIDE: usize = 7;
pub const SHEET_RANGE_BATCH_CELLS: usize = 4096;

#[derive(Clone, Copy, Debug, Deserialize, Serialize, PartialEq, Eq)]
#[serde(rename_all = "camelCase")]
pub enum SheetRangeDirection {
    Copy,
    Up,
    Down,
    Left,
    Right,
}

#[derive(Clone, Debug, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct SheetRangeParams {
    pub row_count: usize,
    pub column_count: usize,
    pub source_rows: usize,
    pub source_columns: usize,
    pub direction: SheetRangeDirection,
    #[serde(default)]
    pub paired: bool,
}

impl SheetRangeParams {
    /// Validate shape before allocating/copying axis buffers at the WASM edge.
    pub(crate) fn total_cells(&self) -> Result<usize, ComputeError> {
        let invalid = || ComputeError::invalid("Invalid sheet range axes or source dimensions");
        if self.row_count == 0
            || self.column_count == 0
            || self.source_rows == 0
            || self.source_rows > 1_048_576
            || self.source_columns == 0
            || self.source_columns > 16_384
            || (!self.paired && (self.row_count > 1_048_576 || self.column_count > 16_384))
            || (self.paired
                && (self.row_count != self.column_count
                    || self.row_count > i32::MAX as usize
                    || self.direction != SheetRangeDirection::Copy))
            || (matches!(
                self.direction,
                SheetRangeDirection::Up | SheetRangeDirection::Down
            ) && self.column_count != self.source_columns)
            || (matches!(
                self.direction,
                SheetRangeDirection::Left | SheetRangeDirection::Right
            ) && self.row_count != self.source_rows)
        {
            return Err(invalid());
        }
        if self.paired {
            Ok(self.row_count)
        } else {
            self.row_count
                .checked_mul(self.column_count)
                .filter(|count| *count <= u32::MAX as usize)
                .ok_or_else(invalid)
        }
    }
    pub(crate) fn input_bytes(&self) -> Result<usize, ComputeError> {
        self.total_cells()?;
        self.row_count
            .checked_add(self.column_count)
            .and_then(|count| count.checked_mul(4))
            .ok_or_else(ComputeError::memory)
    }
    pub(crate) fn maximum_batch_bytes(&self) -> Result<usize, ComputeError> {
        Ok(self.total_cells()?.min(SHEET_RANGE_BATCH_CELLS) * SHEET_RANGE_POSITION_STRIDE * 4)
    }
}

pub struct SheetRangeCursor {
    rows: RetainedBuffer<u32>,
    columns: RetainedBuffer<u32>,
    params: SheetRangeParams,
    offset: usize,
    total: usize,
}
impl SheetRangeCursor {
    pub fn new(
        rows: impl Into<RetainedBuffer<u32>>,
        columns: impl Into<RetainedBuffer<u32>>,
        params: SheetRangeParams,
        budget: usize,
    ) -> Result<Self, ComputeError> {
        let rows = rows.into();
        let columns = columns.into();
        let total = params.total_cells()?;
        let invalid = || {
            ComputeError::new(
                "COMPUTE_INVALID_INPUT",
                "Invalid sheet range axes or source dimensions",
            )
        };
        if rows.len() != params.row_count
            || columns.len() != params.column_count
            || rows.iter().any(|value| *value >= 1_048_576)
            || columns.iter().any(|value| *value >= 16_384)
            || (!params.paired
                && (rows.windows(2).any(|pair| pair[0] >= pair[1])
                    || columns.windows(2).any(|pair| pair[0] >= pair[1])))
        {
            return Err(invalid());
        }
        let bytes = rows
            .capacity()
            .checked_add(columns.capacity())
            .and_then(|count| count.checked_mul(4))
            .and_then(|bytes| {
                bytes.checked_add(
                    total.min(SHEET_RANGE_BATCH_CELLS) * SHEET_RANGE_POSITION_STRIDE * 4,
                )
            })
            .ok_or_else(invalid)?;
        if bytes > budget {
            return Err(ComputeError::new(
                "COMPUTE_MEMORY_LIMIT",
                "Sheet range cursor exceeds working budget",
            ));
        }
        Ok(Self {
            rows,
            columns,
            params,
            offset: 0,
            total,
        })
    }
    pub fn total(&self) -> usize {
        self.total
    }
    pub fn processed(&self) -> usize {
        self.offset
    }
    pub fn next_batch(&mut self, cells: usize) -> Result<Vec<u32>, ComputeError> {
        let result = self.prepare_batch(cells)?;
        self.consume_batch(result.len() / SHEET_RANGE_POSITION_STRIDE);
        Ok(result)
    }
    pub(crate) fn batch_cells(&self, cells: usize) -> Result<usize, ComputeError> {
        if cells == 0 || cells > SHEET_RANGE_BATCH_CELLS {
            return Err(ComputeError::new(
                "COMPUTE_INVALID_INPUT",
                "Sheet range batch must contain 1..4096 cells",
            ));
        }
        Ok(cells.min(self.total - self.offset))
    }
    /// Preparing a batch cannot advance the cursor: a fallible consumer may
    /// retry after a failed independent-output allocation without losing cells.
    pub(crate) fn prepare_batch(&self, cells: usize) -> Result<Vec<u32>, ComputeError> {
        let count = self.batch_cells(cells)?;
        let end = self.offset + count;
        let mut result = Vec::new();
        result
            .try_reserve_exact(count * SHEET_RANGE_POSITION_STRIDE)
            .map_err(|_| ComputeError::memory())?;
        let vertical = matches!(
            self.params.direction,
            SheetRangeDirection::Up | SheetRangeDirection::Down
        );
        for offset in self.offset..end {
            let r = if self.params.paired {
                offset
            } else {
                offset / self.columns.len()
            };
            let c = if self.params.paired {
                offset
            } else {
                offset % self.columns.len()
            };
            let ordinal: i32 = match self.params.direction {
                SheetRangeDirection::Up => r as i32 - self.rows.len() as i32,
                SheetRangeDirection::Down => self.params.source_rows as i32 + r as i32,
                SheetRangeDirection::Left => c as i32 - self.columns.len() as i32,
                SheetRangeDirection::Right => self.params.source_columns as i32 + c as i32,
                SheetRangeDirection::Copy => r as i32,
            };
            let sr = if self.params.direction == SheetRangeDirection::Copy {
                r % self.params.source_rows
            } else if vertical {
                ordinal.rem_euclid(self.params.source_rows as i32) as usize
            } else {
                r
            };
            let sc = if self.params.direction == SheetRangeDirection::Copy {
                c % self.params.source_columns
            } else if vertical {
                c
            } else {
                ordinal.rem_euclid(self.params.source_columns as i32) as usize
            };
            result.extend_from_slice(&[
                self.rows[r],
                self.columns[c],
                r as u32,
                c as u32,
                sr as u32,
                sc as u32,
                ordinal as u32,
            ]);
        }
        Ok(result)
    }
    pub(crate) fn consume_batch(&mut self, cells: usize) {
        debug_assert!(
            cells <= SHEET_RANGE_BATCH_CELLS && cells <= self.total - self.offset,
            "only a successfully prepared batch may be consumed"
        );
        self.offset += cells;
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    fn params(direction: SheetRangeDirection) -> SheetRangeParams {
        SheetRangeParams {
            row_count: 3,
            column_count: 1,
            source_rows: 2,
            source_columns: 1,
            direction,
            paired: false,
        }
    }
    #[test]
    fn backward_filtered_mapping_keeps_negative_ordinals_and_releases_each_batch() {
        let mut cursor = SheetRangeCursor::new(
            vec![1, 3, 4],
            vec![2],
            params(SheetRangeDirection::Up),
            1024 * 1024,
        )
        .unwrap();
        let first = cursor.next_batch(2).unwrap();
        assert_eq!(
            first,
            vec![
                1,
                2,
                0,
                0,
                1,
                0,
                (-3_i32) as u32,
                3,
                2,
                1,
                0,
                0,
                0,
                (-2_i32) as u32
            ]
        );
        assert_eq!(
            cursor.next_batch(2).unwrap(),
            vec![4, 2, 2, 0, 1, 0, (-1_i32) as u32]
        );
        assert!(cursor.next_batch(2).unwrap().is_empty());
        assert_eq!(cursor.processed(), cursor.total());
    }
    #[test]
    fn invalid_axes_dimensions_and_memory_are_rejected_before_output() {
        assert!(
            SheetRangeCursor::new(
                vec![0, 0, 1],
                vec![2],
                params(SheetRangeDirection::Down),
                usize::MAX
            )
            .is_err()
        );
        assert!(
            SheetRangeCursor::new(vec![0, 1, 2], vec![2], params(SheetRangeDirection::Down), 1)
                .is_err()
        );
        let mut cursor = SheetRangeCursor::new(
            vec![0, 1, 2],
            vec![2],
            params(SheetRangeDirection::Down),
            usize::MAX,
        )
        .unwrap();
        assert!(cursor.next_batch(0).is_err());
        assert!(cursor.next_batch(SHEET_RANGE_BATCH_CELLS + 1).is_err());
        assert_eq!(cursor.processed(), 0);
    }
    #[test]
    fn worksheet_axes_cannot_overflow_the_wasm32_task_counter() {
        let params = SheetRangeParams {
            row_count: 1_048_576,
            column_count: 4096,
            source_rows: 1,
            source_columns: 1,
            direction: SheetRangeDirection::Copy,
            paired: false,
        };
        assert!(
            SheetRangeCursor::new(
                (0..1_048_576).collect::<Vec<_>>(),
                (0..4096).collect::<Vec<_>>(),
                params,
                usize::MAX
            )
            .is_err()
        );
    }
    #[test]
    fn left_fill_keeps_negative_series_ordinals_for_each_row() {
        let params = SheetRangeParams {
            row_count: 2,
            column_count: 3,
            source_rows: 2,
            source_columns: 2,
            direction: SheetRangeDirection::Left,
            paired: false,
        };
        let mut cursor =
            SheetRangeCursor::new(vec![4, 7], vec![0, 1, 2], params, usize::MAX).unwrap();
        let batch = cursor.next_batch(6).unwrap();
        assert_eq!(&batch[0..7], &[4, 0, 0, 0, 0, 1, (-3_i32) as u32]);
        assert_eq!(&batch[21..28], &[7, 0, 1, 0, 1, 1, (-3_i32) as u32]);
        assert_eq!(cursor.processed(), 6);
    }
    #[test]
    fn sparse_pairs_preserve_order_and_duplicates_without_cartesian_expansion() {
        let params = SheetRangeParams {
            row_count: 4,
            column_count: 4,
            source_rows: 1,
            source_columns: 1,
            direction: SheetRangeDirection::Copy,
            paired: true,
        };
        let mut cursor =
            SheetRangeCursor::new(vec![9, 0, 9, 3], vec![7, 2, 7, 16_383], params, usize::MAX)
                .unwrap();
        assert_eq!(cursor.total(), 4);
        assert_eq!(
            cursor.next_batch(2).unwrap(),
            vec![9, 7, 0, 0, 0, 0, 0, 0, 2, 1, 1, 0, 0, 1]
        );
        assert_eq!(
            cursor.next_batch(2).unwrap(),
            vec![9, 7, 2, 2, 0, 0, 2, 3, 16_383, 3, 3, 0, 0, 3]
        );
    }

    #[test]
    fn preparing_a_batch_does_not_advance_until_the_consumer_accepts_it() {
        let mut cursor = SheetRangeCursor::new(
            vec![1, 3, 4],
            vec![2],
            params(SheetRangeDirection::Up),
            1024,
        )
        .unwrap();
        let preview = cursor.prepare_batch(2).unwrap();
        assert_eq!(
            cursor.processed(),
            0,
            "allocation and preparation must not consume a row"
        );
        assert_eq!(
            cursor.prepare_batch(2).unwrap(),
            preview,
            "a failed consumer can retry the same batch"
        );
        assert_eq!(
            cursor.next_batch(1).unwrap(),
            preview[..7],
            "retry can request a smaller valid batch"
        );
        assert_eq!(cursor.processed(), 1);
        assert_eq!(
            cursor.next_batch(2).unwrap()[0],
            3,
            "the next successful batch starts after exactly the accepted rows"
        );
        assert_eq!(cursor.processed(), 3);
    }

    #[test]
    fn native_axis_capacity_is_counted_and_shape_overflow_fails_before_copy() {
        let mut rows = Vec::with_capacity(1024);
        rows.extend([1, 3, 4]);
        assert_eq!(
            SheetRangeCursor::new(rows, vec![2], params(SheetRangeDirection::Up), 1024)
                .err()
                .unwrap()
                .code,
            "COMPUTE_MEMORY_LIMIT"
        );
        let mut oversized = params(SheetRangeDirection::Copy);
        oversized.row_count = usize::MAX;
        oversized.column_count = 2;
        assert!(
            oversized.input_bytes().is_err(),
            "unchecked dimension arithmetic cannot reach buffer allocation"
        );
    }
}
