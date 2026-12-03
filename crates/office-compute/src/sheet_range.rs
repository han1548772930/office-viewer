use office_wasm_bridge::RetainedBuffer;
use crate::ComputeError;
use serde::{Deserialize, Serialize};

pub const SHEET_RANGE_POSITION_STRIDE: usize = 7;
pub const SHEET_RANGE_BATCH_CELLS: usize = 4096;

#[derive(Clone, Copy, Debug, Deserialize, Serialize, PartialEq, Eq)]
#[serde(rename_all = "camelCase")]
pub enum SheetRangeDirection { Copy, Up, Down, Left, Right }

#[derive(Clone, Debug, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct SheetRangeParams {
    pub row_count: usize, pub column_count: usize,
    pub source_rows: usize, pub source_columns: usize,
    pub direction: SheetRangeDirection,
    #[serde(default)]
    pub paired: bool,
}

pub struct SheetRangeCursor {
    rows: RetainedBuffer<u32>, columns: RetainedBuffer<u32>,
    params: SheetRangeParams, offset: usize, total: usize,
}
impl SheetRangeCursor {
    pub fn new(rows: impl Into<RetainedBuffer<u32>>,
        columns: impl Into<RetainedBuffer<u32>>,
        params: SheetRangeParams, budget: usize) -> Result<Self, ComputeError> {
        let rows = rows.into();
        let columns = columns.into();
        let invalid = || ComputeError::new("COMPUTE_INVALID_INPUT", "Invalid sheet range axes or source dimensions");
        if rows.len() != params.row_count || columns.len() != params.column_count || rows.is_empty() || columns.is_empty()
            || params.source_rows == 0 || params.source_columns == 0
            || (!params.paired && (rows.len() > 1_048_576 || columns.len() > 16_384))
            || (params.paired && (rows.len() != columns.len() || rows.len() > i32::MAX as usize || params.direction != SheetRangeDirection::Copy))
            || params.source_rows > 1_048_576 || params.source_columns > 16_384
            || rows.iter().any(|value| *value >= 1_048_576) || columns.iter().any(|value| *value >= 16_384)
            || (!params.paired && (rows.windows(2).any(|pair| pair[0] >= pair[1]) || columns.windows(2).any(|pair| pair[0] >= pair[1]))) {
            return Err(invalid());
        }
        if matches!(params.direction, SheetRangeDirection::Up | SheetRangeDirection::Down) && columns.len() != params.source_columns
            || matches!(params.direction, SheetRangeDirection::Left | SheetRangeDirection::Right) && rows.len() != params.source_rows {
            return Err(invalid());
        }
        let total = if params.paired { rows.len() } else { rows.len().checked_mul(columns.len()).filter(|count| *count <= u32::MAX as usize).ok_or_else(invalid)? };
        let bytes = (rows.len() + columns.len()).checked_mul(4)
            .and_then(|bytes| bytes.checked_add(SHEET_RANGE_BATCH_CELLS * SHEET_RANGE_POSITION_STRIDE * 4))
            .ok_or_else(invalid)?;
        if bytes > budget { return Err(ComputeError::new("COMPUTE_MEMORY_LIMIT", "Sheet range cursor exceeds working budget")); }
        Ok(Self { rows, columns, params, offset: 0, total })
    }
    pub fn total(&self) -> usize { self.total }
    pub fn processed(&self) -> usize { self.offset }
    pub fn next_batch(&mut self, cells: usize) -> Result<Vec<u32>, ComputeError> {
        if cells == 0 || cells > SHEET_RANGE_BATCH_CELLS { return Err(ComputeError::new("COMPUTE_INVALID_INPUT", "Sheet range batch must contain 1..4096 cells")); }
        let end = self.total().min(self.offset.saturating_add(cells));
        let mut result = Vec::with_capacity((end - self.offset) * SHEET_RANGE_POSITION_STRIDE);
        let vertical = matches!(self.params.direction, SheetRangeDirection::Up | SheetRangeDirection::Down);
        for offset in self.offset..end {
            let r = if self.params.paired { offset } else { offset / self.columns.len() };
            let c = if self.params.paired { offset } else { offset % self.columns.len() };
            let ordinal: i32 = match self.params.direction {
                SheetRangeDirection::Up => r as i32 - self.rows.len() as i32,
                SheetRangeDirection::Down => self.params.source_rows as i32 + r as i32,
                SheetRangeDirection::Left => c as i32 - self.columns.len() as i32,
                SheetRangeDirection::Right => self.params.source_columns as i32 + c as i32,
                SheetRangeDirection::Copy => r as i32,
            };
            let sr = if self.params.direction == SheetRangeDirection::Copy { r % self.params.source_rows }
                else if vertical { ordinal.rem_euclid(self.params.source_rows as i32) as usize } else { r };
            let sc = if self.params.direction == SheetRangeDirection::Copy { c % self.params.source_columns }
                else if vertical { c } else { ordinal.rem_euclid(self.params.source_columns as i32) as usize };
            result.extend_from_slice(&[self.rows[r], self.columns[c], r as u32, c as u32, sr as u32, sc as u32, ordinal as u32]);
        }
        self.offset = end; Ok(result)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    fn params(direction: SheetRangeDirection) -> SheetRangeParams { SheetRangeParams { row_count: 3, column_count: 1, source_rows: 2, source_columns: 1, direction, paired: false } }
    #[test]
    fn backward_filtered_mapping_keeps_negative_ordinals_and_releases_each_batch() {
        let mut cursor = SheetRangeCursor::new(vec![1, 3, 4], vec![2], params(SheetRangeDirection::Up), 1024 * 1024).unwrap();
        let first = cursor.next_batch(2).unwrap();
        assert_eq!(first, vec![1,2,0,0,1,0,(-3_i32) as u32,3,2,1,0,0,0,(-2_i32) as u32]);
        assert_eq!(cursor.next_batch(2).unwrap(), vec![4,2,2,0,1,0,(-1_i32) as u32]);
        assert!(cursor.next_batch(2).unwrap().is_empty()); assert_eq!(cursor.processed(), cursor.total());
    }
    #[test]
    fn invalid_axes_dimensions_and_memory_are_rejected_before_output() {
        assert!(SheetRangeCursor::new(vec![0,0,1], vec![2], params(SheetRangeDirection::Down), usize::MAX).is_err());
        assert!(SheetRangeCursor::new(vec![0,1,2], vec![2], params(SheetRangeDirection::Down), 1).is_err());
        let mut cursor = SheetRangeCursor::new(vec![0,1,2], vec![2], params(SheetRangeDirection::Down), usize::MAX).unwrap();
        assert!(cursor.next_batch(0).is_err()); assert!(cursor.next_batch(SHEET_RANGE_BATCH_CELLS + 1).is_err());
        assert_eq!(cursor.processed(), 0);
    }
    #[test]
    fn worksheet_axes_cannot_overflow_the_wasm32_task_counter() {
        let params = SheetRangeParams { row_count: 1_048_576, column_count: 4096, source_rows: 1, source_columns: 1, direction: SheetRangeDirection::Copy, paired: false };
        assert!(SheetRangeCursor::new((0..1_048_576).collect::<Vec<_>>(), (0..4096).collect::<Vec<_>>(), params, usize::MAX).is_err());
    }
    #[test]
    fn left_fill_keeps_negative_series_ordinals_for_each_row() {
        let params = SheetRangeParams { row_count: 2, column_count: 3, source_rows: 2, source_columns: 2, direction: SheetRangeDirection::Left, paired: false };
        let mut cursor = SheetRangeCursor::new(vec![4, 7], vec![0, 1, 2], params, usize::MAX).unwrap();
        let batch = cursor.next_batch(6).unwrap();
        assert_eq!(&batch[0..7], &[4, 0, 0, 0, 0, 1, (-3_i32) as u32]);
        assert_eq!(&batch[21..28], &[7, 0, 1, 0, 1, 1, (-3_i32) as u32]);
        assert_eq!(cursor.processed(), 6);
    }
    #[test]
    fn sparse_pairs_preserve_order_and_duplicates_without_cartesian_expansion() {
        let params = SheetRangeParams { row_count: 4, column_count: 4, source_rows: 1, source_columns: 1,
            direction: SheetRangeDirection::Copy, paired: true };
        let mut cursor = SheetRangeCursor::new(vec![9, 0, 9, 3], vec![7, 2, 7, 16_383], params, usize::MAX).unwrap();
        assert_eq!(cursor.total(), 4);
        assert_eq!(cursor.next_batch(2).unwrap(), vec![9,7,0,0,0,0,0,0,2,1,1,0,0,1]);
        assert_eq!(cursor.next_batch(2).unwrap(), vec![9,7,2,2,0,0,2,3,16_383,3,3,0,0,3]);
    }
}
