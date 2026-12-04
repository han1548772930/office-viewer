//! Stable row deduplication over exact display-text dictionary IDs.
//! The host resolves formatting; this kernel never changes author cells.

use crate::ComputeError;
use office_wasm_bridge::RetainedBuffer;
use serde::Deserialize;
use std::collections::{HashMap, hash_map::DefaultHasher};
use std::hash::{Hash, Hasher};

#[derive(Clone, Debug, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
/// Shape of the row-major dictionary key input.
pub struct RemoveDuplicatesParams {
    pub row_count: usize,
    pub column_count: usize,
}

impl RemoveDuplicatesParams {
    /// Validates the shape and returns input, output and estimated peak bytes.
    pub fn memory(&self) -> Result<(usize, usize, usize), ComputeError> {
        let elements = self
            .row_count
            .checked_mul(self.column_count)
            .ok_or_else(|| ComputeError::invalid("Duplicate key dimensions overflow"))?;
        if self.row_count > 1_048_576
            || self.column_count == 0
            || self.column_count > 16_384
            || elements > 16_000_000
        {
            return Err(ComputeError::invalid(
                "Duplicate key dimensions exceed supported bounds",
            ));
        }
        let input = elements * 4;
        let output = self.row_count * 4;
        // JS input, WASM input, Rust/JS result, collision links and conservatively
        // bounded hash buckets (including spare capacity), plus runtime allowance.
        Ok((
            input,
            output,
            input * 2 + output * 2 + self.row_count * 72 + 8 * 1024 * 1024,
        ))
    }
}

/// Owns the input and stable first-occurrence indices until result consumption.
pub struct RemoveDuplicates {
    keys: RetainedBuffer<u32>,
    params: RemoveDuplicatesParams,
    heads: HashMap<u64, usize>,
    next: Vec<usize>,
    retained: Vec<u32>,
    row: usize,
    consumed: bool,
}

impl RemoveDuplicates {
    /// Reserves bounded working storage without cloning the retained key buffer.
    pub fn new(
        keys: impl Into<RetainedBuffer<u32>>,
        params: RemoveDuplicatesParams,
        budget: usize,
    ) -> Result<Self, ComputeError> {
        let (input, _, peak) = params.memory()?;
        if peak > budget {
            return Err(ComputeError::new(
                "COMPUTE_MEMORY_LIMIT",
                "Duplicate keys exceed working budget",
            ));
        }
        let keys = keys.into();
        if keys.len() != input / 4 {
            return Err(ComputeError::invalid(
                "Duplicate key input length differs from dimensions",
            ));
        }
        let allocation = |_| {
            ComputeError::new(
                "COMPUTE_MEMORY_LIMIT",
                "Cannot allocate duplicate row index",
            )
        };
        let mut heads = HashMap::new();
        heads.try_reserve(params.row_count).map_err(allocation)?;
        let mut next = Vec::new();
        next.try_reserve_exact(params.row_count)
            .map_err(allocation)?;
        next.resize(params.row_count, usize::MAX);
        let mut retained = Vec::new();
        retained
            .try_reserve_exact(params.row_count)
            .map_err(allocation)?;
        Ok(Self {
            keys,
            params,
            heads,
            next,
            retained,
            row: 0,
            consumed: false,
        })
    }

    /// Processes a bounded number of rows, returning true when all rows are read.
    pub fn step(&mut self, budget: u32) -> Result<bool, ComputeError> {
        if self.consumed || budget == 0 {
            return Err(ComputeError::invalid(
                "Duplicate row step is consumed or has zero budget",
            ));
        }
        let rows = (budget as usize / self.params.column_count)
            .max(1)
            .min(16_384);
        for _ in 0..rows {
            if self.row == self.params.row_count {
                break;
            }
            let start = self.row * self.params.column_count;
            let key = &self.keys[start..start + self.params.column_count];
            let mut hasher = DefaultHasher::new();
            key.hash(&mut hasher);
            let hash = hasher.finish();
            let head = self.heads.get(&hash).copied().unwrap_or(usize::MAX);
            let mut candidate = head;
            let mut duplicate = false;
            while candidate != usize::MAX {
                let other = candidate * self.params.column_count;
                if self.keys[other..other + self.params.column_count] == *key {
                    duplicate = true;
                    break;
                }
                candidate = self.next[candidate];
            }
            if !duplicate {
                self.next[self.row] = head;
                self.heads.insert(hash, self.row);
                self.retained.push(self.row as u32);
            }
            self.row += 1;
        }
        Ok(self.row == self.params.row_count)
    }

    /// Reports the fraction of complete source rows.
    pub fn progress(&self) -> f64 {
        if self.params.row_count == 0 {
            1.0
        } else {
            self.row as f64 / self.params.row_count as f64
        }
    }

    /// Moves the completed output once; rejects early or repeated consumption.
    pub fn take_result(&mut self) -> Result<Vec<u32>, ComputeError> {
        if self.consumed || self.row != self.params.row_count {
            return Err(ComputeError::invalid(
                "Duplicate row result is incomplete or consumed",
            ));
        }
        self.consumed = true;
        Ok(std::mem::take(&mut self.retained))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn preserves_first_occurrence_and_exact_multicolumn_identity() {
        let mut owner = RemoveDuplicates::new(
            vec![1, 2, 1, 3, 1, 2, 0, 0, 1, 3, 0, 0],
            RemoveDuplicatesParams {
                row_count: 6,
                column_count: 2,
            },
            32 * 1024 * 1024,
        )
        .unwrap();
        assert!(owner.take_result().is_err());
        while !owner.step(1).unwrap() {}
        assert_eq!(owner.take_result().unwrap(), vec![0, 1, 3]);
        assert!(owner.take_result().is_err());
        assert!(owner.step(1).is_err());
    }

    #[test]
    fn validates_budget_shape_and_empty_result() {
        let params = RemoveDuplicatesParams {
            row_count: 2,
            column_count: 1,
        };
        assert!(RemoveDuplicates::new(vec![0], params.clone(), usize::MAX).is_err());
        assert!(RemoveDuplicates::new(vec![0, 0], params, 1).is_err());
        let mut owner = RemoveDuplicates::new(
            vec![],
            RemoveDuplicatesParams {
                row_count: 0,
                column_count: 1,
            },
            usize::MAX,
        )
        .unwrap();
        assert!(owner.step(0).is_err());
        assert!(owner.step(1).unwrap());
        assert!(owner.take_result().unwrap().is_empty());
    }
}
