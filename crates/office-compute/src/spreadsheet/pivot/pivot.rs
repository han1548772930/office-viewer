//! Batched pivot aggregation over retained numeric columns and typed labels.
//! Report layout, calendar/manual grouping and Office labels belong to the
//! shared report planner; this kernel owns all eleven numeric reductions.
use crate::ComputeError;
use office_wasm_bridge::RetainedBuffer;
use serde::{Deserialize, Serialize};
use std::collections::{BTreeSet, HashMap};

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct PivotAggregateParams {
    pub row_count: usize,
    pub value_columns: usize,
    pub dimension_count: usize,
}
impl PivotAggregateParams {
    pub fn input_bytes(&self) -> Result<usize, ComputeError> {
        if self.row_count > 1_048_575 || self.value_columns > 256 || self.dimension_count > 256 {
            return Err(invalid("pivot column dimensions exceed bounds"));
        }
        self.row_count
            .checked_mul(self.value_columns)
            .and_then(|n| n.checked_mul(9))
            .and_then(|n| {
                self.row_count
                    .checked_mul(self.dimension_count)
                    .and_then(|d| d.checked_mul(4))
                    .and_then(|d| n.checked_add(d))
            })
            .ok_or_else(ComputeError::memory)
    }
    pub fn working_bytes(&self) -> Result<usize, ComputeError> {
        // Numeric input + JS/WASM copies, retained label indexes (including
        // singleton-map overhead), selected rows and one query scratch set.
        self.input_bytes()?
            .checked_mul(2)
            .and_then(|n| {
                self.row_count
                    .checked_mul(self.dimension_count)
                    .and_then(|d| d.checked_mul(72))
                    .and_then(|d| n.checked_add(d))
            })
            .and_then(|n| {
                self.row_count
                    .checked_mul(24)
                    .and_then(|d| n.checked_add(d))
            })
            .and_then(|n| n.checked_add(8 * 1024 * 1024))
            .ok_or_else(ComputeError::memory)
    }
}
fn invalid(message: &str) -> ComputeError {
    ComputeError::new("COMPUTE_INVALID_INPUT", message)
}

pub struct PivotAggregateTable {
    params: PivotAggregateParams,
    values: RetainedBuffer<f64>,
    states: RetainedBuffer<u8>,
    labels: RetainedBuffer<u32>,
    selection: RetainedBuffer<u8>,
    indexes: Vec<HashMap<u32, Vec<u32>>>,
    budget: usize,
}
pub struct PivotAggregateBatch {
    pub values: Vec<f64>,
    pub states: Vec<u8>,
    pub visited_rows: u64,
}

impl PivotAggregateTable {
    pub(crate) fn row_count(&self) -> usize {
        self.params.row_count
    }
    pub(crate) fn working_bytes(&self) -> Result<usize, ComputeError> {
        self.params.working_bytes()
    }
    pub fn new(
        values: impl Into<RetainedBuffer<f64>>,
        states: impl Into<RetainedBuffer<u8>>,
        labels: impl Into<RetainedBuffer<u32>>,
        params: PivotAggregateParams,
        budget: usize,
    ) -> Result<Self, ComputeError> {
        let values = values.into();
        let states = states.into();
        let labels = labels.into();
        if params.working_bytes()? > budget {
            return Err(ComputeError::memory());
        }
        if values.len() != params.row_count * params.value_columns
            || states.len() != values.len()
            || labels.len() != params.row_count * params.dimension_count
            || states
                .iter()
                .zip(&values)
                .any(|(&state, &value)| state > 2 || state == 1 && !value.is_finite())
        {
            return Err(invalid(
                "pivot numeric columns or labels do not match their shape",
            ));
        }
        let mut selection = Vec::new();
        selection
            .try_reserve_exact(params.row_count)
            .map_err(|_| ComputeError::memory())?;
        selection.resize(params.row_count, 1);
        let mut indexes = Vec::new();
        indexes
            .try_reserve_exact(params.dimension_count)
            .map_err(|_| ComputeError::memory())?;
        for dimension in 0..params.dimension_count {
            let mut index: HashMap<u32, Vec<u32>> = HashMap::new();
            for row in 0..params.row_count {
                let label = labels[dimension * params.row_count + row];
                if !index.contains_key(&label) {
                    index.try_reserve(1).map_err(|_| ComputeError::memory())?;
                }
                let rows = index.entry(label).or_default();
                rows.try_reserve(1).map_err(|_| ComputeError::memory())?;
                rows.push(row as u32);
            }
            indexes.push(index);
        }
        Ok(Self {
            params,
            values,
            states,
            labels,
            selection: selection.into(),
            indexes,
            budget,
        })
    }

    pub fn set_selection(
        &mut self,
        selection: impl Into<RetainedBuffer<u8>>,
    ) -> Result<(), ComputeError> {
        let selection = selection.into();
        if selection.len() != self.params.row_count || selection.iter().any(|&value| value > 1) {
            return Err(invalid(
                "pivot selection must have one Boolean byte for each retained source row",
            ));
        }
        self.selection = selection;
        Ok(())
    }

    /// CSR jobs -> constraints -> allowed label IDs. Columns and operations are
    /// per job; constraints AND together, while label members within one
    /// constraint OR together. A batch never expands the source numeric data.
    pub fn aggregate_batch(
        &self,
        columns: &[u32],
        operations: &[u8],
        job_offsets: &[u32],
        dimensions: &[u32],
        item_offsets: &[u32],
        items: &[u32],
    ) -> Result<PivotAggregateBatch, ComputeError> {
        let jobs = columns.len();
        if jobs > 512
            || operations.len() != jobs
            || job_offsets.len() != jobs + 1
            || item_offsets.len() != dimensions.len() + 1
            || job_offsets.first() != Some(&0)
            || job_offsets.last().copied().unwrap_or(0) as usize != dimensions.len()
            || item_offsets.first() != Some(&0)
            || item_offsets.last().copied().unwrap_or(0) as usize != items.len()
            || job_offsets.windows(2).any(|pair| pair[0] > pair[1])
            || item_offsets.windows(2).any(|pair| pair[0] > pair[1])
            || columns
                .iter()
                .any(|&column| column as usize >= self.params.value_columns)
            || operations.iter().any(|&operation| operation > 10)
            || dimensions
                .iter()
                .any(|&dimension| dimension as usize >= self.params.dimension_count)
        {
            return Err(invalid(
                "pivot batch columns or CSR constraints are invalid",
            ));
        }
        let scratch = items
            .len()
            .checked_mul(16)
            .and_then(|n| n.checked_add(jobs * 9))
            .ok_or_else(ComputeError::memory)?;
        if self
            .params
            .working_bytes()?
            .checked_add(scratch)
            .ok_or_else(ComputeError::memory)?
            > self.budget
        {
            return Err(ComputeError::memory());
        }
        let mut result = PivotAggregateBatch {
            values: Vec::new(),
            states: Vec::new(),
            visited_rows: 0,
        };
        result
            .values
            .try_reserve_exact(jobs)
            .map_err(|_| ComputeError::memory())?;
        result
            .states
            .try_reserve_exact(jobs)
            .map_err(|_| ComputeError::memory())?;
        for job in 0..jobs {
            let start = job_offsets[job] as usize;
            let end = job_offsets[job + 1] as usize;
            let mut seen = BTreeSet::new();
            let mut constraints = Vec::new();
            for constraint in start..end {
                let dimension = dimensions[constraint] as usize;
                if !seen.insert(dimension) {
                    return Err(invalid("pivot query repeats a label dimension"));
                }
                let members = &items
                    [item_offsets[constraint] as usize..item_offsets[constraint + 1] as usize];
                if members.windows(2).any(|pair| pair[0] >= pair[1]) {
                    return Err(invalid("pivot allowed labels must be sorted and unique"));
                }
                let size = members
                    .iter()
                    .map(|member| self.indexes[dimension].get(member).map_or(0, Vec::len))
                    .sum::<usize>();
                constraints.push((dimension, members, size));
            }
            let mut accumulator = Accumulator::default();
            let mut feed = |row: usize| {
                result.visited_rows += 1;
                if self.selection[row] == 0
                    || !constraints.iter().all(|(dimension, members, _)| {
                        members
                            .binary_search(&self.labels[dimension * self.params.row_count + row])
                            .is_ok()
                    })
                {
                    return;
                }
                let index = columns[job] as usize * self.params.row_count + row;
                accumulator.push(self.values[index], self.states[index]);
            };
            if let Some((dimension, members, _)) = constraints.iter().min_by_key(|entry| entry.2) {
                if members.len() == 1 {
                    if let Some(rows) = self.indexes[*dimension].get(&members[0]) {
                        for &row in rows {
                            feed(row as usize);
                        }
                    }
                } else {
                    // Stable source row order keeps numerical results identical
                    // across peer-union and whole-scope queries.
                    let mut rows = Vec::new();
                    let length = members
                        .iter()
                        .map(|member| self.indexes[*dimension].get(member).map_or(0, Vec::len))
                        .sum();
                    rows.try_reserve_exact(length)
                        .map_err(|_| ComputeError::memory())?;
                    for member in *members {
                        if let Some(part) = self.indexes[*dimension].get(member) {
                            rows.extend_from_slice(part);
                        }
                    }
                    rows.sort_unstable();
                    for row in rows {
                        feed(row as usize);
                    }
                }
            } else {
                for row in 0..self.params.row_count {
                    feed(row);
                }
            }
            let (value, state) = accumulator.finish(operations[job]);
            result.values.push(value);
            result.states.push(state);
        }
        Ok(result)
    }
}

#[derive(Default)]
struct Accumulator {
    count: usize,
    numeric: usize,
    sum: f64,
    correction: f64,
    mean: f64,
    m2: f64,
    min: f64,
    max: f64,
    product: f64,
}
impl Accumulator {
    fn push(&mut self, value: f64, state: u8) {
        if state == 0 {
            return;
        }
        self.count += 1;
        if state != 1 {
            return;
        }
        self.numeric += 1;
        if self.numeric == 1 {
            self.min = value;
            self.max = value;
            self.product = value;
            self.mean = value;
        } else {
            self.min = self.min.min(value);
            self.max = self.max.max(value);
            self.product *= value;
            let delta = value - self.mean;
            self.mean += delta / self.numeric as f64;
            self.m2 += delta * (value - self.mean);
        }
        let next = self.sum + value;
        self.correction += if self.sum.abs() >= value.abs() {
            (self.sum - next) + value
        } else {
            (value - next) + self.sum
        };
        self.sum = next;
    }
    // 0=sum, 1=count, 2=countNums, 3=average, 4=min, 5=max,
    // 6=product, 7=stdDev, 8=stdDevp, 9=var, 10=varp.
    fn finish(&self, operation: u8) -> (f64, u8) {
        if operation == 1 {
            return (self.count as f64, 1);
        }
        if operation == 2 {
            return (self.numeric as f64, 1);
        }
        if self.numeric == 0 || matches!(operation, 7 | 9) && self.numeric < 2 {
            return (0.0, 0);
        }
        let value = match operation {
            0 => self.sum + self.correction,
            3 => (self.sum + self.correction) / self.numeric as f64,
            4 => self.min,
            5 => self.max,
            6 => self.product,
            7 | 8 | 9 | 10 => {
                let variance =
                    self.m2 / (self.numeric - usize::from(matches!(operation, 7 | 9))) as f64;
                if !variance.is_finite() {
                    f64::NAN
                } else {
                    let variance = variance.max(0.0);
                    if matches!(operation, 7 | 8) {
                        variance.sqrt()
                    } else {
                        variance
                    }
                }
            }
            _ => f64::NAN,
        };
        if value.is_finite() {
            (value, 1)
        } else {
            (0.0, 2)
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    fn table() -> PivotAggregateTable {
        PivotAggregateTable::new(
            vec![1.0, 2.0, 3.0, 0.0, 0.0],
            vec![1, 1, 1, 2, 0],
            vec![10, 10, 20, 20, 30],
            PivotAggregateParams {
                row_count: 5,
                value_columns: 1,
                dimension_count: 1,
            },
            256 * 1024 * 1024,
        )
        .unwrap()
    }
    #[test]
    fn all_eleven_reducers_have_typed_empty_text_and_sample_semantics() {
        let result = table()
            .aggregate_batch(
                &[0; 11],
                &(0..11).collect::<Vec<_>>(),
                &[0; 12],
                &[],
                &[0],
                &[],
            )
            .unwrap();
        assert_eq!(result.states, vec![1; 11]);
        for (actual, expected) in result.values.iter().zip([
            6.0,
            4.0,
            3.0,
            2.0,
            1.0,
            3.0,
            6.0,
            1.0,
            (2.0f64 / 3.0).sqrt(),
            1.0,
            2.0 / 3.0,
        ]) {
            assert!((actual - expected).abs() < 1e-12);
        }
    }
    #[test]
    fn scopes_and_peer_union_preserve_source_order_and_apply_selection() {
        let mut table = table();
        table.set_selection(vec![1, 0, 1, 1, 1]).unwrap();
        let result = table
            .aggregate_batch(
                &[0, 0, 0],
                &[0, 1, 0],
                &[0, 1, 2, 3],
                &[0, 0, 0],
                &[0, 1, 3, 4],
                &[10, 10, 20, 99],
            )
            .unwrap();
        assert_eq!(result.values, vec![1.0, 3.0, 0.0]);
        assert_eq!(result.states, vec![1, 1, 0]);
    }
    #[test]
    fn invalid_csr_selection_and_resource_budget_are_rejected() {
        assert!(
            table()
                .aggregate_batch(&[0], &[0], &[0, 2], &[0], &[0, 1], &[10])
                .is_err()
        );
        assert!(
            table()
                .aggregate_batch(&[0], &[0], &[0, 2], &[0, 0], &[0, 1, 2], &[10, 20])
                .is_err()
        );
        assert!(table().set_selection(vec![2; 5]).is_err());
        assert!(
            PivotAggregateTable::new(
                vec![],
                vec![],
                vec![],
                PivotAggregateParams {
                    row_count: 0,
                    value_columns: 1,
                    dimension_count: 0
                },
                1
            )
            .is_err()
        );
    }
    #[test]
    fn empty_singleton_large_offsets_and_overflow_are_explicit() {
        let params = PivotAggregateParams {
            row_count: 3,
            value_columns: 1,
            dimension_count: 1,
        };
        let table = PivotAggregateTable::new(
            vec![1e12, 1e12 + 1.0, 1e12 + 2.0],
            vec![1; 3],
            vec![1, 1, 1],
            params,
            256 * 1024 * 1024,
        )
        .unwrap();
        assert_eq!(
            table
                .aggregate_batch(&[0], &[9], &[0, 0], &[], &[0], &[])
                .unwrap()
                .values,
            vec![1.0]
        );
        let mut overflow = Accumulator::default();
        overflow.push(f64::MAX, 1);
        overflow.push(f64::MAX, 1);
        assert_eq!(overflow.finish(0).1, 2);
        let mut singleton = Accumulator::default();
        singleton.push(5.0, 1);
        assert_eq!(singleton.finish(7).1, 0);
        assert_eq!(Accumulator::default().finish(1), (0.0, 1));
        assert_eq!(Accumulator::default().finish(0).1, 0);
    }
}
