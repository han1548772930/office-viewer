use office_wasm_bridge::RetainedBuffer;
use crate::ComputeError;
use serde::{Deserialize, Serialize};

#[derive(Debug, Clone, Copy, Deserialize, Serialize, PartialEq, Eq)]
#[serde(rename_all = "camelCase")]
pub enum FormulaNumericOperation {
    Multiply,
    Inverse,
    Determinant,
    LeastSquares,
    Moments,
    PairedMoments,
    Frequencies,
    Sort,
}

#[derive(Debug, Clone, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct FormulaNumericParams {
    pub operation: FormulaNumericOperation,
    pub rows: usize,
    pub columns: usize,
    pub right_columns: usize,
    pub constant: bool,
}
pub struct FormulaNumericMemory {
    pub input_bytes: usize,
    pub output_bytes: usize,
    pub estimated_peak_bytes: usize,
}
pub struct FormulaNumericResult {
    pub values: Vec<f64>,
    pub status: u8,
}

fn zeroes(length: usize) -> Result<Vec<f64>, ComputeError> {
    let mut values = Vec::new();
    values
        .try_reserve_exact(length)
        .map_err(|_| ComputeError::memory())?;
    values.resize(length, 0.0);
    Ok(values)
}
impl FormulaNumericParams {
    pub fn lengths(&self) -> Result<(usize, usize, usize, usize), ComputeError> {
        use FormulaNumericOperation::*;
        if self.rows == 0
            || self.rows > crate::MAX_ELEMENTS
            || self.columns > crate::MAX_ELEMENTS
            || self.right_columns > crate::MAX_ELEMENTS
        {
            return Err(ComputeError::invalid(
                "Formula numeric dimensions are invalid",
            ));
        }
        let multiply = |a: usize, b: usize| a.checked_mul(b).ok_or_else(ComputeError::memory);
        let size = self
            .columns
            .checked_add(usize::from(self.constant))
            .ok_or_else(ComputeError::memory)?;
        let lengths = match self.operation {
            Multiply if self.columns > 0 && self.right_columns > 0 => (
                multiply(self.rows, self.columns)?,
                multiply(self.columns, self.right_columns)?,
                multiply(self.rows, self.right_columns)?,
                0,
            ),
            Inverse | Determinant if self.columns == self.rows => {
                let square = multiply(self.rows, self.rows)?;
                (
                    square,
                    0,
                    if self.operation == Inverse { square } else { 1 },
                    multiply(square, 8)?,
                )
            }
            LeastSquares if size > 0 => {
                let scratch = multiply(multiply(self.rows, size)?, 8)?
                    .checked_add(multiply(multiply(size, size)?, 16)?)
                    .and_then(|bytes| bytes.checked_add(size.checked_mul(60)?))
                    .ok_or_else(ComputeError::memory)?;
                (
                    multiply(self.rows, self.columns)?,
                    self.rows,
                    size.checked_mul(2)
                        .and_then(|n| n.checked_add(6))
                        .ok_or_else(ComputeError::memory)?,
                    scratch,
                )
            }
            Frequencies
                if self.columns > 0
                    && self.columns <= self.rows
                    && self.right_columns == 0
                    && !self.constant =>
            {
                (self.rows, 0, self.columns, 0)
            }
            PairedMoments => (self.rows, self.rows, 6, 0),
            Moments => (self.rows, 0, 8, 0),
            Sort => (self.rows, 0, self.rows, multiply(self.rows, 8)?),
            _ => {
                return Err(ComputeError::invalid(
                    "Formula numeric operation dimensions do not match",
                ));
            }
        };
        if lengths.0 > crate::MAX_ELEMENTS
            || lengths.1 > crate::MAX_ELEMENTS
            || lengths.2 > crate::MAX_ELEMENTS
        {
            return Err(ComputeError::memory());
        }
        Ok(lengths)
    }
    pub fn memory_estimate(&self) -> Result<FormulaNumericMemory, ComputeError> {
        let (left, right, output, scratch) = self.lengths()?;
        let input_bytes = left
            .checked_add(right)
            .and_then(|n| n.checked_mul(8))
            .ok_or_else(ComputeError::memory)?;
        let output_bytes = output.checked_mul(8).ok_or_else(ComputeError::memory)?;
        let estimated_peak_bytes = input_bytes
            .checked_mul(2)
            .and_then(|n| n.checked_add(output_bytes.checked_mul(2)?))
            .and_then(|n| n.checked_add(scratch))
            .and_then(|n| n.checked_add(8 * 1024 * 1024))
            .ok_or_else(ComputeError::memory)?;
        Ok(FormulaNumericMemory {
            input_bytes,
            output_bytes,
            estimated_peak_bytes,
        })
    }
}

#[derive(Default)]
struct Gauss {
    phase: u8,
    pivot: usize,
    best: usize,
    cursor: usize,
    row: usize,
    factor: f64,
    divisor: f64,
    log_determinant: f64,
    sign: f64,
}
#[derive(Default)]
struct MomentAccumulator {
    index: usize,
    mean: f64,
    m2: f64,
    m3: f64,
    m4: f64,
    sum: f64,
    compensation: f64,
    min: f64,
    max: f64,
}
#[derive(Default)]
struct Pair {
    index: usize,
    x: f64,
    y: f64,
    xx: f64,
    yy: f64,
    xy: f64,
}
struct MergeSort {
    width: usize,
    start: usize,
    middle: usize,
    end: usize,
    left: usize,
    right: usize,
    write: usize,
    sorting: bool,
}
struct Qr {
    vectors: Vec<f64>,
    r: Vec<f64>,
    inverse: Vec<f64>,
    norms: Vec<f64>,
    permutation: Vec<usize>,
    projection: Vec<f64>,
    coefficients: Vec<f64>,
    phase: u8,
    k: usize,
    pivot: usize,
    cursor: usize,
    column: usize,
    row: usize,
    repeat: u8,
    rank: usize,
    scale: f64,
    length: f64,
    sum: f64,
    average: f64,
    sst: f64,
    sse: f64,
}
impl Qr {
    fn new(rows: usize, size: usize) -> Result<Self, ComputeError> {
        let mut permutation = Vec::new();
        permutation
            .try_reserve_exact(size)
            .map_err(|_| ComputeError::memory())?;
        permutation.extend(0..size);
        Ok(Self {
            vectors: zeroes(rows * size)?,
            r: zeroes(size * size)?,
            inverse: zeroes(size * size)?,
            norms: zeroes(size)?,
            projection: zeroes(size)?,
            coefficients: zeroes(size)?,
            permutation,
            phase: 0,
            k: 0,
            pivot: 0,
            cursor: 0,
            column: 0,
            row: 0,
            repeat: 0,
            rank: size,
            scale: 0.0,
            length: 0.0,
            sum: 0.0,
            average: 0.0,
            sst: 0.0,
            sse: 0.0,
        })
    }
}
enum State {
    Frequencies { index: usize },
    Multiply { cell: usize, inner: usize, sum: f64 },
    Gauss(Gauss),
    Moments(MomentAccumulator),
    Pair(Pair),
    Sort(MergeSort),
    Qr(Qr),
}

/// Each step has a scalar-operation budget. A million-row dot product or a
/// single matrix inversion is never an indivisible Worker step.
pub struct FormulaNumeric {
    params: FormulaNumericParams,
    left: RetainedBuffer<f64>,
    right: RetainedBuffer<f64>,
    output: RetainedBuffer<f64>,
    state: State,
    processed: u64,
    work: f64,
    done: bool,
    status: u8,
    consumed: bool,
    checked_output: usize,
    result_checked: bool,
}
impl FormulaNumeric {
    pub fn new(
        left: impl Into<RetainedBuffer<f64>>,
        right: impl Into<RetainedBuffer<f64>>,
        params: FormulaNumericParams,
        budget: usize,
    ) -> Result<Self, ComputeError> {
        let left = left.into();
        let right = right.into();
        let (left_length, right_length, output_length, _) = params.lengths()?;
        if left.len() != left_length || right.len() != right_length {
            return Err(ComputeError::invalid(
                "Formula numeric block lengths differ",
            ));
        }
        if params.memory_estimate()?.estimated_peak_bytes > budget {
            return Err(ComputeError::memory());
        }
        if left.iter().chain(&right).any(|value| !value.is_finite()) {
            return Err(ComputeError::invalid(
                "Formula numeric inputs must already be finite and coerced",
            ));
        }
        let mut output: RetainedBuffer<f64> = zeroes(output_length)?.into();
        let rows = params.rows as f64;
        let size = params.columns + usize::from(params.constant);
        use FormulaNumericOperation::*;
        let (state, work) = match params.operation {
            Multiply => (
                State::Multiply {
                    cell: 0,
                    inner: 0,
                    sum: 0.0,
                },
                rows * params.columns as f64 * params.right_columns as f64,
            ),
            Inverse | Determinant => {
                if params.operation == Inverse {
                    for index in 0..params.rows {
                        output[index * params.rows + index] = 1.0;
                    }
                }
                (
                    State::Gauss(Gauss {
                        sign: 1.0,
                        ..Default::default()
                    }),
                    2.0 * rows.powi(3) + 4.0 * rows.powi(2),
                )
            }
            LeastSquares => (
                State::Qr(Qr::new(params.rows, size)?),
                6.0 * rows * (size as f64).powi(2)
                    + 2.0 * (size as f64).powi(3)
                    + 12.0 * rows * size as f64,
            ),
            Moments => (
                State::Moments(MomentAccumulator {
                    min: f64::INFINITY,
                    max: f64::NEG_INFINITY,
                    ..Default::default()
                }),
                rows,
            ),
            Frequencies => (State::Frequencies { index: 0 }, rows),
            PairedMoments => (State::Pair(Pair::default()), rows),
            Sort => (
                State::Sort(MergeSort {
                    width: 1,
                    start: 0,
                    middle: 0,
                    end: 0,
                    left: 0,
                    right: 0,
                    write: 0,
                    sorting: false,
                }),
                rows * rows.log2().ceil().max(1.0),
            ),
        };
        Ok(Self {
            params,
            left,
            right,
            output,
            state,
            processed: 0,
            work: work.max(1.0),
            done: false,
            status: 0,
            consumed: false,
            checked_output: 0,
            result_checked: false,
        })
    }
    pub fn progress(&self) -> f64 {
        if self.done && self.result_checked {
            1.0
        } else {
            (self.processed as f64 / self.work).min(0.999)
        }
    }
    pub fn step(&mut self, budget: u32) -> Result<bool, ComputeError> {
        if self.consumed {
            return Err(ComputeError::new(
                "COMPUTE_RESULT_CONSUMED",
                "Formula numeric result was consumed",
            ));
        }
        for _ in 0..budget.clamp(1, 65_536) {
            if self.done {
                // Higher centered moments can overflow independently of a usable
                // mean or variance. Their caller checks the selected statistic.
                if self.status != 0
                    || matches!(
                        self.params.operation,
                        FormulaNumericOperation::Moments | FormulaNumericOperation::PairedMoments
                    )
                    || self.checked_output == self.output.len()
                {
                    self.result_checked = true;
                    break;
                }
                if !self.output[self.checked_output].is_finite() {
                    self.status = 2;
                    self.result_checked = true;
                    break;
                }
                self.checked_output += 1;
                continue;
            }
            self.processed += 1;
            let n = self.params.rows;
            match &mut self.state {
                State::Multiply { cell, inner, sum } => {
                    let row = *cell / self.params.right_columns;
                    let col = *cell % self.params.right_columns;
                    *sum += self.left[row * self.params.columns + *inner]
                        * self.right[*inner * self.params.right_columns + col];
                    *inner += 1;
                    if *inner == self.params.columns {
                        self.output[*cell] = *sum;
                        *cell += 1;
                        *inner = 0;
                        *sum = 0.0;
                        self.done = *cell == self.output.len();
                    }
                }
                State::Frequencies { index } => {
                    let key = self.left[*index];
                    if key < 0.0 || key >= self.output.len() as f64 || key.fract() != 0.0 {
                        return Err(ComputeError::invalid("Invalid frequency dictionary index"));
                    }
                    self.output[key as usize] += 1.0;
                    *index += 1;
                    self.done = *index == n;
                }
                State::Moments(m) => {
                    let value = self.left[m.index];
                    let count = m.index as f64 + 1.0;
                    let delta = value - m.mean;
                    let dn = delta / count;
                    let dn2 = dn * dn;
                    let term = delta * dn * m.index as f64;
                    m.m4 += term * dn2 * (count * count - 3.0 * count + 3.0) + 6.0 * dn2 * m.m2
                        - 4.0 * dn * m.m3;
                    m.m3 += term * dn * (count - 2.0) - 3.0 * dn * m.m2;
                    m.m2 += term;
                    m.mean += dn;
                    let adjusted = value - m.compensation;
                    let next = m.sum + adjusted;
                    m.compensation = (next - m.sum) - adjusted;
                    m.sum = next;
                    m.min = m.min.min(value);
                    m.max = m.max.max(value);
                    m.index += 1;
                    if m.index == n {
                        self.output.copy_from_slice(&[
                            n as f64,
                            m.sum,
                            m.mean,
                            m.min,
                            m.max,
                            m.m2.max(0.0),
                            m.m3,
                            m.m4.max(0.0),
                        ]);
                        self.done = true;
                    }
                }
                State::Pair(p) => {
                    let count = p.index as f64 + 1.0;
                    let dx = self.left[p.index] - p.x;
                    let dy = self.right[p.index] - p.y;
                    p.x += dx / count;
                    p.y += dy / count;
                    p.xx += dx * (self.left[p.index] - p.x);
                    p.yy += dy * (self.right[p.index] - p.y);
                    p.xy += dx * (self.right[p.index] - p.y);
                    p.index += 1;
                    if p.index == n {
                        self.output.copy_from_slice(&[
                            n as f64,
                            p.x,
                            p.y,
                            p.xx.max(0.0),
                            p.yy.max(0.0),
                            p.xy,
                        ]);
                        self.done = true;
                    }
                }
                State::Sort(s) => {
                    if n < 2 || s.width >= n {
                        self.output = std::mem::take(&mut self.left);
                        self.done = true;
                        continue;
                    }
                    if !s.sorting {
                        if s.start >= n {
                            std::mem::swap(&mut self.left, &mut self.output);
                            s.width = s.width.saturating_mul(2);
                            s.start = 0;
                            continue;
                        }
                        s.middle = (s.start + s.width).min(n);
                        s.end = (s.middle + s.width).min(n);
                        s.left = s.start;
                        s.right = s.middle;
                        s.write = s.start;
                        s.sorting = true;
                    }
                    let index = if s.right >= s.end
                        || s.left < s.middle && self.left[s.left] <= self.left[s.right]
                    {
                        let i = s.left;
                        s.left += 1;
                        i
                    } else {
                        let i = s.right;
                        s.right += 1;
                        i
                    };
                    self.output[s.write] = self.left[index];
                    s.write += 1;
                    if s.write == s.end {
                        s.start = s.end;
                        s.sorting = false;
                    }
                }
                State::Gauss(g) => {
                    if self.params.operation == FormulaNumericOperation::Determinant && n <= 2 {
                        self.output[0] = if n == 1 {
                            self.left[0]
                        } else {
                            self.left[0] * self.left[3] - self.left[1] * self.left[2]
                        };
                        self.done = true;
                        continue;
                    }
                    if g.pivot == n {
                        if self.params.operation == FormulaNumericOperation::Determinant {
                            self.output[0] = g.sign * g.log_determinant.exp();
                        }
                        self.done = true;
                        continue;
                    }
                    match g.phase {
                        0 => {
                            if g.cursor == 0 {
                                g.cursor = g.pivot;
                                g.best = g.pivot;
                            }
                            if self.left[g.cursor * n + g.pivot].abs()
                                > self.left[g.best * n + g.pivot].abs()
                            {
                                g.best = g.cursor;
                            }
                            g.cursor += 1;
                            if g.cursor == n {
                                g.divisor = self.left[g.best * n + g.pivot];
                                if g.divisor == 0.0
                                    || self.params.operation == FormulaNumericOperation::Determinant
                                        && n >= 3
                                        && g.divisor.abs() <= 1e-11
                                {
                                    self.done = true;
                                    if self.params.operation == FormulaNumericOperation::Inverse {
                                        self.status = 1;
                                    } else {
                                        self.output[0] = 0.0;
                                    }
                                    continue;
                                }
                                g.sign *= g.divisor.signum();
                                g.log_determinant += g.divisor.abs().ln();
                                if g.best != g.pivot {
                                    g.sign = -g.sign;
                                }
                                g.cursor = 0;
                                g.phase = 1;
                            }
                        }
                        1 => {
                            if g.best != g.pivot {
                                self.left
                                    .swap(g.pivot * n + g.cursor, g.best * n + g.cursor);
                                if self.params.operation == FormulaNumericOperation::Inverse {
                                    self.output
                                        .swap(g.pivot * n + g.cursor, g.best * n + g.cursor);
                                }
                            }
                            g.cursor += 1;
                            if g.cursor == n {
                                g.cursor = 0;
                                g.phase = 2;
                            }
                        }
                        2 => {
                            self.left[g.pivot * n + g.cursor] /= g.divisor;
                            if self.params.operation == FormulaNumericOperation::Inverse {
                                self.output[g.pivot * n + g.cursor] /= g.divisor;
                            }
                            g.cursor += 1;
                            if g.cursor == n {
                                g.cursor = 0;
                                g.row = 0;
                                g.phase = 3;
                            }
                        }
                        _ => {
                            if g.row == g.pivot {
                                g.row += 1;
                            }
                            if g.row >= n {
                                g.pivot += 1;
                                g.cursor = 0;
                                g.phase = 0;
                                continue;
                            }
                            if g.cursor == 0 {
                                g.factor = self.left[g.row * n + g.pivot];
                            }
                            let pivot_value = self.left[g.pivot * n + g.cursor];
                            self.left[g.row * n + g.cursor] -= g.factor * pivot_value;
                            if self.params.operation == FormulaNumericOperation::Inverse {
                                let pivot_output = self.output[g.pivot * n + g.cursor];
                                self.output[g.row * n + g.cursor] -= g.factor * pivot_output;
                            }
                            g.cursor += 1;
                            if g.cursor == n {
                                g.row += 1;
                                g.cursor = 0;
                            }
                        }
                    }
                }
                State::Qr(q) => {
                    let size = self.params.columns + usize::from(self.params.constant);
                    match q.phase {
                        0 => {
                            let column = q.cursor / n;
                            let row = q.cursor % n;
                            let value = if column < self.params.columns {
                                self.left[row * self.params.columns + column]
                            } else {
                                1.0
                            };
                            q.vectors[q.cursor] = value;
                            q.norms[column] = q.norms[column].hypot(value);
                            q.cursor += 1;
                            q.scale = q.scale.max(q.norms[column]);
                            if q.cursor == n * size {
                                q.cursor = 0;
                                q.phase = 1;
                            }
                        }
                        1 => {
                            if q.k == size {
                                q.rank = size;
                                q.phase = 8;
                                q.row = size - 1;
                                q.cursor = size;
                                q.sum = q.projection[q.row];
                                continue;
                            }
                            q.pivot = q.k;
                            q.cursor = q.k;
                            q.phase = 7;
                        }
                        2 => {
                            if q.cursor < n {
                                q.vectors.swap(q.k * n + q.cursor, q.pivot * n + q.cursor);
                            } else if q.cursor < n + q.k {
                                let row = q.cursor - n;
                                q.r.swap(row * size + q.k, row * size + q.pivot);
                            }
                            q.cursor += 1;
                            if q.cursor >= n + q.k {
                                q.norms.swap(q.k, q.pivot);
                                q.permutation.swap(q.k, q.pivot);
                                q.length = q.norms[q.k];
                                if q.length
                                    <= q.scale.max(1.0) * f64::EPSILON * n.max(size) as f64 * 8.0
                                {
                                    q.rank = q.k;
                                    if q.rank == 0 {
                                        self.status = 1;
                                        self.done = true;
                                        continue;
                                    }
                                    q.row = q.rank - 1;
                                    q.cursor = q.rank;
                                    q.sum = q.projection[q.row];
                                    q.phase = 8;
                                } else {
                                    q.r[q.k * size + q.k] = q.length;
                                    q.cursor = 0;
                                    q.sum = 0.0;
                                    q.phase = 3;
                                }
                            }
                        }
                        3 => {
                            q.vectors[q.k * n + q.cursor] /= q.length;
                            q.sum += q.vectors[q.k * n + q.cursor] * self.right[q.cursor];
                            q.cursor += 1;
                            if q.cursor == n {
                                q.projection[q.k] = q.sum;
                                q.column = q.k + 1;
                                q.repeat = 0;
                                q.cursor = 0;
                                q.sum = 0.0;
                                if q.column == size {
                                    q.k += 1;
                                    q.phase = 1;
                                } else {
                                    q.phase = 4;
                                }
                            }
                        }
                        4 => {
                            q.sum +=
                                q.vectors[q.k * n + q.cursor] * q.vectors[q.column * n + q.cursor];
                            q.cursor += 1;
                            if q.cursor == n {
                                q.r[q.k * size + q.column] += q.sum;
                                q.cursor = 0;
                                q.phase = 5;
                            }
                        }
                        5 => {
                            let pivot_value = q.vectors[q.k * n + q.cursor];
                            q.vectors[q.column * n + q.cursor] -= q.sum * pivot_value;
                            q.cursor += 1;
                            if q.cursor == n {
                                q.cursor = 0;
                                q.sum = 0.0;
                                if q.repeat == 0 {
                                    q.repeat = 1;
                                    q.phase = 4;
                                } else {
                                    q.phase = 6;
                                }
                            }
                        }
                        6 => {
                            q.sum = q.sum.hypot(q.vectors[q.column * n + q.cursor]);
                            q.cursor += 1;
                            if q.cursor == n {
                                q.norms[q.column] = q.sum;
                                q.column += 1;
                                q.repeat = 0;
                                q.cursor = 0;
                                q.sum = 0.0;
                                if q.column == size {
                                    q.k += 1;
                                    q.phase = 1;
                                } else {
                                    q.phase = 4;
                                }
                            }
                        }
                        7 => {
                            if q.norms[q.cursor] > q.norms[q.pivot] {
                                q.pivot = q.cursor;
                            }
                            q.cursor += 1;
                            if q.cursor == size {
                                q.cursor = 0;
                                q.phase = 2;
                            }
                        }
                        8 => {
                            if q.cursor < q.rank {
                                q.sum -= q.r[q.row * size + q.cursor] * q.coefficients[q.cursor];
                                q.cursor += 1;
                            } else {
                                q.coefficients[q.row] = q.sum / q.r[q.row * size + q.row];
                                if q.row == 0 {
                                    q.phase = 9;
                                    q.cursor = 0;
                                } else {
                                    q.row -= 1;
                                    q.cursor = q.row + 1;
                                    q.sum = q.projection[q.row];
                                }
                            }
                        }
                        9 => {
                            self.output[q.permutation[q.cursor]] = q.coefficients[q.cursor];
                            q.cursor += 1;
                            if q.cursor == size {
                                q.phase = 10;
                                q.cursor = 0;
                                q.sum = 0.0;
                            }
                        }
                        10 => {
                            q.average += (self.right[q.cursor] - q.average) / (q.cursor + 1) as f64;
                            q.cursor += 1;
                            if q.cursor == n {
                                if !self.params.constant {
                                    q.average = 0.0;
                                }
                                q.phase = 11;
                                q.row = 0;
                                q.cursor = 0;
                                q.sum = if self.params.constant {
                                    self.output[self.params.columns]
                                } else {
                                    0.0
                                };
                            }
                        }
                        11 => {
                            if q.cursor < self.params.columns {
                                q.sum += self.left[q.row * self.params.columns + q.cursor]
                                    * self.output[q.cursor];
                                q.cursor += 1;
                            } else {
                                q.sse += (self.right[q.row] - q.sum).powi(2);
                                q.sst += (self.right[q.row] - q.average).powi(2);
                                q.row += 1;
                                q.cursor = 0;
                                q.sum = if self.params.constant {
                                    self.output[self.params.columns]
                                } else {
                                    0.0
                                };
                                if q.row == n {
                                    q.phase = 12;
                                    q.column = 0;
                                    q.row = q.rank - 1;
                                    q.cursor = q.rank;
                                    q.sum = if q.row == q.column { 1.0 } else { 0.0 };
                                }
                            }
                        }
                        12 => {
                            if q.cursor < q.rank {
                                q.sum -= q.r[q.row * size + q.cursor]
                                    * q.inverse[q.cursor * size + q.column];
                                q.cursor += 1;
                            } else {
                                q.inverse[q.row * size + q.column] =
                                    q.sum / q.r[q.row * size + q.row];
                                if q.row > 0 {
                                    q.row -= 1;
                                    q.cursor = q.row + 1;
                                    q.sum = if q.row == q.column { 1.0 } else { 0.0 };
                                } else {
                                    q.column += 1;
                                    if q.column == q.rank {
                                        q.phase = 13;
                                        q.row = 0;
                                        q.cursor = 0;
                                        q.sum = 0.0;
                                    } else {
                                        q.row = q.rank - 1;
                                        q.cursor = q.rank;
                                        q.sum = if q.row == q.column { 1.0 } else { 0.0 };
                                    }
                                }
                            }
                        }
                        _ => {
                            if q.cursor < q.rank {
                                q.sum += q.inverse[q.row * size + q.cursor].powi(2);
                                q.cursor += 1;
                            } else {
                                let degrees = n.saturating_sub(q.rank);
                                let variance = if degrees > 0 {
                                    q.sse / degrees as f64
                                } else {
                                    0.0
                                };
                                self.output[size + q.permutation[q.row]] =
                                    (variance * q.sum).sqrt();
                                q.row += 1;
                                q.cursor = 0;
                                q.sum = 0.0;
                                if q.row == q.rank {
                                    self.output[size * 2..].copy_from_slice(&[
                                        q.rank as f64,
                                        q.sse,
                                        (q.sst - q.sse).max(0.0),
                                        if q.sst == 0.0 {
                                            1.0
                                        } else {
                                            1.0 - q.sse / q.sst
                                        },
                                        variance.sqrt(),
                                        degrees as f64,
                                    ]);
                                    self.done = true;
                                }
                            }
                        }
                    }
                }
            }
        }
        Ok(self.done && self.result_checked)
    }
    pub fn take_result(&mut self) -> Result<FormulaNumericResult, ComputeError> {
        if !self.done || !self.result_checked {
            return Err(ComputeError::new(
                "COMPUTE_NOT_READY",
                "Formula numeric calculation is not complete",
            ));
        }
        if self.consumed {
            return Err(ComputeError::new(
                "COMPUTE_RESULT_CONSUMED",
                "Formula numeric result was consumed",
            ));
        }
        self.consumed = true;
        Ok(FormulaNumericResult {
            values: if self.status == 0 {
                std::mem::take(&mut self.output).into_vec()
            } else {
                Vec::new()
            },
            status: self.status,
        })
    }
}

#[cfg(test)]
mod tests;
