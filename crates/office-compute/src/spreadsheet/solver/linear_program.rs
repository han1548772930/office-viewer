//! Incremental two-phase simplex for the spreadsheet Solver. The host supplies
//! affine coefficients from the authoritative formula evaluator. Every input row
//! after the objective is `a*x <= b`; unrestricted variables are split internally.
use crate::ComputeError;
use office_wasm_bridge::RetainedBuffer;
use serde::{Deserialize, Serialize};

#[derive(Clone, Debug, Deserialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
/// Shape and numerical policy of an affine objective and inequality matrix.
pub struct LinearProgramParams {
    pub variables: usize,
    pub constraints: usize,
    pub non_negative: bool,
    pub maximize: bool,
    pub precision: f64,
    pub automatic_scaling: bool,
}
impl LinearProgramParams {
    /// Construct the Office default numerical policy.
    pub fn new(variables: usize, constraints: usize) -> Self {
        Self {
            variables,
            constraints,
            non_negative: true,
            maximize: true,
            precision: 1e-6,
            automatic_scaling: false,
        }
    }
    /// Input, independent output, and conservatively bounded working bytes.
    pub fn memory(&self) -> Result<(usize, usize, usize), ComputeError> {
        if !(1..=200).contains(&self.variables)
            || self.constraints > 20_002
            || !self.precision.is_finite()
            || self.precision < 0.0
            || self.precision >= 1.0
        {
            return Err(ComputeError::invalid(
                "Invalid linear program shape or precision",
            ));
        }
        let columns = self.columns();
        let input = (self.constraints + 1) * (self.variables + 1) * 8;
        let output = self.variables * 8;
        let tableau = (self.constraints + 2) * (columns + 2) * 8;
        Ok((
            input,
            output,
            input * 2
                + output * 2
                + tableau
                + (self.constraints + columns + 1) * 16
                + 8 * 1024 * 1024,
        ))
    }
    fn columns(&self) -> usize {
        self.variables * if self.non_negative { 1 } else { 2 }
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase")]
/// A numerical failure is never reported as an optimum or infeasibility proof.
pub enum LinearProgramStatus {
    Running,
    Optimal,
    Infeasible,
    Unbounded,
    NumericLimit,
}
#[derive(Clone, Copy, Debug, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase")]
/// Scalar progress; bulk variable values are copied separately on demand.
pub struct LinearProgramState {
    pub status: LinearProgramStatus,
    pub iteration: u32,
    pub feasible: bool,
    pub objective: Option<f64>,
}
#[derive(Clone, Copy)]
enum Phase {
    Start,
    Feasibility,
    RemoveArtificial(usize),
    Optimize,
}
struct Pivot {
    row: usize,
    column: usize,
    next_row: usize,
    inverse: f64,
}

/// Retains a single tableau and advances at most a bounded number of scalar
/// operations per call. No browser or workbook state is owned by this kernel.
pub struct LinearProgram {
    params: LinearProgramParams,
    table: Vec<f64>,
    basic: Vec<i32>,
    nonbasic: Vec<i32>,
    phase: Phase,
    pivot: Option<Pivot>,
    status: LinearProgramStatus,
    iteration: u32,
    objective_scale: f64,
    objective_offset: f64,
    solution: Vec<f64>,
    solution_objective: Option<f64>,
}
fn allocated<T: Clone>(count: usize, value: T) -> Result<Vec<T>, ComputeError> {
    let mut result = Vec::new();
    result.try_reserve_exact(count).map_err(|_| {
        ComputeError::new(
            "COMPUTE_MEMORY_LIMIT",
            "Cannot allocate linear program working storage",
        )
    })?;
    result.resize(count, value);
    Ok(result)
}

// Never silently erase a nonzero tableau coefficient through underflow.
// A lost term can turn a bounded model into a false unboundedness certificate.
fn resolved_product(left: f64, right: f64) -> Option<f64> {
    let product = left * right;
    (product.is_finite() && (product != 0.0 || left == 0.0 || right == 0.0)).then_some(product)
}

fn resolved_elimination(previous: f64, pivot: f64, factor: f64) -> Option<f64> {
    let adjustment = resolved_product(pivot, factor)?;
    // One rounding preserves the residual lost by a separately rounded product
    // and subtraction. Absorbed nonzero corrections are still unresolved.
    let result = (-factor).mul_add(pivot, previous);
    (result.is_finite() && (result != previous || adjustment == 0.0)).then_some(result)
}
impl LinearProgram {
    /// Validate before allocating the tableau; the retained input is consumed
    /// without an intermediate Rust clone and released after normalization.
    pub fn new(
        input: impl Into<RetainedBuffer<f64>>,
        params: LinearProgramParams,
        budget: usize,
    ) -> Result<Self, ComputeError> {
        let (bytes, _, peak) = params.memory()?;
        if peak > budget {
            return Err(ComputeError::new(
                "COMPUTE_MEMORY_LIMIT",
                "Linear program exceeds working budget",
            ));
        }
        let input = input.into();
        if input.len() != bytes / 8 || input.iter().any(|value| !value.is_finite()) {
            return Err(ComputeError::invalid(
                "Linear program coefficients must match dimensions and be finite",
            ));
        }
        let n = params.columns();
        let m = params.constraints;
        let width = n + 2;
        let mut table = allocated((m + 2) * width, 0.0)?;
        let mut basic = allocated(m, 0)?;
        let mut nonbasic = allocated(n + 1, 0)?;
        let source_width = params.variables + 1;
        let scale_for = |row: &[f64]| {
            if params.automatic_scaling {
                let largest = row
                    .iter()
                    .fold(0.0_f64, |scale, value| scale.max(value.abs()))
                    .max(f64::MIN_POSITIVE);
                // Use the leading binary exponent so scaling exact dependent
                // rows does not introduce additional rounding into their ratios.
                f64::from_bits(largest.to_bits() & 0x7ff0_0000_0000_0000)
            } else {
                1.0
            }
        };
        let objective_scale = scale_for(&input[..params.variables]);
        let mut lost_coefficient = false;
        for j in 0..n {
            let sign = if j < params.variables { 1.0 } else { -1.0 };
            let source = j % params.variables;
            nonbasic[j] = j as i32;
            table[m * width + j] =
                input[source] / objective_scale * sign * if params.maximize { -1.0 } else { 1.0 };
            lost_coefficient |= input[source] != 0.0 && table[m * width + j] == 0.0;
        }
        nonbasic[n] = -1;
        table[(m + 1) * width + n] = 1.0;
        for i in 0..m {
            basic[i] = (n + i) as i32;
            let source = &input[(i + 1) * source_width..(i + 2) * source_width];
            let scale = scale_for(source);
            for j in 0..n {
                table[i * width + j] = source[j % params.variables] / scale
                    * if j < params.variables { 1.0 } else { -1.0 };
                lost_coefficient |=
                    source[j % params.variables] != 0.0 && table[i * width + j] == 0.0;
            }
            table[i * width + n] = -1.0;
            table[i * width + n + 1] = source[params.variables] / scale;
            lost_coefficient |= source[params.variables] != 0.0 && table[i * width + n + 1] == 0.0;
        }
        Ok(Self {
            objective_offset: input[params.variables],
            solution: allocated(params.variables, 0.0)?,
            solution_objective: None,
            params,
            table,
            basic,
            nonbasic,
            phase: Phase::Start,
            pivot: None,
            status: if lost_coefficient {
                LinearProgramStatus::NumericLimit
            } else {
                LinearProgramStatus::Running
            },
            iteration: 0,
            objective_scale,
        })
    }
    fn width(&self) -> usize {
        self.params.columns() + 2
    }
    fn epsilon(&self) -> f64 {
        1e-12
    }
    fn at(&self, row: usize, column: usize) -> f64 {
        self.table[row * self.width() + column]
    }
    /// Retain the last completed feasible basis during a partial pivot. The
    /// candidate vector and objective always describe the same completed basis.
    pub fn state(&self) -> LinearProgramState {
        let objective = if self.status == LinearProgramStatus::NumericLimit {
            None
        } else {
            self.solution_objective
        };
        LinearProgramState {
            status: self.status,
            iteration: self.iteration,
            feasible: objective.is_some(),
            objective,
        }
    }
    /// Borrow the last completed finite basis without a Rust buffer clone. The
    /// borrow must end before stepping again; WASM exports an independent copy.
    pub fn solution(&self) -> Result<&[f64], ComputeError> {
        if !self.state().feasible {
            return Err(ComputeError::invalid(
                "Linear program has no completed feasible basis",
            ));
        }
        Ok(&self.solution)
    }
    fn retain_solution(&mut self) {
        if self.pivot.is_some()
            || !matches!(self.phase, Phase::Optimize)
            || self.status == LinearProgramStatus::NumericLimit
        {
            return;
        }
        let objective = self.at(self.params.constraints, self.params.columns() + 1)
            * self.objective_scale
            * if self.params.maximize { 1.0 } else { -1.0 }
            + self.objective_offset;
        self.solution.fill(0.0);
        for (i, &variable) in self.basic.iter().enumerate() {
            if variable >= 0 && (variable as usize) < self.params.columns() {
                let variable = variable as usize;
                let value = self.at(i, self.params.columns() + 1)
                    * if variable < self.params.variables {
                        1.0
                    } else {
                        -1.0
                    };
                self.solution[variable % self.params.variables] += value;
            }
        }
        if !objective.is_finite() || self.solution.iter().any(|value| !value.is_finite()) {
            self.solution_objective = None;
            self.status = LinearProgramStatus::NumericLimit;
        } else {
            self.solution_objective = Some(objective);
        }
    }
    fn begin_pivot(&mut self, row: usize, column: usize) {
        let inverse = 1.0 / self.at(row, column);
        if !inverse.is_finite() {
            self.status = LinearProgramStatus::NumericLimit;
            return;
        }
        self.pivot = Some(Pivot {
            row,
            column,
            next_row: 0,
            inverse,
        });
    }
    // Whole rows are atomic: the old pivot column is retained until all other
    // coefficients in that row have been updated, even across step boundaries.
    fn advance_pivot(&mut self, budget: &mut usize) {
        let Some(mut pivot) = self.pivot.take() else {
            return;
        };
        let width = self.width();
        let rows = self.params.constraints + 2;
        while pivot.next_row < rows && *budget > 0 {
            let row = pivot.next_row;
            pivot.next_row += 1;
            if row == pivot.row {
                continue;
            }
            let Some(factor) = resolved_product(self.at(row, pivot.column), pivot.inverse) else {
                self.status = LinearProgramStatus::NumericLimit;
                return;
            };
            for column in 0..width {
                if column != pivot.column {
                    let Some(updated) = resolved_elimination(
                        self.at(row, column),
                        self.at(pivot.row, column),
                        factor,
                    ) else {
                        self.status = LinearProgramStatus::NumericLimit;
                        return;
                    };
                    self.table[row * width + column] = updated;
                }
            }
            self.table[row * width + pivot.column] = -factor;
            if self.table[row * width..(row + 1) * width]
                .iter()
                .any(|value| !value.is_finite())
            {
                self.status = LinearProgramStatus::NumericLimit;
                return;
            }
            *budget = budget.saturating_sub(width);
        }
        if pivot.next_row < rows {
            self.pivot = Some(pivot);
            return;
        }
        for column in 0..width {
            if column != pivot.column {
                let Some(scaled) = resolved_product(self.at(pivot.row, column), pivot.inverse)
                else {
                    self.status = LinearProgramStatus::NumericLimit;
                    return;
                };
                self.table[pivot.row * width + column] = scaled;
            }
        }
        self.table[pivot.row * width + pivot.column] = pivot.inverse;
        if self.table[pivot.row * width..(pivot.row + 1) * width]
            .iter()
            .any(|value| !value.is_finite())
        {
            self.status = LinearProgramStatus::NumericLimit;
            return;
        }
        std::mem::swap(&mut self.basic[pivot.row], &mut self.nonbasic[pivot.column]);
        self.iteration += 1;
    }
    fn simplex_pivot(&mut self, objective: usize, artificial: bool) -> bool {
        let n = self.params.columns();
        let epsilon = self.epsilon();
        // Bland's rule avoids cycling on degenerate/redundant constraints.
        let entering = (0..=n)
            .filter(|&j| (artificial || self.nonbasic[j] != -1) && self.at(objective, j) < -epsilon)
            .min_by_key(|&j| self.nonbasic[j]);
        let Some(column) = entering else {
            // A reduced cost below pivot resolution is not an optimality
            // certificate. This also catches under-scaled author objectives.
            if (0..=n)
                .any(|j| (artificial || self.nonbasic[j] != -1) && self.at(objective, j) < 0.0)
            {
                self.status = LinearProgramStatus::NumericLimit;
                return true;
            }
            return false;
        };
        let mut leaving = None;
        let mut minimum = f64::INFINITY;
        let mut unresolved_bound = false;
        for row in 0..self.params.constraints {
            let coefficient = self.at(row, column);
            if coefficient <= epsilon {
                unresolved_bound |= coefficient > 0.0;
                continue;
            }
            let ratio = self.at(row, n + 1) / coefficient;
            if !ratio.is_finite() {
                self.status = LinearProgramStatus::NumericLimit;
                return true;
            }
            if ratio < minimum - epsilon
                || (ratio - minimum).abs() <= epsilon
                    && leaving.is_none_or(|old| self.basic[row] < self.basic[old])
            {
                minimum = ratio;
                leaving = Some(row);
            }
        }
        if let Some(row) = leaving {
            self.begin_pivot(row, column);
        } else {
            self.status = if artificial || unresolved_bound {
                LinearProgramStatus::NumericLimit
            } else {
                LinearProgramStatus::Unbounded
            };
        }
        true
    }
    /// Advance one partial/completed pivot, bounded by scalar operations. The
    /// host can yield/cancel or enforce its iteration/time policy between calls.
    pub fn step(&mut self, operations: u32) -> Result<LinearProgramState, ComputeError> {
        if operations == 0 || operations > 1_000_000 {
            return Err(ComputeError::invalid("Invalid simplex step budget"));
        }
        if self.status != LinearProgramStatus::Running {
            return Ok(self.state());
        }
        if self.iteration >= 1_000_000 {
            self.status = LinearProgramStatus::NumericLimit;
            return Ok(self.state());
        }
        let n = self.params.columns();
        let m = self.params.constraints;
        if self.pivot.is_none() {
            match self.phase {
                Phase::Start => {
                    let row =
                        (0..m).min_by(|&a, &b| self.at(a, n + 1).total_cmp(&self.at(b, n + 1)));
                    if let Some(row) = row.filter(|&row| self.at(row, n + 1) < -self.epsilon()) {
                        self.phase = Phase::Feasibility;
                        self.begin_pivot(row, n);
                    } else {
                        self.phase = Phase::Optimize;
                    }
                }
                Phase::Feasibility => {
                    if !self.simplex_pivot(m + 1, true) {
                        if self.at(m + 1, n + 1).abs() > self.params.precision.max(self.epsilon()) {
                            self.status = LinearProgramStatus::Infeasible;
                        } else {
                            self.phase = Phase::RemoveArtificial(0);
                        }
                    }
                }
                Phase::RemoveArtificial(start) => {
                    if let Some(row) = (start..m).find(|&row| self.basic[row] == -1) {
                        self.phase = Phase::RemoveArtificial(row + 1);
                        let column = (0..=n)
                            .filter(|&j| {
                                self.nonbasic[j] != -1 && self.at(row, j).abs() > self.epsilon()
                            })
                            .min_by_key(|&j| self.nonbasic[j]);
                        if let Some(column) = column {
                            self.begin_pivot(row, column);
                        }
                    } else {
                        self.phase = Phase::Optimize;
                    }
                }
                Phase::Optimize => {
                    if !self.simplex_pivot(m, false) {
                        self.status = LinearProgramStatus::Optimal;
                    }
                }
            }
        }
        if self.pivot.is_some() {
            self.advance_pivot(&mut (operations as usize));
        }
        self.retain_solution();
        if self.status == LinearProgramStatus::Optimal && !self.state().feasible {
            self.status = LinearProgramStatus::NumericLimit;
        }
        Ok(self.state())
    }
}

#[cfg(test)]
#[path = "linear_program_tests.rs"]
mod tests;
