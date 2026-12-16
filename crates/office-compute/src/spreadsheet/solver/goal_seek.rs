//! Reverse-communication scalar goal seek. Formula evaluation remains in the
//! existing workbook engine; this owner only chooses the next numeric input.
use crate::ComputeError;
use serde::{Deserialize, Serialize};

#[derive(Clone, Debug, Deserialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
/// Finite scalar inputs and bounded iteration policy. The default UI uses a
/// tolerance of `1e-4` and at most 100 iterations.
pub struct GoalSeekParams {
    pub initial_value: f64,
    pub target_value: f64,
    pub tolerance: f64,
    pub max_iterations: u32,
}
impl GoalSeekParams {
    /// Create the default Office policy. Callers may adjust public tolerance and
    /// iteration fields before passing the parameters to `GoalSeek::new`.
    pub fn new(initial_value: f64, target_value: f64) -> Self {
        Self {
            initial_value,
            target_value,
            tolerance: 1e-4,
            max_iterations: 100,
        }
    }
}
#[derive(Clone, Copy, Debug, PartialEq, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase")]
/// Terminal causes remain distinct so callers can offer an explicit decision
/// about the last valid approximation.
pub enum GoalSeekStatus {
    Running,
    Converged,
    IterationLimit,
    NumericLimit,
    InvalidValue,
    Stopped,
}
#[derive(Clone, Copy, Debug, Serialize)]
#[non_exhaustive]
#[serde(rename_all = "camelCase")]
/// `next_value` is present only while running; current input/output always refer
/// to the same completed evaluation, including after an invalid subsequent one.
pub struct GoalSeekState {
    pub status: GoalSeekStatus,
    pub next_value: Option<f64>,
    pub changing_value: Option<f64>,
    pub current_value: Option<f64>,
    pub iteration: u32,
    pub evaluations: u32,
}
#[derive(Clone, Copy)]
struct Point {
    x: f64,
    y: f64,
    error: f64,
}
#[derive(Clone, Copy)]
enum Phase {
    Initial,
    Probe,
    Expand,
    Midpoint,
    Refine,
}

/// Bounded scalar search with an external authoritative formula evaluator.
///
/// ```
/// use office_compute::{GoalSeek, GoalSeekParams, GoalSeekStatus};
///
/// let mut owner = GoalSeek::new(GoalSeekParams::new(1.0, 2.0)).unwrap();
/// while let Some(x) = owner.state().next_value {
///     owner.observe(x * x).unwrap();
/// }
/// let result = owner.state();
/// assert_eq!(result.status, GoalSeekStatus::Converged);
/// let input = result.changing_value.unwrap();
/// assert_eq!(result.current_value, Some(input * input));
/// assert!((input * input - 2.0).abs() < 1e-4);
/// ```
pub struct GoalSeek {
    params: GoalSeekParams,
    status: GoalSeekStatus,
    phase: Phase,
    requested: f64,
    current: Option<Point>,
    initial: Option<Point>,
    previous: Option<Point>,
    left: Option<Point>,
    right: Option<Point>,
    middle: Option<Point>,
    direction: f64,
    iteration: u32,
    evaluations: u32,
}
impl GoalSeek {
    /// Validate inputs without evaluating or changing a workbook.
    pub fn new(params: GoalSeekParams) -> Result<Self, ComputeError> {
        if !params.initial_value.is_finite()
            || !params.target_value.is_finite()
            || !params.tolerance.is_finite()
            || params.tolerance <= 0.0
            || params.max_iterations == 0
            || params.max_iterations > 10_000
        {
            return Err(ComputeError::invalid(
                "Goal seek requires finite values, positive tolerance and 1..10000 iterations",
            ));
        }
        Ok(Self {
            requested: params.initial_value,
            params,
            status: GoalSeekStatus::Running,
            phase: Phase::Initial,
            current: None,
            initial: None,
            previous: None,
            left: None,
            right: None,
            middle: None,
            direction: 1.0,
            iteration: 0,
            evaluations: 0,
        })
    }
    /// Inspect the next trial and most recent completed value without advancing.
    pub fn state(&self) -> GoalSeekState {
        GoalSeekState {
            status: self.status,
            next_value: (self.status == GoalSeekStatus::Running).then_some(self.requested),
            changing_value: self.current.map(|point| point.x),
            current_value: self.current.map(|point| point.y),
            iteration: self.iteration,
            evaluations: self.evaluations,
        }
    }
    /// Stop idempotently, retaining the last valid completed pair.
    pub fn stop(&mut self) -> GoalSeekState {
        if self.status == GoalSeekStatus::Running {
            self.status = GoalSeekStatus::Stopped;
        }
        self.state()
    }
    /// Supply the formula result at the requested input. Nonfinite values stop
    /// the search; observations after termination return a consumed error.
    ///
    /// # Panics
    /// Only if the private phase/bracket invariant is broken by an internal bug.
    pub fn observe(&mut self, value: f64) -> Result<GoalSeekState, ComputeError> {
        if self.status != GoalSeekStatus::Running {
            return Err(ComputeError::new(
                "COMPUTE_RESULT_CONSUMED",
                "Goal seek already stopped",
            ));
        }
        self.evaluations += 1;
        let error = value - self.params.target_value;
        if !value.is_finite() || !error.is_finite() {
            self.status = GoalSeekStatus::InvalidValue;
            return Ok(self.state());
        }
        let point = Point {
            x: self.requested,
            y: value,
            error,
        };
        self.current = Some(point);
        if matches!(self.phase, Phase::Initial | Phase::Expand | Phase::Refine) {
            self.iteration += 1;
        }
        if error.abs() < self.params.tolerance {
            self.status = GoalSeekStatus::Converged;
            return Ok(self.state());
        }
        if self.iteration >= self.params.max_iterations {
            self.status = GoalSeekStatus::IterationLimit;
            return Ok(self.state());
        }
        match self.phase {
            Phase::Initial => {
                self.initial = Some(point);
                self.previous = Some(point);
                self.phase = Phase::Probe;
                self.request(if point.x == 0.0 {
                    0.01
                } else {
                    point.x + point.x / 100.0
                });
            }
            Phase::Probe => {
                let base = self.initial.expect("initial point precedes probe");
                self.direction = if base.y > self.params.target_value && point.y > base.y
                    || point.y < base.y && point.y < self.params.target_value
                    || point.y == base.y
                {
                    -1.0
                } else {
                    1.0
                };
                self.expand();
            }
            Phase::Expand => {
                let previous = self.previous.expect("expansion has a preceding value");
                let initial = self.initial.expect("expansion follows initial evaluation");
                // The source also switches to refinement when the observed
                // values turn away from the target before crossing it.
                let turning = previous.y != 0.0
                    && if initial.error > 0.0 {
                        point.y > previous.y
                    } else {
                        point.y < previous.y
                    };
                if point.error.is_sign_negative() != previous.error.is_sign_negative() || turning {
                    self.left = Some(previous);
                    self.right = Some(point);
                    self.midpoint();
                } else {
                    self.previous = Some(point);
                    self.expand();
                }
            }
            Phase::Midpoint => {
                let left = self.left.expect("bracket left");
                let right = self.right.expect("bracket right");
                self.middle = Some(point);
                // Scale residuals to preserve Ridders' formula without squaring
                // unbounded values or overflowing the product of endpoint errors.
                let scale = point
                    .error
                    .abs()
                    .max(left.error.abs())
                    .max(right.error.abs());
                let a = left.error / scale;
                let b = right.error / scale;
                let m = point.error / scale;
                let denominator = (m * m - a * b).sqrt();
                let sign = if left.error > right.error { 1.0 } else { -1.0 };
                let candidate = point.x + (point.x - left.x) * sign * m / denominator;
                let lower = left.x.min(right.x);
                let upper = left.x.max(right.x);
                self.phase = Phase::Refine;
                if candidate.is_finite() && candidate > lower && candidate < upper {
                    self.request(candidate);
                } else {
                    self.request(point.x);
                }
            }
            Phase::Refine => {
                let left = self.left.expect("bracket left");
                let middle = self.middle.expect("evaluated midpoint");
                if middle.error.is_sign_negative() != point.error.is_sign_negative() {
                    self.left = Some(middle);
                    self.right = Some(point);
                } else if left.error.is_sign_negative() != point.error.is_sign_negative() {
                    self.right = Some(point);
                } else {
                    self.left = Some(point);
                }
                self.midpoint();
            }
        }
        Ok(self.state())
    }
    fn request(&mut self, value: f64) {
        if !value.is_finite() {
            self.status = GoalSeekStatus::NumericLimit;
        } else {
            self.requested = value;
        }
    }
    fn expand(&mut self) {
        self.phase = Phase::Expand;
        let base = self.params.initial_value;
        let growth = 2.0_f64.powi(self.iteration as i32 - 1) - 1.0;
        self.request(if base == 0.0 {
            (0.01 + 0.1 * growth) * self.direction
        } else {
            base + (base / 100.0 + base / 10.0 * growth) * self.direction
        });
    }
    fn midpoint(&mut self) {
        let left = self.left.expect("bracket left");
        let right = self.right.expect("bracket right");
        let middle = left.x / 2.0 + right.x / 2.0;
        if middle == left.x || middle == right.x {
            self.status = GoalSeekStatus::NumericLimit;
        } else {
            self.phase = Phase::Midpoint;
            self.request(middle);
        }
    }
}

#[cfg(test)]
#[path = "goal_seek_tests.rs"]
mod tests;
