//! Incremental SQL three-valued filtering, scalar LIKE, and stable recipient sorting.
//! These algorithms operate on file rows only, without a database or network API.

use crate::ComputeError;
use crate::mail_merge_query_plan::{
    MailMergeComparison, MailMergeInstruction, MailMergeOperand, MailMergeQueryParams,
};
use office_wasm_bridge::RetainedBuffer;
use std::cmp::Ordering;

const MAX_OPERATIONS: u32 = 20_000_000;

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Truth {
    False,
    True,
    Unknown,
}
impl Truth {
    fn from_bool(value: bool) -> Self {
        if value { Self::True } else { Self::False }
    }
    fn negate(self) -> Self {
        match self {
            Self::False => Self::True,
            Self::True => Self::False,
            Self::Unknown => Self::Unknown,
        }
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Phase {
    Offsets,
    Characters,
    Values,
    Filter,
    Sort,
    Ready,
    Consumed,
    Failed,
}

#[derive(Debug)]
struct LikeState {
    text: usize,
    end: usize,
    mask: usize,
    mask_end: usize,
    star: Option<usize>,
    retry: usize,
}

#[derive(Debug)]
enum Pending {
    Like(LikeState),
    In { entry: usize, truth: Truth },
}

/// A retained query owns its inputs until finish, failure, or owner disposal.
/// Every dictionary unit, predicate, IN candidate, LIKE retry and sort key is
/// bounded by both the caller's step budget and a fixed total operation limit.
pub struct MailMergeQuery {
    numbers: RetainedBuffer<f64>,
    states: RetainedBuffer<u8>,
    text_ids: RetainedBuffer<u32>,
    offsets: RetainedBuffer<u32>,
    characters: RetainedBuffer<u32>,
    ranks: RetainedBuffer<u32>,
    params: MailMergeQueryParams,
    phase: Phase,
    validated: usize,
    operations: u32,
    row: u32,
    instruction: usize,
    stack: Vec<Truth>,
    pending: Option<Pending>,
    indices: Vec<u32>,
    scratch: Vec<u32>,
    width: usize,
    from: usize,
    first: usize,
    second: usize,
    middle: usize,
    end: usize,
    out: usize,
    sort_key: usize,
    sort_writes: usize,
}

impl MailMergeQuery {
    /// State codes: 0 null, 1 number, 2 nonnumeric string, 3 numeric string,
    /// 4 boolean. Numbers carry the platform's finite Number(value) result;
    /// text ranks use Intl.Collator en-US/accent, and LIKE uses folded codepoints.
    #[allow(clippy::too_many_arguments)]
    pub fn new(
        numbers: impl Into<RetainedBuffer<f64>>,
        states: impl Into<RetainedBuffer<u8>>,
        text_ids: impl Into<RetainedBuffer<u32>>,
        offsets: impl Into<RetainedBuffer<u32>>,
        characters: impl Into<RetainedBuffer<u32>>,
        ranks: impl Into<RetainedBuffer<u32>>,
        params: MailMergeQueryParams,
        maximum: usize,
    ) -> Result<Self, ComputeError> {
        let memory = params.memory_estimate()?;
        if memory.estimated_peak_bytes > maximum {
            return Err(ComputeError::memory());
        }
        let numbers = numbers.into();
        let states = states.into();
        let text_ids = text_ids.into();
        let offsets = offsets.into();
        let characters = characters.into();
        let ranks = ranks.into();
        if numbers.len() != params.value_count()
            || states.len() != numbers.len()
            || text_ids.len() != numbers.len()
            || offsets.len() != params.dictionary_count as usize + 1
            || characters.len() != params.character_count as usize
            || ranks.len() != params.dictionary_count as usize
            || offsets[0] != 0
            || offsets[offsets.len() - 1] != params.character_count
        {
            return Err(ComputeError::invalid(
                "Mail merge typed input dimensions are inconsistent",
            ));
        }
        let mut indices = Vec::new();
        let mut scratch = Vec::new();
        let mut stack = Vec::new();
        indices
            .try_reserve_exact(params.row_count as usize)
            .map_err(|_| ComputeError::memory())?;
        scratch
            .try_reserve_exact(params.row_count as usize)
            .map_err(|_| ComputeError::memory())?;
        stack
            .try_reserve_exact(params.program.len())
            .map_err(|_| ComputeError::memory())?;
        Ok(Self {
            numbers,
            states,
            text_ids,
            offsets,
            characters,
            ranks,
            params,
            phase: Phase::Offsets,
            validated: 0,
            operations: 0,
            row: 0,
            instruction: 0,
            stack,
            pending: None,
            indices,
            scratch,
            width: 1,
            from: 0,
            first: 0,
            second: 0,
            middle: 0,
            end: 0,
            out: 0,
            sort_key: 0,
            sort_writes: 0,
        })
    }

    /// Runs at most `budget` primitive operations. No partial result escapes.
    pub fn step(&mut self, budget: u32) -> Result<bool, ComputeError> {
        if matches!(self.phase, Phase::Consumed | Phase::Failed) {
            return Err(ComputeError::new(
                "COMPUTE_RESULT_CONSUMED",
                "Query was consumed or failed",
            ));
        }
        if budget == 0 {
            return Err(ComputeError::invalid("Query step budget must be positive"));
        }
        for _ in 0..budget {
            if self.phase == Phase::Ready {
                return Ok(true);
            }
            self.operations += 1;
            let result = if self.operations > MAX_OPERATIONS {
                Err(ComputeError::new(
                    "COMPUTE_QUERY_LIMIT",
                    "Mail merge query exceeded its operation budget",
                ))
            } else {
                self.advance()
            };
            if let Err(error) = result {
                self.phase = Phase::Failed;
                return Err(error);
            }
        }
        Ok(self.phase == Phase::Ready)
    }

    fn advance(&mut self) -> Result<(), ComputeError> {
        match self.phase {
            Phase::Offsets => {
                let at = self.validated;
                if self.offsets[at] > self.params.character_count
                    || at > 0 && self.offsets[at] < self.offsets[at - 1]
                    || at < self.ranks.len() && self.ranks[at] >= self.params.dictionary_count
                {
                    return Err(ComputeError::invalid(
                        "Query dictionary offsets or collation ranks are invalid",
                    ));
                }
                self.validated += 1;
                if self.validated == self.offsets.len() {
                    self.validated = 0;
                    self.phase = Phase::Characters;
                }
            }
            Phase::Characters => {
                if self.validated == self.characters.len() {
                    self.validated = 0;
                    self.phase = Phase::Values;
                } else {
                    // JavaScript's scalar iterator preserves lone surrogates; do not
                    // normalize them through UTF-8 or Rust char replacement.
                    if self.characters[self.validated] > 0x10ffff {
                        return Err(ComputeError::invalid(
                            "Query dictionary codepoint is invalid",
                        ));
                    }
                    self.validated += 1;
                }
            }
            Phase::Values => {
                if self.validated == self.numbers.len() {
                    self.phase = Phase::Filter;
                } else {
                    let at = self.validated;
                    let state = self.states[at];
                    let number = self.numbers[at];
                    if state > 4
                        || !number.is_finite()
                        || state != 0 && self.text_ids[at] >= self.params.dictionary_count
                        || matches!(state, 0 | 2) && number != 0.0
                        || state == 4 && number != 0.0 && number != 1.0
                    {
                        return Err(ComputeError::invalid(
                            "Query scalar state or dictionary identity is invalid",
                        ));
                    }
                    self.validated += 1;
                }
            }
            Phase::Filter => self.filter_step()?,
            Phase::Sort => self.sort_step(),
            Phase::Ready | Phase::Consumed | Phase::Failed => {}
        }
        Ok(())
    }

    fn operand(&self, operand: &MailMergeOperand) -> usize {
        match operand {
            MailMergeOperand::Column { index } => {
                self.row as usize * self.params.column_count as usize + *index as usize
            }
            MailMergeOperand::Constant { index } => {
                self.params.row_count as usize * self.params.column_count as usize + *index as usize
            }
        }
    }

    fn compare(&self, left: usize, right: usize) -> Ordering {
        let a = self.states[left];
        let b = self.states[right];
        if a == 0 || b == 0 {
            return (a != 0).cmp(&(b != 0));
        }
        let both_strings = matches!(a, 2 | 3) && matches!(b, 2 | 3);
        if !both_strings && a != 2 && b != 2 {
            // All values were validated finite. Ordinary comparison equates -0/+0.
            if self.numbers[left] < self.numbers[right] {
                Ordering::Less
            } else if self.numbers[left] > self.numbers[right] {
                Ordering::Greater
            } else {
                Ordering::Equal
            }
        } else {
            self.ranks[self.text_ids[left] as usize].cmp(&self.ranks[self.text_ids[right] as usize])
        }
    }

    fn complete_predicate(&mut self, truth: Truth) {
        self.stack.push(truth);
        self.instruction += 1;
    }

    fn filter_step(&mut self) -> Result<(), ComputeError> {
        if self.row == self.params.row_count {
            if self.params.order.is_empty() || self.indices.len() < 2 {
                self.phase = Phase::Ready;
            } else {
                self.phase = Phase::Sort;
                self.start_run();
            }
            return Ok(());
        }
        if let Some(pending) = self.pending.take() {
            match pending {
                Pending::Like(mut state) => {
                    if state.text == state.end {
                        if state.mask < state.mask_end && self.characters[state.mask] == b'%' as u32
                        {
                            state.mask += 1;
                            self.pending = Some(Pending::Like(state));
                        } else {
                            self.complete_predicate(Truth::from_bool(state.mask == state.mask_end));
                        }
                    } else if state.mask < state.mask_end
                        && self.characters[state.mask] == b'%' as u32
                    {
                        state.star = Some(state.mask);
                        state.mask += 1;
                        state.retry = state.text;
                        self.pending = Some(Pending::Like(state));
                    } else if state.mask < state.mask_end
                        && (self.characters[state.mask] == b'_' as u32
                            || self.characters[state.mask] == self.characters[state.text])
                    {
                        state.mask += 1;
                        state.text += 1;
                        self.pending = Some(Pending::Like(state));
                    } else if let Some(star) = state.star {
                        state.mask = star + 1;
                        state.retry += 1;
                        state.text = state.retry;
                        self.pending = Some(Pending::Like(state));
                    } else {
                        self.complete_predicate(Truth::False);
                    }
                }
                Pending::In { entry, mut truth } => {
                    let MailMergeInstruction::In {
                        left,
                        values,
                        negate,
                    } = &self.params.program[self.instruction]
                    else {
                        return Err(ComputeError::invalid(
                            "Query IN continuation is inconsistent",
                        ));
                    };
                    let left = self.operand(left);
                    let right = self.operand(&values[entry]);
                    let negate = *negate;
                    if self.states[right] == 0 {
                        truth = Truth::Unknown;
                    } else if self.compare(left, right) == Ordering::Equal {
                        truth = Truth::True;
                    }
                    if truth == Truth::True || entry + 1 == values.len() {
                        self.complete_predicate(if negate { truth.negate() } else { truth });
                    } else {
                        self.pending = Some(Pending::In {
                            entry: entry + 1,
                            truth,
                        });
                    }
                }
            }
            return Ok(());
        }
        if self.instruction == self.params.program.len() {
            if self.params.program.is_empty() || self.stack.last() == Some(&Truth::True) {
                self.indices.push(self.row);
                self.scratch.push(0);
            }
            self.row += 1;
            self.instruction = 0;
            self.stack.clear();
            return Ok(());
        }
        match &self.params.program[self.instruction] {
            MailMergeInstruction::And | MailMergeInstruction::Or => {
                let right = self
                    .stack
                    .pop()
                    .ok_or_else(|| ComputeError::invalid("Query stack underflow"))?;
                let left = self
                    .stack
                    .pop()
                    .ok_or_else(|| ComputeError::invalid("Query stack underflow"))?;
                let truth = if matches!(
                    self.params.program[self.instruction],
                    MailMergeInstruction::And
                ) {
                    if left == Truth::False || right == Truth::False {
                        Truth::False
                    } else if left == Truth::Unknown || right == Truth::Unknown {
                        Truth::Unknown
                    } else {
                        Truth::True
                    }
                } else if left == Truth::True || right == Truth::True {
                    Truth::True
                } else if left == Truth::Unknown || right == Truth::Unknown {
                    Truth::Unknown
                } else {
                    Truth::False
                };
                self.complete_predicate(truth);
            }
            MailMergeInstruction::Not => {
                let truth = self
                    .stack
                    .pop()
                    .ok_or_else(|| ComputeError::invalid("Query stack underflow"))?;
                self.complete_predicate(truth.negate());
            }
            MailMergeInstruction::Null { left, negate } => {
                let truth = Truth::from_bool((self.states[self.operand(left)] == 0) != *negate);
                self.complete_predicate(truth);
            }
            MailMergeInstruction::In { left, .. } => {
                if self.states[self.operand(left)] == 0 {
                    self.complete_predicate(Truth::Unknown);
                } else {
                    self.pending = Some(Pending::In {
                        entry: 0,
                        truth: Truth::False,
                    });
                }
            }
            MailMergeInstruction::Compare {
                left,
                operator,
                right,
            } => {
                let left = self.operand(left);
                let right = self.operand(right);
                if self.states[left] == 0 || self.states[right] == 0 {
                    self.complete_predicate(Truth::Unknown);
                    return Ok(());
                }
                if matches!(operator, MailMergeComparison::Like) {
                    let a = self.text_ids[left] as usize;
                    let b = self.text_ids[right] as usize;
                    self.pending = Some(Pending::Like(LikeState {
                        text: self.offsets[a] as usize,
                        end: self.offsets[a + 1] as usize,
                        mask: self.offsets[b] as usize,
                        mask_end: self.offsets[b + 1] as usize,
                        star: None,
                        retry: self.offsets[a] as usize,
                    }));
                } else {
                    let order = self.compare(left, right);
                    let truth = match operator {
                        MailMergeComparison::Equal => order == Ordering::Equal,
                        MailMergeComparison::Unequal => order != Ordering::Equal,
                        MailMergeComparison::Less => order == Ordering::Less,
                        MailMergeComparison::Greater => order == Ordering::Greater,
                        MailMergeComparison::LessEqual => order != Ordering::Greater,
                        MailMergeComparison::GreaterEqual => order != Ordering::Less,
                        MailMergeComparison::Like => false,
                    };
                    self.complete_predicate(Truth::from_bool(truth));
                }
            }
        }
        Ok(())
    }

    fn start_run(&mut self) {
        self.middle = (self.from + self.width).min(self.indices.len());
        self.end = (self.from + self.width * 2).min(self.indices.len());
        self.first = self.from;
        self.second = self.middle;
        self.out = self.from;
        self.sort_key = 0;
    }

    fn sort_step(&mut self) {
        if self.out == self.end {
            self.from = self.end;
            if self.from == self.indices.len() {
                std::mem::swap(&mut self.indices, &mut self.scratch);
                self.width *= 2;
                self.from = 0;
                if self.width >= self.indices.len() {
                    self.phase = Phase::Ready;
                    return;
                }
            }
            self.start_run();
            return;
        }
        let take_left = if self.second >= self.end {
            true
        } else if self.first >= self.middle {
            false
        } else {
            let key = &self.params.order[self.sort_key];
            let left = self.indices[self.first] as usize * self.params.column_count as usize
                + key.column as usize;
            let right = self.indices[self.second] as usize * self.params.column_count as usize
                + key.column as usize;
            let mut order = self.compare(left, right);
            if key.descending {
                order = order.reverse();
            }
            if order == Ordering::Equal && self.sort_key + 1 < self.params.order.len() {
                self.sort_key += 1;
                return;
            }
            order != Ordering::Greater
        };
        self.scratch[self.out] = if take_left {
            let row = self.indices[self.first];
            self.first += 1;
            row
        } else {
            let row = self.indices[self.second];
            self.second += 1;
            row
        };
        self.out += 1;
        self.sort_key = 0;
        self.sort_writes += 1;
    }

    /// Actual classified rows and emitted merge entries; validation starts at zero.
    pub fn progress(&self) -> f64 {
        if matches!(self.phase, Phase::Ready | Phase::Consumed) {
            return 1.0;
        }
        if self.phase == Phase::Sort {
            let passes = usize::BITS - (self.indices.len() - 1).leading_zeros();
            return 0.5
                + 0.5 * self.sort_writes as f64 / (self.indices.len() * passes as usize) as f64;
        }
        if self.params.row_count == 0 {
            return 0.0;
        }
        let fraction = self.row as f64 / self.params.row_count as f64;
        if self.params.order.is_empty() {
            fraction
        } else {
            fraction * 0.5
        }
    }

    /// Consumes completed indices once. Unfinished/failed owners expose no rows.
    pub fn take_result(&mut self) -> Result<Vec<u32>, ComputeError> {
        if matches!(self.phase, Phase::Consumed | Phase::Failed) {
            return Err(ComputeError::new(
                "COMPUTE_RESULT_CONSUMED",
                "Query was consumed or failed",
            ));
        }
        if self.phase != Phase::Ready {
            return Err(ComputeError::new(
                "COMPUTE_NOT_READY",
                "Query is unfinished",
            ));
        }
        self.phase = Phase::Consumed;
        Ok(std::mem::take(&mut self.indices))
    }
}

#[cfg(test)]
#[path = "mail_merge_query_tests.rs"]
mod tests;
