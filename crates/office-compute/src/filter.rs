use crate::error;
use crate::error::ComputeError;
use office_wasm_bridge::{RetainedBuffer, WorkerBufferAllocator};

const MATCH_WORD_BITS: usize = u64::BITS as usize;

/// Predicates: eq, ne, lt, le, gt, ge, between, notBetween, isEmpty,
/// isNotEmpty, isError. Operands are finite for numeric predicates.
pub struct NumericFilter {
    values: RetainedBuffer<f64>,
    states: RetainedBuffer<u8>,
    rows: usize,
    operators: Vec<u8>,
    lower: Vec<f64>,
    upper: Vec<f64>,
    all: bool,
    position: usize,
    match_words: Vec<u64, WorkerBufferAllocator>,
    match_count: usize,
}

impl NumericFilter {
    pub fn new(
        values: impl Into<RetainedBuffer<f64>>,
        states: impl Into<RetainedBuffer<u8>>,
        rows: usize,
        operators: Vec<u8>,
        lower: Vec<f64>,
        upper: Vec<f64>,
        all: bool,
    ) -> Result<Self, ComputeError> {
        let values = values.into();
        let states = states.into();
        error::validate_table(&values, &states, rows, operators.len())?;
        if lower.len() != operators.len() || upper.len() != operators.len() {
            return Err(ComputeError::invalid(
                "Each predicate needs lower and upper operand slots",
            ));
        }
        for (key, &operator) in operators.iter().enumerate() {
            if operator > 10 {
                return Err(ComputeError::invalid("Unknown filter operator"));
            }
            if operator < 8 && !lower[key].is_finite() {
                return Err(ComputeError::invalid("Numeric operands must be finite"));
            }
            if (operator == 6 || operator == 7)
                && (!upper[key].is_finite() || upper[key] < lower[key])
            {
                return Err(ComputeError::invalid(
                    "Between upper bound must be finite and at least its lower bound",
                ));
            }
        }
        let word_count = rows.div_ceil(MATCH_WORD_BITS);
        let mut match_words =
            Vec::new_in(WorkerBufferAllocator::new(word_count * size_of::<u64>()));
        match_words
            .try_reserve_exact(word_count)
            .map_err(|_| ComputeError::memory())?;
        match_words.resize(word_count, 0);
        Ok(Self {
            values,
            states,
            rows,
            operators,
            lower,
            upper,
            all,
            position: 0,
            match_words,
            match_count: 0,
        })
    }

    fn matches(&self, row: usize, key: usize) -> bool {
        let index = key * self.rows + row;
        let state = self.states[index];
        let value = self.values[index];
        match self.operators[key] {
            8 => state == 0,
            9 => state != 0,
            10 => state == 3,
            operator if state == 1 && value.is_finite() => match operator {
                0 => value == self.lower[key],
                1 => value != self.lower[key],
                2 => value < self.lower[key],
                3 => value <= self.lower[key],
                4 => value > self.lower[key],
                5 => value >= self.lower[key],
                6 => value >= self.lower[key] && value <= self.upper[key],
                7 => value < self.lower[key] || value > self.upper[key],
                _ => false,
            },
            _ => false,
        }
    }

    pub fn progress(&self) -> f64 {
        if self.rows == 0 {
            1.0
        } else {
            self.position as f64 / self.rows as f64
        }
    }
    pub fn step(&mut self, row_budget: u32) -> bool {
        let end = self
            .position
            .saturating_add(row_budget.clamp(1, 1_000_000) as usize)
            .min(self.rows);
        let mut start = self.position;
        while start < end {
            let word_index = start / MATCH_WORD_BITS;
            let word_end = ((word_index + 1) * MATCH_WORD_BITS).min(end);
            let mut word = 0_u64;
            for row in start..word_end {
                let matches = if self.all {
                    (0..self.operators.len()).all(|key| self.matches(row, key))
                } else {
                    (0..self.operators.len()).any(|key| self.matches(row, key))
                };
                word |= u64::from(matches) << (row % MATCH_WORD_BITS);
            }
            self.match_words[word_index] |= word;
            self.match_count += word.count_ones() as usize;
            start = word_end;
        }
        self.position = end;
        self.position == self.rows
    }

    pub fn take_result(&mut self) -> Result<Vec<u32>, ComputeError> {
        if self.position != self.rows {
            return Err(ComputeError::new(
                "COMPUTE_NOT_READY",
                "Filter has not finished",
            ));
        }
        // A completed filter only needs the packed matches. Release both
        // column buffers before allocating the exact output length.
        self.values = RetainedBuffer::default();
        self.states = RetainedBuffer::default();
        let mut matches = Vec::new();
        matches
            .try_reserve_exact(self.match_count)
            .map_err(|_| ComputeError::memory())?;
        for (index, &word) in self.match_words.iter().enumerate() {
            let word_start = (index * MATCH_WORD_BITS) as u32;
            if word == u64::MAX {
                matches.extend(word_start..word_start + MATCH_WORD_BITS as u32);
                continue;
            }
            let mut remaining = word;
            while remaining != 0 {
                matches.push(word_start + remaining.trailing_zeros());
                remaining &= remaining - 1;
            }
        }
        self.match_words = Vec::new_in(WorkerBufferAllocator::new(0));
        self.match_count = 0;
        Ok(matches)
    }
}
