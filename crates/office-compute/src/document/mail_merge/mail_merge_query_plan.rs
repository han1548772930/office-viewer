//! Bounded file-query plan. Locale collation and JavaScript coercion are explicit
//! platform inputs; filtering and stable ordering have a single Rust authority.

use crate::ComputeError;
use serde::{Deserialize, Serialize};

/// A field in the current row or an appended constant in the typed value arrays.
#[derive(Debug, Clone, Copy, Deserialize, Serialize)]
#[serde(tag = "kind", rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub enum MailMergeOperand {
    Column { index: u32 },
    Constant { index: u32 },
}

/// Supported comparisons; arbitrary executable query text never reaches Rust.
#[derive(Debug, Clone, Copy, Deserialize, Serialize)]
#[non_exhaustive]
pub enum MailMergeComparison {
    #[serde(rename = "=")]
    Equal,
    #[serde(rename = "!=", alias = "<>")]
    Unequal,
    #[serde(rename = "<")]
    Less,
    #[serde(rename = ">")]
    Greater,
    #[serde(rename = "<=")]
    LessEqual,
    #[serde(rename = ">=")]
    GreaterEqual,
    #[serde(rename = "LIKE")]
    Like,
}

/// Postfix SQL predicate. The flat plan avoids recursive boundary deserialization.
#[derive(Debug, Clone, Deserialize, Serialize)]
#[serde(tag = "kind", rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub enum MailMergeInstruction {
    And,
    Or,
    Not,
    Null {
        left: MailMergeOperand,
        negate: bool,
    },
    Compare {
        left: MailMergeOperand,
        operator: MailMergeComparison,
        right: MailMergeOperand,
    },
    In {
        left: MailMergeOperand,
        values: Vec<MailMergeOperand>,
        negate: bool,
    },
}

/// A bound ORDER BY field. Equal rows retain their original order.
#[derive(Debug, Clone, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct MailMergeOrder {
    pub column: u32,
    pub descending: bool,
}

/// Typed input dimensions and the bounded postfix query plan.
#[derive(Debug, Clone, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
#[non_exhaustive]
pub struct MailMergeQueryParams {
    pub row_count: u32,
    pub column_count: u32,
    pub constant_count: u32,
    pub dictionary_count: u32,
    pub character_count: u32,
    pub program: Vec<MailMergeInstruction>,
    pub order: Vec<MailMergeOrder>,
}

/// Known live typed buffers, retained execution storage, and control allowance.
#[derive(Debug, Clone, Copy)]
#[non_exhaustive]
pub struct MailMergeQueryMemory {
    pub input_bytes: usize,
    pub output_bytes: usize,
    pub estimated_peak_bytes: usize,
}

impl MailMergeQueryParams {
    /// Validate dimensions and stack safety before reserving bulk memory.
    pub fn validate(&self) -> Result<(), ComputeError> {
        if self.row_count > 100_000
            || self.column_count == 0
            || self.column_count > 512
            || self.constant_count > 2_097_152
            || self.dictionary_count > 2_400_000
            || self.character_count > 8_000_000
            || self.program.len() > 4096
            || self.order.len() > 512
            || self.value_count() > 2_400_000
        {
            return Err(ComputeError::invalid(
                "Mail merge query dimensions exceed their limits",
            ));
        }
        let valid = |operand: &MailMergeOperand| match operand {
            MailMergeOperand::Column { index } => *index < self.column_count,
            MailMergeOperand::Constant { index } => *index < self.constant_count,
        };
        let mut depth = 0usize;
        for instruction in &self.program {
            match instruction {
                MailMergeInstruction::And | MailMergeInstruction::Or => {
                    if depth < 2 {
                        return Err(ComputeError::invalid("Query Boolean stack underflow"));
                    }
                    depth -= 1;
                }
                MailMergeInstruction::Not => {
                    if depth == 0 {
                        return Err(ComputeError::invalid("Query NOT stack underflow"));
                    }
                }
                MailMergeInstruction::Null { left, .. } => {
                    if !valid(left) {
                        return Err(ComputeError::invalid("Query operand is out of bounds"));
                    }
                    depth += 1;
                }
                MailMergeInstruction::Compare { left, right, .. } => {
                    if !valid(left) || !valid(right) {
                        return Err(ComputeError::invalid("Query operand is out of bounds"));
                    }
                    depth += 1;
                }
                MailMergeInstruction::In { left, values, .. } => {
                    if !valid(left)
                        || values.is_empty()
                        || values.len() > 512
                        || values.iter().any(|value| !valid(value))
                    {
                        return Err(ComputeError::invalid("Query IN operands are invalid"));
                    }
                    depth += 1;
                }
            }
        }
        if !self.program.is_empty() && depth != 1
            || self.order.iter().any(|key| key.column >= self.column_count)
        {
            return Err(ComputeError::invalid(
                "Query result stack or order key is invalid",
            ));
        }
        Ok(())
    }

    /// Includes appended constants, which participate in the same text dictionary.
    pub fn value_count(&self) -> usize {
        self.row_count as usize * self.column_count as usize + self.constant_count as usize
    }

    /// Conservative known storage estimate, excluding the browser's own GC heap.
    pub fn memory_estimate(&self) -> Result<MailMergeQueryMemory, ComputeError> {
        self.validate()?;
        let input_bytes = self.value_count() * 13
            + (self.dictionary_count as usize * 2 + 1) * 4
            + self.character_count as usize * 4;
        let output_bytes = self.row_count as usize * 4;
        let operands: usize = self
            .program
            .iter()
            .map(|instruction| match instruction {
                MailMergeInstruction::In { values, .. } => values.len(),
                _ => 0,
            })
            .sum();
        let control_bytes = self.program.len() * 256 + operands * 32 + self.order.len() * 32;
        let estimated_peak_bytes = input_bytes
            .checked_mul(2)
            .and_then(|value| value.checked_add(output_bytes * 3))
            .and_then(|value| value.checked_add(control_bytes))
            .and_then(|value| value.checked_add(8 * 1024 * 1024))
            .ok_or_else(ComputeError::memory)?;
        Ok(MailMergeQueryMemory {
            input_bytes,
            output_bytes,
            estimated_peak_bytes,
        })
    }
}
