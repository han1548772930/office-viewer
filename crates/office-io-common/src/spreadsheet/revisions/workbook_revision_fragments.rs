//! Surviving cells in a cut retain their offsets in the original rectangle.
//! Project each axis independently so a split on both axes never needs a
//! Cartesian product of rectangles or an allocation per cell.

use super::axis::RevisionAxisChange;
use super::RevisionRange;

#[derive(Clone, Copy)]
pub(super) struct Span {
    offset: u32,
    start: u32,
    end: u32,
}

fn project_axis(
    rows: bool,
    start: u32,
    end: u32,
    later: &[RevisionAxisChange],
    budget: &mut usize,
) -> Option<Vec<Span>> {
    let limit = if rows { 1_048_576 } else { 16_384 };
    let mut spans = vec![Span { offset: 0, start, end }];
    let mut next = Vec::new();
    for change in later.iter().rev().filter(|item| item.action.is_row() == rows) {
        *budget = budget.checked_sub(spans.len())?;
        let count = change.end - change.start + 1;
        let right = if change.action.is_insert() { change.start } else { change.end + 1 };
        for span in spans.drain(..) {
            if span.start < change.start {
                next.push(Span { end: span.end.min(change.start - 1), ..span });
            }
            if span.end < right {
                continue;
            }
            let first = span.start.max(right);
            let offset = span.offset + (first - span.start);
            let (start, end) = if change.action.is_insert() {
                (first + count, span.end + count)
            } else {
                (first - count, span.end - count)
            };
            if start < limit {
                next.push(Span { offset, start, end: end.min(limit - 1) });
            }
        }
        std::mem::swap(&mut spans, &mut next);
    }
    Some(spans)
}

fn offset(spans: &[Span], value: u32) -> Option<u32> {
    let span = spans.get(spans.partition_point(|span| span.end < value))?;
    Some(span.offset + value.checked_sub(span.start)?)
}

fn position(spans: &[Span], offset: u32) -> Option<u32> {
    let index = spans.partition_point(|span| span.offset <= offset);
    let span = spans.get(index.checked_sub(1)?)?;
    let value = span.start + (offset - span.offset);
    (value <= span.end).then_some(value)
}

fn overlaps(spans: &[Span], start: u32, end: u32) -> bool {
    spans.get(spans.partition_point(|span| span.end < start))
        .is_some_and(|span| span.start <= end)
}

#[derive(Clone)]
pub(super) enum Footprint {
    Whole(RevisionRange),
    Split { rows: Vec<Span>, columns: Vec<Span> },
}

impl Footprint {
    pub(super) fn project(
        range: RevisionRange,
        later: &[RevisionAxisChange],
        budget: &mut usize,
    ) -> Option<Self> {
        if let Some(rectangle) = range.project(later) {
            return Some(Self::Whole(rectangle));
        }
        *budget = budget.checked_sub(later.len().checked_mul(2)?)?;
        let rows = project_axis(true, range.start_row, range.end_row, later, budget)?;
        let columns = project_axis(false, range.start_col, range.end_col, later, budget)?;
        Some(Self::Split { rows, columns })
    }

    pub(super) fn intersects(&self, range: &RevisionRange) -> bool {
        match self {
            Self::Whole(rectangle) => rectangle.intersects(range),
            Self::Split { rows, columns } => {
                overlaps(rows, range.start_row, range.end_row)
                    && overlaps(columns, range.start_col, range.end_col)
            }
        }
    }

    pub(super) fn offsets(&self, row: u32, column: u32) -> Option<(u32, u32)> {
        match self {
            Self::Whole(rectangle) => rectangle.covers(row, column).then(|| {
                (row - rectangle.start_row, column - rectangle.start_col)
            }),
            Self::Split { rows, columns } => Some((offset(rows, row)?, offset(columns, column)?)),
        }
    }

    pub(super) fn locate(&self, row: u32, column: u32) -> Option<(u32, u32)> {
        match self {
            Self::Whole(rectangle) => {
                let row = rectangle.start_row + row;
                let column = rectangle.start_col + column;
                rectangle.covers(row, column).then_some((row, column))
            }
            Self::Split { rows, columns } => Some((position(rows, row)?, position(columns, column)?)),
        }
    }
}
