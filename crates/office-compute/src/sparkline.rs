use crate::ComputeError;
use office_wasm_bridge::RetainedBuffer;
use serde::{Deserialize, Serialize};
use std::mem;

const MAX_SAMPLES: usize = 16_000_000;
const MAX_SERIES: usize = 4096;
const MAX_POINTS: usize = 8192;
const HIDDEN: u8 = 16;
const DATE: u8 = 32;
const GAP: u8 = 1;
const CONNECT: u8 = 2;
const GAP_BEFORE: u8 = 4;
const FIRST: u8 = 8;
const LAST: u8 = 16;
const HIGH: u8 = 32;
const LOW: u8 = 64;
const NEGATIVE: u8 = 128;

fn date_position(value: f64, minimum: f64, maximum: f64) -> f64 {
    if maximum == minimum {
        return 0.5;
    }
    let width = maximum - minimum;
    if width.is_finite() {
        return ((value - minimum) / width).clamp(0.0, 1.0);
    }
    let scale = minimum.abs().max(maximum.abs());
    ((value / scale - minimum / scale) / (maximum / scale - minimum / scale)).clamp(0.0, 1.0)
}

#[derive(Clone, Copy, Debug, Deserialize, Serialize, PartialEq)]
#[serde(rename_all = "lowercase")]
pub enum SparklineType {
    Line,
    Column,
    Winloss,
    Pie,
}
#[derive(Clone, Copy, Debug, Deserialize, Serialize)]
#[serde(rename_all = "lowercase")]
pub enum SparklineMissing {
    Gap,
    Zero,
    Connect,
}
#[derive(Clone, Debug, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct SparklineSamplesSeries {
    pub source_count: usize,
    #[serde(rename = "type")]
    pub sparkline_type: SparklineType,
    pub empty_cells: SparklineMissing,
    pub non_numeric_cells: SparklineMissing,
    pub contain_hidden_cells: bool,
    pub date_axis: bool,
    pub max_points: usize,
}
#[derive(Clone, Debug, Deserialize, Serialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct SparklineSamplesParams {
    pub series: Vec<SparklineSamplesSeries>,
}
#[derive(Clone, Debug, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SparklineSamplesSummary {
    pub sample_count: usize,
    pub numeric_count: usize,
    pub min: Option<f64>,
    pub max: Option<f64>,
    pub date_axis: bool,
    pub min_date: Option<f64>,
    pub max_date: Option<f64>,
    pub pie_total: Option<f64>,
}
#[derive(Debug, Default)]
pub struct SparklineSamplesResult {
    pub values: Vec<f64>,
    pub x: Vec<f64>,
    pub indices: Vec<u32>,
    pub flags: Vec<u8>,
    pub offsets: Vec<u32>,
    pub summaries: Vec<SparklineSamplesSummary>,
}
#[derive(Clone, Debug)]
pub struct SparklineSamplesMemory {
    pub input_bytes: usize,
    pub output_bytes: usize,
    pub estimated_peak_bytes: usize,
}
impl SparklineSamplesParams {
    pub fn memory_estimate(&self) -> Result<SparklineSamplesMemory, ComputeError> {
        if self.series.len() > MAX_SERIES {
            return Err(ComputeError::invalid("Sparkline series budget exceeded"));
        }
        let mut input = 0usize;
        let mut output = 0usize;
        for series in &self.series {
            if series.source_count > MAX_SAMPLES || !(4..=MAX_POINTS).contains(&series.max_points) {
                return Err(ComputeError::invalid(
                    "Sparkline sample or point budget is invalid",
                ));
            }
            input = input
                .checked_add(series.source_count)
                .ok_or_else(|| ComputeError::invalid("Sparkline sample length overflow"))?;
            output += series.source_count.min(series.max_points);
        }
        if input > MAX_SAMPLES {
            return Err(ComputeError::invalid("Sparkline input exceeds one task"));
        }
        let offsets = (self.series.len() + 1) * 4;
        let input_bytes = input * 17 + offsets;
        let output_bytes = output * 21 + offsets;
        Ok(SparklineSamplesMemory {
            input_bytes,
            output_bytes,
            estimated_peak_bytes: input_bytes * 2
                + output_bytes * 2
                + output * 128
                + self.series.len() * 256
                + 8 * 1024 * 1024,
        })
    }
}
#[derive(Clone, Copy)]
enum Sample {
    Number(f64),
    Gap,
    Connect,
}
#[derive(Clone, Copy)]
struct Point {
    index: usize,
    value: f64,
    x: f64,
    flags: u8,
    gaps: usize,
}
#[derive(Clone, Default)]
struct Bucket {
    first: Option<Point>,
    last: Option<Point>,
    low: Option<Point>,
    high: Option<Point>,
}
impl Bucket {
    fn push(&mut self, point: Point) {
        self.first.get_or_insert(point);
        self.last = Some(point);
        if self.low.is_none_or(|previous| point.value < previous.value) {
            self.low = Some(point);
        }
        if self
            .high
            .is_none_or(|previous| point.value > previous.value)
        {
            self.high = Some(point);
        }
    }
}
#[derive(PartialEq)]
enum Phase {
    Scan,
    Collect,
    Done,
    Failed,
    Consumed,
}

fn reserved<T>(length: usize) -> Result<Vec<T>, ComputeError> {
    let mut values = Vec::new();
    values
        .try_reserve_exact(length)
        .map_err(|_| ComputeError::memory())?;
    Ok(values)
}

/// One authority for large sample normalization and display envelopes. Author formulas and source selection are upstream.
pub struct SparklineSamples {
    values: RetainedBuffer<f64>,
    states: RetainedBuffer<u8>,
    dates: RetainedBuffer<f64>,
    offsets: RetainedBuffer<u32>,
    params: SparklineSamplesParams,
    phase: Phase,
    series_index: usize,
    cursor: usize,
    visible_index: usize,
    processed: usize,
    summary: SparklineSamplesSummary,
    first_number: Option<usize>,
    last_number: Option<usize>,
    gaps: usize,
    pie_scale: f64,
    pie_scaled_total: f64,
    pie_nonzero: usize,
    pie_ordinal: usize,
    pie_cumulative: f64,
    pie_next_bucket: usize,
    buckets: Vec<Bucket>,
    selected: Vec<Point>,
    result: SparklineSamplesResult,
}
impl SparklineSamples {
    pub fn new(
        values: impl Into<RetainedBuffer<f64>>,
        states: impl Into<RetainedBuffer<u8>>,
        dates: impl Into<RetainedBuffer<f64>>,
        offsets: impl Into<RetainedBuffer<u32>>,
        params: SparklineSamplesParams,
        memory_budget: usize,
    ) -> Result<Self, ComputeError> {
        let values = values.into();
        let states = states.into();
        let dates = dates.into();
        let offsets = offsets.into();
        let memory = params.memory_estimate()?;
        if memory.estimated_peak_bytes > memory_budget {
            return Err(ComputeError::memory());
        }
        let length: usize = params.series.iter().map(|series| series.source_count).sum();
        if values.len() != length
            || states.len() != length
            || dates.len() != length
            || offsets.len() != params.series.len() + 1
        {
            return Err(ComputeError::invalid(
                "Sparkline buffer lengths do not match series",
            ));
        }
        let mut expected = 0usize;
        for (index, &offset) in offsets.iter().enumerate() {
            if offset as usize != expected {
                return Err(ComputeError::invalid(
                    "Sparkline input segments must be contiguous",
                ));
            }
            if let Some(series) = params.series.get(index) {
                expected += series.source_count;
            }
        }
        // Reserve every output and scratch buffer fallibly before advancing any
        // series. Bounded sampling never falls back to an infallible Vec growth.
        let mut output_count = 0;
        let mut selected_count = 0;
        let mut bucket_count = 0;
        for series in &params.series {
            let count = series.source_count.min(series.max_points);
            output_count += count;
            selected_count = selected_count.max(count);
            if series.source_count > series.max_points
                && series.sparkline_type != SparklineType::Pie
            {
                bucket_count = bucket_count.max(series.max_points / 4);
            }
        }
        let mut result_offsets = reserved(params.series.len() + 1)?;
        result_offsets.push(0);
        let result = SparklineSamplesResult {
            values: reserved(output_count)?,
            x: reserved(output_count)?,
            indices: reserved(output_count)?,
            flags: reserved(output_count)?,
            offsets: result_offsets,
            summaries: reserved(params.series.len())?,
        };
        let buckets = reserved(bucket_count)?;
        let selected = reserved(selected_count)?;
        let empty = params.series.is_empty();
        let summary = SparklineSamplesSummary {
            date_axis: params.series.first().is_some_and(|series| series.date_axis),
            pie_total: Some(0.0),
            ..Default::default()
        };
        Ok(Self {
            values,
            states,
            dates,
            offsets,
            params,
            phase: if empty { Phase::Done } else { Phase::Scan },
            series_index: 0,
            cursor: 0,
            visible_index: 0,
            processed: 0,
            summary,
            first_number: None,
            last_number: None,
            gaps: 0,
            pie_scale: 0.0,
            pie_scaled_total: 0.0,
            pie_nonzero: 0,
            pie_ordinal: 0,
            pie_cumulative: 0.0,
            pie_next_bucket: 0,
            buckets,
            selected,
            result,
        })
    }
    fn sample(&self, index: usize) -> Result<Option<Sample>, ComputeError> {
        let series = &self.params.series[self.series_index];
        let state = self.states[index];
        if state & !51 != 0
            || state & 3 == 1 && !self.values[index].is_finite()
            || state & DATE != 0 && !self.dates[index].is_finite()
        {
            return Err(ComputeError::invalid(
                "Sparkline scalar, date or state is invalid",
            ));
        }
        if !series.contain_hidden_cells && state & HIDDEN != 0
            || series.date_axis && state & DATE == 0
        {
            return Ok(None);
        }
        let mode = if state & 3 == 0 {
            series.empty_cells
        } else {
            series.non_numeric_cells
        };
        let value = if state & 3 == 1 {
            // ONLYOFFICE xyf (cell/sdk-all.js:4986-4988) assigns highest/lowest
            // colors from the source values even for stacked win/loss bars.
            // Keep magnitudes through summaries and reduction; only rendering
            // turns the bar height into a sign.
            Sample::Number(self.values[index])
        } else {
            match mode {
                SparklineMissing::Gap => Sample::Gap,
                SparklineMissing::Zero => Sample::Number(0.0),
                SparklineMissing::Connect => Sample::Connect,
            }
        };
        Ok(Some(value))
    }
    fn scan(&mut self, index: usize, sample: Sample) {
        self.summary.sample_count += 1;
        if self.summary.date_axis {
            let date = self.dates[index];
            self.summary.min_date = Some(
                self.summary
                    .min_date
                    .map_or(date, |previous| previous.min(date)),
            );
            self.summary.max_date = Some(
                self.summary
                    .max_date
                    .map_or(date, |previous| previous.max(date)),
            );
        }
        if let Sample::Number(value) = sample {
            let local = index - self.offsets[self.series_index] as usize;
            self.first_number.get_or_insert(local);
            self.last_number = Some(local);
            self.summary.numeric_count += 1;
            self.summary.min = Some(
                self.summary
                    .min
                    .map_or(value, |previous| previous.min(value)),
            );
            self.summary.max = Some(
                self.summary
                    .max
                    .map_or(value, |previous| previous.max(value)),
            );
            let absolute = value.abs();
            if absolute > 0.0 {
                self.pie_nonzero += 1;
                if absolute > self.pie_scale {
                    self.pie_scaled_total =
                        self.pie_scaled_total * (self.pie_scale / absolute) + 1.0;
                    self.pie_scale = absolute;
                } else {
                    self.pie_scaled_total += absolute / self.pie_scale;
                }
            }
        }
    }
    fn x(&self, index: usize) -> f64 {
        if self.summary.date_axis {
            let minimum = self.summary.min_date.unwrap_or(0.0);
            let maximum = self.summary.max_date.unwrap_or(minimum);
            date_position(self.dates[index], minimum, maximum)
        } else if self.summary.sample_count <= 1 {
            0.5
        } else {
            self.visible_index as f64 / (self.summary.sample_count - 1) as f64
        }
    }
    fn marker_flags(&self, index: usize, value: f64) -> u8 {
        let mut flags = 0u8;
        if Some(index) == self.first_number {
            flags |= FIRST;
        }
        if Some(index) == self.last_number {
            flags |= LAST;
        }
        if Some(value) == self.summary.max {
            flags |= HIGH;
        }
        if Some(value) == self.summary.min {
            flags |= LOW;
        }
        if value < 0.0 {
            flags |= NEGATIVE;
        }
        flags
    }
    fn collect(&mut self, index: usize, sample: Sample) {
        let series = &self.params.series[self.series_index];
        let local = index - self.offsets[self.series_index] as usize;
        let x = self.x(index);
        let reduced = self.summary.sample_count > series.max_points;
        let pie = series.sparkline_type == SparklineType::Pie;
        let (value, flags) = match sample {
            Sample::Gap => {
                self.gaps += 1;
                (0.0, GAP)
            }
            Sample::Connect => (0.0, CONNECT),
            Sample::Number(value) => (
                value,
                if pie {
                    (self.pie_ordinal % 8) as u8 * 4
                } else {
                    self.marker_flags(local, value)
                },
            ),
        };
        if pie && reduced && self.pie_nonzero > series.max_points {
            if let Sample::Number(value) = sample {
                if value != 0.0 {
                    let end = self.pie_cumulative
                        + (value.abs() / self.pie_scale) / self.pie_scaled_total;
                    while self.pie_next_bucket < series.max_points
                        && (self.pie_next_bucket as f64 + 0.5) / (series.max_points as f64) <= end
                    {
                        self.selected.push(Point {
                            index: local,
                            value: 1.0 / series.max_points as f64,
                            x: (self.pie_next_bucket as f64 + 0.5) / series.max_points as f64,
                            flags,
                            gaps: 0,
                        });
                        self.pie_next_bucket += 1;
                    }
                    self.pie_cumulative = end;
                }
            }
        } else if !reduced || pie {
            // Pie gaps/zero do not consume display sectors; complete nonzero sectors remain exact.
            if !pie || matches!(sample, Sample::Number(value) if value != 0.0) {
                self.selected.push(Point {
                    index: local,
                    value,
                    x,
                    flags,
                    gaps: self.gaps,
                });
            }
        } else if matches!(sample, Sample::Number(_)) {
            let bucket =
                ((x * self.buckets.len() as f64).floor() as usize).min(self.buckets.len() - 1);
            self.buckets[bucket].push(Point {
                index: local,
                value,
                x,
                flags,
                gaps: self.gaps,
            });
        }
        if pie && matches!(sample, Sample::Number(value) if value != 0.0) {
            self.pie_ordinal += 1;
        }
        self.visible_index += 1;
    }
    fn begin_collect(&mut self) {
        let series = &self.params.series[self.series_index];
        self.summary.pie_total = {
            let value = self.pie_scale * self.pie_scaled_total;
            value.is_finite().then_some(value)
        };
        self.cursor = self.offsets[self.series_index] as usize;
        self.visible_index = 0;
        self.gaps = 0;
        if self.summary.sample_count > series.max_points
            && series.sparkline_type != SparklineType::Pie
        {
            self.buckets
                .resize_with((series.max_points / 4).max(1), Bucket::default);
        }
        self.phase = Phase::Collect;
    }
    fn finish_series(&mut self) {
        let pie = self.params.series[self.series_index].sparkline_type == SparklineType::Pie;
        if !self.buckets.is_empty() {
            for bucket in self.buckets.drain(..) {
                for point in [bucket.first, bucket.last, bucket.low, bucket.high]
                    .into_iter()
                    .flatten()
                {
                    self.selected.push(point);
                }
            }
            self.selected.sort_unstable_by_key(|point| point.index);
            self.selected.dedup_by_key(|point| point.index);
        }
        let mut previous_gaps = 0usize;
        for point in self.selected.drain(..) {
            let flags = if !pie && point.flags & 3 == 0 && point.gaps > previous_gaps {
                point.flags | GAP_BEFORE
            } else {
                point.flags
            };
            previous_gaps = point.gaps;
            self.result.values.push(point.value);
            self.result.x.push(point.x);
            self.result.indices.push(point.index as u32);
            self.result.flags.push(flags);
        }
        self.result.offsets.push(self.result.values.len() as u32);
        self.result.summaries.push(self.summary.clone());
        self.series_index += 1;
        if self.series_index == self.params.series.len() {
            self.phase = Phase::Done;
            return;
        }
        self.summary = SparklineSamplesSummary {
            date_axis: self.params.series[self.series_index].date_axis,
            pie_total: Some(0.0),
            ..Default::default()
        };
        self.first_number = None;
        self.last_number = None;
        self.pie_scale = 0.0;
        self.pie_scaled_total = 0.0;
        self.pie_nonzero = 0;
        self.pie_ordinal = 0;
        self.pie_cumulative = 0.0;
        self.pie_next_bucket = 0;
        self.cursor = self.offsets[self.series_index] as usize;
        self.phase = Phase::Scan;
    }
    pub fn step(&mut self, budget: u32) -> Result<bool, ComputeError> {
        if matches!(self.phase, Phase::Failed | Phase::Consumed) {
            return Err(ComputeError::new(
                "COMPUTE_RESULT_CONSUMED",
                "Sparkline owner was consumed or failed",
            ));
        }
        if budget == 0 {
            return Err(ComputeError::invalid(
                "Sparkline step budget must be positive",
            ));
        }
        let mut remaining = budget as usize;
        while self.phase != Phase::Done && remaining > 0 {
            let end = self.offsets[self.series_index + 1] as usize;
            if self.cursor == end {
                if self.phase == Phase::Scan {
                    self.begin_collect();
                } else {
                    self.finish_series();
                }
                remaining -= 1;
                continue;
            }
            let index = self.cursor;
            let sample = match self.sample(index) {
                Ok(sample) => sample,
                Err(error) => {
                    self.phase = Phase::Failed;
                    return Err(error);
                }
            };
            if let Some(sample) = sample {
                if self.phase == Phase::Scan {
                    self.scan(index, sample);
                } else {
                    self.collect(index, sample);
                }
            }
            self.cursor += 1;
            self.processed += 1;
            remaining -= 1;
        }
        Ok(self.phase == Phase::Done)
    }
    pub fn progress(&self) -> f64 {
        if self.phase == Phase::Done {
            1.0
        } else {
            self.processed as f64 / ((self.values.len() * 2).max(1)) as f64
        }
    }
    pub fn take_result(&mut self) -> Result<SparklineSamplesResult, ComputeError> {
        if matches!(self.phase, Phase::Failed | Phase::Consumed) {
            return Err(ComputeError::new(
                "COMPUTE_RESULT_CONSUMED",
                "Sparkline owner was consumed or failed",
            ));
        }
        if self.phase != Phase::Done {
            return Err(ComputeError::new(
                "COMPUTE_NOT_READY",
                "Sparkline sampling is not complete",
            ));
        }
        self.phase = Phase::Consumed;
        Ok(mem::take(&mut self.result))
    }
}

#[cfg(test)]
#[path = "sparkline_tests.rs"]
mod tests;
