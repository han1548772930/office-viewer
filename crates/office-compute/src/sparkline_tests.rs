use super::*;

// Draft contracts. Execute during unified validation with the other compute kernels.
fn series(source_count: usize, sparkline_type: SparklineType) -> SparklineSamplesSeries {
    SparklineSamplesSeries {
        source_count,
        sparkline_type,
        empty_cells: SparklineMissing::Gap,
        non_numeric_cells: SparklineMissing::Connect,
        contain_hidden_cells: false,
        date_axis: false,
        max_points: 64,
    }
}

fn task(
    values: &[f64],
    states: &[u8],
    dates: &[f64],
    specs: Vec<SparklineSamplesSeries>,
) -> SparklineSamples {
    let mut offsets = vec![0u32];
    for spec in &specs {
        offsets.push(offsets.last().copied().unwrap() + spec.source_count as u32);
    }
    SparklineSamples::new(
        values.to_vec(),
        states.to_vec(),
        dates.to_vec(),
        offsets,
        SparklineSamplesParams { series: specs },
        256 * 1024 * 1024,
    )
    .unwrap()
}

fn finish(mut task: SparklineSamples, budget: u32) -> SparklineSamplesResult {
    let mut previous = 0.0;
    while !task.step(budget).unwrap() {
        let next = task.progress();
        assert!(next >= previous && next <= 1.0);
        previous = next;
    }
    assert_eq!(task.progress(), 1.0);
    task.take_result().unwrap()
}

#[test]
fn exact_reduced_and_empty_series_fit_the_prepared_buffers() {
    let values = [
        3.0, -2.0, 8.0, 1.0, 0.0, 2.0, 1.0, 4.0, 3.0, -8.0, 6.0, 5.0, 12.0, 7.0, 8.0, 9.0,
    ];
    let specs = [4, 12, 0].map(|count| {
        let mut spec = series(count, SparklineType::Line);
        spec.max_points = 4;
        spec
    });
    let mut owner = task(&values, &[1; 16], &[0.0; 16], specs.to_vec());
    let capacities = |owner: &SparklineSamples| {
        [
            owner.result.values.capacity(),
            owner.result.x.capacity(),
            owner.result.indices.capacity(),
            owner.result.flags.capacity(),
            owner.result.offsets.capacity(),
            owner.result.summaries.capacity(),
            owner.selected.capacity(),
            owner.buckets.capacity(),
        ]
    };
    let prepared = capacities(&owner);
    while !owner.step(1).expect("all series fit the prepared memory") {
        assert_eq!(
            capacities(&owner),
            prepared,
            "stepping cannot allocate outside the checked budget"
        );
    }
    assert_eq!(capacities(&owner), prepared);
    let result = owner
        .take_result()
        .expect("the complete batch can be moved out");
    assert_eq!(
        result.values,
        vec![3.0, -2.0, 8.0, 1.0, 0.0, -8.0, 12.0, 9.0]
    );
    assert_eq!(result.indices, vec![0, 1, 2, 3, 0, 5, 8, 11]);
    assert_eq!(result.offsets, vec![0, 4, 8, 8]);
    assert!(
        owner.take_result().is_err(),
        "an already moved result cannot be consumed twice"
    );
    assert!(
        owner.step(1).is_err(),
        "a consumed native owner cannot resume"
    );
}

#[test]
fn invalid_later_samples_never_publish_an_earlier_prefix() {
    let mut owner = task(
        &[2.0, 3.0],
        &[1, 4],
        &[0.0; 2],
        vec![series(2, SparklineType::Line)],
    );
    assert!(!owner.step(1).expect("the first sample is valid"));
    assert!(owner.step(1).is_err(), "unknown state bits reject the task");
    assert!(
        owner.step(100).is_err(),
        "failed tasks cannot skip their bad sample on retry"
    );
    assert!(
        owner.take_result().is_err(),
        "the valid prefix remains unpublished"
    );
}

#[test]
fn exact_line_preserves_values_source_indices_and_global_markers() {
    let result = finish(
        task(
            &[2.0, -4.0, 9.0],
            &[1, 1, 1],
            &[0.0; 3],
            vec![series(3, SparklineType::Line)],
        ),
        1,
    );
    assert_eq!(result.values, vec![2.0, -4.0, 9.0]);
    assert_eq!(result.indices, vec![0, 1, 2]);
    assert_eq!(result.x, vec![0.0, 0.5, 1.0]);
    assert_eq!(result.offsets, vec![0, 3]);
    assert_eq!(result.flags[0], FIRST);
    assert_eq!(result.flags[1], LOW | NEGATIVE);
    assert_eq!(result.flags[2], LAST | HIGH);
    let summary = &result.summaries[0];
    assert_eq!(summary.sample_count, 3);
    assert_eq!(summary.numeric_count, 3);
    assert_eq!(summary.min, Some(-4.0));
    assert_eq!(summary.max, Some(9.0));
}

#[test]
fn gaps_connectors_and_hidden_cells_keep_distinct_meanings() {
    let result = finish(
        task(
            &[2.0, 0.0, 8.0, 7.0, -4.0],
            &[1, 0, 1 | HIDDEN, 2, 1],
            &[0.0; 5],
            vec![series(5, SparklineType::Column)],
        ),
        3,
    );
    assert_eq!(result.indices, vec![0, 1, 3, 4]);
    assert_eq!(result.values, vec![2.0, 0.0, 0.0, -4.0]);
    assert_eq!(result.flags[1], GAP);
    assert_eq!(result.flags[2], CONNECT);
    assert_eq!(result.x, vec![0.0, 1.0 / 3.0, 2.0 / 3.0, 1.0]);
    assert_eq!(result.summaries[0].sample_count, 4);
    assert_eq!(result.summaries[0].numeric_count, 2);
    let mut inclusive = series(2, SparklineType::Line);
    inclusive.contain_hidden_cells = true;
    let included = finish(
        task(&[2.0, 8.0], &[1, 1 | HIDDEN], &[0.0; 2], vec![inclusive]),
        8,
    );
    assert_eq!(included.values, vec![2.0, 8.0]);
}

#[test]
fn zero_policy_affects_extrema_and_numeric_count() {
    let mut spec = series(4, SparklineType::Line);
    spec.empty_cells = SparklineMissing::Zero;
    spec.non_numeric_cells = SparklineMissing::Zero;
    let result = finish(
        task(
            &[4.0, 99.0, 99.0, 99.0],
            &[1, 0, 2, 3],
            &[0.0; 4],
            vec![spec],
        ),
        64,
    );
    assert_eq!(result.values, vec![4.0, 0.0, 0.0, 0.0]);
    assert_eq!(result.summaries[0].numeric_count, 4);
    assert_eq!(result.summaries[0].min, Some(0.0));
    assert!(result.flags[1..].iter().all(|flags| flags & LOW != 0));
}

#[test]
fn winloss_uses_signs_for_values_extrema_and_equal_high_markers() {
    let result = finish(
        task(
            &[3.0, -9.0, 0.0, 7.0],
            &[1; 4],
            &[0.0; 4],
            vec![series(4, SparklineType::Winloss)],
        ),
        2,
    );
    assert_eq!(result.values, vec![1.0, -1.0, 0.0, 1.0]);
    assert_eq!(result.summaries[0].min, Some(-1.0));
    assert_eq!(result.summaries[0].max, Some(1.0));
    assert_ne!(result.flags[0] & HIGH, 0);
    assert_ne!(result.flags[3] & HIGH, 0);
    assert_ne!(result.flags[1] & NEGATIVE, 0);
}

#[test]
fn irregular_dates_use_date_positions_and_skip_missing_date_coordinates() {
    let mut spec = series(4, SparklineType::Line);
    spec.date_axis = true;
    let result = finish(
        task(
            &[2.0, 9.0, -5.0, 999.0],
            &[1 | DATE, 1 | DATE, 1 | DATE, 1],
            &[100.0, 130.0, 110.0, 1000.0],
            vec![spec],
        ),
        1,
    );
    assert_eq!(result.values, vec![2.0, 9.0, -5.0]);
    assert_eq!(result.indices, vec![0, 1, 2]);
    assert_eq!(result.x, vec![0.0, 1.0, 1.0 / 3.0]);
    assert_eq!(result.summaries[0].min_date, Some(100.0));
    assert_eq!(result.summaries[0].max_date, Some(130.0));
    assert_eq!(result.summaries[0].max, Some(9.0));
}

#[test]
fn finite_extreme_dates_do_not_overflow_the_normalized_axis() {
    let mut spec = series(3, SparklineType::Line);
    spec.date_axis = true;
    let result = finish(
        task(
            &[1.0, 2.0, 3.0],
            &[1 | DATE; 3],
            &[-f64::MAX, 0.0, f64::MAX],
            vec![spec],
        ),
        8,
    );
    assert_eq!(result.x, vec![0.0, 0.5, 1.0]);
    assert_eq!(date_position(5.0, 5.0, 5.0), 0.5);
    assert_eq!(
        date_position(f64::MIN_POSITIVE, 0.0, f64::MIN_POSITIVE),
        1.0
    );
}

#[test]
fn bounded_envelopes_keep_first_last_full_extrema_and_gap_boundaries() {
    let mut values: Vec<f64> = (0..1000).map(|index| index as f64).collect();
    values[123] = -999.0;
    values[876] = 9999.0;
    let mut states = vec![1u8; values.len()];
    states[400] = 0;
    let mut spec = series(values.len(), SparklineType::Line);
    spec.max_points = 16;
    let result = finish(
        task(&values, &states, &vec![0.0; values.len()], vec![spec]),
        17,
    );
    assert!(result.values.len() <= 16);
    for index in [0u32, 999, 123, 876] {
        assert!(result.indices.contains(&index));
    }
    assert!(result.indices.windows(2).all(|pair| pair[0] < pair[1]));
    assert!(result.flags.iter().any(|flags| flags & GAP_BEFORE != 0));
    assert_eq!(result.summaries[0].sample_count, 1000);
    assert_eq!(result.summaries[0].numeric_count, 999);
    assert_eq!(result.summaries[0].min, Some(-999.0));
    assert_eq!(result.summaries[0].max, Some(9999.0));
}

#[test]
fn sparse_pie_sectors_keep_absolute_weights_and_original_palette_ordinals() {
    let result = finish(
        task(
            &[0.0, -3.0, 0.0, 4.0, 0.0],
            &[1; 5],
            &[0.0; 5],
            vec![series(5, SparklineType::Pie)],
        ),
        8,
    );
    assert_eq!(result.values, vec![-3.0, 4.0]);
    assert_eq!(result.indices, vec![1, 3]);
    assert_eq!(result.flags, vec![0, 4]);
    assert_eq!(result.summaries[0].pie_total, Some(7.0));
    assert_eq!(result.summaries[0].sample_count, 5);
}

#[test]
fn angular_pie_sampling_is_bounded_and_retains_complete_scan_statistics() {
    let values: Vec<f64> = (1..=100).map(f64::from).collect();
    let mut spec = series(values.len(), SparklineType::Pie);
    spec.max_points = 8;
    let result = finish(task(&values, &[1; 100], &[0.0; 100], vec![spec]), 7);
    assert_eq!(result.values.len(), 8);
    assert_eq!(result.values.iter().sum::<f64>(), 1.0);
    assert_eq!(result.summaries[0].numeric_count, 100);
    assert_eq!(result.summaries[0].pie_total, Some(5050.0));
    assert_eq!(result.summaries[0].max, Some(100.0));
    for (&flags, &index) in result.flags.iter().zip(&result.indices) {
        assert_eq!((flags >> 2) & 7, (index % 8) as u8);
    }
}

#[test]
fn independent_series_and_empty_segments_keep_complete_offsets() {
    let result = finish(
        task(
            &[4.0, 5.0],
            &[1; 2],
            &[0.0; 2],
            vec![
                series(0, SparklineType::Line),
                series(2, SparklineType::Column),
                series(0, SparklineType::Pie),
            ],
        ),
        1,
    );
    assert_eq!(result.offsets, vec![0, 0, 2, 2]);
    assert_eq!(result.summaries.len(), 3);
    assert_eq!(result.summaries[0].min, None);
    assert_eq!(result.summaries[2].numeric_count, 0);
    let mut empty = task(&[], &[], &[], vec![]);
    assert_eq!(empty.progress(), 1.0);
    assert!(empty.step(1).unwrap());
    assert_eq!(empty.take_result().unwrap().offsets, vec![0]);
}

#[test]
fn progress_never_exposes_partial_results_and_chunk_size_does_not_change_results() {
    let mut partial = task(
        &[1.0, 2.0, 3.0],
        &[1; 3],
        &[0.0; 3],
        vec![series(3, SparklineType::Line)],
    );
    assert_eq!(
        partial.take_result().err().unwrap().code,
        "COMPUTE_NOT_READY"
    );
    assert!(partial.step(0).is_err());
    let one = finish(partial, 1);
    let all = finish(
        task(
            &[1.0, 2.0, 3.0],
            &[1; 3],
            &[0.0; 3],
            vec![series(3, SparklineType::Line)],
        ),
        100,
    );
    assert_eq!(one.values, all.values);
    assert_eq!(one.x, all.x);
    assert_eq!(one.flags, all.flags);
    assert_eq!(one.indices, all.indices);
    assert_eq!(one.offsets, all.offsets);
}

#[test]
fn shape_and_peak_memory_contracts_reject_invalid_inputs_before_work() {
    let params = SparklineSamplesParams {
        series: vec![series(2, SparklineType::Line)],
    };
    let memory = params.memory_estimate().unwrap();
    assert_eq!(memory.input_bytes, 2 * 17 + 8);
    assert_eq!(memory.output_bytes, 2 * 21 + 8);
    let denied = SparklineSamples::new(
        vec![1.0, 2.0],
        vec![1; 2],
        vec![0.0; 2],
        vec![0, 2],
        params.clone(),
        memory.estimated_peak_bytes - 1,
    );
    assert_eq!(denied.err().unwrap().code, "COMPUTE_MEMORY_LIMIT");
    assert!(
        SparklineSamples::new(
            vec![1.0, 2.0],
            vec![1; 2],
            vec![0.0; 2],
            vec![1, 2],
            params.clone(),
            usize::MAX
        )
        .is_err()
    );
    assert!(
        SparklineSamples::new(
            vec![1.0],
            vec![1],
            vec![0.0],
            vec![0, 1],
            params,
            usize::MAX
        )
        .is_err()
    );
    let mut points = series(1, SparklineType::Line);
    points.max_points = 3;
    assert!(
        SparklineSamplesParams {
            series: vec![points]
        }
        .memory_estimate()
        .is_err()
    );
    assert!(
        SparklineSamplesParams {
            series: vec![series(0, SparklineType::Line); MAX_SERIES + 1]
        }
        .memory_estimate()
        .is_err()
    );
    assert!(
        SparklineSamplesParams {
            series: vec![
                series(MAX_SAMPLES, SparklineType::Line),
                series(1, SparklineType::Line)
            ]
        }
        .memory_estimate()
        .is_err()
    );
}

#[test]
fn invalid_scalars_dates_and_state_bits_are_rejected_even_on_hidden_inputs() {
    for (value, state, date) in [
        (f64::NAN, 1, 0.0),
        (f64::INFINITY, 1 | HIDDEN, 0.0),
        (1.0, 1 | DATE, f64::NAN),
        (1.0, 4, 0.0),
        (1.0, 64, 0.0),
    ] {
        let mut task = task(
            &[value],
            &[state],
            &[date],
            vec![series(1, SparklineType::Line)],
        );
        assert_eq!(task.step(1).err().unwrap().code, "COMPUTE_INVALID_INPUT");
        assert_eq!(
            task.take_result()
                .expect_err("invalid input cannot publish a result")
                .code,
            "COMPUTE_RESULT_CONSUMED"
        );
        assert_eq!(
            task.step(1)
                .expect_err("the failed task cannot be resumed")
                .code,
            "COMPUTE_RESULT_CONSUMED"
        );
    }
}
