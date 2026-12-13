use super::*;
fn params(
    operation: FormulaNumericOperation,
    rows: usize,
    columns: usize,
    right_columns: usize,
    constant: bool,
) -> FormulaNumericParams {
    FormulaNumericParams {
        operation,
        rows,
        columns,
        right_columns,
        constant,
    }
}
fn calculate(
    left: &[f64],
    right: &[f64],
    params: FormulaNumericParams,
    step: u32,
) -> FormulaNumericResult {
    let mut job =
        FormulaNumeric::new(left.to_vec(), right.to_vec(), params, 256 * 1024 * 1024).unwrap();
    let mut previous = 0.0;
    while !job.step(step).unwrap() {
        assert!(job.progress() >= previous && job.progress() < 1.0);
        previous = job.progress();
    }
    let result = job.take_result().unwrap();
    assert!(job.take_result().is_err());
    result
}
fn close(actual: f64, expected: f64) {
    assert!(
        (actual - expected).abs() <= 1e-10 * expected.abs().max(1.0),
        "{actual} != {expected}"
    );
}
#[test]
fn rectangular_multiplication_and_row_pivoting_are_step_budget_independent() {
    let p = params(FormulaNumericOperation::Multiply, 2, 3, 2, false);
    let result = calculate(
        &[1., 2., 3., 4., 5., 6.],
        &[7., 8., 9., 10., 11., 12.],
        p.clone(),
        1,
    );
    assert_eq!(result.values, vec![58., 64., 139., 154.]);
    assert_eq!(
        result.values,
        calculate(
            &[1., 2., 3., 4., 5., 6.],
            &[7., 8., 9., 10., 11., 12.],
            p,
            65_536
        )
        .values
    );
    let inverse = calculate(
        &[0., 2., 1., 3.],
        &[],
        params(FormulaNumericOperation::Inverse, 2, 2, 0, false),
        1,
    );
    for (actual, expected) in inverse.values.iter().zip([-1.5, 1., 0.5, 0.]) {
        close(*actual, expected);
    }
    close(
        calculate(
            &[0., 2., 1., 3.],
            &[],
            params(FormulaNumericOperation::Determinant, 2, 2, 0, false),
            1,
        )
        .values[0],
        -2.,
    );
}
#[test]
fn singular_inverse_and_determinant_have_distinct_numeric_results() {
    assert_eq!(
        calculate(
            &[1., 2., 2., 4.],
            &[],
            params(FormulaNumericOperation::Inverse, 2, 2, 0, false),
            1
        )
        .status,
        1
    );
    assert_eq!(
        calculate(
            &[1., 2., 2., 4.],
            &[],
            params(FormulaNumericOperation::Determinant, 2, 2, 0, false),
            2
        )
        .values,
        vec![0.]
    );
}
#[test]
fn determinant_preserves_small_matrix_values_and_the_fixed_large_matrix_pivot_boundary() {
    let scalar = calculate(
        &[-0.0],
        &[],
        params(FormulaNumericOperation::Determinant, 1, 1, 0, false),
        1,
    );
    assert!(
        scalar.values[0].is_sign_negative(),
        "A scalar determinant must retain signed zero"
    );
    let pair = calculate(
        &[1.0, 0.0, 0.0, 1e-12],
        &[],
        params(FormulaNumericOperation::Determinant, 2, 2, 0, false),
        1,
    );
    assert_eq!(
        pair.values[0], 1e-12,
        "The two-row determinant uses the direct formula"
    );
    for (pivot, expected) in [(1e-11, 0.0), (1.01e-11, 1.01e-11)] {
        let matrix = [1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, pivot];
        let result = calculate(
            &matrix,
            &[],
            params(FormulaNumericOperation::Determinant, 3, 3, 0, false),
            1,
        );
        assert!(
            (result.values[0] - expected).abs() <= 1e-23,
            "The fixed three-row pivot threshold must be independent of the step budget"
        );
    }
}
#[test]
fn pivoted_qr_handles_exact_fit_and_retires_a_dependent_predictor() {
    let result = calculate(
        &[1., 2., 3., 4.],
        &[3., 5., 7., 9.],
        params(FormulaNumericOperation::LeastSquares, 4, 1, 0, true),
        1,
    );
    close(result.values[0], 2.);
    close(result.values[1], 1.);
    close(result.values[4], 2.);
    close(result.values[9], 2.);
    let result = calculate(
        &[1., 2., 2., 4., 3., 6., 4., 8.],
        &[3., 5., 7., 9.],
        params(FormulaNumericOperation::LeastSquares, 4, 2, 0, true),
        1,
    );
    close(result.values[0] + result.values[1] * 2., 2.);
    close(result.values[2], 1.);
    close(result.values[6], 2.);
}
#[test]
fn moments_and_paired_moments_keep_centered_precision_and_sort_is_stable() {
    let values = [1e12 + 1., 1e12 + 2., 1e12 + 3.];
    let result = calculate(
        &values,
        &[],
        params(FormulaNumericOperation::Moments, 3, 0, 0, false),
        1,
    );
    close(result.values[2], 1e12 + 2.);
    close(result.values[5], 2.);
    close(result.values[6], 0.);
    close(result.values[7], 2.);
    let pair = calculate(
        &[1., 2., 3.],
        &[3., 5., 7.],
        params(FormulaNumericOperation::PairedMoments, 3, 0, 0, false),
        1,
    );
    assert_eq!(pair.values, vec![3., 2., 5., 2., 8., 4.]);
    assert_eq!(
        calculate(
            &[3., -0., 2., 0., -4.],
            &[],
            params(FormulaNumericOperation::Sort, 5, 0, 0, false),
            1
        )
        .values,
        vec![-4., -0., 0., 2., 3.]
    );
}
#[test]
fn malformed_blocks_and_budget_fail_before_work_and_result_requires_completion() {
    let p = params(FormulaNumericOperation::Multiply, 1, 2, 1, false);
    assert!(FormulaNumeric::new(vec![1.], vec![2., 3.], p.clone(), 256 * 1024 * 1024).is_err());
    assert!(FormulaNumeric::new(
        vec![1., f64::NAN],
        vec![2., 3.],
        p.clone(),
        256 * 1024 * 1024
    )
    .is_err());
    assert!(FormulaNumeric::new(vec![1., 2.], vec![2., 3.], p.clone(), 1).is_err());
    let mut job = FormulaNumeric::new(vec![1., 2.], vec![2., 3.], p, 256 * 1024 * 1024).unwrap();
    assert!(job.take_result().is_err());
    assert!(!job.step(1).unwrap());
}

#[test]
fn frequencies_count_dictionary_indices_across_steps_and_reject_invalid_keys() {
    let input = [0.0, 1.0, 1.0, 0.0, 1.0, 2.0];
    let settings = params(FormulaNumericOperation::Frequencies, 6, 3, 0, false);
    let result = calculate(&input, &[], settings.clone(), 1);
    assert_eq!(result.values, [2.0, 3.0, 1.0]);
    for invalid in [-1.0, 3.0, 0.5] {
        let mut keys = input;
        keys[5] = invalid;
        let mut job = FormulaNumeric::new(keys.to_vec(), Vec::new(), settings.clone(), usize::MAX)
            .unwrap();
        assert!(!job.step(5).unwrap());
        assert!(job.step(1).is_err());
        assert!(job.take_result().is_err());
    }
    assert!(params(FormulaNumericOperation::Frequencies, 2, 3, 0, false).lengths().is_err());
}
