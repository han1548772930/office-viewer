use super::{
    LinearProgram, LinearProgramParams, LinearProgramStatus, resolved_elimination, resolved_product,
};

fn solve(params: LinearProgramParams, matrix: Vec<f64>, chunk: u32) -> LinearProgram {
    let mut owner =
        LinearProgram::new(matrix, params, 256 * 1024 * 1024).expect("valid bounded LP");
    for _ in 0..100_000 {
        if owner.step(chunk).expect("valid step").status != LinearProgramStatus::Running {
            return owner;
        }
    }
    panic!("small LP did not terminate");
}
#[test]
fn bounded_optimum_is_independent_of_step_size() {
    // max 3x+2y+7: x+y<=4, x<=2, y<=3 -> (2,2), 17.
    for chunk in [1, 4096] {
        let owner = solve(
            LinearProgramParams::new(2, 3),
            vec![3., 2., 7., 1., 1., 4., 1., 0., 2., 0., 1., 3.],
            chunk,
        );
        assert_eq!(
            owner.state().status,
            LinearProgramStatus::Optimal,
            "bounded model has an optimum"
        );
        assert_eq!(owner.solution().expect("feasible"), vec![2., 2.]);
        assert_eq!(owner.state().objective, Some(17.));
    }
}
#[test]
fn negative_rhs_phase_one_and_unrestricted_minimum() {
    let mut params = LinearProgramParams::new(1, 2);
    params.non_negative = false;
    params.maximize = false;
    let owner = solve(params, vec![1., 0., 1., -2., -1., 5.], 1);
    assert_eq!(
        owner.state().status,
        LinearProgramStatus::Optimal,
        "-5<=x<=-2 is feasible"
    );
    assert!(
        (owner.solution().expect("feasible")[0] + 5.).abs() < 1e-9,
        "free variable must attain -5"
    );
}
#[test]
fn infeasible_and_unbounded_are_distinct() {
    let owner = solve(
        LinearProgramParams::new(1, 2),
        vec![1., 0., 1., 1., -1., -2.],
        8,
    );
    assert_eq!(
        owner.state().status,
        LinearProgramStatus::Infeasible,
        "x<=1 and x>=2 conflict"
    );
    assert!(
        owner.solution().is_err(),
        "infeasible model cannot return author values"
    );
    let owner = solve(LinearProgramParams::new(1, 0), vec![1., 0.], 8);
    assert_eq!(
        owner.state().status,
        LinearProgramStatus::Unbounded,
        "positive objective has no upper bound"
    );
}

#[test]
fn unresolved_positive_bounds_are_not_reported_as_unbounded() {
    // x * 1e-20 <= 1 has a finite upper bound. Ignoring the pivot is not
    // evidence that the objective can grow without bound.
    let owner = solve(LinearProgramParams::new(1, 1), vec![1., 0., 1e-20, 1.], 8);
    assert_eq!(owner.state().status, LinearProgramStatus::NumericLimit);
    assert!(
        !owner.state().feasible,
        "an unresolved numerical basis is not publishable"
    );
}

#[test]
fn tiny_objective_requires_scaling_before_claiming_an_optimum() {
    let owner = solve(LinearProgramParams::new(1, 1), vec![1e-20, 0., 1., 2.], 8);
    assert_eq!(owner.state().status, LinearProgramStatus::NumericLimit);
    let mut params = LinearProgramParams::new(1, 1);
    params.automatic_scaling = true;
    let scaled = solve(params, vec![1e-20, 0., 1., 2.], 8);
    assert_eq!(scaled.state().status, LinearProgramStatus::Optimal);
    assert_eq!(scaled.solution().expect("scaled optimum"), &[2.]);
    assert_eq!(scaled.state().objective, Some(2e-20));
}

#[test]
fn scaling_cannot_silently_drop_subnormal_coefficients_or_rhs() {
    for matrix in [vec![1., 0., 1e-320, 1e308], vec![1., 0., -1e308, -1e-320]] {
        let mut params = LinearProgramParams::new(1, 1);
        params.automatic_scaling = true;
        let owner = solve(params, matrix, 8);
        assert_eq!(owner.state().status, LinearProgramStatus::NumericLimit);
        assert!(
            owner.solution().is_err(),
            "underflow cannot publish a false feasible basis"
        );
    }
    let mut params = LinearProgramParams::new(1, 0);
    params.precision = 0.0;
    assert!(
        params.memory().is_ok(),
        "ONLYOFFICE permits zero constraint tolerance; it does not waive numeric resolution checks"
    );
}

#[test]
fn elimination_retains_a_residual_hidden_by_double_rounding() {
    // (1+2^-27)*(1-2^-27) rounds to 1 with ordinary multiplication,
    // but 1 minus the exact product is 2^-54, not an exact zero coefficient.
    let delta = 2_f64.powi(-27);
    let result = resolved_elimination(1.0, 1.0 + delta, 1.0 - delta);
    assert_eq!(
        result,
        Some(2_f64.powi(-54)),
        "fused elimination must preserve the real residual"
    );
    assert_eq!(
        resolved_elimination(2.0, 4.0, 0.5),
        Some(0.0),
        "exact dependent rows may cancel"
    );
}

#[test]
fn underflow_and_absorbed_pivot_corrections_are_not_zero_certificates() {
    assert!(
        resolved_product(1e-300, 1e-300).is_none(),
        "nonzero products cannot silently underflow to zero"
    );
    assert!(
        resolved_elimination(1e20, 1.0, 1.0).is_none(),
        "a correction absorbed by a large coefficient is unresolved"
    );
    assert_eq!(
        resolved_product(0.0, 1e-300),
        Some(0.0),
        "authored exact zeros remain valid"
    );
}
#[test]
fn duplicate_equalities_and_scaled_rows_remain_feasible() {
    let mut params = LinearProgramParams::new(2, 4);
    params.automatic_scaling = true;
    let owner = solve(
        params,
        vec![
            1., 1., 0., 1e9, 1e9, 3e9, -1., -1., -3., 1., 1., 3., 2., 2., 6.,
        ],
        3,
    );
    assert_eq!(
        owner.state().status,
        LinearProgramStatus::Optimal,
        "redundant equality rows must not cycle"
    );
    assert!(
        (owner.state().objective.expect("objective") - 3.).abs() < 1e-8,
        "scaled objective preserves units"
    );
}
#[test]
fn invalid_dimensions_nonfinite_and_budget_are_rejected() {
    assert!(
        LinearProgram::new(vec![1., 0.], LinearProgramParams::new(1, 0), 1).is_err(),
        "budget is enforced before tableau allocation"
    );
    assert!(
        LinearProgram::new(
            vec![f64::NAN, 0.],
            LinearProgramParams::new(1, 0),
            usize::MAX
        )
        .is_err(),
        "NaN cannot enter tableau"
    );
    assert!(
        LinearProgramParams::new(201, 0).memory().is_err(),
        "Office variable bound is explicit"
    );
}

#[test]
fn a_partial_pivot_keeps_the_previous_complete_basis_available() {
    let mut owner = LinearProgram::new(
        vec![3., 2., 7., 1., 1., 4., 1., 0., 2., 0., 1., 3.],
        LinearProgramParams::new(2, 3),
        256 * 1024 * 1024,
    )
    .expect("valid LP");
    let initial = owner.step(1).expect("initialize feasible basis");
    assert!(initial.feasible, "origin satisfies all upper bounds");
    assert_eq!(initial.objective, Some(7.));
    let partial = owner.step(1).expect("only one elimination row");
    assert_eq!(partial.iteration, 0, "pivot is not yet complete");
    assert_eq!(partial.objective, Some(7.));
    assert_eq!(owner.solution().expect("last completed basis"), &[0., 0.]);
}

#[test]
fn specified_objective_equality_retains_a_feasible_solution() {
    // Value-of mode is feasibility: 3x+2y+7=13 with these upper bounds admits (2,0).
    for chunk in [1, 32768] {
        let owner = solve(
            LinearProgramParams::new(2, 5),
            vec![
                0., 0., 13., 1., 1., 4., 1., 0., 2., 0., 1., 3., 3., 2., 6., -3., -2., -6.,
            ],
            chunk,
        );
        assert_eq!(
            owner.state().status,
            LinearProgramStatus::Optimal,
            "a representable target equality must remain feasible across step budgets"
        );
        assert_eq!(
            owner.state().objective,
            Some(13.),
            "target retains its original units"
        );
        let values = owner.solution().expect("feasible target equality");
        assert!(
            (3. * values[0] + 2. * values[1] - 6.).abs() < 1e-6,
            "returned variables must satisfy the authored target"
        );
    }
}
