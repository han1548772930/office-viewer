use super::*;

fn solver(initial: f64, target: f64) -> GoalSeek {
    GoalSeek::new(GoalSeekParams {
        initial_value: initial,
        target_value: target,
        tolerance: 1e-4,
        max_iterations: 100,
    })
    .unwrap()
}
fn solve(mut owner: GoalSeek, function: impl Fn(f64) -> f64) -> GoalSeekState {
    for _ in 0..305 {
        let state = owner.state();
        let Some(value) = state.next_value else {
            return state;
        };
        owner.observe(function(value)).unwrap();
    }
    panic!(
        "bounded solver must terminate without consuming more than three evaluations per iteration"
    )
}
#[test]
fn increasing_decreasing_and_nonlinear_formulas_reach_the_actual_target() {
    for (initial, target, function) in [
        (0.0, 42.0, (|x| 2.0 * x + 5.0) as fn(f64) -> f64),
        (10.0, 7.0, |x| -3.0 * x + 1.0),
        (1.0, 2.0, |x| x * x),
        (-2.0, -8.0, |x| x * x * x),
    ] {
        let state = solve(solver(initial, target), function);
        assert_eq!(state.status, GoalSeekStatus::Converged);
        assert!(
            (function(state.changing_value.unwrap()) - target).abs() < 1e-4,
            "solution must satisfy the formula, not merely stabilize input"
        );
    }
}
#[test]
fn initially_satisfied_and_constant_unsatisfied_targets_are_distinct() {
    let satisfied = solve(solver(4.0, 8.0), |x| x * 2.0);
    assert_eq!(satisfied.evaluations, 1);
    assert_eq!(satisfied.changing_value, Some(4.0));
    let constant = solve(solver(0.0, 1.0), |_| 7.0);
    assert_eq!(constant.status, GoalSeekStatus::IterationLimit);
    assert_eq!(constant.iteration, 100);
}
#[test]
fn invalid_values_stop_and_explicit_stop_preserves_last_completed_trial() {
    let mut owner = solver(2.0, 5.0);
    owner.observe(4.0).unwrap();
    let stopped = owner.stop();
    assert_eq!(stopped.status, GoalSeekStatus::Stopped);
    assert_eq!(
        (stopped.changing_value, stopped.current_value),
        (Some(2.0), Some(4.0))
    );
    assert!(
        owner.observe(5.0).is_err(),
        "a stopped owner cannot consume more evaluations"
    );
    let invalid = solver(0.0, 1.0).observe(f64::NAN).unwrap();
    assert_eq!(invalid.status, GoalSeekStatus::InvalidValue);
    assert_eq!(invalid.changing_value, None);
}
#[test]
fn extreme_numeric_limits_never_publish_a_nonfinite_trial() {
    let state = solve(solver(f64::MAX, -1.0), |_| 1.0);
    assert_eq!(state.status, GoalSeekStatus::NumericLimit);
    assert!(
        state.changing_value.unwrap().is_finite(),
        "last completed value remains finite"
    );
    assert!(
        GoalSeek::new(GoalSeekParams {
            initial_value: 0.0,
            target_value: 1.0,
            tolerance: 0.0,
            max_iterations: 100
        })
        .is_err()
    );
}
