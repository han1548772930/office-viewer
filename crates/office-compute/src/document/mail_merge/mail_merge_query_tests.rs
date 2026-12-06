//! Deferred native algorithm contracts. Browser collation/coercion is tested at
//! the platform boundary; fixtures here make those scalar/rank inputs explicit.

use super::{MAX_OPERATIONS, MailMergeQuery};
use crate::mail_merge_query_plan::{
    MailMergeComparison, MailMergeInstruction, MailMergeOperand, MailMergeOrder,
    MailMergeQueryParams,
};

const MEMORY: usize = 64 * 1024 * 1024;

fn column() -> MailMergeOperand {
    MailMergeOperand::Column { index: 0 }
}
fn constant(index: u32) -> MailMergeOperand {
    MailMergeOperand::Constant { index }
}
fn compare(operator: MailMergeComparison) -> Vec<MailMergeInstruction> {
    vec![MailMergeInstruction::Compare {
        left: column(),
        operator,
        right: constant(0),
    }]
}

fn fixture(
    rows: &[(u8, f64, &str)],
    constants: &[(u8, f64, &str)],
    program: Vec<MailMergeInstruction>,
    descending: Option<bool>,
) -> MailMergeQuery {
    let mut numbers = Vec::new();
    let mut states = Vec::new();
    let mut ids = Vec::new();
    let mut offsets = vec![0];
    let mut text = Vec::new();
    let mut ranks = Vec::new();
    let mut labels: Vec<&str> = rows.iter().chain(constants).map(|entry| entry.2).collect();
    labels.sort();
    labels.dedup();
    for (index, label) in labels.iter().enumerate() {
        text.extend(label.chars().map(u32::from));
        offsets.push(text.len() as u32);
        ranks.push(index as u32);
    }
    for &(state, number, label) in rows.iter().chain(constants) {
        numbers.push(number);
        states.push(state);
        ids.push(
            labels
                .iter()
                .position(|value| *value == label)
                .expect("fixture label") as u32,
        );
    }
    let params = MailMergeQueryParams {
        row_count: rows.len() as u32,
        column_count: 1,
        constant_count: constants.len() as u32,
        dictionary_count: labels.len() as u32,
        character_count: text.len() as u32,
        program,
        order: descending
            .map(|descending| MailMergeOrder {
                column: 0,
                descending,
            })
            .into_iter()
            .collect(),
    };
    MailMergeQuery::new(numbers, states, ids, offsets, text, ranks, params, MEMORY)
        .expect("valid query fixture")
}

fn finish(mut query: MailMergeQuery, budget: u32) -> Vec<u32> {
    let mut previous = 0.0;
    for _ in 0..100_000 {
        let done = query.step(budget).expect("valid incremental step");
        let progress = query.progress();
        assert!(
            progress >= previous && progress <= 1.0,
            "actual row/sort progress must be monotonic"
        );
        previous = progress;
        if done {
            return query.take_result().expect("completed result");
        }
    }
    panic!("small fixture exceeded its execution bound")
}

#[test]
fn sql_unknown_remains_unknown_under_not_and_not_in() {
    let rows = [(0, 0.0, ""), (1, 12.0, "12"), (1, 7.0, "7")];
    for budget in [1, 3, 8192] {
        let mut program = compare(MailMergeComparison::Equal);
        program.push(MailMergeInstruction::Not);
        assert_eq!(
            finish(fixture(&rows, &[(1, 12.0, "12")], program, None), budget),
            vec![2]
        );
        let program = vec![MailMergeInstruction::In {
            left: column(),
            values: vec![constant(0), constant(1)],
            negate: true,
        }];
        assert_eq!(
            finish(
                fixture(&rows, &[(1, 12.0, "12"), (0, 0.0, "")], program, None),
                budget
            ),
            Vec::<u32>::new()
        );
    }
}

#[test]
fn and_or_truth_tables_include_false_and_true_with_unknown() {
    let rows = [(0, 0.0, ""), (1, 1.0, "1"), (1, 2.0, "2")];
    for (op, expected) in [
        (MailMergeInstruction::And, vec![]),
        (MailMergeInstruction::Or, vec![1]),
    ] {
        let program = vec![
            MailMergeInstruction::Compare {
                left: column(),
                operator: MailMergeComparison::Equal,
                right: constant(0),
            },
            MailMergeInstruction::Compare {
                left: column(),
                operator: MailMergeComparison::Equal,
                right: constant(1),
            },
            op,
        ];
        assert_eq!(
            finish(
                fixture(&rows, &[(1, 1.0, "1"), (0, 0.0, "")], program, None),
                1
            ),
            expected
        );
    }
}

#[test]
fn strings_compare_lexically_but_mixed_numeric_types_use_finite_coercion() {
    let rows = [
        (3, 10.0, "10"),
        (3, 2.0, "2"),
        (1, 2.0, "2"),
        (2, 0.0, ""),
        (4, 1.0, "true"),
    ];
    assert_eq!(
        finish(
            fixture(
                &rows,
                &[(3, 2.0, "2")],
                compare(MailMergeComparison::Less),
                None
            ),
            1
        ),
        vec![0, 3, 4]
    );
    assert_eq!(
        finish(
            fixture(
                &rows,
                &[(1, 2.0, "2")],
                compare(MailMergeComparison::Less),
                None
            ),
            1
        ),
        vec![3, 4]
    );
    let zeros = [(1, -0.0, "0"), (1, 0.0, "0")];
    assert_eq!(
        finish(
            fixture(
                &zeros,
                &[(1, 0.0, "0")],
                compare(MailMergeComparison::Equal),
                None
            ),
            1
        ),
        vec![0, 1]
    );
}

#[test]
fn unicode_like_is_incremental_and_underscore_consumes_one_scalar() {
    let rows = [
        (2, 0.0, "a😀z"),
        (2, 0.0, "a👩‍💻z"),
        (2, 0.0, "aaaaab"),
        (2, 0.0, ""),
        (0, 0.0, ""),
    ];
    for budget in [1, 2, 8192] {
        for (mask, expected) in [
            ("a_z", vec![0]),
            ("a%z", vec![0, 1]),
            ("%aab", vec![2]),
            ("%", vec![0, 1, 2, 3]),
            ("", vec![3]),
        ] {
            assert_eq!(
                finish(
                    fixture(
                        &rows,
                        &[(2, 0.0, mask)],
                        compare(MailMergeComparison::Like),
                        None
                    ),
                    budget
                ),
                expected
            );
        }
    }
}

#[test]
fn sorting_keeps_ties_stable_and_places_nulls_by_direction() {
    let rows = [
        (1, 9.0, "9"),
        (0, 0.0, ""),
        (1, 9.0, "9"),
        (1, 2.0, "2"),
        (0, 0.0, ""),
    ];
    for budget in [1, 7, 8192] {
        assert_eq!(
            finish(fixture(&rows, &[], vec![], Some(false)), budget),
            vec![1, 4, 3, 0, 2]
        );
        assert_eq!(
            finish(fixture(&rows, &[], vec![], Some(true)), budget),
            vec![0, 2, 3, 1, 4]
        );
    }
}

#[test]
fn malformed_inputs_failed_budget_and_consumed_owner_never_publish_partial_rows() {
    let mut query = fixture(&[(1, 1.0, "1")], &[], vec![], None);
    assert_eq!(
        query.take_result().expect_err("unfinished result").code,
        "COMPUTE_NOT_READY"
    );
    assert_eq!(
        query.step(0).expect_err("zero step budget").code,
        "COMPUTE_INVALID_INPUT"
    );
    query.operations = MAX_OPERATIONS;
    assert_eq!(
        query.step(1).expect_err("bounded total operations").code,
        "COMPUTE_QUERY_LIMIT"
    );
    assert_eq!(
        query.take_result().expect_err("failed result").code,
        "COMPUTE_RESULT_CONSUMED"
    );
    let mut query = fixture(&[], &[], vec![], None);
    while !query.step(1).expect("empty task progresses") {}
    assert_eq!(
        query.take_result().expect("empty result"),
        Vec::<u32>::new()
    );
    assert_eq!(
        query.take_result().expect_err("consume once").code,
        "COMPUTE_RESULT_CONSUMED"
    );
    for (state, number) in [(5, 1.0), (1, f64::NAN), (4, 2.0), (2, 1.0)] {
        let mut query = fixture(&[(state, number, "x")], &[], vec![], None);
        let error = loop {
            match query.step(1) {
                Err(error) => break error,
                Ok(false) => {}
                Ok(true) => panic!("invalid scalar accepted"),
            }
        };
        assert_eq!(error.code, "COMPUTE_INVALID_INPUT");
    }
}

#[test]
fn unsafe_plan_and_insufficient_memory_are_rejected_before_bulk_reservation() {
    let mut params = MailMergeQueryParams {
        row_count: 0,
        column_count: 1,
        constant_count: 0,
        dictionary_count: 0,
        character_count: 0,
        program: vec![],
        order: vec![],
    };
    let minimum = params
        .memory_estimate()
        .expect("memory estimate")
        .estimated_peak_bytes;
    assert!(
        MailMergeQuery::new(
            vec![],
            vec![],
            vec![],
            vec![0],
            vec![],
            vec![],
            params.clone(),
            minimum - 1
        )
        .is_err(),
        "admission must include both boundaries and scratch"
    );
    params.program.push(MailMergeInstruction::Not);
    assert!(
        params.validate().is_err(),
        "stack underflow must be rejected before stepping"
    );
    params.program = compare(MailMergeComparison::Equal);
    assert!(
        params.validate().is_err(),
        "missing constant cannot be dereferenced"
    );
}
