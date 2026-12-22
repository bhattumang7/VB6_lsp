use super::sort_cases;

fn sorted(mut cases: Vec<(i32, u32)>) -> Vec<(i32, u32)> {
    sort_cases(&mut cases);
    cases
}

#[test]
fn nothing_to_order() {
    assert_eq!(sorted(vec![]), vec![]);
    assert_eq!(sorted(vec![(3, 1)]), vec![(3, 1)]);
}

#[test]
fn signed_ascending_for_short_runs() {
    assert_eq!(
        sorted(vec![(5, 1), (-2, 2), (i32::MAX, 3), (i32::MIN, 4)]),
        vec![(i32::MIN, 4), (-2, 2), (5, 1), (i32::MAX, 3)]
    );
}

#[test]
fn equal_values_in_a_short_run_follow_the_selection() {
    // The first of the largest goes last.
    assert_eq!(
        sorted(vec![(1, 10), (1, 11), (1, 12)]),
        vec![(1, 11), (1, 12), (1, 10)]
    );
}

#[test]
fn long_runs_are_partitioned_around_the_middle() {
    let input: Vec<(i32, u32)> = [9, 3, 7, 1, 8, 2, 6, 4, 5, 0]
        .iter()
        .map(|&v| (v, v as u32 + 100))
        .collect();
    let expected: Vec<(i32, u32)> = (0..10).map(|v| (v, v as u32 + 100)).collect();
    assert_eq!(sorted(input), expected);
}

#[test]
fn long_run_of_one_value() {
    // Both scans run to the ends, so only the middle element moves.
    let input: Vec<(i32, u32)> = (0..9).map(|at| (7, at)).collect();
    let numbers: Vec<u32> = sorted(input).iter().map(|c| c.1).collect();
    assert_eq!(numbers, vec![4, 1, 2, 3, 0, 5, 6, 7, 8]);
}
