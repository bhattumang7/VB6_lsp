//! The ordering of `Select Case` tables.

/// Sorts by case value. The order of equal values follows from the algorithm
/// (selection of the largest for short runs, otherwise a middle pivot).
pub(crate) fn sort_cases(cases: &mut [(i32, u32)]) {
    if cases.len() < 2 {
        return;
    }
    if cases.len() <= 8 {
        for last in (1..cases.len()).rev() {
            let mut largest = 0;
            for at in 1..=last {
                if cases[at].0 > cases[largest].0 {
                    largest = at;
                }
            }
            cases.swap(largest, last);
        }
        return;
    }
    cases.swap(cases.len() / 2, 0);
    let pivot = cases[0].0;
    let mut low = 0;
    let mut high = cases.len();
    loop {
        low += 1;
        while low < cases.len() && cases[low].0 <= pivot {
            low += 1;
        }
        high -= 1;
        while high > 0 && cases[high].0 >= pivot {
            high -= 1;
        }
        if high < low {
            break;
        }
        cases.swap(low, high);
    }
    cases.swap(0, high);
    let (front, rest) = cases.split_at_mut(high);
    sort_cases(front);
    // Everything from `low` on is above the pivot; the gap equals it.
    sort_cases(&mut rest[low - high..]);
}

#[cfg(test)]
#[path = "tests/sort_tests.rs"]
mod tests;
