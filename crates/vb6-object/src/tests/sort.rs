use super::sort_by;

/// A fixed scramble with many repeated keys.
fn keys(count: usize, distinct: u64) -> Vec<(u64, usize)> {
    let mut state = 0x2545_F491u64;
    (0..count)
        .map(|i| {
            state = state.wrapping_mul(6_364_136_223_846_793_005).wrapping_add(1);
            ((state >> 33) % distinct, i)
        })
        .collect()
}

#[test]
fn every_size_comes_out_ordered_and_complete() {
    for count in 0..200 {
        for distinct in [1, 3, 1000] {
            let mut items = keys(count, distinct);
            let mut expected: Vec<u64> = items.iter().map(|item| item.0).collect();
            expected.sort_unstable();
            sort_by(&mut items, |a, b| a.0.cmp(&b.0));
            assert_eq!(items.iter().map(|item| item.0).collect::<Vec<_>>(), expected, "{count} of {distinct}");
            let mut members: Vec<usize> = items.iter().map(|item| item.1).collect();
            members.sort_unstable();
            assert_eq!(members, (0..count).collect::<Vec<_>>());
        }
    }
}

#[test]
fn ordered_and_reversed_input() {
    for mut items in [(0..100).collect::<Vec<u32>>(), (0..100).rev().collect()] {
        sort_by(&mut items, |a, b| a.cmp(b));
        assert_eq!(items, (0..100).collect::<Vec<_>>());
    }
}
