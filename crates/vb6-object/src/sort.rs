//! The unstable quicksort whose treatment of equal elements decides the layout of the object.

use std::cmp::Ordering;

/// Partitions of this size or smaller are selection sorted.
const SMALL: usize = 8;

/// Sorts in place; elements that compare equal end up where the partitioning leaves them.
pub fn sort_by<T>(items: &mut [T], compare: impl Fn(&T, &T) -> Ordering) {
    if items.len() < 2 {
        return;
    }
    let mut pending = vec![(0, items.len() - 1)];
    while let Some((lo, mut hi)) = pending.pop() {
        let size = hi - lo + 1;
        if size <= SMALL {
            while hi > lo {
                let mut max = lo;
                for i in lo + 1..=hi {
                    if compare(&items[i], &items[max]) == Ordering::Greater {
                        max = i;
                    }
                }
                items.swap(max, hi);
                hi -= 1;
            }
            continue;
        }
        items.swap(lo + size / 2, lo);
        let mut low = lo;
        let mut high = hi + 1;
        loop {
            loop {
                low += 1;
                if low > hi || compare(&items[low], &items[lo]) == Ordering::Greater {
                    break;
                }
            }
            loop {
                high -= 1;
                if high <= lo || compare(&items[high], &items[lo]) == Ordering::Less {
                    break;
                }
            }
            if high < low {
                break;
            }
            items.swap(low, high);
        }
        items.swap(lo, high);
        // The larger part is put aside first so that the smaller one is sorted next.
        let left = (lo + 1 < high).then(|| (lo, high - 1));
        let right = (low < hi).then_some((low, hi));
        if high as isize - 1 - lo as isize >= hi as isize - low as isize {
            pending.extend(left);
            pending.extend(right);
        } else {
            pending.extend(right);
            pending.extend(left);
        }
    }
}

#[cfg(test)]
#[path = "tests/sort.rs"]
mod tests;
