//! The label met last is reported first; every jump to it is reported with it.

mod common;
use common::{offset_of, parse};

const LABEL_NOT_DEFINED: u32 = 0x9ca4;

#[test]
fn labels_are_reported_from_the_last_one_met_to_the_first() {
    let src = "Sub S()\nGoTo Aaa\nGoTo Bbb\nGoTo Ccc\nGoTo Aaa\nBbb:\nEnd Sub\n";
    let p = parse(src);
    assert_eq!(
        p.found,
        vec![
            (LABEL_NOT_DEFINED, offset_of(src, "Ccc", 0), 3),
            (LABEL_NOT_DEFINED, offset_of(src, "Aaa", 0), 3),
            (LABEL_NOT_DEFINED, offset_of(src, "Aaa", 1), 3),
        ]
    );
}
