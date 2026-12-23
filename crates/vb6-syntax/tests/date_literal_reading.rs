//! How the parts of a date are told apart: which readings of its numbers are tried and in what
//! order, what may follow what, and what becomes of numbers of any size.

mod common;
use common::parse;
use vb6_syntax::frontend::ast::{AstLit, ExprNode};
use vb6_syntax::frontend::date_text::{current_year, date_in_text};

const EXPECTED: u32 = 0x9c6f;

/// The value of `text` as a date literal, which must be the one it has as the text of a string.
fn date(text: &str) -> Option<f64> {
    let value = date_in_text(text);
    let p = parse(&format!("Sub S()\n x = #{text}#\nEnd Sub\n"));
    let statement = p.proc_body(0).first().map(|n| p.node(*n));
    let literal = match statement {
        Some(ExprNode::Assign { value, .. }) if p.found.is_empty() => match p.node(*value) {
            ExprNode::Literal { lit: AstLit::Date(d) } => Some(*d),
            _ => None,
        },
        _ => None,
    };
    assert_eq!(literal, value, "{text}");
    value
}

fn time(hour: u32, minute: u32, second: u32) -> f64 {
    f64::from(hour * 3600 + minute * 60 + second) / 86400.0
}

/// The value of a day of the current year.
fn this_year(month: i32, day: i32) -> f64 {
    date(&format!("{month}/{day}/{}", current_year())).expect("a day of the year")
}

fn all(texts: &[&str], expected: Option<f64>) {
    for text in texts {
        assert_eq!(date(text), expected, "{text}");
    }
}

const JAN_1_2000: f64 = 36526.0;
const JAN_2_2000: f64 = 36527.0;

#[test]
fn three_numbers_are_month_day_year_then_year_month_day_then_day_month_year() {
    // 3 February 2001, not another order: the first reading that is a day wins.
    assert_eq!(date("2/3/1"), Some(36925.0));
    // 15 is no month: 2015-03-20, 2013-01-02, 2031-12-29.
    assert_eq!(date("15/3/20"), Some(42083.0));
    assert_eq!(date("13/1/2"), Some(41276.0));
    assert_eq!(date("31/12/29"), Some(48211.0));
    assert_eq!(date("32/1/2"), Some(48215.0));
    // 2 October 2030 and 1 February 2029.
    assert_eq!(date("30/10/2"), Some(47758.0));
    assert_eq!(date("29/2/1"), Some(47150.0));
    // The last number is no day of the month, so the first one is: 28 February 2030.
    assert_eq!(date("28/2/30"), Some(47542.0));
    assert_eq!(date("13/1/2000"), Some(36538.0));
    // 1999 has no 29 February, in either order of the day and the month.
    assert_eq!(date("2/29/1999"), None);
    assert_eq!(date("29/2/1999"), None);
}

#[test]
fn three_numbers_without_a_month_in_the_first_two_are_no_date() {
    all(&["13/13/20", "20/13/12", "0/0/0", "0/13/1", "31/31/12"], None);
}

#[test]
fn a_month_name_with_two_numbers_is_day_and_year_then_year_and_day() {
    assert_eq!(date("Feb 28 5"), Some(38411.0));
    // 30 is no day of February: 5 February 2030.
    all(&["Feb 30 5", "30 Feb 5", "30 5 Feb", "Feb-30-5"], Some(47519.0));
    // 2001 is no leap year: 1 February 2029.
    assert_eq!(date("Feb 29 1"), Some(47150.0));
    assert_eq!(date("Feb 29 4"), Some(38046.0));
    assert_eq!(date("Jan 0 5"), Some(36530.0));
    all(&["2000 Jan 5", "Jan/2000/5", "2000/Jan/5", "2000 5 Jan"], Some(36530.0));
    all(&["Jan 0 0", "Jan 32 32", "Feb 30 30"], None);
}

#[test]
fn zeros_in_front_of_a_number_do_not_make_it_a_year() {
    all(&["005/3", "05/03", "0000005/3"], Some(this_year(5, 3)));
    all(&["Jan 005", "005 Jan"], Some(this_year(1, 5)));
    // 1 May 2000 and 2 January 2020.
    assert_eq!(date("005/1/2000"), Some(36647.0));
    assert_eq!(date("001/002/00002020"), Some(43832.0));
}

#[test]
fn a_year_of_up_to_99_is_expanded_however_it_is_written() {
    all(&["1/1/50", "1/1/050", "1/1/0050"], Some(18264.0));
    all(&["1/1/49", "1/1/0049"], Some(54424.0));
    // 2 January 2000.
    all(&["0/1/2", "1/2/0", "1/2/00", "1/2/0000", "0000/1/2"], Some(JAN_2_2000));
    assert_eq!(date("1/1/99"), Some(36161.0));
    assert_eq!(date("1/1/100"), Some(-657434.0));
    assert_eq!(date("12/31/9999"), Some(2958465.0));
    assert_eq!(date("1/1/10000"), None);
}

#[test]
fn the_first_reading_that_is_a_day_stands_even_when_its_year_is_too_late() {
    // 1 January 12000 and 5 January 32767 are days, so no other reading is tried.
    all(&["1/1/12000", "Jan 5 32767", "13/1/12000"], None);
    // A year beyond the Integer range is no reading at all.
    all(&["1/2/67536", "Jan 5 67536"], None);
}

#[test]
fn a_year_with_a_month_alone_counts_in_the_integer_range() {
    // 67536 is 65536 more than 2000, and 65586 is 65536 more than 50.
    all(&["1/67536", "67536/1", "Jan 67536", "67536 Jan"], Some(JAN_1_2000));
    assert_eq!(date("1/65586"), Some(18264.0));
    assert_eq!(date("1/65585"), Some(54424.0));
    assert_eq!(date("131072/1"), Some(JAN_1_2000));
    // 65535 is -1, which is expanded to 1999; 63636 is -1900, which is expanded to 100.
    all(&["1/65535", "Jan 65535", "1/2147483647"], Some(36161.0));
    assert_eq!(date("1/63636"), Some(-657434.0));
    all(&["1/63635", "1/32767", "1/32768", "1/10000"], None);
}

#[test]
fn the_parts_of_a_time_count_in_the_integer_range() {
    assert_eq!(date("65539:04"), Some(time(3, 4, 0)));
    assert_eq!(date("3:65540"), Some(time(3, 4, 0)));
    assert_eq!(date("3:04:65541"), Some(time(3, 4, 5)));
    assert_eq!(date("65548 PM"), Some(0.5));
    // 65535 is -1, an hour before 12.
    assert_eq!(date("65535 PM"), Some(time(11, 0, 0)));
    all(&["65535 AM", "65535:00", "3:65535", "65560:00", "3:65596", "3:04:65596"], None);
}

#[test]
fn a_number_that_a_long_cannot_hold_is_refused() {
    all(&["1/2147483648", "2147483648:00", "Jan 4294969296", "1/99999999999999999999"], None);
}

#[test]
fn a_number_or_a_word_has_at_most_31_characters() {
    let number = |len: usize| format!("{}1:02", "0".repeat(len - 1));
    assert_eq!(date(&number(31)), Some(time(1, 2, 0)));
    assert_eq!(date(&number(32)), None);
    let word = |len: usize| format!("AM{} 3:04", "X".repeat(len - 2));
    assert_eq!(date(&word(31)), Some(time(3, 4, 0)));
    assert_eq!(date(&word(32)), None);
}

#[test]
fn two_numbers_are_a_day_of_this_year_when_it_has_that_day() {
    all(&["2/3", "2 3", "2,3"], Some(this_year(2, 3)));
    // In a year without 29 February it is February of 2029.
    let leap_day = date(&format!("2/29/{}", current_year()));
    all(&["2/29", "29/2", "Feb 29", "29 Feb"], leap_day.or(Some(47150.0)));
}

#[test]
fn a_blank_or_a_separator_stands_between_a_month_name_and_a_number() {
    for text in ["1Jan 2000", "Jan1 2000", "1 Jan2000", "Jan.1 2000", "1Jan", "Jan5"] {
        assert_eq!(date(text), None, "{text}");
    }
    all(&["1 Jan 2000", "Jan 1 2000", "Jan. 1 2000", "1/Jan/2000", "Jan,1,2000", "Jan./1/2000", "1 Jan. 2000"], Some(JAN_1_2000));
}

#[test]
fn a_text_that_is_no_date_leaves_the_mark_where_an_expression_belongs() {
    for text in ["1Jan 2000", "Jan1 2000", "AM Jan 1 2000", "Feb 30 2000", "1/63635"] {
        let p = parse(&format!("Sub S()\n x = #{text}#\nEnd Sub\n"));
        assert_eq!(p.found, vec![(EXPECTED, 13, 1)], "{text}");
        assert_eq!(p.messages, vec!["Expected: expression".to_string()], "{text}");
    }
}

#[test]
fn a_designator_that_opens_the_text_stands_in_front_of_a_number() {
    all(&["AM Jan 1 2000", "PM Jan 2000", "AM /1/2/2000", "AM", "PM ", "AM :1"], None);
    all(&["AM 1 Jan 2000", "PM 1 Jan 2000", "AM. 1/1/2000", "PM1 1/1/2000"], Some(JAN_1_2000));
    assert_eq!(date("PM. 3:04"), Some(time(15, 4, 0)));
    // The first number may not follow the designator directly: it would be part of the word.
    all(&["AM3:04", "PM3 4"], None);
}

#[test]
fn a_designator_in_front_of_a_whole_date_waits_for_the_time() {
    assert_eq!(date("PM 1/2/2000 3:04"), Some(JAN_2_2000 + time(15, 4, 0)));
    assert_eq!(date("PM 1 Jan 2000 3:04"), Some(JAN_1_2000 + time(15, 4, 0)));
    assert_eq!(date("PM 1/2/2000 3:04 AM"), Some(JAN_2_2000 + time(3, 4, 0)));
}

#[test]
fn a_designator_in_front_of_a_date_that_the_time_ends_is_forgotten() {
    // Only the hour shows that the date before it has two parts and no more.
    assert_eq!(date("PM 1/2 3:04"), Some(this_year(1, 2) + time(3, 4, 0)));
    assert_eq!(date("PM 1 Jan 3:04"), Some(this_year(1, 1) + time(3, 4, 0)));
    assert_eq!(date("PM 1/2 3 AM"), Some(this_year(1, 2) + time(3, 0, 0)));
    assert_eq!(date("PM 3:04 1/2"), Some(this_year(1, 2) + time(15, 4, 0)));
}

#[test]
fn a_time_ends_a_date_of_two_parts() {
    assert_eq!(date("2/3 4 PM"), Some(this_year(2, 3) + time(16, 0, 0)));
    assert_eq!(date("Jan 2 3 PM"), Some(this_year(1, 2) + time(15, 0, 0)));
    assert_eq!(date("5 2000 3:04"), Some(36647.0 + time(3, 4, 0)));
    assert_eq!(date("Jan 2000 3:04:05"), Some(JAN_1_2000 + time(3, 4, 5)));
    all(&["5 3 4 PM 1", "13 13 3:04", "4 PM 5", "Jan 3:04", "Jan 3 PM"], None);
}

#[test]
fn a_period_has_no_place_after_a_designator_or_twice_after_a_month() {
    all(&["3:04 AM.", "3:04p.", "3 A.M.", "Jan.. 1 2000", "Jan . 1 2000", "Jan .1 2000", "Jan:1 2000"], None);
}

#[test]
fn a_date_may_follow_a_designator_directly() {
    assert_eq!(date("3AM2/3"), Some(this_year(2, 3) + time(3, 0, 0)));
    assert_eq!(date("1:00PM1/2/2000"), Some(JAN_2_2000 + time(13, 0, 0)));
    assert_eq!(date("1:00P1/2/2000"), Some(JAN_2_2000 + time(13, 0, 0)));
    assert_eq!(date("1:00PMJan 2 2000"), Some(JAN_2_2000 + time(13, 0, 0)));
}

#[test]
fn blanks_may_stand_around_the_separators_of_a_time() {
    all(&["1. 2", "1 .2", "1 . 2", "1: 2", "1 : 2", "1.2"], Some(time(1, 2, 0)));
    all(&["1. 2. 3", "1 : 2 . 3", "1.2:3"], Some(time(1, 2, 3)));
    all(&["1:", "1.", "1:2:", "1:2.", ":1", ".5", "1:2:3:4", "1:/2"], None);
}

#[test]
fn a_text_holds_one_date_and_one_time() {
    all(&["1/2/2000 1/2/2000", "1/2 1/2/2000", "3:04 3:04", "3 PM 4 PM", "1/2/2000 3:04 1/2", "3:04 1/2 3:04", "", " ", "\t"], None);
    all(&["1/2/2000 ", " 1/2/2000", "  1/2/2000  "], Some(JAN_2_2000));
}

#[test]
fn before_day_zero_the_time_is_taken_away() {
    assert_eq!(date("12/29/1899 6:00"), Some(-1.25));
    assert_eq!(date("12/29/1899"), Some(-1.0));
    assert_eq!(date("12/30/1899 6:00"), Some(0.25));
    assert_eq!(date("1/1/100 23:59:59"), Some(-657434.0 - time(23, 59, 59)));
    assert_eq!(date("12/31/9999 23:59:59"), Some(2958465.0 + time(23, 59, 59)));
}

#[test]
fn a_wrong_time_spoils_the_date() {
    all(&["1/2/2000 24:00", "1/2/2000 3:60", "1/2/2000 3:04:60", "24 PM 1/2/2000", "24 AM"], None);
}

#[test]
fn day_numbers_across_leap_years() {
    for (text, serial) in [
        ("2/28/1900", 60.0),
        ("3/1/1900", 61.0),
        ("2/29/2000", 36585.0),
        ("3/1/2000", 36586.0),
        ("2/29/400", -547803.0),
        ("12/31/1999", 36525.0),
    ] {
        assert_eq!(date(text), Some(serial), "{text}");
    }
    all(&["2/29/1900", "2/29/2100", "2/29/2023"], None);
}
