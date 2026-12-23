//! The text of a Date, as a conversion to text writes it: `1/31/2000`, `4:05:06 PM` or both.

/// The first number above the last day that has a date, and the last one below the first.
const ABOVE_LAST_DAY: f64 = 2_958_466.0;
const BELOW_FIRST_DAY: f64 = -657_435.0;
/// The last day that has a date: 31 December 9999.
const LAST_DAY: f64 = 2_958_465.0;
const SECONDS_PER_DAY: f64 = 86_400.0;
const HALF_SECOND: f64 = 0.5 / SECONDS_PER_DAY;

/// The text of the Date `value`: the date alone at midnight, the time alone on day zero
/// (30 December 1899), otherwise both. `None` for a number that no date has.
pub fn text_of_date(value: f64) -> Option<String> {
    if value.is_nan() || value >= ABOVE_LAST_DAY || value <= BELOW_FIRST_DAY {
        return None;
    }
    let value = to_the_second(value);
    let day = value.trunc();
    // Before day zero too, the time of day is counted forwards.
    let seconds = ((value.abs() - day.abs()) * SECONDS_PER_DAY) as i64;
    let time = time_text(seconds);
    if day == 0.0 {
        return Some(time);
    }
    let (year, month, day) = calendar_date(day as i64);
    Some(if seconds == 0 { format!("{month}/{day}/{year}") } else { format!("{month}/{day}/{year} {time}") })
}

/// The value half a second later, unless that is past the last day.
fn to_the_second(value: f64) -> f64 {
    let rounded = if value > 0.0 {
        value + HALF_SECOND
    } else {
        // The fraction grows away from zero, and past midnight the next day begins.
        let later = value - HALF_SECOND;
        if later.ceil() == value.ceil() { later } else { later.ceil() + 2.0 }
    };
    if (BELOW_FIRST_DAY..=LAST_DAY).contains(&rounded) { rounded } else { value }
}

fn time_text(seconds: i64) -> String {
    let (hour, minute, second) = (seconds / 3_600, seconds / 60 % 60, seconds % 60);
    let half = if hour < 12 { "AM" } else { "PM" };
    let hour = match hour % 12 {
        0 => 12,
        hour => hour,
    };
    format!("{hour}:{minute:02}:{second:02} {half}")
}

/// Year, month and day of a day number, counted from 30 December 1899.
fn calendar_date(day: i64) -> (i64, i64, i64) {
    // Counted from 1 March of the year 0, a year ends with its leap day.
    let days = day + 693_899;
    let era = days.div_euclid(146_097);
    let day_of_era = days.rem_euclid(146_097);
    let year_of_era = (day_of_era - day_of_era / 1_460 + day_of_era / 36_524 - day_of_era / 146_096) / 365;
    let day_of_year = day_of_era - (365 * year_of_era + year_of_era / 4 - year_of_era / 100);
    let shifted_month = (5 * day_of_year + 2) / 153;
    let day = day_of_year - (153 * shifted_month + 2) / 5 + 1;
    let month = if shifted_month < 10 { shifted_month + 3 } else { shifted_month - 9 };
    let year = year_of_era + era * 400 + i64::from(month <= 2);
    (year, month, day)
}
