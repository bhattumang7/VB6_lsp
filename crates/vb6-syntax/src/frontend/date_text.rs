//! Dates and times written as text: what stands between the `#` marks of a date literal, or in
//! a string that is used as a date.
//!
//! The text is read as English (United States) whatever the module's language is. It holds at
//! most one date and one time, in either order. A date is two or three numbers, or a month's
//! name with one or two numbers; a time is an hour with an AM/PM designator, or an hour and
//! minutes with or without seconds. The words and numbers are read one by one, and each moves
//! the reading from one [`State`] to the next.

/// The most characters a number or a word of a date may have.
const LONGEST_WORD: usize = 31;

/// The last year that a year of two digits can stand for: 0-49 are 2000-2049, 50-99 are
/// 1950-1999.
const LAST_SHORT_YEAR: i32 = 2049;

/// The days from 1 March 0000 to 30 December 1899, the day that counts as zero.
const DAY_ZERO: i32 = 693_899;

const MONTH_NAMES: [&str; 12] = [
    "january", "february", "march", "april", "may", "june",
    "july", "august", "september", "october", "november", "december",
];

/// The Date value of `text`: days since 30 December 1899, with the time of day as the fraction.
/// `None` when the text is no date or time.
///
/// A date without a year takes the year of the system clock.
pub fn date_in_text(text: &str) -> Option<f64> {
    let text: Vec<char> = text.chars().collect();
    Reader::new(&text).read()
}

// ── Words and numbers ─────────────────────────────────────────────────────────

/// An AM/PM designator.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum Meridiem {
    Am,
    Pm,
}

/// What follows a number or a month's name.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum After {
    /// Nothing: the text ends.
    End,
    /// Blanks, with none of the others behind them.
    Blank,
    /// `/`, `-` or `,`.
    DateSeparator,
    /// `:` or `.`.
    TimeSeparator,
    Meridiem(Meridiem),
}

/// A number or a month's name, together with what follows it.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum Token {
    End,
    Number(i32, After),
    Month(i32, After),
}

fn is_blank(c: char) -> bool {
    c.is_whitespace()
}

/// A raised digit counts as a digit, although no number can be read from it.
fn is_digit(c: char) -> bool {
    c.is_ascii_digit() || matches!(c, '²' | '³' | '¹')
}

/// Accented letters are letters too; the accents that stand alone (`ˆ`) are not.
fn is_letter(c: char) -> bool {
    c.is_alphabetic() && !('\u{2B9}'..='\u{2CF}').contains(&c)
}

/// The designator that `text` starts with, and how many characters it takes: `AM` or `PM`
/// whatever follows, or an `A` or `P` that no letter follows.
fn leading_meridiem(text: &[char]) -> Option<(Meridiem, usize)> {
    let meridiem = match text.first()?.to_ascii_lowercase() {
        'a' => Meridiem::Am,
        'p' => Meridiem::Pm,
        _ => return None,
    };
    match text.get(1) {
        Some('m' | 'M') => Some((meridiem, 2)),
        Some(&c) if is_letter(c) => None,
        _ => Some((meridiem, 1)),
    }
}

/// The month that `word` names: any beginning of its name of at least three letters.
fn month_of(word: &[char]) -> Option<i32> {
    if word.len() < 3 {
        return None;
    }
    let word: String = word.iter().map(char::to_ascii_lowercase).collect();
    (1..).zip(MONTH_NAMES).find(|(_, name)| name.starts_with(&word)).map(|(month, _)| month)
}

/// The value of a run of digits, which a Long must be able to hold.
fn number_of(digits: &[char]) -> Option<i32> {
    digits.iter().collect::<String>().parse().ok()
}

// ── The reading ───────────────────────────────────────────────────────────────

/// What has been read of the date or time that is not complete yet.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum State {
    /// Nothing: a date, a time or the end of the text may come.
    Start,
    /// One number of a date.
    One,
    /// Two numbers, and blanks after them: they may be the whole date.
    Two,
    /// Two numbers and a date separator: a third part must come.
    TwoAndSeparator,
    /// A month's name.
    Month,
    /// A month's name and a number, which may be the whole date.
    MonthAndNumber,
    /// A month's name, a number and a date separator: a second number must come.
    MonthNumberAndSeparator,
    /// An hour and a time separator.
    Hour,
    /// An hour, the minutes and a time separator.
    HourAndMinute,
}

struct Reader<'a> {
    text: &'a [char],
    at: usize,
    /// The designator that waits for a time.
    meridiem: Option<Meridiem>,
    /// The numbers and the month's name of the date or time that is not complete yet.
    numbers: Vec<i32>,
    month: Option<i32>,
    /// Year, month and day.
    date: Option<(i32, i32, i32)>,
    /// Hour, minute and second.
    time: Option<(i32, i32, i32)>,
}

impl<'a> Reader<'a> {
    fn new(text: &'a [char]) -> Self {
        Reader { text, at: 0, meridiem: None, numbers: Vec::new(), month: None, date: None, time: None }
    }

    fn read(mut self) -> Option<f64> {
        let mut state = State::Start;
        loop {
            let token = self.next_token()?;
            if (state, token) == (State::Start, Token::End) {
                return self.serial();
            }
            state = self.step(state, token)?;
        }
    }

    // Tokens

    fn peek(&self) -> Option<char> {
        self.text.get(self.at).copied()
    }

    /// Steps over the characters that `wanted` holds for, and returns them.
    fn take_while(&mut self, wanted: impl Fn(char) -> bool) -> &'a [char] {
        let start = self.at;
        while self.peek().is_some_and(&wanted) {
            self.at += 1;
        }
        &self.text[start..self.at]
    }

    /// The next number or month's name. `None` for a character or a word that has no place in
    /// a date.
    fn next_token(&mut self) -> Option<Token> {
        self.take_while(is_blank);
        let Some(c) = self.peek() else { return Some(Token::End) };
        if is_letter(c) {
            let word = self.take_while(|c| is_letter(c) || is_digit(c));
            if word.len() > LONGEST_WORD {
                return None;
            }
            // One period may be written straight after a word.
            if self.peek() == Some('.') {
                self.at += 1;
            }
            if let Some(month) = month_of(word) {
                return Some(Token::Month(month, self.after()?));
            }
            // Any other word is a designator in front of a number. Only its beginning counts.
            let (meridiem, _) = leading_meridiem(word)?;
            self.take_while(is_blank);
            self.meridiem = Some(meridiem);
        }
        let digits = self.take_while(is_digit);
        if digits.len() > LONGEST_WORD {
            return None;
        }
        Some(Token::Number(number_of(digits)?, self.after()?))
    }

    /// Reads what follows a number or a month's name. `None` when something else is written
    /// straight after it.
    fn after(&mut self) -> Option<After> {
        let blanks = !self.take_while(is_blank).is_empty();
        let Some(c) = self.peek() else { return Some(After::End) };
        if let Some((meridiem, len)) = leading_meridiem(&self.text[self.at..]) {
            self.at += len;
            return Some(After::Meridiem(meridiem));
        }
        let separator = match c {
            '/' | '-' | ',' => After::DateSeparator,
            ':' | '.' => After::TimeSeparator,
            _ => return blanks.then_some(After::Blank),
        };
        self.at += 1;
        Some(separator)
    }

    // States

    /// The state after `token`, or `None` when it cannot stand there.
    fn step(&mut self, state: State, token: Token) -> Option<State> {
        match token {
            Token::End => match state {
                State::Two | State::MonthAndNumber => self.end_date(),
                _ => None,
            },
            Token::Month(month, after) => {
                self.month = Some(month);
                match (state, after) {
                    (State::Start, After::Blank | After::DateSeparator) => Some(State::Month),
                    (State::One, After::End | After::Blank) => Some(State::MonthAndNumber),
                    (State::One, After::DateSeparator) => Some(State::MonthNumberAndSeparator),
                    (State::Two | State::TwoAndSeparator, After::End | After::Blank) => self.end_date(),
                    _ => None,
                }
            }
            Token::Number(number, after) => self.step_number(state, number, after),
        }
    }

    fn step_number(&mut self, state: State, number: i32, after: After) -> Option<State> {
        let begins_time = matches!(after, After::Meridiem(_) | After::TimeSeparator);
        if begins_time && matches!(state, State::Two | State::MonthAndNumber) {
            // The number is the hour, and what was read before it is the whole date. A
            // designator in front of that date is forgotten.
            self.end_date()?;
            self.meridiem = None;
            return self.step_number(State::Start, number, after);
        }
        self.numbers.push(number);
        if let After::Meridiem(meridiem) = after {
            self.meridiem = Some(meridiem);
        }
        match (state, after) {
            (State::Start, After::Meridiem(_)) => self.end_time(),
            (State::Start, After::TimeSeparator) => Some(State::Hour),
            (State::Hour, After::TimeSeparator) => Some(State::HourAndMinute),
            (State::Hour | State::HourAndMinute, After::End | After::Blank | After::Meridiem(_)) => self.end_time(),

            (State::Start, After::Blank | After::DateSeparator) => Some(State::One),
            (State::One, After::End) => self.end_date(),
            (State::One, After::Blank) => Some(State::Two),
            (State::One, After::DateSeparator) => Some(State::TwoAndSeparator),
            (State::Two | State::TwoAndSeparator, After::End | After::Blank) => self.end_date(),

            (State::Month, After::End | After::Blank) => Some(State::MonthAndNumber),
            (State::Month, After::DateSeparator) => Some(State::MonthNumberAndSeparator),
            (State::MonthAndNumber | State::MonthNumberAndSeparator, After::End | After::Blank) => self.end_date(),
            _ => None,
        }
    }

    /// Completes the date with the parts read so far.
    fn end_date(&mut self) -> Option<State> {
        if self.date.is_some() {
            return None;
        }
        self.date = Some(match (self.month.take(), self.numbers.as_slice()) {
            (None, &[a, b]) => date_of_two_numbers(a, b)?,
            (None, &[a, b, c]) => date_of_three_numbers(a, b, c)?,
            (Some(month), &[a]) => date_of_month_and_number(month, a),
            (Some(month), &[a, b]) => date_of_month_and_two_numbers(month, a, b)?,
            _ => return None,
        });
        self.numbers.clear();
        Some(State::Start)
    }

    /// Completes the time with the numbers read so far, and uses the designator up.
    fn end_time(&mut self) -> Option<State> {
        if self.time.is_some() {
            return None;
        }
        let part = |i: usize| self.numbers.get(i).map_or(0, |&n| low_word(n));
        self.time = Some((hour_with(self.meridiem.take(), part(0)), part(1), part(2)));
        self.numbers.clear();
        Some(State::Start)
    }

    /// The value of the date and the time once all the text is read.
    fn serial(self) -> Option<f64> {
        if self.date.is_none() && self.time.is_none() {
            return None;
        }
        let days = match self.date {
            Some((year, month, day)) => day_number(full_year(year)?, month, day),
            None => 0,
        };
        let (hour, minute, second) = match self.time {
            // One more designator may stand between the time and the date: it shifts the hour again.
            Some((hour, minute, second)) => (hour_with(self.meridiem, hour), minute, second),
            // A designator in front of a date alone has no hour to shift.
            None => (0, 0, 0),
        };
        if !(0..=23).contains(&hour) || !(0..=59).contains(&minute) || !(0..=59).contains(&second) {
            return None;
        }
        let time = f64::from((hour * 60 + minute) * 60 + second) / 86400.0;
        // Before day zero the time of day still counts away from zero.
        Some(f64::from(days) + if days < 0 { -time } else { time })
    }
}

/// The hour that `hour` is with a designator: 12 AM is 0, and PM adds twelve hours to an hour
/// before 12. Any other hour stands as it is written.
fn hour_with(meridiem: Option<Meridiem>, hour: i32) -> i32 {
    match meridiem {
        Some(Meridiem::Am) if hour == 12 => 0,
        Some(Meridiem::Pm) if hour < 12 => hour + 12,
        _ => hour,
    }
}

// ── The parts of a date ───────────────────────────────────────────────────────

/// Two numbers: month and day, or day and month, of the current year; or else a month with a
/// year on either side of it, which is the first of that month.
fn date_of_two_numbers(a: i32, b: i32) -> Option<(i32, i32, i32)> {
    let this_year = current_year();
    if is_month(a) && has_day(this_year, a, b) {
        Some((this_year, a, b))
    } else if is_month(b) && has_day(this_year, b, a) {
        Some((this_year, b, a))
    } else if is_month(a) {
        Some((expand_year(b), a, 1))
    } else if is_month(b) {
        Some((expand_year(a), b, 1))
    } else {
        None
    }
}

/// Three numbers: month, day and year, or else year, month and day, or else day, month and year.
fn date_of_three_numbers(a: i32, b: i32, c: i32) -> Option<(i32, i32, i32)> {
    [(expand_year(c), a, b), (expand_year(a), b, c), (expand_year(c), b, a)]
        .into_iter()
        .find(|&(year, month, day)| is_month(month) && has_day(year, month, day))
}

/// A month's name and a number: a day of the current year, or else the year.
fn date_of_month_and_number(month: i32, a: i32) -> (i32, i32, i32) {
    let this_year = current_year();
    if has_day(this_year, month, a) {
        (this_year, month, a)
    } else {
        (expand_year(a), month, 1)
    }
}

/// A month's name and two numbers: day and year, or else year and day.
fn date_of_month_and_two_numbers(month: i32, a: i32, b: i32) -> Option<(i32, i32, i32)> {
    [(expand_year(b), month, a), (expand_year(a), month, b)]
        .into_iter()
        .find(|&(year, month, day)| has_day(year, month, day))
}

fn is_month(number: i32) -> bool {
    (1..=12).contains(&number)
}

/// Whether `month` has a day `day` in `year`. The year may be any Integer here: a year that no
/// date can have is refused only once a reading of the numbers is chosen.
fn has_day(year: i32, month: i32, day: i32) -> bool {
    i16::try_from(year).is_ok() && (1..=days_in_month(year, month)).contains(&day)
}

fn days_in_month(year: i32, month: i32) -> i32 {
    match month {
        2 if year % 4 == 0 && (year % 100 != 0 || year % 400 == 0) => 29,
        2 => 28,
        4 | 6 | 9 | 11 => 30,
        _ => 31,
    }
}

/// The year that `year` stands for: up to 99, one of the hundred years that end with
/// [`LAST_SHORT_YEAR`], however many zeros are written before it.
fn expand_year(year: i32) -> i32 {
    if year > 99 {
        return year;
    }
    let century = LAST_SHORT_YEAR / 100 * 100;
    if year <= LAST_SHORT_YEAR % 100 { year + century } else { year + century - 100 }
}

/// The year of a finished date. Only the low 16 bits of the number count, as an Integer, and a
/// year that they leave below 100 is expanded once more; the result must lie in 100-9999.
fn full_year(year: i32) -> Option<i32> {
    let year = expand_year(low_word(year));
    (100..=9999).contains(&year).then_some(year)
}

/// The low 16 bits of a number, as an Integer.
fn low_word(number: i32) -> i32 {
    i32::from(number as i16)
}

/// The days from 30 December 1899 to the given day.
fn day_number(year: i32, month: i32, day: i32) -> i32 {
    // The year is counted from March, so that the day a leap year adds is its last.
    let (year, month) = if month > 2 { (year, month - 3) } else { (year - 1, month + 9) };
    let days_before_month = (153 * month + 2) / 5;
    year * 365 + year / 4 - year / 100 + year / 400 + days_before_month + day - 1 - DAY_ZERO
}

// ── The clock ─────────────────────────────────────────────────────────────────

/// The year it is now, in local time: a date written without a year takes it.
#[cfg(windows)]
pub fn current_year() -> i32 {
    #[link(name = "kernel32")]
    extern "system" {
        #[link_name = "GetLocalTime"]
        fn get_local_time(fields: *mut u16);
    }
    // Year, month, day of the week, day, hour, minute, second and milliseconds.
    let mut fields = [0u16; 8];
    // SAFETY: the call writes these eight 16-bit fields and nothing else.
    unsafe { get_local_time(fields.as_mut_ptr()) };
    i32::from(fields[0])
}

/// The year it is now, in local time: a date written without a year takes it.
#[cfg(all(unix, target_pointer_width = "64"))]
pub fn current_year() -> i32 {
    extern "C" {
        fn localtime_r(seconds: *const i64, fields: *mut i32) -> *mut i32;
    }
    let seconds = seconds_since_1970();
    // The fields start with nine 32-bit numbers, of which the sixth is the year since 1900; the
    // systems add up to 20 bytes to them. The buffer is larger, and aligned for a pointer.
    let mut fields = [0u64; 16];
    let start = fields.as_mut_ptr().cast::<i32>();
    // SAFETY: both pointers are valid for the call, and the sixth number lies in the buffer.
    unsafe {
        if localtime_r(&seconds, start).is_null() {
            year_of_utc(seconds)
        } else {
            1900 + *start.add(5)
        }
    }
}

/// The year it is now: a date written without a year takes it. The standard library knows no
/// time zone here, so it is the year in UTC, which differs from the local one for some hours
/// around New Year.
#[cfg(not(any(windows, all(unix, target_pointer_width = "64"))))]
pub fn current_year() -> i32 {
    year_of_utc(seconds_since_1970())
}

#[cfg(not(windows))]
fn seconds_since_1970() -> i64 {
    std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map_or(0, |since| since.as_secs() as i64)
}

#[cfg(not(windows))]
fn year_of_utc(seconds: i64) -> i32 {
    // 1 January 1970 is day 25569.
    let today = (seconds / 86400) as i32 + 25_569;
    // The estimate is never too late, and at most a year or so too early.
    let mut year = 1970 + (seconds / (366 * 86400)) as i32;
    while day_number(year + 1, 1, 1) <= today {
        year += 1;
    }
    year
}
