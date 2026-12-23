//! `Like` where case does not count: `?`, `*`, `#`, `[list]` and `[!list]`.
//!
//! The pattern is matched from left to right up to its first `*`. What follows the `*` is read
//! as a whole first, so an error in it is found whatever the text is; before the `*` an error is
//! found only when the matching gets that far.
//!
//! The letters that join two others (`æ`, `œ`, `þ`, `ß`) match the two letters and are matched
//! by them. In a list such a letter stands for the pair, and in a range for itself.

/// A list without its closing bracket, or a range that runs backwards.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct InvalidPattern;

/// Whether `text` matches `pattern`, ignoring case.
pub fn like_ignoring_case(text: &str, pattern: &str) -> Result<bool, InvalidPattern> {
    Match { text: Folded::of(text), pattern: Folded::of(pattern), text_pair: 0, pattern_pair: 0 }.run()
}

/// The letters that a letter joins, and that letter.
const JOINED: [([char; 2], char); 4] =
    [(['a', 'e'], '\u{E6}'), (['o', 'e'], '\u{153}'), (['t', 'h'], '\u{FE}'), (['s', 's'], '\u{DF}')];

/// Text in lower case, each joined letter replaced by its two letters.
struct Folded {
    chars: Vec<char>,
    /// Where the two letters of a joined letter stand, and which of [`JOINED`] it is.
    pairs: Vec<(usize, usize)>,
}

impl Folded {
    fn of(text: &str) -> Folded {
        let mut folded = Folded { chars: Vec::with_capacity(text.len()), pairs: Vec::new() };
        for c in text.chars() {
            // The characters of a module have a lower case of one character.
            let c = c.to_lowercase().next().unwrap_or(c);
            match JOINED.iter().position(|(_, joined)| *joined == c) {
                Some(which) => {
                    folded.pairs.push((folded.chars.len(), which));
                    folded.chars.extend(JOINED[which].0);
                }
                None => folded.chars.push(c),
            }
        }
        folded
    }

    fn len(&self) -> usize {
        self.chars.len()
    }

    /// The character at `i`; past the end there is the character of number zero.
    fn at(&self, i: usize) -> char {
        self.chars.get(i).copied().unwrap_or('\0')
    }

    /// The first of the pairs from `from` on that does not stand before `at`.
    fn pair_from(&self, mut from: usize, at: usize) -> usize {
        while self.pairs.get(from).is_some_and(|(place, _)| *place < at) {
            from += 1;
        }
        from
    }

    /// The joined letter whose two letters stand at `at`, if pair number `pair` is there.
    fn joined_at(&self, pair: usize, at: usize) -> Option<usize> {
        self.pairs.get(pair).filter(|(place, _)| *place == at).map(|(_, which)| *which)
    }
}

/// What reading a list against one character of the text found.
enum Listed {
    /// The character is refused.
    No,
    /// The character is matched; the matching goes on at these places of text and pattern.
    Yes { text: usize, pattern: usize },
}

struct Match {
    text: Folded,
    pattern: Folded,
    /// How many of the pairs of the text and of the pattern have been passed.
    text_pair: usize,
    pattern_pair: usize,
}

impl Match {
    fn run(mut self) -> Result<bool, InvalidPattern> {
        let (mut t, mut p) = (0, 0);
        while p < self.pattern.len() {
            if t == self.text.len() {
                return Ok(self.rest_matches_nothing(p));
            }
            match self.pattern.at(p) {
                '*' if p + 1 == self.pattern.len() => return Ok(true),
                '*' => {
                    let parts = self.parts_from(p)?;
                    return Ok(Search { text: &self.text, text_pair: self.text_pair, parts }.run(t));
                }
                '#' if !self.text.at(t).is_ascii_digit() => return Ok(false),
                '#' => {}
                '?' => {
                    self.text_pair = self.text.pair_from(self.text_pair, t);
                    if self.text.joined_at(self.text_pair, t).is_some() {
                        t += 1;
                    }
                }
                '[' if self.pattern.at(p + 1) == ']' => {
                    // An empty list matches nothing, and takes nothing.
                    p += 2;
                    continue;
                }
                '[' => match self.listed(t, p)? {
                    Listed::No => return Ok(false),
                    Listed::Yes { text, pattern } => (t, p) = (text, pattern),
                },
                c if c != self.text.at(t) => return Ok(false),
                _ => {}
            }
            t += 1;
            p += 1;
        }
        Ok(t == self.text.len())
    }

    /// Whether the pattern from `p` on matches no text at all.
    fn rest_matches_nothing(&self, mut p: usize) -> bool {
        while p < self.pattern.len() {
            match (self.pattern.at(p), self.pattern.at(p + 1)) {
                ('*', _) => p += 1,
                ('[', ']') => p += 2,
                _ => return false,
            }
        }
        true
    }

    /// Matches the list that begins at `p` with the text at `t`. The places given back are
    /// those of the last character matched and of the closing bracket.
    fn listed(&mut self, t: usize, p: usize) -> Result<Listed, InvalidPattern> {
        let negated = self.pattern.at(p + 1) == '!';
        let first = if negated { p + 2 } else { p + 1 };
        if self.pattern.at(first) == ']' {
            // `[!]` is the character `!`.
            return Ok(if self.text.at(t) == '!' { Listed::Yes { text: t, pattern: first } } else { Listed::No });
        }
        self.pattern_pair = self.pattern.pair_from(self.pattern_pair, first);
        let mut p = first;
        loop {
            if p >= self.pattern.len() {
                return Err(InvalidPattern);
            }
            if self.pattern.at(p) == ']' {
                return Ok(if negated { Listed::Yes { text: t, pattern: p } } else { Listed::No });
            }
            let (found, text, last) = self.list_item(t, p)?;
            p = last;
            if found {
                if negated {
                    return Ok(Listed::No);
                }
                let close = (p + 1..self.pattern.len()).find(|i| self.pattern.at(*i) == ']').ok_or(InvalidPattern)?;
                return Ok(Listed::Yes { text, pattern: close });
            }
            p += 1;
        }
    }

    /// One item of a list, a character or a range: whether it matches the text at `t`, the place
    /// of the last character of the text it matched, and the place where the item ends.
    fn list_item(&mut self, t: usize, mut p: usize) -> Result<(bool, usize, usize), InvalidPattern> {
        let c = self.text.at(t);
        let mut low = self.pattern.at(p);
        if let Some(which) = self.pattern.joined_at(self.pattern_pair, p) {
            self.pattern_pair += 1;
            p += 1;
            if self.is_pair(t, which) {
                return Ok((true, t + 1, p));
            }
            low = JOINED[which].1;
        }
        if self.pattern.at(p + 1) != '-' || self.pattern.at(p + 2) == ']' {
            return Ok((low == c, t, p));
        }
        p += 2;
        let mut high = self.pattern.at(p);
        if let Some(which) = self.pattern.joined_at(self.pattern_pair, p) {
            self.pattern_pair += 1;
            p += 1;
            if self.is_pair(t, which) {
                return Ok((true, t + 1, p));
            }
            high = JOINED[which].1;
        }
        if high < low {
            return Err(InvalidPattern);
        }
        Ok((low <= c && c <= high, t, p))
    }

    /// Whether the two letters of a joined letter stand at `t`.
    fn is_pair(&self, t: usize, which: usize) -> bool {
        [self.text.at(t), self.text.at(t + 1)] == JOINED[which].0
    }

    /// The parts of the pattern from its first `*`, at `p`, on.
    fn parts_from(&mut self, mut p: usize) -> Result<Vec<Part>, InvalidPattern> {
        let mut parts: Vec<Part> = Vec::new();
        // An empty list builds no part, but ends the one before it.
        let mut joins = false;
        while p < self.pattern.len() {
            let kind = match self.pattern.at(p) {
                '*' => PartKind::Star,
                '#' => PartKind::Digits,
                '?' => PartKind::Any,
                '[' if self.pattern.at(p + 1) == ']' => {
                    joins = false;
                    p += 2;
                    continue;
                }
                '[' => {
                    let (list, close) = self.list_from(p)?;
                    parts.push(Part { kind: PartKind::List(list), length: 1, limit: 0, start: 0 });
                    joins = false;
                    p = close + 1;
                    continue;
                }
                c => PartKind::Characters(vec![c]),
            };
            p += 1;
            let joined = joins && parts.last_mut().is_some_and(|last| last.joins(&kind));
            if !joined {
                let length = usize::from(!matches!(kind, PartKind::Star));
                parts.push(Part { kind, length, limit: 0, start: 0 });
            }
            joins = true;
        }
        parts.push(Part { kind: PartKind::End, length: 0, limit: 0, start: 0 });
        Ok(parts)
    }

    /// The list that begins at `p`, and the place of its closing bracket.
    fn list_from(&mut self, p: usize) -> Result<(List, usize), InvalidPattern> {
        let mut negated = self.pattern.at(p + 1) == '!';
        let mut first = if negated { p + 2 } else { p + 1 };
        if negated && self.pattern.at(first) == ']' {
            // `[!]` is the character `!`.
            negated = false;
            first = p + 1;
        }
        self.pattern_pair = self.pattern.pair_from(self.pattern_pair, first);
        let first_pair = self.pattern_pair;
        // Where a joined letter stands, its second place holds the letter itself.
        let mut items: Vec<char> = self.pattern.chars[first..].to_vec();
        let (mut low, mut high) = (self.pattern.at(first), self.pattern.at(first));
        let mut i = 0;
        loop {
            let Some(&c) = items.get(i) else { return Err(InvalidPattern) };
            if c == ']' {
                break;
            }
            low = low.min(c);
            let mut c = c;
            if let Some(which) = self.pattern.joined_at(self.pattern_pair, first + i) {
                self.pattern_pair += 1;
                c = JOINED[which].1;
                items[i + 1] = c;
            }
            let after = |items: &[char], n: usize| items.get(i + n).copied().unwrap_or('\0');
            if after(&items, 1) == '-' && after(&items, 2) != ']' {
                let mut end = after(&items, 2);
                let mut width = 2;
                if let Some(which) = self.pattern.joined_at(self.pattern_pair, first + i + 2) {
                    self.pattern_pair += 1;
                    low = low.min(end);
                    end = JOINED[which].1;
                    items[i + 3] = end;
                    width = 3;
                }
                if end <= c {
                    return Err(InvalidPattern);
                }
                high = high.max(end);
                i += width;
            } else {
                high = high.max(c);
            }
            i += 1;
        }
        items.truncate(i);
        let pairs = self.pattern.pairs[first_pair..self.pattern_pair].iter().map(|(at, which)| (at - first, *which)).collect();
        let list = List::of(negated, (low, high), &items, pairs)?;
        Ok((list, first + i))
    }
}

/// A list after the first `*` of a pattern.
struct List {
    negated: bool,
    /// The lowest and the highest character of the items: beyond them nothing is listed.
    bounds: (char, char),
    /// Which of [`JOINED`] are listed.
    joined: Vec<usize>,
    ranges: Vec<(char, char)>,
}

impl List {
    /// The items are gathered from the last one back, so in `a-d-f` it is `d-f` that is a range.
    /// A `-` right after the opening bracket makes no range. `pairs` are the places in `items`
    /// where the two letters of a joined letter stand.
    fn of(negated: bool, bounds: (char, char), items: &[char], pairs: Vec<(usize, usize)>) -> Result<List, InvalidPattern> {
        let mut list = List { negated, bounds, joined: Vec::new(), ranges: Vec::new() };
        // The mark of negation is part of what stands before the items.
        let before = if negated { ['[', '!'] } else { ['\0', '['] };
        let at = |i: usize, back: usize| if i >= back { items[i - back] } else { before[2 + i - back] };
        let mut end = items.len();
        while end > 0 {
            let i = end - 1;
            let mut c = items[i];
            if let Some((_, which)) = pairs.iter().find(|(place, _)| *place == i) {
                list.joined.push(*which);
                c = items[i + 1];
            }
            if at(i, 1) == '-' && at(i, 2) != '[' {
                let low = at(i, 2);
                if low > c {
                    return Err(InvalidPattern);
                }
                list.ranges.push((low, c));
                end = end.saturating_sub(3);
            } else {
                list.ranges.push((c, c));
                end -= 1;
            }
        }
        Ok(list)
    }

    /// Whether the list takes the text at `at`, and how many characters it passes.
    fn takes(&self, text: &Folded, at: usize) -> (bool, usize) {
        let c = text.at(at);
        if c < self.bounds.0 || c > self.bounds.1 {
            return (self.negated, 1);
        }
        if self.joined.iter().any(|which| [c, text.at(at + 1)] == JOINED[*which].0) {
            return (!self.negated, 2);
        }
        let listed = self.ranges.iter().any(|(low, high)| *low <= c && c <= *high);
        (listed != self.negated, 1)
    }
}

enum PartKind {
    Characters(Vec<char>),
    List(List),
    Digits,
    Any,
    Star,
    End,
}

/// A run of the pattern after its first `*`.
struct Part {
    kind: PartKind,
    /// The fewest characters of the text it takes.
    length: usize,
    /// The last place in the text where it can begin. Negative when the text is too short.
    limit: isize,
    /// For a `*`, where the text after it begins.
    start: usize,
}

impl Part {
    fn is_star(&self) -> bool {
        matches!(self.kind, PartKind::Star)
    }

    /// Takes one more element of the pattern into this run, if it is of the same kind.
    fn joins(&mut self, next: &PartKind) -> bool {
        match (&mut self.kind, next) {
            (PartKind::Star, PartKind::Star) => return true,
            (PartKind::Characters(run), PartKind::Characters(more)) => run.extend(more),
            (PartKind::Digits, PartKind::Digits) | (PartKind::Any, PartKind::Any) => {}
            _ => return false,
        }
        self.length += 1;
        true
    }
}

/// The search for the parts of a pattern that begins with `*`.
///
/// Between two `*` the parts are found one after the other, each at the first place it fits from
/// where the one before it ended. When that left a gap, the search starts again behind the `*`,
/// at the place the part that moved would need, until the parts stand together.
struct Search<'a> {
    text: &'a Folded,
    /// The first pair of the text that can still matter.
    text_pair: usize,
    parts: Vec<Part>,
}

impl Search<'_> {
    fn run(mut self, start: usize) -> bool {
        let mut limit = self.text.len() as isize;
        for part in self.parts.iter_mut().rev() {
            limit -= part.length as isize;
            part.limit = limit;
        }
        self.parts[0].start = start;
        // The part being matched, and the place in the text.
        let (mut current, mut at) = (1, start);
        // The part before the one that moved last, where that one was found, and the part the
        // search came back from.
        let (mut settled, mut moved_to, mut back_to) = (0, start, 0);
        loop {
            match self.parts[current].kind {
                PartKind::Star => {
                    self.parts[current].start = at;
                    if !self.parts[settled].is_star() {
                        if at as isize > self.parts[current].limit {
                            return false;
                        }
                        back_to = current;
                        (current, at) = self.start_again(settled, moved_to);
                    } else {
                        current += 1;
                    }
                    continue;
                }
                PartKind::End => {
                    if at != self.text.len() {
                        moved_to = self.text.len();
                        settled = current - 1;
                    }
                    // Coming back here, everything before the end stands together.
                    if self.parts[settled].is_star() || settled == current {
                        return true;
                    }
                    self.parts[current].start = self.text.len();
                    back_to = current;
                    (current, at) = self.start_again(settled, moved_to);
                    continue;
                }
                _ => {
                    let Some((found, after)) = self.find(current, at) else { return false };
                    if let Some(found) = found {
                        settled = current - 1;
                        moved_to = found;
                    }
                    at = after;
                }
            }
            if current == settled {
                // Everything up to the part that had moved now stands together.
                at = self.parts[back_to].start;
                settled = back_to;
                current = back_to;
            } else {
                current += 1;
            }
        }
    }

    /// Moves the text after the `*` before part `last` to where part `last` fits at `place`, or
    /// one character on at least: the part to go on with, and its place.
    fn start_again(&mut self, last: usize, place: usize) -> (usize, usize) {
        let star = (0..last).rev().find(|i| self.parts[*i].is_star()).unwrap_or(0);
        let length: usize = self.parts[star + 1..=last].iter().map(|part| part.length).sum();
        let at = place.saturating_sub(length).max(self.parts[star].start + 1);
        self.parts[star].start = at;
        (star + 1, at)
    }

    /// Finds the first place from `at` on where part `current` fits: the place, if it is not
    /// `at` itself, and where the text goes on. `None` when there is none.
    fn find(&self, current: usize, at: usize) -> Option<(Option<usize>, usize)> {
        let part = &self.parts[current];
        if let PartKind::Any = part.kind {
            return self.any(part, at).map(|after| (None, after));
        }
        let mut place = at;
        while place as isize <= part.limit {
            let (fits, passed) = match &part.kind {
                PartKind::Characters(run) if self.text.chars[place..].starts_with(run) => (true, run.len()),
                PartKind::List(list) => list.takes(self.text, place),
                PartKind::Digits => {
                    let digits = self.text.chars[place..].iter().take(part.length).take_while(|c| c.is_ascii_digit()).count();
                    // The search goes on behind the character that is no digit.
                    if digits == part.length { (true, digits) } else { (false, digits + 1) }
                }
                _ => (false, 1),
            };
            if fits {
                return Some((Some(place).filter(|place| *place != at), place + passed));
            }
            place += passed;
        }
        None
    }

    /// Passes as many characters as the part is long, a joined letter counting as one.
    fn any(&self, part: &Part, at: usize) -> Option<usize> {
        let (mut from, mut to) = (at, at + part.length);
        let mut pair = self.text.pair_from(self.text_pair, at);
        while self.text.pairs.get(pair).is_some_and(|(place, _)| *place < to) {
            from += 1;
            to += 1;
            pair += 1;
        }
        (from as isize <= part.limit).then_some(from + part.length)
    }
}
