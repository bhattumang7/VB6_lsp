//! How a project file divides into settings and sections.
//!
//! For a build, a line ends at a carriage return or a line feed. A setting is `name=value`,
//! with at most one quote removed from each end of the value. The entry that
//! names a member ends its line at the first break, and what follows up to the
//! next break is not read: in a file with CR LF breaks that is the line feed,
//! and in a file with single-character breaks it is the whole next line.
//!
//! Sections follow the settings. A heading is `[name]`; the name is not empty
//! and holds no `[`. A key runs to the next `=`, is not empty, holds no line
//! break or bracket, and stands once in its section. Stored names and keys keep
//! their first 255 bytes.
//!
//! For an editor, every line is read on its own, blanks around names and values
//! and the quotes around a value are dropped, and nothing is refused.

use encoding_rs::Encoding;

use super::{VbpLoadError, VbpLoadErrorKind, KEYS};

/// The longest member path or line without `=` that is accepted.
const LONGEST_PATH: usize = 259;

/// The bytes of a section's name or of a key that are kept.
const LONGEST_NAME: usize = 255;

/// The longest run of whole characters that fits in [`LONGEST_NAME`] bytes, and
/// how many bytes it takes.
fn kept<'a>(text: &'a str, code_page: &'static Encoding) -> (&'a str, usize) {
    let mut bytes = 0;
    for (at, c) in text.char_indices() {
        let length = code_page.encode(c.encode_utf8(&mut [0; 4])).0.len();
        if bytes + length > LONGEST_NAME {
            return (&text[..at], bytes);
        }
        bytes += length;
    }
    (text, bytes)
}

/// One entry of a project file.
#[derive(Debug, PartialEq, Eq)]
pub(super) enum Entry<'a> {
    Setting { key: &'a str, value: &'a str, line: usize },
    /// A module, class, form and the like. `path` is what names its file.
    Member { key: &'static str, name: &'a str, path: String, line: usize },
    Section { name: &'a str },
    SectionValue { key: &'a str, value: &'a str },
}

#[derive(Debug, Default)]
pub(super) struct Lines<'a> {
    pub entries: Vec<Entry<'a>>,
    pub errors: Vec<VbpLoadError>,
    /// Lines with text that are passed over after a member entry.
    pub skipped: Vec<usize>,
}

/// The settings whose entry names a member of the project.
const MEMBER_KEYS: [&str; 10] = [
    "Form", "VBX", "Module", "Class", "Designer", "UserControl", "PropertyPage",
    "UserDocument", "RelatedDoc", "Object",
];

/// The members written as `name; path`.
const NAMED_KEYS: [&str; 3] = ["Module", "Class", "Object"];

const BLANKS: [char; 4] = [' ', '\t', '\r', '\n'];
const BREAKS: [char; 2] = ['\r', '\n'];

struct Scanner<'a> {
    text: &'a str,
    pos: usize,
    /// The 1-based line at `counted`.
    line: usize,
    counted: usize,
    out: Lines<'a>,
    code_page: &'static Encoding,
}

/// Reads every line by itself: none is passed over and no line is an error.
pub(super) fn read_every_line(text: &str) -> Lines<'_> {
    let mut out = Lines::default();
    let mut in_section = false;
    let lines = text.split("\r\n").flat_map(|line| line.split(BREAKS));
    for (index, line) in lines.enumerate() {
        let number = index + 1;
        let line = line.trim();
        if let Some(name) = line.strip_prefix('[').and_then(|rest| rest.strip_suffix(']')) {
            out.entries.push(Entry::Section { name });
            in_section = true;
            continue;
        }
        let Some((written, value)) = line.split_once('=') else {
            continue;
        };
        let (written, value) = (written.trim(), value.trim());
        if in_section {
            out.entries.push(Entry::SectionValue { key: written, value });
            continue;
        }
        let key = KEYS.into_iter().find(|known| known.eq_ignore_ascii_case(written));
        match key {
            Some("Reference") => {
                out.entries.push(Entry::Setting { key: "Reference", value, line: number });
            }
            Some(key) if key != "VBX" && MEMBER_KEYS.contains(&key) => {
                let split = match key {
                    "RelatedDoc" => None,
                    // An object written without `;` has its file after the third `#`.
                    "Object" => value.split_once(';').or_else(|| {
                        let (at, _) = value.match_indices('#').nth(2)?;
                        Some((&value[..at + 1], &value[at + 1..]))
                    }),
                    _ => value.split_once(';'),
                };
                let (name, path) = split.unwrap_or(("", value));
                let path = path.trim().to_string();
                out.entries.push(Entry::Member { key, name: name.trim(), path, line: number });
            }
            _ => {
                let key = match key {
                    Some("ExeName") => "ExeName32",
                    Some(key) => key,
                    None => written,
                };
                let value = value.trim_matches('"');
                out.entries.push(Entry::Setting { key, value, line: number });
            }
        }
    }
    out
}

pub(super) fn read<'a>(text: &'a str, code_page: &'static Encoding) -> Lines<'a> {
    let out = Lines::default();
    let mut scanner = Scanner { text, pos: 0, line: 1, counted: 0, out, code_page };
    if scanner.heading() && scanner.settings() {
        scanner.sections();
    }
    scanner.out
}

impl<'a> Scanner<'a> {
    fn line_of(&mut self, at: usize) -> usize {
        let bytes = self.text.as_bytes();
        for i in self.counted..at {
            if bytes[i] == b'\n' || (bytes[i] == b'\r' && bytes.get(i + 1) != Some(&b'\n')) {
                self.line += 1;
            }
        }
        self.counted = self.counted.max(at);
        self.line
    }

    /// Where the line holding `from` ends.
    fn line_end(&self, from: usize) -> usize {
        self.text[from..].find(BREAKS).map_or(self.text.len(), |i| from + i)
    }

    fn skip_blanks(&mut self) {
        let rest = &self.text[self.pos..];
        self.pos = self.text.len() - rest.trim_start_matches(BLANKS).len();
    }

    fn at_end(&self) -> bool {
        self.pos >= self.text.len()
    }

    fn error(&mut self, at: usize, kind: VbpLoadErrorKind) {
        let line = self.line_of(at);
        self.out.errors.push(VbpLoadError { line, kind });
    }

    /// The lines before the first one holding `=`. A line without it names
    /// nothing, except that a form file's first line is refused.
    /// Returns whether a setting follows.
    fn heading(&mut self) -> bool {
        loop {
            self.skip_blanks();
            let end = self.line_end(self.pos);
            let line = &self.text[self.pos..end];
            if line.contains('=') {
                return true;
            }
            if end >= self.text.len() {
                return false;
            }
            if line.len() > LONGEST_PATH {
                self.error(self.pos, VbpLoadErrorKind::BadFormat);
            } else if line.starts_with("VERSION ") {
                self.error(self.pos, VbpLoadErrorKind::UnknownSetting(line.to_string()));
            }
            self.pos = end + 1;
        }
    }

    /// The settings. Returns whether sections follow.
    fn settings(&mut self) -> bool {
        loop {
            // The name runs to the next `=`, over line breaks if need be.
            let start = self.pos;
            let Some(equals) = self.text[start..].find('=').map(|i| start + i) else {
                return false;
            };
            let written = self.text[start..equals].trim_end_matches([' ', '\t']);
            let mut value = equals + 1;
            let key = KEYS.into_iter().find(|known| known.eq_ignore_ascii_case(written));
            match key {
                None => {
                    self.error(start, VbpLoadErrorKind::UnknownSetting(written.to_string()));
                    self.pos = value;
                    self.finish_line();
                }
                Some(key) => {
                    if self.text[value..].starts_with('"') {
                        value += 1;
                    }
                    self.pos = value;
                    if MEMBER_KEYS.contains(&key) {
                        self.member(key, written, start);
                    } else {
                        let end = self.line_end(value);
                        let text = &self.text[value..end];
                        let line = self.line_of(start);
                        let text = text.strip_suffix('"').unwrap_or(text);
                        self.out.entries.push(Entry::Setting { key, value: text, line });
                        self.pos = end;
                        self.finish_line();
                    }
                }
            }
            self.skip_blanks();
            if self.at_end() {
                return false;
            }
            if self.text[self.pos..].starts_with('[') {
                return true;
            }
        }
    }

    /// Moves past the break ending the current line.
    fn finish_line(&mut self) {
        self.pos = (self.line_end(self.pos) + 1).min(self.text.len());
    }

    fn member(&mut self, key: &'static str, written: &str, start: usize) {
        let line = self.line_of(start);
        let end = self.line_end(self.pos);
        let whole = &self.text[self.pos..end];
        let (name, path) = if NAMED_KEYS.contains(&key) {
            match whole.split_once(';') {
                Some((name, path)) => (name, path.trim_start_matches([' ', '\t'])),
                None => (whole, ""),
            }
        } else {
            ("", whole)
        };
        self.pos = end;
        if path.len() > LONGEST_PATH {
            self.error(start, VbpLoadErrorKind::BadFormat);
            self.finish_line();
            return;
        }
        // Without a path the entry's own text stands for one, except for an
        // object, which then has none.
        let file = match path {
            "" if key != "Object" => format!("{written}="),
            _ => path.to_string(),
        };
        if key != "VBX" {
            self.out.entries.push(Entry::Member { key, name, path: file, line });
        }
        if path.is_empty() {
            self.finish_line();
        } else if end < self.text.len() {
            // The path's break is used up; the next one ends what is passed over.
            let from = end + 1;
            let next = self.line_end(from);
            if !self.text[from..next].trim_matches(BLANKS).is_empty() {
                let skipped = self.line_of(from);
                self.out.skipped.push(skipped);
            }
            self.pos = (next + 1).min(self.text.len());
        }
    }

    /// `[name]` headings, each followed by `key=value` lines taken as written.
    fn sections(&mut self) {
        loop {
            let open = self.pos + 1;
            let line_end = self.line_end(open);
            let Some(close) = self.text[open..line_end].find(']').map(|i| open + i) else {
                return self.error(self.pos, VbpLoadErrorKind::BadFormat);
            };
            let name = &self.text[open..close];
            if name.is_empty() || name.contains('[') {
                return self.error(self.pos, VbpLoadErrorKind::SectionName);
            }
            let (name, bytes) = kept(name, self.code_page);
            if bytes < LONGEST_NAME && name.len() < close - open {
                unimplemented!("keep half of the character that a section name's 255th byte divides");
            }
            self.out.entries.push(Entry::Section { name });
            self.pos = close + 1;
            let mut keys: Vec<String> = Vec::new();
            loop {
                self.skip_blanks();
                if self.at_end() {
                    return;
                }
                if self.text[self.pos..].starts_with('[') {
                    break;
                }
                let Some(equals) = self.text[self.pos..].find('=').map(|i| self.pos + i) else {
                    return self.error(self.pos, VbpLoadErrorKind::BadFormat);
                };
                let key = &self.text[self.pos..equals];
                // The whole key is compared with what was kept of the earlier ones.
                let lower = key.to_lowercase();
                if key.is_empty() || key.contains(['\r', '\n', '[', ']']) || keys.contains(&lower) {
                    return self.error(self.pos, VbpLoadErrorKind::BadFormat);
                }
                let key = kept(key, self.code_page).0;
                keys.push(key.to_lowercase());
                let value_end = self.line_end(equals + 1);
                let value = &self.text[equals + 1..value_end];
                self.out.entries.push(Entry::SectionValue { key, value });
                self.pos = (value_end + 1).min(self.text.len());
            }
        }
    }
}
