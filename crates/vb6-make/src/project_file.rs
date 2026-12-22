//! The keys and values of a project file.
//!
//! Keys and section names are compared without regard to case. Before the first
//! section, a value loses one leading and one trailing quote and keeps every
//! other character; a later line for the same key replaces an earlier one.
//! Inside a section the key and the value are taken as written, and a key may
//! appear only once.

/// A project file line that cannot be read.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum ProjectFileError {
    /// A section header without its closing bracket, or with an empty name.
    BadSectionHeader { line: usize },
    /// A line inside a section without `=`, or with nothing before it.
    BadSectionLine { line: usize },
    /// The same key twice in one section.
    DuplicateSectionKey { line: usize },
}

#[derive(Debug, Clone, Default, PartialEq, Eq)]
struct Section {
    name: String,
    entries: Vec<(String, String)>,
}

/// The text of a project file, split into keys and values.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct ProjectText {
    main: Vec<(String, String)>,
    sections: Vec<Section>,
}

const BLANKS: [char; 2] = [' ', '\t'];

impl ProjectText {
    pub fn parse(text: &str) -> Result<Self, ProjectFileError> {
        let mut result = ProjectText::default();
        for (index, line) in text.split('\n').enumerate() {
            let number = index + 1;
            let mut line = line.trim_end_matches('\r').trim_start_matches(BLANKS);
            if line.starts_with('[') {
                let close = line.find(']').filter(|&close| close > 1);
                let close = close.ok_or(ProjectFileError::BadSectionHeader { line: number })?;
                result.sections.push(Section { name: line[1..close].to_string(), entries: Vec::new() });
                line = line[close + 1..].trim_start_matches(BLANKS);
            }
            if line.is_empty() {
                continue;
            }
            match result.sections.last_mut() {
                Some(section) => {
                    let (key, value) = line
                        .split_once('=')
                        .filter(|(key, _)| !key.is_empty())
                        .ok_or(ProjectFileError::BadSectionLine { line: number })?;
                    if section.entries.iter().any(|(k, _)| k.eq_ignore_ascii_case(key)) {
                        return Err(ProjectFileError::DuplicateSectionKey { line: number });
                    }
                    section.entries.push((key.to_string(), value.to_string()));
                }
                None => {
                    // Lines without `=` before the first section carry no setting.
                    if let Some((key, value)) = line.split_once('=') {
                        let value = value.strip_prefix('"').unwrap_or(value);
                        let value = value.strip_suffix('"').unwrap_or(value);
                        result.main.push((key.trim_end_matches(BLANKS).to_string(), value.to_string()));
                    }
                }
            }
        }
        Ok(result)
    }

    /// The keys and values before the first section, in the file's order.
    pub fn entries(&self) -> impl Iterator<Item = (&str, &str)> {
        self.main.iter().map(|(key, value)| (key.as_str(), value.as_str()))
    }

    /// The sections, each with its name and its keys and values, in order.
    pub fn sections(&self) -> impl Iterator<Item = (&str, &[(String, String)])> {
        self.sections.iter().map(|s| (s.name.as_str(), s.entries.as_slice()))
    }

    /// The value of a key that comes before the first section.
    pub fn value(&self, key: &str) -> Option<&str> {
        self.main.iter().rev().find(|(k, _)| k.eq_ignore_ascii_case(key)).map(|(_, v)| v.as_str())
    }

    /// The value of a key in the first section of that name.
    pub fn section_value(&self, section: &str, key: &str) -> Option<&str> {
        let section = self.sections.iter().find(|s| s.name.eq_ignore_ascii_case(section))?;
        section.entries.iter().find(|(k, _)| k.eq_ignore_ascii_case(key)).map(|(_, v)| v.as_str())
    }
}
