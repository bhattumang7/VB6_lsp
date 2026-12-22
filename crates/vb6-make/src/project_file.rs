//! The keys and values of a project file, as a build reads them.
//!
//! Keys and section names are compared without regard to case. Before the first
//! section a later line for the same key replaces an earlier one, and the first
//! of two sections with one name is the one looked in.

use std::path::Path;

use vb6_formats::vbp::{VbpFile, VbpLoadError, VbpLoadErrorKind, VbpReading, VbpSection};

/// The text of a project file, split into keys and values.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct ProjectText {
    main: Vec<(String, String)>,
    sections: Vec<VbpSection>,
}

impl ProjectText {
    /// Reads the text of a project file; the first line that cannot be read is
    /// the error. What the settings' values say is not checked here.
    pub fn parse(text: &str) -> Result<Self, VbpLoadError> {
        let file = VbpFile::parse_content(Path::new(""), text, VbpReading::Build)
            .expect("any text is read");
        let unreadable = |error: &&VbpLoadError| !matches!(error.kind, VbpLoadErrorKind::InvalidValue(_));
        match file.errors.iter().find(unreadable) {
            Some(error) => Err(error.clone()),
            None => Ok(Self::of(&file)),
        }
    }

    pub fn of(file: &VbpFile) -> Self {
        ProjectText { main: file.entries.clone(), sections: file.custom_sections.clone() }
    }

    /// The settings and member entries before the first section, in the file's
    /// order; a member's value is its path.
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
