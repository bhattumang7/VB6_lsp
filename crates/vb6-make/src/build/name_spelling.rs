//! Whether a name the program and the type library publish is spelled as written.

/// VB6 spells a name one way throughout a project, taking it from where the name is declared.
/// The source of the one class settles that only when every place it holds the name spells it
/// `spelled`; the header, `Attribute` lines and comments hold no names.
pub(super) fn written_only_as(source: &str, spelled: &str) -> bool {
    let wanted = spelled.to_lowercase();
    source
        .lines()
        .map(str::trim)
        .skip_while(|line| !line.eq_ignore_ascii_case("END"))
        .skip(1)
        .map(before_comment)
        .filter(|line| {
            let first = line.split_whitespace().next().unwrap_or_default();
            !first.eq_ignore_ascii_case("Attribute") && !first.eq_ignore_ascii_case("Rem")
        })
        .flat_map(|line| line.split(|c: char| !(c.is_alphanumeric() || c == '_')))
        .all(|word| word == spelled || word.to_lowercase() != wanted)
}

/// The line up to its comment. An apostrophe inside a string starts none.
fn before_comment(line: &str) -> &str {
    let mut quoted = false;
    let comment = line.char_indices().find(|&(_, c)| {
        quoted ^= c == '"';
        c == '\'' && !quoted
    });
    comment.map_or(line, |(at, _)| &line[..at])
}
