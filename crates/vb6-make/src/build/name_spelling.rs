//! Whether a name the program and the type library publish is spelled as written.

/// VB6 spells a name one way throughout a project, taking it from where the name is declared.
/// In a class without code the source settles that only when every place it holds the name
/// spells it `spelled`; the header, `Attribute` lines and comments hold no names.
pub(super) fn written_only_as(source: &str, spelled: &str) -> bool {
    let wanted = spelled.to_lowercase();
    source
        .lines()
        .map(str::trim)
        .skip_while(|line| !line.eq_ignore_ascii_case("END"))
        .skip(1)
        .map(|line| line.split('\'').next().unwrap_or_default())
        .filter(|line| {
            let first = line.split_whitespace().next().unwrap_or_default();
            !first.eq_ignore_ascii_case("Attribute") && !first.eq_ignore_ascii_case("Rem")
        })
        .flat_map(|line| line.split(|c: char| !(c.is_alphanumeric() || c == '_')))
        .all(|word| word == spelled || word.to_lowercase() != wanted)
}
