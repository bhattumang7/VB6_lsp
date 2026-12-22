/// A reference to a blob inside a companion `.frx` / `.ctx` file,
/// as written on a `.frm` property line.
///
/// Examples:
/// ```text
/// Icon    =   "frmMain.frx":0000
/// Caption =   $"frmMain.frx":0BCA
/// ```
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct FrxRef {
    /// Companion file name, e.g. `frmMain.frx`.
    pub file: String,
    /// Byte offset into the companion file.
    pub offset: u32,
    /// `true` for the `$"...":N` form (4-byte-prefixed long string).
    pub dollar: bool,
}

/// What kind of FRX blob a property reference points to.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PropKind {
    Picture,
    Font,
    /// Short string: 1-byte length prefix (no `$` in `.frm`).
    StringShort,
    /// Long string: 4-byte length prefix (`$"..."` in `.frm`).
    StringLong,
    List,
    ItemData,
    PropertyPages,
    /// Unknown / vendor control bag — keep opaque.
    OcxBag,
}

/// A reference into a companion file as a `.frm` property line spells it, before the
/// file name is told apart from the offset.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct WrittenReference<'a> {
    pub dollar: bool,
    /// The quoted file name, without its quotes.
    pub name: String,
    /// What follows the closing quote, from its `:` up to a blank, `'` or `=`.
    pub tail: &'a str,
}

/// Find the reference into a companion file that a `.frm` property value holds.
///
/// Accepts both forms: `"name":NNNN` and `$"name":NNNN`, where the quoted file name may
/// be any name (a `"` in it written twice). Nothing may stand between the `$`, the
/// quotes and the colon.
pub fn split_reference(value: &str) -> Option<WrittenReference<'_>> {
    let value = value.trim_start();
    let (dollar, rest) = match value.strip_prefix('$') {
        Some(rest) => (true, rest),
        None => (false, value),
    };
    let (name, after) = quoted_string(rest)?;
    if !after.starts_with(':') {
        return None;
    }
    let end = after.find([' ', '\t', '\r', '\n', '\'', '=']).unwrap_or(after.len());
    Some(WrittenReference { dollar, name, tail: &after[..end] })
}

/// Parse a reference into a companion file from a `.frm` property value.
///
/// The last `:` of the reference separates the file name from the offset. The offset is
/// the leading run of hex digits, zero when there is none, and keeps its low 32 bits.
pub fn parse_frx_reference(value: &str) -> Option<FrxRef> {
    let WrittenReference { dollar, mut name, tail } = split_reference(value)?;
    name.push_str(tail);
    let (file, offset) = name.rsplit_once(':')?;
    Some(FrxRef { file: file.to_string(), offset: hex_prefix(offset), dollar })
}

/// The quoted string `text` starts with, and what follows its closing quote.
fn quoted_string(text: &str) -> Option<(String, &str)> {
    let mut rest = text.strip_prefix('"')?;
    let mut string = String::new();
    loop {
        let (part, after) = rest.split_once('"')?;
        if part.contains(['\r', '\n']) {
            return None;
        }
        string.push_str(part);
        match after.strip_prefix('"') {
            Some(more) => {
                string.push('"');
                rest = more;
            }
            None => return Some((string, after)),
        }
    }
}

/// The low 32 bits of the number the leading hex digits of `text` spell.
fn hex_prefix(text: &str) -> u32 {
    text.chars()
        .map_while(|c| c.to_digit(16))
        .fold(0, |number, digit| number.wrapping_mul(16).wrapping_add(digit))
}

/// Map a designer property name (plus the `$` flag from the `.frm` line) to
/// the expected blob kind so the parser knows which deserializer to invoke.
pub fn kind_for_property(name: &str, dollar: bool) -> PropKind {
    // Take the last path segment (e.g. "Images.ListImage1.Picture" → "Picture")
    // and strip a trailing "(N)" index (e.g. "TabPicture(0)" → "TabPicture").
    let base = name.rsplit('.').next().unwrap_or(name);
    let base = base.split('(').next().unwrap_or(base);
    match base.trim().to_ascii_lowercase().as_str() {
        "picture" | "icon" | "image" | "mouseicon" | "dragicon" | "toolboxbitmap"
        | "disabledpicture" | "downpicture" | "maskpicture" | "tabpicture" => PropKind::Picture,
        "font" | "mousefont" => PropKind::Font,
        "list" => PropKind::List,
        "itemdata" => PropKind::ItemData,
        "propertypages" => PropKind::PropertyPages,
        "_gridinfo" | "bands" | "column" | "sortkey" | "fmtcondition" | "formatstyle"
        | "template" | "printerproperties" | "initbuttons" | "bindings"
        | "initlistimages" => PropKind::OcxBag,
        "caption" | "text" | "textrtf" | "tag" | "tooltiptext" | "title" => {
            string_or(dollar, PropKind::StringShort)
        }
        _ => string_or(dollar, PropKind::OcxBag),
    }
}

/// The long-string kind for the `$` form, otherwise `short`.
fn string_or(dollar: bool, short: PropKind) -> PropKind {
    if dollar { PropKind::StringLong } else { short }
}

#[cfg(test)]
#[path = "tests/reference.rs"]
mod tests;
