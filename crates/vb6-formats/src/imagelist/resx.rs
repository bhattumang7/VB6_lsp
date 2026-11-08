//! The `data` and `metadata` entries of an XML resource file.

use super::error::ImageListError;

/// One named entry with the text of its `value` element.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ResxEntry {
    pub name: String,
    pub value: String,
}

/// Every `data` and `metadata` entry that has a `value` element, in file order.
pub fn entries(text: &str) -> Result<Vec<ResxEntry>, ImageListError> {
    let mut out = Vec::new();
    let mut at = 0;
    while let Some(open) = next_entry_start(text, at) {
        let tag_end = text[open..]
            .find('>')
            .map(|i| open + i)
            .ok_or_else(|| ImageListError::Resx("an entry tag is not closed".to_string()))?;
        let tag = &text[open..tag_end];
        at = tag_end + 1;
        if tag.ends_with('/') {
            continue;
        }
        let closing = if tag.starts_with("<data") { "</data>" } else { "</metadata>" };
        let close = text[at..]
            .find(closing)
            .map(|i| at + i)
            .ok_or_else(|| ImageListError::Resx(format!("missing {closing}")))?;
        let body = &text[at..close];
        at = close + closing.len();
        let name = match attribute(tag, "name") {
            Some(n) => unescape(n),
            None => continue,
        };
        if let Some(value) = element_text(body, "value") {
            out.push(ResxEntry { name, value: unescape(value).trim().to_string() });
        }
    }
    Ok(out)
}

/// Offset of the next `<data` or `<metadata` start tag at or after `from`.
fn next_entry_start(text: &str, from: usize) -> Option<usize> {
    let mut at = from;
    while let Some(i) = text[at..].find('<') {
        let pos = at + i;
        let rest = &text[pos..];
        for name in ["<data", "<metadata"] {
            if rest.starts_with(name)
                && rest[name.len()..].starts_with(|c: char| c.is_whitespace() || c == '>' || c == '/')
            {
                return Some(pos);
            }
        }
        at = pos + 1;
    }
    None
}

/// The value of an attribute of a start tag, still escaped.
fn attribute<'a>(tag: &'a str, name: &str) -> Option<&'a str> {
    let mut at = 0;
    while let Some(i) = tag[at..].find(name) {
        let pos = at + i;
        let before_ok = tag[..pos].ends_with(char::is_whitespace);
        let rest = tag[pos + name.len()..].trim_start();
        if before_ok && rest.starts_with('=') {
            let rest = rest[1..].trim_start();
            let quote = rest.chars().next().filter(|c| *c == '"' || *c == '\'')?;
            let inner = &rest[1..];
            return inner.find(quote).map(|end| &inner[..end]);
        }
        at = pos + name.len();
    }
    None
}

/// The text between `<name>` and `</name>`, still escaped.
fn element_text<'a>(body: &'a str, name: &str) -> Option<&'a str> {
    let start_tag = format!("<{name}");
    let start = body.find(&start_tag)?;
    let open_end = start + body[start..].find('>')? + 1;
    if body[start..open_end].ends_with("/>") {
        return Some("");
    }
    let end = body[open_end..].find(&format!("</{name}>"))? + open_end;
    Some(&body[open_end..end])
}

/// Replace the five predefined entities and numeric character references.
fn unescape(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    let mut rest = text;
    while let Some(i) = rest.find('&') {
        out.push_str(&rest[..i]);
        rest = &rest[i..];
        let replaced = rest.find(';').and_then(|semi| {
            let entity = &rest[1..semi];
            let ch = match entity {
                "amp" => Some('&'),
                "lt" => Some('<'),
                "gt" => Some('>'),
                "quot" => Some('"'),
                "apos" => Some('\''),
                _ => entity
                    .strip_prefix("#x")
                    .and_then(|h| u32::from_str_radix(h, 16).ok())
                    .or_else(|| entity.strip_prefix('#').and_then(|d| d.parse().ok()))
                    .and_then(char::from_u32),
            };
            ch.map(|c| (c, semi + 1))
        });
        match replaced {
            Some((c, used)) => {
                out.push(c);
                rest = &rest[used..];
            }
            None => {
                out.push('&');
                rest = &rest[1..];
            }
        }
    }
    out.push_str(rest);
    out
}
