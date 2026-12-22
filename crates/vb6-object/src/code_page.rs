//! The code page the names are in.

use encoding_rs::{Encoding, WINDOWS_1252};

#[derive(Debug, Clone, Copy)]
pub(crate) struct CodePage(pub(crate) &'static Encoding);

impl Default for CodePage {
    fn default() -> Self {
        CodePage(WINDOWS_1252)
    }
}

impl CodePage {
    pub(crate) fn decode(self, bytes: &[u8]) -> String {
        self.0.decode_without_bom_handling(bytes).0.into_owned()
    }

    /// Whether every character of `name` is one byte that can be read on its own.
    fn byte_wise(self, name: &[u8]) -> bool {
        self.0.is_single_byte() || name.is_ascii()
    }

    /// The UTF-16 form of a name of one byte per character.
    pub(crate) fn wide(self, name: &[u8]) -> Vec<u16> {
        if !self.byte_wise(name) {
            unimplemented!("a resource name with double-byte characters");
        }
        self.decode(name).encode_utf16().collect()
    }

    /// Puts the ASCII letters of a name in upper case.
    pub(crate) fn make_uppercase(self, name: &mut [u8]) {
        if !self.byte_wise(name) {
            unimplemented!("upper case of a name with double-byte characters");
        }
        name.make_ascii_uppercase();
    }

    pub(crate) fn same_ignoring_case(self, a: &[u8], b: &[u8]) -> bool {
        if a == b {
            return true;
        }
        if !(self.byte_wise(a) && self.byte_wise(b)) {
            unimplemented!("comparing names with double-byte characters ignoring case");
        }
        let fold = |c: char| c.to_lowercase().next();
        a.len() == b.len() && self.decode(a).chars().map(fold).eq(self.decode(b).chars().map(fold))
    }
}
