//! VB6 scanner symbol table and keyword interning.
//!
//! Key functions:
//!   * `intern_keywords` — interns the 271-entry keyword/operator table into the
//!     scanner context, building the token→symbol and length tables and
//!     recording the "Left" string id.
//!   * `intern_string` — hash + insert/lookup a name in the symbol table.
//!
//! ## Implementation details
//!
//! The symbol table uses a Rust [`Vec`] for storing symbol records and a
//! case-insensitive [`HashMap`] for name lookups. Symbols are assigned IDs in
//! insertion order.
//!
//! The current implementation focuses on the keyword-interning path:
//! `intern_keywords` interns the standard set of keywords.

use std::collections::HashMap;
use std::sync::Arc;

use super::double_byte::CodePage;
use super::keyword_table::KEYWORD_TABLE;
use super::line_reader::{self, LineLimits, ReadProblem};
use super::token::{Kw, Lit, NumberFailure, Span, Token, TokenKind, TypeSuffix};

/// `E_OUTOFMEMORY` — returned by `intern_keywords` when a symbol can't be
/// allocated (`0x8007000e`).
pub const E_OUTOFMEMORY: u32 = 0x8007_000e;

/// Most characters of a name.
pub const MAX_IDENTIFIER_LEN: usize = 255;

/// Index of a [`Symbol`] within a [`ScannerContext`]'s symbol arena.
pub type SymId = usize;

/// An interned name record — the symbol descriptor. Only the semantically
/// meaningful fields are modeled.
#[derive(Clone, Debug)]
pub struct Symbol {
    /// value/cookie.
    pub value: u32,
    /// dispid from the persistence path; 0 for keyword interning.
    pub dispid: i16,
    /// token id.
    pub token: i16,
    /// string id, assigned in insertion order as `counter << 1`.
    pub id: u16,
    /// flag bits. Bit 1 = name keeps a trailing `$`; bit 2 = this is the
    /// `$`-stripped form of another name; bit 4 = reserved word; bit 8 =
    /// [`DECLARED`].
    pub flags: u8,
    /// default attribute word, always `0x3ff` at allocation.
    pub attr: u16,
    /// the interned name, original spelling.
    pub name: String,
}

/// The flag of a symbol whose spelling a declaration has settled.
const DECLARED: u8 = 8;

/// How the names of a project are spelled, carried from one module to the next in the order they
/// are read: a name has one spelling in all of them. See [`ScannerContext::continue_from`].
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct NameSpellings {
    /// By [`ScannerContext::name_key`]: the spelling, and whether a declaration has settled it.
    names: HashMap<String, (String, bool)>,
}

impl NameSpellings {
    /// The spelling of the name whose key is `key`, if a module read so far has the name.
    pub fn get(&self, key: &str) -> Option<&str> {
        self.names.get(key).map(|(name, _)| name.as_str())
    }
}

/// How the libraries a project references spell their names, which is how VB6 spells a name that
/// the project uses and does not declare. See [`ScannerContext::set_library_names`].
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct LibraryNames {
    /// By [`ScannerContext::name_key`].
    names: HashMap<String, String>,
}

impl LibraryNames {
    /// The names of the libraries, those of the library referenced first first: where several
    /// have a name, the first gives its spelling. `lcid` is that of the project's modules.
    pub fn new<S: AsRef<str>>(names: impl IntoIterator<Item = S>, lcid: u32) -> Self {
        let mut spelled = HashMap::new();
        for name in names {
            let name = name.as_ref();
            spelled.entry(name_key_in(lcid, name)).or_insert_with(|| name.to_string());
        }
        Self { names: spelled }
    }

    /// The spelling of the name whose key is `key`, if a library has the name.
    pub fn get(&self, key: &str) -> Option<&str> {
        self.names.get(key).map(String::as_str)
    }
}

/// The scanner context — contains the symbol table and keyword mapping.
pub struct ScannerContext {
    /// LCID used for name hashing.
    pub lcid: u32,
    /// Linkage to parent LCID if present.
    pub parent_lcid: Option<u32>,
    /// scanner options flags.
    pub options: u32,
    /// token-buffer capacity.
    pub token_buf_size: u32,
    /// mode flags.
    pub mode_flags: u8,
    /// A name could not be added because the symbol table is full.
    pub symbol_table_full: bool,
    /// keyword-init flag.
    pub do_keyword_init: u8,
    /// scanner state flags. Bit 1 (`0x2`) guards "keywords interned".
    pub flags6: u16,
    /// the string id of `Left` (token `0x6d`), captured during interning.
    pub field4: u16,
    /// set when a lookup replaced a flagged duplicate.
    pub dup_replaced: bool,
    /// count of interned names; the next id is `(counter << 1)`.
    pub counter: u32,

    /// Symbol arena (owns every record).
    symbols: Vec<Symbol>,
    /// Case-folded name → symbol index.
    by_key: HashMap<String, SymId>,
    /// The names of the modules read before this one.
    earlier: NameSpellings,
    /// The names of the libraries the module sees.
    libraries: Arc<LibraryNames>,
    /// Id-ordered name table (the slot array); only grown when
    /// `mode_flags != 0`. Index `k` holds the symbol with id `(k + 1) << 1`.
    name_index: Vec<SymId>,

    /// token → symbol map, indexed by token id.
    token_table: Vec<Option<SymId>>,
    /// per-keyword-entry name length, indexed by table position.
    keyword_len: Vec<u8>,
    /// keyword name pointers.
    keyword_names: Vec<&'static str>,
}

impl ScannerContext {
    /// Create a context with keyword pointers populated and tables cleared.
    pub fn new(mode_flags: u8, do_keyword_init: u8, lcid: u32) -> Self {
        Self::with_options(mode_flags, do_keyword_init, lcid, 0, 0x1000)
    }

    /// Full constructor: also records `options` and `token_buf_size`.
    pub fn with_options(
        mode_flags: u8,
        do_keyword_init: u8,
        lcid: u32,
        options: u32,
        token_buf_size: u32,
    ) -> Self {
        let n = KEYWORD_TABLE.len();
        Self {
            lcid,
            parent_lcid: None,
            options,
            token_buf_size,
            mode_flags,
            symbol_table_full: false,
            do_keyword_init,
            flags6: 0,
            field4: 0,
            dup_replaced: false,
            counter: 0,
            symbols: Vec::new(),
            by_key: HashMap::new(),
            earlier: NameSpellings::default(),
            libraries: Arc::default(),
            name_index: Vec::new(),
            token_table: vec![None; n],
            keyword_len: vec![0u8; n],
            keyword_names: KEYWORD_TABLE.iter().map(|e| e.name).collect(),
        }
    }

    // --- read accessors -----------------------------------------------------

    /// Borrow a symbol by id.
    pub fn symbol(&self, id: SymId) -> &Symbol {
        &self.symbols[id]
    }

    /// Number of interned symbols.
    pub fn symbol_count(&self) -> usize {
        self.symbols.len()
    }

    /// The code page the module's language implies when it is a double-byte one (Japanese 932,
    /// Chinese 936 or 950, Korean 949).
    pub fn dbcs_code_page(&self) -> Option<u16> {
        dbcs_code_page_of(self.lcid)
    }

    /// Whether `b` leads a two-byte character in the module's code page.
    pub fn is_dbcs_lead_byte(&self, b: u8) -> bool {
        match self.dbcs_code_page() {
            Some(932) => matches!(b, 0x81..=0x9F | 0xE0..=0xFC),
            Some(_) => matches!(b, 0x81..=0xFE),
            None => false,
        }
    }

    /// Look up an interned symbol by name (case-insensitive).
    pub fn lookup(&self, name: &str) -> Option<&Symbol> {
        self.by_key
            .get(&self.name_key(name))
            .map(|&id| &self.symbols[id])
    }

    /// The symbol id mapped to a token, if any.
    pub fn token_sym_id(&self, token: u16) -> Option<SymId> {
        self.token_table.get(token as usize).copied().flatten()
    }

    /// The symbol mapped to a token id, if any.
    pub fn token_symbol(&self, token: u16) -> Option<&Symbol> {
        self.token_sym_id(token).map(|id| &self.symbols[id])
    }

    /// The recorded length for a keyword-table entry.
    pub fn keyword_len(&self, index: usize) -> u8 {
        self.keyword_len[index]
    }

    // --- interning functions ------------------------------------------------

    /// Interns a string for keywords or non-persistence paths.
    fn intern_string(&mut self, name: &str, param_2: u32) -> Option<SymId> {
        self.dup_replaced = false;
        let sym = self.intern_core(name, param_2)?;
        // VB6's `param_2 & 2` (persistence flag) and `param_4 & 6 == 0`
        // (general-identifier lookup) paths are unused in an LSP context:
        // every caller passes param_2 = 4, and do_keyword_init is always
        // non-zero during keyword initialisation.  No implementation needed.
        Some(sym)
    }

    /// What `name` is looked up by: names with the same key are the same name.
    pub fn name_key(&self, name: &str) -> String {
        name_key_in(self.lcid, name)
    }

    /// Look up `name` returning the existing symbol, or allocate and link a new one.
    fn intern_core(&mut self, name: &str, param_4: u32) -> Option<SymId> {
        let key = self.name_key(name);

        // --- found path ---
        if let Some(&existing) = self.by_key.get(&key) {
            return Some(existing);
        }

        // --- not found: allocate ---
        if self.mode_flags != 0 && self.counter + HOST_SYMBOLS > 0x7ffe {
            self.symbol_table_full = true;
            return None;
        }

        let mut sym = Symbol {
            value: 0,
            dispid: 0,
            token: 0,
            id: 0,
            flags: 0,
            attr: 0x3ff,
            name: name.to_string(),
        };
        if param_4 & 2 != 0 {
            sym.flags |= DECLARED;
        }

        if self.mode_flags != 0 {
            self.counter += 1;
        }
        sym.id = (self.counter as u16) << 1;

        let id = self.symbols.len();
        self.symbols.push(sym);
        self.by_key.insert(key, id);
        if self.mode_flags != 0 {
            self.name_index.push(id);
        }
        Some(id)
    }

    /// Interns the full set of keywords and operators.
    ///
    /// Walks the keyword/operator table and records: the token field on each
    /// symbol, the token→symbol table, the per-entry length, the `Left` string id,
    /// the reserved-word flag, and the `$`-suffix pair flags.
    pub fn intern_keywords(&mut self) -> u32 {
        // Already interned -> nothing to do.
        if self.flags6 & 2 != 0 {
            return 0;
        }
        // Adopt the parent LCID if linked.
        if let Some(parent_lcid) = self.parent_lcid {
            self.lcid = parent_lcid;
        }
        self.flags6 |= 2; // set the "interned" guard

        for (index, entry) in KEYWORD_TABLE.iter().enumerate() {
            let w0 = entry.w0;
            let w1 = entry.w1;
            let name = self.keyword_names[index];
            let token = (w0 & 0xffff) as u16;

            // In limited mode, intern only Left (0x6d) and Object (0x88).
            if self.mode_flags == 0 && token != 0x6d && token != 0x88 {
                continue;
            }

            if self.intern_keyword_entry(index, name, token, w1).is_none() {
                self.flags6 &= !2;
                return E_OUTOFMEMORY;
            }
        }
        0
    }

    /// Intern a single keyword-table entry: record length, token mapping,
    /// reserved/`Left` flags, and any `$`-stripped companion. Returns `None`
    /// on allocation failure.
    fn intern_keyword_entry(
        &mut self,
        index: usize,
        name: &'static str,
        token: u16,
        w1: u32,
    ) -> Option<()> {
        let len = name.len();
        self.keyword_len[index] = len as u8;

        let sym = self.intern_string(name, 4)?;

        self.symbols[sym].token = token as i16;
        self.token_table[token as usize] = Some(sym);

        if (w1 >> 4) & 1 == 0 {
            if token == 0x6d {
                // "Left": record its string id.
                self.field4 = self.symbols[sym].id;
            }
        } else {
            self.symbols[sym].flags |= 4; // reserved word
        }

        // trailing '$' -> also intern the '$'-stripped name and cross-flag
        if name.as_bytes()[len - 1] == b'$' {
            let stripped = &name[..len - 1];
            let s2 = self.intern_string(stripped, 4)?;
            self.symbols[sym].flags |= 1; // original (with '$'): flag 1
            self.symbols[s2].flags |= 2; // stripped form: flag 2
        }
        Some(())
    }

    // --- general identifier path --------------------------------------------

    /// Intern a user-defined identifier name, returning its arena index.
    pub fn intern_ident(&mut self, name: &str) -> Option<SymId> {
        let key = self.name_key(name);
        if let Some(&existing) = self.by_key.get(&key) {
            self.use_name(existing, &key, name);
            return Some(existing);
        }
        if self.mode_flags != 0 && self.counter + HOST_SYMBOLS > 0x7ffe {
            self.symbol_table_full = true;
            return None;
        }
        if self.mode_flags != 0 {
            self.counter += 1;
        }
        // A name no module has had so far starts as the libraries spell it.
        let (spelled, declared) = match self.earlier.names.get(&key) {
            Some(earlier) => earlier.clone(),
            None => (self.libraries.get(&key).unwrap_or(name).to_string(), false),
        };
        let sym = Symbol {
            value: 0,
            dispid: 0,
            token: 0,        // token = 0 → identifier
            id: (self.counter as u16) << 1,
            flags: if declared { DECLARED } else { 0 },
            attr: 0x3ff,
            name: spelled,
        };
        let id = self.symbols.len();
        self.symbols.push(sym);
        self.by_key.insert(key.clone(), id);
        if self.mode_flags != 0 {
            self.name_index.push(id);
        }
        self.use_name(id, &key, name);
        Some(id)
    }

    /// Notes that the module writes the name `id` as `written`. A name written in other letter
    /// case than it has takes the spelling of the first library that has it, else the written
    /// one, which every use of the name then shows, until a declaration has settled it.
    fn use_name(&mut self, id: SymId, key: &str, written: &str) {
        let sym = &self.symbols[id];
        if sym.flags & DECLARED != 0 || sym.name == written || written.chars().count() > sym.name.chars().count() {
            return;
        }
        let libraries = Arc::clone(&self.libraries);
        self.respell(id, libraries.get(key).unwrap_or(written));
    }

    /// Gives the names of the libraries the module sees: those referenced before it in the
    /// project. Called before the module is read. The words of the language are names like
    /// others, and take a library's spelling only where the module writes them.
    pub fn set_library_names(&mut self, libraries: Arc<LibraryNames>) {
        self.libraries = libraries;
    }

    /// Reads the module as one that follows those `earlier` comes from. Called once the words of
    /// the language are interned and before the module is read.
    pub fn continue_from(&mut self, earlier: NameSpellings) {
        for (key, &id) in &self.by_key {
            if let Some((name, declared)) = earlier.names.get(key) {
                let sym = &mut self.symbols[id];
                sym.name.clone_from(name);
                sym.flags |= if *declared { DECLARED } else { 0 };
            }
        }
        self.earlier = earlier;
    }

    /// The spellings after this module, for the next one, or for [`Self::apply_spellings`] when
    /// it is the last.
    pub fn spellings(&self) -> NameSpellings {
        let mut names = self.earlier.names.clone();
        names.extend(self.by_key.iter().map(|(key, &id)| {
            let sym = &self.symbols[id];
            (key.clone(), (sym.name.clone(), sym.flags & DECLARED != 0))
        }));
        NameSpellings { names }
    }

    /// Spells every name of this module as `last` does, which are the spellings after the last
    /// module of the project.
    pub fn apply_spellings(&mut self, last: &NameSpellings) {
        for (key, &id) in &self.by_key {
            if let Some((name, _)) = last.names.get(key) {
                self.symbols[id].name.clone_from(name);
            }
        }
    }

    /// Settles the spelling of a symbol at a declaration that writes it `name`: only another
    /// declaration changes it from then on.
    pub fn declare_ident(&mut self, id: SymId, name: &str) {
        self.symbols[id].flags |= DECLARED;
        self.respell(id, name);
    }

    /// Declares `name` where no token of the module spells it: the name of the module itself, or
    /// the library of a `Declare`.
    pub fn declare_name(&mut self, name: &str) {
        if let Some(id) = self.intern_ident(name) {
            self.declare_ident(id, name);
        }
    }

    /// Spells a symbol `name`, unless that is longer than its spelling.
    fn respell(&mut self, id: SymId, name: &str) {
        let sym = &mut self.symbols[id];
        if sym.name != name && name.chars().count() <= sym.name.chars().count() {
            sym.name = name.to_string();
        }
    }

    /// Return the canonical name for a symbol by arena index.
    /// Returns "" when `id` is out of range.
    pub fn sym_name(&self, id: usize) -> &str {
        self.symbols.get(id).map(|s| s.name.as_str()).unwrap_or("")
    }

    /// Set the "verbatim / bracketed" flag (bit 7) on a symbol.
    pub fn set_verbatim_flag(&mut self, id: SymId) {
        self.symbols[id].flags |= 0x80;
    }

    /// Returns the name of a keyword by its index.
    pub fn keyword_string(index: usize) -> &'static str {
        KEYWORD_TABLE[index].name
    }
}

fn dbcs_code_page_of(lcid: u32) -> Option<u16> {
    match lcid & 0x3ff {
        0x11 => Some(932),
        0x12 => Some(949),
        0x04 => Some(if matches!(lcid, 0x0804 | 0x1004) { 936 } else { 950 }),
        _ => None,
    }
}

/// [`ScannerContext::name_key`] for a module of the language `lcid`.
fn name_key_in(lcid: u32, name: &str) -> String {
    match dbcs_code_page_of(lcid).and_then(CodePage::from_number) {
        Some(page) => page.name_key(&ansi_bytes(name)).into_iter().map(ansi_char).collect(),
        None => fold_name(name),
    }
}

/// A name as symbols are keyed: letters fold to lower case, the ASCII ones, the accented
/// Latin-1 ones (A-grave to Thorn, except the multiplication sign) and the four Windows-1252
/// letters outside Latin-1 (S-caron, OE, Z-caron, Y-diaeresis) along with them.
pub fn fold_name(name: &str) -> String {
    name.chars()
        .map(|c| match c {
            '\u{c0}'..='\u{de}' if c != '\u{d7}' => char::from_u32(c as u32 + 0x20).unwrap_or(c),
            '\u{160}' | '\u{152}' | '\u{17d}' => char::from_u32(c as u32 + 1).unwrap_or(c),
            '\u{178}' => '\u{ff}',
            _ => c.to_ascii_lowercase(),
        })
        .collect()
}

// ── Char-class table ──────────────────────────────────────────────────────────

/// Char-class dispatch table.
///
/// Covers byte values 0x00–0xFF.
pub const CHAR_CLASSES: [u8; 256] = [
    // 0x00–0x0f  NUL + control → class 0 (end-of-source sentinel / skip)
    0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
    0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
    // 0x10–0x1f  more controls; 0x14 = class 1 (EOL marker)
    0x00, 0x00, 0x00, 0x00, 0x01, 0x02, 0x02, 0x03,
    0x03, 0x03, 0x03, 0x03, 0x03, 0x04, 0xb7, 0xb7,
    // 0x20–0x2f  space · ! " # $ % & ' ( ) * + , - . /
    0x05, 0x06, 0x07, 0x08, 0x09, 0x0a, 0x0b, 0x0c,
    0x0d, 0x0e, 0x0f, 0x10, 0x11, 0x12, 0x13, 0x14,
    // 0x30–0x3f  0–9 : ; < = > ?
    0x15, 0x16, 0x17, 0x18, 0x19, 0x1a, 0x1b, 0x1c,
    0x1d, 0x1e, 0x1f, 0x20, 0x21, 0x22, 0x23, 0x24,
    // 0x40–0x4f  @ A B C D E F G H I J K L M N O
    0x25, 0x26, 0x27, 0x28, 0x29, 0x2a, 0x2b, 0x2c,
    0xb7, 0x2d, 0x2e, 0x2f, 0x30, 0x31, 0x32, 0x33,
    // 0x50–0x5f  P Q R S T U V W X Y Z [ \ ] ^ _
    0x34, 0x35, 0x36, 0x37, 0x38, 0x39, 0x3a, 0x3a,
    0x3b, 0x3b, 0x3c, 0x3d, 0x3e, 0x3f, 0x40, 0x41,
    // 0x60–0x6f  ` a b c d e f g h i j k l m n o
    0xb7, 0x42, 0x43, 0x44, 0x45, 0x46, 0x47, 0x48,
    0x49, 0x4a, 0x4b, 0x4c, 0xb7, 0x4d, 0x4e, 0x4f,
    // 0x70–0x7f  p q r s t u v w x y z { | } ~ DEL
    0x50, 0x51, 0x52, 0x53, 0x54, 0x55, 0x56, 0x57,
    0x58, 0x59, 0x5a, 0x5a, 0x5a, 0xb7, 0xb7, 0xb7,
    // 0x80–0x8f  extended Latin (Windows-1252)
    0xb7, 0xb7, 0xb7, 0xb7, 0x5b, 0x5b, 0x5b, 0x5b,
    0x5b, 0x5b, 0x5c, 0xb7, 0xb7, 0x5d, 0x5d, 0xb7,
    // 0x90–0x9f
    0xb7, 0x5e, 0x5f, 0x60, 0x61, 0x62, 0x63, 0xb7,
    0x64, 0x65, 0x65, 0x66, 0x66, 0x67, 0x68, 0x69,
    // 0xa0–0xaf
    0x6a, 0x6a, 0x6a, 0x6b, 0xb7, 0x6c, 0x6d, 0x6e,
    0x6f, 0x70, 0x71, 0x72, 0x73, 0x74, 0x75, 0x76,
    // 0xb0–0xbf
    0x77, 0x78, 0x79, 0x7a, 0x7b, 0x7c, 0x7d, 0x7e,
    0x7f, 0x80, 0x81, 0x82, 0x83, 0x84, 0x84, 0x85,
    // 0xc0–0xcf
    0x86, 0x87, 0x88, 0x89, 0x89, 0x8a, 0x8b, 0x8c,
    0x8c, 0x8d, 0x8e, 0x8f, 0x90, 0x91, 0x92, 0x93,
    // 0xd0–0xdf
    0x94, 0x95, 0x96, 0x96, 0x96, 0x96, 0x96, 0x96,
    0x96, 0x96, 0x96, 0x96, 0x96, 0x96, 0x97, 0x98,
    // 0xe0–0xef
    0x99, 0x9a, 0x9a, 0x9b, 0x9c, 0x9d, 0x9e, 0x9f,
    0xa0, 0xa1, 0xa2, 0xa3, 0xa3, 0xb7, 0xb7, 0xa4,
    // 0xf0–0xff
    0xa5, 0xa6, 0xa7, 0xa8, 0xa9, 0xaa, 0xab, 0xac,
    0xad, 0xae, 0xb7, 0xaf, 0xb7, 0xb7, 0xb0, 0xb1,
];

/// Returns true if `b` may *continue* (not start) a VBA identifier.
#[inline]
fn is_ident_continue(b: u8) -> bool {
    matches!(b, b'A'..=b'Z' | b'a'..=b'z' | b'0'..=b'9' | b'_' | 0x80..=0xFF)
}

/// The character a source byte stands for in the Windows ANSI code page (1252): the bytes
/// 0x80-0x9F that name no character stand for themselves.
fn ansi_char(b: u8) -> char {
    const HIGH: [u32; 32] = [
        0x20AC, 0x81, 0x201A, 0x0192, 0x201E, 0x2026, 0x2020, 0x2021, 0x02C6, 0x2030, 0x0160, 0x2039, 0x0152, 0x8D, 0x017D,
        0x8F, 0x90, 0x2018, 0x2019, 0x201C, 0x201D, 0x2022, 0x2013, 0x2014, 0x02DC, 0x2122, 0x0161, 0x203A, 0x0153, 0x9D,
        0x017E, 0x0178,
    ];
    match b {
        0x80..=0x9F => char::from_u32(HIGH[(b - 0x80) as usize]).unwrap_or(b as char),
        _ => b as char,
    }
}

/// The source byte that the character `c` of a name stands for.
fn ansi_byte(c: char) -> u8 {
    u8::try_from(u32::from(c))
        .ok()
        .filter(|b| ansi_char(*b) == c)
        .unwrap_or_else(|| (0x80u8..=0x9F).find(|b| ansi_char(*b) == c).unwrap_or(b'?'))
}

/// The source bytes that a name in the symbol table stands for.
pub fn ansi_bytes(name: &str) -> Vec<u8> {
    name.chars().map(ansi_byte).collect()
}

/// True when `c` is the character that some source byte from 0x80 up stands for: such a byte
/// is a letter in a name.
pub fn is_high_ansi_char(c: char) -> bool {
    (0x80u8..=0xFF).any(|b| ansi_char(b) == c)
}

/// True if `b` can begin an identifier (or a bracketed/member name).
#[inline]
fn is_ident_start(b: u8) -> bool {
    matches!(b, b'A'..=b'Z' | b'a'..=b'z' | b'_' | b'[' | 0x80..=0xFF)
}

// ── Date literal parser ───────────────────────────────────────────────────────

/// Convert a Gregorian year/month/day to days since the proleptic Gregorian
/// epoch (March 1, 0000).
fn gregorian_to_days(y: i32, m: i32, d: i32) -> i32 {
    let y = if m <= 2 { y - 1 } else { y };
    let era = if y >= 0 { y } else { y - 399 } / 400;
    let yoe = y - era * 400;
    let m_adj = if m > 2 { m - 3 } else { m + 9 };
    let doy = (153 * m_adj + 2) / 5 + d - 1;
    let doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
    era * 146097 + doe
}

/// VBA date serial for a given Gregorian date.
///
/// Epoch = December 30, 1899 (serial 0).
fn vba_date_serial(y: i32, m: i32, d: i32) -> f64 {
    const VBA_EPOCH: i32 = 693899; // gregorian_to_days(1899, 12, 30)
    (gregorian_to_days(y, m, d) - VBA_EPOCH) as f64
}

/// Expand a two-digit year: 00–49 → 2000–2049, 50–99 → 1950–1999.
fn expand_two_digit_year(yy: i32) -> i32 {
    if yy < 50 { 2000 + yy } else { 1900 + yy }
}

const MONTH_NAMES: [&str; 12] = [
    "january", "february", "march", "april", "may", "june",
    "july", "august", "september", "october", "november", "december",
];
const WEEKDAY_NAMES: [&str; 7] = [
    "sunday", "monday", "tuesday", "wednesday", "thursday", "friday", "saturday",
];

/// One lexical piece of the text between the `#` marks of a date literal.
#[derive(Clone, Copy, PartialEq, Debug)]
enum DateTok<'a> {
    Num { value: i32, digits: usize },
    Word(&'a str),
    Colon,
    Slash,
    Dash,
    Comma,
}

/// Split the body of a date literal; `None` when it holds any other character.
fn lex_date_text(s: &str) -> Option<Vec<DateTok<'_>>> {
    let bytes = s.as_bytes();
    let mut out = Vec::new();
    let mut i = 0;
    while i < bytes.len() {
        match bytes[i] {
            b' ' | b'\t' => i += 1,
            b',' => { out.push(DateTok::Comma); i += 1; }
            // A period between numbers separates the parts of a time; after a word it is dropped.
            b'.' => {
                push_period(&mut out, bytes, i)?;
                i += 1;
            }
            b':' => { out.push(DateTok::Colon); i += 1; }
            b'/' => { out.push(DateTok::Slash); i += 1; }
            b'-' => { out.push(DateTok::Dash); i += 1; }
            b'0'..=b'9' => {
                let (tok, next) = lex_number(s, i)?;
                out.push(tok);
                i = next;
            }
            b'A'..=b'Z' | b'a'..=b'z' => {
                let (tok, next) = lex_word(s, i);
                out.push(tok);
                i = next;
            }
            _ => return None,
        }
    }
    Some(out)
}

/// Reads the period at `bytes[i]`: a time separator after a number that a digit follows, nothing
/// after a word; `None` anywhere else.
fn push_period<'a>(out: &mut Vec<DateTok<'a>>, bytes: &[u8], i: usize) -> Option<()> {
    match out.last() {
        Some(DateTok::Num { .. }) if bytes.get(i + 1).is_some_and(|d| d.is_ascii_digit()) => {
            out.push(DateTok::Colon)
        }
        Some(DateTok::Word(_)) => {}
        _ => return None,
    }
    Some(())
}

/// The number that starts at byte `start` of `s`, and where it ends.
fn lex_number(s: &str, start: usize) -> Option<(DateTok<'_>, usize)> {
    let bytes = s.as_bytes();
    let mut i = start;
    while i < bytes.len() && bytes[i].is_ascii_digit() { i += 1; }
    let value = s[start..i].parse::<i32>().ok()?;
    Some((DateTok::Num { value, digits: i - start }, i))
}

/// The word that starts at byte `start` of `s`, and where it ends.
fn lex_word(s: &str, start: usize) -> (DateTok<'_>, usize) {
    let bytes = s.as_bytes();
    let mut i = start;
    while i < bytes.len() && bytes[i].is_ascii_alphabetic() { i += 1; }
    // A word that reads as an AM/PM designator takes the digits and letters
    // written straight after it (`A1`, `PM2x`).
    if bytes.get(i).is_some_and(u8::is_ascii_digit) && designator(&s[start..i]).is_some() {
        while i < bytes.len() && bytes[i].is_ascii_alphanumeric() { i += 1; }
    }
    (DateTok::Word(&s[start..i]), i)
}

/// Whether `word` reads as an AM/PM designator, and which one (`true` for PM): `A` or `P`
/// alone or followed by a digit, or a word that starts with `AM` or `PM`.
fn designator(word: &str) -> Option<bool> {
    let b = word.as_bytes();
    let first = b.first()?.to_ascii_lowercase();
    if first != b'a' && first != b'p' {
        return None;
    }
    let reads_as_designator = match b.get(1).map(u8::to_ascii_lowercase) {
        None | Some(b'm') => true,
        Some(c) => c.is_ascii_digit(),
    };
    reads_as_designator.then_some(first == b'p')
}

/// `AM` or `PM` followed by letters that read as a designator again is the two of them
/// written together (`AMPM`): the first two letters.
fn doubled_designator(word: &str) -> Option<&str> {
    let head = word.get(..2)?;
    (matches!(head.to_ascii_lowercase().as_str(), "am" | "pm") && designator(word.get(2..)?).is_some()).then_some(head)
}

/// Whether `word` is exactly an AM/PM designator: `A`, `AM`, `P` or `PM`.
fn exact_meridiem(word: &str) -> bool {
    matches!(word.to_ascii_lowercase().as_str(), "a" | "am" | "p" | "pm")
}

/// Whether the date separators (`/`, `-`, `,`) of the text that is left once the time is taken
/// out each stand between two parts of the date: none first, none last, none beside another.
fn separators_between_parts(rest: &[DateTok]) -> bool {
    let is_sep = |t: &DateTok| matches!(t, DateTok::Slash | DateTok::Dash | DateTok::Comma);
    if rest.first().is_some_and(is_sep) || rest.last().is_some_and(is_sep) {
        return false;
    }
    !rest.windows(2).any(|w| is_sep(&w[0]) && is_sep(&w[1]))
}

fn month_from_word(w: &str) -> Option<i32> {
    // Any prefix of a month's name of at least three letters.
    let w = w.to_ascii_lowercase();
    if w.len() < 3 {
        return None;
    }
    MONTH_NAMES.iter().position(|m| m.starts_with(&w)).map(|i| i as i32 + 1)
}

fn is_weekday_word(w: &str) -> bool {
    let w = w.to_ascii_lowercase();
    w.len() >= 3
        && WEEKDAY_NAMES.iter().any(|d| *d == w || (w.len() == 3 && d[..3] == w))
}

fn days_in_month(y: i32, m: i32) -> i32 {
    match m {
        1 | 3 | 5 | 7 | 8 | 10 | 12 => 31,
        4 | 6 | 9 | 11 => 30,
        _ => if (y % 4 == 0 && y % 100 != 0) || y % 400 == 0 { 29 } else { 28 },
    }
}

/// A year as written: two digits expand, the result must lie in 100..=9999.
fn full_year(value: i32, digits: usize) -> Option<i32> {
    // A year below 100 expands, however many zeros pad it (`050` is 1950).
    let y = if value < 100 && digits <= 3 { expand_two_digit_year(value) } else { value };
    (100..=9999).contains(&y).then_some(y)
}

fn valid_serial(y: i32, m: i32, d: i32) -> Option<f64> {
    ((1..=12).contains(&m) && d >= 1 && d <= days_in_month(y, m))
        .then(|| vba_date_serial(y, m, d))
}

/// The year of the system clock, which a date written without a year takes.
pub fn current_year() -> i32 {
    let secs = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map_or(0, |d| d.as_secs() as i64);
    let days = (secs / 86400) as i32 + 719468; // days since 0000-03-01
    let era = days / 146097;
    let doe = days - era * 146097;
    let yoe = (doe - doe / 1460 + doe / 36524 - doe / 146096) / 365;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let m = (5 * doy + 2) / 153;
    let year = yoe + era * 400;
    if m >= 10 { year + 1 } else { year }
}

/// Date part made of numbers only: `m/d/y`, or `y/m/d` for a leading year; with two numbers,
/// `m/d` of the current year, `y/m` for a leading year or `m/y` for a trailing one.
fn numeric_date(nums: &[(i32, usize)]) -> Option<f64> {
    if let [(a, ad), (b, bd)] = *nums {
        let year_like = |v: i32, d: usize| d >= 3 || v > 31;
        if year_like(a, ad) {
            return valid_serial(full_year(a, ad)?, b, 1);
        }
        if year_like(b, bd) {
            return valid_serial(full_year(b, bd)?, a, 1);
        }
        // Two small numbers: month and day, day and month (a first field that cannot be a
        // month), or a month with a two-digit year on either side.
        let this_year = current_year();
        return valid_serial(this_year, a, b)
            .or_else(|| valid_serial(this_year, b, a))
            .or_else(|| valid_serial(full_year(b, bd)?, a, 1))
            .or_else(|| valid_serial(full_year(a, ad)?, b, 1));
    }
    let [(a, ad), (b, _), (c, cd)] = *nums else { return None };
    if ad >= 3 || a > 31 {
        valid_serial(full_year(a, ad)?, b, c)
    } else if a > 12 && b <= 12 {
        // A first field that cannot be a month is the day: `13/1/2000` is the 13th of January.
        valid_serial(full_year(c, cd)?, b, a)
    } else {
        valid_serial(full_year(c, cd)?, a, b)
    }
}

/// Date part with a month name and one or two numbers. A date needs a year,
/// so a lone day is not a literal; a lone year means the first of the month.
fn named_date(month: i32, nums: &[(i32, usize)]) -> Option<f64> {
    let year_like = |v: i32, d: usize| d >= 3 || v > 31;
    match *nums {
        [(v, d)] if year_like(v, d) => valid_serial(full_year(v, d)?, month, 1),
        // A day alone is a day of the current year.
        [(v, d)] => valid_serial(current_year(), month, v).or_else(|| valid_serial(full_year(v, d)?, month, 1)),
        [(a, ad), (b, bd)] => {
            if year_like(a, ad) {
                valid_serial(full_year(a, ad)?, month, b)
            } else {
                valid_serial(full_year(b, bd)?, month, a)
            }
        }
        _ => None,
    }
}

/// The time of day as a fraction of a day: `H:M[:S]` with optional AM/PM, or
/// an hour followed by AM/PM.
fn time_fraction(hour: i32, minute: i32, second: i32, meridiem: Option<bool>) -> Option<f64> {
    if !(0..=23).contains(&hour) {
        return None;
    }
    // A meridiem shifts an hour of 12 or less; a later hour stands as written.
    let hour = match meridiem {
        Some(false) if hour == 12 => 0,
        Some(true) if hour < 12 => hour + 12,
        _ => hour,
    };
    if !(0..=59).contains(&minute) || !(0..=59).contains(&second) {
        return None;
    }
    Some((hour * 3600 + minute * 60 + second) as f64 / 86400.0)
}

/// Parse a VBA date/time literal's inner text into a serial, or `None` if the
/// text is not a valid date/time literal.
///
/// The `None` case is essential: a `#…#` run is only a literal when its body is
/// a real date or time. `Close #1, #2` puts two `#` on one line, and without
/// this check the scanner would greedily fuse `#1, #` into a bogus date literal.
fn parse_vba_date_literal(s: &str) -> Option<f64> {
    let mut toks = lex_date_text(s)?;
    // A designator opens the text: any word that reads as one.
    let lead = toks.first().and_then(|t| match t {
        DateTok::Word(w) => designator(w),
        _ => None,
    });
    if lead.is_some() {
        toks.remove(0);
    }
    if toks.is_empty() {
        return None;
    }
    let extra_designator = fold_extra_designator(&mut toks);
    let (meridiem, meridiem_at, mut rest) = split_meridiem(toks)?;
    // The designator that opens the text stands for the time when no other follows it.
    let (meridiem, meridiem_at) = place_leading_designator(lead, meridiem, meridiem_at)?;
    // A meridiem opens the text or follows the number that ends the time.
    let leading_meridiem = meridiem.is_some() && meridiem_at == 0;
    if meridiem.is_some() && !leading_meridiem && !matches!(rest.get(meridiem_at - 1), Some(DateTok::Num { .. })) {
        return None;
    }
    let time = read_time(&mut rest, meridiem, meridiem_at, leading_meridiem)?;
    if !separators_between_parts(&rest) {
        return None;
    }
    let (nums, month, has_sep) = split_date_parts(&rest)?;
    let date = match (month, nums.is_empty()) {
        (None, true) => {
            if has_sep || extra_designator { return None; }
            return time;
        }
        (None, false) => numeric_date(&nums)?,
        (Some(m), _) => named_date(m, &nums)?,
    };
    // Before the epoch the fraction of a date is the time of day counted as a magnitude.
    let time = time.unwrap_or(0.0);
    Some(if date < 0.0 { date - time } else { date + time })
}

/// After a time and its designator, a numeric date may open with one more designator: takes it
/// out of the tokens, or splits it off a word that holds both, and says whether there was one.
fn fold_extra_designator(toks: &mut Vec<DateTok<'_>>) -> bool {
    let Some(k) = designator_after_time(toks) else { return false };
    let numeric_date = toks.iter().all(|t| matches!(t, DateTok::Word(w) if designator(w).is_some()) || !matches!(t, DateTok::Word(_)));
    let doubled = match toks[k] {
        DateTok::Word(w) => doubled_designator(w),
        _ => None,
    };
    if let (true, Some(head)) = (numeric_date, doubled) {
        // The word is the time's designator and the extra one together.
        toks[k] = DateTok::Word(head);
        return true;
    }
    if numeric_date && matches!(toks.get(k + 1), Some(DateTok::Word(w)) if designator(w).is_some()) {
        toks.remove(k + 1);
        return true;
    }
    false
}

/// The place of the first AM/PM word that follows a number, when all that comes before it is
/// the time.
fn designator_after_time(toks: &[DateTok<'_>]) -> Option<usize> {
    toks.iter()
        .enumerate()
        .position(|(k, t)| {
            k > 0
                && matches!(toks[k - 1], DateTok::Num { .. })
                && matches!(t, DateTok::Word(w) if exact_meridiem(w) || doubled_designator(w).is_some())
        })
        .filter(|&k| only_time_before(toks, k))
}

/// Whether all that comes before the designator at `k` is the time: `Num (: Num)*`.
fn only_time_before(toks: &[DateTok<'_>], k: usize) -> bool {
    let mut start = k - 1;
    while start >= 2 && toks[start - 1] == DateTok::Colon && matches!(toks[start - 2], DateTok::Num { .. }) {
        start -= 2;
    }
    start == 0
}

/// Takes the AM/PM word out of the tokens: whether it is PM, where it stood among the rest, and
/// the rest. `None` for a second one, or a weekday name.
fn split_meridiem(toks: Vec<DateTok<'_>>) -> Option<(Option<bool>, usize, Vec<DateTok<'_>>)> {
    let mut meridiem = None;
    let mut meridiem_at = 0;
    let mut rest: Vec<DateTok> = Vec::new();
    for t in toks {
        match t {
            DateTok::Word(w) if exact_meridiem(w) => {
                // One meridiem at most.
                if meridiem.is_some() {
                    return None;
                }
                meridiem = Some(w.to_ascii_lowercase().starts_with('p'));
                meridiem_at = rest.len();
            }
            // A weekday name makes the text invalid.
            DateTok::Word(w) if is_weekday_word(w) => return None,
            other => rest.push(other),
        }
    }
    Some((meridiem, meridiem_at, rest))
}

/// The designator that opens the text stands for the time when no other follows it; a second
/// one in front of the time makes the text invalid.
fn place_leading_designator(lead: Option<bool>, meridiem: Option<bool>, meridiem_at: usize) -> Option<(Option<bool>, usize)> {
    if meridiem.is_none() {
        return Some((lead, 0));
    }
    if lead.is_some() && meridiem_at == 0 {
        return None;
    }
    Some((meridiem, meridiem_at))
}

/// Takes the time out of `rest` and returns it. The time is `Num (: Num)+`, or the last
/// number before AM/PM.
fn read_time(rest: &mut Vec<DateTok<'_>>, meridiem: Option<bool>, meridiem_at: usize, leading_meridiem: bool) -> Option<Option<f64>> {
    if let Some(c) = rest.iter().position(|t| *t == DateTok::Colon) {
        let num_at = |i: usize| match rest.get(i) {
            Some(DateTok::Num { value, .. }) => Some(*value),
            _ => None,
        };
        let start = c.checked_sub(1)?;
        let hour = num_at(start)?;
        let minute = num_at(c + 1)?;
        let (second, end) = if rest.get(c + 2) == Some(&DateTok::Colon) {
            (num_at(c + 3)?, c + 3)
        } else {
            (0, c + 1)
        };
        if meridiem.is_some() && !leading_meridiem && end + 1 != meridiem_at {
            return None;
        }
        let time = time_fraction(hour, minute, second, meridiem)?;
        rest.drain(start..=end);
        return Some(Some(time));
    }
    match meridiem {
        // An hour alone before the meridiem. (`AM 1/1/2000` has nothing for it to qualify.)
        Some(pm) if !leading_meridiem => {
            let DateTok::Num { value, .. } = rest[meridiem_at - 1] else { return None };
            let time = time_fraction(value, 0, 0, Some(pm))?;
            rest.remove(meridiem_at - 1);
            Some(Some(time))
        }
        _ => Some(None),
    }
}

/// The numbers (with their digit counts), the month named, and whether a separator was seen.
type DateParts = (Vec<(i32, usize)>, Option<i32>, bool);

/// The numbers, the month name and whether a separator stands among the date's tokens.
/// `None` for a second month name or a colon left over.
fn split_date_parts(rest: &[DateTok<'_>]) -> Option<DateParts> {
    let mut nums: Vec<(i32, usize)> = Vec::new();
    let mut month: Option<i32> = None;
    let mut has_sep = false;
    for t in rest {
        match *t {
            DateTok::Num { value, digits } => nums.push((value, digits)),
            DateTok::Word(w) => {
                if month.is_some() { return None; }
                month = Some(month_from_word(w)?);
            }
            DateTok::Slash | DateTok::Dash | DateTok::Comma => has_sep = true,
            DateTok::Colon => return None,
        }
    }
    Some((nums, month, has_sep))
}

// ── Scanner ───────────────────────────────────────────────────────────────────

/// The outcome of [`Scanner::ordinal_start`].
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum OrdinalStart {
    /// The text starts with an Integer or Long number.
    WholeNumber,
    /// The text starts with something else: no number, or a fraction, an exponent or a
    /// floating or currency suffix.
    NotAWholeNumber,
    /// The text starts like a number that cannot be read.
    Failed(NumberFailure),
}

/// What a byte at the start of a token is, when it is a control character.
enum ControlByte {
    /// Blank, or the end of a piece's text: nothing to read.
    Skip,
    /// A control character that no token can hold.
    Invalid,
    /// Not a control character.
    Text,
}

/// Per-statement tokenizer.
pub struct Scanner<'a> {
    ctx: &'a mut ScannerContext,
    /// The text as read: the source with a NUL where a piece starts inside its physical line.
    src: std::borrow::Cow<'a, [u8]>,
    /// Where in `src` those NULs are.
    separators: Vec<u32>,
    /// The first limit the text breaks.
    read_problem: Option<ReadProblem>,
    /// What the limits on the text are measured on.
    limits: LineLimits,
    /// Current byte offset into `src`.
    pos: usize,
    /// Scratch buffer for identifier and literal accumulation.
    tok_buf: String,
    /// The token returned last was a `.` or `!` that introduces a member name.
    after_member_operator: bool,
    /// The name read last is longer than a name may be.
    name_too_long: bool,
    /// Where the names that are too long start in the source.
    long_names: Vec<u32>,
    /// The words of the last two lines as they are written, with where each starts.
    words: Vec<(u32, String)>,
    /// Where in `words` the last line begins.
    last_line: usize,
}

impl<'a> Scanner<'a> {
    /// Settles the spelling of the name `tok`, which a declaration writes; see
    /// [`ScannerContext::declare_ident`].
    pub fn declare(&mut self, tok: &Token) {
        let Some(sym) = tok.sym else { return };
        let Some((_, written)) = self.words.iter().rev().find(|(start, _)| *start == tok.span.start) else {
            return;
        };
        self.ctx.declare_ident(sym, written);
    }

    /// Notes that a line has ended, continuations included.
    pub fn end_line(&mut self) {
        self.words.drain(..self.last_line);
        self.last_line = self.words.len();
    }

    /// Return the canonical name for a symbol by id.
    pub fn sym_name(&self, id: u32) -> &str {
        self.ctx.sym_name(id as usize)
    }

    /// What a name is compared by; see [`ScannerContext::name_key`].
    pub fn name_key(&self, name: &str) -> String {
        self.ctx.name_key(name)
    }

    /// The keyword a symbol is the name of (a bracketed name carries the symbol of the word it
    /// spells), or `None` for a symbol that is no keyword.
    pub fn keyword_of(&self, sym: u32) -> Option<Kw> {
        let token = self.ctx.symbols.get(sym as usize)?.token;
        if token > 0 {
            Kw::from_token_id(token as u16)
        } else {
            None
        }
    }

    /// The symbol that stands for `name` (the one already interned for it, or a new one).
    pub fn symbol_for(&mut self, name: &str) -> u32 {
        if let Some(&existing) = self.ctx.by_key.get(&self.ctx.name_key(name)) {
            return existing as u32;
        }
        self.ctx.intern_ident(name).unwrap_or(0) as u32
    }

    /// Whether a name was refused because the symbol table is full.
    pub fn symbol_table_full(&self) -> bool {
        self.ctx.symbol_table_full
    }

    /// True if the symbol is a reserved word (which can never name a
    /// variable or a type); false for identifiers and contextual keywords.
    pub fn is_reserved(&self, id: u32) -> bool {
        self.ctx.symbols.get(id as usize).is_some_and(|s| s.flags & 4 != 0)
    }

    /// The keyword a symbol spells, or `None` for a name that is no keyword.
    pub fn symbol_keyword(&self, id: u32) -> Option<Kw> {
        let token = self.ctx.symbols.get(id as usize)?.token;
        if token > 0 { Kw::from_token_id(token as u16) } else { None }
    }

    /// True if the symbol is a keyword spelled with a trailing `$` (`Mid$`, `Date$`): a
    /// name of that kind is a keyword word, never a name with a type-declaration character.
    pub fn is_dollar_word(&self, id: u32) -> bool {
        self.ctx.symbols.get(id as usize).is_some_and(|s| s.flags & 1 != 0)
    }

    /// The first limit the text breaks (too many pieces in a logical line, too many
    /// lines in the module), if any.
    pub fn read_problem(&self) -> Option<ReadProblem> {
        self.read_problem
    }

    /// Declares the text before `header_end` to be header lines that are not code, such as a
    /// designer section that was blanked: they do not count toward the limit on the lines of a
    /// module.
    pub fn set_header_end(&mut self, header_end: u32) {
        self.read_problem = self.limits.problem(header_end);
    }

    /// The context the scanner works in.
    pub fn context(&mut self) -> &mut ScannerContext {
        &mut *self.ctx
    }

    /// Whether the name that starts at `offset` in the source is longer than a name may be.
    pub fn is_long_name(&self, offset: u32) -> bool {
        self.long_names.contains(&offset)
    }

    /// Whether the NUL at `pos` is one that stands between two pieces of a line.
    fn is_separator(&self, pos: usize) -> bool {
        self.separators.binary_search(&(pos as u32)).is_ok()
    }

    /// Create a scanner for `src`, borrowing `ctx` for symbol interning.
    pub fn new(ctx: &'a mut ScannerContext, src: &'a [u8]) -> Self {
        let read = line_reader::read(src);
        Self {
            ctx,
            src: read.text,
            separators: read.separators,
            read_problem: read.problem,
            limits: read.limits,
            pos: 0,
            tok_buf: String::with_capacity(64),
            after_member_operator: false,
            name_too_long: false,
            long_names: Vec::new(),
            words: Vec::new(),
            last_line: 0,
        }
    }

    /// What the number scanner makes of the text that follows the `#` of a `Declare` alias
    /// ordinal: it must start with a whole number (blanks before it are not skipped), and
    /// what comes after that number is not looked at.
    pub fn ordinal_start(&mut self, text: &[u8]) -> OrdinalStart {
        let starts_number = match text.first() {
            Some(b'0'..=b'9' | b'.' | b'&') => true,
            Some(_) => text.len() >= 2 && {
                let probe = Scanner::new(&mut *self.ctx, text);
                probe.full_width_at(0).is_some()
            },
            None => false,
        };
        if !starts_number {
            return OrdinalStart::NotAWholeNumber;
        }
        let mut scanner = Scanner::new(&mut *self.ctx, text);
        let token = scanner.scan_token();
        match (token.kind, token.lit) {
            (TokenKind::IntLit | TokenKind::LongLit, _) => OrdinalStart::WholeNumber,
            (TokenKind::Error, Some(Lit::Failed(failure))) => OrdinalStart::Failed(failure),
            _ => OrdinalStart::NotAWholeNumber,
        }
    }

    /// Return the next token from the source, advancing the position.
    pub fn next_token(&mut self) -> Token {
        self.name_too_long = false;
        let mut tok = self.scan_token();
        if !self.separators.is_empty() {
            let start = line_reader::source_offset(&self.separators, tok.span.start as usize);
            let end = line_reader::source_offset(&self.separators, (tok.span.start + tok.span.len) as usize);
            tok.span = Span { start, len: end - start };
        }
        if self.name_too_long {
            self.long_names.push(tok.span.start);
        }
        self.after_member_operator = matches!(tok.kind, TokenKind::Kw(Kw::Dot) | TokenKind::Kw(Kw::Bang));
        tok
    }

    fn scan_token(&mut self) -> Token {
        loop {
            let start = self.pos;
            let b = match self.advance() {
                None => return Token::eof(self.pos as u32),
                Some(b) => b,
            };
            // A tab in a source file is whitespace between tokens.
            if b == b'\t' {
                continue;
            }
            match self.classify_control(b, start) {
                ControlByte::Skip => continue,
                ControlByte::Invalid => return Token::error(self.span(start)),
                ControlByte::Text => {}
            }
            // A full-width form of an ASCII character is read as that character.
            let b = match self.full_width_at(start) {
                Some((ascii, _)) => {
                    self.pos += 1;
                    ascii
                }
                None => b,
            };
            // Another double-byte character starts a name, or is no character of the language.
            if let Some((page, code)) = self.double_byte_char(start) {
                if page.begins_name(code) {
                    return self.scan_ident(b, start);
                }
                if page.ascii_of(code).is_none() {
                    self.pos = start + 2;
                    return Token::error(self.span(start));
                }
            }
            if let Some(tok) = self.scan_by_class(b, start) {
                return tok;
            }
        }
    }

    /// What a byte that starts a token is when it is not text: blank, invalid or the end of what
    /// a piece holds.
    fn classify_control(&mut self, b: u8, start: usize) -> ControlByte {
        match b {
            // A NUL ends the text of its piece: what follows it in the piece belongs to no
            // token. The NUL that stands between two pieces of a line ends nothing more.
            0x00 => {
                if !self.is_separator(start) {
                    self.skip_piece_text();
                }
                ControlByte::Skip
            }
            // 0x19 is a blank.
            0x19 => ControlByte::Skip,
            // Every other control character is invalid.
            0x01..=0x08 | 0x0b | 0x0c | 0x0e..=0x18 | 0x1a..=0x1f | 0x7f => ControlByte::Invalid,
            _ => ControlByte::Text,
        }
    }

    /// Passes the rest of a piece's text, up to the end of its line or the NUL that ends it.
    fn skip_piece_text(&mut self) {
        while let Some(next) = self.peek() {
            if matches!(next, b'\r' | b'\n') || (next == 0 && self.is_separator(self.pos)) {
                break;
            }
            self.pos += 1;
        }
    }

    /// The token a byte of the given class starts, or `None` for a byte that is skipped.
    fn scan_by_class(&mut self, b: u8, start: usize) -> Option<Token> {
        let cls = CHAR_CLASSES[b as usize];
        Some(match cls {
            0x00 => {
                // CR LF is one line break, so it is one end-of-line token.
                if b == b'\r' && self.peek() == Some(b'\n') {
                    self.pos += 1;
                }
                Token::eol(start as u32)
            }
            0x01..=0x05 => return None,
            0x06 => Token::op(Kw::Bang, self.span(start)),
            0x07 => self.scan_string(start),
            0x08 => self.scan_hash(start),
            0x09 | 0x0a | 0x25 => Token::error(self.span(start)),
            0x0b => self.scan_amp(start),
            0x0c => self.consume_comment(start, Kw::Apos),
            0x0d => Token::op(Kw::LParen, self.span(start)),
            0x0e => Token::op(Kw::RParen, self.span(start)),
            0x0f => Token::op(Kw::Star, self.span(start)),
            0x10 => Token::op(Kw::Plus, self.span(start)),
            0x11 => Token::op(Kw::Comma, self.span(start)),
            0x12 => Token::op(Kw::Minus, self.span(start)),
            0x13 => self.scan_dot(start),
            0x14 => Token::op(Kw::Slash, self.span(start)),
            0x15..=0x1e => self.scan_number(b, start),
            0x1f => self.scan_colon(start),
            0x20 => Token::op(Kw::Semi, self.span(start)),
            0x21 => self.scan_lt(start),
            0x22 => self.scan_eq(start),
            0x23 => self.scan_gt(start),
            0x24 => Token::op(Kw::Question, self.span(start)),
            0x3d => self.scan_bracketed_ident(start),
            0x3e => Token::op(Kw::Backslash, self.span(start)),
            0x3f => Token::error(self.span(start)),
            0x40 => Token::op(Kw::Caret, self.span(start)),
            0x41 => self.scan_underscore(b, start),
            _ if matches!(b, b'~' | b'`' | b'|' | b'{' | b'}') => Token::error(self.span(start)),
            _ => self.scan_word(b, start),
        })
    }

    /// A name or keyword starting with `b`; `Rem` starts a comment unless it follows `.` or `!`.
    fn scan_word(&mut self, b: u8, start: usize) -> Token {
        let tok = self.scan_ident(b, start);
        // After `.` or `!` the word names a member, even `Rem`.
        if matches!(tok.kind, TokenKind::Kw(Kw::Rem)) && !self.after_member_operator {
            return self.consume_comment(start, Kw::Rem);
        }
        tok
    }

    /// Consume the rest of the line as comment text. Tabs are part of the
    /// text. A comment whose last non-blank character is a line-continuation
    /// `_` (one not ending a word) continues on the next physical line.
    fn consume_comment(&mut self, start: usize, kind: Kw) -> Token {
        loop {
            let line_start = self.pos;
            while let Some(b) = self.peek() {
                // A comment runs to the end of its line whatever it holds.
                if b == b'\r' || b == b'\n' {
                    break;
                }
                self.pos += 1;
            }
            let prev = line_start.checked_sub(1).map(|i| self.src[i]);
            if !Self::ends_with_line_cont(&self.src[line_start..self.pos], prev) {
                break;
            }
            match (self.peek(), self.src.get(self.pos + 1).copied()) {
                (Some(b'\r'), Some(b'\n')) => self.pos += 2,
                (Some(b'\r') | Some(b'\n'), _) => self.pos += 1,
                _ => break,
            }
        }
        Token::op(kind, self.span(start))
    }

    /// True if `text` ends (ignoring trailing spaces and tabs) with a `_` that
    /// is not the last character of a word.
    fn ends_with_line_cont(text: &[u8], prev: Option<u8>) -> bool {
        let trimmed = match text.iter().rposition(|&b| b != b' ' && b != b'\t') {
            Some(i) => &text[..=i],
            None => return false,
        };
        match trimmed.split_last() {
            // The mark must follow a blank.
            Some((b'_', before)) => match before.last().copied().or(prev) {
                Some(b) => matches!(b, b' ' | b'\t' | b'\r' | b'\n'),
                None => true,
            },
            _ => false,
        }
    }

    /// The column (from 0) the byte at `at` takes on its physical line once tabs are
    /// expanded to stops every 8 columns.
    fn expanded_column(&self, at: usize) -> usize {
        let mut line_start = self.src[..at].iter().rposition(|b| matches!(b, b'\r' | b'\n')).map_or(0, |i| i + 1);
        // Columns count from the start of the piece.
        let before = self.separators.partition_point(|&s| (s as usize) < at);
        if before > 0 {
            line_start = line_start.max(self.separators[before - 1] as usize + 1);
        }
        let mut column = 0;
        for &b in &self.src[line_start..at] {
            column += if b == b'\t' { 8 - column % 8 } else { 1 };
        }
        column
    }

    /// Scan a string literal.
    fn scan_string(&mut self, start: usize) -> Token {
        self.tok_buf.clear();
        while self.scan_string_step(start) {}
        let s = std::mem::take(&mut self.tok_buf).into_boxed_str();
        Token::lit(TokenKind::StrLit, Lit::Str(s), self.span(start))
    }

    /// Reads one character of a string literal; says whether the string goes on.
    fn scan_string_step(&mut self, start: usize) -> bool {
        // A full-width double quote closes (or doubles) a string like a plain one.
        let step = match self.full_width_at(self.pos) {
            Some((b'"', width)) => {
                self.pos += width;
                Some(b'"')
            }
            _ => self.advance(),
        };
        match step {
            None => false,
            Some(b'"') => self.string_quote(),
            // A NUL ends the text of the piece, and so the string: it is not closed, and
            // the NUL is left for the next token to skip the rest of the piece.
            Some(0x00) => {
                self.pos -= 1;
                false
            }
            // A tab inside a string is expanded to the next tab stop (every 8 columns,
            // counted on the expanded line).
            Some(b'\t') => {
                let column = self.expanded_column(self.pos - 1);
                for _ in 0..(8 - column % 8) {
                    self.tok_buf.push(' ');
                }
                true
            }
            Some(b'\r') | Some(b'\n') => {
                self.end_string_at_line_break(start);
                false
            }
            Some(b) => {
                self.tok_buf.push(ansi_char(b));
                true
            }
        }
    }

    /// A double quote inside a string literal: a doubled one is a quote character of the string,
    /// a single one closes it. Says whether the string goes on.
    fn string_quote(&mut self) -> bool {
        let wide_next = matches!(self.full_width_at(self.pos), Some((b'"', _)));
        if self.peek() == Some(b'"') || wide_next {
            self.pos += if wide_next { 2 } else { 1 };
            self.tok_buf.push('"');
            true
        } else {
            false
        }
    }

    /// A string stops at the end of its line. When the line ends in a continuation mark, the
    /// string stops before the blanks that lead to the mark and the mark joins the next line.
    fn end_string_at_line_break(&mut self, start: usize) {
        self.pos -= 1;
        if let Some(mark) = self.continuation_mark_at_end(start) {
            for _ in mark..self.pos {
                self.tok_buf.pop();
            }
            while self.tok_buf.ends_with([' ', '\t']) {
                self.tok_buf.pop();
            }
            self.pos = mark;
        }
    }

    /// Scan a numeric literal (integer, float, or type-suffixed).
    ///
    /// Exponent markers: `e`, `E`, `d`, `D`. `d`/`D` forces Double subtype.
    ///
    /// Type suffix mapping:
    /// * `%` → `IntLit`
    /// * `&` → `LongLit`
    /// * `!` → `SngLit`
    /// * `#` → `DblLit`
    /// * `@` → `CurLit`
    fn scan_number(&mut self, first: u8, start: usize) -> Token {
        self.tok_buf.clear();
        self.tok_buf.push(first as char);
        let mut has_decimal = first == b'.';
        let mut has_exp = false;

        while let Some((b, width)) = self.char_at(self.pos) {
            match b {
                b'0'..=b'9' => {
                    self.tok_buf.push(b as char);
                    self.pos += width;
                }
                b'.' if !has_decimal && !has_exp => {
                    has_decimal = true;
                    self.tok_buf.push('.');
                    self.pos += width;
                }
                b'e' | b'E' | b'd' | b'D' if !has_exp => {
                    if !self.try_consume_exponent(width) {
                        return self.bad_exponent(start, width);
                    }
                    has_exp = true;
                }
                _ => break,
            }
        }

        let is_float = has_decimal || has_exp;
        let span = self.span(start);
        self.finish_number_literal(is_float, span)
    }

    /// A number whose exponent mark (`width` bytes) is followed by neither a sign nor a digit:
    /// it is malformed, together with the word it runs into.
    fn bad_exponent(&mut self, start: usize, width: usize) -> Token {
        self.pos += width;
        while matches!(self.src.get(self.pos), Some(b) if is_ident_continue(*b)) {
            self.pos += 1;
        }
        Token::number_failure(self.span(start), NumberFailure::Malformed)
    }

    /// Reads the exponent mark (`width` bytes) at the current position and the sign after it.
    /// Returns false, reading nothing, when neither a sign nor a digit follows. The digits are
    /// not read here: a sign without digits makes a number that has no value.
    fn try_consume_exponent(&mut self, width: usize) -> bool {
        let after = self.pos + width;
        let next = self.src.get(after).copied();
        // After a full-width mark only a plain sign or digit can follow; after a plain one a
        // double-byte character is read on its own account.
        let wide_next = width == 1 && self.double_byte_at(after);
        let sign = match next {
            Some(s @ (b'+' | b'-')) => Some((s, 1)),
            _ if wide_next => self.full_width_at(after).filter(|(b, _)| matches!(b, b'+' | b'-')),
            _ => None,
        };
        if sign.is_none() && !wide_next && !next.is_some_and(|d| d.is_ascii_digit()) {
            return false;
        }
        self.tok_buf.push('e');
        self.pos = after;
        if let Some((s, sign_width)) = sign {
            self.tok_buf.push(s as char);
            self.pos += sign_width;
        }
        true
    }

    /// Resolve the accumulated `tok_buf` into a numeric token, honoring an
    /// optional type suffix.
    fn finish_number_literal(&mut self, is_float: bool, span: Span) -> Token {
        let (suffix, width) = self.char_at(self.pos).unwrap_or((0, 0));
        match suffix {
            b'%' => {
                self.pos += width;
                let span = Span { len: span.len + width as u32, ..span };
                match self.tok_buf.parse::<f64>() {
                    Ok(v) if !is_float && v >= i16::MIN as f64 && v <= i16::MAX as f64 => {
                        Token::lit(TokenKind::IntLit, Lit::Int(v as i32), span)
                    }
                    _ => self.number_error(span),
                }
            }
            b'&' if !is_float => {
                match self.tok_buf.parse::<i64>() {
                    Ok(v) if v >= i32::MIN as i64 && v <= i32::MAX as i64 => {
                        self.pos += width;
                        let span = Span { len: span.len + width as u32, ..span };
                        Token::lit(TokenKind::LongLit, Lit::Long(v as i32), span)
                    }
                    // A whole number too large for a Long is a Double, and the `&` after it
                    // is the operator.
                    _ => self.finish_double(span),
                }
            }
            // A number cannot take `$`: the whole of it is one unreadable token.
            b'$' => {
                self.pos += width;
                let span = Span { len: span.len + width as u32, ..span };
                self.number_error(span)
            }
            b'!' => {
                self.pos += width;
                let span = Span { len: span.len + width as u32, ..span };
                // The text becomes a Double first, and the Double a Single.
                match self.tok_buf.parse::<f64>() {
                    Ok(d) if d.is_finite() => {
                        let v = d as f32;
                        if v.is_finite() {
                            Token::lit(TokenKind::SngLit, Lit::Single(v), span)
                        } else {
                            self.number_error(span)
                        }
                    }
                    // Not even a Double can hold it.
                    _ => Token::number_failure(span, NumberFailure::Overflow),
                }
            }
            b'#' => {
                self.pos += width;
                let span = Span { len: span.len + width as u32, ..span };
                self.finish_double(span)
            }
            b'@' => {
                self.pos += width;
                let span = Span { len: span.len + width as u32, ..span };
                match currency_units(&self.tok_buf) {
                    Some(v) => Token::lit(TokenKind::CurLit, Lit::Currency(v), span),
                    None => self.number_error(span),
                }
            }
            _ if is_float => self.finish_double(span),
            _ => match self.tok_buf.parse::<i64>() {
                Ok(v) if v >= i16::MIN as i64 && v <= i16::MAX as i64 => {
                    Token::lit(TokenKind::IntLit, Lit::Int(v as i32), span)
                }
                Ok(v) if v >= i32::MIN as i64 && v <= i32::MAX as i64 => {
                    Token::lit(TokenKind::LongLit, Lit::Long(v as i32), span)
                }
                // A whole number too large for a Long is a Double.
                _ => self.finish_double(span),
            },
        }
    }

    /// A Double literal from `tok_buf`; a magnitude beyond the Double range
    /// is an error token.
    fn finish_double(&mut self, span: Span) -> Token {
        match self.tok_buf.parse::<f64>() {
            Ok(v) if v.is_finite() => Token::lit(TokenKind::DblLit, Lit::Double(v), span),
            _ => Token::number_failure(span, NumberFailure::Overflow),
        }
    }

    /// A numeric literal that does not fit the type its suffix asks for is a token error.
    fn number_error(&mut self, span: Span) -> Token {
        Token::number_failure(span, NumberFailure::Unreadable)
    }

    /// Handle `'#'`: conditional-compile directives or date literals.
    fn scan_hash(&mut self, start: usize) -> Token {
        let save = self.pos;
        self.tok_buf.clear();
        self.tok_buf.push('#');
        while let Some((b, width)) = self.char_at(self.pos) {
            if !is_ident_continue(b) { break; }
            self.tok_buf.push(b as char);
            self.pos += width;
        }
        // Blanks may separate the `#` from the directive word (`# If`).
        if self.tok_buf.len() == 1 {
            self.join_spaced_directive();
        }
        if let Some(tok) = self.hash_directive_token(start) {
            return tok;
        }
        self.pos = save;
        if let Some(tok) = self.scan_hash_date_literal(start) {
            return tok;
        }
        self.pos = save;
        Token::op(Kw::Hash, self.span(start))
    }

    /// Takes in the directive word that follows blanks after a lone `#`, when it names a
    /// directive.
    fn join_spaced_directive(&mut self) {
        let mut p = self.pos;
        while let Some((b' ' | b'\t' | 0x19, width)) = self.char_at(p) {
            p += width;
        }
        let word_start = p;
        let mut word = String::new();
        while let Some((b, width)) = self.char_at(p) {
            if !is_ident_continue(b) { break; }
            word.push(b as char);
            p += width;
        }
        if p <= word_start || word_start <= self.pos {
            return;
        }
        let key = format!("#{}", word.to_ascii_lowercase());
        if key == "#endif" || self.ctx.by_key.contains_key(&key) {
            self.tok_buf.push_str(&word);
            self.pos = p;
        }
    }

    /// If `tok_buf` (a `#`-prefixed word) names a conditional-compile keyword,
    /// produce that token.
    fn hash_directive_token(&mut self, start: usize) -> Option<Token> {
        if self.tok_buf.len() <= 1 {
            return None;
        }
        let mut key = self.tok_buf.to_ascii_lowercase();
        // `#EndIf` is the one-word spelling of `#End If`; the token carries a
        // marker payload so the parser needs no `If` after it.
        let one_word = key == "#endif";
        if one_word {
            key = "#end".to_string();
        }
        let &sym_id = self.ctx.by_key.get(&key)?;
        let token = self.ctx.symbols[sym_id].token;
        if token <= 0 {
            return None;
        }
        let kw = Kw::from_token_id(token as u16)?;
        // Like any word, a directive word may carry one type-declaration character.
        if let Some((b'%' | b'&' | b'!' | b'#' | b'@' | b'$', width)) = self.char_at(self.pos) {
            self.pos += width;
        }
        let mut tok = Token::kw(kw, sym_id, self.span(start));
        if one_word {
            tok.lit = Some(Lit::Int(1));
        }
        Some(tok)
    }

    /// Scan a `#...#` date literal from the current position, if it closes.
    fn scan_hash_date_literal(&mut self, start: usize) -> Option<Token> {
        let mut text = String::new();
        loop {
            match self.char_at(self.pos) {
                // The text of a date holds no quote and no character without an ASCII form.
                None | Some((0x00 | b'\n' | b'\r' | b'"', _)) => return None,
                Some((b'#', width)) => {
                    self.pos += width;
                    break;
                }
                Some((b, width)) => {
                    text.push(ansi_char(b));
                    self.pos += width;
                }
            }
        }
        let span = self.span(start);
        // Only commit to a date literal when the body is actually a date/time;
        // otherwise return `None` so the caller falls back to the `#` operator
        // (e.g. the two channels in `Close #1, #2`).
        let serial = parse_vba_date_literal(text.trim())?;
        Some(Token::lit(TokenKind::DateLit, Lit::Date(serial), span))
    }

    /// Handle `'.'`: float literal or Dot.
    fn scan_dot(&mut self, start: usize) -> Token {
        if self.char_at(self.pos).is_some_and(|(b, _)| b.is_ascii_digit()) {
            self.scan_number(b'.', start)
        } else {
            Token::op(Kw::Dot, self.span(start))
        }
    }

    /// Handle `&`: Amp operator, or `&H`/`&O` numeric prefixes.
    fn scan_amp(&mut self, start: usize) -> Token {
        let (next, width) = self.char_at(self.pos).unwrap_or((0, 0));
        match next {
            b'H' | b'h' => {
                self.pos += width;
                let val = self.scan_radix_digits(16);
                self.radix_literal_or_amp(val, start)
            }
            b'O' | b'o' => {
                self.pos += width;
                let val = self.scan_radix_digits(8);
                self.radix_literal_or_amp(val, start)
            }
            // `&` and an octal digit start an octal literal without the `O`, wherever they stand.
            b'0'..=b'7' => {
                let val = self.scan_radix_digits(8);
                self.radix_literal_or_amp(val, start)
            }
            _ => Token::op(Kw::Amp, self.span(start)),
        }
    }

    /// The literal read after `&`, or, when the text after the `&` is not a whole literal
    /// (no digits, too many digits, a stray `H` or `O` among hexadecimal digits, an 8 or 9
    /// in an octal one), the `&` operator alone, with the text after it left to be read
    /// as the next token.
    fn radix_literal_or_amp(&mut self, val: Option<u32>, start: usize) -> Token {
        if val.is_none() {
            self.pos = start + 1;
            return Token::op(Kw::Amp, self.span(start));
        }
        self.finish_radix_literal(val, start)
    }

    /// Accumulate digits of the given radix from the current position.
    /// `None` when there is no digit or the value exceeds 32 bits.
    fn scan_radix_digits(&mut self, radix: u32) -> Option<u32> {
        let mut val: u64 = 0;
        let mut count = 0usize;
        let mut overflow = false;
        while let Some((b, width)) = self.char_at(self.pos) {
            let Some(d) = (b as char).to_digit(radix) else {
                // Hexadecimal digits swallow an `H` or `O`, which spoils the literal; an 8 or
                // a 9 spoils an octal one.
                if (radix == 16 && matches!(b, b'h' | b'H' | b'o' | b'O')) || (radix == 8 && matches!(b, b'8' | b'9')) {
                    overflow = true;
                    self.pos += width;
                    continue;
                }
                break;
            };
            val = val * radix as u64 + d as u64;
            if val > u32::MAX as u64 {
                overflow = true;
                val &= u32::MAX as u64;
            }
            count += 1;
            self.pos += width;
        }
        if count == 0 || overflow { None } else { Some(val as u32) }
    }

    /// Finish a `&H`/`&O` literal. Without a suffix a value that fits 16 bits
    /// is an Integer (its bit pattern, so `&HFFFF` is -1) and a larger one is
    /// a Long; `&` makes it a Long; `%` requires 16 bits. A hexadecimal or octal
    /// literal cannot take `!`, `#`, `@` or `$`, nor `%` on a value beyond 16 bits: the
    /// text is then not a literal at all, the `&` is the operator, and what follows
    /// it is read again as ordinary tokens.
    fn finish_radix_literal(&mut self, val: Option<u32>, start: usize) -> Token {
        let next = self.char_at(self.pos);
        let suffix = next.map(|(b, _)| b);
        let cannot_take = match (suffix, val) {
            (Some(b'!' | b'#' | b'@' | b'$'), _) => true,
            (Some(b'%'), Some(v)) => v > 0xFFFF,
            _ => false,
        };
        if cannot_take {
            self.pos = start + 1;
            return Token::op(Kw::Amp, self.span(start));
        }
        if suffix == Some(b'&') || suffix == Some(b'%') {
            self.pos += next.map_or(0, |(_, width)| width);
        }
        let span = self.span(start);
        let Some(val) = val else { return self.number_error(span) };
        match suffix {
            Some(b'&') => Token::lit(TokenKind::LongLit, Lit::Long(val as i32), span),
            _ if val <= 0xFFFF => {
                Token::lit(TokenKind::IntLit, Lit::Int(val as u16 as i16 as i32), span)
            }
            _ => Token::lit(TokenKind::LongLit, Lit::Long(val as i32), span),
        }
    }

    /// The next byte after any blanks (spaces and tabs) and the offset just
    /// past it, without consuming anything. Two-character operators may have
    /// blanks between their characters.
    fn peek_past_blanks(&self) -> Option<(u8, usize)> {
        let mut i = self.pos;
        loop {
            match self.full_width_at(i) {
                Some((b' ', width)) => i += width,
                Some((b, width)) => return Some((b, i + width)),
                None if matches!(self.src.get(i), Some(b' ') | Some(b'\t') | Some(0x19)) => i += 1,
                None => return self.src.get(i).map(|&b| (b, i + 1)),
            }
        }
    }

    /// Consume the operator's second character when it is one of `wanted`
    /// (blanks may precede it); returns which one.
    fn eat_operator_tail(&mut self, wanted: &[u8]) -> Option<u8> {
        match self.peek_past_blanks() {
            Some((b, end)) if wanted.contains(&b) => {
                self.pos = end;
                Some(b)
            }
            _ => None,
        }
    }

    /// Handle `':'`: Colon or `:=`.
    fn scan_colon(&mut self, start: usize) -> Token {
        if self.eat_operator_tail(b"=").is_some() {
            Token::op(Kw::ColonEq, self.span(start))
        } else {
            Token::op(Kw::Colon, self.span(start))
        }
    }

    /// Handle `'<'`: Lt, Le, or Ne.
    fn scan_lt(&mut self, start: usize) -> Token {
        match self.eat_operator_tail(b"=>") {
            Some(b'=') => Token::op(Kw::Le, self.span(start)),
            Some(_) => Token::op(Kw::Ne, self.span(start)),
            None => Token::op(Kw::Lt, self.span(start)),
        }
    }

    /// Handle `'='`: Eq, or the reversed spellings `=<` (Le) and `=>` (Ge).
    fn scan_eq(&mut self, start: usize) -> Token {
        match self.eat_operator_tail(b"<>") {
            Some(b'<') => Token::op(Kw::Le, self.span(start)),
            Some(_) => Token::op(Kw::Ge, self.span(start)),
            None => Token::op(Kw::Eq, self.span(start)),
        }
    }

    /// Handle `'>'`: Gt, Ge, or the reversed `><` (Ne).
    fn scan_gt(&mut self, start: usize) -> Token {
        match self.eat_operator_tail(b"=<") {
            Some(b'=') => Token::op(Kw::Ge, self.span(start)),
            Some(_) => Token::op(Kw::Ne, self.span(start)),
            None => Token::op(Kw::Gt, self.span(start)),
        }
    }

    /// The position of the continuation mark that ends the text from `start` to the current
    /// position: an underscore after a blank, followed by blanks only.
    fn continuation_mark_at_end(&self, start: usize) -> Option<usize> {
        let mut end = self.pos;
        while end > start && matches!(self.src[end - 1], b' ' | b'\t') {
            end -= 1;
        }
        (end > start + 1 && self.src[end - 1] == b'_' && matches!(self.src[end - 2], b' ' | b'\t')).then(|| end - 1)
    }

    /// Handle `'_'`: line-continuation marker or identifier start.
    fn scan_underscore(&mut self, first: u8, start: usize) -> Token {
        if self.peek().is_none_or(|b| !is_ident_continue(b)) {
            // A continuation mark must follow a blank; at the start of a line or against another
            // token it is an invalid character.
            let after_blank = start > 0 && matches!(self.src[start - 1], b' ' | b'\t');
            if after_blank {
                Token::op(Kw::LineCont, self.span(start))
            } else {
                Token::error(self.span(start))
            }
        } else {
            // A name cannot begin with an underscore.
            self.scan_ident(first, start);
            Token::error(self.span(start))
        }
    }

    /// Collect an identifier and resolve it to a keyword or user symbol.
    fn scan_ident(&mut self, first: u8, start: usize) -> Token {
        self.tok_buf.clear();
        match self.double_byte_char(start) {
            Some((page, code)) => {
                self.push_double_byte(page, code);
                self.pos = start + 2;
            }
            None => self.tok_buf.push(ansi_char(first)),
        }
        while let Some(&b) = self.src.get(self.pos) {
            if let Some((page, code)) = self.double_byte_char(self.pos) {
                if !page.continues_name(code) { break; }
                self.push_double_byte(page, code);
                self.pos += 2;
                continue;
            }
            if !is_ident_continue(b) { break; }
            self.tok_buf.push(ansi_char(b));
            self.pos += 1;
        }
        if let Some(page) = self.ctx.dbcs_code_page().and_then(CodePage::from_number) {
            let half: Vec<u8> = self.tok_buf.chars().map(ansi_byte).collect();
            self.tok_buf = page.kept_name(&half).into_iter().map(ansi_char).collect();
        }
        // The length that counts is that of the name as written.
        self.name_too_long = self.pos - start > MAX_IDENTIFIER_LEN;

        let type_suffix = self.resolve_type_suffix();
        let span = self.span(start);
        let name: String = self.tok_buf.clone();
        match self.ctx.intern_ident(&name) {
            Some(sym_id) => {
                self.words.push((span.start, name));
                let mut tok = self.ident_token(sym_id, span);
                tok.type_suffix = type_suffix;
                tok
            }
            None => Token::error(span),
        }
    }

    /// Resolve a trailing type-suffix byte for the identifier in `tok_buf`,
    /// consuming it from the source. A suffix that folds the name into a
    /// keyword is appended to `tok_buf` instead and reported as `None`.
    fn resolve_type_suffix(&mut self) -> TypeSuffix {
        let Some((suffix, width)) = self.char_at(self.pos) else {
            return TypeSuffix::None;
        };
        // The file statements take `#` as the channel mark, never as a suffix.
        if suffix == b'#'
            && ["Close", "Get", "Input", "Lock", "Open", "Print", "Put", "Seek", "Unlock", "Write"]
                .iter()
                .any(|w| self.tok_buf.eq_ignore_ascii_case(w))
        {
            return TypeSuffix::None;
        }
        let folds_to_keyword = matches!(suffix, b'$' | b'%' | b'!' | b'#' | b'@') && {
            let mut with_suffix = self.tok_buf.clone();
            with_suffix.push(suffix as char);
            self.ctx.lookup(&with_suffix).is_some_and(|s| s.token > 0)
        };
        if folds_to_keyword {
            self.tok_buf.push(suffix as char);
            self.pos += width;
            return TypeSuffix::None;
        }
        let is_bang_member = suffix == b'!' && self.member_name_at(self.pos + width);
        let ts = TypeSuffix::from_byte(suffix);
        if ts != TypeSuffix::None && !is_bang_member {
            self.pos += width;
            ts
        } else {
            TypeSuffix::None
        }
    }

    /// Adds a double-byte character to the name in `tok_buf`, in its half-width form when it
    /// has one, for [`CodePage::kept_name`] to finish.
    fn push_double_byte(&mut self, page: CodePage, code: u16) {
        for b in page.half_width_of(code) {
            self.tok_buf.push(ansi_char(b));
        }
    }

    /// Build the token for an interned identifier symbol, mapping to a keyword
    /// token when the symbol carries one.
    fn ident_token(&self, sym_id: SymId, span: Span) -> Token {
        let token = self.ctx.symbol(sym_id).token;
        if token > 0 {
            Kw::from_token_id(token as u16)
                .map(|kw| Token::kw(kw, sym_id, span))
                .unwrap_or_else(|| Token::ident(sym_id, span))
        } else {
            Token::ident(sym_id, span)
        }
    }

    /// Scan a bracketed (verbatim) identifier `[name]`.
    fn scan_bracketed_ident(&mut self, start: usize) -> Token {
        self.tok_buf.clear();
        // Brackets inside the name nest: the name ends at the `]` that closes the first.
        let mut depth = 0u32;
        loop {
            let Some(&raw) = self.src.get(self.pos) else { return Token::error(self.span(start)) };
            let double_byte = self.double_byte_at(self.pos);
            let (b, width) = self.char_at(self.pos).unwrap_or((raw, 1));
            // A bracketed name stops at the end of its line, or of the text of its piece.
            if !double_byte && matches!(b, 0x00 | b'\r' | b'\n') {
                if b == 0x00 {
                    self.pos += 1;
                }
                return Token::error(self.span(start));
            }
            match b {
                b']' if depth == 0 => {
                    self.pos += width;
                    break;
                }
                b']' => depth -= 1,
                b'[' => depth += 1,
                _ => {}
            }
            if double_byte {
                // Both bytes are kept as they are.
                self.tok_buf.push(ansi_char(raw));
                self.tok_buf.push(ansi_char(self.src[self.pos + 1]));
            } else if b == b'\t' {
                // A tab is the blanks up to the next tab stop, as in a string.
                let column = self.expanded_column(self.pos);
                self.tok_buf.extend(std::iter::repeat_n(' ', 8 - column % 8));
            } else {
                self.tok_buf.push(ansi_char(b));
            }
            self.pos += width;
        }
        self.name_too_long = self.tok_buf.chars().count() > MAX_IDENTIFIER_LEN;
        let span = self.span(start);
        let name: String = self.tok_buf.clone();
        match self.ctx.intern_ident(&name) {
            Some(sym_id) => {
                self.words.push((span.start, name));
                self.ctx.set_verbatim_flag(sym_id);
                let mut tok = Token::ident(sym_id, span);
                tok.bracketed = true;
                tok
            }
            None => Token::error(span),
        }
    }

    // ── low-level helpers ────────────────────────────────────────────────────

    /// The code of the double-byte character at `at` and the code page it is of.
    fn double_byte_char(&self, at: usize) -> Option<(CodePage, u16)> {
        if !self.double_byte_at(at) {
            return None;
        }
        let page = CodePage::from_number(self.ctx.dbcs_code_page()?)?;
        Some((page, (u16::from(self.src[at]) << 8) | u16::from(self.src[at + 1])))
    }

    /// The ASCII character the full-width pair of bytes at `at` stands for, and how many
    /// bytes it takes (always 2).
    fn full_width_at(&self, at: usize) -> Option<(u8, usize)> {
        let (page, code) = self.double_byte_char(at)?;
        page.ascii_of(code).map(|ascii| (ascii, 2))
    }

    /// The character at `at` as ASCII, and how many bytes it takes: a plain byte as it is, a
    /// full-width form as the character it stands for, another double-byte character as NUL.
    fn char_at(&self, at: usize) -> Option<(u8, usize)> {
        let raw = *self.src.get(at)?;
        if self.double_byte_at(at) {
            return Some((self.full_width_at(at).map_or(0, |(ascii, _)| ascii), 2));
        }
        Some((raw, 1))
    }

    /// Whether a member name (or its opening bracket) starts at `at`. A half-width katakana
    /// letter does not count as one.
    fn member_name_at(&self, at: usize) -> bool {
        let Some(&raw) = self.src.get(at) else { return false };
        if let Some((page, code)) = self.double_byte_char(at) {
            return page.begins_name(code) || page.ascii_of(code) == Some(b'[');
        }
        let katakana = self
            .ctx
            .dbcs_code_page()
            .and_then(CodePage::from_number)
            .is_some_and(|page| page.is_half_width_katakana(raw));
        is_ident_start(raw) && raw != b'_' && !katakana
    }

    /// Whether the byte at `at` leads a double-byte character of the module's code page and a
    /// trail byte follows it on the same line.
    fn double_byte_at(&self, at: usize) -> bool {
        self.src.get(at).is_some_and(|&b| self.ctx.is_dbcs_lead_byte(b))
            && !matches!(self.src.get(at + 1), None | Some(0) | Some(b'\r') | Some(b'\n'))
    }

    /// Read the next byte and advance the position.
    #[inline]
    fn advance(&mut self) -> Option<u8> {
        let b = *self.src.get(self.pos)?;
        self.pos += 1;
        Some(b)
    }

    /// Peek at the next byte without consuming it.
    #[inline]
    fn peek(&self) -> Option<u8> {
        self.src.get(self.pos).copied()
    }

    /// Build a [`Span`] from `start` to the current position.
    #[inline]
    fn span(&self, start: usize) -> Span {
        Span { start: start as u32, len: (self.pos - start) as u32 }
    }
}

/// The value of a decimal literal in ten-thousandths (Currency units), exact
/// for any digits and exponent; `None` when it does not fit 64 bits.
fn currency_units(text: &str) -> Option<i64> {
    let (mantissa, exp) = match text.split_once('e') {
        Some((m, e)) => (m, e.parse::<i32>().ok()?),
        None => (text, 0),
    };
    let (int_part, frac_part) = mantissa.split_once('.').unwrap_or((mantissa, ""));
    let mut digits: i128 = 0;
    for c in int_part.chars().chain(frac_part.chars()) {
        digits = digits.checked_mul(10)?.checked_add(c.to_digit(10)? as i128)?;
    }
    let shift = 4 + exp - frac_part.len() as i32;
    let units = if shift >= 0 {
        digits.checked_mul(10i128.checked_pow(shift as u32)?)?
    } else {
        let div = 10i128.checked_pow((-shift) as u32)?;
        // Halves round to the even unit.
        let (q, r) = (digits / div, digits % div);
        if 2 * r > div || (2 * r == div && q % 2 == 1) { q + 1 } else { q }
    };
    i64::try_from(units).ok()
}


/// Names the compiler's table holds that are not keywords or names of the module being read,
/// measured as the number of names a module can add before the table is full (32436 members of
/// user types beside 65 type names and one procedure name).
const HOST_SYMBOLS: u32 = 10;
