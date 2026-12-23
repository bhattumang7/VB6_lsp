//! VB6 language frontend: the scanner/lexer and its symbol interner.
//!
//! These functions operate on a scanner context object and a shared symbol
//! table. The state is modeled natively in Rust (ownership replaces a manual
//! hash table + bump arena) and only the *observable behavior* is reproduced.

pub mod ast;
pub mod cond_compile;
pub mod const_eval;
pub mod const_value;
pub mod declarations;
pub mod deep_stack;
pub mod declared_names;
pub mod diagnostics;
pub mod double_byte;
pub mod keyword_table;
pub mod line_reader;
pub mod line_size;
pub mod module_name;
pub mod number_text;
pub mod ordinal;
pub mod parser;
pub mod scanner;
pub mod token;
