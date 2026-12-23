//! A name the project uses and does not declare is spelled as the first library that has it.

use std::sync::Arc;

use vb6_syntax::frontend::ast::ExprArena;
use vb6_syntax::frontend::parser::{ModuleKind, Parser};
use vb6_syntax::frontend::scanner::{LibraryNames, NameSpellings, ScannerContext};

const ENGLISH: u32 = 0x0409;
const JAPANESE: u32 = 0x0411;

/// Reads the modules one after the other, each with the names of the libraries it sees, and
/// gives how the project spells `name` after the last.
fn spelled_in(lcid: u32, modules: &[(&[&str], &[u8])], name: &str) -> Option<String> {
    let mut spellings = NameSpellings::default();
    let mut key = String::new();
    for (libraries, source) in modules {
        let mut ctx = ScannerContext::new(1, 1, lcid);
        ctx.intern_keywords();
        ctx.continue_from(spellings);
        ctx.set_library_names(Arc::new(LibraryNames::new(*libraries, lcid)));
        let mut arena = ExprArena::new();
        Parser::with_module_kind(&mut ctx, source, ModuleKind::Standard).parse_module(&mut arena);
        spellings = ctx.spellings();
        key = ctx.name_key(name);
    }
    spellings.get(&key).map(str::to_string)
}

fn spelled(modules: &[(&[&str], &str)], name: &str) -> Option<String> {
    let modules: Vec<_> = modules.iter().map(|(libraries, source)| (*libraries, source.as_bytes())).collect();
    spelled_in(ENGLISH, &modules, name)
}

fn is(name: &str) -> Option<String> {
    Some(name.to_string())
}

const LIB: &[&str] = &["Caption", "MsgBox"];
const NONE: &[&str] = &[];

#[test]
fn a_used_name_takes_the_spelling_of_the_library() {
    assert_eq!(spelled(&[(LIB, "Sub S()\nmsgbox 1\nEnd Sub\n")], "msgbox"), is("MsgBox"));
    assert_eq!(spelled(&[(LIB, "Sub S()\nx.CAPTION = 1\nEnd Sub\n")], "caption"), is("Caption"));
    assert_eq!(spelled(&[(LIB, "Sub S()\nmsgbox 1\nMSGBOX 1\nMsgbox 1\nEnd Sub\n")], "msgbox"), is("MsgBox"));
}

#[test]
fn a_name_no_library_has_is_spelled_as_last_written() {
    assert_eq!(spelled(&[(LIB, "Sub S()\nabc = 1\nABC = 2\nEnd Sub\n")], "abc"), is("ABC"));
}

#[test]
fn a_library_adds_no_name_to_a_module_that_does_not_write_it() {
    assert_eq!(spelled(&[(LIB, "Sub S()\nEnd Sub\n")], "msgbox"), None);
}

#[test]
fn a_declaration_overrides_the_library() {
    assert_eq!(spelled(&[(LIB, "Dim caption\n")], "caption"), is("caption"));
    assert_eq!(spelled(&[(LIB, "Dim caption\nSub S()\nCAPTION = 1\nEnd Sub\n")], "caption"), is("caption"));
    // Also one that comes after the use.
    assert_eq!(spelled(&[(LIB, "Sub S()\nCAPTION = 1\nEnd Sub\nSub caption()\nEnd Sub\n")], "caption"), is("caption"));
    // And one in another module.
    let using = "Sub S()\nCAPTION = 1\nEnd Sub\n";
    assert_eq!(spelled(&[(LIB, "Dim caption\n"), (LIB, using)], "caption"), is("caption"));
    assert_eq!(spelled(&[(LIB, using), (LIB, "Dim caption\n")], "caption"), is("caption"));
}

#[test]
fn a_member_of_an_enum_is_a_use() {
    assert_eq!(spelled(&[(LIB, "Enum E\ncaption\nEnd Enum\n")], "caption"), is("Caption"));
}

#[test]
fn the_first_library_that_has_the_name_gives_the_spelling() {
    let source = "Sub S()\ncaption = 1\nEnd Sub\n";
    assert_eq!(spelled(&[(&["CapTion", "Caption"], source)], "caption"), is("CapTion"));
    assert_eq!(spelled(&[(&["Caption", "CapTion"], source)], "caption"), is("Caption"));
}

#[test]
fn a_word_of_the_language_takes_the_spelling_of_the_library_where_it_is_written() {
    let libraries: &[&str] = &["TEXT"];
    let member = "Sub S()\nx.text = 1\nEnd Sub\n";
    assert_eq!(spelled(&[(NONE, member)], "text"), is("text"));
    assert_eq!(spelled(&[(libraries, member)], "text"), is("TEXT"));
    // Written as it is spelled already, or not at all, it stays.
    assert_eq!(spelled(&[(libraries, "Sub S()\nx.Text = 1\nEnd Sub\n")], "text"), is("Text"));
    assert_eq!(spelled(&[(libraries, "Dim a\n")], "text"), is("Text"));
}

#[test]
fn a_library_referenced_after_a_module_is_met_at_the_next_other_spelling() {
    let using = "Sub S()\ncaption = 1\nEnd Sub\n";
    let other = "Sub T()\nCAPTION = 1\nEnd Sub\n";
    // The second module writes the name just as the project spells it: nothing changes.
    assert_eq!(spelled(&[(NONE, using), (LIB, using)], "caption"), is("caption"));
    assert_eq!(spelled(&[(NONE, using), (LIB, other)], "caption"), is("Caption"));
    // A name new to the project is asked for even when written as no one else does.
    assert_eq!(spelled(&[(NONE, "Dim a\n"), (LIB, using)], "caption"), is("Caption"));
}

#[test]
fn names_in_text_left_out_take_the_spelling_of_the_library_too() {
    let source = "#If 0 Then\nSub S()\nmsgbox 1\nEnd Sub\n#End If\n";
    assert_eq!(spelled(&[(LIB, source)], "msgbox"), is("MsgBox"));
}

#[test]
fn accented_and_double_byte_names_are_the_same_name_in_either_case() {
    let source = b"Sub S()\n\xE9tat = 1\nEnd Sub\n";
    assert_eq!(spelled_in(ENGLISH, &[(&["\u{c9}tat"], source)], "\u{e9}tat"), is("\u{c9}tat"));
    // A double-byte letter, hiragana in the module and katakana in the library.
    let library = "\u{192}J";
    let source = b"Sub S()\n\x82\xA9 = 1\nEnd Sub\n";
    assert_eq!(spelled_in(JAPANESE, &[(&[library], source)], library), is(library));
}

#[test]
fn library_names_are_found_by_their_key() {
    let names = LibraryNames::new(["MsgBox", "msgbox", "Caption"], ENGLISH);
    assert_eq!(names.get("msgbox"), Some("MsgBox"));
    assert_eq!(names.get("caption"), Some("Caption"));
    assert_eq!(names.get("MsgBox"), None);
    assert_eq!(names.get("other"), None);
}
