//! A name has one spelling in all the modules of a project.

use vb6_syntax::frontend::ast::ExprArena;
use vb6_syntax::frontend::parser::{ModuleKind, Parser};
use vb6_syntax::frontend::scanner::{NameSpellings, ScannerContext};

/// Reads `modules` one after the other, and spells the names of all as after the last.
fn read(modules: &[&str]) -> (Vec<ScannerContext>, NameSpellings) {
    let mut spellings = NameSpellings::default();
    let mut contexts = Vec::new();
    for source in modules {
        let mut ctx = ScannerContext::new(1, 1, 0x0409);
        ctx.intern_keywords();
        ctx.continue_from(spellings);
        let mut arena = ExprArena::new();
        Parser::with_module_kind(&mut ctx, source.as_bytes(), ModuleKind::Standard).parse_module(&mut arena);
        spellings = ctx.spellings();
        contexts.push(ctx);
    }
    for ctx in &mut contexts {
        ctx.apply_spellings(&spellings);
    }
    (contexts, spellings)
}

/// How each module spells `name`; `None` for one that does not have it.
fn spelled(modules: &[&str], name: &str) -> Vec<Option<String>> {
    let (contexts, _) = read(modules);
    contexts.iter().map(|ctx| ctx.lookup(name).map(|sym| sym.name.clone())).collect()
}

fn all(name: &str, count: usize) -> Vec<Option<String>> {
    vec![Some(name.to_string()); count]
}

const USE: &str = "Sub S1()\nabc = 1\nEnd Sub\n";
const OTHER_USE: &str = "Sub S2()\nABC = 1\nEnd Sub\n";

#[test]
fn a_declaration_settles_the_spelling_in_every_module() {
    let declaration = "Public Abc As Long\n";
    assert_eq!(spelled(&[declaration, USE, OTHER_USE], "abc"), all("Abc", 3));
    assert_eq!(spelled(&[USE, declaration, OTHER_USE], "abc"), all("Abc", 3));
    assert_eq!(spelled(&[USE, OTHER_USE, declaration], "abc"), all("Abc", 3));
}

#[test]
fn the_last_declaration_of_the_project_wins() {
    assert_eq!(spelled(&["Dim Abc\n", USE, "Dim aBC\n"], "abc"), all("aBC", 3));
    // A local or a parameter of another module is a declaration of the same name.
    assert_eq!(spelled(&["Public Abc\n", "Sub S(ABC)\nEnd Sub\n"], "abc"), all("ABC", 2));
}

#[test]
fn the_last_use_wins_when_no_module_declares_the_name() {
    assert_eq!(spelled(&[USE, OTHER_USE], "abc"), all("ABC", 2));
    assert_eq!(spelled(&[OTHER_USE, USE], "abc"), all("abc", 2));
}

#[test]
fn a_module_without_the_name_passes_its_spelling_on() {
    let silent = "Sub S3()\nEnd Sub\n";
    let expected = [Some("Abc".to_string()), None, Some("Abc".to_string())];
    assert_eq!(spelled(&["Dim Abc\n", silent, OTHER_USE], "abc"), expected);
    let (contexts, spellings) = read(&["Dim Abc\n", silent]);
    assert_eq!(spellings.get(&contexts[1].name_key("ABC")), Some("Abc"));
    assert_eq!(spellings.get("nowhere"), None);
}

#[test]
fn a_word_of_the_language_is_spelled_alike_in_every_module() {
    let member = "Type T\nteXt As Long\nEnd Type\n";
    let used = "Sub S()\nx.TEXT = 1\nEnd Sub\n";
    // Every module has the words of the language.
    assert_eq!(spelled(&["Dim a\n", member, used], "text"), all("teXt", 3));
    assert_eq!(spelled(&["Dim a\n", used], "text"), all("TEXT", 2));
}

#[test]
fn an_unrelated_module_changes_nothing_in_a_single_one() {
    let alone = spelled(&["Dim Abc\nSub S()\nABC = def\nEnd Sub\n"], "abc");
    assert_eq!(alone, all("Abc", 1));
    let (contexts, _) = read(&["Dim Abc\n", "Dim Xyz\n"]);
    assert!(contexts[1].lookup("abc").is_none());
    assert_eq!(contexts[0].symbol_count(), contexts[1].symbol_count());
}
