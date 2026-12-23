//! A name has one spelling: that of its last declaration, or of its last use when nothing
//! declares it. Words of the language are names like any other.

mod common;
use common::parse;
use vb6_syntax::frontend::ast::{ExprArena, ExprNode};
use vb6_syntax::frontend::parser::{ModuleKind, Parser};
use vb6_syntax::frontend::scanner::ScannerContext;

/// The spelling of the name on the left of each assignment in the first procedure, after the
/// whole module has been read.
fn assigned_spellings(src: &str) -> Vec<String> {
    let p = parse(src);
    assert_eq!(p.found, vec![], "{src}");
    p.proc_body(0)
        .iter()
        .filter_map(|id| match p.node(*id) {
            ExprNode::Assign { target, .. } => match p.node(*target) {
                ExprNode::NameRef { sym, .. } => Some(p.name(*sym).to_string()),
                _ => None,
            },
            _ => None,
        })
        .collect()
}

/// How `name` is spelled after `src` has been read as a module of `kind`.
fn spelling_in(src: &str, kind: ModuleKind, name: &str) -> String {
    let mut ctx = ScannerContext::new(1, 1, 0x0409);
    ctx.intern_keywords();
    let mut arena = ExprArena::new();
    let mut parser = Parser::with_module_kind(&mut ctx, src.as_bytes(), kind);
    parser.parse_module(&mut arena);
    drop(parser);
    let mut names = (0..).map(|id| ctx.sym_name(id)).take_while(|spelled| !spelled.is_empty());
    names.find(|spelled| spelled.eq_ignore_ascii_case(name)).expect("the name is read").to_string()
}

fn spelling(src: &str, name: &str) -> String {
    spelling_in(src, ModuleKind::Standard, name)
}

#[test]
fn a_use_does_not_change_the_spelling_of_a_declared_name() {
    let names = assigned_spellings("Sub S()\n Dim abc As Long\n abc = 1\n ABC = 2\n Abc = 3\nEnd Sub\n");
    assert_eq!(names, vec!["abc", "abc", "abc"]);
}

#[test]
fn a_name_nothing_declares_has_the_spelling_of_its_last_use() {
    let names = assigned_spellings("Sub S()\n abc = 1\n ABC = 2\n Abc = 3\nEnd Sub\n");
    assert_eq!(names, vec!["Abc", "Abc", "Abc"]);
}

#[test]
fn a_declaration_after_the_uses_settles_the_spelling() {
    let names = assigned_spellings("Sub S()\n abc = 1\n ABC = 2\nEnd Sub\nSub Abc()\nEnd Sub\n");
    assert_eq!(names, vec!["Abc", "Abc"]);
}

#[test]
fn the_last_declaration_wins() {
    let names = assigned_spellings("Sub S()\n Dim abc\n abc = 1\nEnd Sub\nSub T(ABC)\n Abc = 1\nEnd Sub\n");
    assert_eq!(names, vec!["ABC"]);
}

#[test]
fn different_names_keep_their_own_spelling() {
    let names = assigned_spellings("Sub S()\n Dim abc, abd As Long\n abc = 1\n abd = 2\n ABC = 3\nEnd Sub\n");
    assert_eq!(names, vec!["abc", "abd", "abc"]);
}

#[test]
fn a_declaration_is_spelled_as_written_whatever_follows_it() {
    assert_eq!(spelling("Dim abc As ABC\n", "abc"), "abc");
    assert_eq!(spelling("Dim abc(ABC)\n", "abc"), "abc");
    assert_eq!(spelling("Dim abc As Long: Dim x(Abc)\n", "abc"), "abc");
    assert_eq!(spelling("Dim abc _\n  As _\n  ABC\n", "abc"), "abc");
}

/// The name `nAme` in each place that declares it, before a use that spells it `NAME_`.
const DECLARATIONS: [(ModuleKind, &str); 24] = [
    (ModuleKind::Standard, "Dim nAme_\n"),
    (ModuleKind::Standard, "Public a, nAme_ As Long\n"),
    (ModuleKind::Standard, "Global nAme_(2)\n"),
    (ModuleKind::Class, "Private WithEvents nAme_ As Form\n"),
    (ModuleKind::Standard, "Const nAme_ = 1\n"),
    (ModuleKind::Standard, "Public Const a = (1), nAme_ As Long = 1\n"),
    (ModuleKind::Standard, "Sub nAme_()\nEnd Sub\n"),
    (ModuleKind::Standard, "Private Static Function nAme_() As Long\nEnd Function\n"),
    (ModuleKind::Standard, "Property Get nAme_()\nEnd Property\n"),
    (ModuleKind::Standard, "Property Let nAme_(v)\nEnd Property\n"),
    (ModuleKind::Class, "Property Set nAme_(v)\nEnd Property\n"),
    (ModuleKind::Standard, "Sub a(b, Optional ByVal nAme_ As Long = 1)\nEnd Sub\n"),
    (ModuleKind::Standard, "Sub a(b(), ParamArray nAme_())\nEnd Sub\n"),
    (ModuleKind::Standard, "Declare Sub nAme_ Lib \"x\" ()\n"),
    (ModuleKind::Standard, "Declare Function a Lib \"x\" Alias \"y\" (ByVal b As Long, nAme_ As Any) As Long\n"),
    (ModuleKind::Class, "Event nAme_()\n"),
    (ModuleKind::Class, "Event a(nAme_ As Long)\n"),
    (ModuleKind::Standard, "Type nAme_\na As Long\nEnd Type\n"),
    (ModuleKind::Standard, "Type a\nnAme_ As Long\nEnd Type\n"),
    (ModuleKind::Standard, "Type a\nnAme_(1 To 2) As Long\nEnd Type\n"),
    (ModuleKind::Standard, "Enum nAme_\na\nEnd Enum\n"),
    (ModuleKind::Class, "Implements nAme_\n"),
    (ModuleKind::Standard, "Sub a()\nnAme_: b = 1\nEnd Sub\n"),
    (ModuleKind::Standard, "Sub a()\nIf b Then Dim nAme_\nEnd Sub\n"),
];

const USE: &str = "Sub Z()\n NAME_ = 1\nEnd Sub\n";

#[test]
fn every_kind_of_declaration_settles_the_spelling() {
    for (kind, declaration) in DECLARATIONS {
        assert_eq!(spelling_in(&format!("{declaration}{USE}"), kind, "name_"), "nAme_", "{declaration}");
    }
    assert_eq!(spelling(&format!("#Const nAme_ = 1\n{USE}"), "name_"), "nAme_");
}

#[test]
fn a_declaration_in_an_inactive_branch_settles_the_spelling_too() {
    for (kind, declaration) in DECLARATIONS {
        for source in [
            format!("#If 0 Then\n{declaration}#End If\n{USE}"),
            format!("#If 1 Then\n#Else\n{declaration}#End If\n{USE}"),
        ] {
            assert_eq!(spelling_in(&source, kind, "name_"), "nAme_", "{source}");
        }
    }
    let continued = "#If 0 Then\nDim a, _\n _\n _\n nAme_ _\n As NAME_\n#End If\n";
    assert_eq!(spelling(&format!("{continued}{USE}"), "name_"), "nAme_");
}

#[test]
fn a_use_in_an_inactive_branch_counts_as_a_use() {
    assert_eq!(spelling("Sub S()\n abc = 1\n#If 0 Then\n ABC = 1\n#End If\nEnd Sub\n", "abc"), "ABC");
    assert_eq!(spelling("Dim abc\n#If 0 Then\n ABC = 1\n#End If\n", "abc"), "abc");
}

#[test]
fn what_only_uses_a_name_does_not_settle_its_spelling() {
    let uses = [
        "Enum a\nnAme_ = 1\nEnd Enum\n",
        "Enum a\nnAme_\nEnd Enum\n",
        "Sub a()\nReDim nAme_(1)\nEnd Sub\n",
        "Sub a()\nGoTo nAme_\nEnd Sub\n",
        "Sub a()\nb nAme_:=1\nEnd Sub\n",
        "Dim a As nAme_\n",
        "Dim a(nAme_)\n",
        "Const a = nAme_\n",
        "Sub a(Optional b = nAme_)\nEnd Sub\n",
        "Sub a()\nb.nAme_ = 1\nEnd Sub\n",
    ];
    for source in uses {
        assert_eq!(spelling(&format!("{source}{USE}"), "name_"), "NAME_", "{source}");
        let inactive = format!("#If 0 Then\n{source}#End If\n{USE}");
        assert_eq!(spelling(&inactive, "name_"), "NAME_", "{inactive}");
    }
    // Of a qualified interface, only the library is named.
    let interface = "Implements liB_.nAme_\nSub Z()\n LIB_ = NAME_\nEnd Sub\n";
    assert_eq!(spelling_in(interface, ModuleKind::Class, "lib_"), "liB_");
    assert_eq!(spelling_in(interface, ModuleKind::Class, "name_"), "NAME_");
}

#[test]
fn accented_letters_are_the_same_name_in_either_case() {
    let mut ctx = ScannerContext::new(1, 1, 0x0409);
    ctx.intern_keywords();
    let first = ctx.intern_ident("\u{e9}x").unwrap();
    assert_eq!(ctx.sym_name(first), "\u{e9}x");
    let again = ctx.intern_ident("\u{c9}X").unwrap();
    assert_eq!(first, again);
    assert_eq!(ctx.sym_name(first), "\u{c9}X");
    ctx.declare_ident(first, "\u{e9}X");
    assert_eq!(ctx.intern_ident("\u{c9}x"), Some(first));
    assert_eq!(ctx.sym_name(first), "\u{e9}X");
}

#[test]
fn a_word_of_the_language_is_spelled_like_any_name() {
    let mut ctx = ScannerContext::new(1, 1, 0x0409);
    ctx.intern_keywords();
    let id = ctx.intern_ident("print").unwrap();
    assert_eq!(ctx.sym_name(id), "print");
    let id = ctx.intern_ident("PRINT").unwrap();
    assert_eq!(ctx.sym_name(id), "PRINT");
    assert_eq!(spelling("Type a\ntexT As Long\nEnd Type\nSub S()\n b.TEXT = 1\nEnd Sub\n", "text"), "texT");
}

#[test]
fn a_declare_imports_the_name_as_it_spells_it() {
    let imports = |src: &str| -> Vec<String> {
        let mut ctx = ScannerContext::new(1, 1, 0x0409);
        ctx.intern_keywords();
        let mut arena = ExprArena::new();
        let mut parser = Parser::with_module_kind(&mut ctx, src.as_bytes(), ModuleKind::Standard);
        let top = parser.parse_module(&mut arena);
        top.iter().filter_map(|id| parser.node_spans.import_name(*id)).map(str::to_string).collect()
    };
    // Neither an earlier nor a later spelling of the name counts, but a parameter's does.
    assert_eq!(imports("Dim BEEP\nDeclare Sub Beep Lib \"x\" ()\nSub S(beep)\nEnd Sub\n"), ["Beep"]);
    assert_eq!(imports("Declare Sub Beep Lib \"x\" (ByVal bEEP As Long)\n"), ["bEEP"]);
}

#[test]
fn the_library_of_a_declare_is_a_declared_name() {
    let declare = "Declare Sub a Lib \"uSer32\" ()\n";
    let used = "Sub S()\n USER32 = 1\nEnd Sub\n";
    assert_eq!(spelling(&format!("{declare}{used}"), "user32"), "uSer32");
    assert_eq!(spelling(&format!("{used}{declare}"), "user32"), "uSer32");
    assert_eq!(spelling(&format!("#If 0 Then\n{declare}#End If\n{used}"), "user32"), "uSer32");
    // The name of the procedure is taken before the library is read.
    assert_eq!(spelling("Declare Sub uSER32 Lib \"User32\" ()\n", "user32"), "User32");
}

#[test]
fn a_name_can_be_declared_without_a_token() {
    let mut ctx = ScannerContext::new(1, 1, 0x0409);
    ctx.intern_keywords();
    ctx.declare_name("Module1");
    let id = ctx.intern_ident("MODULE1").unwrap();
    assert_eq!(ctx.sym_name(id), "Module1");
}
