//! The defaults of `Optional` parameters, converted to the parameters' types, and what a
//! `Declare` imports.

use vb6_sema::sema::{
    bind, bind_in_project, Access, BoundImport, BoundModule, MemberHit, MemberLookup,
    NameResolution, ParamDefault, ProjectScope, SemType, TypeName, VbaType,
};
use vb6_syntax::frontend::ast::{AstLit, ExprArena};
use vb6_syntax::frontend::parser::{ModuleKind, Parser};
use vb6_syntax::frontend::scanner::ScannerContext;

/// A project with an enumeration `Shade`, a class `Car` and a user type `Rec` in other modules.
struct Elsewhere;

impl ProjectScope for Elsewhere {
    fn sem_of_type_name(&self, _: usize, ty: &TypeName) -> SemType {
        match ty.name.as_str() {
            "shade" => SemType::Value(VbaType::Long),
            "car" => SemType::Class { module: 1 },
            "rec" => SemType::Udt { module: 1, idx: 0 },
            other => SemType::Unknown(other.to_string()),
        }
    }
    fn resolve_type_decl(&self, _: usize, _: &TypeName) -> NameResolution {
        NameResolution::Unresolved
    }
    fn resolve_qualifier(&self, _: usize, _: &str) -> NameResolution {
        NameResolution::Unresolved
    }
    fn type_name(&self, _: &SemType) -> String {
        String::new()
    }
    fn self_type(&self, _: usize) -> SemType {
        SemType::LateBound
    }
    fn lookup_module_scope(&self, _: usize, _: &str, _: Access) -> Option<MemberHit> {
        None
    }
    fn lookup_global(&self, _: usize, _: &str) -> Option<MemberHit> {
        None
    }
    fn lookup_member(&self, _: usize, _: &SemType, _: &str, _: Access) -> MemberLookup {
        MemberLookup::NoSuchMember
    }
    fn default_member(&self, _: usize, _: &SemType) -> Option<MemberHit> {
        None
    }
}

fn module(src: &str, kind: ModuleKind, in_project: bool) -> BoundModule {
    let mut ctx = ScannerContext::new(1, 1, 0x0409);
    ctx.intern_keywords();
    let mut arena = ExprArena::new();
    let mut parser = Parser::with_module_kind(&mut ctx, src.as_bytes(), kind);
    let top = parser.parse_module(&mut arena);
    let spans = std::mem::take(&mut parser.node_spans);
    let vis = std::mem::take(&mut parser.decl_public);
    drop(parser);
    if in_project {
        bind_in_project(&ctx, &arena, &top, &spans, &vis, 0, &Elsewhere)
    } else {
        bind(&ctx, &arena, &top, &spans, &vis)
    }
}

/// The default of every parameter of every procedure, in the order of the text.
fn defaults_of(module: &BoundModule) -> Vec<Option<ParamDefault>> {
    module.procs.iter().flat_map(|p| &p.params).map(|p| p.default.clone()).collect()
}

/// The default of the only parameter of a Sub, `p`, declared with `param` after `before`.
fn default(before: &str, param: &str, in_project: bool) -> Option<ParamDefault> {
    let src = format!("{before}Sub S({param})\nEnd Sub\n");
    let found = defaults_of(&module(&src, ModuleKind::Standard, in_project));
    assert_eq!(found.len(), 1, "{src}");
    found.into_iter().next().flatten()
}

fn value(vba_type: VbaType, value: AstLit) -> Option<ParamDefault> {
    Some(ParamDefault::Value { vba_type, value })
}

fn text(s: &str) -> AstLit {
    AstLit::Str(s.into())
}

const UNEVALUATED: Option<ParamDefault> = Some(ParamDefault::Unevaluated);

#[test]
fn a_default_is_converted_to_the_type_of_the_parameter() {
    for (param, expected) in [
        ("Optional p As Byte = 5", value(VbaType::Byte, AstLit::Int(5))),
        ("Optional p As Integer = 5", value(VbaType::Integer, AstLit::Int(5))),
        ("Optional p As Long = 5", value(VbaType::Long, AstLit::Long(5))),
        ("Optional p As Long = 2.5", value(VbaType::Long, AstLit::Long(2))),
        ("Optional p As Integer = -32768", value(VbaType::Integer, AstLit::Int(-32768))),
        ("Optional p As Single = 1.5", value(VbaType::Single, AstLit::Single(1.5))),
        ("Optional p As Double = 5", value(VbaType::Double, AstLit::Double(5.0))),
        ("Optional p As Currency = 5", value(VbaType::Currency, AstLit::Currency(50_000))),
        ("Optional p As Date = 2", value(VbaType::Date, AstLit::Date(2.0))),
        ("Optional p As Boolean = 7", value(VbaType::Boolean, AstLit::Bool(true))),
        ("Optional p As String = \"\"", value(VbaType::String, text(""))),
        ("Optional p As String = 42", value(VbaType::String, text("42"))),
        ("Optional ByVal p As Double = 1 + 2", value(VbaType::Double, AstLit::Double(3.0))),
        ("Optional p& = 5", value(VbaType::Long, AstLit::Long(5))),
    ] {
        assert_eq!(default("", param, false), expected, "{param}");
        assert_eq!(default("", param, true), expected, "{param}");
    }
}

#[test]
fn a_variant_keeps_the_default_in_its_own_type() {
    for (param, expected) in [
        ("Optional p = 5", value(VbaType::Integer, AstLit::Int(5))),
        ("Optional p As Variant = 100000", value(VbaType::Long, AstLit::Long(100_000))),
        ("Optional p = 1.5", value(VbaType::Double, AstLit::Double(1.5))),
        ("Optional p = True", value(VbaType::Boolean, AstLit::Bool(true))),
        ("Optional p = \"x\"", value(VbaType::String, text("x"))),
        ("Optional p = Null", value(VbaType::Variant, AstLit::Null)),
        ("Optional p = Empty", value(VbaType::Variant, AstLit::Empty)),
    ] {
        assert_eq!(default("", param, false), expected, "{param}");
    }
}

#[test]
fn a_def_statement_gives_the_type_a_default_is_converted_to() {
    let expected = value(VbaType::Double, AstLit::Double(5.0));
    assert_eq!(default("DefDbl P\n", "Optional p = 5", false), expected);
}

#[test]
fn a_parameter_without_a_default_has_none() {
    let src = "Sub S(a, Optional b As Long, Optional c = 1, ParamArray d())\nEnd Sub\n";
    let found = defaults_of(&module(src, ModuleKind::Standard, false));
    // A ParamArray cannot follow Optional parameters; its place in the list is kept.
    assert_eq!(found, [None, None, value(VbaType::Integer, AstLit::Int(1)), None]);
}

#[test]
fn a_default_uses_the_constants_and_enumerations_of_the_module() {
    let before = "Const K = 3\nPrivate Enum E\n    One = 1\n    Two\nEnd Enum\n";
    for (param, expected) in [
        ("Optional p As Double = K * 2", value(VbaType::Double, AstLit::Double(6.0))),
        ("Optional p = Two", value(VbaType::Long, AstLit::Long(2))),
        ("Optional p As E = Two", value(VbaType::Long, AstLit::Long(2))),
        ("Optional p As E = E.One", value(VbaType::Long, AstLit::Long(1))),
        ("Optional p As E = 7", value(VbaType::Long, AstLit::Long(7))),
    ] {
        assert_eq!(default(before, param, false), expected, "{param}");
        assert_eq!(default(before, param, true), expected, "{param}");
    }
}

#[test]
fn an_object_parameter_takes_nothing() {
    for param in ["Optional p As Object = Nothing", "Optional p As Car = Nothing", "Optional p = Nothing"] {
        for in_project in [false, true] {
            assert_eq!(default("", param, in_project), Some(ParamDefault::Nothing), "{param}");
        }
    }
    assert_eq!(default("", "Optional p As Long = Nothing", false), UNEVALUATED);
}

#[test]
fn the_named_type_of_a_parameter_is_the_projects_to_tell() {
    let long = value(VbaType::Long, AstLit::Long(5));
    assert_eq!(default("", "Optional p As Shade = 5", false), UNEVALUATED);
    assert_eq!(default("", "Optional p As Shade = 5", true), long);
    // An object parameter does not convert its default.
    let whole = value(VbaType::Integer, AstLit::Int(5));
    assert_eq!(default("", "Optional p As Car = 5", true), whole);
    assert_eq!(default("", "Optional p As Rec = 5", true), UNEVALUATED);
    assert_eq!(default("", "Optional p As Elsewhere = 5", true), UNEVALUATED);
}

#[test]
fn a_default_that_cannot_be_worked_out_here_is_marked() {
    for param in [
        "Optional p As Long = DeclaredElsewhere",
        "Optional p As Long = \"5\"",
        "Optional p As String = 1.5",
        "Optional p As Byte = 256",
    ] {
        assert_eq!(default("", param, false), UNEVALUATED, "{param}");
    }
}

#[test]
fn every_kind_of_procedure_has_its_defaults() {
    let src = "Private Declare Sub D Lib \"x\" (Optional ByVal a As Long = 1)\n\
Public Function F(Optional a As Long = 2) As Long\nEnd Function\n\
Friend Sub G(Optional a As Long = 3)\nEnd Sub\n\
Property Get P(Optional a As Long = 4) As Long\nEnd Property\n\
Property Let P(Optional a As Long = 5, ByVal v As Long)\nEnd Property\n";
    let long = |n| value(VbaType::Long, AstLit::Long(n));
    let found = defaults_of(&module(src, ModuleKind::Class, false));
    assert_eq!(found, [long(1), long(2), long(3), long(4), long(5), None]);
}

#[test]
fn a_declare_keeps_its_library_and_alias_as_written() {
    let src = "Declare Sub A Lib \"User32.dll\" ()\n\
Declare Function B Lib \"kernel32\" Alias \"GetTickCount\" () As Long\n\
Declare Function C Lib \"x\" Alias \"#12\" (ByVal n As Long) As Long\n\
Sub S()\nEnd Sub\n";
    for in_project in [false, true] {
        let bound = module(src, ModuleKind::Standard, in_project);
        let imports: Vec<Option<BoundImport>> = bound.procs.iter().map(|p| p.import.clone()).collect();
        let from = |library: &str, alias: Option<&str>, name: &str| {
            Some(BoundImport { library: library.into(), alias: alias.map(Into::into), name: name.into() })
        };
        let expected = [
            from("User32.dll", None, "A"),
            from("kernel32", Some("GetTickCount"), "B"),
            from("x", Some("#12"), "C"),
            None,
        ];
        assert_eq!(imports, expected);
    }
}
