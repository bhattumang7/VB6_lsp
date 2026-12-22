//! The type and value a `Const` gets from its expression.

use vb6_sema::sema::{bind, BoundModule, VbaType};
use vb6_syntax::frontend::ast::{AstLit, ExprArena};
use vb6_syntax::frontend::parser::{ModuleKind, Parser};
use vb6_syntax::frontend::scanner::ScannerContext;

fn module(src: &str) -> BoundModule {
    let mut ctx = ScannerContext::new(1, 1, 0x0409);
    ctx.intern_keywords();
    let mut arena = ExprArena::new();
    let mut parser = Parser::with_module_kind(&mut ctx, src.as_bytes(), ModuleKind::Standard);
    let top = parser.parse_module(&mut arena);
    let spans = std::mem::take(&mut parser.node_spans);
    let vis = std::mem::take(&mut parser.decl_public);
    drop(parser);
    bind(&ctx, &arena, &top, &spans, &vis)
}

type Value = (VbaType, Option<i64>, Option<AstLit>);

fn values(src: &str) -> Vec<Value> {
    module(src)
        .module_vars
        .iter()
        .map(|v| (v.vba_type.clone(), v.const_value, v.const_lit.clone()))
        .collect()
}

fn whole(ty: VbaType, value: i64) -> Value {
    (ty, Some(value), None)
}

fn other(ty: VbaType, value: AstLit) -> Value {
    (ty, None, Some(value))
}

fn unknown(ty: VbaType) -> Value {
    (ty, None, None)
}

fn text(s: &str) -> AstLit {
    AstLit::Str(s.into())
}

#[test]
fn a_value_gives_an_untyped_constant_its_type() {
    let found = values(
        "Const a = 1 + 2\n\
         Const b = a * 100000\n\
         Const c = 10 / 4\n\
         Const d = (a = 3) And True\n\
         Const e = \"x\" & a & \"y\"\n\
         Const f = 2@ * 3\n\
         Const g = -a\n",
    );
    assert_eq!(
        found,
        vec![
            whole(VbaType::Integer, 3),
            whole(VbaType::Long, 300_000),
            other(VbaType::Double, AstLit::Double(2.5)),
            other(VbaType::Boolean, AstLit::Bool(true)),
            other(VbaType::String, text("x3y")),
            other(VbaType::Currency, AstLit::Currency(60_000)),
            whole(VbaType::Integer, -3),
        ]
    );
}

#[test]
fn a_declared_type_converts_the_value() {
    let found = values(
        "Const a As Byte = 100 + 100\n\
         Const b As Long = 3.5\n\
         Const c As Single = 1 / 4\n\
         Const d As String = 40 + 2\n\
         Const e As Boolean = 2 - 2\n",
    );
    assert_eq!(
        found,
        vec![
            whole(VbaType::Byte, 200),
            whole(VbaType::Long, 4),
            other(VbaType::Single, AstLit::Single(0.25)),
            other(VbaType::String, text("42")),
            other(VbaType::Boolean, AstLit::Bool(false)),
        ]
    );
}

#[test]
fn strings_compare_as_the_module_says_only_character_by_character() {
    assert_eq!(
        values("Const a = \"A\" = \"a\"\n"),
        vec![other(VbaType::Boolean, AstLit::Bool(false))]
    );
    assert_eq!(values("Option Compare Text\nConst a = \"A\" = \"a\"\n"), vec![unknown(VbaType::Variant)]);
}

#[test]
fn what_depends_on_the_locale_or_cannot_be_worked_out_has_no_value() {
    let found = values(
        "Const a = 1.5 & \"\"\n\
         Const b = \"1\" + 1\n\
         Const c = -\"1\"\n\
         Const d As Integer = \"1\"\n\
         Const e As String = 1.5\n\
         Const f = 1 \\ 0\n\
         Const g = later + 1\n\
         Const later = 1\n\
         Const h As Variant = 1\n\
         Const i = h + 1\n",
    );
    assert_eq!(
        found,
        vec![
            unknown(VbaType::Variant),
            unknown(VbaType::Variant),
            unknown(VbaType::Variant),
            unknown(VbaType::Integer),
            unknown(VbaType::String),
            unknown(VbaType::Variant),
            unknown(VbaType::Variant),
            whole(VbaType::Integer, 1),
            whole(VbaType::Variant, 1),
            unknown(VbaType::Variant),
        ]
    );
}

#[test]
fn a_procedure_constant_uses_the_module_and_earlier_local_constants() {
    let bound = module("Const a = 2\nSub S()\nConst b = a + 1\nConst c = b * b\nEnd Sub\n");
    let locals: Vec<Value> = bound.procs[0]
        .locals
        .iter()
        .map(|v| (v.vba_type.clone(), v.const_value, v.const_lit.clone()))
        .collect();
    assert_eq!(locals, vec![whole(VbaType::Integer, 3), whole(VbaType::Integer, 9)]);
}
