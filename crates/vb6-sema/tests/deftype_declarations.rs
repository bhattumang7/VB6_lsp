//! A declaration without a type has the type `Def` statements give its first letter.

use vb6_sema::sema::{bind, BoundModule, VbaType};
use vb6_syntax::frontend::ast::ExprArena;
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

fn variables(src: &str) -> Vec<VbaType> {
    module(src).module_vars.into_iter().map(|v| v.vba_type).collect()
}

fn array(element: VbaType) -> VbaType {
    VbaType::Array(Box::new(element))
}

#[test]
fn every_def_statement_gives_its_type() {
    for (def, ty) in [
        ("DefInt", VbaType::Integer), ("DefLng", VbaType::Long), ("DefSng", VbaType::Single),
        ("DefDbl", VbaType::Double), ("DefCur", VbaType::Currency), ("DefDate", VbaType::Date),
        ("DefStr", VbaType::String), ("DefObj", VbaType::Object), ("DefBool", VbaType::Boolean),
        ("DefByte", VbaType::Byte), ("DefVar", VbaType::Variant),
    ] {
        assert_eq!(variables(&format!("{def} A-Z\nPublic a\n")), [ty], "{def}");
    }
}

#[test]
fn a_written_type_is_kept() {
    assert_eq!(
        variables("DefInt A-Z\nPublic a, b As Variant, c As Long, d$, e(3), f(), g(2) As Variant\n"),
        [
            VbaType::Integer,
            VbaType::Variant,
            VbaType::Long,
            VbaType::String,
            array(VbaType::Integer),
            array(VbaType::Integer),
            array(VbaType::Variant),
        ]
    );
}

#[test]
fn only_the_letters_named_are_changed() {
    let dim = "Dim a, B, c, d, z\n";
    let (int, var) = (VbaType::Integer, VbaType::Variant);
    let expect = |src: &str, want: [&VbaType; 5]| {
        assert_eq!(variables(&format!("{src}\n{dim}")).iter().collect::<Vec<_>>(), want, "{src}");
    };
    expect("DefInt B-C", [&var, &int, &int, &var, &var]);
    expect("DefInt C-B", [&var, &int, &int, &var, &var]);
    expect("DefInt a, D-Z", [&int, &var, &var, &int, &int]);
    expect("DefInt A\nDefStr B", [&int, &VbaType::String, &var, &var, &var]);
}

#[test]
fn procedures_and_what_they_declare_follow_the_letters() {
    let bound = module(
        "DefInt A-Z\n\
         Declare Function D Lib \"x\" (p)\n\
         Function F(p, q(), r As Variant, ParamArray s())\n\
             Dim a, b As Variant\n\
             Static c\n\
             Const k = \"t\"\n\
             ReDim e(3)\n\
         End Function\n\
         Property Get G()\n\
         End Property\n\
         Sub S()\n\
         End Sub\n",
    );
    let types = |i: usize| bound.procs[i].params.iter().map(|p| p.vba_type.clone()).collect::<Vec<_>>();
    assert_eq!(bound.procs[0].ret_type, VbaType::Integer);
    assert_eq!(types(0), [VbaType::Integer]);
    assert_eq!(bound.procs[1].ret_type, VbaType::Integer);
    assert_eq!(types(1), [VbaType::Integer, array(VbaType::Integer), VbaType::Variant, array(VbaType::Variant)]);
    assert_eq!(
        bound.procs[1].locals.iter().map(|l| l.vba_type.clone()).collect::<Vec<_>>(),
        [
            VbaType::Integer,
            VbaType::Integer,
            VbaType::Variant,
            VbaType::Integer,
            VbaType::String,
            array(VbaType::Integer),
        ]
    );
    assert_eq!(bound.procs[2].ret_type, VbaType::Integer);
    assert_eq!(bound.procs[3].ret_type, VbaType::Variant);
}
