//! String lengths, array bounds and `WithEvents` of declarations.

use vb6_sema::sema::{bind, ArrayBound, BoundModule, BoundTypeMember, BoundVar};
use vb6_syntax::frontend::ast::ExprArena;
use vb6_syntax::frontend::parser::{ModuleKind, Parser};
use vb6_syntax::frontend::scanner::ScannerContext;

fn bind_kind(src: &str, kind: ModuleKind) -> BoundModule {
    let mut ctx = ScannerContext::new(1, 1, 0x0409);
    ctx.intern_keywords();
    let mut arena = ExprArena::new();
    let mut parser = Parser::with_module_kind(&mut ctx, src.as_bytes(), kind);
    let top = parser.parse_module(&mut arena);
    let spans = std::mem::take(&mut parser.node_spans);
    let vis = std::mem::take(&mut parser.decl_public);
    drop(parser);
    bind(&ctx, &arena, &top, &spans, &vis)
}

/// Fixed length, number of dimensions, bounds, unevaluated, `WithEvents`.
type Shape = (Option<u16>, Option<u16>, Option<Vec<(i64, i64)>>, bool, bool);

fn pairs(bounds: &Option<Vec<ArrayBound>>) -> Option<Vec<(i64, i64)>> {
    bounds.as_ref().map(|all| all.iter().map(|b| (b.lower, b.upper)).collect())
}

fn shape(v: &BoundVar) -> Shape {
    (v.fixed_string_len, v.array_dims, pairs(&v.array_bounds), v.unevaluated, v.with_events)
}

type Member = (Option<u16>, Option<u16>, Option<Vec<(i64, i64)>>, bool);

fn member(m: &BoundTypeMember) -> Member {
    (m.fixed_string_len, m.array_dims, pairs(&m.array_bounds), m.unevaluated)
}

fn shapes(vars: &[BoundVar]) -> Vec<Shape> {
    vars.iter().map(shape).collect()
}

#[test]
fn module_variables_record_lengths_and_bounds() {
    let module = bind_kind(
        "Dim a As Long\nDim s As String * 12\nDim d() As Long\nDim f(3) As Long\n\
         Dim g(1 To 4, -2 To (2)) As String * 5\n",
        ModuleKind::Standard,
    );
    assert_eq!(
        shapes(&module.module_vars),
        [
            (None, None, None, false, false),
            (Some(12), None, None, false, false),
            (None, None, None, false, false),
            (None, Some(1), Some(vec![(0, 3)]), false, false),
            (Some(5), Some(2), Some(vec![(1, 4), (-2, 2)]), false, false),
        ]
    );
}

#[test]
fn option_base_sets_the_omitted_lower_bound() {
    let module = bind_kind(
        "Option Base 1\nDim f(3, 0 To 2) As Long\nSub P()\nDim g(5) As Long\nEnd Sub\n",
        ModuleKind::Standard,
    );
    assert_eq!(
        shapes(&module.module_vars),
        [(None, Some(2), Some(vec![(1, 3), (0, 2)]), false, false)]
    );
    assert_eq!(
        shapes(&module.procs[0].locals),
        [(None, Some(1), Some(vec![(1, 5)]), false, false)]
    );
}

#[test]
fn lengths_and_bounds_use_the_constants_declared_before_them() {
    let module = bind_kind(
        "Const N = 3\nEnum E\nRed = 5\nEnd Enum\nDim s As String * N\nDim f(N) As Long\n\
         Dim g(-N To N * 2, 0 To Red) As Long\nDim h(E.Red, 1.5 To 2.5) As String * Red\n",
        ModuleKind::Standard,
    );
    assert_eq!(
        shapes(&module.module_vars)[1..],
        [
            (Some(3), None, None, false, false),
            (None, Some(1), Some(vec![(0, 3)]), false, false),
            (None, Some(2), Some(vec![(-3, 6), (0, 5)]), false, false),
            // A fraction is rounded, a half to the even number.
            (Some(5), Some(2), Some(vec![(0, 5), (2, 2)]), false, false),
        ]
    );
}

#[test]
fn a_constant_of_the_procedure_comes_before_that_of_the_module() {
    let module = bind_kind(
        "Const N = 3\nConst M = 4\nSub P()\nDim a(N) As Long\nConst N = 7\n\
         Dim b(N, M) As Long\nStatic c As String * N\nEnd Sub\n",
        ModuleKind::Standard,
    );
    assert_eq!(
        shapes(&module.procs[0].locals),
        [
            (None, Some(1), Some(vec![(0, 3)]), false, false),
            (None, None, None, false, false),
            (None, Some(2), Some(vec![(0, 7), (0, 4)]), false, false),
            (Some(7), None, None, false, false),
        ]
    );
}

#[test]
fn a_length_or_bound_that_cannot_be_worked_out_is_marked() {
    let module = bind_kind(
        "Dim s As String * Elsewhere\nDim f(Elsewhere) As Long\nDim g(1 To 2, 0 To \"4\") As Long\n\
         Dim h(Later) As Long\nConst Later = 2\n",
        ModuleKind::Standard,
    );
    assert_eq!(
        shapes(&module.module_vars)[..4],
        [
            (None, None, None, true, false),
            (None, Some(1), None, true, false),
            (None, Some(2), None, true, false),
            (None, Some(1), None, true, false),
        ]
    );
}

#[test]
fn record_members_record_lengths_and_bounds() {
    let module = bind_kind(
        "Const N = 3\nType R\n  a As Integer\n  s As String * 4\n  d() As Long\n  \
         f(1 To 3) As Byte\n  u(N) As Byte\n  v(Elsewhere) As String * N\nEnd Type\n",
        ModuleKind::Standard,
    );
    let members: Vec<_> = module.type_decls[0].members.iter().map(member).collect();
    assert_eq!(
        members,
        [
            (None, None, None, false),
            (Some(4), None, None, false),
            (None, None, None, false),
            (None, Some(1), Some(vec![(1, 3)]), false),
            (None, Some(1), Some(vec![(0, 3)]), false),
            (Some(3), Some(1), None, true),
        ]
    );
}

#[test]
fn with_events_is_recorded_with_the_visibility() {
    let module = bind_kind(
        "Dim WithEvents a As Thing\nPublic WithEvents b As Thing\nPrivate c As Thing\n",
        ModuleKind::Class,
    );
    let vars: Vec<_> = module.module_vars.iter().map(|v| (v.with_events, v.is_public)).collect();
    assert_eq!(vars, [(true, false), (true, true), (false, false)]);
}
