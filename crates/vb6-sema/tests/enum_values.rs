//! The values of `Enum` members.

use vb6_sema::sema::{bind, BoundModule};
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

fn values(src: &str) -> Vec<Vec<Option<i32>>> {
    module(src).enum_decls.iter().map(|e| e.members.iter().map(|m| m.value).collect()).collect()
}

/// The values of the members of one enumeration, each written on its own line.
fn members(lines: &[&str]) -> Vec<Option<i32>> {
    let found = values(&format!("Enum E\n{}\nEnd Enum\n", lines.join("\n")));
    assert_eq!(found.len(), 1);
    found[0].clone()
}

#[test]
fn members_without_an_expression_count_up_from_zero_or_the_member_before() {
    assert_eq!(members(&["a", "b", "c = 10", "d"]), [Some(0), Some(1), Some(10), Some(11)]);
}

#[test]
fn a_member_takes_the_value_of_its_expression() {
    assert_eq!(
        members(&["a = 2 * 8", "b", "c = a + b", "d", "e = &H10 Or 1", "f = Not 0", "g"]),
        [Some(16), Some(17), Some(33), Some(34), Some(17), Some(-1), Some(0)]
    );
}

#[test]
fn a_value_is_converted_to_long() {
    assert_eq!(
        members(&["a = 2.5", "b", "c = 3.5", "d = True", "e = -2.5", "f = 7 / 2"]),
        [Some(2), Some(3), Some(4), Some(-1), Some(-2), Some(4)]
    );
}

#[test]
fn the_next_value_wraps_around_at_the_largest_long() {
    assert_eq!(
        members(&["a = 2147483647", "b", "c"]),
        [Some(i32::MAX), Some(i32::MIN), Some(i32::MIN + 1)]
    );
}

#[test]
fn a_value_that_cannot_be_worked_out_is_left_out_with_those_counted_from_it() {
    assert_eq!(
        members(&["a = 1", "b = Unknown + 1", "c", "d = 3000000000#", "e = \"5\"", "f = 6"]),
        [Some(1), None, None, None, None, Some(6)]
    );
}

#[test]
fn a_member_can_use_constants_and_other_enumerations() {
    let found = values(
        "Const base = 100\n\
         Enum A\n\
         x = base\n\
         y\n\
         End Enum\n\
         Enum B\n\
         z = y * 2\n\
         w = A.x + B.z\n\
         End Enum\n",
    );
    assert_eq!(found, vec![vec![Some(100), Some(101)], vec![Some(202), Some(302)]]);
}

#[test]
fn a_name_that_two_enumerations_declare_needs_its_qualifier() {
    let found = values(
        "Enum A\n\
         x = 1\n\
         End Enum\n\
         Enum B\n\
         x = 2\n\
         End Enum\n\
         Enum C\n\
         p = x\n\
         q = B.x\n\
         End Enum\n",
    );
    assert_eq!(found, vec![vec![Some(1)], vec![Some(2)], vec![None, Some(2)]]);
}

#[test]
fn a_call_is_worked_out_unless_it_depends_on_the_locale() {
    assert_eq!(
        members(&["a = Len(\"abc\")", "b", "c = CLng(2.5)", "d = CLng(\"5\")", "e = Len(CStr(12))", "f = Len(CStr(1.5))"]),
        [Some(3), Some(4), Some(2), None, Some(2), None]
    );
}

#[test]
fn a_constant_can_use_an_enum_member() {
    let bound = module(
        "Enum A\n\
         x = 5\n\
         End Enum\n\
         Const k = x + A.x\n",
    );
    let found: Vec<_> = bound.module_vars.iter().map(|v| v.const_value).collect();
    assert_eq!(found, [Some(10)]);
}
