//! Where the temporaries of a call's arguments go. The values of all the
//! arguments are made first, in the order written, with the temporaries their
//! parts need; then each argument is converted for its parameter, taking the
//! temporary it is passed in. The statement releases them in the same order.

mod common;

use std::collections::HashMap;

use common::{bytes, lower};
use vb6_codegen::{lower_module_with_classes, LowerErrorKind};
use vb6_sema::frontend::ast::ExprArena;
use vb6_sema::frontend::parser::Parser;
use vb6_sema::frontend::scanner::ScannerContext;
use vb6_sema::sema::{bind_with_classes, ClassMemberSlot, ExternalClass, VbaType};

const PROCEDURES: &str = "Sub Tt(ByVal x As String, ByVal y As String)\nEnd Sub\n\
    Sub Rr(x As String, y As String)\nEnd Sub\n\
    Sub Vl(ByVal x As Long, ByVal y As Long)\nEnd Sub\n\
    Sub Rl(x As Long, y As Long)\nEnd Sub\n\
    Sub Ts(ByVal x As String, ByVal y As Long)\nEnd Sub\n\
    Sub Vv(ByVal x As Variant, ByVal y As Variant)\nEnd Sub\n\
    Sub Rv(x As Variant, y As Variant)\nEnd Sub\n\
    Sub Sv(ByVal x As String, ByVal y As Variant)\nEnd Sub\n\
    Sub Ra(x As String, y As Long)\nEnd Sub\n\
    Sub To_(ByVal x As String, Optional ByVal y As Long = 7)\nEnd Sub\n\
    Function H(x As String) As String\nEnd Function\n";

// `a` to `d` are at -0x88 to -0x94, `s` at -0x98, so the temporaries start
// below those, the `Variant`s and the array.
const DECLARATIONS: &str = "Dim a As String, b As String, c As String, d As String, s As String\n\
    Dim v As Variant, w As Variant, x As Variant, y As Variant, z As Variant\n\
    Dim n(3) As Long, m() As Long\n";

fn compile(statement: &str) -> Result<Vec<u8>, LowerErrorKind> {
    let source = format!("{PROCEDURES}Sub S()\n{DECLARATIONS}{statement}\nEnd Sub\n");
    let lowered = lower(&source);
    match &lowered.result {
        Ok(_) => Ok(lowered.module().procs.last().expect("S").code.to_vec()),
        Err(error) => Err(*error),
    }
}

#[track_caller]
fn check(cases: &[(&str, &str)]) {
    for (statement, expected) in cases {
        assert_eq!(compile(statement), Ok(bytes(expected)), "{statement}");
    }
}

#[test]
fn the_joins_inside_every_argument_come_before_the_strings_passed() {
    check(&[
        (
            "Tt a & b & \"1\", c & d & \"2\"",
            "6c 70 ff 6c 6c ff 2a 23 f0 fe 1b 00 00 2a 23 e8 fe 6c 78 ff 6c 74 ff 2a 23 f4 fe \
             1b 01 00 2a 23 ec fe 0a 02 00 08 00 32 08 00 f4 fe f0 fe ec fe e8 fe 14",
        ),
        (
            "Rr a & b & \"1\", c & d & \"2\"",
            "6c 70 ff 6c 6c ff 2a 23 f0 fe 1b 00 00 2a fd c7 e8 fe 6c 78 ff 6c 74 ff 2a 23 f4 fe \
             1b 01 00 2a fd c7 ec fe 0a 02 00 08 00 32 08 00 f4 fe f0 fe ec fe e8 fe 14",
        ),
        (
            "Vl a & b & \"1\", c & d & \"2\"",
            "6c 70 ff 6c 6c ff 2a 23 f0 fe 1b 00 00 2a 23 e8 fe 50 6c 78 ff 6c 74 ff 2a 23 f4 fe \
             1b 01 00 2a 23 ec fe 50 0a 02 00 08 00 32 08 00 f4 fe f0 fe ec fe e8 fe 14",
        ),
    ]);
}

/// Arguments written by name are converted in the order written.
#[test]
fn named_arguments_are_converted_in_the_order_written() {
    check(&[(
        "Tt y:=a & b & \"1\", x:=c & d & \"2\"",
        "6c 78 ff 6c 74 ff 2a 23 f4 fe 1b 00 00 2a 23 ec fe 6c 70 ff 6c 6c ff 2a 23 f0 fe \
         1b 01 00 2a 23 e8 fe 0a 02 00 08 00 32 08 00 f4 fe f0 fe ec fe e8 fe 14",
    )]);
}

#[test]
fn what_a_later_argument_needs_comes_before_what_an_earlier_one_is_passed_in() {
    check(&[
        (
            "Ts a & \"1\", Len(b & \"2\")",
            "6c 74 ff 1b 00 00 2a 23 f4 fe 4a 6c 78 ff 1b 01 00 2a 23 f0 fe 0a 02 00 08 00 \
             32 04 00 f4 fe f0 fe 14",
        ),
        // The temporary of a number passed `ByRef` is taken when it is
        // converted too.
        (
            "Rl 5, Len(a & \"1\")",
            "6c 78 ff 1b 00 00 2a 23 f4 fe 4a 59 ec fe f5 05 00 00 00 59 f0 fe 0a 01 00 08 00 \
             2f f4 fe 14",
        ),
        // What a procedure's own argument needs, among them.
        (
            "Tt a & b, H(c & \"2\")",
            "6c 70 ff 1b 00 00 2a fd c7 f4 fe 0b 01 00 04 00 23 ec fe 6c 78 ff 6c 74 ff 2a \
             23 f0 fe 0a 02 00 08 00 32 06 00 f4 fe f0 fe ec fe 14",
        ),
        (
            "Ra a & \"1\", n(Len(b & \"2\"))",
            "6c 74 ff 1b 00 00 2a 23 f4 fe 4a 04 00 ff 40 6c 78 ff 1b 01 00 2a fd c7 f0 fe \
             0a 02 00 08 00 32 04 00 f4 fe f0 fe 14",
        ),
        // A `Variant` variable's string takes its temporary when converted.
        (
            "Tt v, a & b & \"1\"",
            "6c 78 ff 6c 74 ff 2a 23 f4 fe 1b 00 00 2a 23 ec fe 04 58 ff fd fe f0 fe \
             0a 01 00 08 00 32 06 00 f4 fe f0 fe ec fe 14",
        ),
    ]);
}

#[test]
fn an_omitted_argument_is_converted_after_those_written() {
    check(&[(
        "To_ a & b & \"1\"",
        "f5 07 00 00 00 6c 78 ff 6c 74 ff 2a 23 f4 fe 1b 00 00 2a 23 f0 fe 0a 01 00 08 00 \
         32 04 00 f4 fe f0 fe 14",
    )]);
}

/// The result of an operator on a `Variant` is in a temporary from the start,
/// but is listed for release when the argument takes it.
#[test]
fn a_computed_variant_is_listed_after_the_operators_inside_the_arguments() {
    check(&[
        (
            "Vv v + w, (x + y) + z",
            "04 38 ff 04 28 ff fb 94 d8 fe 04 18 ff fb 94 c8 fe 25 04 58 ff 04 48 ff fb 94 \
             e8 fe 25 0a 00 00 20 00 36 06 00 d8 fe e8 fe c8 fe 14",
        ),
        (
            "Rv v + w, (x + y) + z",
            "04 38 ff 04 28 ff fb 94 d8 fe 04 18 ff fb 94 c8 fe 04 58 ff 04 48 ff fb 94 \
             e8 fe 0a 00 00 08 00 36 06 00 d8 fe e8 fe c8 fe 14",
        ),
        (
            "Tt v + w, (x + y) + z",
            "04 38 ff 04 28 ff fb 94 d8 fe 04 18 ff fb 94 c8 fe fd fe c0 fe 04 58 ff 04 48 ff \
             fb 94 e8 fe fd fe c4 fe 0a 00 00 08 00 32 04 00 c4 fe c0 fe 36 06 00 d8 fe e8 fe \
             c8 fe 14",
        ),
        (
            "Vl v + w, (x + y) + z",
            "04 38 ff 04 28 ff fb 94 d8 fe 04 18 ff fb 94 c8 fe fc 22 04 58 ff 04 48 ff fb 94 \
             e8 fe fc 22 0a 00 00 08 00 36 06 00 d8 fe e8 fe c8 fe 14",
        ),
    ]);
}

/// The arguments of a runtime function are made the same way.
#[test]
fn a_runtime_function_makes_its_values_before_converting_them() {
    check(&[(
        "s = Left$(a & b & \"1\", Len(c & d & \"2\"))",
        "6c 70 ff 6c 6c ff 2a 23 f0 fe 1b 00 00 2a 23 ec fe 4a 6c 78 ff 6c 74 ff 2a 23 f4 fe \
         1b 01 00 2a 23 e8 fe 0b 02 00 08 00 31 68 ff 32 08 00 f4 fe f0 fe ec fe e8 fe 14",
    )]);
}

/// Where making a `Variant` argument and converting it are not told apart,
/// temporaries of another argument between the two are not placed yet. The same
/// holds for an element of a dynamic array whose index needs some.
#[test]
fn an_order_that_is_not_implemented_is_refused() {
    for statement in [
        "Sv a & \"1\", H(b & \"2\")",
        "Vv H(a & \"1\"), Len(b & \"2\")",
        "Vv H(a), H(b)",
        "Ra a & \"1\", m(Len(b & \"2\"))",
    ] {
        assert_eq!(compile(statement), Err(LowerErrorKind::UnsupportedNode), "{statement}");
    }
}

/// The code of a procedure calling `c.M`, which takes two `Long`s.
fn class_call(by_val: bool, call: &str) -> Result<Vec<u8>, LowerErrorKind> {
    let source = format!(
        "Function G(x As Long) As Long\nEnd Function\n\
         Sub S()\nDim c As New Class1\nDim l As Long, a(3) As Long, d() As Long\n{call}\nEnd Sub\n"
    );
    let mut ctx = ScannerContext::new(1, 1, 0x0409);
    ctx.intern_keywords();
    let mut arena = ExprArena::new();
    let mut parser = Parser::new(&mut ctx, source.as_bytes());
    let top = parser.parse_module(&mut arena);
    assert!(parser.diagnostics.is_empty(), "source has diagnostics: {source}");
    let spans = std::mem::take(&mut parser.node_spans);
    let visibility = std::mem::take(&mut parser.decl_public);
    drop(parser);
    let param = (VbaType::Long, by_val);
    let method = ClassMemberSlot::Method {
        name: "M".to_string(),
        ret_type: None,
        params: vec![param.clone(), param],
    };
    let classes: HashMap<String, ExternalClass> =
        [("class1".to_string(), ExternalClass { members: vec![method] })].into();
    let module = bind_with_classes(&ctx, &arena, &top, &spans, &visibility, &classes);
    lower_module_with_classes(&module, &arena, 0x0008, &classes)
        .map(|mut lowered| lowered.procs.pop().expect("S").code)
        .map_err(|error| error.kind)
}

#[test]
fn a_class_method_call_makes_its_values_before_taking_the_temporaries_it_passes() {
    for (by_val, call, expected) in [
        (
            false,
            "c.M 5, G(l + 1)",
            "6c 74 ff f5 01 00 00 00 aa 59 50 ff 5e 00 00 04 00 59 48 ff f5 05 00 00 00 59 4c ff \
             04 78 ff 24 01 00 0d 1c 00 02 00 14",
        ),
        (
            false,
            "c.M G(l + 1), G(l + 2)",
            "6c 74 ff f5 02 00 00 00 aa 59 4c ff 5e 00 00 04 00 59 44 ff 6c 74 ff f5 01 00 00 00 \
             aa 59 50 ff 5e 00 00 04 00 59 48 ff 04 78 ff 24 01 00 0d 1c 00 02 00 14",
        ),
        // The index of an element passed by its address is part of the value.
        (
            false,
            "c.M a(G(l + 1)), 6",
            "f5 06 00 00 00 59 4c ff 6c 74 ff f5 01 00 00 00 aa 59 50 ff 5e 00 00 04 00 04 5c ff \
             40 04 78 ff 24 01 00 0d 1c 00 02 00 14",
        ),
        (
            false,
            "c.M 6, a(G(l + 1))",
            "6c 74 ff f5 01 00 00 00 aa 59 50 ff 5e 00 00 04 00 04 5c ff 40 f5 06 00 00 00 59 4c ff \
             04 78 ff 24 01 00 0d 1c 00 02 00 14",
        ),
        // The lock of a dynamic array is taken when its argument is converted.
        (
            false,
            "c.M 6, d(1)",
            "f5 01 00 00 00 04 54 ff 2e 4c ff 40 f5 06 00 00 00 59 50 ff 04 78 ff 24 00 00 0d 1c 00 \
             01 00 2d 4c ff 14",
        ),
        (
            true,
            "c.M 5, G(l + 1)",
            "6c 74 ff f5 01 00 00 00 aa 59 50 ff 5e 00 00 04 00 f5 05 00 00 00 04 78 ff 24 01 00 0d \
             1c 00 02 00 14",
        ),
    ] {
        assert_eq!(class_call(by_val, call), Ok(bytes(expected)), "{call}");
    }
    for call in ["c.M d(G(l + 1)), 6", "c.M 6, d(G(l + 1))"] {
        assert_eq!(class_call(false, call), Err(LowerErrorKind::UnsupportedNode), "{call}");
    }
}
