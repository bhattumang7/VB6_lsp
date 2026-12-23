//! Calls of `Declare`d DLL procedures. Arguments are passed as to a procedure
//! of the project; after the call the DLL's error code is kept, and a result
//! that is used goes through a temporary.

mod common;

use common::{bytes, lower};
use vb6_codegen::{Constant, ConstantUse, LowerErrorKind};

const DECLARES: &str = "Declare Sub Beep Lib \"k\" (ByVal a As Long, ByVal b As Integer)\n\
     Declare Function Ticks Lib \"k\" Alias \"GetTickCount\" () As Long\n\
     Declare Function State Lib \"k\" (ByVal a As Long) As Integer\n";

/// The code of a procedure, the module's constants and the operands naming them.
type Compiled = (Vec<u8>, Vec<Constant>, Vec<ConstantUse>);

/// What `S`, whose body is `statement`, compiles to.
fn compile(declares: &str, statement: &str) -> Result<Compiled, LowerErrorKind> {
    let source = format!("{declares}Sub S()\nDim l As Long, i As Integer\n{statement}\nEnd Sub\n");
    let lowered = lower(&source);
    match &lowered.result {
        Ok(_) => {
            let module = lowered.module();
            let proc = module.procs.last().expect("S");
            Ok((proc.code.to_vec(), module.constants.clone(), proc.constants.clone()))
        }
        Err(error) => Err(*error),
    }
}

fn declared(proc_idx: usize) -> Constant {
    Constant::Declare { module: None, proc_idx }
}

#[test]
fn a_sub_is_called_with_its_arguments_last_first() {
    for statement in ["Beep 5, 6", "Call Beep(5, 6)", "Beep b:=6, a:=5"] {
        assert_eq!(
            compile(DECLARES, statement),
            Ok((
                bytes("f4 06 f5 05 00 00 00 0a 00 00 08 00 3c 14"),
                vec![declared(0)],
                vec![ConstantUse { offset: 8, index: 0 }],
            )),
            "{statement}"
        );
    }
}

#[test]
fn a_result_that_is_used_is_stored_and_read_back_after_the_error_code() {
    // `l` is at -0x88, `i` at -0x8a, and a temporary comes after them, aligned to its size.
    assert_eq!(
        compile(DECLARES, "l = Ticks()"),
        Ok((
            bytes("5e 00 00 00 00 71 70 ff 3c 6c 70 ff 71 78 ff 14"),
            vec![declared(1)],
            vec![ConstantUse { offset: 1, index: 0 }],
        ))
    );
    assert_eq!(
        compile(DECLARES, "i = State(l)"),
        Ok((
            bytes("6c 78 ff 0b 00 00 04 00 70 74 ff 3c 6b 74 ff 70 76 ff 14"),
            vec![declared(2)],
            vec![ConstantUse { offset: 4, index: 0 }],
        ))
    );
}

#[test]
fn a_discarded_result_is_not_taken_from_the_call() {
    assert_eq!(
        compile(DECLARES, "Ticks"),
        Ok((bytes("0a 00 00 00 00 3c 14"), vec![declared(1)], vec![ConstantUse { offset: 1, index: 0 }]))
    );
}

#[test]
fn every_implemented_result_type_is_stored_or_discarded() {
    // `Boolean` shares the two-byte temporaries of `Integer`.
    let declares = "Declare Function B Lib \"k\" () As Byte\n\
         Declare Function T Lib \"k\" () As Boolean\n\
         Declare Function N Lib \"k\" () As Integer\n";
    for (statement, code, proc_idx, offset) in [
        ("B", "0a 00 00 00 00 3c 14", 0, 1),
        ("Call T", "0a 00 00 00 00 3c 14", 1, 1),
        ("N", "0a 00 00 00 00 3c 14", 2, 1),
        ("i = T()", "0b 00 00 00 00 70 74 ff 3c 6b 74 ff 70 76 ff 14", 1, 1),
    ] {
        assert_eq!(
            compile(declares, statement),
            Ok((bytes(code), vec![declared(proc_idx)], vec![ConstantUse { offset, index: 0 }])),
            "{statement}"
        );
    }
}

#[test]
fn an_omitted_argument_of_a_declare_takes_its_default() {
    let declares = "Declare Sub P Lib \"k\" (Optional ByVal a As Long = 7)\n";
    assert_eq!(
        compile(declares, "P"),
        Ok((bytes("f5 07 00 00 00 0a 00 00 04 00 3c 14"), vec![declared(0)], vec![ConstantUse { offset: 6, index: 0 }]))
    );
}

#[test]
fn what_is_not_implemented_is_refused() {
    for (declare, statement) in [
        ("Sub P Lib \"k\" (ByVal a As Any)", "P l"),
        ("Sub P Lib \"k\" (a As Variant)", "P l"),
        ("Sub P Lib \"k\" (ByVal a As Variant)", "P l"),
        ("Function P Lib \"k\" () As String", "P"),
        ("Function P Lib \"k\" () As Double", "P"),
        ("Function P Lib \"k\" () As Byte", "i = P()"),
        ("Function P Lib \"k\" ()", "P"),
    ] {
        let result = compile(&format!("Declare {declare}\n"), statement);
        assert_eq!(result.err(), Some(LowerErrorKind::UnsupportedNode), "{declare}");
    }
}

/// What the calls `P ...` of each case compile to, `P` having one parameter.
fn check_calls(parameter: &str, cases: &[(&str, &str, u32)]) {
    let declares = format!("Declare Sub P Lib \"k\" ({parameter})\n");
    for &(statement, code, offset) in cases {
        assert_eq!(
            compile(&declares, statement),
            Ok((bytes(code), vec![declared(0)], vec![ConstantUse { offset, index: 0 }])),
            "{statement}"
        );
    }
}

#[test]
fn a_byref_parameter_takes_the_address_and_with_byval_the_value() {
    check_calls(
        "a As Long",
        &[
            ("P l", "04 78 ff 0a 00 00 04 00 3c 14", 4),
            ("P ByVal l", "6c 78 ff 0a 00 00 04 00 3c 14", 4),
            ("Call P(ByVal l)", "6c 78 ff 0a 00 00 04 00 3c 14", 4),
            ("P a:=ByVal l", "6c 78 ff 0a 00 00 04 00 3c 14", 4),
            ("P ByVal 5", "f5 05 00 00 00 0a 00 00 04 00 3c 14", 6),
            ("P ByVal i", "6b 76 ff e7 0a 00 00 04 00 3c 14", 5),
        ],
    );
}

#[test]
fn an_as_any_parameter_takes_the_argument_in_its_own_type() {
    check_calls(
        "a As Any",
        &[
            ("P l", "04 78 ff 0a 00 00 04 00 3c 14", 4),
            ("P i", "04 76 ff 0a 00 00 04 00 3c 14", 4),
            ("P ByVal l", "6c 78 ff 0a 00 00 04 00 3c 14", 4),
            ("P ByVal i", "6b 76 ff 0a 00 00 04 00 3c 14", 4),
            ("P ByVal 0&", "f5 00 00 00 00 0a 00 00 04 00 3c 14", 6),
            ("P ByVal -1", "f4 ff 0a 00 00 04 00 3c 14", 3),
        ],
    );
}

#[test]
fn byval_on_a_byval_parameter_changes_nothing() {
    check_calls("ByVal a As Long", &[("P ByVal l", "6c 78 ff 0a 00 00 04 00 3c 14", 4)]);
    let own = "Sub P(ByVal a As Long)\nEnd Sub\nSub S()\nDim l As Long\n";
    let with = lower(&format!("{own}P ByVal l\nEnd Sub\n"));
    let without = lower(&format!("{own}P l\nEnd Sub\n"));
    assert_eq!(with.module().procs, without.module().procs);
}

#[test]
fn byval_that_no_call_takes_into_account_is_refused() {
    for body in [
        "Dim a(3) As Long\nl = a(ByVal 1)",
        "MsgBox ByVal l",
    ] {
        let lowered = lower(&format!("Sub S()\nDim l As Long\n{body}\nEnd Sub\n"));
        assert_eq!(lowered.result.as_ref().err(), Some(&LowerErrorKind::UnsupportedNode), "{body}");
    }
}

#[test]
fn byval_on_a_byval_parameter_given_a_runtime_string_changes_nothing() {
    let own = "Sub P(ByVal a As String)\nEnd Sub\nSub S()\n";
    let with = lower(&format!("{own}P ByVal Chr$(65)\nEnd Sub\n"));
    let without = lower(&format!("{own}P Chr$(65)\nEnd Sub\n"));
    assert_eq!(with.module().procs, without.module().procs);
}

/// The code of `S`, whose body is `body`, after the declarations of two
/// procedures `P` (`ByVal`) and `Q` (`ByRef`) taking a `String`.
fn string_call(body: &str) -> Result<Compiled, LowerErrorKind> {
    let source = format!(
        "Private Type R\nk As Long\nn As String\nEnd Type\n\
         Declare Sub P Lib \"k\" (ByVal a As String)\n\
         Declare Sub Q Lib \"k\" (a As String)\n\
         Declare Sub A Lib \"k\" (a As Any)\n\
         Declare Sub Two Lib \"k\" (ByVal a As String, ByVal b As String)\n\
         Declare Function N Lib \"k\" (ByVal a As String) As Long\n\
         Declare Sub M Lib \"k\" (ByVal a As String, ByVal b As Long)\n\
         Sub S()\n{body}\nEnd Sub\n"
    );
    let lowered = lower(&source);
    match &lowered.result {
        Ok(_) => {
            let module = lowered.module();
            let proc = module.procs.last().expect("S");
            Ok((proc.code.to_vec(), module.constants.clone(), proc.constants.clone()))
        }
        Err(error) => Err(*error),
    }
}

/// A body, its code, and where the code names which constant.
type StringCase<'a> = (&'a str, &'a str, &'a [(u32, usize)]);

fn check_strings(cases: &[StringCase]) {
    for &(body, code, uses) in cases {
        let (got, constants, got_uses) = string_call(body).unwrap_or_else(|e| panic!("{body}: {e:?}"));
        let got_uses: Vec<(u32, usize)> =
            got_uses.iter().map(|u| (u.offset, usize::from(u.index))).collect();
        assert_eq!((got, got_uses), (bytes(code), uses.to_vec()), "{body}: {constants:?}");
    }
}

#[test]
fn a_string_variable_is_passed_as_an_ansi_copy_and_copied_back() {
    // `s` is at -0x88 and the copy at -0x8c.
    let by_value = "6c 78 ff 04 74 ff 34 6c 74 ff 0a 00 00 04 00 3c \
                    6c 74 ff 04 78 ff fc 58 2f 74 ff 14";
    check_strings(&[
        ("Dim s As String\nP s", by_value, &[(11, 0)]),
        ("Dim s As String\nQ ByVal s", by_value, &[(11, 0)]),
        ("Dim s As String\nA ByVal s", by_value, &[(11, 0)]),
        (
            "Dim s As String\nQ s",
            "6c 78 ff 04 74 ff 34 04 74 ff 0a 00 00 04 00 3c 6c 74 ff 04 78 ff fc 58 2f 74 ff 14",
            &[(11, 0)],
        ),
    ]);
}

#[test]
fn a_string_that_no_variable_holds_is_not_copied_back() {
    check_strings(&[
        // In brackets the variable is only read.
        (
            "Dim s As String\nP (s)",
            "6c 78 ff 04 74 ff 34 6c 74 ff 0a 00 00 04 00 3c 2f 74 ff 14",
            &[(11, 0)],
        ),
        (
            "Const c = \"x\"\nP c",
            "1b 00 00 04 78 ff 34 6c 78 ff 0a 01 00 04 00 3c 2f 78 ff 14",
            &[(1, 0), (11, 1)],
        ),
        (
            "A ByVal \"x\"",
            "1b 00 00 04 78 ff 34 6c 78 ff 0a 01 00 04 00 3c 2f 78 ff 14",
            &[(1, 0), (11, 1)],
        ),
        // What is made for the argument is released before the ANSI copy.
        (
            "Dim s As String\nP s & \"x\"",
            "6c 78 ff 1b 00 00 2a 23 74 ff 04 70 ff 34 6c 70 ff 0a 01 00 04 00 3c \
             32 04 00 74 ff 70 ff 14",
            &[(4, 0), (18, 1)],
        ),
        (
            "P Chr$(65)",
            "f5 41 00 00 00 0b 00 00 04 00 23 78 ff 04 74 ff 34 6c 74 ff 0a 01 00 04 00 3c \
             32 04 00 78 ff 74 ff 14",
            &[(6, 0), (21, 1)],
        ),
        (
            "Dim l As Long\nP l",
            "6c 78 ff fb fe 23 74 ff 04 70 ff 34 6c 70 ff 0a 00 00 04 00 3c \
             32 04 00 74 ff 70 ff 14",
            &[(16, 0)],
        ),
        (
            "Dim v\nP v",
            "04 6c ff fd fe 68 ff 04 64 ff 34 6c 64 ff 0a 00 00 04 00 3c 32 04 00 68 ff 64 ff 14",
            &[(15, 0)],
        ),
    ]);
}

#[test]
fn record_fields_module_variables_and_parameters_are_copied_back() {
    check_strings(&[(
        "Dim r As R\nP r.n",
        "6c 78 ff 04 70 ff 34 6c 70 ff 0a 00 00 04 00 3c 6c 70 ff 04 78 ff fc 58 2f 70 ff 14",
        &[(11, 0)],
    )]);
    let declares = "Private m As String\nDeclare Sub P Lib \"k\" (ByVal a As String)\n";
    for (procedure, code) in [
        (
            "Sub S()\nP m",
            "94 08 00 00 00 04 78 ff 34 6c 78 ff 0a 00 00 04 00 3c 6c 78 ff 07 08 00 00 00 \
             fc 58 2f 78 ff 14",
        ),
        (
            "Sub S(s As String)\nP s",
            "80 0c 00 04 78 ff 34 6c 78 ff 0a 00 00 04 00 3c 6c 78 ff 6c 0c 00 fc 58 2f 78 ff 14",
        ),
        (
            "Sub S(ByVal s As String)\nP s",
            "6c 0c 00 04 78 ff 34 6c 78 ff 0a 00 00 04 00 3c 6c 78 ff 04 0c 00 fc 58 2f 78 ff 14",
        ),
    ] {
        let lowered = lower(&format!("{declares}{procedure}\nEnd Sub\n"));
        let module = lowered.module();
        assert_eq!(module.procs.last().expect("S").code.to_vec(), bytes(code), "{procedure}");
    }
}

#[test]
fn several_strings_are_copied_back_in_the_order_of_the_parameters() {
    check_strings(&[(
        "Dim s As String, t As String\nTwo s, t",
        "6c 74 ff 04 6c ff 34 6c 6c ff 6c 78 ff 04 70 ff 34 6c 70 ff 0a 00 00 08 00 3c \
         6c 70 ff 04 78 ff fc 58 6c 6c ff 04 74 ff fc 58 32 04 00 70 ff 6c ff 14",
        &[(21, 0)],
    )]);
}

#[test]
fn a_computed_string_first_is_released_before_the_copies() {
    check_strings(&[(
        "Dim s As String, t As String\nTwo s & \"x\", t",
        "6c 74 ff 04 68 ff 34 6c 68 ff 6c 78 ff 1b 00 00 2a 23 70 ff 04 6c ff 34 6c 6c ff \
         0a 01 00 08 00 3c 6c 68 ff 04 74 ff fc 58 32 06 00 70 ff 6c ff 68 ff 14",
        &[(14, 0), (28, 1)],
    )]);
}

/// What the value of any argument needs is placed before the copies, which are
/// placed in the order of the parameters.
#[test]
fn what_the_values_need_is_placed_before_what_the_arguments_are_passed_in() {
    check_strings(&[
        (
            "Dim s As String, t As String\nTwo s, t & \"x\"",
            "6c 74 ff 1b 00 00 2a 23 6c ff 04 68 ff 34 6c 68 ff 6c 78 ff 04 70 ff 34 6c 70 ff \
             0a 01 00 08 00 3c 6c 70 ff 04 78 ff fc 58 32 06 00 70 ff 6c ff 68 ff 14",
            &[(4, 0), (28, 1)],
        ),
        (
            "Dim s As String, t As String\nTwo s & \"x\", t & \"y\"",
            "6c 74 ff 1b 00 00 2a 23 68 ff 04 64 ff 34 6c 64 ff 6c 78 ff 1b 01 00 2a 23 70 ff \
             04 6c ff 34 6c 6c ff 0a 02 00 08 00 3c 32 08 00 70 ff 6c ff 68 ff 64 ff 14",
            &[(4, 0), (21, 1), (35, 2)],
        ),
        // The joins inside both values come first.
        (
            "Dim s As String, t As String\nTwo s & t & \"x\", t & s & \"y\"",
            "6c 74 ff 6c 78 ff 2a 23 6c ff 1b 00 00 2a 23 60 ff 04 5c ff 34 6c 5c ff 6c 78 ff \
             6c 74 ff 2a 23 70 ff 1b 01 00 2a 23 68 ff 04 64 ff 34 6c 64 ff 0a 02 00 08 00 3c \
             32 0c 00 70 ff 6c ff 68 ff 64 ff 60 ff 5c ff 14",
            &[(11, 0), (35, 1), (49, 2)],
        ),
        // What `Len` needs for the second argument comes before the first's copy.
        (
            "Dim s As String, t As String\nM s, Len(t & \"x\")",
            "6c 74 ff 1b 00 00 2a 23 70 ff 4a 6c 78 ff 04 6c ff 34 6c 6c ff 0a 01 00 08 00 3c \
             6c 6c ff 04 78 ff fc 58 32 04 00 70 ff 6c ff 14",
            &[(4, 0), (22, 1)],
        ),
    ]);
}

#[test]
fn the_copy_back_comes_before_a_result_is_read_and_the_next_statement_reuses_the_copy() {
    check_strings(&[
        (
            "Dim s As String, l As Long\nl = N(s)",
            "6c 78 ff 04 70 ff 34 6c 70 ff 5e 00 00 04 00 71 6c ff 3c 6c 70 ff 04 78 ff fc 58 \
             6c 6c ff 71 74 ff 2f 70 ff 14",
            &[(11, 0)],
        ),
        (
            "Dim s As String\nP s\nP s",
            "6c 78 ff 04 74 ff 34 6c 74 ff 0a 00 00 04 00 3c 6c 74 ff 04 78 ff fc 58 2f 74 ff \
             6c 78 ff 04 74 ff 34 6c 74 ff 0a 00 00 04 00 3c 6c 74 ff 04 78 ff fc 58 2f 74 ff 14",
            &[(11, 0), (38, 0)],
        ),
    ]);
}

#[test]
fn string_arguments_that_are_not_implemented_are_refused() {
    for body in [
        "Dim s As String * 8\nP s",
        "Dim s As String * 8\nQ s",
        "Dim a(3) As String\nP a(1)",
        "Dim a(3) As String\nQ a(1)",
        "Q \"x\"",
        "Dim s As String\nQ (s)",
        "Dim s As String, t As String\nTwo b:=t, a:=s",
    ] {
        assert_eq!(string_call(body).err(), Some(LowerErrorKind::UnsupportedNode), "{body}");
    }
    // Without `ByVal` an `As Any` parameter does not take a `String` yet.
    assert_eq!(string_call("Dim s As String\nA s").err(), Some(LowerErrorKind::UnsupportedType));
    let omitted = "Declare Sub O Lib \"k\" (Optional ByVal a As String = \"x\")\n";
    assert_eq!(compile(omitted, "O").err(), Some(LowerErrorKind::UnsupportedNode));
    let result = "Declare Function F Lib \"k\" () As String\n";
    assert_eq!(compile(result, "Dim s As String\ns = F()").err(), Some(LowerErrorKind::UnsupportedNode));
}
