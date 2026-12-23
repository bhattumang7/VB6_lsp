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
        ("Sub P Lib \"k\" (a As Long)", "P 1"),
        ("Sub P Lib \"k\" (ByRef a As Long)", "P l"),
        ("Sub P Lib \"k\" (ByVal a As String)", "P \"x\""),
        ("Sub P Lib \"k\" (ByVal a As Any)", "P l"),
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
