//! The entry stubs of a standard module's procedures.

use vb6_image::{Body, ProcCode, Record};

const STUB_LEN: u32 = 0x0F;
/// The longest name a stub is registered under.
const NAME_LIMIT: usize = 511;

/// What a procedure is declared as.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ProcedureKind {
    Sub,
    Function,
    PropertyGet,
    PropertyLet,
    PropertySet,
}

impl ProcedureKind {
    fn suffix(self) -> &'static str {
        match self {
            ProcedureKind::Sub | ProcedureKind::Function => "",
            ProcedureKind::PropertyGet => "__Get",
            ProcedureKind::PropertyLet => "__Let",
            ProcedureKind::PropertySet => "__Set",
        }
    }
}

/// The stub record of one procedure, registered under its decorated name.
pub fn procedure_stub(module: &str, procedure: &str, kind: ProcedureKind, code: ProcCode) -> Record {
    let name = format!("?{procedure}{}@{module}@@AAGXXZ", kind.suffix());
    Record {
        name: Some(name.chars().take(NAME_LIMIT).collect()),
        body: Body::ProcStub { len: STUB_LEN, proc: code },
    }
}

/// Whether a standard module's procedure is the one a program can start with.
pub fn is_startup_procedure(name: &str, kind: ProcedureKind, parameters: usize) -> bool {
    if !name.eq_ignore_ascii_case("Main") || parameters != 0 {
        return false;
    }
    match kind {
        ProcedureKind::Sub => true,
        ProcedureKind::Function => {
            unimplemented!("which result types let a Function named Main start the program")
        }
        ProcedureKind::PropertyGet | ProcedureKind::PropertyLet | ProcedureKind::PropertySet => false,
    }
}
