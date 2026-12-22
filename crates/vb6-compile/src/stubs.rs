//! The entry stubs of a standard module's procedures.

use encoding_rs::Encoding;
use vb6_image::{Body, ProcCode, Record};

const STUB_LEN: u32 = 0x0F;
/// The most bytes of a name a stub is registered under.
const NAME_LIMIT: usize = 511;
/// The name a program starts with, and the spelling such a procedure takes.
const MAIN: &str = "Main";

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

/// The stub record of one procedure, registered under its decorated name. The limit counts bytes
/// in the project's code page, so it can cut a double-byte character in two.
///
/// The names are given in that code page.
pub fn procedure_stub(
    module: &[u8],
    procedure: &[u8],
    kind: ProcedureKind,
    encoding: &'static Encoding,
    code: ProcCode,
) -> Record {
    let spelled = encoding.decode_without_bom_handling(procedure).0;
    let procedure = if is_main(&spelled) { MAIN.as_bytes() } else { procedure };
    Record {
        name: Some(decorated_name(module, procedure, kind)),
        body: Body::ProcStub { len: STUB_LEN, proc: code },
    }
}

/// The name a procedure's stub is registered under.
pub(crate) fn decorated_name(module: &[u8], procedure: &[u8], kind: ProcedureKind) -> Vec<u8> {
    let mut name = [b"?", procedure, kind.suffix().as_bytes(), b"@", module, b"@@AAGXXZ"].concat();
    name.truncate(NAME_LIMIT);
    name
}

/// Whether a name is `Main`, ignoring letter case and character width but nothing else.
fn is_main(name: &str) -> bool {
    let narrow = |c: char| match c {
        '\u{FF21}'..='\u{FF3A}' | '\u{FF41}'..='\u{FF5A}' => {
            char::from_u32(u32::from(c) - 0xFEE0).unwrap_or(c)
        }
        _ => c,
    };
    name.chars().map(|c| narrow(c).to_ascii_lowercase()).eq(MAIN.chars().map(|c| c.to_ascii_lowercase()))
}

/// Whether a standard module's procedure is the one a program can start with. A `Function`
/// always has a result, so it never is.
pub fn is_startup_procedure(name: &str, kind: ProcedureKind, parameters: usize) -> bool {
    kind == ProcedureKind::Sub && parameters == 0 && is_main(name)
}
