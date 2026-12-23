use super::*;
use crate::frontend::ast::AstLit;
use crate::sema::project::{ConstantValue, KnownConstant};
use crate::sema::types::VbaType;

/// The constants the statement `x = <expression>` of a module uses, in a project whose module
/// `Defs` is `defs`.
fn used(defs: &str, expression: &str) -> Vec<KnownConstant> {
    let main = format!("Sub S()\n    x = {expression}\nEnd Sub\n");
    let files = [("Defs.bas", defs), ("Main.bas", main.as_str())];
    let session = Session::with_config(
        files.iter().map(|(p, s)| (p.to_string(), s.as_bytes().to_vec())).collect(),
        SessionConfig::default(),
    );
    session.modules[1].bound.outside_constants.values().cloned().collect()
}

fn literal(vba_type: VbaType, value: AstLit) -> KnownConstant {
    KnownConstant { vba_type, value: ConstantValue::Literal(value) }
}

const DEFS: &str = "Public Const Limit As Integer = 7\nPrivate Const Hidden = 1\nPublic v As Long\n\
Public Enum Colour\n    Red = 3\n    Blue\nEnd Enum\n";

#[test]
fn constants_of_another_module() {
    assert_eq!(used(DEFS, "Limit"), [literal(VbaType::Integer, AstLit::Int(7))]);
    assert_eq!(used(DEFS, "Defs.Limit"), [literal(VbaType::Integer, AstLit::Int(7))]);
    assert_eq!(used(DEFS, "Blue"), [literal(VbaType::Long, AstLit::Long(4))]);
    assert_eq!(used(DEFS, "Colour.Red"), [literal(VbaType::Long, AstLit::Long(3))]);
    assert_eq!(used(DEFS, "Hidden"), []);
    assert_eq!(used(DEFS, "v"), []);
}

#[test]
fn constants_of_a_library() {
    let crlf = literal(VbaType::String, AstLit::Str("\r\n".into()));
    for name in ["vbCrLf", "VBCRLF", "VBA.vbCrLf"] {
        assert_eq!(used("", name), [crlf.clone()], "{name}");
    }
    let none = KnownConstant { vba_type: VbaType::String, value: ConstantValue::NoString };
    assert_eq!(used("", "vbNullString"), [none]);
    assert_eq!(used("", "vbRed"), [literal(VbaType::Long, AstLit::Long(255))]);
    assert_eq!(used("", "VBRUN.ColorConstants.vbRed"), [literal(VbaType::Long, AstLit::Long(255))]);
}

#[test]
fn a_constant_of_the_project_comes_before_that_of_a_library() {
    let defs = "Public Const vbRed = 1\n";
    assert_eq!(used(defs, "vbRed"), [literal(VbaType::Integer, AstLit::Int(1))]);
}

#[test]
fn a_changed_constant_reaches_the_modules_that_use_it() {
    let main = "Sub S()\n    x = Limit\nEnd Sub\n";
    let files = [("Defs.bas", DEFS), ("Main.bas", main)];
    let mut session = Session::with_config(
        files.iter().map(|(p, s)| (p.to_string(), s.as_bytes().to_vec())).collect(),
        SessionConfig::default(),
    );
    session.update_file("Defs.bas", DEFS.replace("= 7", "= 8").into_bytes());
    let found: Vec<_> = session.modules[1].bound.outside_constants.values().cloned().collect();
    assert_eq!(found, [literal(VbaType::Integer, AstLit::Int(8))]);
}
