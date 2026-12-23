//! The values of the constants of the libraries every project sees.

use vb6_engine::session::{Library, LibraryMemberKind};
use vb6_sema::sema::{ConstantValue, KnownConstant, VbaType};
use vb6_syntax::frontend::ast::AstLit;

/// The value of each constant called `name`, with the library and type that declare it.
fn named(name: &str) -> Vec<(String, String, KnownConstant)> {
    let mut found = Vec::new();
    for library in Library::bundled() {
        for ty in &library.types {
            for (i, member) in ty.members.iter().enumerate() {
                if member.name == name {
                    found.push((library.name.clone(), ty.name.clone(), ty.constant(i).expect("a value")));
                }
            }
        }
    }
    found
}

fn literal(vba_type: VbaType, value: AstLit) -> KnownConstant {
    KnownConstant { vba_type, value: ConstantValue::Literal(value) }
}

#[test]
fn every_constant_has_a_value_and_nothing_else_does() {
    let mut constants = 0;
    for library in Library::bundled() {
        for ty in &library.types {
            for (i, member) in ty.members.iter().enumerate() {
                let is_constant = member.kind == LibraryMemberKind::Constant;
                assert_eq!(ty.constant(i).is_some(), is_constant, "{}.{}", ty.name, member.name);
                constants += usize::from(is_constant);
            }
        }
    }
    assert_eq!(constants, 728);
}

#[test]
fn string_constants() {
    for (name, text) in [
        ("vbCrLf", "\r\n"),
        ("vbNewLine", "\r\n"),
        ("vbCr", "\r"),
        ("vbLf", "\n"),
        ("vbTab", "\t"),
        ("vbNullChar", "\0"),
        ("vbBack", "\u{8}"),
        ("vbFormFeed", "\u{c}"),
        ("vbVerticalTab", "\u{b}"),
    ] {
        let expected = literal(VbaType::String, AstLit::Str(text.into()));
        assert_eq!(named(name), [("VBA".to_string(), "Constants".to_string(), expected)], "{name}");
    }
}

#[test]
fn vb_null_string_is_no_string_and_not_an_empty_one() {
    let none = KnownConstant { vba_type: VbaType::String, value: ConstantValue::NoString };
    assert_eq!(named("vbNullString"), [("VBA".to_string(), "Constants".to_string(), none)]);
}

#[test]
fn whole_number_constants() {
    let long = |v| literal(VbaType::Long, AstLit::Long(v));
    for (name, library, ty, value) in [
        ("vbObjectError", "VBA", "Constants", long(-2_147_221_504)),
        ("vbYesNo", "VBA", "VbMsgBoxStyle", long(4)),
        ("vbUseDefault", "VBA", "VbTriState", long(-2)),
        ("vbRed", "VBRUN", "ColorConstants", long(255)),
        ("vbButtonFace", "VBRUN", "SystemColorConstants", long(-2_147_483_633)),
        ("vbKeyF1", "VBRUN", "KeyCodeConstants", long(112)),
        ("vbRSTypeDynaset", "VBRUN", "RecordsetTypeConstants", literal(VbaType::Integer, AstLit::Int(1))),
    ] {
        assert_eq!(named(name), [(library.to_string(), ty.to_string(), value)], "{name}");
    }
}

#[test]
fn the_description_survives_being_written_and_read() {
    let libraries = Library::bundled();
    let text = Library::to_json(&libraries).unwrap();
    assert_eq!(Library::from_json(&text).unwrap(), libraries);
}
