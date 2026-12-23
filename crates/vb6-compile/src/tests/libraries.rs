use super::*;
use vb6_sema::frontend::ast::AstLit;
use vb6_sema::sema::ConstantValue;

/// The positions of the libraries every project has, and of the first referenced one.
const VBA: usize = 0;
const VBRUN: usize = 1;
const VB: usize = 2;
const FIRST_REFERENCE: usize = 3;

fn type_index(libraries: &Libraries, lib: usize, name: &str) -> usize {
    libraries.library(lib).types[&name.to_lowercase()]
}

fn member_index(libraries: &Libraries, lib: usize, ty: usize, name: &str) -> usize {
    let members = &libraries.library(lib).library.types[ty].members;
    members.iter().position(|m| m.name == name).unwrap()
}

/// The hit for constant `name` of type `owner`, with the value's type.
fn constant_of(libraries: &Libraries, lib: usize, owner: &str, name: &str, ty: VbaType) -> MemberHit {
    let owner = type_index(libraries, lib, owner);
    let member = member_index(libraries, lib, owner, name);
    MemberHit {
        resolution: NameResolution::LibraryMember { lib, ty: owner, member },
        sem: SemType::Value(ty),
        callable: None,
    }
}

fn enumeration_of(libraries: &Libraries, lib: usize, name: &str) -> MemberHit {
    let ty = type_index(libraries, lib, name);
    MemberHit {
        resolution: NameResolution::LibraryType { lib, ty },
        sem: SemType::Namespace(Qualifier::LibraryEnum { lib, ty }),
        callable: None,
    }
}

fn module_of(libraries: &Libraries, lib: usize, name: &str) -> MemberHit {
    let ty = type_index(libraries, lib, name);
    MemberHit {
        resolution: NameResolution::LibraryType { lib, ty },
        sem: SemType::Lib { lib, ty },
        callable: None,
    }
}

fn library_of(lib: usize) -> MemberHit {
    MemberHit {
        resolution: NameResolution::Library(lib),
        sem: SemType::Namespace(Qualifier::Library(lib)),
        callable: None,
    }
}

fn unexamined(name: &str) -> MemberLookup {
    MemberLookup::LibraryNotLoaded(name.to_owned())
}

#[test]
fn the_libraries_are_searched_in_reference_order() {
    let names = |references: &[ReferencedLibrary]| {
        let libraries = Libraries::new(references);
        libraries
            .searched
            .iter()
            .map(|s| (s.indexed.library.name.as_str(), s.shadowable))
            .collect::<Vec<_>>()
    };
    use ReferencedLibrary::{OleAutomation, Unknown};
    let always = [("VBA", false), ("VBRUN", false), ("VB", false)];
    assert_eq!(names(&[]), always);
    assert_eq!(names(&[Unknown]), always);
    assert_eq!(names(&[OleAutomation, Unknown]), [&always[..], &[("stdole", false)]].concat());
    assert_eq!(names(&[Unknown, OleAutomation]), [&always[..], &[("stdole", true)]].concat());
}

#[test]
fn a_type_library_is_known_by_its_identifier_and_major_version() {
    let id = "00020430-0000-0000-C000-000000000046";
    let of = ReferencedLibrary::from_type_library;
    assert_eq!(of(id, 2), ReferencedLibrary::OleAutomation);
    assert_eq!(of(&id.to_lowercase(), 2), ReferencedLibrary::OleAutomation);
    assert_eq!(of(id, 1), ReferencedLibrary::Unknown);
    assert_eq!(of("00000000-0000-0000-C000-000000000046", 2), ReferencedLibrary::Unknown);
}

#[test]
fn unqualified_constants_and_their_qualifiers_are_found() {
    let l = Libraries::new(&[]);
    let crlf = constant_of(&l, VBA, "Constants", "vbCrLf", VbaType::String);
    assert_eq!(l.global("vbCrLf"), Some(crlf));
    let none = constant_of(&l, VBA, "Constants", "vbNullString", VbaType::String);
    assert_eq!(l.global("vbnullstring"), Some(none));
    let red = constant_of(&l, VBRUN, "ColorConstants", "vbRed", VbaType::Long);
    assert_eq!(l.global("VBRED"), Some(red));
    let table = constant_of(&l, VBRUN, "RecordsetTypeConstants", "vbRSTypeTable", VbaType::Integer);
    assert_eq!(l.global("vbrstypetable"), Some(table));
    // Both VBA and VBRUN declare it; VBA comes first.
    let normal = constant_of(&l, VBA, "VbFileAttribute", "vbNormal", VbaType::Long);
    assert_eq!(l.global("vbnormal"), Some(normal));
    assert_eq!(l.global("colorconstants"), Some(enumeration_of(&l, VBRUN, "ColorConstants")));
    assert_eq!(l.global("constants"), Some(module_of(&l, VBA, "Constants")));
    assert_eq!(l.global("vba"), Some(library_of(VBA)));
    assert_eq!(l.global("vbrun"), Some(library_of(VBRUN)));
    assert_eq!(l.global("vb"), Some(library_of(VB)));
}

#[test]
fn what_is_not_a_constant_is_not_found() {
    let l = Libraries::new(&[ReferencedLibrary::OleAutomation]);
    for name in ["len", "msgbox", "app", "screen", "err", "strings", "collection", "form", "nothing_here"] {
        assert_eq!(l.global(name), None, "{name}");
    }
}

#[test]
fn a_referenced_library_is_searched_only_when_referenced_and_not_shadowable() {
    use ReferencedLibrary::{OleAutomation, Unknown};
    for references in [&[][..], &[Unknown]] {
        let l = Libraries::new(references);
        for name in ["gray", "ole_tristate", "stdole"] {
            assert_eq!(l.global(name), None, "{name}");
        }
    }
    let l = Libraries::new(&[OleAutomation, Unknown]);
    let gray = constant_of(&l, FIRST_REFERENCE, "OLE_TRISTATE", "Gray", VbaType::Long);
    assert_eq!(l.global("gray"), Some(gray));
    let tristate = enumeration_of(&l, FIRST_REFERENCE, "OLE_TRISTATE");
    assert_eq!(l.global("ole_tristate"), Some(tristate));
    let l = Libraries::new(&[Unknown, OleAutomation]);
    assert_eq!(l.global("gray"), None);
    assert_eq!(l.global("ole_tristate"), None);
    // The library's own name still qualifies, and what it qualifies is its own.
    assert_eq!(l.global("stdole"), Some(library_of(FIRST_REFERENCE)));
    let gray = constant_of(&l, FIRST_REFERENCE, "OLE_TRISTATE", "Gray", VbaType::Long);
    assert_eq!(l.library_member(FIRST_REFERENCE, "gray"), MemberLookup::Found(gray));
    // The libraries every project has come ahead of any reference.
    let red = constant_of(&l, VBRUN, "ColorConstants", "vbRed", VbaType::Long);
    assert_eq!(l.global("vbred"), Some(red));
}

#[test]
fn members_of_a_library_qualifier() {
    let l = Libraries::new(&[]);
    let found = MemberLookup::Found;
    let crlf = constant_of(&l, VBA, "Constants", "vbCrLf", VbaType::String);
    assert_eq!(l.library_member(VBA, "vbCrLf"), found(crlf));
    assert_eq!(l.library_member(VBA, "constants"), found(module_of(&l, VBA, "Constants")));
    assert_eq!(
        l.library_member(VBRUN, "colorconstants"),
        found(enumeration_of(&l, VBRUN, "ColorConstants"))
    );
    assert_eq!(l.library_member(VBA, "len"), unexamined("VBA"));
    assert_eq!(l.library_member(VBA, "strings"), unexamined("VBA"));
    assert_eq!(l.library_member(VBA, "vbred"), unexamined("VBA"));
    assert_eq!(l.library_member(VB, "app"), unexamined("VB"));
}

#[test]
fn members_of_an_enumeration_and_of_a_module() {
    let l = Libraries::new(&[]);
    let colours = type_index(&l, VBRUN, "ColorConstants");
    let red = constant_of(&l, VBRUN, "ColorConstants", "vbRed", VbaType::Long);
    assert_eq!(l.enum_member(VBRUN, colours, "vbred"), MemberLookup::Found(red));
    assert_eq!(l.enum_member(VBRUN, colours, "vbPink"), MemberLookup::NoSuchMember);
    let constants = type_index(&l, VBA, "Constants");
    let tab = constant_of(&l, VBA, "Constants", "vbTab", VbaType::String);
    assert_eq!(l.module_member(VBA, constants, "vbtab"), MemberLookup::Found(tab));
    assert_eq!(l.module_member(VBA, constants, "vbPink"), unexamined("VBA"));
}

#[test]
fn the_values_of_library_constants() {
    let l = Libraries::new(&[]);
    let value = |name: &str| match l.global(name).unwrap().resolution {
        NameResolution::LibraryMember { lib, ty, member } => l.constant(lib, ty, member).unwrap(),
        other => panic!("{other:?}"),
    };
    let literal = |vba_type, literal| KnownConstant { vba_type, value: ConstantValue::Literal(literal) };
    assert_eq!(value("vbred"), literal(VbaType::Long, AstLit::Long(255)));
    assert_eq!(value("vbcrlf"), literal(VbaType::String, AstLit::Str("\r\n".into())));
    assert_eq!(value("vbrstypesnapshot"), literal(VbaType::Integer, AstLit::Int(2)));
    assert_eq!(
        value("vbnullstring"),
        KnownConstant { vba_type: VbaType::String, value: ConstantValue::NoString }
    );
}
