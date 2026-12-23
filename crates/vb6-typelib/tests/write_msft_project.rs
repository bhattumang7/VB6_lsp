//! A project's library written and read back, also through the reader of referenced libraries.

#[allow(dead_code)]
#[path = "write_support/mod.rs"]
mod project;
#[path = "write_msft_support/mod.rs"]
mod support;

use project::*;
use support::{listing, WINDOWS_1252};
use vb6_engine::session::{
    LibraryMember, LibraryMemberKind, LibraryParam, LibraryType, LibraryTypeKind,
};
use vb6_typelib::imports::SearchImports;
use vb6_typelib::write::*;

fn sample() -> Vec<u8> {
    let mut c = class("Thing");
    c.variables.push(variable("Count", TypeDesc::Simple(3)));
    c.events = Some(EventSet {
        id: guid(0x300 << 96),
        events: vec![member(
            "Changed",
            1,
            InvokeKind::Method,
            vec![("value", param_in(TypeDesc::Simple(3)))],
        )],
    });
    c.types
        .push(record_type("Spot", vec![("x", TypeDesc::Simple(3))]));
    c.types.push(enum_type("Colour", &[("Red", 1)]));
    let mut next = 0;
    let calls = build_library(&project(vec![c]), &mut || {
        next += 1;
        guid((0x900 + next) << 96)
    });
    write_msft(&calls.unwrap().unwrap(), WINDOWS_1252).unwrap()
}

fn id(n: u32) -> String {
    format!("{{{n:08X}-0000-0000-0000-000000000000}}")
}

#[test]
fn a_built_library_reads_back_whole() {
    let dispatch = "<stdole2.tlb 2.0 {00020430-0000-0000-C000-000000000046} {00020400-0000-0000-C000-000000000046} 03010000>";
    let tool = "{50867B00-BB69-11D0-A8FF-00A0C9110059}";
    assert_eq!(
        listing(&sample()),
        [
            format!("library Lib guid={{00000000-0000-0000-0000-000000000011}} ver=2.1 lcid=0x409/0x0 sys=0x41 flags=0 doc=- ctx=0 file=- [{tool}=3:9782]"),
            "type 0 Dispatch _Thing guid={00000000-0000-0000-0000-000000000200} ver=1.0 flags=11d0 doc=- ctx=0 size=4 vft=36 align=4".into(),
            format!("  base {dispatch} inherits 7+2"),
            "  func 0x40030000 Count kind=1 invoke=2 cc=4 flags=0 slot=28 (Count:*3/a) opt=0 -> 25 doc=- ctx=0".into(),
            "  func 0x40030000 Count kind=1 invoke=4 cc=4 flags=0 slot=32 (-:3/1) opt=0 -> 25 doc=- ctx=0".into(),
            "type 1 CoClass Thing guid={00000000-0000-0000-0000-000000000100} ver=1.0 flags=2 doc=- ctx=0 size=4 vft=0 align=4".into(),
            "  implements <_Thing> 1".into(),
            "  implements <__Thing> 3".into(),
            format!("type 2 Dispatch __Thing guid={} ver=1.0 flags=1090 doc=- ctx=0 size=4 vft=4 align=4", id(0x300)),
            "  dispatch base".into(),
            "  func 0x1 Changed kind=4 invoke=1 cc=4 flags=0 slot=0 (value:3/1) opt=0 -> 24 doc=- ctx=0".into(),
            // Enums come before records; their GUIDs were taken in declaration order.
            format!("type 3 Enum Colour guid={} ver=1.0 flags=0 doc=- ctx=0 size=4 vft=0 align=4", id(0x902)),
            "  var 0x40000000 Red 22 kind=2 flags=0 3:1 doc=\"Red\"".into(),
            format!("type 4 Record Spot guid={} ver=1.0 flags=0 doc=- ctx=0 size=4 vft=0 align=4", id(0x901)),
            "  var 0x40000000 x 3 kind=0 flags=0 at 0 doc=\"x\"".into(),
        ]
    );
}

fn param(name: &str, type_name: &str, by_ref: bool) -> LibraryParam {
    LibraryParam {
        name: name.into(),
        type_name: Some(type_name.into()),
        by_ref,
        optional: false,
        default: None,
        param_array: false,
    }
}

fn procedure(
    name: &str,
    kind: LibraryMemberKind,
    dispid: i32,
    params: Vec<LibraryParam>,
    result: Option<&str>,
) -> LibraryMember {
    LibraryMember {
        name: name.into(),
        kind,
        return_type: result.map(str::to_string),
        is_default: false,
        param_count: Some(params.len()),
        params,
        dispid: Some(dispid),
        member_flags: None,
        value: None,
        text: None,
    }
}

#[test]
fn the_reader_of_referenced_libraries_describes_it() {
    let (library, unresolved) = vb6_typelib::msft::read_library(
        &sample(),
        &SearchImports {
            directories: vec![],
        },
    )
    .unwrap();
    assert_eq!(unresolved, Vec::<String>::new());
    assert_eq!(library.name, "Lib");
    let head: Vec<_> = library
        .types
        .iter()
        .map(|t: &LibraryType| {
            (
                t.name.as_str(),
                t.kind,
                t.default_interface.as_deref(),
                t.interfaces.len(),
                t.extends.clone(),
            )
        })
        .collect();
    let dispatch = vec!["stdole.IDispatch".to_string()];
    assert_eq!(
        head,
        [
            (
                "_Thing",
                LibraryTypeKind::Interface,
                None,
                0,
                dispatch.clone()
            ),
            ("Thing", LibraryTypeKind::Coclass, Some("_Thing"), 0, vec![]),
            ("__Thing", LibraryTypeKind::Interface, None, 0, dispatch),
            ("Colour", LibraryTypeKind::Enum, None, 0, vec![]),
            ("Spot", LibraryTypeKind::Record, None, 0, vec![]),
        ]
    );
    // The `Let` parameter has no name in the file.
    assert_eq!(
        library.types[0].members,
        [
            procedure(
                "Count",
                LibraryMemberKind::PropertyGet,
                0x4003_0000,
                vec![],
                Some("Long")
            ),
            procedure(
                "Count",
                LibraryMemberKind::PropertyLet,
                0x4003_0000,
                vec![param("", "Long", false)],
                None
            ),
        ]
    );
    let mut event = procedure(
        "Changed",
        LibraryMemberKind::Method,
        1,
        vec![param("value", "Long", false)],
        None,
    );
    event.kind = LibraryMemberKind::Event;
    assert_eq!(library.types[1].members, [event]);
}
