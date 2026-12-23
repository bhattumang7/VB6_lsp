//! Every way a link fails.

mod common;

use common::*;
use vb6_link::{link, Input, LinkError, LinkOptions, Unresolved, Version};

fn main_object() -> Obj {
    let mut a = Obj::new();
    let text = a.section(".text", TEXT, &[0; 8]);
    a.external("_main", 0, text);
    a
}

#[test]
fn every_unresolved_reference_is_reported_with_its_object() {
    let mut a = main_object();
    a.undefined("_x");
    a.undefined("__imp__y");
    let mut b = Obj::new();
    b.undefined("_x");
    let error = link(&options(), &[a.input("a.obj"), b.input("b.obj")]).unwrap_err();
    let one = |symbol: &str, object: &str| Unresolved {
        symbol: symbol.into(),
        object: object.into(),
    };
    assert_eq!(
        error,
        LinkError::Unresolved(vec![
            one("_x", "a.obj"),
            one("__imp__y", "a.obj"),
            one("_x", "b.obj")
        ])
    );
    assert_eq!(
        error.to_string(),
        "a.obj: unresolved external symbol _x\n\
         a.obj: unresolved external symbol __imp__y\n\
         b.obj: unresolved external symbol _x"
    );
}

#[test]
fn a_symbol_defined_twice() {
    for (section, value) in [(1, 0), (-1, 5)] {
        let mut a = main_object();
        a.external("_twice", value, section);
        let mut b = Obj::new();
        b.external("_twice", 7, -1);
        let error = link(&options(), &[a.input("a.obj"), b.input("b.obj")]).unwrap_err();
        assert_eq!(
            error,
            LinkError::DuplicateSymbol {
                symbol: "_twice".into(),
                first: "a.obj".into(),
                second: "b.obj".into()
            }
        );
        assert_eq!(error.to_string(), "b.obj: _twice already defined in a.obj");
    }
}

#[test]
fn a_missing_start_symbol() {
    let options = LinkOptions {
        entry: "start".into(),
        ..options()
    };
    let error = link(&options, &[main_object().input("a.obj")]).unwrap_err();
    assert_eq!(error, LinkError::MissingEntry("start".into()));
    assert_eq!(error.to_string(), "entry point start is not defined");
}

#[test]
fn unsupported_relocations() {
    for kind in [1, 2, 9, 0xC, 0xD] {
        let mut a = main_object();
        a.relocation(1, 0, 0, kind);
        let error = link(&options(), &[a.input("a.obj")]).unwrap_err();
        assert_eq!(
            error,
            LinkError::UnsupportedRelocation {
                object: "a.obj".into(),
                kind
            }
        );
        assert_eq!(
            error.to_string(),
            format!("a.obj: unsupported relocation type {kind:#x}")
        );
    }
}

#[test]
fn an_image_past_the_address_space() {
    let error = LinkError::OutputTooLarge;
    let base = LinkOptions {
        base_address: 0xFFFF_0001,
        ..options()
    };
    assert_eq!(
        link(&base, &[main_object().input("a.obj")]),
        Err(error.clone())
    );
    let mut a = main_object();
    a.uninitialized(".bss", BSS, 0xFFFF_0000);
    assert_eq!(link(&options(), &[a.input("a.obj")]), Err(error.clone()));
    assert_eq!(error.to_string(), "the image is too large");
}

fn malformed(data: Vec<u8>) -> &'static str {
    match link(
        &options(),
        &[Input {
            name: "a.obj".into(),
            data,
        }],
    ) {
        Err(LinkError::Malformed { object, reason }) => {
            assert_eq!(object, "a.obj");
            reason
        }
        other => panic!("{other:?}"),
    }
}

/// The object of [`main_object`] with `bytes` written at `at`. Its section header is at 20, its
/// data at 60 and its symbol at 68.
fn patched(at: usize, bytes: &[u8]) -> Vec<u8> {
    let mut data = main_object().bytes();
    data[at..at + bytes.len()].copy_from_slice(bytes);
    data
}

#[test]
fn a_damaged_object_is_named() {
    let error = LinkError::Malformed {
        object: "a.obj".into(),
        reason: "truncated",
    };
    assert_eq!(error.to_string(), "a.obj: invalid file: truncated");
}

#[test]
fn damaged_objects() {
    assert_eq!(malformed(vec![0x4C]), "truncated");
    assert_eq!(malformed(patched(0, &[0x64, 0x86])), "not an i386 object");
    assert_eq!(malformed(patched(2, &[9, 0])), "truncated");
    assert_eq!(malformed(patched(12, &[9, 0, 0, 0])), "truncated");
    assert_eq!(malformed(patched(20, b"/x\0")), "bad section name");
    assert_eq!(malformed(patched(20, b"/999\0")), "bad name offset");
    assert_eq!(malformed(patched(36, &[0xFF, 0, 0, 0])), "truncated");
    assert_eq!(malformed(patched(40, &[0; 4])), "section without data");
    assert_eq!(malformed(patched(52, &[0xFF, 0])), "truncated");
    assert_eq!(malformed(patched(80, &[2, 0])), "bad section number");
    assert_eq!(malformed(patched(85, &[1])), "truncated symbol table");
    assert_eq!(
        malformed(patched(68, &[0, 0, 0, 0, 0xFF, 0, 0, 0])),
        "bad name offset"
    );

    let mut a = main_object();
    a.relocation(1, 0, 7, DIR32);
    assert_eq!(malformed(a.bytes()), "relocation against a missing symbol");
    let mut a = main_object();
    a.relocation(1, 6, 0, DIR32);
    assert_eq!(malformed(a.bytes()), "relocation outside its section");
    let mut a = main_object();
    let nowhere = a.symbol("nowhere", 0, 0, STATIC);
    a.relocation(1, 0, nowhere, DIR32);
    assert_eq!(
        malformed(a.bytes()),
        "relocation against a symbol without a place"
    );
    let mut a = main_object();
    let bss = a.uninitialized(".bss", BSS, 4);
    a.relocation(bss, 0, 0, DIR32);
    assert_eq!(malformed(a.bytes()), "relocations in uninitialised data");
    let mut a = main_object();
    a.section(".text", TEXT | LNK_COMDAT, &[0]);
    assert_eq!(malformed(a.bytes()), "COMDAT section without a selection");
    let mut a = main_object();
    a.comdat(".text", &[0], 7, "_f");
    assert_eq!(malformed(a.bytes()), "bad COMDAT selection");
    let mut a = main_object();
    a.associative(".data", &[0], 9);
    assert_eq!(malformed(a.bytes()), "bad associated section");
    let mut a = main_object();
    let (unused, _) = a.comdat(".text", &[0], 2, "_f");
    let dropped = a.symbol("inside", 0, unused, STATIC);
    a.relocation(1, 0, dropped, DIR32);
    let mut b = Obj::new();
    b.comdat(".text", &[0], 2, "_f");
    let error = link(&options(), &[b.input("b.obj"), a.input("a.obj")]).unwrap_err();
    assert_eq!(
        error,
        LinkError::Malformed {
            object: "a.obj".into(),
            reason: "relocation against a discarded section"
        }
    );
}

#[test]
#[should_panic(expected = "CodeView")]
fn debug_information() {
    let _ = link(
        &LinkOptions {
            debug_info: true,
            ..options()
        },
        &[main_object().input("a.obj")],
    );
}

#[test]
#[should_panic(expected = "allocate common symbols")]
fn common_symbols() {
    let mut a = main_object();
    a.external("_shared", 4, 0);
    let _ = link(&options(), &[a.input("a.obj")]);
}

#[test]
#[should_panic(expected = "a weak external that has a section or a size")]
fn weak_externals_with_a_size() {
    let mut a = main_object();
    a.symbol("_weak", 4, 0, 105);
    let _ = link(&options(), &[a.input("a.obj")]);
}

#[test]
#[should_panic(expected = "a weak external that is left without a definition")]
fn weak_externals_left_without_a_definition() {
    let mut a = main_object();
    let default = a.undefined("_nowhere");
    a.weak("_weak", default, 1);
    let _ = link(&options(), &[a.input("a.obj")]);
}

#[test]
#[should_panic(expected = "short import object")]
fn short_import_objects() {
    let _ = link(
        &options(),
        &[Input {
            name: "a.obj".into(),
            data: vec![0, 0, 0xFF, 0xFF],
        }],
    );
}

#[test]
#[should_panic(expected = "thread local storage")]
fn thread_local_storage() {
    let mut a = main_object();
    a.section(".tls", DATA, &[0; 4]);
    let options = LinkOptions {
        subsystem_version: Version { major: 4, minor: 0 },
        ..options()
    };
    let _ = link(&options, &[a.input("a.obj")]);
}

#[test]
#[should_panic(expected = "symbol of a section that is not written")]
fn a_start_symbol_in_an_empty_section() {
    let mut a = Obj::new();
    let text = a.section(".text", TEXT, &[]);
    a.external("_main", 0, text);
    let _ = link(&options(), &[a.input("a.obj")]);
}
