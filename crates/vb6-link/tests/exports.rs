//! The export table.

mod common;

use common::*;
use vb6_link::{link, LinkError};

/// A DLL whose directives are `directives`, defining `main` and `symbols` one byte apart.
fn dll(directives: &str, symbols: &[&str]) -> Result<Vec<u8>, LinkError> {
    let mut a = Obj::new();
    let text = a.section(".text", TEXT, &[0xC3; 4]);
    a.external("_main", 0, text);
    for (n, name) in symbols.iter().enumerate() {
        a.external(name, n as u32 + 1, text);
    }
    a.section(".drectve", 0x0A00, directives.as_bytes());
    link(&dll_options(), &[a.input("a.obj")])
}

#[test]
fn ordinals_and_names_are_in_name_order() {
    // `b` is found by its decorated symbol, `A` and `_c` as they are written.
    let image = dll(
        " -export:b /EXPORT:_c -export:A -export:b\0",
        &["_b", "_c", "A"],
    )
    .unwrap();
    let mut text = vec![0xC3; 4];
    text.resize(0x10, 0xCC);
    let base = 0x1010u32;
    // Ordinal order is A, _c, b, which is also the order of the names.
    let mut edata = words(&[
        0,
        TIME,
        0,
        base + 0x46,
        1,
        3,
        3,
        base + 0x28,
        base + 0x34,
        base + 0x40,
    ]);
    edata.extend(words(&[0x1003, 0x1002, 0x1001]));
    edata.extend(words(&[base + 0x4C, base + 0x4E, base + 0x51]));
    edata.extend(shorts(&[0, 1, 2]));
    edata.extend(b"p.dll\0A\0_c\0b\0");
    // Padded to an even size.
    edata.push(0);
    assert_eq!(edata.len(), 0x54);
    text.extend(edata);
    let mut expected = text_only(vec![(0x0004_20FF, 1), (0, 1)], text);
    expected.dll = true;
    expected.image_base = 0x1100_0000;
    expected.sizes = [0x1000, 0x1000, 0];
    expected.base_of_data = 0x2000;
    expected.image_size = 0x3000;
    expected.directories = vec![(0, 0x1010, 0x54), (5, 0x2000, 8)];
    expected.sections.push(Sec {
        name: ".reloc",
        size: 12,
        rva: 0x2000,
        raw: 0x1000,
        pointer: 0x2000,
        flags: RELOC_OUT,
        data: words(&[0, 8]),
    });
    assert_image(&image, &expected);
}

#[test]
fn an_export_that_is_not_defined() {
    let missing = vb6_link::Unresolved {
        symbol: "gone".into(),
        object: "export table".into(),
    };
    assert_eq!(
        dll("-export:gone", &[]),
        Err(LinkError::Unresolved(vec![missing]))
    );
}

#[test]
#[should_panic(expected = "export the stdcall symbol for f")]
fn a_stdcall_symbol() {
    let _ = dll("-export:f", &["_f@4"]);
}

#[test]
#[should_panic(expected = "export with a specification: f,@2")]
fn an_ordinal() {
    let _ = dll("-export:f,@2", &["_f"]);
}

#[test]
#[should_panic(expected = "object file directive -defaultlib:x")]
fn another_directive() {
    let _ = dll("-defaultlib:x", &[]);
}

#[test]
#[should_panic(expected = "write the import library")]
fn the_import_library() {
    let _ = vb6_link::import_library(&dll_options(), &[]);
}
