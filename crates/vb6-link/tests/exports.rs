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
    // Each export names its symbol exactly as it is defined.
    let image = dll(
        " -export:b /EXPORT:_c -export:A -export:b\0",
        &["b", "_c", "A"],
    )
    .unwrap();
    let mut text = vec![0xC3; 4];
    text.resize(0x10, 0xCC);
    let base = 0x1010u32;
    // Ordinal order is that of the symbol names: A, _c, b. The underscore of `_c` is
    // not part of its exported name, so the name table is A, b, c.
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
    edata.extend(words(&[base + 0x4C, base + 0x50, base + 0x4E]));
    edata.extend(shorts(&[0, 2, 1]));
    edata.extend(b"p.dll\0A\0c\0b\0");
    assert_eq!(edata.len(), 0x52);
    text.extend(edata);
    let mut expected = text_only(vec![(0x0004_20FF, 1), (0, 1)], text);
    expected.dll = true;
    expected.image_base = 0x1100_0000;
    expected.sizes = [0x1000, 0x1000, 0];
    expected.base_of_data = 0x2000;
    expected.image_size = 0x3000;
    expected.directories = vec![(0, 0x1010, 0x52), (5, 0x2000, 8)];
    expected.sections.push(Sec {
        name: ".reloc",
        size: 8,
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
fn an_export_is_not_matched_to_a_decorated_symbol() {
    for (export, symbol) in [("f", "_f@4"), ("f", "_f"), ("_f", "_f@4")] {
        let missing = vb6_link::Unresolved {
            symbol: export.into(),
            object: "export table".into(),
        };
        assert_eq!(
            dll(&format!("-export:{export}"), &[symbol]),
            Err(LinkError::Unresolved(vec![missing])),
            "{export} with {symbol}"
        );
    }
}

#[test]
fn a_stdcall_symbol_named_in_full() {
    let image = dll("-export:_f@4", &["_f@4"]).unwrap();
    let mut text = vec![0xC3; 4];
    text.resize(0x10, 0xCC);
    let base = 0x1010u32;
    // The directory, one entry in each table, then the DLL name and the whole symbol name.
    let mut edata = words(&[
        0,
        TIME,
        0,
        base + 0x32,
        1,
        1,
        1,
        base + 0x28,
        base + 0x2C,
        base + 0x30,
    ]);
    edata.extend(words(&[0x1001, base + 0x38]));
    edata.extend(shorts(&[0]));
    edata.extend(b"p.dll\0_f@4\0");
    assert_eq!(edata.len(), 0x3D);
    text.extend(edata);
    let mut expected = text_only(vec![(0x0004_20FF, 1), (0, 1)], text);
    expected.dll = true;
    expected.image_base = 0x1100_0000;
    expected.sizes = [0x1000, 0x1000, 0];
    expected.base_of_data = 0x2000;
    expected.image_size = 0x3000;
    expected.directories = vec![(0, 0x1010, 0x3D), (5, 0x2000, 8)];
    expected.sections.push(Sec {
        name: ".reloc",
        size: 8,
        rva: 0x2000,
        raw: 0x1000,
        pointer: 0x2000,
        flags: RELOC_OUT,
        data: words(&[0, 8]),
    });
    assert_image(&image, &expected);
}

#[test]
fn the_output_name_without_an_extension() {
    let named = |name: &str| {
        let mut a = Obj::new();
        let text = a.section(".text", TEXT, &[0xC3; 4]);
        a.external("_main", 0, text);
        a.section(".drectve", 0x0A00, b"-export:_main");
        let mut options = dll_options();
        options.output_name = name.into();
        link(&options, &[a.input("a.obj")]).unwrap()
    };
    assert_eq!(named("p"), named("p.dll"));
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
