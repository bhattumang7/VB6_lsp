//! Grouping, merging, ordering, alignment, versions and relocation kinds.

mod common;

use common::*;
use vb6_link::{link, LinkOptions, Subsystem, Version};

#[test]
fn groups_are_ordered_by_name_and_objects_by_position() {
    let mut a = Obj::new();
    let zz = a.section(".text$zz", TEXT, &[0x11]);
    let plain = a.section(".text", TEXT, &[0x22]);
    a.section(".rdata", RDATA, &[0x33]);
    a.external("_main", 0, plain);
    a.external("_z", 0, zz);
    let mut b = Obj::new();
    b.section(".text$aa", TEXT, &[0x44]);
    b.section(".text", TEXT, &[0x55]);
    b.section(".rdata$x", RDATA, &[0x66]);
    let image = link(&options(), &[a.input("a.obj"), b.input("b.obj")]).unwrap();
    // .rdata, .rdata$x (4 aligned), .text twice, .text$aa, .text$zz; data is followed by zero
    // bytes and code by breakpoints.
    let mut code = vec![0x33, 0, 0, 0, 0x66];
    code.resize(0x10, 0);
    for byte in [0x22, 0x55, 0x44] {
        code.push(byte);
        code.resize(code.len() + 15, 0xCC);
    }
    code.push(0x11);
    let mut expected = text_only(vec![(0, 2)], code);
    expected.entry = 0x1010;
    assert_image(&image, &expected);
}

#[test]
fn without_a_merge_read_only_data_has_its_own_section() {
    let mut a = Obj::new();
    let text = a.section(".text", TEXT, &[0xC3]);
    a.section(".rdata", RDATA, &[7]);
    a.section(".rdata", DATA, &[8]);
    a.section(".data", DATA, &[9]);
    a.external("_main", 0, text);
    let image = link(
        &LinkOptions {
            merges: vec![],
            ..options()
        },
        &[a.input("a.obj")],
    )
    .unwrap();
    // Sections of one name with different characteristics stay apart, in order of appearance.
    let section = |name, rva, pointer, flags, byte| Sec {
        name,
        size: 1,
        rva,
        raw: 0x1000,
        pointer,
        flags,
        data: vec![byte],
    };
    assert_image(
        &image,
        &Image {
            sizes: [0x1000, 0x3000, 0],
            base_of_data: 0x2000,
            image_size: 0x5000,
            sections: vec![
                section(".text", 0x1000, 0x1000, TEXT_OUT, 0xC3),
                section(".rdata", 0x2000, 0x2000, 0x4000_0040, 7),
                section(".rdata", 0x3000, 0x3000, DATA_OUT, 8),
                section(".data", 0x4000, 0x4000, DATA_OUT, 9),
            ],
            ..Image::default()
        },
    );
}

#[test]
fn sections_are_ordered_by_what_they_hold() {
    let mut a = Obj::new();
    a.section("late", DATA | 0x0200_0000, &[1]);
    a.section("init", DATA, &[2]);
    a.uninitialized("zero", BSS, 4);
    let text = a.section(".text", TEXT, &[0xC3]);
    a.section("fixed", DATA | 0x0800_0000, &[3]);
    a.section(".rsrc", RDATA, &[4]);
    a.section(".debug$S", RDATA, &[5]);
    a.section(".drectve", 0x0000_0A00, b"  ");
    a.external("_main", 0, text);
    let image = link(&options(), &[a.input("a.obj")]).unwrap();
    let section = |name, rva, pointer, flags, byte| Sec {
        name,
        size: 1,
        rva,
        raw: 0x1000,
        pointer,
        flags,
        data: vec![byte],
    };
    assert_image(
        &image,
        &Image {
            sizes: [0x1000, 0x4000, 0x1000],
            entry: 0x2000,
            base_of_data: 0x1000,
            image_size: 0x7000,
            directories: vec![(2, 0x6000, 1)],
            sections: vec![
                section("fixed", 0x1000, 0x1000, 0xC800_0040, 3),
                section(".text", 0x2000, 0x2000, TEXT_OUT, 0xC3),
                Sec {
                    name: "zero",
                    size: 4,
                    rva: 0x3000,
                    raw: 0,
                    pointer: 0,
                    flags: 0xC000_0080,
                    data: vec![],
                },
                section("init", 0x4000, 0x3000, DATA_OUT, 2),
                section("late", 0x5000, 0x4000, 0xC200_0040, 1),
                section(".rsrc", 0x6000, 0x5000, RSRC_OUT, 4),
            ],
            ..Image::default()
        },
    );
}

#[test]
fn old_windows_keeps_import_tables_and_uninitialised_data_apart() {
    let mut a = Obj::new();
    let text = a.section(".text", TEXT, &[0xC3]);
    a.section(".idata$5", DATA, &[5, 0, 0, 0]);
    a.uninitialized(".bss", BSS, 4);
    a.external("_main", 0, text);
    let version = Version {
        major: 3,
        minor: 50,
    };
    let image = link(
        &LinkOptions {
            subsystem_version: version,
            ..options()
        },
        &[a.input("a.obj")],
    )
    .unwrap();
    assert_image(
        &image,
        &Image {
            sizes: [0x200, 0x200, 0x200],
            base_of_data: 0x2000,
            image_size: 0x4000,
            file_alignment: 0x200,
            headers_size: 0x400,
            subsystem_version: (3, 50),
            directories: vec![(12, 0x3000, 4)],
            sections: vec![
                Sec {
                    name: ".text",
                    size: 1,
                    rva: 0x1000,
                    raw: 0x200,
                    pointer: 0x400,
                    flags: TEXT_OUT,
                    data: vec![0xC3],
                },
                Sec {
                    name: ".bss",
                    size: 4,
                    rva: 0x2000,
                    raw: 0,
                    pointer: 0,
                    flags: 0xC000_0080,
                    data: vec![],
                },
                Sec {
                    name: ".idata",
                    size: 4,
                    rva: 0x3000,
                    raw: 0x200,
                    pointer: 0x600,
                    flags: DATA_OUT,
                    data: vec![5],
                },
            ],
            ..Image::default()
        },
    );
}

/// A program of one instruction linked for a subsystem version.
fn one_instruction(options: &LinkOptions) -> Vec<u8> {
    let mut a = Obj::new();
    let text = a.section(".text", TEXT, &[0xC3]);
    a.external("_main", 0, text);
    link(options, &[a.input("a.obj")]).unwrap()
}

#[test]
fn subsystem_versions() {
    let version = |major, minor| LinkOptions {
        subsystem_version: Version { major, minor },
        ..options()
    };
    let expected = |stated, paged: bool, dll_characteristics| {
        let mut image = text_only(vec![(0, 1)], vec![0xC3]);
        image.subsystem_version = stated;
        image.dll_characteristics = dll_characteristics;
        if !paged {
            image.file_alignment = 0x200;
            image.headers_size = 0x200;
            image.sizes = [0x200, 0, 0];
            image.sections[0].raw = 0x200;
            image.sections[0].pointer = 0x200;
        }
        image
    };
    assert_image(
        &one_instruction(&version(4, 10)),
        &expected((4, 10), true, 0),
    );
    assert_image(
        &one_instruction(&version(4, 11)),
        &expected((4, 11), false, 0),
    );
    assert_image(
        &one_instruction(&version(5, 0)),
        &expected((5, 0), false, 0x8000),
    );
    // Too old to be accepted.
    assert_image(&one_instruction(&version(3, 9)), &expected((4, 0), true, 0));

    let console = one_instruction(&LinkOptions {
        subsystem: Subsystem::Console,
        ..options()
    });
    let mut image = expected((4, 0), true, 0);
    image.subsystem = 3;
    assert_image(&console, &image);
}

#[test]
fn every_relocation_kind() {
    let mut a = Obj::new();
    let text = a.section(".text", TEXT, &[0; 32]);
    let data = a.section(".data", DATA, &[0; 8]);
    a.external("_main", 0, text);
    let inside = a.symbol("inside", 4, data, STATIC);
    let constant = a.external("_constant", 0x1234, -1);
    let base = a.undefined("___ImageBase");
    a.relocation(text, 0, inside, DIR32);
    a.relocation(text, 4, inside, DIR32NB);
    a.relocation(text, 8, inside, SECREL);
    a.relocation(text, 12, inside, SECTION);
    a.relocation(text, 14, inside, 0);
    a.relocation(text, 16, constant, DIR32);
    a.relocation(text, 20, constant, REL32);
    a.relocation(text, 24, base, DIR32);
    a.relocation(text, 28, base, DIR32NB);
    let mut object = a.bytes();
    // An addend of two in the first field; the data follows the two section headers.
    object[100] = 2;
    let image = link(
        &dll_options(),
        &[vb6_link::Input {
            name: "a.obj".into(),
            data: object,
        }],
    )
    .unwrap();
    let mut code = words(&[0x1100_2006, 0x2004, 4]);
    code.extend(shorts(&[2, 0]));
    code.extend(words(&[
        0x1234,
        0x1234u32.wrapping_sub(0x1100_1018),
        0x1100_0000,
        0,
    ]));
    let mut blocks = words(&[0x1000, 12]);
    blocks.extend(shorts(&[0x3000, 0x3018]));
    assert_image(
        &image,
        &Image {
            dll: true,
            sizes: [0x1000, 0x2000, 0],
            base_of_data: 0x2000,
            image_base: 0x1100_0000,
            image_size: 0x4000,
            directories: vec![(5, 0x3000, 12)],
            sections: vec![
                Sec {
                    name: ".text",
                    size: 32,
                    rva: 0x1000,
                    raw: 0x1000,
                    pointer: 0x1000,
                    flags: TEXT_OUT,
                    data: code,
                },
                Sec {
                    name: ".data",
                    size: 8,
                    rva: 0x2000,
                    raw: 0x1000,
                    pointer: 0x2000,
                    flags: DATA_OUT,
                    data: vec![],
                },
                // The size of the blocks written, not the room reserved for them.
                Sec {
                    name: ".reloc",
                    size: 12,
                    rva: 0x3000,
                    raw: 0x1000,
                    pointer: 0x3000,
                    flags: RELOC_OUT,
                    data: blocks,
                },
            ],
            ..Image::default()
        },
    );
}

#[test]
fn more_relocations_than_a_header_counts() {
    let count = 0x1_0000usize;
    let mut a = Obj::new();
    let text = a.section(".text", TEXT, &vec![0; 4 * count]);
    let main = a.external("_main", 0, text);
    for n in 0..count {
        a.relocation(text, 4 * n as u32, main, DIR32NB);
    }
    let image = link(&options(), &[a.input("a.obj")]).unwrap();
    let mut expected = text_only(vec![(0, 1)], words(&vec![0x1000; count]));
    expected.sizes = [0x4_0000, 0, 0];
    expected.image_size = 0x4_1000;
    expected.sections[0].raw = 0x4_0000;
    assert_image(&image, &expected);
}

#[test]
fn a_reference_through_an_import_name_of_a_local_symbol_gets_a_slot() {
    let mut a = Obj::new();
    let text = a.section(".text", TEXT, &[0xFF, 0x15, 0, 0, 0, 0, 0xC3]);
    a.external("_main", 0, text);
    a.external("_f", 6, text);
    let slot = a.undefined("__imp__f");
    a.relocation(text, 2, slot, DIR32);
    let image = link(&options(), &[a.input("a.obj")]).unwrap();
    // The slot is read only data, which goes before the code.
    let mut code = words(&[0x40_1016]);
    code.resize(0x10, 0);
    code.extend([0xFF, 0x15, 0x00, 0x10, 0x40, 0x00, 0xC3]);
    let mut expected = text_only(vec![(0, 1)], code);
    expected.entry = 0x1010;
    assert_image(&image, &expected);
}

#[test]
fn exception_and_small_data_join_data_of_their_kind() {
    let mut a = Obj::new();
    let text = a.section(".text", TEXT, &[0xC3]);
    a.section(".data", DATA, &[2]);
    a.section(".sdata", DATA, &[3]);
    a.section(".xdata", RDATA, &[4]);
    a.external("_main", 0, text);
    let image = link(&options(), &[a.input("a.obj")]).unwrap();
    // `.xdata` sorts after `.text`; code is followed by breakpoints.
    let code = vec![0xC3, 0xCC, 0xCC, 0xCC, 4];
    let mut expected = text_only(vec![(0, 1)], code);
    expected.sizes = [0x1000, 0x1000, 0];
    expected.base_of_data = 0x2000;
    expected.image_size = 0x3000;
    let data = vec![2, 0, 0, 0, 3];
    expected.sections.push(Sec {
        name: ".data",
        size: 5,
        rva: 0x2000,
        raw: 0x1000,
        pointer: 0x2000,
        flags: DATA_OUT,
        data,
    });
    assert_image(&image, &expected);
}

#[test]
#[should_panic(expected = "follow chained section merges")]
fn chained_merges() {
    let merges = vec![
        (".rdata".into(), ".text".into()),
        (".text".into(), ".data".into()),
    ];
    let _ = one_instruction(&LinkOptions {
        merges,
        ..options()
    });
}

#[test]
fn the_reserved_room_of_relocations_does_not_count() {
    // Enough references for the room reserved to pass a file page; the blocks do not.
    let count = 0x500usize;
    let mut a = Obj::new();
    let text = a.section(".text", TEXT, &vec![0; 4 * count]);
    let main = a.external("_main", 0, text);
    a.relocation(text, 0, main, DIR32);
    for n in 1..count {
        a.relocation(text, 4 * n as u32, main, DIR32NB);
    }
    let mut options = dll_options();
    options.subsystem_version = Version { major: 5, minor: 0 };
    let image = link(&options, &[a.input("a.obj")]).unwrap();
    let mut code = words(&vec![0x1000; count]);
    code[..4].copy_from_slice(&0x1100_1000u32.to_le_bytes());
    let mut blocks = words(&[0x1000, 12]);
    blocks.extend(shorts(&[0x3000, 0]));
    assert_image(
        &image,
        &Image {
            dll: true,
            sizes: [0x1400, 0x200, 0],
            base_of_data: 0x3000,
            image_base: 0x1100_0000,
            image_size: 0x4000,
            file_alignment: 0x200,
            headers_size: 0x200,
            subsystem_version: (5, 0),
            directories: vec![(5, 0x3000, 12)],
            sections: vec![
                Sec {
                    name: ".text",
                    size: 0x1400,
                    rva: 0x1000,
                    raw: 0x1400,
                    pointer: 0x200,
                    flags: TEXT_OUT,
                    data: code,
                },
                Sec {
                    name: ".reloc",
                    size: 12,
                    rva: 0x3000,
                    raw: 0x200,
                    pointer: 0x1600,
                    flags: RELOC_OUT,
                    data: blocks,
                },
            ],
            ..Image::default()
        },
    );
}
