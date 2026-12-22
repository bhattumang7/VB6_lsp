//! Whole images of programs made from the compiler's object writer and from small objects.

mod common;

use common::*;
use vb6_link::{link, Input, LinkOptions};
use vb6_object::{Anchor, ObjectBuilder, ResourceId, SectionFlags, SectionId};

/// One import, one resource, eight bytes of code, eight of uninitialised data.
fn compiled(export: bool) -> Vec<u8> {
    let mut builder = ObjectBuilder::new(b"MSVBVM60");
    let code = builder.add_section(SectionFlags(0));
    builder.set_data(code, &[0, 0, 0, 0, 0, 0, 0, 0]).unwrap();
    let here = |offset| Anchor {
        section: code,
        offset,
    };
    builder.set_entry(here(0));
    assert_eq!(builder.reserve_uninitialized(8), 0);
    builder.add_import_fixup(here(0), None, b"Fn", 0).unwrap();
    builder
        .add_fixup(
            here(4),
            Anchor {
                section: SectionId::UNINITIALIZED,
                offset: 4,
            },
            0,
        )
        .unwrap();
    let resource = builder
        .add_resource(
            SectionFlags(0),
            ResourceId::Number(10),
            ResourceId::Number(1),
            ResourceId::Number(1033),
        )
        .unwrap();
    builder.set_data(resource, &[1, 2, 3, 4, 5]).unwrap();
    if export {
        builder.export(b"DllGetClassObject", here(0)).unwrap();
    }
    builder.write(b"p.obj", TIME).unwrap()
}

/// The content of a section of an object.
fn section_of(object: &[u8], name: &[u8]) -> Vec<u8> {
    let count = usize::from(u16::from_le_bytes([object[2], object[3]]));
    let header = object[20..]
        .chunks(40)
        .take(count)
        .find(|h| &h[..8] == name)
        .expect("the section is there");
    let word = |at: usize| u32::from_le_bytes(header[at..at + 4].try_into().unwrap()) as usize;
    object[word(20)..word(20) + word(16)].to_vec()
}

/// `.rsrc` of [`compiled`]: the directory, then the data on a sixteen byte boundary.
fn resources(object: &[u8]) -> Vec<u8> {
    let mut bytes = section_of(object, b".rsrc$01");
    assert_eq!(bytes.len(), 88);
    bytes[72..76].copy_from_slice(&0x3060u32.to_le_bytes());
    bytes.resize(96, 0);
    bytes.extend([1, 2, 3, 4, 5]);
    bytes
}

/// `.text` of [`compiled`] up to the end of the import names.
fn code(base: u32) -> Vec<u8> {
    // The address table: the offset of the hint and name.
    let mut text = words(&[0x1072, 0]);
    text.resize(0x10, 0);
    // The thunk, then the program's code.
    text.extend([0xFF, 0x25]);
    text.extend(words(&[base + 0x1000]));
    text.extend([0, 0]);
    text.extend(words(&[base + 0x1010, base + 0x2004]));
    text.extend([0xE9; 4]);
    text.resize(0x24, 0);
    text.resize(0x30, 0xCC);
    text.extend([0x9E; 4]);
    // Descriptor, terminator, lookup table, names.
    text.extend(words(&[0x105C, 0, 0, 0x1064, 0x1000]));
    text.extend([0; 20]);
    text.extend(words(&[0x1072, 0]));
    text.extend(b"MSVBVM60.DLL\0\0\0\0Fn\0\0");
    assert_eq!(text.len(), 0x78);
    text
}

#[test]
fn compiled_exe() {
    let object = compiled(false);
    let image = link(
        &LinkOptions {
            entry: "__vbaS".into(),
            ..options()
        },
        &[Input {
            name: "p.obj".into(),
            data: object.clone(),
        }],
    )
    .unwrap();
    assert_image(
        &image,
        &Image {
            tools: vec![(0x000D_2636, 1)],
            sizes: [0x1000, 0x2000, 0],
            entry: 0x1018,
            base_of_data: 0x2000,
            image_size: 0x4000,
            directories: vec![(1, 0x1034, 40), (2, 0x3000, 0x65), (12, 0x1000, 8)],
            sections: vec![
                Sec {
                    name: ".text",
                    size: 0x78,
                    rva: 0x1000,
                    raw: 0x1000,
                    pointer: 0x1000,
                    flags: TEXT_OUT,
                    data: code(0x40_0000),
                },
                Sec {
                    name: ".data",
                    size: 8,
                    rva: 0x2000,
                    raw: 0,
                    pointer: 0,
                    flags: DATA_OUT,
                    data: vec![],
                },
                Sec {
                    name: ".rsrc",
                    size: 0x65,
                    rva: 0x3000,
                    raw: 0x1000,
                    pointer: 0x2000,
                    flags: RSRC_OUT,
                    data: resources(&object),
                },
            ],
            ..Image::default()
        },
    );
}

#[test]
fn compiled_dll_with_an_export() {
    let object = compiled(true);
    let image = link(
        &LinkOptions {
            entry: "__vbaS".into(),
            ..dll_options()
        },
        &[Input {
            name: "p.obj".into(),
            data: object.clone(),
        }],
    )
    .unwrap();

    let mut text = code(0x1100_0000);
    text.resize(0x80, 0);
    // The export directory, then its tables and strings.
    text.extend(words(&[
        0, TIME, 0, 0x10B2, 1, 1, 1, 0x10A8, 0x10AC, 0x10B0,
    ]));
    text.extend(words(&[0x1018, 0x10B8]));
    text.extend(shorts(&[0]));
    text.extend(b"p.dll\0DllGetClassObject\0");
    assert_eq!(text.len(), 0xCA);

    let mut blocks = words(&[0x1000, 16]);
    blocks.extend(shorts(&[0x3012, 0x3018, 0x301C, 0]));

    assert_image(
        &image,
        &Image {
            dll: true,
            tools: vec![(0x0004_20FF, 1), (0x000D_2636, 1)],
            sizes: [0x1000, 0x3000, 0],
            entry: 0x1018,
            base_of_data: 0x2000,
            image_base: 0x1100_0000,
            image_size: 0x5000,
            directories: vec![
                (0, 0x1080, 0x4A),
                (1, 0x1034, 40),
                (2, 0x3000, 0x65),
                (5, 0x4000, 16),
                (12, 0x1000, 8),
            ],
            sections: vec![
                Sec {
                    name: ".text",
                    size: 0xCA,
                    rva: 0x1000,
                    raw: 0x1000,
                    pointer: 0x1000,
                    flags: TEXT_OUT,
                    data: text,
                },
                Sec {
                    name: ".data",
                    size: 8,
                    rva: 0x2000,
                    raw: 0,
                    pointer: 0,
                    flags: DATA_OUT,
                    data: vec![],
                },
                Sec {
                    name: ".rsrc",
                    size: 0x65,
                    rva: 0x3000,
                    raw: 0x1000,
                    pointer: 0x2000,
                    flags: RSRC_OUT,
                    data: resources(&object),
                },
                // Room for three references on up to three pages.
                Sec {
                    name: ".reloc",
                    size: 36,
                    rva: 0x4000,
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

/// Calls, absolute references to initialised and uninitialised data, two objects.
fn two_objects() -> [Input; 2] {
    let mut a = Obj::made_by(0x000D_2636);
    let text = a.section(
        ".text",
        TEXT,
        &[0xE8, 0, 0, 0, 0, 0xA1, 0, 0, 0, 0, 0xC3, 0, 0, 0, 0],
    );
    let data = a.section(".data", DATA, &[1, 2, 3, 4]);
    let bss = a.uninitialized(".bss", BSS, 8);
    a.external("_main", 0, text);
    let f = a.external("_f", 10, text);
    let value = a.external("_value", 0, data);
    let buffer = a.external("_buffer", 4, bss);
    a.relocation(text, 1, f, REL32);
    a.relocation(text, 6, value, DIR32);
    a.relocation(text, 11, buffer, DIR32);
    let mut b = Obj::new();
    b.section(".text", TEXT, &[0xC3, 0x90]);
    [a.input("a.obj"), b.input("b.obj")]
}

fn two_objects_text(base: u32) -> Vec<u8> {
    let mut code = vec![0xE8, 5, 0, 0, 0, 0xA1];
    code.extend(words(&[base + 0x2000]));
    code.push(0xC3);
    code.extend(words(&[base + 0x2008]));
    // The gap to the next object's code is filled with breakpoints.
    code.push(0xCC);
    code.extend([0xC3, 0x90]);
    code
}

#[test]
fn exe_without_base_relocations() {
    let image = link(&options(), &two_objects()).unwrap();
    assert_image(
        &image,
        &Image {
            // The object seen last is listed first; one has no tool mark.
            tools: vec![(0, 1), (0x000D_2636, 1)],
            sizes: [0x1000, 0x1000, 0],
            base_of_data: 0x2000,
            image_size: 0x3000,
            sections: vec![
                Sec {
                    name: ".text",
                    size: 0x12,
                    rva: 0x1000,
                    raw: 0x1000,
                    pointer: 0x1000,
                    flags: TEXT_OUT,
                    data: two_objects_text(0x40_0000),
                },
                Sec {
                    name: ".data",
                    size: 12,
                    rva: 0x2000,
                    raw: 0x1000,
                    pointer: 0x2000,
                    flags: DATA_OUT,
                    data: vec![1, 2, 3, 4],
                },
            ],
            ..Image::default()
        },
    );
}

#[test]
fn dll_with_base_relocations_and_a_rounded_base() {
    let image = link(
        &LinkOptions {
            base_address: 0x10FF_0001,
            ..dll_options()
        },
        &two_objects(),
    )
    .unwrap();
    let mut blocks = words(&[0x1000, 12]);
    blocks.extend(shorts(&[0x3006, 0x300B]));
    assert_image(
        &image,
        &Image {
            dll: true,
            tools: vec![(0, 1), (0x000D_2636, 1)],
            sizes: [0x1000, 0x2000, 0],
            base_of_data: 0x2000,
            image_base: 0x1100_0000,
            image_size: 0x4000,
            directories: vec![(5, 0x3000, 12)],
            sections: vec![
                Sec {
                    name: ".text",
                    size: 0x12,
                    rva: 0x1000,
                    raw: 0x1000,
                    pointer: 0x1000,
                    flags: TEXT_OUT,
                    data: two_objects_text(0x1100_0000),
                },
                Sec {
                    name: ".data",
                    size: 12,
                    rva: 0x2000,
                    raw: 0x1000,
                    pointer: 0x2000,
                    flags: DATA_OUT,
                    data: vec![1, 2, 3, 4],
                },
                Sec {
                    name: ".reloc",
                    size: 24,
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
fn dll_with_nothing_to_relocate_has_one_empty_block() {
    let mut a = Obj::new();
    let text = a.section(".text", TEXT, &[0xC3]);
    a.external("_main", 0, text);
    let image = link(&dll_options(), &[a.input("a.obj")]).unwrap();
    let mut expected = text_only(vec![(0, 1)], vec![0xC3]);
    expected.dll = true;
    expected.image_base = 0x1100_0000;
    expected.sizes = [0x1000, 0x1000, 0];
    expected.base_of_data = 0x2000;
    expected.image_size = 0x3000;
    expected.directories = vec![(5, 0x2000, 8)];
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
fn relocation_blocks_follow_pages() {
    let mut a = Obj::new();
    let mut code = vec![0; 0x2008];
    code[0] = 0xC3;
    let text = a.section(".text", TEXT, &code);
    let main = a.external("_main", 0, text);
    for offset in [0x2000, 4, 0x1FFC] {
        a.relocation(text, offset, main, DIR32);
    }
    let image = link(&dll_options(), &[a.input("a.obj")]).unwrap();
    for offset in [0x2000, 4, 0x1FFC] {
        code[offset..offset + 4].copy_from_slice(&0x1100_1000u32.to_le_bytes());
    }
    let mut blocks = words(&[0x1000, 12]);
    blocks.extend(shorts(&[0x3004, 0]));
    blocks.extend(words(&[0x2000, 12]));
    blocks.extend(shorts(&[0x3FFC, 0]));
    blocks.extend(words(&[0x3000, 12]));
    blocks.extend(shorts(&[0x3000, 0]));
    assert_image(
        &image,
        &Image {
            dll: true,
            sizes: [0x3000, 0x1000, 0],
            base_of_data: 0x4000,
            image_base: 0x1100_0000,
            image_size: 0x5000,
            directories: vec![(5, 0x4000, 36)],
            sections: vec![
                Sec {
                    name: ".text",
                    size: 0x2008,
                    rva: 0x1000,
                    raw: 0x3000,
                    pointer: 0x1000,
                    flags: TEXT_OUT,
                    data: code,
                },
                // Three references on up to three of the four pages before this section.
                Sec {
                    name: ".reloc",
                    size: 36,
                    rva: 0x4000,
                    raw: 0x1000,
                    pointer: 0x4000,
                    flags: RELOC_OUT,
                    data: blocks,
                },
            ],
            ..Image::default()
        },
    );
}
