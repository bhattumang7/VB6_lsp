//! The import library of a program that exports symbols.

mod common;

use common::*;
use vb6_link::{import_library, Input, LinkOptions, Subsystem, Version};

fn input(directives: &str) -> Input {
    let mut a = Obj::new();
    a.section(".drectve", 0x0A00, directives.as_bytes());
    a.input("a.obj")
}

fn library(options: &LinkOptions, directives: &str) -> Vec<u8> {
    import_library(options, &[input(directives)])
        .unwrap()
        .unwrap()
}

fn named(name: &str) -> LinkOptions {
    let mut options = dll_options();
    options.output_name = name.to_string();
    options
}

fn z(name: &str) -> Vec<u8> {
    [name.as_bytes(), &[0]].concat()
}

/// An archive member: its header, its content and the byte that makes it even.
fn member(name: &str, content: &[u8]) -> Vec<u8> {
    let mut out = format!(
        "{name:<16}{:<12}{:12}{:<8}{:<10}`\n",
        TIME,
        "",
        0,
        content.len()
    )
    .into_bytes();
    out.extend_from_slice(content);
    if content.len() % 2 == 1 {
        out.push(b'\n');
    }
    out
}

/// The members of an archive, as name and content.
fn members(archive: &[u8]) -> Vec<(String, Vec<u8>)> {
    assert_eq!(&archive[..8], b"!<arch>\n");
    let mut at = 8;
    let mut out = Vec::new();
    while at < archive.len() {
        let name = String::from_utf8(archive[at..at + 16].to_vec()).unwrap();
        let size: usize = std::str::from_utf8(&archive[at + 48..at + 58])
            .unwrap()
            .trim_end()
            .parse()
            .unwrap();
        let content = archive[at + 60..at + 60 + size].to_vec();
        out.push((name.trim_end().to_string(), content));
        at += 60 + size + size % 2;
    }
    out
}

fn file_header(sections: u16, symbols_at: u32, symbols: u32, optional: u16) -> Vec<u8> {
    let mut out = shorts(&[0x14C, sections]);
    out.extend(words(&[TIME, symbols_at, symbols]));
    out.extend(shorts(&[optional, 0x100]));
    out
}

fn section(
    name: &str,
    size: u32,
    data_at: u32,
    relocations_at: u32,
    relocations: u16,
    flags: u32,
) -> Vec<u8> {
    let mut out = name.as_bytes().to_vec();
    out.resize(8, 0);
    out.extend(words(&[0, 0, size, data_at, relocations_at, 0]));
    out.extend(shorts(&[relocations, 0]));
    out.extend(words(&[flags]));
    out
}

fn symbol(name: &str, value: u32, section: u16, class: u8) -> Vec<u8> {
    let mut out = name.as_bytes().to_vec();
    out.resize(8, 0);
    out.extend(words(&[value]));
    out.extend(shorts(&[section, 0]));
    out.extend([class, 0]);
    out
}

fn long_symbol(offset: u32, section: u16) -> Vec<u8> {
    let mut out = words(&[0, offset, 0]);
    out.extend(shorts(&[section, 0]));
    out.extend([2, 0]);
    out
}

fn compiler() -> Vec<u8> {
    symbol("@comp.id", 0x0004_20FF, 0xFFFF, 3)
}

fn debug(object: &str) -> Vec<u8> {
    let len = object.len() as u8;
    let mut out = words(&[2]);
    out.extend(shorts(&[u16::from(len) + 7, 9, 0, 0]));
    out.push(len);
    out.extend(object.as_bytes());
    out.extend(shorts(&[40, 0x1013, 7, 0, 3, 0, 0, 0, 6, 0]));
    out.extend([0xFF, 0x20, 18]);
    out.extend(z("Microsoft (R) LINK"));
    out
}

fn optional_header(subsystem: u16, major: u16, minor: u16) -> Vec<u8> {
    let mut out = shorts(&[0x10B, 6]);
    out.extend(words(&[0; 7]));
    out.extend(words(&[0x1000, 0x200]));
    out.extend(shorts(&[4, 0, 0, 0, major, minor]));
    out.extend(words(&[0; 4]));
    out.extend(shorts(&[subsystem, 0]));
    out.extend(words(&[0x10_0000, 0x1000, 0x10_0000, 0x1000, 0, 16]));
    out.extend([0; 128]);
    assert_eq!(out.len(), 224);
    out
}

/// The directory entry object of `p.dll`, whose debug section is `n` bytes long.
fn descriptor(object: &str, dll: &str, base: &str) -> Vec<u8> {
    let debug = debug(object);
    let debug_at = 20 + 224 + 120;
    let data_at = debug_at + debug.len() as u32;
    let relocations_at = data_at + 20;
    let name_at = relocations_at + 30;
    let name_size = (dll.len() as u32 + 2) & !1;
    let mut out = file_header(3, name_at + name_size, 8, 224);
    out.extend(optional_header(3, 4, 0));
    out.extend(section(
        ".debug$S",
        debug.len() as u32,
        debug_at,
        0,
        0,
        0x4210_0040,
    ));
    out.extend(section(
        ".idata$2",
        20,
        data_at,
        relocations_at,
        3,
        0xC030_0040,
    ));
    out.extend(section(
        ".idata$6",
        name_size,
        name_at,
        relocations_at,
        0,
        0xC020_0040,
    ));
    out.extend(debug);
    out.extend([0; 20]);
    for (at, target) in [(12, 3), (0, 4), (16, 5)] {
        out.extend(words(&[at, target]));
        out.extend(shorts(&[7]));
    }
    let mut name = z(dll);
    name.resize(name_size as usize, 0);
    out.extend(name);

    let mut strings = z(&format!("__IMPORT_DESCRIPTOR_{base}"));
    let null_at = 4 + strings.len() as u32;
    strings.extend(z("__NULL_IMPORT_DESCRIPTOR"));
    let thunk_at = 4 + strings.len() as u32;
    strings.extend(z(&format!("\x7f{base}_NULL_THUNK_DATA")));

    out.extend(compiler());
    out.extend(long_symbol(4, 2));
    out.extend(symbol(".idata$2", 0xC000_0040, 2, 0x68));
    out.extend(symbol(".idata$6", 0, 3, 3));
    out.extend(symbol(".idata$4", 0xC000_0040, 0, 0x68));
    out.extend(symbol(".idata$5", 0xC000_0040, 0, 0x68));
    out.extend(long_symbol(null_at, 0));
    out.extend(long_symbol(thunk_at, 0));
    out.extend(words(&[4 + strings.len() as u32]));
    out.extend(strings);
    out
}

fn null_descriptor(object: &str) -> Vec<u8> {
    let debug = debug(object);
    let data_at = 100 + debug.len() as u32;
    let mut out = file_header(2, data_at + 20, 2, 0);
    out.extend(section(
        ".debug$S",
        debug.len() as u32,
        100,
        0,
        0,
        0x4210_0040,
    ));
    out.extend(section(".idata$3", 20, data_at, 0, 0, 0xC030_0040));
    out.extend(debug);
    out.extend([0; 20]);
    out.extend(compiler());
    out.extend(long_symbol(4, 2));
    out.extend(words(&[29]));
    out.extend(z("__NULL_IMPORT_DESCRIPTOR"));
    out
}

fn null_thunk(object: &str, base: &str) -> Vec<u8> {
    let debug = debug(object);
    let at = 140 + debug.len() as u32;
    let mut out = file_header(3, at + 8, 2, 0);
    out.extend(section(
        ".debug$S",
        debug.len() as u32,
        140,
        0,
        0,
        0x4210_0040,
    ));
    out.extend(section(".idata$5", 4, at, 0, 0, 0xC030_0040));
    out.extend(section(".idata$4", 4, at + 4, 0, 0, 0xC030_0040));
    out.extend(debug);
    out.extend([0; 8]);
    out.extend(compiler());
    out.extend(long_symbol(4, 2));
    let name = z(&format!("\x7f{base}_NULL_THUNK_DATA"));
    out.extend(words(&[4 + name.len() as u32]));
    out.extend(name);
    out
}

fn import(symbol: &str, dll: &str, hint: u16, name_type: u16) -> Vec<u8> {
    let mut out = shorts(&[0, 0xFFFF, 0, 0x14C]);
    out.extend(words(&[TIME, (symbol.len() + dll.len() + 2) as u32]));
    out.extend(shorts(&[hint, name_type << 2]));
    out.extend(z(symbol));
    out.extend(z(dll));
    out
}

/// A whole library: `publics` are the index names with their member numbers, in name order,
/// and `bodies` the objects in file order with their numbers.
fn archive(publics: &[(&str, u16)], bodies: &[(usize, Vec<u8>)], name: &str) -> Vec<u8> {
    let strings: Vec<u8> = publics.iter().flat_map(|p| z(p.0)).collect();
    let count = publics.len();
    let first_size = 4 + 4 * count + strings.len();
    let second_size = 8 + 4 * bodies.len() + 2 * count + strings.len();
    let space = |size: usize| 60 + size + size % 2;
    let mut at = 8 + space(first_size) + space(second_size);
    let mut offsets = vec![0; bodies.len()];
    for (number, body) in bodies {
        offsets[number - 1] = at as u32;
        at += space(body.len());
    }

    let mut by_member = publics.to_vec();
    by_member.sort_by_key(|p| p.1);
    let mut first = (count as u32).to_be_bytes().to_vec();
    for p in &by_member {
        first.extend(offsets[usize::from(p.1) - 1].to_be_bytes());
    }
    first.extend(by_member.iter().flat_map(|p| z(p.0)));

    let mut second = words(&[bodies.len() as u32]);
    second.extend(words(&offsets));
    second.extend(words(&[count as u32]));
    second.extend(publics.iter().flat_map(|p| p.1.to_le_bytes()));
    second.extend(strings);

    let mut out = b"!<arch>\n".to_vec();
    out.extend(member("/", &first));
    out.extend(member("/", &second));
    for (_, body) in bodies {
        out.extend(member(name, body));
    }
    out
}

#[test]
fn nothing_exported() {
    assert_eq!(import_library(&dll_options(), &[input("")]), Ok(None));
}

#[test]
fn every_byte_of_a_library() {
    // Given _b, ?q, h@4, Dll: they number members 4 to 7. In name order: ?q, Dll, _b, h@4,
    // and the DLL's name table has Dll, b, h@4, q.
    let out = library(
        &dll_options(),
        "-export:_b -export:?q -export:h@4 -export:Dll",
    );
    let publics = [
        ("?q", 5),
        ("Dll", 7),
        ("__IMPORT_DESCRIPTOR_p", 1),
        ("__NULL_IMPORT_DESCRIPTOR", 2),
        ("__imp_?q", 5),
        ("__imp_Dll", 7),
        ("__imp__b", 4),
        ("__imp_h@4", 6),
        ("_b", 4),
        ("h@4", 6),
        ("\x7fp_NULL_THUNK_DATA", 3),
    ];
    let bodies = [
        (1, descriptor("p.dll", "p.dll", "p")),
        (2, null_descriptor("p.dll")),
        (3, null_thunk("p.dll", "p")),
        (5, import("?q", "p.dll", 3, 3)),
        (7, import("Dll", "p.dll", 0, 1)),
        (4, import("_b", "p.dll", 1, 2)),
        (6, import("h@4", "p.dll", 2, 1)),
    ];
    assert_eq!(out, archive(&publics, &bodies, "p.dll/"));
}

#[test]
fn names_with_an_at_sign_are_taken_whole() {
    let out = library(&dll_options(), "-export:_f@4 -export:?g@@x -export:@h@0");
    let parts = members(&out);
    assert_eq!(parts[5].1, import("?g@@x", "p.dll", 0, 1));
    assert_eq!(parts[6].1, import("@h@0", "p.dll", 1, 1));
    assert_eq!(parts[7].1, import("_f@4", "p.dll", 2, 1));
}

#[test]
fn a_name_of_fifteen_characters_fits_the_member_header() {
    let name = "abcdefghijk.dll";
    let out = library(&named(name), "-export:f");
    let parts = members(&out);
    assert_eq!(parts.len(), 6);
    assert_eq!(parts[2].0, format!("{name}/"));
    assert_eq!(parts[2].1, descriptor(name, name, "abcdefghijk"));
    assert_eq!(parts[5].1, import("f", name, 0, 1));
}

#[test]
fn a_longer_name_is_kept_in_a_member_of_its_own() {
    let name = "abcdefghijkl.dll";
    let out = library(&named(name), "-export:f");
    let parts = members(&out);
    let names: Vec<&str> = parts.iter().map(|p| p.0.as_str()).collect();
    assert_eq!(names, ["/", "/", "//", "/0", "/0", "/0", "/0"]);
    assert_eq!(parts[2].1, z(name));
    assert_eq!(parts[3].1, descriptor("0", name, "abcdefghijkl"));
    assert_eq!(parts[4].1, null_descriptor("0"));
    assert_eq!(parts[5].1, null_thunk("0", "abcdefghijkl"));
    assert_eq!(parts[6].1, import("f", name, 0, 1));
    // The index points at the headers that follow the long name.
    let descriptor_at = out.windows(60).position(|w| w.starts_with(b"/0 ")).unwrap();
    assert_eq!(parts[1].1[4..8], words(&[descriptor_at as u32])[..]);
}

#[test]
fn a_name_without_an_extension() {
    assert_eq!(
        library(&named("p"), "-export:f"),
        library(&named("p.dll"), "-export:f")
    );
}

#[test]
fn the_subsystem_and_its_version() {
    let header = |subsystem, major, minor| {
        let mut options = dll_options();
        options.subsystem = subsystem;
        options.subsystem_version = Version { major, minor };
        members(&library(&options, "-export:f"))[2].1[20..244].to_vec()
    };
    assert_eq!(header(Subsystem::Windows, 4, 10), optional_header(3, 4, 10));
    assert_eq!(header(Subsystem::Console, 5, 1), optional_header(2, 5, 1));
    // A version with no major number is not passed on.
    assert_eq!(header(Subsystem::Windows, 0, 7), optional_header(3, 0, 0));
}

#[test]
fn an_object_that_exports_nothing_new_is_no_matter() {
    let inputs = [input("-export:f"), input("-export:f")];
    assert_eq!(
        import_library(&dll_options(), &inputs),
        Ok(Some(library(&dll_options(), "-export:f")))
    );
}

#[test]
#[should_panic(expected = "number the exports of several objects, or of a library member")]
fn exports_of_two_objects() {
    let _ = import_library(&dll_options(), &[input("-export:f"), input("-export:g")]);
}

#[test]
#[should_panic(expected = "number the exports of several objects, or of a library member")]
fn exports_of_a_library_member() {
    let mut object = Obj::new();
    object.section(".drectve", 0x0A00, b"-export:f");
    let mut entry = Obj::new();
    entry.section(".text", TEXT, &[0xC3]);
    entry.external("_main", 0, 1);
    entry.undefined("_x");
    object.section(".text", TEXT, &[0xC3]);
    object.external("_x", 0, 2);
    let _ = import_library(
        &dll_options(),
        &[
            entry.input("a.obj"),
            common::library("b.lib", &[("x.obj", &["_x"], object)], true),
        ],
    );
}

#[test]
#[should_panic(expected = "export a name the import library defines itself: __NULL_IMPORT")]
fn a_name_of_the_library_itself() {
    library(&dll_options(), "-export:__NULL_IMPORT_DESCRIPTOR");
}

#[test]
#[should_panic(expected = "a symbol and the name of its import pointer: __imp_f")]
fn a_symbol_and_its_import_pointer() {
    library(&dll_options(), "-export:f -export:__imp_f");
}

#[test]
#[should_panic(expected = "CodeView debug information into the import library")]
fn with_debug_information() {
    let mut options = dll_options();
    options.debug_info = true;
    let _ = import_library(&options, &[]);
}
