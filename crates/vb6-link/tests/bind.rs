//! Binding an image to the libraries it imports from.

use std::collections::BTreeMap;

use vb6_link::{bind, BindError, Bound, Unchanged};

const NT: usize = 0x40;
const TABLE: usize = NT + 0xF8;
const EXE_STAMP: u32 = 0x1111_1111;
const IMPORTS: usize = 1;
const BOUND: usize = 11;

fn put16(data: &mut [u8], at: usize, value: u16) {
    data[at..at + 2].copy_from_slice(&value.to_le_bytes());
}

fn put32(data: &mut [u8], at: usize, value: u32) {
    data[at..at + 4].copy_from_slice(&value.to_le_bytes());
}

fn get32(data: &[u8], at: usize) -> u32 {
    u32::from_le_bytes(data[at..at + 4].try_into().unwrap())
}

fn directory(data: &mut [u8], index: usize, rva: u32, size: u32) {
    put32(data, NT + 0x78 + 8 * index, rva);
    put32(data, NT + 0x7C + 8 * index, size);
}

/// A program of one section at address 0x1000 that starts in the file after the headers.
fn pe(name: &str, headers: u32, base: u32, stamp: u32, content: &[u8]) -> Vec<u8> {
    let raw = content.len().next_multiple_of(0x200).max(0x200);
    let mut data = vec![0; headers as usize + raw];
    data[..2].copy_from_slice(b"MZ");
    put32(&mut data, 0x3C, NT as u32);
    data[NT..NT + 4].copy_from_slice(b"PE\0\0");
    put16(&mut data, NT + 4, 0x14C);
    put16(&mut data, NT + 6, 1);
    put32(&mut data, NT + 8, stamp);
    put16(&mut data, NT + 0x14, 0xE0);
    put16(&mut data, NT + 0x18, 0x10B);
    data[NT + 0x1A] = 6;
    put32(&mut data, NT + 0x34, base);
    put32(&mut data, NT + 0x3C, 0x200);
    put16(&mut data, NT + 0x48, 4);
    put32(&mut data, NT + 0x54, headers);
    put32(&mut data, NT + 0x74, 16);
    data[TABLE..TABLE + name.len()].copy_from_slice(name.as_bytes());
    put32(&mut data, TABLE + 8, raw as u32);
    put32(&mut data, TABLE + 12, 0x1000);
    put32(&mut data, TABLE + 16, raw as u32);
    put32(&mut data, TABLE + 20, headers);
    put32(&mut data, TABLE + 36, 0xC000_0040);
    data[headers as usize..headers as usize + content.len()].copy_from_slice(content);
    data
}

#[derive(Clone, Copy)]
enum Target {
    Code(u32),
    Forward(&'static str),
}
use Target::{Code, Forward};

/// A library with its functions in ordinal order, and `(name, function index)` in table order.
fn dll(
    stamp: u32,
    base: u32,
    ordinal_base: u32,
    functions: &[Target],
    names: &[(&str, u16)],
) -> Vec<u8> {
    let functions_at = 40;
    let names_at = functions_at + 4 * functions.len();
    let ordinals_at = names_at + 4 * names.len();
    let mut content = vec![0; ordinals_at + 2 * names.len()];
    let string = |content: &mut Vec<u8>, text: &str| {
        let rva = 0x1000 + content.len() as u32;
        content.extend_from_slice(text.as_bytes());
        content.push(0);
        rva
    };
    for (n, &target) in functions.iter().enumerate() {
        let rva = match target {
            Code(rva) => rva,
            Forward(text) => string(&mut content, text),
        };
        put32(&mut content, functions_at + 4 * n, rva);
    }
    for (n, &(name, index)) in names.iter().enumerate() {
        let rva = string(&mut content, name);
        put32(&mut content, names_at + 4 * n, rva);
        put16(&mut content, ordinals_at + 2 * n, index);
    }
    put32(&mut content, 16, ordinal_base);
    put32(&mut content, 20, functions.len() as u32);
    put32(&mut content, 24, names.len() as u32);
    put32(&mut content, 28, 0x1000 + functions_at as u32);
    put32(&mut content, 32, 0x1000 + names_at as u32);
    put32(&mut content, 36, 0x1000 + ordinals_at as u32);
    let size = content.len() as u32;
    content.push(0);
    let mut data = pe(".rdata", 0x200, base, stamp, &content);
    directory(&mut data, 0, 0x1000, size);
    data
}

#[derive(Clone, Copy)]
enum Want {
    Name(u16, &'static str),
    Ordinal(u16),
}
use Want::{Name, Ordinal};

/// File offsets of the parts of one descriptor.
#[derive(Debug)]
struct Parts {
    descriptor: usize,
    addresses: usize,
    names: Vec<usize>,
}

/// An EXE importing as listed, with the parts of each descriptor.
fn exe(headers: u32, imports: &[(&str, &[Want])]) -> (Vec<u8>, Vec<Parts>) {
    let file = |at: usize| headers as usize + at;
    let mut content = vec![0; 20 * (imports.len() + 1)];
    let mut parts = Vec::new();
    for (n, &(library, wanted)) in imports.iter().enumerate() {
        let mut names = Vec::new();
        let entries: Vec<u32> = wanted
            .iter()
            .map(|&want| match want {
                Ordinal(ordinal) => 0x8000_0000 | u32::from(ordinal),
                Name(hint, name) => {
                    let at = content.len();
                    content.extend_from_slice(&hint.to_le_bytes());
                    content.extend_from_slice(name.as_bytes());
                    content.push(0);
                    content.resize(content.len().next_multiple_of(2), 0);
                    names.push(file(at));
                    0x1000 + at as u32
                }
            })
            .collect();
        content.resize(content.len().next_multiple_of(4), 0);
        let list = |content: &mut Vec<u8>| {
            let at = content.len();
            for &e in entries.iter().chain([&0]) {
                content.extend_from_slice(&e.to_le_bytes());
            }
            at
        };
        let lookup = list(&mut content);
        let addresses = list(&mut content);
        let name = content.len();
        content.extend_from_slice(library.as_bytes());
        content.push(0);
        put32(&mut content, 20 * n, 0x1000 + lookup as u32);
        put32(&mut content, 20 * n + 12, 0x1000 + name as u32);
        put32(&mut content, 20 * n + 16, 0x1000 + addresses as u32);
        parts.push(Parts {
            descriptor: file(20 * n),
            addresses: file(addresses),
            names,
        });
    }
    let mut data = pe(".text", headers, 0x40_0000, EXE_STAMP, &content);
    directory(&mut data, IMPORTS, 0x1000, 20 * (imports.len() as u32 + 1));
    (data, parts)
}

fn run(image: &[u8], libraries: &[(&str, Vec<u8>)]) -> Result<Bound, BindError> {
    let libraries: BTreeMap<Vec<u8>, &Vec<u8>> = libraries
        .iter()
        .map(|(n, d)| (n.to_ascii_lowercase().into_bytes(), d))
        .collect();
    bind(image, &mut |name| {
        libraries
            .get(&name.to_ascii_lowercase())
            .map(|&d| d.clone())
    })
}

fn checksummed(mut data: Vec<u8>) -> Vec<u8> {
    put32(&mut data, NT + 0x58, 0);
    let mut sum: u64 = data
        .chunks(2)
        .map(|p| u64::from(p[0]) | u64::from(*p.get(1).unwrap_or(&0)) << 8)
        .sum();
    while sum > 0xFFFF {
        sum = (sum & 0xFFFF) + (sum >> 16);
    }
    let total = sum as u32 + data.len() as u32;
    put32(&mut data, NT + 0x58, total);
    data
}

/// The bytes of a table of bound libraries: `(stamp, name offset, forwards)` and the names.
fn table(entries: &[(u32, u16, u16)], names: &[u8]) -> Vec<u8> {
    let mut bytes = Vec::new();
    for &(stamp, name, forwards) in entries {
        bytes.extend_from_slice(&stamp.to_le_bytes());
        bytes.extend_from_slice(&name.to_le_bytes());
        bytes.extend_from_slice(&forwards.to_le_bytes());
    }
    bytes.extend_from_slice(&[0; 8]);
    bytes.extend_from_slice(names);
    bytes.resize(bytes.len().next_multiple_of(4), 0);
    bytes
}

/// Stamps a descriptor as bound and writes its addresses.
fn bound(data: &mut [u8], parts: &Parts, forwarder: u32, addresses: &[u32]) {
    put32(data, parts.descriptor + 4, u32::MAX);
    put32(data, parts.descriptor + 8, forwarder);
    for (n, &a) in addresses.iter().enumerate() {
        put32(data, parts.addresses + 4 * n, a);
    }
}

/// Writes the table after the one section header.
fn with_table(data: &mut [u8], bytes: &[u8]) {
    let at = TABLE + 40;
    data[at..at + bytes.len()].copy_from_slice(bytes);
    directory(data, BOUND, at as u32, bytes.len() as u32);
}

fn simple_library() -> Vec<u8> {
    dll(
        0xAAAA,
        0x1000_0000,
        5,
        &[Code(0x2000), Code(0x2010), Code(0x2020)],
        &[("Alpha", 0), ("Beta", 1), ("Gamma", 2)],
    )
}

#[test]
fn names_ordinals_and_hints_are_bound() {
    let (image, parts) = exe(
        0x400,
        &[
            ("one.dll", &[Name(0, "Alpha"), Name(0, "Gamma"), Ordinal(6)]),
            ("Two.dll", &[Name(9, "Beta")]),
        ],
    );
    let two = dll(0xBBBB, 0x2000_0000, 1, &[Code(0x3000)], &[("Beta", 0)]);
    let result = run(&image, &[("one.dll", simple_library()), ("two.dll", two)]);

    let mut expected = image.clone();
    bound(
        &mut expected,
        &parts[0],
        u32::MAX,
        &[0x1000_2000, 0x1000_2020, 0x1000_2010],
    );
    bound(&mut expected, &parts[1], u32::MAX, &[0x2000_3000]);
    // The hints that did not find their names are corrected.
    put16(&mut expected, parts[0].names[1], 2);
    put16(&mut expected, parts[1].names[0], 0);
    let names = b"one.dll\0Two.dll\0";
    with_table(
        &mut expected,
        &table(&[(0xAAAA, 24, 0), (0xBBBB, 32, 0)], names),
    );
    assert_eq!(result, Ok(Bound::Image(checksummed(expected))));
}

#[test]
fn a_bound_image_is_left_alone() {
    let (image, _) = exe(0x400, &[("one.dll", &[Name(0, "Alpha")])]);
    let libraries = [("one.dll", simple_library())];
    let Ok(Bound::Image(first)) = run(&image, &libraries) else {
        panic!("not bound");
    };
    assert_eq!(
        run(&first, &libraries),
        Ok(Bound::Unchanged(Unchanged::NothingToWrite))
    );
}

#[test]
fn refusals_leave_the_image_alone() {
    let (good, _) = exe(0x400, &[("one.dll", &[Name(0, "Alpha")])]);
    let libraries = [("one.dll", simple_library())];
    let check = |change: &dyn Fn(&mut Vec<u8>), why| {
        let mut image = good.clone();
        change(&mut image);
        assert_eq!(run(&image, &libraries), Ok(Bound::Unchanged(why)));
    };
    check(&|d| d[0] = b'X', Unchanged::NotAnImage);
    check(&|d| d.truncate(0x30), Unchanged::NotAnImage);
    check(&|d| d[NT] = b'N', Unchanged::NotAnImage);
    check(&|d| put32(d, 0x3C, 0), Unchanged::NotAnImage);
    check(&|d| put16(d, NT + 6, 0), Unchanged::NotAnImage);
    check(&|d| d[NT + 0x1A] = 2, Unchanged::NotAnImage);
    check(
        &|d| put32(d, NT + 0x34, 0x8000_0000),
        Unchanged::SystemImage,
    );
    check(&|d| put16(d, NT + 0x5E, 0x800), Unchanged::BindingRefused);
    check(&|d| directory(d, 4, 0x500, 8), Unchanged::Signed);
    check(&|d| directory(d, 4, 0x10_0000, 8), Unchanged::Signed);
    check(&|d| directory(d, IMPORTS, 0, 0), Unchanged::NothingToWrite);
    check(&|d| put32(d, 0x40C, 0), Unchanged::NothingToWrite);
    for flags in [1, 8] {
        check(
            &|d| {
                directory(d, 14, 0x1100, 0x48);
                d[0x500 + 0x10] = flags;
            },
            Unchanged::ManagedCode,
        );
    }
}

#[test]
fn a_runtime_header_without_those_flags_does_not_stop_binding() {
    let (mut image, parts) = exe(0x400, &[("one.dll", &[Name(0, "Alpha")])]);
    directory(&mut image, 14, 0x1100, 0x48);
    image[0x500 + 0x10] = 2;
    let mut expected = image.clone();
    bound(&mut expected, &parts[0], u32::MAX, &[0x1000_2000]);
    with_table(&mut expected, &table(&[(0xAAAA, 16, 0)], b"one.dll\0"));
    assert_eq!(
        run(&image, &[("one.dll", simple_library())]),
        Ok(Bound::Image(checksummed(expected)))
    );
}

#[test]
fn kernel_and_driver_imports_stop_binding() {
    for name in ["x.sys", "NTOSKRNL.EXE", "Hal.dll", "a.SYS"] {
        let (image, _) = exe(
            0x400,
            &[("one.dll", &[Name(0, "Alpha")]), (name, &[Ordinal(1)])],
        );
        assert_eq!(
            run(&image, &[("one.dll", simple_library())]),
            Ok(Bound::Unchanged(Unchanged::KernelImports)),
            "{name}"
        );
    }
}

/// A missing function or library: the descriptor keeps its bytes and its record gets no stamp.
#[test]
fn a_missing_function_leaves_its_descriptor() {
    for wanted in [Name(0, "Delta"), Ordinal(4), Ordinal(8), Name(1, "alpha")] {
        let wanted = [Name(1, "Alpha"), wanted];
        let (image, parts) = exe(
            0x400,
            &[("one.dll", &wanted), ("two.dll", &[Name(0, "Alpha")])],
        );
        let libraries = [("one.dll", simple_library()), ("two.dll", simple_library())];
        let mut expected = image.clone();
        bound(&mut expected, &parts[1], u32::MAX, &[0x1000_2000]);
        with_table(
            &mut expected,
            &table(&[(0, 24, 0), (0xAAAA, 32, 0)], b"one.dll\0two.dll\0"),
        );
        assert_eq!(
            run(&image, &libraries),
            Ok(Bound::Image(checksummed(expected)))
        );
    }
}

#[test]
fn the_table_is_not_written_when_the_last_library_fails() {
    let (image, parts) = exe(
        0x400,
        &[
            ("one.dll", &[Name(0, "Alpha")]),
            ("two.dll", &[Name(0, "Delta")]),
        ],
    );
    let libraries = [("one.dll", simple_library()), ("two.dll", simple_library())];
    let mut expected = image.clone();
    bound(&mut expected, &parts[0], u32::MAX, &[0x1000_2000]);
    assert_eq!(
        run(&image, &libraries),
        Ok(Bound::Image(checksummed(expected)))
    );
}

#[test]
fn a_single_failure_changes_only_the_check_sum() {
    let (image, _) = exe(0x400, &[("one.dll", &[Name(0, "Delta")])]);
    assert_eq!(
        run(&image, &[("one.dll", simple_library())]),
        Ok(Bound::Image(checksummed(image.clone())))
    );
}

#[test]
fn a_missing_library_is_listed_without_a_stamp() {
    let (image, parts) = exe(
        0x400,
        &[("gone.dll", &[Ordinal(1)]), ("one.dll", &[Ordinal(5)])],
    );
    let mut expected = image.clone();
    bound(&mut expected, &parts[1], u32::MAX, &[0x1000_2000]);
    with_table(
        &mut expected,
        &table(&[(0, 24, 0), (0xAAAA, 33, 0)], b"gone.dll\0one.dll\0"),
    );
    assert_eq!(
        run(&image, &[("one.dll", simple_library())]),
        Ok(Bound::Image(checksummed(expected)))
    );
}

#[test]
fn descriptors_without_a_lookup_list_or_exports_are_passed_over() {
    let (mut image, parts) = exe(
        0x400,
        &[
            ("one.dll", &[Name(0, "Alpha")]),
            ("none.dll", &[Name(0, "Alpha")]),
            ("two.dll", &[Name(0, "Alpha")]),
            ("three.dll", &[]),
        ],
    );
    put32(&mut image, parts[2].descriptor, 0);
    let mut empty = simple_library();
    directory(&mut empty, 0, 0, 0);
    let libraries = [
        ("one.dll", simple_library()),
        ("none.dll", empty),
        ("two.dll", simple_library()),
        ("three.dll", simple_library()),
    ];
    let mut expected = image.clone();
    bound(&mut expected, &parts[0], u32::MAX, &[0x1000_2000]);
    with_table(&mut expected, &table(&[(0xAAAA, 16, 0)], b"one.dll\0"));
    assert_eq!(
        run(&image, &libraries),
        Ok(Bound::Image(checksummed(expected)))
    );
}

#[test]
fn repeated_libraries_share_one_record() {
    let (image, parts) = exe(
        0x400,
        &[
            ("one.dll", &[Name(0, "Alpha")]),
            ("ONE.DLL", &[Name(1, "Beta")]),
        ],
    );
    let mut expected = image.clone();
    bound(&mut expected, &parts[0], u32::MAX, &[0x1000_2000]);
    bound(&mut expected, &parts[1], u32::MAX, &[0x1000_2010]);
    with_table(&mut expected, &table(&[(0xAAAA, 16, 0)], b"one.dll\0"));
    assert_eq!(
        run(&image, &[("one.dll", simple_library())]),
        Ok(Bound::Image(checksummed(expected)))
    );
}

fn forwarding() -> Vec<u8> {
    dll(
        0xAAAA,
        0x1000_0000,
        1,
        &[
            Forward("NTDLL.Real"),
            Forward("other.Thing"),
            Code(0x2000),
            Forward("other.Thing"),
            Forward("ntdll.#7"),
        ],
        &[("A", 0), ("B", 1), ("C", 2), ("D", 3), ("E", 4)],
    )
}

fn ntdll() -> Vec<u8> {
    dll(
        0xCCCC,
        0x7700_0000,
        7,
        &[Code(0x4000), Code(0x4010)],
        &[("Real", 1)],
    )
}

#[test]
fn forwarders_are_followed_or_chained() {
    let wanted = [
        Name(0, "A"),
        Name(1, "B"),
        Name(2, "C"),
        Name(3, "D"),
        Name(4, "E"),
    ];
    let (image, parts) = exe(0x400, &[("one.dll", &wanted)]);
    let libraries = [("one.dll", forwarding()), ("ntdll.DLL", ntdll())];
    let mut expected = image.clone();
    // B and D are left to the loader: the first is named by the descriptor.
    bound(
        &mut expected,
        &parts[0],
        1,
        &[0x7700_4010, 3, 0x1000_2000, u32::MAX, 0x7700_4000],
    );
    with_table(
        &mut expected,
        &table(&[(0xAAAA, 24, 1), (0xCCCC, 32, 0)], b"one.dll\0NTDLL.DLL\0"),
    );
    assert_eq!(
        run(&image, &libraries),
        Ok(Bound::Image(checksummed(expected)))
    );
}

#[test]
fn newer_images_follow_every_forwarder() {
    let (mut image, parts) = exe(0x400, &[("one.dll", &[Name(1, "B")])]);
    put16(&mut image, NT + 0x48, 6);
    let other = dll(0xDDDD, 0x3000_0000, 1, &[Code(0x5000)], &[("Thing", 0)]);
    let libraries = [("one.dll", forwarding()), ("other.dll", other)];
    let mut expected = image.clone();
    bound(&mut expected, &parts[0], u32::MAX, &[0x3000_5000]);
    with_table(
        &mut expected,
        &table(&[(0xAAAA, 24, 1), (0xDDDD, 32, 0)], b"one.dll\0other.DLL\0"),
    );
    assert_eq!(
        run(&image, &libraries),
        Ok(Bound::Image(checksummed(expected)))
    );
}

/// An image importing `one.A`, which forwards to `target`, with `ntdll.dll` as given.
fn one_forwarder(
    target: &'static str,
    ntdll: Option<Vec<u8>>,
) -> (Vec<u8>, Vec<Parts>, Result<Bound, BindError>) {
    let (image, parts) = exe(0x400, &[("one.dll", &[Name(0, "A")])]);
    let one = dll(0xAAAA, 0x1000_0000, 1, &[Forward(target)], &[("A", 0)]);
    let mut libraries = vec![("one.dll", one)];
    libraries.extend(ntdll.map(|d| ("ntdll.dll", d)));
    let result = run(&image, &libraries);
    (image, parts, result)
}

/// The import stays a forwarder, listed with the libraries passed through.
fn left_to_loader(target: &'static str, ntdll: Option<Vec<u8>>, through: bool) {
    let (image, parts, result) = one_forwarder(target, ntdll);
    let mut expected = image;
    bound(&mut expected, &parts[0], 0, &[u32::MAX]);
    let bytes = if through {
        table(&[(0xAAAA, 24, 1), (0xCCCC, 32, 0)], b"one.dll\0ntdll.DLL\0")
    } else {
        table(&[(0xAAAA, 16, 0)], b"one.dll\0")
    };
    with_table(&mut expected, &bytes);
    assert_eq!(result, Ok(Bound::Image(checksummed(expected))), "{target}");
}

#[test]
fn forwarders_that_cannot_be_followed_are_chained() {
    let library = || Some(dll(0xCCCC, 0x7700_0000, 1, &[Code(0x4000)], &[("R", 0)]));
    left_to_loader("ntdll.R", None, false);
    left_to_loader("ntdll.Missing", library(), false);
    left_to_loader("ntdll.#2", library(), false);
    left_to_loader("ntdll.#0", library(), false);
    // A second step to the same string as the one before ends the walk.
    let itself = Some(dll(
        0xCCCC,
        0x7700_0000,
        1,
        &[Forward("ntdll.R")],
        &[("R", 0)],
    ));
    left_to_loader("ntdll.R", itself, true);
}

#[test]
fn forwarders_lead_through_several_libraries() {
    let chain = dll(
        0xCCCC,
        0x7700_0000,
        1,
        &[Forward("ntdll.S"), Code(0x4000)],
        &[("R", 0), ("S", 1)],
    );
    let (image, parts, result) = one_forwarder("ntdll.R", Some(chain));
    let mut expected = image;
    bound(&mut expected, &parts[0], u32::MAX, &[0x7700_4000]);
    with_table(
        &mut expected,
        &table(&[(0xAAAA, 24, 1), (0xCCCC, 32, 0)], b"one.dll\0ntdll.DLL\0"),
    );
    assert_eq!(result, Ok(Bound::Image(checksummed(expected))));
}

#[test]
fn a_longer_circle_of_forwarders_is_an_error() {
    let circle = dll(
        0xCCCC,
        0x7700_0000,
        1,
        &[Forward("ntdll.S"), Forward("ntdll.T"), Forward("ntdll.R")],
        &[("R", 0), ("S", 1), ("T", 2)],
    );
    let (_, _, result) = one_forwarder("ntdll.R", Some(circle));
    let error = result.unwrap_err();
    assert_eq!(error.reason, "forwarders that lead in a circle");
}

#[test]
fn a_writable_idata_section_is_made_read_only() {
    let (mut image, parts) = exe(0x400, &[("one.dll", &[Name(0, "Alpha")])]);
    image[TABLE..TABLE + 8].copy_from_slice(b".IDATA\0\0");
    put32(&mut image, TABLE + 36, 0xE000_0040);
    let mut expected = image.clone();
    bound(&mut expected, &parts[0], u32::MAX, &[0x1000_2000]);
    with_table(&mut expected, &table(&[(0xAAAA, 16, 0)], b"one.dll\0"));
    put32(&mut expected, TABLE + 36, 0x6000_0040);
    assert_eq!(
        run(&image, &[("one.dll", simple_library())]),
        Ok(Bound::Image(checksummed(expected)))
    );
}

/// The table for one.dll is 24 bytes.
fn one_table() -> Vec<u8> {
    table(&[(0xAAAA, 16, 0)], b"one.dll\0")
}

#[test]
fn headers_grow_into_the_gap_before_the_first_data() {
    let (mut image, _) = exe(0x400, &[("one.dll", &[Name(0, "Alpha")])]);
    // The headers claim to end at 0x170, leaving 16 bytes before the data at 0x400.
    put32(&mut image, NT + 0x54, 0x170);
    let parts = exe(0x400, &[("one.dll", &[Name(0, "Alpha")])]).1;
    let mut expected = image.clone();
    bound(&mut expected, &parts[0], u32::MAX, &[0x1000_2000]);
    with_table(&mut expected, &one_table());
    put32(&mut expected, NT + 0x54, 0x200);
    assert_eq!(
        run(&image, &[("one.dll", simple_library())]),
        Ok(Bound::Image(checksummed(expected)))
    );
}

#[test]
fn a_table_with_no_room_below_the_first_section_is_left_out() {
    let (mut image, parts) = exe(0x400, &[("one.dll", &[Name(0, "Alpha")])]);
    // A directory in the headers ends 8 bytes short of the first section's address.
    directory(&mut image, 3, 0x160, 0x1000 - 0x160 - 8);
    put32(&mut image, NT + 0x54, 0x1000);
    let mut expected = image.clone();
    bound(&mut expected, &parts[0], u32::MAX, &[0x1000_2000]);
    assert_eq!(
        run(&image, &[("one.dll", simple_library())]),
        Ok(Bound::Image(checksummed(expected)))
    );
}

#[test]
fn the_contents_move_down_when_the_headers_are_full() {
    let (mut image, parts) = exe(0x200, &[("one.dll", &[Name(0, "Alpha")])]);
    // Another directory fills the headers up to 8 bytes from their end.
    directory(&mut image, 3, 0x160, 0x98);
    // A debug record in the section points at data in the file, as do the symbols.
    directory(&mut image, 6, 0x1100, 28);
    put32(&mut image, 0x300 + 24, 0x340);
    put32(&mut image, NT + 12, 0x380);
    let libraries = [("one.dll", simple_library())];

    let mut patched = image.clone();
    bound(&mut patched, &parts[0], u32::MAX, &[0x1000_2000]);
    put32(&mut patched, 0x300 + 24, 0x540);
    put32(&mut patched, NT + 12, 0x580);
    put32(&mut patched, TABLE + 20, 0x400);
    put32(&mut patched, NT + 0x54, 0x400);
    // What was there is moved down, and the old bytes remain where nothing is written.
    let mut expected = patched.clone();
    expected.resize(0x600, 0);
    expected.copy_within(0x200..0x400, 0x400);
    let bytes = one_table();
    expected[0x1F8..0x1F8 + bytes.len()].copy_from_slice(&bytes);
    directory(&mut expected, BOUND, 0x1F8, bytes.len() as u32);
    assert_eq!(
        run(&image, &libraries),
        Ok(Bound::Image(checksummed(expected)))
    );
}

#[test]
fn files_that_cannot_be_bound_are_errors() {
    let (image, _) = exe(0x400, &[("one.dll", &[Name(0, "Alpha")])]);
    let mut wide = simple_library();
    put16(&mut wide, NT + 0x18, 0x20B);
    assert_eq!(
        run(&image, &[("one.dll", wide)]),
        Err(BindError {
            file: "one.dll".into(),
            reason: "a 64-bit image",
        })
    );
    let mut unreadable = simple_library();
    put32(&mut unreadable, 0x200 + 36, 0);
    assert_eq!(
        run(&image, &[("one.dll", unreadable)]),
        Err(BindError {
            file: "one.dll".into(),
            reason: "an unreadable ordinal table",
        })
    );
}

#[test]
fn a_library_that_is_not_a_program_counts_as_missing() {
    let (image, _) = exe(0x400, &[("one.dll", &[Name(0, "Alpha")])]);
    assert_eq!(
        run(&image, &[("one.dll", vec![0; 0x100])]),
        Ok(Bound::Image(checksummed(image.clone())))
    );
    assert_eq!(get32(&image, NT + 0x58), 0);
}

/// Binding again to a rebuilt library replaces the addresses and the table.
#[test]
fn a_stale_binding_is_replaced() {
    let (image, parts) = exe(0x400, &[("one.dll", &[Name(0, "Alpha")])]);
    let Ok(Bound::Image(first)) = run(&image, &[("one.dll", simple_library())]) else {
        panic!("not bound");
    };
    let mut newer = simple_library();
    put32(&mut newer, NT + 8, 0xEEEE);
    let mut expected = first.clone();
    with_table(&mut expected, &table(&[(0xEEEE, 16, 0)], b"one.dll\0"));
    assert_eq!(get32(&expected, parts[0].addresses), 0x1000_2000);
    assert_eq!(
        run(&first, &[("one.dll", newer)]),
        Ok(Bound::Image(checksummed(expected)))
    );
}

#[test]
fn undefined_cases_are_errors() {
    let reason = |result: Result<Bound, BindError>| {
        let error = result.unwrap_err();
        (error.file, error.reason)
    };
    let (image, parts) = exe(0x400, &[("one.dll", &[Name(0, "Alpha")])]);
    let libraries = [("one.dll", simple_library())];

    let mut sizeless = image.clone();
    directory(&mut sizeless, IMPORTS, 0x1000, 0);
    assert_eq!(
        reason(run(&sizeless, &libraries)),
        ("image".into(), "a data directory of size zero")
    );

    let mut short = image.clone();
    directory(&mut short, IMPORTS, 0x11F8, 4);
    assert_eq!(
        reason(run(&short, &libraries)),
        ("image".into(), "a truncated import table")
    );

    let mut endless = image.clone();
    let lookup = 0x400 + get32(&image, parts[0].descriptor) as usize - 0x1000;
    endless[lookup..].fill(0xFF);
    // The library's name lies after the list and has to stay readable.
    put32(&mut endless, parts[0].descriptor + 12, 0x1000 + 40);
    endless[0x400 + 40..0x400 + 48].copy_from_slice(b"one.dll\0");
    assert_eq!(
        reason(run(&endless, &libraries)),
        ("image".into(), "an import list without an end")
    );

    let (_, _, unreadable) = one_forwarder(
        "ntdll.R",
        Some(dll(0xCCCC, 0x7700_0000, 1, &[Code(0x10)], &[("R", 0)])),
    );
    assert!(unreadable.is_ok());
    let mut outside = dll(0xCCCC, 0x7700_0000, 1, &[Code(0x4000)], &[("R", 0)]);
    // The name table points at a function the library does not have.
    let ordinals = 0x200 + get32(&outside, 0x200 + 36) as usize - 0x1000;
    put16(&mut outside, ordinals, 3);
    let (_, _, result) = one_forwarder("ntdll.R", Some(outside));
    assert_eq!(
        reason(result),
        ("ntdll.DLL".into(), "a forwarded function outside the table")
    );

    let long: String = "n".repeat(0xFFF) + ".dll";
    let (many, _) = exe(0x400, &[(&long, &[Ordinal(1)])]);
    assert_eq!(reason(run(&many, &[])).1, "too many library names");
}
