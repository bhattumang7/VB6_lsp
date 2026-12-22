//! The bytes of the GUID, name, string and import tables.

#[path = "write_msft_support/mod.rs"]
mod support;

use support::*;
use vb6_typelib::write::*;

const PAD: u8 = 0x57;
const IMPORTS: usize = 1;
const IMPORT_FILES: usize = 2;
const GUID_HASH: usize = 4;
const GUIDS: usize = 5;
const NAME_HASH: usize = 6;
const NAMES: usize = 7;
const STRINGS: usize = 8;

fn word(data: &[u8], at: usize) -> i32 {
    i32::from_le_bytes(data[at..at + 4].try_into().unwrap())
}

/// A segment, found through the directory that follows the type offsets.
fn segment(data: &[u8], number: usize) -> &[u8] {
    let entry = 0x54 + 4 * word(data, 0x20) as usize + 16 * number;
    match word(data, entry) {
        -1 => &[],
        at => &data[at as usize..][..word(data, entry + 4) as usize],
    }
}

fn words(values: &[i32]) -> Vec<u8> {
    values.iter().flat_map(|v| v.to_le_bytes()).collect()
}

fn buckets<const N: usize>(used: &[(usize, i32)]) -> Vec<u8> {
    let mut all = [-1; N];
    for &(bucket, offset) in used {
        all[bucket] = offset;
    }
    words(&all)
}

/// A GUID whose two low words make its hash.
fn key(low: u16, high: u16) -> Guid {
    guid(u128::from(low) << 96 | u128::from(high) << 112)
}

fn guid_entry(guid: Guid, owner: i32, next: i32) -> Vec<u8> {
    [&guid.0[..], &words(&[owner, next])].concat()
}

#[test]
fn guid_entries_are_chained_by_the_xor_of_their_words() {
    // Hashes 0x21, 0x41 and 0x01 share the second of 32 buckets; the newest entry is first.
    let library = key(0x20, 0x01);
    let first = key(0x41, 0);
    let second = key(0x01, 0);
    let data = file(vec![
        LibraryCall::SetGuid(library),
        create("A", Kind::Enum),
        create("B", Kind::Enum),
        on(0, TypeCall::SetGuid(first)),
        on(1, TypeCall::SetGuid(second)),
    ]);
    let hash = |g: Guid| {
        g.0.chunks(2)
            .fold(0, |h, w| h ^ u16::from_le_bytes([w[0], w[1]]))
    };
    assert_eq!(
        [hash(library), hash(first), hash(second)],
        [0x21, 0x41, 0x01]
    );
    assert_eq!(
        segment(&data, GUIDS),
        [
            guid_entry(library, -2, -1),
            guid_entry(first, 0, 0),
            guid_entry(second, 100, 24),
        ]
        .concat()
    );
    assert_eq!(segment(&data, GUID_HASH), buckets::<32>(&[(1, 48)]));
}

#[test]
fn a_library_identifier_is_given_once() {
    for second in [key(1, 0), key(2, 0)] {
        let calls = vec![
            LibraryCall::SetGuid(key(1, 0)),
            LibraryCall::SetGuid(second),
        ];
        if second == key(1, 0) {
            assert_eq!(fails(calls), MsftError::DuplicateGuid);
        } else {
            // The entry of the first identifier stays the library's.
            assert_eq!(
                segment(&file(calls), GUIDS),
                [guid_entry(key(1, 0), -2, -1), guid_entry(second, -2, -1)].concat()
            );
        }
    }
}

fn name_entry(owner: i32, next: i32, flags: u16, name: &[u8]) -> Vec<u8> {
    let hash = vb6_typelib::name_hash_ansi(name, 0x409) as u16;
    let mut entry = words(&[owner, next]);
    entry.extend((name.len() as u16 | flags << 8).to_le_bytes());
    entry.extend(hash.to_le_bytes());
    entry.extend(name);
    entry.resize(entry.len().next_multiple_of(4), PAD);
    entry
}

#[test]
fn names_are_entered_once_and_chained_newest_first() {
    let bucket = |name: &[u8]| (vb6_typelib::name_hash_ansi(name, 0x409) % 128) as usize;
    // Two names of one bucket.
    let other = (0..)
        .map(|i| format!("n{i}"))
        .find(|n| bucket(n.as_bytes()) == bucket(b"Lib"))
        .unwrap();
    let data = file(vec![
        LibraryCall::SetName(String::new()),
        LibraryCall::SetName("Lib".into()),
        LibraryCall::SetName("LIB".into()),
        LibraryCall::SetName(other.clone()),
    ]);
    assert_eq!(
        segment(&data, NAMES),
        [
            name_entry(-1, -1, 0, b"Lib"),
            name_entry(-1, 0, 0, other.as_bytes()),
        ]
        .concat()
    );
    assert_eq!(
        segment(&data, NAME_HASH),
        buckets::<128>(&[(bucket(b"Lib"), 16)])
    );
}

#[test]
fn an_empty_name_is_no_name() {
    let data = file(vec![LibraryCall::SetName(String::new())]);
    assert_eq!(segment(&data, NAMES), [0u8; 0]);
    assert_eq!(word(&data, 0x38), -1);
}

fn string_entry(text: &[u8]) -> Vec<u8> {
    let mut entry = (text.len() as u16).to_le_bytes().to_vec();
    entry.extend(text);
    entry.resize(entry.len().next_multiple_of(4).max(8), PAD);
    entry
}

#[test]
fn strings_share_an_entry_only_with_the_same_bytes() {
    let texts = ["ab", "AB", "abc", "a long description", "ab", "abc", ""];
    let data = file(
        texts
            .iter()
            .map(|t| LibraryCall::SetDocString((*t).into()))
            .collect(),
    );
    assert_eq!(
        segment(&data, STRINGS),
        [
            string_entry(b"ab"),
            string_entry(b"AB"),
            string_entry(b"abc"),
            string_entry(b"a long description"),
        ]
        .concat()
    );
    // The last call takes the description away.
    assert_eq!(word(&data, 0x24), -1);
}

fn library() -> Guid {
    key(0x500, 0)
}

fn imported(type_guid: Guid, kind: ImportedKind) -> ImportedType {
    ImportedType {
        library: library(),
        major: 3,
        minor: 1,
        lcid: 9,
        file: "c:\\libs\\other.tlb".into(),
        type_guid,
        kind,
        shape: Default::default(),
    }
}

/// A class with one method per type, taking a value of it.
fn referring(types: Vec<ImportedType>) -> Vec<LibraryCall> {
    let mut calls = vec![create("_C", Kind::Interface)];
    for (i, ty) in types.into_iter().enumerate() {
        let mut function = sub(i as i32 + 1);
        function.vtable_offset = 28 + 4 * i as u16;
        function.params = vec![element(TypeDesc::Named(TypeRef::Imported(ty)), 1)];
        calls.extend(add(0, i, function, &[&format!("F{i}"), "a"]));
    }
    calls
}

fn import_file(guid_offset: i32, lcid: u32, version: (u16, u16), name: &[u8]) -> Vec<u8> {
    let mut entry = words(&[guid_offset, lcid as i32]);
    entry.extend(version.0.to_le_bytes());
    entry.extend(version.1.to_le_bytes());
    entry.extend((name.len() as u16 * 4 + 1).to_le_bytes());
    entry.extend(name);
    entry.resize(entry.len().next_multiple_of(4), PAD);
    entry
}

fn record(number: u16, kind: u8, file: i32, guid_offset: i32) -> Vec<u8> {
    words(&[
        i32::from(number) | 0x1_0000 | i32::from(kind) << 24,
        file,
        guid_offset,
    ])
}

#[test]
fn another_version_of_a_library_uses_the_first_entry_of_it() {
    let again = ImportedType {
        major: 4,
        minor: 0,
        lcid: 0,
        file: "newer.tlb".into(),
        ..imported(key(0x602, 0), ImportedKind::Class)
    };
    let other = ImportedType {
        library: key(0x700, 0),
        file: "d:x.tlb".into(),
        ..imported(key(0x603, 0), ImportedKind::Enum)
    };
    let data = file(referring(vec![
        imported(key(0x601, 0), ImportedKind::Record),
        again,
        other,
        // The first reference decides the record, whatever is said about the type later.
        imported(key(0x601, 0), ImportedKind::Enum),
    ]));
    assert_eq!(
        segment(&data, IMPORT_FILES),
        [
            import_file(0, 9, (3, 1), b"other.tlb"),
            import_file(72, 9, (3, 1), b"x.tlb"),
        ]
        .concat()
    );
    assert_eq!(
        segment(&data, IMPORTS),
        [
            record(0, 1, 0, 24),
            record(1, 5, 0, 48),
            record(2, 0, 24, 96),
        ]
        .concat()
    );
    // A library's entry belongs to its place among the files plus 2, a type's to its record
    // plus 1.
    let table = segment(&data, GUIDS);
    let owners: Vec<i32> = (0..5).map(|i| word(table, 24 * i + 16)).collect();
    assert_eq!(owners, [2, 1, 13, 24 | 2, 25]);
    assert_eq!(word(&data, 0x50), 3);
}

#[test]
fn the_first_automation_library_is_replaced_by_the_second() {
    let stdole = guid(0x00020430_0000_0000_c000_000000000046);
    let old = ImportedType {
        library: stdole,
        major: 1,
        minor: 0,
        lcid: 9,
        file: "stdole32.tlb".into(),
        ..imported(key(0x601, 0), ImportedKind::Interface)
    };
    let data = file(referring(vec![old]));
    assert_eq!(
        segment(&data, IMPORT_FILES),
        import_file(0, 0, (2, 0), b"stdole2.tlb")
    );
}

#[test]
fn an_identifier_of_this_library_is_not_an_imported_library() {
    for owner in [
        LibraryCall::SetGuid(library()),
        on(0, TypeCall::SetGuid(library())),
    ] {
        let mut calls = referring(vec![imported(key(0x601, 0), ImportedKind::Enum)]);
        calls.insert(1, owner);
        assert_eq!(fails(calls), MsftError::DuplicateGuid);
    }
}

#[test]
fn two_types_cannot_share_a_name() {
    for second in ["A", "a"] {
        assert_eq!(
            fails(vec![create("A", Kind::Enum), create(second, Kind::Record)]),
            MsftError::NameConflict(1)
        );
    }
}

#[test]
fn a_type_named_like_an_earlier_member_does_not_own_the_name() {
    let mut calls = vec![create("E", Kind::Enum)];
    calls.extend(constant(0, 0, "N", 1));
    calls.push(create("N", Kind::Record));
    let table = segment(&file(calls), NAMES).to_vec();
    // The enumeration's member owns it; being a type's takes away that one thing uses it.
    assert_eq!(
        table,
        [name_entry(0, -1, 0x38, b"E"), name_entry(0, -1, 0x28, b"N")].concat()
    );
}

#[test]
fn a_type_may_have_an_empty_name() {
    let data = file(vec![create("", Kind::Enum), create("", Kind::Enum)]);
    assert_eq!(segment(&data, NAMES), [0u8; 0]);
}

#[test]
fn the_library_flags_are_the_first_three() {
    assert_eq!(
        word(&file(vec![LibraryCall::SetLibraryFlags(0xf)]), 0x1c),
        7
    );
    assert_eq!(
        fails(vec![LibraryCall::SetLibraryFlags(0x10)]),
        MsftError::InvalidArgument("unknown library flags")
    );
}

#[test]
fn the_first_help_file_stays() {
    // The flag says that a help file has been given, even an empty one.
    for (calls, offset, strings) in [
        (vec!["a.hlp", "b.hlp"], 0, vec!["a.hlp", "b.hlp"]),
        (vec!["", "b.hlp"], -1, vec!["b.hlp"]),
    ] {
        let data = file(
            calls
                .iter()
                .map(|f| LibraryCall::SetHelpFile((*f).into()))
                .collect(),
        );
        assert_eq!(word(&data, 0x14), 0x51);
        assert_eq!(word(&data, 0x3c), offset);
        let expected: Vec<u8> = strings
            .iter()
            .flat_map(|s| string_entry(s.as_bytes()))
            .collect();
        assert_eq!(segment(&data, STRINGS), expected);
    }
    let data = file(vec![]);
    assert_eq!([word(&data, 0x14), word(&data, 0x3c)], [0x41, -1]);
}

#[test]
fn an_alias_records_the_size_of_its_type() {
    let types = [
        (simple(3), 0),
        (pointer(simple(3)), 8),
        (array(pointer(simple(8))), 16),
        (local(0), 0),
        // The descriptor, the dimension count with its padding, and two bounds.
        (
            TypeDesc::FixedArray(Box::new(simple(3)), vec![(2, 0), (3, 1)]),
            28,
        ),
        (
            TypeDesc::FixedArray(Box::new(pointer(simple(3))), vec![(2, 0)]),
            28,
        ),
    ];
    let mut calls = vec![create("R", Kind::Record)];
    calls.extend(field(0, 0, "x", simple(3)));
    for (i, (ty, _)) in types.iter().enumerate() {
        calls.push(create(&format!("A{i}"), Kind::Alias));
        calls.push(on(i + 1, TypeCall::SetAlias(ty.clone())));
    }
    let data = file(calls);
    let infos = segment(&data, 0);
    let sizes: Vec<i32> = (1..=types.len())
        .map(|i| word(infos, 100 * i + 0x58))
        .collect();
    assert_eq!(sizes, types.map(|(_, size)| size));
}

/// A reference that gives the type's position in its library.
fn positioned(number: u16, kind: u8, file: i32, index: u32) -> Vec<u8> {
    words(&[
        i32::from(number) | i32::from(kind) << 24,
        file,
        index as i32,
    ])
}

fn at_position(mut ty: ImportedType, index: u32) -> ImportedType {
    ty.shape.index = index;
    ty
}

#[test]
fn a_type_without_a_guid_is_referred_to_by_position_each_time() {
    let ty = || at_position(imported(Guid([0; 16]), ImportedKind::Record), 7);
    let data = file(referring(vec![ty(), ty()]));
    assert_eq!(
        segment(&data, IMPORTS),
        [positioned(0, 1, 0, 7), positioned(1, 1, 0, 7)].concat()
    );
    // Only the library has a GUID entry.
    assert_eq!(segment(&data, GUIDS).len(), 24);
    assert_eq!(word(&data, 0x50), 2);
}

#[test]
fn a_type_whose_guid_is_taken_is_referred_to_by_position() {
    let shared = key(0x601, 0);
    let other_file = ImportedType {
        library: key(0x700, 0),
        ..at_position(imported(shared, ImportedKind::Enum), 3)
    };
    let own = key(0x602, 0);
    let of_library = library();
    let mut calls = referring(vec![
        imported(shared, ImportedKind::Enum),
        // The same GUID in another library.
        other_file.clone(),
        other_file,
        // The GUID of a type of this library, and of the library referred to.
        at_position(imported(own, ImportedKind::Class), 4),
        at_position(imported(of_library, ImportedKind::Class), 5),
        imported(shared, ImportedKind::Enum),
    ]);
    calls.insert(1, on(0, TypeCall::SetGuid(own)));
    let data = file(calls);
    assert_eq!(
        segment(&data, IMPORTS),
        [
            record(0, 0, 0, 48),
            positioned(1, 0, 24, 3),
            positioned(2, 0, 24, 3),
            positioned(3, 5, 0, 4),
            positioned(4, 5, 0, 5),
        ]
        .concat()
    );
}

#[test]
fn an_idispatch_reference_by_position_is_the_one_the_header_names() {
    let dispatch = guid(0x00020400_0000_0000_c000_000000000046);
    let mut calls = referring(vec![at_position(
        imported(dispatch, ImportedKind::Interface),
        4,
    )]);
    calls.insert(1, on(0, TypeCall::SetGuid(dispatch)));
    let data = file(calls);
    // The type of this library took the GUID first, so the header keeps it.
    assert_eq!(segment(&data, IMPORTS), positioned(0, 3, 0, 4));
    assert_eq!(word(&data, 0x4c), 0);
}
