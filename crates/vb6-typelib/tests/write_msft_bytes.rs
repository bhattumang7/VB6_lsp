//! Every byte of one small library: an interface with one method, its class and an enum.

#[path = "write_msft_support/mod.rs"]
mod support;

use support::*;
use vb6_typelib::write::*;

fn calls() -> Vec<LibraryCall> {
    let mut method = sub(0x6003_0000);
    method.params = vec![element(pointer(simple(3)), 1)];
    let mut calls = vec![
        LibraryCall::SetCustomData(guid(0x77 << 96), 9782),
        LibraryCall::SetLocale(0),
        LibraryCall::SetName("Lib".into()),
        LibraryCall::SetDocString("Doc".into()),
        LibraryCall::SetVersion(1, 2),
        LibraryCall::SetGuid(guid(0x11 << 96)),
        LibraryCall::SetLibraryFlags(0),
        create("_C", Kind::Interface),
        create("C", Kind::CoClass),
        create("E", Kind::Enum),
        on(0, TypeCall::SetTypeFlags(0x1d0)),
        on(0, TypeCall::SetGuid(guid(0x200 << 96))),
        on(
            0,
            TypeCall::AddImplementedType {
                index: 0,
                ty: TypeRef::Dispatch,
            },
        ),
    ];
    calls.extend(add(0, 0, method, &["F", "n"]));
    calls.extend([
        on(0, TypeCall::LayOut),
        on(1, TypeCall::SetGuid(guid(0x100 << 96))),
        on(1, TypeCall::SetTypeFlags(2)),
        on(
            1,
            TypeCall::AddImplementedType {
                index: 0,
                ty: TypeRef::Local(0),
            },
        ),
        on(1, TypeCall::SetImplementedTypeFlags { index: 0, flags: 1 }),
        on(1, TypeCall::LayOut),
    ]);
    calls.extend(constant(2, 0, "A", -1));
    calls.push(on(
        2,
        TypeCall::SetVariableDocString {
            index: 0,
            text: "A".into(),
        },
    ));
    calls.push(on(2, TypeCall::LayOut));
    calls
}

#[derive(Default)]
struct Bytes(Vec<u8>);

impl Bytes {
    fn ints(&mut self, values: &[i64]) {
        for &v in values {
            assert!((i64::from(i32::MIN)..=i64::from(u32::MAX)).contains(&v));
            self.0.extend((v as u32).to_le_bytes());
        }
    }

    fn raw(&mut self, bytes: &[u8]) {
        self.0.extend_from_slice(bytes);
    }

    /// A GUID whose only non-zero bytes are those given.
    fn guid(&mut self, set: &[(usize, u8)]) {
        let mut guid = [0; 16];
        for &(at, byte) in set {
            guid[at] = byte;
        }
        self.raw(&guid);
    }

    fn name(&mut self, hreftype: i64, next: i64, length: u8, flags: u8, hash: u16, text: &[u8; 4]) {
        self.ints(&[hreftype, next]);
        self.raw(&[length, flags]);
        self.raw(&hash.to_le_bytes());
        self.raw(text);
    }

    fn at(&self, offset: usize) {
        assert_eq!(self.0.len(), offset);
    }
}

fn expected() -> Vec<u8> {
    let mut b = Bytes::default();

    // Header: magic, version, library GUID, locale pair, platform flags, library version and
    // flags, type count.
    b.raw(b"MSFT");
    b.ints(&[0x0001_0002, 24, 0x409, 0, 0x41, 0x0002_0001, 0, 3]);
    // Documentation string, its context, help context; name count, characters and library name;
    // help file, custom data.
    b.ints(&[0, 0, 0, 7, 10, 0, -1, 0]);
    // Hash table sizes, the reference to IDispatch, imported type count.
    b.ints(&[0x20, 0x80, 1, 1]);
    b.at(0x54);

    // Where each type description is.
    b.ints(&[0, 0x64, 0xc8]);

    // The segment directory: offset, length and two constants.
    for (offset, length) in [
        (336, 300),  // type descriptions
        (924, 12),   // imported types
        (936, 28),   // imported libraries
        (908, 16),   // implemented types
        (636, 128),  // GUID hash
        (764, 144),  // GUIDs
        (964, 512),  // name hash
        (1476, 112), // names
        (1588, 16),  // strings
        (1604, 8),   // type descriptors
        (-1, 0),     // array descriptors
        (1612, 8),   // stored values
        (1620, 12),  // custom data directory
        (-1, 0),
        (-1, 0),
    ] {
        b.ints(&[offset, length, -1, 0x0f]);
    }
    b.at(336);

    // `_C`: a dual interface, so stored as dispatch and marked, laid out, packing and alignment
    // 4, type 0.
    b.ints(&[0x2134, 1632, 0, 0, 3, 0, 1, 0, 0, 0, 0]);
    // GUID, flags (dispatchable added), name, version, documentation, contexts, custom data.
    b.ints(&[96, 0x11d0, 16, 0, -1, 0, 0, -1]);
    // One base and eight slots; size; the base; 7 methods and 2 interfaces inherited.
    b.ints(&[0x0020_0001, 4, 1, 0x0007_0002, 0, -1]);
    // `C`: the class.
    b.ints(&[0x0001_2125, 1684, 0, 0, 3, 0, 0, 0, 0, 0, 0]);
    b.ints(&[120, 2, 32, 0, -1, 0, 0, -1]);
    b.ints(&[0x0000_0001, 4, 0, 0, 0, -1]);
    // `E`: the enum, with one variable and no GUID.
    b.ints(&[0x0002_2120, 1684, 0, 0, 3, 0, 0x0001_0000, 0, 0, 0, 0]);
    b.ints(&[-1, 0, 48, 0, -1, 0, 0, -1]);
    b.ints(&[0, 4, -1, 0, 0, -1]);
    b.at(636);

    // GUID hash buckets: the XOR of a GUID's eight words, modulo 32.
    let mut buckets = [-1i64; 32];
    for (bucket, entry) in [(0, 120), (2, 72), (17, 24), (18, 48), (23, 0)] {
        buckets[bucket] = entry;
    }
    b.ints(&buckets);
    b.at(764);

    // GUIDs, each with its owner and the next in its bucket.
    b.guid(&[(0, 0x77)]); // custom data
    b.ints(&[-1, -1]);
    b.guid(&[(0, 0x11)]); // the library
    b.ints(&[-2, -1]);
    b.guid(&[(0, 0x30), (1, 0x04), (2, 0x02), (8, 0xc0), (15, 0x46)]); // OLE automation
    b.ints(&[2, -1]);
    b.guid(&[(1, 0x04), (2, 0x02), (8, 0xc0), (15, 0x46)]); // IDispatch
    b.ints(&[1, -1]);
    b.guid(&[(1, 0x02)]); // `_C`
    b.ints(&[0, -1]);
    b.guid(&[(1, 0x01)]); // `C`, in the same bucket as `_C`
    b.ints(&[0x64, 96]);
    b.at(908);

    // `C` implements type 0 as its default; no custom data, no more.
    b.ints(&[0, 1, -1, -1]);
    // IDispatch: record 0, found by GUID, an interface; its library; its GUID.
    b.ints(&[0x0301_0000, 0, 72]);
    // The library: GUID, locale, version 2.0, length of the file name, the name.
    b.ints(&[48, 0, 0x0000_0002]);
    b.raw(&[11 * 4 + 1, 0]);
    b.raw(b"stdole2.tlb");
    b.raw(&[0x57; 3]);
    b.at(964);

    // Name hash buckets.
    let mut buckets = [-1i64; 128];
    for (bucket, entry) in [
        (1, 0),
        (83, 16),
        (88, 96),
        (90, 32),
        (92, 48),
        (93, 64),
        (101, 80),
    ] {
        buckets[bucket] = entry;
    }
    b.ints(&buckets);
    b.at(1476);

    // Names: owner, next in bucket, length, flags, hash, text.
    b.name(-1, -1, 3, 0, 0xae81, b"Lib\x57");
    b.name(0, -1, 2, 0x38, 0x60d3, b"_C\x57\x57");
    b.name(0x64, -1, 1, 0x38, 0x105a, b"C\x57\x57\x57");
    b.name(0xc8, -1, 1, 0x38, 0x105c, b"E\x57\x57\x57");
    b.name(0, -1, 1, 0, 0x105d, b"F\x57\x57\x57");
    b.name(-1, -1, 1, 0, 0x1065, b"n\x57\x57\x57");
    // A constant, and the only variable of its name.
    b.name(0xc8, -1, 1, 0x30, 0x1058, b"A\x57\x57\x57");
    b.at(1588);

    // Strings: length, text, filled to at least eight bytes.
    b.raw(b"\x03\x00Doc\x57\x57\x57");
    b.raw(b"\x01\x00A\x57\x57\x57\x57\x57");
    // A pointer to a Long: pointer, whose target's word is Long by reference; then the target.
    b.ints(&[0x4003_001a, 0x8003_0003]);
    // The constant -1: its variant type and value.
    b.raw(&[3, 0, 0xff, 0xff, 0xff, 0xff, 0x57, 0x57]);
    // The library's custom data: the GUID, 9782 held in the field itself, no more.
    b.ints(&[0, 0x8c00_0000 + 9782, -1]);
    b.at(1632);

    // `_C`'s members: size of the records, then the one function record of 36 bytes.
    b.ints(&[36, 36]);
    // HRESULT, no flags.
    b.ints(&[0x8019_0019, 0]);
    // Offset 28 as chosen; 76 bytes rebuilt (52, one parameter of 16, one pointer of 8).
    b.ints(&[29 | 76 << 16]);
    // Pure virtual method, standard call; one parameter, none optional.
    b.ints(&[0x409, 1]);
    // The parameter: type, name, in.
    b.ints(&[0, 80, 1]);
    // Member id, name, record offset.
    b.ints(&[0x6003_0000, 64, 0]);
    b.at(1684);

    // `E`'s members: one variable record of 28 bytes.
    b.ints(&[28, 28]);
    // An int; no flags; a constant of 52 rebuilt bytes; its value's offset.
    b.ints(&[0x8003_0016, 0, 2 | 52 << 16, 0]);
    // Help context and documentation string.
    b.ints(&[0, 8]);
    b.ints(&[0x4000_0000, 96, 0]);
    b.at(1728);
    b.0
}

#[test]
fn every_byte_of_a_small_library() {
    let (actual, expected) = (file(calls()), expected());
    for (at, (a, e)) in actual.chunks(4).zip(expected.chunks(4)).enumerate() {
        assert_eq!(a, e, "at byte {}", at * 4);
    }
    assert_eq!(actual, expected);
}
