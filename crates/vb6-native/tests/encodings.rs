use vb6_native::stream::{extended, Stream};

fn written(write: impl FnOnce(&mut Stream)) -> Vec<u8> {
    let mut stream = Stream::default();
    write(&mut stream);
    stream.bytes().to_vec()
}

#[test]
fn plain_values() {
    assert_eq!(
        written(|s| {
            s.byte(1);
            s.word(0x0386);
            s.dword(0x0130_ba96);
            s.name(b"ab");
            s.raw(&[9, 8]);
        }),
        [1, 0x86, 0x03, 0x96, 0xba, 0x30, 0x01, b'a', b'b', 0, 9, 8]
    );
}

#[test]
fn numbers_of_symbols() {
    assert_eq!(written(|s| s.id(0x10)), [0x10, 0]);
    assert_eq!(written(|s| s.id(0x7fff)), [0xff, 0x7f]);
    assert_eq!(written(|s| s.id(0x8000)), [0x00, 0x80, 0x01, 0x00]);
    assert_eq!(written(|s| s.id(0x10_0100)), [0x00, 0x81, 0x20, 0x00]);
    // Negative values are not split.
    assert_eq!(written(|s| s.id(0x8000_0000)), [0x00, 0x00]);
}

#[test]
fn compact_values() {
    assert_eq!(written(|s| s.compact(0)), [0]);
    assert_eq!(written(|s| s.compact(0x7f)), [0x7f]);
    assert_eq!(written(|s| s.compact(0x80)), [0x80, 0x80, 0x00]);
    assert_eq!(written(|s| s.compact(0x1234)), [0x80, 0x34, 0x12]);
    assert_eq!(written(|s| s.compact(-1)), [0xff]);
}

#[test]
fn signed_values() {
    assert_eq!(written(|s| s.signed(0)), [0]);
    assert_eq!(written(|s| s.signed(0x7f)), [0x7f]);
    assert_eq!(written(|s| s.signed(0x80)), [0x80, 0x80, 0, 0, 0]);
    assert_eq!(written(|s| s.signed(-2)), [0x80, 0xfe, 0xff, 0xff, 0xff]);
}

#[test]
fn short_values() {
    assert_eq!(written(|s| s.short(0x7f)), [0x7f]);
    assert_eq!(written(|s| s.short(0x80)), [0x80, 0x80]);
    assert_eq!(written(|s| s.short(0x2043)), [0xa0, 0x43]);
}

#[test]
fn wide_constants() {
    assert_eq!(written(|s| s.wide(0x7f)), [0x7f]);
    assert_eq!(written(|s| s.wide(0x80)), [0x80, 0x80, 0, 0, 0, 0, 0, 0, 0]);
    assert_eq!(
        written(|s| s.wide(0x1_0000_0001)),
        [0x80, 1, 0, 0, 0, 1, 0, 0, 0]
    );
    assert_eq!(
        written(|s| s.wide(u64::MAX)),
        [0x80, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff]
    );
}

#[test]
fn positions_and_patching() {
    let mut stream = Stream::default();
    stream.byte(1);
    assert_eq!(stream.position(), 1);
    stream.dword(0xbeef_face);
    stream.byte(2);
    stream.patch_dword(1, 0x0403_0201);
    assert_eq!(stream.bytes(), [1, 1, 2, 3, 4, 2]);
}

#[test]
fn extended_doubles() {
    let form = |v: f64| extended(v);
    assert_eq!(form(0.0), [0; 10]);
    assert_eq!(form(-0.0), [0, 0, 0, 0, 0, 0, 0, 0, 0, 0x80]);
    assert_eq!(form(1.0), [0, 0, 0, 0, 0, 0, 0, 0x80, 0xff, 0x3f]);
    assert_eq!(form(-1.5), [0, 0, 0, 0, 0, 0, 0, 0xc0, 0xff, 0xbf]);
    assert_eq!(form(f64::INFINITY), [0, 0, 0, 0, 0, 0, 0, 0x80, 0xff, 0x7f]);
    assert_eq!(
        form(f64::from_bits(0x7ff0_0000_0000_0001)),
        [0, 8, 0, 0, 0, 0, 0, 0xc0, 0xff, 0x7f]
    );
    // The smallest subnormal is 2^-1074.
    assert_eq!(
        form(f64::from_bits(1)),
        [0, 0, 0, 0, 0, 0, 0, 0x80, 0xcd, 0x3b]
    );
}
