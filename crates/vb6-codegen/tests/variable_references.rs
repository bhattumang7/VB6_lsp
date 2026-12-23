//! The load, store, address and release forms of a variable reference, for
//! every storage class and variable type.

use vb6_codegen::{Emitter, NodeArena, RefDescriptor};

const BYTE: i32 = 5;
const INTEGER: i32 = 6;
const LONG: i32 = 8;
const SINGLE: i32 = 10;
const DOUBLE: i32 = 11;
const DATE: i32 = 12;
const CURRENCY: i32 = 13;
const VARIANT: i32 = 15;
const STRING: i32 = 16;
const FIXED_STRING: i32 = 17;
const RECORD: i32 = 18;
const OBJECT: i32 = 22;

const RAW: i32 = 1;
const VALUE: i32 = 2;
const COERCE: i32 = 3;
const STORE: i32 = 4;
const ADDRESS: i32 = 5;
const RELEASE: i32 = 6;

fn emit(desc: &RefDescriptor, op: i32, flags: u32, ty: i32) -> Vec<u8> {
    let arena = NodeArena::new();
    let mut emitter = Emitter::new(&arena);
    emitter.emit_reference(desc, op, flags, ty);
    emitter.into_bytes()
}

fn storage(kind: i32) -> RefDescriptor {
    RefDescriptor {
        kind,
        operand: 0xfff8,
        word6: 0x0010,
        ..RefDescriptor::default()
    }
}

/// A local at frame offset -8.
fn local(op: i32, flags: u32, ty: i32) -> Vec<u8> {
    emit(&storage(1), op, flags, ty)
}

fn with_offset(opcode: &[u8]) -> Vec<u8> {
    [opcode, &[0xf8, 0xff]].concat()
}

#[test]
fn a_local_is_loaded_as_stored_bytes_or_as_an_operand() {
    let cases: [(i32, &[u8], &[u8]); 12] = [
        (BYTE, &[0xfc, 0xe0], &[0xfc, 0xe0]),
        (INTEGER, &[0x6b], &[0x6b]),
        (LONG, &[0x6c], &[0x6c]),
        (SINGLE, &[0x6c], &[0x6e]),
        (DOUBLE, &[0x6d], &[0x6f]),
        (DATE, &[0x6d], &[0x6f]),
        (CURRENCY, &[0x6d], &[0x6d]),
        (VARIANT, &[0x04], &[0x04]),
        (STRING, &[0x6c], &[0x6c]),
        (OBJECT, &[0x6c], &[0x6c]),
        // Records and fixed-length strings are only reached by address.
        (RECORD, &[0x04], &[0x04]),
        (FIXED_STRING, &[0x04], &[0x04]),
    ];
    for (ty, raw, value) in cases {
        assert_eq!(local(RAW, 0, ty), with_offset(raw), "stored bytes of type {ty}");
        assert_eq!(local(VALUE, 0, ty), with_offset(value), "value of type {ty}");
        assert_eq!(local(ADDRESS, 0, ty), with_offset(&[0x04]), "address of type {ty}");
        assert_eq!(local(RELEASE, 0, ty), with_offset(&[0x08]), "release of type {ty}");
    }
}

#[test]
fn a_coercion_reference_has_its_own_variant_form() {
    assert_eq!(local(COERCE, 0, LONG), with_offset(&[0x6c]));
    assert_eq!(local(COERCE, 0, SINGLE), with_offset(&[0x6c]));
    assert_eq!(local(COERCE, 0, VARIANT), with_offset(&[0xfc, 0xed]));
    assert_eq!(local(COERCE, 0x1000, LONG), with_offset(&[0xfc, 0xb3]));
    assert_eq!(local(COERCE, 0x3000, LONG), with_offset(&[0xfc, 0xb4]));
    // A record is coerced through its address.
    assert_eq!(local(COERCE, 0, RECORD), with_offset(&[0x04]));
}

#[test]
fn flagged_loads_and_addresses() {
    for op in [RAW, VALUE] {
        assert_eq!(local(op, 0x1000, LONG), with_offset(&[0xfc, 0xb2]));
        assert_eq!(local(op, 0x4000, STRING), with_offset(&[0x3e]));
        assert_eq!(local(op, 0x4000, LONG), with_offset(&[0x51]));
    }
    assert_eq!(local(ADDRESS, 0x1000, LONG), with_offset(&[0xfc, 0xb2]));
    // Any other operation emits the first opcode of the storage class.
    assert_eq!(local(7, 0, LONG), with_offset(&[0xfc, 0xe0]));
}

#[test]
fn a_local_store_by_type() {
    let cases: [(i32, &[u8]); 10] = [
        (BYTE, &[0xfc, 0xf0]),
        (INTEGER, &[0x70]),
        (LONG, &[0x71]),
        (SINGLE, &[0x71]),
        (DOUBLE, &[0x72]),
        (CURRENCY, &[0x72]),
        (VARIANT, &[0xfc, 0xf6]),
        (STRING, &[0x31]),
        (OBJECT, &[0xfc, 0xf8]),
        (FIXED_STRING, &[0xfc, 0xfe]),
    ];
    for (ty, opcode) in cases {
        assert_eq!(local(STORE, 0, ty), with_offset(opcode), "type {ty}");
    }
}

#[test]
fn store_flags_select_the_store() {
    // Floating-point values.
    assert_eq!(local(STORE, 0x80, SINGLE), with_offset(&[0x73]));
    assert_eq!(local(STORE, 0x80, DOUBLE), with_offset(&[0x74]));
    // Copies.
    assert_eq!(local(STORE, 0x1000, STRING), with_offset(&[0x43]));
    assert_eq!(local(STORE, 0x1000, VARIANT), with_offset(&[0xfd, 0x00]));
    assert_eq!(local(STORE, 0x1000, LONG), with_offset(&[0x71]));
    assert_eq!(local(STORE, 0x20, LONG), with_offset(&[0xfc, 0xb5]));
    assert_eq!(local(STORE, 0x1020, LONG), with_offset(&[0xfc, 0xb6]));
    assert_eq!(local(STORE, 0x200, LONG), with_offset(&[0xff, 0x09]));
    assert_eq!(local(STORE, 0x200, VARIANT), with_offset(&[0x4e]));
    assert_eq!(local(STORE, 0x400, LONG), with_offset(&[0xfe, 0xf7]));
    assert_eq!(local(STORE, 0x800, LONG), with_offset(&[0xff, 0x39]));
    // Converting stores.
    assert_eq!(local(STORE, 0x8000, LONG), with_offset(&[0x70]));
    assert_eq!(local(STORE, 0x8020, LONG), with_offset(&[0xfc, 0xb7]));
    assert_eq!(local(STORE, 0x8820, LONG), with_offset(&[0xfc, 0xb9]));
}

#[test]
fn a_local_store_that_keeps_the_value() {
    let kept = |first: &[u8], reload: &[u8]| [with_offset(first), with_offset(reload)].concat();
    assert_eq!(local(STORE, 0x40, LONG), kept(&[0x71], &[0x6c]));
    assert_eq!(local(STORE, 0x1040, VARIANT), kept(&[0xfd, 0x00], &[0x04]));
    assert_eq!(local(STORE, 0x1040, STRING), kept(&[0x43], &[0x6c]));
    assert_eq!(local(STORE, 0x40, VARIANT), with_offset(&[0xfd, 0x63]));
    assert_eq!(local(STORE, 0x40, STRING), with_offset(&[0x23]));
    assert_eq!(local(STORE, 0x40, OBJECT), with_offset(&[0xfd, 0x9c]));
    assert_eq!(local(STORE, 0x40, DOUBLE), with_offset(&[0x72]));
    // Only a local has these forms.
    assert_eq!(emit(&storage(2), STORE, 0x40, LONG), with_offset(&[0x85]));
}

#[test]
fn a_by_reference_parameter() {
    let param = storage(2);
    assert_eq!(emit(&param, RAW, 0, LONG), with_offset(&[0x80]));
    assert_eq!(emit(&param, VALUE, 0, SINGLE), with_offset(&[0x82]));
    assert_eq!(emit(&param, STORE, 0, LONG), with_offset(&[0x85]));
    assert_eq!(emit(&param, ADDRESS, 0, LONG), with_offset(&[0x6c]));
    assert_eq!(emit(&param, RELEASE, 0, LONG), with_offset(&[0x48]));
    // A described slot passes the size of its contents as well.
    let described = RefDescriptor {
        word6: 1,
        word8: 0x0014,
        ..storage(2)
    };
    assert_eq!(emit(&described, VALUE, 0, LONG), [0x80, 0xf8, 0xff, 0x14, 0x00]);
}

#[test]
fn a_static_local() {
    let fixed = storage(3);
    assert_eq!(emit(&fixed, VALUE, 0, LONG), [0x8a, 0x10, 0x00]);
    assert_eq!(emit(&fixed, STORE, 0, LONG), [0x8f, 0x10, 0x00]);
    assert_eq!(emit(&fixed, ADDRESS, 0, VARIANT), [0x06, 0x10, 0x00]);
    assert_eq!(emit(&fixed, RELEASE, 0, LONG), [0x58, 0x10, 0x00]);
}

#[test]
fn a_variable_of_this_module() {
    let own = RefDescriptor {
        operand: 0x0002,
        second: 0x0034,
        ..storage(4)
    };
    assert_eq!(emit(&own, VALUE, 0, LONG), [0x94, 0x02, 0x00, 0x34, 0x00]);
    assert_eq!(emit(&own, STORE, 0, LONG), [0x99, 0x02, 0x00, 0x34, 0x00]);
    assert_eq!(emit(&own, ADDRESS, 0, LONG), [0x07, 0x02, 0x00, 0x34, 0x00]);
}

#[test]
fn a_variable_of_another_module() {
    let import = storage(5);
    assert_eq!(emit(&import, VALUE, 0, LONG), [0x76, 0x10, 0x00]);
    assert_eq!(emit(&import, STORE, 0, LONG), [0x7b, 0x10, 0x00]);
    assert_eq!(emit(&import, ADDRESS, 0, LONG), [0x05, 0x10, 0x00]);
}

#[test]
fn releasing_through_a_reference_releases_what_it_holds_too() {
    for (kind, first) in [(5, vec![0x22]), (7, vec![0xfd, 0x4b]), (0xa, vec![0x41])] {
        let owning = RefDescriptor {
            kind,
            operand: 0x0010,
            word6: if kind == 7 { 0 } else { 0x0011 },
            word8: 0x0010,
            flags1: 4,
            ..RefDescriptor::default()
        };
        let operand: &[u8] = if kind == 5 { &[0x11, 0x00] } else { &[0x10, 0x00] };
        let expected = [&first[..], operand, &[0x58, 0x00, 0x00]].concat();
        assert_eq!(emit(&owning, RELEASE, 0, LONG), expected, "kind {kind}");
    }
    // Other storage kinds release only themselves.
    let local_owner = RefDescriptor {
        flags1: 4,
        ..storage(1)
    };
    assert_eq!(emit(&local_owner, RELEASE, 0, LONG), with_offset(&[0x08]));
}

#[test]
fn the_remaining_storage_kinds() {
    assert_eq!(emit(&storage(6), VALUE, 0, LONG), with_offset(&[0xfe, 0xd2]));
    assert_eq!(emit(&storage(7), VALUE, 0, LONG), with_offset(&[0xfd, 0x42]));
    let described = RefDescriptor {
        word6: 1,
        word8: 0x0014,
        ..storage(7)
    };
    assert_eq!(
        emit(&described, VALUE, 0, LONG),
        [0xfd, 0x42, 0xf8, 0xff, 0x14, 0x00]
    );
    let member = RefDescriptor {
        word6: 1,
        word8: 0x0066,
        ..storage(0xa)
    };
    assert_eq!(emit(&member, VALUE, 0, LONG), [0x9e, 0x66, 0x00]);
    // Without a member of its own there is no operand.
    let bare = RefDescriptor {
        word6: 0,
        ..storage(0xa)
    };
    assert_eq!(emit(&bare, VALUE, 0, LONG), [0x9e]);
}

#[test]
fn record_references_held_as_objects_and_arrays() {
    let object = RefDescriptor {
        dynamic_array: true,
        ..storage(1)
    };
    assert_eq!(emit(&object, VALUE, 0, RECORD), with_offset(&[0x6c]));
    let array = RefDescriptor {
        array_of_records: true,
        word8: 0x0020,
        ..storage(1)
    };
    // Type code 23 is the record pointer itself.
    assert_eq!(
        emit(&array, VALUE, 0x4000, 23),
        [0xff, 0x38, 0xf8, 0xff, 0x20, 0x00]
    );
    assert_eq!(emit(&storage(1), VALUE, 0x4000, 23), with_offset(&[0x51]));
}
