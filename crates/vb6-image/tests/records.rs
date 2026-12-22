mod common;

use common::*;
use vb6_image::*;

fn t(i: usize) -> Option<Ref> {
    Some(to(TARGETS, i, 0))
}

#[test]
fn plain_records_are_copied_and_named() {
    let kinds = [CopyKind::Type1, CopyKind::Type2, CopyKind::Type3, CopyKind::Type4, CopyKind::Type8, CopyKind::Type15];
    for kind in kinds {
        let records = vec![copy("a", 4), record("b", Body::Copy { kind, data: numbered(8) })];
        let (out, events) = emit(false, records);
        assert_eq!(out, [vec![0; 4], numbered(8)].concat());
        assert_eq!(events, [define("a", 0, 0), define("b", 0, 4)]);
    }
}

#[test]
fn types_11_and_12_are_named_at_their_second_word() {
    for kind in [CopyKind::Type11, CopyKind::Type12] {
        let (out, events) = emit(false, vec![copy("a", 4), record("b", Body::Copy { kind, data: numbered(8) })]);
        assert_eq!(out.len(), 12);
        assert_eq!(events, [define("a", 0, 0), define("b", 0, 8)]);
    }
}

#[test]
fn unnamed_records_get_a_generated_symbol_and_long_names_are_cut() {
    let long = "n".repeat(200);
    let records = vec![Record { name: None, body: Body::Copy { kind: CopyKind::Type1, data: vec![0; 4] } }, copy(&long, 4)];
    let (_, events) = emit(false, records);
    assert_eq!(events, [Event::Unique((0, 0)), define(&"n".repeat(127), 0, 4)]);
}

#[test]
fn type_5_links_three_words_and_clears_them() {
    let body = Body::Type5 { data: numbered(20), links: [t(1), None, t(3)] };
    let (out, events) = emit(false, vec![record("r", body)]);
    assert_eq!(out, [&[1, 2, 3, 4][..], &[0; 12], &[17, 18, 19, 20]].concat());
    assert_eq!(events, [fixup(4, (1, 8)), fixup(12, (1, 24)), define("r", 0, 0)]);
}

#[test]
fn type_6_shares_one_cache_word() {
    let body = || Body::Type6 { data: numbered(12), link: t(2) };
    let mut sink = Recorder::default();
    let (arenas, first, _) = two_arenas(&mut sink, vec![record("s", body())]);
    let mut emitter = Emitter::new(false);
    let out = emitter.emit_arena(&mut sink, &arenas, first).unwrap();
    assert_eq!(out, [vec![0; 8], vec![9, 10, 11, 12]].concat());
    emitter.emit_arena(&mut sink, &arenas, first).unwrap();
    let uses = [fixup(0, (1, 16)), fixup(4, (BSS, 0)), define("s", BSS, 0)];
    assert_eq!(sink.events, [&uses[..1], &[Event::Reserve(4)], &uses[1..], &uses].concat());
}

#[test]
fn types_9_and_10_end_in_a_storage_word() {
    let body = Body::Type9 { data: numbered(12), links: [t(0), t(1)] };
    let (out, events) = emit(false, vec![record("r", body)]);
    assert_eq!(out, numbered(12));
    assert_eq!(events, [fixup(4, (1, 8)), fixup(0, (1, 0)), Event::Reserve(4), fixup(8, (BSS, 0)), define("r", 0, 0)]);

    let body = Body::Type10 { data: numbered(28), links: [t(1), t(2), t(3)] };
    let (out, events) = emit(false, vec![record("r", body)]);
    assert_eq!(out, numbered(28));
    assert_eq!(
        events,
        [fixup(0, (1, 8)), fixup(16, (1, 16)), fixup(20, (1, 24)), Event::Reserve(4), fixup(24, (BSS, 0)), define("r", 0, 0)]
    );
}

#[test]
fn type_21_names_its_storage_word() {
    for (native, name) in [(false, "r"), (true, "other")] {
        let body = || Body::Type21 { data: numbered(20), links: [t(0), None], native_name: Some("other".into()) };
        let (out, events) = emit(native, vec![record("r", body())]);
        assert_eq!(out, numbered(20));
        assert_eq!(events, [fixup(0, (1, 0)), Event::Reserve(4), fixup(16, (BSS, 0)), define(name, BSS, 0)]);
    }
}

#[test]
fn a_linked_declare_only_defines_import_symbols() {
    let body = Body::Declare(Declare::Static { dll: Some("kernel32".into()), function: "#12".into() });
    let (out, events) = emit(false, vec![record("___x", body), copy("after", 4)]);
    assert_eq!(out, [0; 4]);
    let dll = Some("kernel32".to_string());
    assert_eq!(
        events,
        [
            Event::ImportSymbol("___x".into(), dll.clone(), "#12".into()),
            Event::ImportSymbol("@__x".into(), dll, "#12".into()),
            define("after", 0, 0),
        ]
    );
    let unnamed = Record { name: None, body: Body::Declare(Declare::Static { dll: None, function: "f".into() }) };
    assert_eq!(emit_error(false, unnamed), "bad table record: a linked Declare needs its registered name");
}

#[test]
fn a_bound_declare_carries_its_stub() {
    let mut data = numbered(0x34);
    data[0x0A] = 2;
    let body = Body::Declare(Declare::Dynamic { data, library: t(0), function: t(1) });
    let (out, events) = emit(false, vec![copy("a", 4), record("d", body)]);
    let mut expected = vec![0; 8];
    expected.extend([9, 10, 6, 12, 0, 0, 0, 0]);
    expected.extend([17, 18, 19, 20, 21, 22, 23, 24]);
    expected.extend([0xA1, 0, 0, 0, 0, 0x0B, 0xC0, 0x74, 2, 0xFF, 0xE0, 0x68, 0, 0, 0, 0]);
    expected.extend([0xB8, 0, 0, 0, 0, 0xFF, 0xD0, 0xFF, 0xE0]);
    expected.extend([50, 51, 52]);
    assert_eq!(out, [vec![0; 4], expected].concat());
    assert_eq!(
        events,
        [
            define("a", 0, 0),
            fixup(4, (1, 0)),
            fixup(8, (1, 8)),
            Event::Reserve(12),
            fixup(16, (BSS, 0)),
            fixup(4 + 0x18 + 12, (0, 4)),
            fixup(4 + 0x18 + 1, (BSS, 8)),
            Event::Import((0, 4 + 0x18 + 17), None, "DllFunctionCall".into(), 0x12),
            define("d", 0, 4),
        ]
    );
    let linked = Body::Declare(Declare::Dynamic { data: vec![1; 0x34], library: None, function: None });
    assert_eq!(emit_error(false, record("d", linked)), "bad table record: a linked Declare has no stub");
}

#[test]
fn procedure_stubs() {
    let mut sink = Recorder::default();
    let code = sink.existing();
    let proc = ProcCode { section: code, code_len: 0x44 };
    let records = vec![
        record("p", Body::ProcStub { len: 16, proc }),
        record("m", Body::MethodStub { len: 24, proc, slot: 0x0305 }),
    ];
    let (arenas, first, _) = two_arenas(&mut sink, records);
    let out = Emitter::new(false).emit_arena(&mut sink, &arenas, first).unwrap();
    let mut expected = vec![0xBA, 0, 0, 0, 0, 0xB9, 0x0B, 0, 0xC0, 0x0F, 0xFF, 0xE1];
    expected.extend([0xB8, 5, 3, 0, 0, 0x66, 0x3D, 0x33, 0xC0, 0xBA, 0, 0, 0, 0, 0x68, 0xF3, 0x3D, 0xC0, 0x0F, 0xC3]);
    assert_eq!(out, expected);
    // Section 0 is the procedure's; the arena is section 1.
    let at = |offset| (1, offset);
    assert_eq!(
        sink.events,
        [
            Event::Fixup(at(1), (0, 0x44), 0x12),
            Event::Import(at(6), None, "ProcCallEngine".into(), 0x12),
            define("p", 1, 0),
            Event::Fixup(at(22), (0, 0x44), 0x12),
            Event::Import(at(27), None, "MethCallEngine".into(), 0x12),
            define("m", 1, 12),
        ]
    );
}

#[test]
fn compiled_code_needs_only_the_method_jump() {
    let mut sink = Recorder::default();
    let proc = ProcCode { section: sink.existing(), code_len: 0 };
    let records = vec![
        record("p", Body::ProcStub { len: 16, proc }),
        record("m", Body::MethodStub { len: 24, proc, slot: 3 }),
    ];
    let (arenas, first, _) = two_arenas(&mut sink, records);
    let out = Emitter::new(true).emit_arena(&mut sink, &arenas, first).unwrap();
    assert_eq!(out, [0x81, 0x6C, 0x24, 4, 2, 0, 0, 0, 0xE9, 0x2F, 0x89, 0x16, 0]);
    assert_eq!(sink.events, [Event::SymbolFixup((1, 9), "m".into(), 0x11)]);
    let unnamed = Record { name: None, body: Body::MethodStub { len: 24, proc, slot: 3 } };
    let error = Emitter::new(true)
        .emit_arena(&mut Recorder::default(), &{
            let mut arenas = Arenas::default();
            arenas.push(TypeArena { section: proc.section, records: vec![unnamed] });
            arenas
        }, ArenaId(0))
        .unwrap_err();
    assert_eq!(error.to_string(), "bad table record: a compiled method needs its registered name");
}

#[test]
fn types_without_content_are_only_named() {
    for kind in [14, 16, 22, 126] {
        let (out, events) = emit(false, vec![record("u", Body::Unemitted { kind, len: 8 }), copy("a", 4)]);
        assert_eq!(out, [0; 4]);
        assert_eq!(events, [define("u", 0, 0), define("a", 0, 0)]);
    }
    for kind in [0, 13, 15, 21, 127] {
        let body = Body::Unemitted { kind, len: 8 };
        assert_eq!(emit_error(false, record("u", body)), "bad table record: this record type has content");
    }
}

#[test]
fn short_records_are_refused() {
    let bodies = [
        Body::Type5 { data: vec![0; 12], links: [None; 3] },
        Body::Type6 { data: vec![0; 4], link: None },
        Body::Type9 { data: vec![0; 8], links: [None; 2] },
        Body::Type10 { data: vec![0; 24], links: [None; 3] },
        Body::Type21 { data: vec![0; 16], links: [None; 2], native_name: None },
        Body::Declare(Declare::Dynamic { data: vec![0; 0x30], library: None, function: None }),
    ];
    for body in bodies {
        assert_eq!(emit_error(false, record("r", body)), "bad table record: record data is too short for its type");
    }
}

#[test]
fn parameter_lists_are_cut_after_their_elements() {
    // Elements from 0x1E: a plain one (1 byte), one with a pointer (type 0x13) and an extended
    // one with a count (type 0x1C, flag 0x40).
    let mut data = vec![0xEE; 0x40];
    data[..4].copy_from_slice(&3u32.to_le_bytes());
    data[0x1E] = 0x01;
    data[0x1F] = 0x13; // ends on the word boundary after its pointer at 0x20: length 5
    data[0x24] = 0x5C;
    data[0x26..0x28].copy_from_slice(&1u16.to_le_bytes());
    // Extended: count at 0x26, pointer at ((0x24 + 6) & !3) + 8 = 0x30, ends at 0x34.
    let element_links = [(0x20, to(TARGETS, 1, 0)), (0x30, to(TARGETS, 2, 0))].into();
    let body = Body::Parameters(Parameters {
        data: data.clone(),
        link_04: t(0),
        array: vec![t(3), None, t(1)],
        link_14: t(2),
        link_18: None,
        element_links,
    });
    let (out, events) = emit(false, vec![record("p", body), copy("after", 4)]);
    assert_eq!(out, [&data[..0x34], &[0; 4]].concat());
    assert_eq!(
        events,
        [
            fixup(4, (1, 0)),
            Event::Section(1),
            Event::Data(2, vec![0; 12]),
            Event::Fixup((2, 0), (1, 24), 0x12),
            Event::Fixup((2, 8), (1, 8), 0x12),
            fixup(8, (2, 0)),
            fixup(0x14, (1, 16)),
            // The fixup positions are the word boundaries after the elements.
            fixup(0x20, (1, 8)),
            fixup(0x28, (1, 16)),
            define("p", 0, 0),
            define("after", 0, 0x34),
        ]
    );
}

#[test]
fn parameter_element_lengths() {
    // (first byte, count word, emitted length of a list with that single element)
    let cases = [
        (0x01u8, 0u16, 0x1F),
        (0x11, 0, 0x24),
        (0x14, 0, 0x24),
        (0x1D, 0, 0x24),
        (0x41, 0, 0x22),
        (0x41, 2, 0x34),
        (0x51, 0, 0x28),
    ];
    for (first, count, len) in cases {
        let mut data = vec![0; 0x60];
        data[0] = 1;
        data[0x1E] = first;
        data[0x20..0x22].copy_from_slice(&count.to_le_bytes());
        let body = Body::Parameters(Parameters {
            data,
            link_04: None,
            array: vec![None],
            link_14: None,
            link_18: None,
            element_links: Default::default(),
        });
        let (out, _) = emit(false, vec![record("p", body)]);
        assert_eq!(out.len(), len, "element {first:#x} count {count}");
    }
}

#[test]
fn parameter_list_errors() {
    let list = |data: Vec<u8>, array: usize| {
        let body = Body::Parameters(Parameters {
            data,
            link_04: None,
            array: vec![None; array],
            link_14: None,
            link_18: None,
            element_links: Default::default(),
        });
        emit_error(false, record("p", body))
    };
    let mut one = vec![0; 0x1E];
    one[0] = 1;
    assert_eq!(list(one.clone(), 0), "bad table record: parameter count and pointer array differ");
    assert_eq!(list(one, 1), "bad table record: type element runs past its record");
    assert_eq!(list(vec![0; 2], 0), "bad table record: record data is too short for its type");
}
