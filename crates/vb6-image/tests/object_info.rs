//! The object information record and its optional part.

mod common;

use common::*;
use vb6_image::*;

fn t(i: usize) -> Option<Ref> {
    Some(to(TARGETS, i, 0))
}

fn put(data: &mut [u8], at: usize, value: u16) {
    data[at..at + 2].copy_from_slice(&value.to_le_bytes());
}

const TABLE: ArenaId = ArenaId(2);
const POOL: ArenaId = ArenaId(3);
/// The section of the procedures, after the four arenas.
const CODE: usize = 4;

fn header(len: usize, counts: &[(usize, u16)]) -> Vec<u8> {
    let mut data = vec![0xAB; len];
    for field in [0x20, 0x28, 0x38, 0x48, 0x50, 0x58, 0x60, 0x62] {
        if field < len {
            put(&mut data, field, 0);
        }
    }
    for &(field, value) in counts {
        put(&mut data, field, value);
    }
    data
}

fn info(data: Vec<u8>) -> ObjectInfo {
    ObjectInfo {
        data,
        table: None,
        private_object: None,
        object: to(TABLE, 0, 0x54),
        data_base: 0x500,
        methods: None,
        constants: vec![],
        optional: None,
    }
}

fn optional() -> OptionalInfo {
    OptionalInfo {
        link_3c: None,
        list_44: vec![],
        interfaces: vec![],
        source_interfaces: vec![],
        resource_name: "C1".into(),
        controls: vec![],
        event_links: vec![],
        event_link_name: Some("ev".into()),
        data_symbol: BssSymbol { offset: 0x600, name: Some("obj".into()) },
    }
}

/// Emits `info` with the targets of section 1, the object table of section 2 and, in section 3,
/// a pool of records for constants and identifiers.
fn run(native: bool, info: ObjectInfo, flags: u32) -> Result<(Vec<u8>, Vec<Event>), String> {
    let mut sink = Recorder::default();
    let records = vec![record("i", Body::ObjectInfo(Box::new(info)))];
    let (mut arenas, first, _) = two_arenas(&mut sink, records);
    let section = sink.existing();
    let storage = (flags & 2 == 0)
        .then_some(ObjectStorage { public: BssSymbol { offset: 0, name: None }, statics: None });
    let object = ObjectDescriptor { flags, storage, ..Default::default() };
    let table = ObjectTable { objects: vec![object], ..Default::default() };
    arenas.push(TypeArena { section, records: vec![record("o", Body::ObjectTable(table))] });
    let section = sink.existing();
    let code = sink.existing();
    let proc = ProcCode { section: code, code_len: 0x40 };
    let pool = vec![
        record("stub", Body::ProcStub { len: 16, proc }),
        record("decl", Body::Declare(Declare::Static { dll: Some("user32".into()), function: "Beep".into() })),
        record("six", Body::Type6 { data: vec![0; 8], link: None }),
        record("ext", Body::Type21 { data: vec![0; 20], links: [None; 2], native_name: None }),
        record("pair", Body::Copy { kind: CopyKind::Type11, data: vec![0; 8] }),
        record("dyn", Body::Declare(Declare::Dynamic { data: vec![0; 0x34], library: None, function: None })),
        record("guid", Body::Copy { kind: CopyKind::Type1, data: numbered(16) }),
    ];
    arenas.push(TypeArena { section, records: pool });
    let out = Emitter::new(native).emit_arena(&mut sink, &arenas, first).map_err(|e| e.to_string())?;
    Ok((out, sink.events))
}

fn link(at: u32, target: At) -> Event {
    fixup(at, target)
}

#[test]
fn every_kind_of_constant_and_the_method_table() {
    for native in [false, true] {
        let data = header(0x38, &[(0x20, 2), (0x28, 8)]);
        let mut object = info(data.clone());
        object.table = t(1);
        object.private_object = t(2);
        let mut sink = Recorder::default();
        // Sections are numbered in the order they are made, so this one matches `CODE`.
        for _ in 0..CODE {
            sink.existing();
        }
        let code = sink.existing();
        object.methods = Some(vec![Some(ProcCode { section: code, code_len: 0x40 }), None]);
        object.constants = vec![
            Constant::Record(to(TARGETS, 0, 0)),
            Constant::Storage(0x90),
            Constant::Record(to(POOL, 0, 0)),
            Constant::Record(to(POOL, 1, 0)),
            Constant::Record(to(POOL, 2, 0)),
            Constant::Record(to(POOL, 3, 0)),
            Constant::Record(to(POOL, 4, 0)),
            Constant::Record(to(POOL, 5, 0)),
        ];
        let (out, events) = run(native, object, 0).unwrap();

        let mut expected = data;
        expected[4..0x0C].fill(0);
        expected[0x0C..0x14].fill(0xFF);
        expected[4..8].fill(0);
        expected[0x1C..0x20].fill(0);
        expected[0x34..0x38].fill(0);
        expected.resize(0x38 + 32 + 8, 0);
        assert_eq!(out, expected);

        // The pool: stub (12 bytes in p-code), Declare (none), 8, 20, 8 and 0x34 bytes.
        let stub = if native { 0 } else { 12 };
        let mut wanted = vec![
            link(4, (1, 8)),
            link(0x0C, (1, 16)),
            link(0x18, (2, 0x54)),
            link(0x1C, (BSS, 0x500)),
            link(0x34, (0, 0x38)),
            link(0x38, (1, 0)),
            link(0x3C, (BSS, 0x90)),
        ];
        if !native {
            wanted.push(link(0x40, (3, 0)));
        }
        wanted.extend([
            Event::Import((0, 0x44), Some("user32".into()), "Beep".into(), 0x12),
            Event::Reserve(4),
            link(0x48, (BSS, 0)),
            Event::Reserve(4),
            link(0x4C, (BSS, 4)),
            link(0x50, (3, stub + 8 + 20 + 4)),
            link(0x54, (3, stub + 8 + 20 + 8 + 0x18)),
            link(0x24, (0, 0x58)),
            link(0x58, (CODE, 0x40)),
            define("i", 0, 0),
        ]);
        assert_eq!(events, wanted, "native {native}");
    }
}

fn control(flags: u8, events: Vec<Option<Ref>>, table: Vec<u8>) -> Control {
    let mut data = [0xCD; 0x28];
    data[0] = flags;
    put(&mut data, 2, events.len() as u16);
    put(&mut data, 0x10, table.len() as u16 / 8);
    Control { data, guid: None, table, name: None, events }
}

fn handlers(at: u32, names: &[&str]) -> Vec<Event> {
    (0u32..).zip(names).map(|(i, name)| Event::Import((0, at + 4 * i), None, (*name).into(), 0x12)).collect()
}

#[test]
fn the_optional_part_with_controls_and_identifier_resources() {
    let counts = [(0x20, 1), (0x28, 1), (0x38, 1), (0x48, 1), (0x50, 1), (0x58, 2), (0x60, 1), (0x62, 2)];
    let data = header(0x78, &counts);
    let mut first = control(0x08, vec![t(1)], numbered(8));
    first.guid = t(3);
    first.name = t(0);
    let second = control(0x10, vec![], vec![]);
    let mut part = optional();
    part.link_3c = t(0);
    part.list_44 = vec![t(1)];
    part.interfaces = vec![Some(to(POOL, 6, 0))];
    part.source_interfaces = vec![Some(to(POOL, 6, 0))];
    part.event_links = vec![t(2)];
    part.controls = vec![control(0x08, vec![t(1)], numbered(8)), control(0x10, vec![], vec![])];
    part.controls[0].guid = first.guid;
    part.controls[0].name = first.name;
    let mut object = info(data.clone());
    object.methods = Some(vec![None]);
    object.constants = vec![Constant::Storage(0x90)];
    object.optional = Some(part);
    let (out, events) = run(false, object, 0x802).unwrap();

    let mut expected = data;
    expected[4..0x0C].fill(0);
    expected[0x0C..0x14].fill(0xFF);
    expected[4..8].fill(0);
    expected[0x1C..0x20].fill(0);
    expected[0x34..0x38].fill(0);
    for field in [0x44, 0x54, 0x5C] {
        expected[field..field + 4].fill(0);
    }
    expected.resize(0x12C, 0);
    for (at, item) in [(0x8C, &first), (0xB4, &second)] {
        expected[at..at + 0x28].copy_from_slice(&item.data);
        expected[at + 8..at + 0x0C].fill(0);
        expected[at + 0x14..at + 0x1C].fill(0);
    }
    expected[0xE0..0xE8].copy_from_slice(&numbered(8));
    assert_eq!(out, expected);

    let resource = [&[0x10, 0, 0, 0][..], &numbered(16)].concat();
    let guid = 12 + 8 + 20 + 8 + 0x34;
    let mut wanted = vec![
        link(0x18, (2, 0x54)),
        link(0x1C, (BSS, 0x500)),
        link(0x34, (0, 0x78)),
        link(0x78, (BSS, 0x90)),
        link(0x24, (0, 0x7C)),
        link(0x3C, (1, 0)),
        link(0x44, (0, 0x80)),
        link(0x54, (0, 0x84)),
        link(0x4C, (0, 0x88)),
        link(0x5C, (0, 0x8C)),
        link(0x68, (0, 0xDC)),
        Event::Reserve(10 * 4 + 0x0C),
        link(0x6C, (BSS, 0)),
        define("ev", BSS, 0x0C),
        link(0x80, (1, 8)),
        link(0x84, (3, guid)),
        Event::Resource("_IID_C1".into(), resource.clone()),
        link(0x88, (3, guid)),
        Event::Resource("_SRCIID_C1".into(), resource),
        // The first control: identifier, table, sink and name.
        link(0x94, (1, 24)),
        link(0xA0, (0, 0xE0)),
        link(0xA4, (0, 0xE8)),
        link(0xAC, (1, 0)),
        link(0xEC, (0, 0x8C)),
        link(0xF0, (0, 0)),
    ];
    wanted.extend(handlers(
        0xF4,
        &[
            "EVENT_SINK_QueryInterface",
            "EVENT_SINK_AddRef",
            "EVENT_SINK_Release",
            "Zombie_GetTypeInfoCount",
            "Zombie_GetTypeInfo",
            "EVENT_SINK_GetIDsOfNames",
            "EVENT_SINK_Invoke",
        ],
    ));
    wanted.extend([link(0x110, (1, 8)), link(0xCC, (0, 0x114)), link(0x118, (0, 0xB4)), link(0x11C, (0, 0))]);
    wanted.extend(handlers(0x120, &["EVENT_SINK_QueryInterface", "EVENT_SINK2_AddRef", "EVENT_SINK2_Release"]));
    wanted.extend([link(0xDC, (1, 16)), define("obj", BSS, 0x600), define("i", 0, 0)]);
    assert_eq!(events, wanted);
}

#[test]
fn identifier_resources_need_the_descriptor_flag() {
    let mut part = optional();
    part.interfaces = vec![None];
    let mut object = info(header(0x78, &[(0x48, 1)]));
    object.optional = Some(part);
    let (_, events) = run(false, object, 2).unwrap();
    assert!(!events.iter().any(|e| matches!(e, Event::Resource(..))));
}

/// One control and a method count without a method table.
fn gapped(methods: u16) -> ObjectInfo {
    let mut object = info(header(0x78, &[(0x20, methods), (0x58, 1)]));
    let mut part = optional();
    part.controls = vec![control(0, vec![], vec![])];
    object.optional = Some(part);
    object
}

#[test]
fn without_a_method_table_the_counted_methods_shift_the_data() {
    let data = header(0x78, &[(0x20, 1), (0x58, 1)]);
    let (out, events) = run(false, gapped(1), 2).unwrap();
    // The pointers lead to 0x78 and 0xA0; the data lands four bytes earlier.
    let mut expected = data;
    expected.resize(0xB8, 0);
    expected[0x74..0x9C].copy_from_slice(&control(0, vec![], vec![]).data);
    expected[0x7C..0x80].fill(0);
    expected[0x88..0x90].fill(0);
    expected[4..0x0C].fill(0);
    expected[0x0C..0x14].fill(0xFF);
    expected[4..8].fill(0);
    expected[0x1C..0x20].fill(0);
    expected[0x34..0x38].fill(0);
    for field in [0x44, 0x54, 0x5C] {
        expected[field..field + 4].fill(0);
    }
    assert_eq!(out, expected);
    assert!(events.contains(&link(0x5C, (0, 0x78))));
    assert!(events.contains(&link(0x78 + 0x18, (0, 0xA0))));
    assert_eq!(
        run(false, gapped(0x100), 2).unwrap_err(),
        "bad table record: a missing method table moves data before the record"
    );
}

#[test]
fn pointers_into_and_past_the_record() {
    let mut object = info(header(0x38, &[(0x20, 3), (0x28, 2)]));
    object.constants = vec![Constant::Storage(0); 2];
    for (record_index, offset, expected) in [(0, 0, 0), (0, 0x3C, 0x3C), (1, 0, 0x38 + 8 + 12), (0, 0x40, 0x50)] {
        let mut sink = Recorder::default();
        let (mut arenas, first, _) = two_arenas(&mut sink, vec![]);
        let section = sink.existing();
        let copy_of = info(object.data.clone());
        let copy_of = ObjectInfo { constants: object.constants.clone(), ..copy_of };
        let records = vec![record("i", Body::ObjectInfo(Box::new(copy_of))), copy("a", 4)];
        let pointer = to(arenas.push(TypeArena { section, records }), record_index, offset);
        arenas.0[first.0].records =
            vec![record("r", Body::Type9 { data: vec![0; 12], links: [Some(pointer), None] })];
        Emitter::new(false).emit_arena(&mut sink, &arenas, first).unwrap();
        assert_eq!(sink.events[0], fixup(0, (2, expected)), "record {record_index} offset {offset}");
    }
}

#[test]
fn object_information_errors() {
    let error = |object: ObjectInfo, flags| run(false, object, flags).unwrap_err();
    let bad = "bad table record: ";
    assert_eq!(error(info(vec![0; 0x3C]), 0), format!("{bad}object information has the wrong length"));
    let counts = format!("{bad}object information counts and arrays differ");
    assert_eq!(error(info(header(0x38, &[(0x28, 1)])), 0), counts);
    let mut object = info(header(0x38, &[(0x20, 1)]));
    object.methods = Some(vec![]);
    assert_eq!(error(object, 0), counts);
    for field in [0x38, 0x48, 0x50, 0x58, 0x60] {
        let mut object = info(header(0x78, &[(field, 1)]));
        object.optional = Some(optional());
        assert_eq!(error(object, 2), counts);
    }
    let flags = format!("{bad}the optional part contradicts the descriptor flags");
    assert_eq!(error(info(header(0x38, &[])), 2), flags);
    let mut object = info(header(0x78, &[]));
    object.optional = Some(optional());
    assert_eq!(error(object, 0), flags);
    let mut object = info(header(0x38, &[]));
    object.object = to(TABLE, 0, 0x55);
    assert_eq!(error(object, 0), format!("{bad}object information must point at an object descriptor"));

    let with_control = |control: Control| {
        let mut object = info(header(0x78, &[(0x58, 1)]));
        let mut part = optional();
        part.controls = vec![control];
        object.optional = Some(part);
        object
    };
    let mut wrong = control(0, vec![], vec![]);
    wrong.events = vec![None];
    assert_eq!(error(with_control(wrong), 2), format!("{bad}event count and event handlers differ"));
    let mut wrong = control(8, vec![], vec![]);
    put(&mut wrong.data, 0x10, 1);
    assert_eq!(error(with_control(wrong), 2), format!("{bad}control table and its count differ"));

    for interface in [None, Some(to(POOL, 4, 0)), Some(to(POOL, 0, 0))] {
        let mut object = info(header(0x78, &[(0x48, 1)]));
        let mut part = optional();
        part.interfaces = vec![interface];
        object.optional = Some(part);
        assert_eq!(error(object, 0x802), format!("{bad}an interface identifier must be 16 bytes of a plain record"));
    }
}
