//! The private object record, the member descriptions and the accessor stubs.

mod common;

use std::collections::BTreeMap;

use common::*;
use vb6_image::*;

fn t(i: usize) -> Option<Ref> {
    Some(to(TARGETS, i, 0))
}

fn put(data: &mut [u8], at: usize, value: u16) {
    data[at..at + 2].copy_from_slice(&value.to_le_bytes());
}

fn accessors(type_code: u16, constants: Option<Ref>) -> Record {
    record("v", Body::Accessors(Accessors { len: 40, offset: 0x0104, type_code, extra: 0x0207, constants }))
}

#[test]
fn short_accessors_by_type() {
    let cases: [(u16, &[u16]); 12] = [
        (2, &[300, 306]),
        (3, &[301, 307]),
        (4, &[301, 307]),
        (5, &[302, 308]),
        (6, &[302, 308]),
        (7, &[302, 308]),
        (8, &[303, 309]),
        (9, &[305, 311, 313]),
        (11, &[300, 306]),
        (2, &[300, 306]),
        (12, &[304, 310, 312]),
        (17, &[317, 318]),
    ];
    for (type_code, routines) in cases {
        let (out, events) = emit(false, vec![accessors(type_code, None)]);
        let stub = [0x81, 0x44, 0x24, 4, 4, 1, 0, 0, 0xB9, 0x11, 0x11, 0x11, 0x11, 0xFF, 0xE1];
        assert_eq!(out, stub.repeat(routines.len()), "type {type_code}");
        let mut expected: Vec<Event> = (0u32..)
            .zip(routines)
            .map(|(i, r)| Event::Import((0, 15 * i + 9), None, format!("#{r}"), 0x12))
            .collect();
        expected.push(define("v", 0, 0));
        assert_eq!(events, expected, "type {type_code}");
    }
}

#[test]
fn accessors_that_use_the_constant_table() {
    let (out, events) = emit(false, vec![accessors(10, t(1))]);
    let stub = [
        0x58, 0x81, 0x04, 0x24, 4, 1, 0, 0, 0x68, 7, 2, 0, 0, 0x68, 0x11, 0x11, 0x11, 0x11, 0x50, 0xB9, 0x11, 0x11,
        0x11, 0x11, 0xFF, 0xE1,
    ];
    assert_eq!(out, stub.repeat(3));
    let mut expected = Vec::new();
    for (i, routine) in [(0, 314), (1, 315), (2, 316)] {
        expected.push(Event::Import((0, 26 * i + 0x14), None, format!("#{routine}"), 0x12));
        expected.push(fixup(26 * i + 0x0E, (1, 8)));
    }
    expected.push(define("v", 0, 0));
    assert_eq!(events, expected);
}

#[test]
fn accessor_errors() {
    for type_code in [0, 1, 13, 14, 15, 16, 18] {
        assert_eq!(
            emit_error(false, accessors(type_code, None)),
            "bad table record: no accessors exist for this variable type"
        );
    }
    assert_eq!(emit_error(false, accessors(10, None)), "bad table record: this variable type needs the constant table");
}

#[test]
fn pointers_past_accessor_records_count_their_stubs() {
    let mut sink = Recorder::default();
    let (mut arenas, first, _) = two_arenas(&mut sink, vec![]);
    let section = sink.existing();
    let second = arenas.push(TypeArena { section, records: vec![accessors(3, None), copy("a", 4)] });
    for (record_index, offset, expected) in [(0, 8, 0), (0, 12, 4), (1, 0, 30), (0, 38, 34)] {
        let pointer = to(second, record_index, offset);
        arenas.0[first.0].records =
            vec![record("r", Body::Type9 { data: vec![0; 12], links: [Some(pointer), None] })];
        sink.events.clear();
        Emitter::new(false).emit_arena(&mut sink, &arenas, first).unwrap();
        assert_eq!(sink.events[0], fixup(0, (2, expected)), "record {record_index} offset {offset}");
    }
}

/// Section 2 holds the object table, section 3 the object information of its only object.
fn module_arenas(sink: &mut Recorder, records: Vec<Record>, method_count: u32) -> (Arenas, ArenaId, ArenaId) {
    let (mut arenas, first, _) = two_arenas(sink, records);
    let section = sink.existing();
    let object = ObjectDescriptor { flags: 2, method_count, ..Default::default() };
    let table = ObjectTable { objects: vec![object], ..Default::default() };
    let table = arenas.push(TypeArena { section, records: vec![record("o", Body::ObjectTable(table))] });
    let section = sink.existing();
    let info = ObjectInfo {
        data: vec![0; 0x38],
        table: None,
        private_object: None,
        object: to(table, 0, 0x54),
        data_base: 0,
        methods: None,
        constants: vec![],
        optional: None,
    };
    let info = arenas.push(TypeArena { section, records: vec![record("i", Body::ObjectInfo(Box::new(info)))] });
    (arenas, first, info)
}

fn variable(default: bool, element: u8) -> Variable {
    let mut data = vec![0x55; 0x30];
    data[0x10] = u8::from(default);
    data[0x18] = element;
    put(&mut data, 0x20, 8);
    Variable { data, link_00: t(0), link_04: None, element_links: [(0x1C, to(TARGETS, 1, 0))].into(), text: t(3) }
}

fn method(parameters: usize, element: u8) -> Method {
    let mut data = vec![0x66; 0x30];
    data[0] = (parameters as u8) << 2;
    data[0x20..0x22].fill(element);
    Method {
        data,
        constants: None,
        parameters: vec![None; parameters],
        link_14: None,
        link_18: None,
        element_links: BTreeMap::new(),
    }
}

fn private(data: Vec<u8>, info: Ref) -> PrivateObject {
    PrivateObject {
        data,
        info,
        link_2c: t(3),
        variables: vec![],
        methods: vec![None],
        events: vec![],
        links_28: vec![],
    }
}

#[test]
fn a_private_object_and_its_descriptions() {
    let mut data = vec![0x77; 0x40];
    for (field, count) in [(0x10, 2), (0x12, 1), (0x14, 1)] {
        put(&mut data, field, count);
    }
    let mut first_method = method(1, 0x01);
    first_method.constants = Some(vec![vec![1], vec![2, 3]]);
    first_method.parameters = vec![t(1)];
    first_method.link_14 = t(2);
    let mut event = method(0, 0x13);
    event.element_links = [(0x24, to(TARGETS, 0, 0))].into();
    let object = PrivateObject {
        variables: vec![Some(variable(true, 0x13)), None],
        methods: vec![Some(first_method)],
        events: vec![Some(event)],
        links_28: vec![t(2)],
        ..private(data.clone(), to(ArenaId(3), 0, 0))
    };
    let mut sink = Recorder::default();
    let records = vec![record("p", Body::PrivateObject(Box::new(object)))];
    let (arenas, first, _) = module_arenas(&mut sink, records, 0x0007_0001);
    let out = Emitter::new(false).emit_arena(&mut sink, &arenas, first).unwrap();
    let mut expected = data.clone();
    expected[..4].fill(0);
    assert_eq!(out, expected);

    let link = |at: At, target: At| Event::Fixup(at, target, 0x12);
    let variable = variable(true, 0x13);
    let method = method(1, 0x01);
    let mut blob = vec![3, 0, 0, 0, 0, 0, 0, 0, 1, 2, 3];
    let mut event_data = vec![0x66; 0x28];
    event_data[0] = 0;
    event_data[0x20..0x22].fill(0x13);
    let mut method_data = method.data[..0x22].to_vec();
    method_data[0x20..0x22].fill(0x01);
    assert_eq!(
        sink.events,
        [
            link((0, 4), (3, 0)),
            link((0, 0x2C), (1, 24)),
            // The variables.
            Event::Section(1),
            Event::Data(4, vec![0; 8]),
            Event::Section(1),
            link((5, 0x1C), (1, 8)),
            Event::Data(5, variable.data.clone()),
            link((5, 0), (1, 0)),
            link((5, 0x14), (5, 0x20)),
            link((5, 0x28), (1, 24)),
            link((4, 0), (5, 0)),
            link((0, 0x20), (4, 0)),
            // The methods.
            Event::Section(1),
            Event::Data(6, vec![0; 4]),
            Event::Section(1),
            Event::Data(7, method_data),
            Event::Section(1),
            Event::Data(8, std::mem::take(&mut blob)),
            link((8, 4), (8, 8)),
            link((7, 8), (8, 0)),
            Event::Section(1),
            Event::Data(9, vec![0; 4]),
            link((9, 0), (1, 8)),
            link((7, 0x10), (9, 0)),
            link((7, 0x14), (1, 16)),
            link((6, 0), (7, 0)),
            link((0, 0x18), (6, 0)),
            // The events.
            Event::Section(1),
            Event::Data(10, vec![0; 4]),
            Event::Section(1),
            link((11, 0x24), (1, 0)),
            Event::Data(11, event_data),
            Event::Section(1),
            Event::Data(12, vec![]),
            link((11, 0x10), (12, 0)),
            link((10, 0), (11, 0)),
            link((0, 0x24), (10, 0)),
            // The pointers at 0x28.
            Event::Section(1),
            Event::Data(13, vec![0; 4]),
            link((13, 0), (1, 16)),
            link((0, 0x28), (13, 0)),
            define("p", 0, 0),
        ]
    );
}

#[test]
fn a_variable_without_a_default_ends_after_its_element() {
    let mut data = vec![0; 0x40];
    put(&mut data, 0x10, 1);
    let mut object = private(data, to(ArenaId(3), 0, 0));
    object.variables = vec![Some(variable(false, 0x01))];
    let mut sink = Recorder::default();
    let records = vec![record("p", Body::PrivateObject(Box::new(object)))];
    let (arenas, first, _) = module_arenas(&mut sink, records, 1);
    Emitter::new(false).emit_arena(&mut sink, &arenas, first).unwrap();
    assert_eq!(
        sink.events[5..9],
        [
            Event::Data(5, variable(false, 0x01).data[..0x19].to_vec()),
            Event::Fixup((5, 0), (1, 0), 0x12),
            Event::Fixup((4, 0), (5, 0), 0x12),
            Event::Fixup((0, 0x20), (4, 0), 0x12),
        ]
    );
}

#[test]
fn constant_data_stops_at_an_empty_chunk_but_counts_all_of_it() {
    let mut data = vec![0; 0x40];
    put(&mut data, 0x10, 0);
    let mut with_constants = method(0, 1);
    with_constants.constants = Some(vec![vec![9], vec![], vec![8, 7]]);
    let mut object = private(data, to(ArenaId(3), 0, 0));
    object.methods = vec![Some(with_constants)];
    let mut sink = Recorder::default();
    let records = vec![record("p", Body::PrivateObject(Box::new(object)))];
    let (arenas, first, _) = module_arenas(&mut sink, records, 1);
    Emitter::new(false).emit_arena(&mut sink, &arenas, first).unwrap();
    let blobs: Vec<_> = sink
        .events
        .iter()
        .filter(|e| matches!(e, Event::Data(_, bytes) if bytes.starts_with(&[3, 0, 0, 0])))
        .collect();
    assert_eq!(blobs, [&Event::Data(7, vec![3, 0, 0, 0, 0, 0, 0, 0, 9])]);
}

#[test]
fn private_object_errors() {
    let error = |object: PrivateObject| {
        let mut sink = Recorder::default();
        let records = vec![record("p", Body::PrivateObject(Box::new(object)))];
        let (arenas, first, _) = module_arenas(&mut sink, records, 1);
        Emitter::new(false).emit_arena(&mut sink, &arenas, first).unwrap_err().to_string()
    };
    let info = to(ArenaId(3), 0, 0);
    let bad = "bad table record: ";
    assert_eq!(error(private(vec![0; 0x3C], info)), format!("{bad}a private object record is 0x40 bytes"));
    assert_eq!(
        error(private(vec![0; 0x40], to(TARGETS, 0, 0))),
        format!("{bad}a private object must point at its object information")
    );
    let counts = format!("{bad}private object counts and arrays differ");
    for field in [0x10, 0x12, 0x14] {
        let mut data = vec![0; 0x40];
        put(&mut data, field, 1);
        assert_eq!(error(private(data, info)), counts);
    }
    let mut object = private(vec![0; 0x40], info);
    object.methods.clear();
    assert_eq!(error(object), counts);
    let mut object = private(vec![0; 0x40], info);
    let mut short = method(1, 1);
    short.parameters.clear();
    object.methods = vec![Some(short)];
    assert_eq!(error(object), format!("{bad}parameter count and pointer array differ"));
}
