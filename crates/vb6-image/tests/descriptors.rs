//! Descriptor tables and procedure descriptors.

mod common;

use std::collections::BTreeMap;

use common::*;
use vb6_image::*;

fn put(data: &mut [u8], at: usize, value: u16) {
    data[at..at + 2].copy_from_slice(&value.to_le_bytes());
}

/// A table holding `entries`, and the offset of each entry.
fn table(entries: &[Vec<u8>]) -> (Vec<u8>, Vec<usize>) {
    let mut data = vec![0; 0x0C];
    let mut offsets = Vec::new();
    for entry in entries {
        offsets.push(data.len());
        data.extend_from_slice(entry);
    }
    let len = data.len() as u16;
    put(&mut data, 0, len);
    put(&mut data, 6, entries.len() as u16);
    (data, offsets)
}

fn entry(len: usize, flags: u16) -> Vec<u8> {
    let mut entry = vec![0xAA; len];
    put(&mut entry, 2, flags);
    entry
}

fn emit_table(data: Vec<u8>, links: BTreeMap<u32, Ref>) -> (Vec<u8>, Vec<Event>) {
    emit(false, vec![record("t", Body::TypeTable(TypeTable { data, links }))])
}

#[test]
fn entry_lengths_by_kind() {
    // Each entry is followed by one of kind 9 whose pointer shows where it was found.
    let cases = [
        (1u16, 4usize),
        (0x2001, 8),
        (0x0402, 6),
        (0x2403, 8),
        (11, 4),
        (4, 10),
        (10, 10),
        (6, 4),
        (0x0406, 6),
        (8, 6),
        (9, 0x1C),
    ];
    for (flags, len) in cases {
        let (data, offsets) = table(&[entry(len, flags), entry(0x1C, 0x29)]);
        let field = offsets[1] + 8;
        let links = [(field as u32, to(TARGETS, 1, 0))].into();
        let (out, events) = emit_table(data.clone(), links);
        let mut expected = data;
        expected[field..field + 4].fill(0);
        assert_eq!(out, expected, "flags {flags:#x}");
        assert_eq!(events, [fixup(field as u32, (1, 8)), define("t", 0, 0)], "flags {flags:#x}");
    }
}

/// A kind 5 entry: `kind` is the word at 8, `header` the header's count and flag byte.
fn typed(len: usize, flags: u16, kind: u16, header: Option<(u16, u8)>) -> Vec<u8> {
    let mut e = entry(len, flags | 5);
    put(&mut e, 8, kind);
    if let Some((count, byte)) = header {
        let at = if kind & 0x60 != 0 { 0x20 } else { 0x10 };
        put(&mut e, at, count);
        e[at + 2] = byte;
    }
    e
}

#[test]
fn typed_entries() {
    // (entry, pointer fields relative to the entry)
    let cases: [(Vec<u8>, Vec<usize>); 8] = [
        (typed(0x0A, 0x100, 0, None), vec![]),
        (typed(0x0E, 0x100, 10, None), vec![]),
        (typed(0x20, 0x100, 0x20, None), vec![0x0C]),
        (typed(0x28, 0, 0, Some((0, 0))), vec![]),
        (typed(0x28 + 16 + 4, 0, 0, Some((3, 0x20))), vec![0x28 + 16]),
        (typed(0x28 + 4, 0, 1, Some((1, 0x40))), vec![0x28]),
        (typed(0x38 + 8 + 4, 0, 0x40, Some((2, 0x20))), vec![0x0C, 0x38 + 8]),
        // This header flag places the pointer without regard to the wider layout.
        (typed(0x38 + 4, 0, 0x40, Some((0, 0x40))), vec![0x0C, 0x28]),
    ];
    for (number, (first, fields)) in cases.into_iter().enumerate() {
        let sentinel = entry(0x1C, 0x29);
        let (data, offsets) = table(&[first, sentinel]);
        let mut all: Vec<usize> = fields.iter().map(|f| offsets[0] + f).collect();
        all.push(*offsets.last().unwrap() + 8);
        let links = all.iter().map(|&f| (f as u32, to(TARGETS, 2, 0))).collect();
        let (out, events) = emit_table(data.clone(), links);
        let mut expected = data;
        for &f in &all {
            expected[f..f + 4].fill(0);
        }
        assert_eq!(out, expected, "case {number}");
        let mut expected_events: Vec<Event> = all.iter().map(|&f| fixup(f as u32, (1, 16))).collect();
        expected_events.push(define("t", 0, 0));
        assert_eq!(events, expected_events, "case {number}");
    }
}

#[test]
fn an_entry_of_length_zero_is_read_again() {
    let (mut data, offsets) = table(&[typed(0x28, 0x80, 0, Some((0, 0x40)))]);
    put(&mut data, 6, 2);
    let field = offsets[0] + 0x28;
    data.resize(field + 4, 0);
    let (out, events) = emit_table(data, [(field as u32, to(TARGETS, 1, 0))].into());
    assert_eq!(out[field..], [0; 4]);
    assert_eq!(events, [fixup(field as u32, (1, 8)), fixup(field as u32, (1, 8)), define("t", 0, 0)]);
}

#[test]
fn a_null_pointer_field_is_cleared_without_a_fixup() {
    let (data, offsets) = table(&[entry(0x1C, 0x29)]);
    let (out, events) = emit_table(data, BTreeMap::new());
    assert_eq!(out[offsets[0] + 8..offsets[0] + 12], [0; 4]);
    assert_eq!(events, [define("t", 0, 0)]);
}

#[test]
fn broken_tables_are_refused() {
    let error = |data| emit_error(false, record("t", Body::TypeTable(TypeTable { data, links: BTreeMap::new() })));
    assert_eq!(error(vec![0; 4]), "bad table record: descriptor table runs past its data");
    let (mut data, _) = table(&[entry(0x1C, 0x29)]);
    data.truncate(0x16);
    assert_eq!(error(data), "bad table record: descriptor table runs past its data");
}

/// Code of 8 bytes before a descriptor; `fields` sets the descriptor's offsets to its trailing
/// tables. Returns the data with 4 unrelated bytes on both sides.
fn procedure(fields: &[(usize, u16)], tables: &[(usize, Vec<u8>)], len: usize) -> ProcDescriptor {
    let descriptor = 12;
    let mut data = vec![0; descriptor + len + 4];
    data[..descriptor].fill(0xC0);
    data[descriptor + len..].fill(0xEE);
    put(&mut data, descriptor + 8, 8);
    for &(at, value) in fields {
        put(&mut data, descriptor + at, value);
    }
    for (at, bytes) in tables {
        data[descriptor + at..descriptor + at + bytes.len()].copy_from_slice(bytes);
    }
    ProcDescriptor { data, descriptor, links: BTreeMap::new() }
}

fn finish(native: bool, procedure: Option<ProcDescriptor>) -> Result<Vec<Event>, String> {
    let mut sink = Recorder::default();
    let (arenas, first, _) = two_arenas(&mut sink, vec![]);
    let code = sink.existing();
    let module = ModuleOutput { arena: first, second_arena: Some(TARGETS), procedures: vec![(code, procedure)] };
    Emitter::new(native).finish_module(&mut sink, &arenas, &module).map_err(|e| e.to_string())?;
    Ok(sink.events)
}

fn procedure_events(events: Vec<Event>) -> Vec<Event> {
    // The two arenas come first: the second names its four records.
    assert_eq!(events[0], Event::Data(0, vec![]));
    assert_eq!(events[5], Event::Data(1, vec![0; 32]));
    events[6..].to_vec()
}

#[test]
fn a_procedure_section_ends_after_its_last_table() {
    let empty = table(&[]).0;
    // (offsets in the descriptor, further content, length of the descriptor part)
    let cases: [(&[(usize, u16)], usize); 4] = [
        (&[], 0x18 + 0x0C),
        (&[(0x0A, 0x30)], 0x30 + 0x0C),
        (&[(0x0E, 0x30)], 0x30 + 2 * 4 + 2),
        (&[(0x10, 0x30)], 0x30 + 2 * 2 + 2),
    ];
    for (fields, len) in cases {
        let mut tables = vec![(0x18, empty.clone())];
        if let Some(&(field, at)) = fields.first() {
            let at = usize::from(at);
            let trailing = match field {
                0x0A => empty.clone(),
                _ => vec![2, 0],
            };
            tables.push((at, trailing));
        }
        let p = procedure(fields, &tables, len);
        let expected = p.data[4..12 + len].to_vec();
        let events = procedure_events(finish(false, Some(p)).unwrap());
        assert_eq!(events, [Event::Data(2, expected)], "{fields:?}");
    }
}

#[test]
fn a_procedure_descriptor_links_itself_and_both_tables() {
    let (first, at_first) = table(&[entry(0x1C, 0x29)]);
    let (second, at_second) = table(&[entry(0x1C, 0x29)]);
    let len = 0x40 + second.len();
    let mut p = procedure(&[(0x0A, 0x40)], &[(0x18, first), (0x40, second)], len);
    let field_first = 12 + 0x18 + at_first[0] + 8;
    let field_second = 12 + 0x40 + at_second[0] + 8;
    for (at, record) in [(12, 0), (field_first, 1), (field_second, 2)] {
        p.links.insert(at as u32, to(TARGETS, record, 0));
    }
    let mut expected = p.data[4..12 + len].to_vec();
    for field in [field_first, field_second] {
        expected[field - 4..field].fill(0);
    }
    let events = procedure_events(finish(false, Some(p)).unwrap());
    let at = |offset: usize| (2, offset as u32 - 4);
    assert_eq!(
        events,
        [
            Event::Fixup(at(12), (1, 0), 0x12),
            Event::Fixup(at(field_first), (1, 8), 0x12),
            Event::Fixup(at(field_second), (1, 16), 0x12),
            Event::Data(2, expected),
        ]
    );
}

#[test]
fn procedures_without_a_descriptor_and_compiled_procedures() {
    assert_eq!(procedure_events(finish(false, None).unwrap()), [Event::Data(2, vec![])]);
    assert_eq!(procedure_events(finish(true, None).unwrap()), []);
}

#[test]
fn a_procedure_that_runs_past_its_data_is_refused() {
    let mut p = procedure(&[], &[], 0x18 + 0x0C);
    put(&mut p.data, 12 + 0x18, 0x100);
    assert_eq!(finish(false, Some(p)).unwrap_err(), "bad table record: descriptor table runs past its data");
}
