//! The project's sections from first to last, and the object file behind the sink.

mod common;

use common::*;
use vb6_image::*;
use vb6_object::{Anchor, ObjectBuilder, ResourceId, SectionFlags, SectionId};

fn project(native: bool) -> (Vec<Event>, ProjectHeader) {
    let mut sink = Recorder::default();
    let sections = Emitter::begin_project(&mut sink);
    let mut arenas = Arenas::default();
    let cached = record("c", Body::Type6 { data: vec![0; 8], link: None });
    let declare = record("d", Body::Declare(Declare::Dynamic { data: vec![0; 0x34], library: None, function: None }));
    let first = arenas.push(TypeArena { section: sections.project, records: vec![copy("o", 4), cached] });
    let second = arenas.push(TypeArena { section: sections.project_info, records: vec![declare] });
    let header = Emitter::new(native)
        .finish_project(&mut sink, &arenas, first, second, to(first, 0, 0), &[])
        .unwrap();
    (sink.events, header)
}

#[test]
fn project_sections_external_table_and_root_record() {
    for native in [false, true] {
        let (events, header) = project(native);
        assert_eq!(header.external_count, 2);
        assert_eq!(events[..2], [Event::Section(0x21), Event::Section(1)]);
        let arenas: Vec<_> = events.iter().filter(|e| matches!(e, Event::Data(0 | 1, _))).collect();
        assert_eq!(arenas.len(), 2);
        // The external table's section is the first one added after the two arenas.
        let start = 2 + events[2..].iter().position(|e| *e == Event::Section(0x21)).unwrap();
        let mut expected = vec![
            Event::Section(0x21),
            // The latest record comes first.
            Event::Data(2, [[7, 0, 0, 0], [0; 4], [6, 0, 0, 0], [0; 4]].concat()),
            Event::Fixup((2, 4), (1, 0), 0x12),
            Event::Fixup((2, 12), (0, 4), 0x12),
            Event::Section(0x21),
            Event::Fixup((3, 4), (0, 0), 0x12),
            Event::Fixup((3, 0x234), (2, 0), 0x12),
            Event::Import((3, 0x1C), None, "__vbaExceptHandler".into(), 0x12),
            Event::Fixup((3, 0x18), (BSS, 0), 0x12),
            Event::SymbolFixup((3, 0x0C), "VB@BTXT".into(), 0x12),
            Event::SymbolFixup((3, 0x10), "VB@ETXT".into(), 0x12),
        ];
        if native {
            expected.push(Event::SymbolFixup((3, 0x20), "__adjust_fdiv".into(), 0x12));
        }
        assert_eq!(events[start..], expected);
    }
}

#[test]
fn modules_are_finished_after_the_root_record() {
    let mut sink = Recorder::default();
    let sections = Emitter::begin_project(&mut sink);
    let mut arenas = Arenas::default();
    let first = arenas.push(TypeArena { section: sections.project, records: vec![copy("o", 4)] });
    let second = arenas.push(TypeArena { section: sections.project_info, records: vec![] });
    let section = sink.existing();
    let module = arenas.push(TypeArena { section, records: vec![copy("m", 4)] });
    let modules = [ModuleOutput { arena: module, second_arena: None, procedures: vec![] }];
    let header = Emitter::new(false)
        .finish_project(&mut sink, &arenas, first, second, to(first, 0, 0), &modules)
        .unwrap();
    assert_eq!(header.external_count, 0);
    let tail = &sink.events[sink.events.len() - 3..];
    assert_eq!(tail, [Event::SymbolFixup((4, 0x10), "VB@ETXT".into(), 0x12), define("m", 2, 0), Event::Data(2, vec![0; 4])]);
}

#[test]
fn the_header_gets_its_version_and_external_count() {
    let header = ProjectHeader { section: SectionId::UNINITIALIZED, external_count: 3 };
    let mut bytes = [0xAB; PROJECT_HEADER_LEN];
    header.write_into(&mut bytes);
    let mut expected = [0xAB; 0x23C];
    expected[..4].copy_from_slice(&[0xF4, 1, 0, 0]);
    expected[0x238..].copy_from_slice(&[3, 0, 0, 0]);
    assert_eq!(bytes, expected);
}

#[test]
fn the_object_builder_receives_each_request() {
    let drive = |sink: &mut dyn ImageSink| {
        let section = sink.add_section(0x21);
        let other = sink.add_section(1);
        let at = |offset| Anchor { section, offset };
        sink.set_data(section, &[1; 32]).unwrap();
        sink.set_data(other, &[2; 4]).unwrap();
        sink.add_fixup(at(0), Anchor { section: other, offset: 2 }, 0x12).unwrap();
        sink.add_import_fixup(at(4), Some("a"), "f", 0x12).unwrap();
        sink.add_symbol_fixup(at(8), "s", 0x11).unwrap();
        sink.define_symbol("n", at(12)).unwrap();
        sink.define_unique_symbol(at(16)).unwrap();
        sink.define_import_symbol("thunk", None, "g").unwrap();
        sink.add_type_resource("_IID_x", &[3; 20]).unwrap();
        let offset = sink.reserve_uninitialized(6);
        assert_eq!(sink.reserve_uninitialized(1), offset + 8);
    };
    let mut through = ObjectBuilder::new("rt");
    drive(&mut through);

    let mut direct = ObjectBuilder::new("rt");
    let section = direct.add_section(SectionFlags(0x21));
    let other = direct.add_section(SectionFlags(1));
    let at = |offset| Anchor { section, offset };
    direct.set_data(section, &[1; 32]).unwrap();
    direct.set_data(other, &[2; 4]).unwrap();
    direct.add_fixup(at(0), Anchor { section: other, offset: 2 }, 0x12).unwrap();
    direct.add_import_fixup(at(4), Some("a"), "f", 0x12).unwrap();
    direct.add_symbol_fixup(at(8), "s", 0x11).unwrap();
    direct.define_symbol("n", Some(at(12))).unwrap();
    direct.define_unique_symbol(Some(at(16))).unwrap();
    direct.define_import_symbol("thunk", None, "g").unwrap();
    let resource = direct
        .add_resource(SectionFlags(0), ResourceId::Name("_IID_x"), ResourceId::Number(1), ResourceId::Number(0))
        .unwrap();
    direct.set_data(resource, &[3; 20]).unwrap();
    direct.reserve_uninitialized(6);
    direct.reserve_uninitialized(1);

    for builder in [&mut through, &mut direct] {
        let section = builder.add_section(SectionFlags(1));
        builder.set_data(section, &[0; 4]).unwrap();
        builder.set_entry(Anchor { section, offset: 0 });
    }
    assert_eq!(through.write("x.obj", 0).unwrap(), direct.write("x.obj", 0).unwrap());
}
