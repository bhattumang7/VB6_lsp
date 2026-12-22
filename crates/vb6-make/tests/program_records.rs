mod program_common;

use program_common::*;
use vb6_formats::vbp::ProjectType;
use vb6_make::program::*;
use vb6_object::{Anchor, SectionId};

fn to(offset: u32, section: SectionId, target: u32) -> Fixup {
    Fixup { offset, to: Reference::Address(Anchor { section, offset: target }) }
}

fn call(offset: u32, ordinal: u16) -> Fixup {
    Fixup { offset, to: Reference::RuntimeCall(ordinal) }
}

fn state() -> LibraryState {
    let bss = |offset| Anchor { section: SectionId::UNINITIALIZED, offset };
    LibraryState { first: bss(8), second: bss(12) }
}

#[test]
fn entry_of_a_program() {
    let [header] = sections();
    assert_eq!(
        executable_entry(header),
        Record {
            bytes: vec![0x68, 0, 0, 0, 0, 0xE8, 0, 0, 0, 0],
            fixups: vec![call(6, 100), to(1, header, 0)]
        }
    );
}

#[test]
fn entry_of_a_library() {
    let bytes = vec![0x5A, 0x68, 0, 0, 0, 0, 0x68, 0, 0, 0, 0, 0x52, 0xE9, 0, 0, 0, 0];
    assert_eq!(
        library_entry(state()),
        Record {
            bytes,
            fixups: vec![
                call(13, 105),
                to(7, SectionId::UNINITIALIZED, 12),
                to(2, SectionId::UNINITIALIZED, 8),
            ],
        }
    );
}

#[test]
fn export_stubs_of_a_library() {
    let [header] = sections();
    let with_state = [0x58, 0x68, 0, 0, 0, 0, 0x68, 0, 0, 0, 0, 0x68, 0, 0, 0, 0, 0x50, 0xE9, 0, 0, 0, 0];
    let without_state = [0x58, 0x68, 0, 0, 0, 0, 0x50, 0xE9, 0, 0, 0, 0];
    let bytes = join(&[&with_state, &with_state, &with_state, &without_state]);
    assert_eq!(bytes.len(), 78);

    let bss = SectionId::UNINITIALIZED;
    let mut fixups = Vec::new();
    for (start, ordinal) in [(0, 101), (22, 104), (44, 103)] {
        fixups.extend([
            call(start + 18, ordinal),
            to(start + 2, header, 0),
            to(start + 7, bss, 8),
            to(start + 12, bss, 12),
        ]);
    }
    fixups.extend([call(74, 102), to(68, header, 0)]);

    assert_eq!(
        library_stubs(header, state()),
        LibraryStubs {
            code: Record { bytes, fixups },
            exports: [
                ("DllUnregisterServer", 0),
                ("DllGetClassObject", 22),
                ("DllRegisterServer", 44),
                ("DllCanUnloadNow", 66),
            ],
        }
    );
}

#[test]
fn builtin_control_mask_keeps_defined_classes_that_are_used_or_always_present() {
    let always: u64 = [12, 13, 14, 15, 20, 21, 40, 41, 42].iter().map(|i| 1u64 << i).sum();
    let above = !0u64 << 43;
    assert_eq!(builtin_control_mask(0), above | always);
    // Every index in use: those without a class stay clear.
    let undefined: u64 = (25..37).chain([39]).map(|i| 1u64 << i).sum();
    assert_eq!(builtin_control_mask(!0), !undefined);
    assert_eq!(builtin_control_mask(1 | 1 << 24 | 1 << 25 | 1 << 37), above | always | 1 | 1 << 24 | 1 << 37);
}

struct HeaderCase {
    kind: ProjectType,
    lines: &'static str,
    require_license_key: bool,
    flags: u32,
    threads: u32,
}

/// The header of a case with the standard names, without the fields the case sets.
fn expected_header(flags: u32, threads: u32) -> Vec<u8> {
    let mask = builtin_control_mask(5);
    let mut expected = join(&[
        b"VB5!",
        &shorts(&[0x2636]),
        b"VB6.DLL\0\0\0\0\0\0\0",
        b"VB6XX.DLL\0\0\0\0\0",
        &shorts(&[0x000A]),
        &words(&[0x409, 0x407, 0, 0]),
        &mask.to_le_bytes(),
        &words(&[flags, threads]),
        &shorts(&[3, 2, 9, 0]),
        // Object table, component table, registration.
        &words(&[0, 0, 0]),
        // Base name, title, help file, project name.
        &words(&[0x78, 0x7C, 0x83, 0x89]),
        &[0; 16],
    ]);
    assert_eq!(expected.len(), HEADER_LENGTH);
    expected.extend_from_slice(b"app\0My App\0a.hlp\0Project1\0");
    expected
}

fn header(
    kind: ProjectType,
    lines: &str,
    require_license_key: bool,
    language: &Language,
    names: &Names,
    sub_main: Option<&[u8]>,
    project_info: bool,
) -> (Record, [SectionId; 4]) {
    let ids: [SectionId; 4] = sections();
    let settings = settings(kind, lines);
    let record = encode_header(&Header {
        kind,
        settings: &settings,
        require_license_key,
        language,
        names,
        sub_main,
        used_builtin_controls: 5,
        dispatch_slots: 9,
        module_count: 3,
        component_count: 2,
        tables: Tables {
            objects: ids[0],
            components: ids[1],
            registration: ids[2],
            project_info: project_info.then_some(ids[3]),
        },
    });
    (record, ids)
}

#[test]
fn header_flags_and_threads() {
    use ProjectType::{Control, Exe, OleDll, OleExe};
    let case = |kind, lines, require_license_key, flags, threads| HeaderCase {
        kind,
        lines,
        require_license_key,
        flags,
        threads,
    };
    let cases = [
        // A standard program is single threaded whatever the thread settings say.
        case(Exe, "MaxNumberOfThreads=4\nThreadPerObject=1", false, 0x08, 1),
        case(Exe, "Unattended=-1", true, 0x0E, 1),
        case(OleExe, "", false, 0x08, 1),
        case(OleExe, "MaxNumberOfThreads=2", false, 0, 2),
        case(OleExe, "MaxNumberOfThreads=7\nThreadPerObject=1", false, 0, u32::MAX),
        case(OleExe, "ThreadPerObject=1", false, 0, u32::MAX),
        case(OleExe, "MaxNumberOfThreads=1", false, 0x08, 1),
        case(OleDll, "ThreadingModel=0", false, 0x09, 1),
        case(OleDll, "ThreadingModel=1\nMaxNumberOfThreads=5", false, 0x01, 5),
        case(OleDll, "ThreadingModel=1\nUnattended=-1\nRetained=1", false, 0x15, 1),
        case(Control, "ThreadingModel=1", true, 0x03, 1),
    ];
    for case in cases {
        let (record, ids) =
            header(case.kind, case.lines, case.require_license_key, &language(), &names(), None, false);
        assert_eq!(record.bytes, expected_header(case.flags, case.threads), "{:?} {}", case.kind, case.lines);
        assert_eq!(record.fixups, vec![to(0x50, ids[1], 0), to(0x4C, ids[0], 0), to(0x54, ids[2], 0)]);
    }
}

#[test]
fn header_points_at_the_project_information_and_sub_main() {
    let (record, ids) =
        header(ProjectType::Exe, "", false, &language(), &names(), Some(b"?Main@Module1@@AAGXXZ"), true);
    assert_eq!(
        record.fixups,
        vec![
            to(0x30, ids[3], 0),
            Fixup { offset: 0x2C, to: Reference::Symbol("?Main@Module1@@AAGXXZ".into()) },
            to(0x50, ids[1], 0),
            to(0x4C, ids[0], 0),
            to(0x54, ids[2], 0),
        ]
    );
    let (record, ids) = header(ProjectType::Exe, "", false, &language(), &names(), Some(b""), false);
    assert_eq!(record.fixups, vec![to(0x50, ids[1], 0), to(0x4C, ids[0], 0), to(0x54, ids[2], 0)]);
}

fn language_fields(registry_override: Option<&[u8]>) -> (Vec<u8>, Vec<u8>) {
    let language = Language { registry_override: registry_override.map(<[u8]>::to_vec), ..language() };
    let (record, _) = header(ProjectType::Exe, "", false, &language, &names(), None, false);
    (record.bytes[6..0x22].to_vec(), record.bytes[0x24..0x2C].to_vec())
}

#[test]
fn a_registry_value_names_the_language_library() {
    let installed = (b"VB6.DLL\0\0\0\0\0\0\0VB6XX.DLL\0\0\0\0\0".to_vec(), words(&[0x409, 0x407]));
    let overridden =
        |first: &[u8; 14]| (join(&[first, b"*\0\0\0\0\0\0\0\0\0\0\0\0\0"]), words(&[0x40C, 0x409]));
    assert_eq!(language_fields(Some(b"FR.DLL\0")), overridden(b"FR.DLL\0\0\0\0\0\0\0\0"));
    assert_eq!(language_fields(Some(b"ABCDEFGHIJKLMN")), overridden(b"ABCDEFGHIJKLMN"));
    assert_eq!(language_fields(Some(b"")), overridden(&[0; 14]));
    // One byte (an empty string) and values that do not fit are ignored.
    assert_eq!(language_fields(Some(b"\0")), installed);
    assert_eq!(language_fields(Some(b"ABCDEFGHIJKLMN\0")), installed);
    assert_eq!(language_fields(None), installed);
}

#[test]
fn a_long_installed_library_name_is_overwritten_by_what_follows_it() {
    let language = Language { library: b"ABCDEFGHIJKLMNOP".to_vec(), ..language() };
    let (record, _) = header(ProjectType::Exe, "", false, &language, &names(), None, false);
    assert_eq!(&record.bytes[6..0x22], b"ABCDEFGHIJKLMNVB6XX.DLL\0\0\0\0\0");
}

#[test]
fn project_name_keeps_41_bytes_and_strings_end_at_a_nul() {
    let long = [b'n'; 45];
    let names = Names {
        base_name: b"a\0rest".to_vec(),
        title: Vec::new(),
        help_file: Vec::new(),
        project_name: long.to_vec(),
    };
    let (record, _) = header(ProjectType::Exe, "", false, &language(), &names, None, false);
    assert_eq!(record.bytes[0x58..0x68], words(&[0x78, 0x7A, 0x7B, 0x7C]));
    assert_eq!(record.bytes[0x78..], join(&[b"a\0\0\0", &long[..41], b"\0"]));
}

/// A module record with the fields that vary.
fn expected_record(flags: u32, value_2c: u32, class_id: Guid, extension: u32) -> Vec<u8> {
    join(&[
        &words(&[0x50]),
        &guid(0x10),
        &[0; 16],
        &words(&[0x0102_0304, flags, value_2c]),
        &class_id,
        &words(&[5, extension, 0, 0]),
    ])
}

#[test]
fn module_records_of_each_kind() {
    let picture = ToolboxBitmap { id: 7, bitmap: vec![1] };
    let cases = [
        (ModuleKind::Form { mdi_child: false }, 0, 0, [0; 16]),
        (ModuleKind::Form { mdi_child: true }, 2, 0, [0; 16]),
        (ModuleKind::MdiForm, 1, 0, [0; 16]),
        (ModuleKind::UserControl(control()), 0x43, 0x1122_3344, guid(0x40)),
        (
            ModuleKind::UserControl(UserControl { public: Some(picture), ..control() }),
            0x03,
            0x1122_3344,
            guid(0x40),
        ),
        (
            ModuleKind::UserControl(UserControl { flag_15: true, ..control() }),
            0x8043,
            0x1122_3344,
            guid(0x40),
        ),
        (
            ModuleKind::UserControl(UserControl { flag_16: true, ..control() }),
            0x1_0043,
            0x1122_3344,
            guid(0x40),
        ),
        (ModuleKind::PropertyPage { class_id: guid(0x50) }, 4, 0, guid(0x50)),
        (
            ModuleKind::UserDocument { class_id: guid(0x60), designer_value: 9, icon: Vec::new() },
            5,
            9,
            guid(0x60),
        ),
        (ModuleKind::Designer { class_id: guid(0x70), mdi_child: false, public: false }, 6, 0, guid(0x70)),
        (ModuleKind::Designer { class_id: guid(0x70), mdi_child: true, public: false }, 7, 0, guid(0x70)),
        (
            ModuleKind::Designer { class_id: guid(0x70), mdi_child: false, public: true },
            0x2_0006,
            0,
            guid(0x70),
        ),
    ];
    for (kind, flags, value_2c, class_id) in cases {
        let module = module(kind);
        assert_eq!(
            module.record().to_vec(),
            expected_record(flags, value_2c, class_id, 0),
            "{:?}",
            module.kind
        );
        assert_eq!(module.data(), vec![0xAA; 5]);
    }
}

#[test]
fn module_flags_common_to_all_kinds() {
    let flagged = |runtime_byte, flag_5, startup| {
        DesignedModule { runtime_byte, flag_5, startup, ..module(ModuleKind::MdiForm) }.flags()
    };
    assert_eq!(flagged(0xFF, false, false), 0x7F81);
    assert_eq!(flagged(0, true, false), 0x21);
    assert_eq!(flagged(0, false, true), 0x11);
}

#[test]
fn a_user_control_keeps_more_behind_its_form_data() {
    let module = module(ModuleKind::UserControl(UserControl { extension: vec![7, 8], ..control() }));
    assert_eq!(module.data(), [0xAA, 0xAA, 0xAA, 0xAA, 0xAA, 0, 0, 0, 7, 8]);
    assert_eq!(module.record().to_vec(), expected_record(0x43, 0x1122_3344, guid(0x40), 5));
}

#[test]
fn object_table_points_each_record_at_its_data() {
    let [first, second] = sections();
    let a = module(ModuleKind::MdiForm);
    let b = module(ModuleKind::Form { mdi_child: false });
    assert_eq!(
        object_table(&[(&a, first), (&b, second)]),
        Record {
            bytes: join(&[&a.record(), &b.record()]),
            fixups: vec![to(0x48, first, 0), to(0x98, second, 0)],
        }
    );
    assert_eq!(object_table(&[]), Record::default());
}

/// The body of the record of `class()`.
fn body(status: u16, events: u16, ole1: u32) -> Vec<u8> {
    join(&[
        &guid(0x01),
        &guid(0x11),
        &guid(0x21),
        &guid(0x31),
        &guid(0x41),
        &words(&[0x50, 0x54, 0x58, 0x5C]),
        &guid(0x61),
        &guid(0x71),
        &words(&[0, 0x84, 0x88]),
        &shorts(&[status, 0x8E, 0, events]),
        &words(&[ole1]),
    ])
}

fn record(head: [u32; 14], body: &[u8], tail: &[u8]) -> Vec<u8> {
    let bytes = join(&[&words(&head), body, tail]);
    assert_eq!(bytes.len() % 8, 0);
    assert_eq!(bytes.len() as u32, head[0]);
    bytes
}

#[test]
fn record_of_a_referenced_class_with_no_optional_data() {
    let class = class(referenced(Licensing::Key(None), None));
    let tail = b"lib.ocx\0Lib.Ctl\0Ctl\0\0\0\0\0";
    let head = [0xE8, 0x38, 0, 0, 0, 0, 0, 0, 0, 0, 0xD0, 0xD8, 0xE0, 0];
    assert_eq!(body(0, 0, 0).len(), 0x98);
    assert_eq!(component_record(&class, false), record(head, &body(0x100, 0, 0), tail));
}

#[test]
fn record_with_blocks_events_and_a_key() {
    let mut class = class(referenced(Licensing::Key(Some(vec![b'K', 0, b'Y'])), Some(DataSource::First)));
    class.blocks = [Some(vec![1; 3]), Some(vec![2; 8]), Some(Vec::new()), Some(vec![4; 9])];
    class.events = Some(vec![
        Event { dispatch_id: 1, flags: 2, values: [3, 4], last_value: 5, name: b"Go".to_vec() },
        Event { dispatch_id: 6, flags: 7, values: [8, 9], last_value: 10, name: b"Stop".to_vec() },
    ]);
    let tail = join(&[
        &[1, 1, 1, 0, 0, 0, 0, 0],
        &[2; 8],
        &[4; 9],
        &[0; 7],
        &words(&[1, 2, 3, 4, 0, 5, 6, 7, 8, 9, 0, 10]),
        b"Go\0Stop\0",
        b"K\0Y",
        b"lib.ocx\0Lib.Ctl\0Ctl\0",
        &[0; 1],
    ]);
    let head = [0x140, 0x38, 0xD0, 0xD8, 0xE0, 0xE0, 0xF0, 0x128, 3, 0, 0x12B, 0x133, 0x13B, 0];
    assert_eq!(component_record(&class, false), record(head, &body(0x101, 2, 0), &tail));
}

#[test]
fn record_with_an_empty_key_an_empty_event_table_and_the_second_data_source() {
    let mut class = class(referenced(Licensing::Key(Some(Vec::new())), Some(DataSource::Second)));
    class.events = Some(Vec::new());
    let tail = b"lib.ocx\0Lib.Ctl\0Ctl\0\0\0\0\0";
    let head = [0xE8, 0x38, 0, 0, 0, 0, 0xD0, 0xD0, u32::MAX, 0, 0xD0, 0xD8, 0xE0, 0];
    assert_eq!(component_record(&class, false), record(head, &body(0x108, 0, 0), tail));
}

#[test]
fn record_of_an_ole1_class() {
    let class = class(referenced(Licensing::Ole1 { class_string: b"Pkg".to_vec() }, None));
    let tail = b"Pkg\0lib.ocx\0Lib.Ctl\0Ctl\0";
    let head = [0xE8, 0x38, 0, 0, 0, 0, 0, 0, 0, 0xD0, 0xD4, 0xDC, 0xE4, 0];
    assert_eq!(component_record(&class, false), record(head, &body(0x100, 0, 1), tail));
}

#[test]
fn record_of_a_designer() {
    let class =
        class(ClassOrigin::Designer { server_file: b"d.dll".to_vec(), licence_key: Some(b"L".to_vec()) });
    let tail = b"Ld.dll\0Lib.Ctl\0Ctl\0\0\0\0\0\0";
    let head = [0xE8, 0x38, 0, 0, 0, 0, 0, 0xD0, 1, 0, 0xD1, 0xD7, 0xDF, 0];
    assert_eq!(component_record(&class, false), record(head, &body(0x100, 0, 0), tail));
}

fn procedures() -> Vec<ProcedureNames> {
    vec![
        ProcedureNames { member_id: 0x6003_0000, names: vec!["F".into(), "ab".into()] },
        ProcedureNames { member_id: 7, names: Vec::new() },
    ]
}

fn encoded_procedures() -> Vec<u8> {
    join(&[
        &words(&[0x6003_0000, 2, 22]),
        &shorts(&[b'F'.into(), 0, b'a'.into(), b'b'.into(), 0]),
        &words(&[7, 0, 12]),
        &[0; 12],
    ])
}

#[test]
fn parameter_names_of_each_procedure_then_an_empty_head() {
    assert_eq!(parameter_names(&procedures()), encoded_procedures());
    assert_eq!(parameter_names(&[]), vec![0; 12]);
}

fn own_control(visibility: Visibility) -> ComponentClass {
    class(ClassOrigin::OwnControl { licence_key: None, visibility })
}

#[test]
fn record_of_a_private_control_of_the_project() {
    let class = own_control(Visibility::Private(Some(procedures())));
    // The names start right behind the strings, unaligned.
    let tail = join(&[b"\0Lib.Ctl\0Ctl\0", &encoded_procedures(), &[0; 5]]);
    let head = [0x110, 0x38, 0, 0, 0, 0, 0, 0, 0, 0, 0xD0, 0xD1, 0xD9, 0xDD];
    assert_eq!(component_record(&class, false), record(head, &body(0x100, 0, 0), &tail));
}

#[test]
fn record_of_a_control_without_parameter_names() {
    let tail = b"\0Lib.Ctl\0Ctl\0\0\0\0";
    let without = [0xE0, 0x38, 0, 0, 0, 0, 0, 0, 0, 0, 0xD0, 0xD1, 0xD9, 0];
    let expected = record(without, &body(0x100, 0, 0), tail);
    assert_eq!(component_record(&own_control(Visibility::Public), false), expected);
    let private = own_control(Visibility::Private(Some(procedures())));
    assert_eq!(component_record(&private, true), expected);

    // No type information: the offset is recorded, nothing is written there.
    let empty = [0xE0, 0x38, 0, 0, 0, 0, 0, 0, 0, 0, 0xD0, 0xD1, 0xD9, 0xDD];
    assert_eq!(
        component_record(&own_control(Visibility::Private(None)), false),
        record(empty, &body(0x100, 0, 0), tail)
    );
}

#[test]
fn component_table_leaves_out_classes_without_a_record_and_removed_unused_ones() {
    let base = class(referenced(Licensing::Key(None), None));
    let used = base.clone();
    let unused = ComponentClass { used: false, short_name: b"U".to_vec(), ..base.clone() };
    let recordless = ComponentClass { has_runtime_record: false, ..base };
    let classes = [unused.clone(), recordless, used.clone()];
    assert_eq!(
        component_table(&classes, false),
        (join(&[&component_record(&unused, false), &component_record(&used, false)]), 2)
    );
    assert_eq!(component_table(&classes, true), (component_record(&used, true), 1));
    assert_eq!(component_table(&[], false), (Vec::new(), 0));
}

#[test]
#[should_panic(expected = "runs past the header")]
fn a_library_name_longer_than_the_header_is_not_handled() {
    let language = Language { library: vec![b'x'; HEADER_LENGTH], ..language() };
    header(ProjectType::Exe, "", false, &language, &names(), None, false);
}
