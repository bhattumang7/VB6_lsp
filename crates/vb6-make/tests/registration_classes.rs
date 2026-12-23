use encoding_rs::WINDOWS_1252;
use vb6_formats::vbp::ProjectType;
use vb6_make::program::{
    class_flags, registration_data, registration_data_with_classes, ClassRegistration, LicenceKey,
    Registration, TypeLibrary,
};

fn input() -> Registration<'static> {
    Registration {
        kind: ProjectType::OleDll,
        project_name: b"P",
        description: None,
        help_file: None,
        library: TypeLibrary { id: [0x11; 16], major: 1, minor: 0, flags: 0 },
        code_page: WINDOWS_1252,
    }
}

fn plain(name: &'static [u8]) -> ClassRegistration<'static> {
    ClassRegistration {
        name,
        description: None,
        creation: 1,
        extra: 0x0403_0201,
        class_id: [0x22; 16],
        interfaces: &[[0x33; 16]],
        source_interfaces: &[],
        misc_status: 0x0807_0605,
        flags: 0x1000,
        toolbox_bitmap: 30000,
        default_icon: 7,
        licence: None,
    }
}

fn set(data: &mut Vec<u8>, at: usize, bytes: &[u8]) {
    if data.len() < at + bytes.len() {
        data.resize(at + bytes.len(), 0);
    }
    data[at..at + bytes.len()].copy_from_slice(bytes);
}

fn dword(data: &mut Vec<u8>, at: usize, value: u32) {
    set(data, at, &value.to_le_bytes());
}

fn word(data: &mut Vec<u8>, at: usize, value: u16) {
    set(data, at, &value.to_le_bytes());
}

/// The header of [`input`]: 0x2c bytes, the project name at 0x30 and the empty help file
/// directory at 0x38.
fn header() -> Vec<u8> {
    let data = registration_data(&input());
    assert_eq!(data.len(), 0x39);
    data
}

#[test]
fn no_classes_leave_the_data_as_it_is() {
    assert_eq!(registration_data_with_classes(&input(), &[]), header());
}

#[test]
fn a_class_without_description_sources_or_licence() {
    let mut expected = header();
    dword(&mut expected, 0, 0x40);
    set(&mut expected, 0x40, &[0; 0x44]);
    // The name follows the record, the interface follows the name.
    set(&mut expected, 0x88, b"C\0");
    set(&mut expected, 0x90, &[0x33; 16]);
    dword(&mut expected, 0x40 + 0x04, 0x88);
    dword(&mut expected, 0x40 + 0x0C, 1);
    dword(&mut expected, 0x40 + 0x10, 0x0403_0201);
    set(&mut expected, 0x40 + 0x14, &[0x22; 16]);
    dword(&mut expected, 0x40 + 0x24, 1);
    dword(&mut expected, 0x40 + 0x28, 0x90);
    word(&mut expected, 0x40 + 0x38, 0x1000);
    assert_eq!(registration_data_with_classes(&input(), &[plain(b"C")]), expected);
}

#[test]
fn every_part_of_two_classes() {
    let control = ClassRegistration {
        description: Some(b"D"),
        creation: 2,
        source_interfaces: &[[0x44; 16], [0x55; 16]],
        flags: class_flags::CONTROL | class_flags::DOCUMENT_OBJECT,
        licence: Some(LicenceKey { id: [0x66; 16], key: b"key" }),
        ..plain(b"A")
    };
    let empty = ClassRegistration { interfaces: &[], creation: 0, ..plain(b"B") };

    let mut expected = header();
    dword(&mut expected, 0, 0x40);
    set(&mut expected, 0x40, &[0; 0x44]);
    // Licence, name, interfaces, source interfaces, description.
    set(&mut expected, 0x88, &[0x66; 16]);
    dword(&mut expected, 0x98, 3);
    set(&mut expected, 0x9C, b"key");
    set(&mut expected, 0xA0, b"A\0");
    set(&mut expected, 0xA8, &[0x33; 16]);
    set(&mut expected, 0xB8, &[0x44; 16]);
    set(&mut expected, 0xC8, &[0x55; 16]);
    set(&mut expected, 0xD8, b"D\0");
    for (at, value) in [
        (0x00, 0xE0),
        (0x04, 0xA0),
        (0x08, 0xD8),
        (0x0C, 2),
        (0x10, 0x0403_0201),
        (0x24, 1),
        (0x28, 0xA8),
        (0x2C, 0xB8),
        (0x30, 2),
        (0x34, 0x0807_0605),
        (0x40, 0x88),
    ] {
        dword(&mut expected, 0x40 + at, value);
    }
    set(&mut expected, 0x40 + 0x14, &[0x22; 16]);
    word(&mut expected, 0x40 + 0x38, 0xA000);
    word(&mut expected, 0x40 + 0x3A, 30000);
    word(&mut expected, 0x40 + 0x3C, 7);
    word(&mut expected, 0x40 + 0x3E, 1);
    // The second record. An empty interface table still has its place.
    set(&mut expected, 0xE0, &[0; 0x44]);
    set(&mut expected, 0x128, b"B\0");
    set(&mut expected, 0x12A, &[0; 6]);
    dword(&mut expected, 0xE0 + 0x04, 0x128);
    dword(&mut expected, 0xE0 + 0x10, 0x0403_0201);
    set(&mut expected, 0xE0 + 0x14, &[0x22; 16]);
    dword(&mut expected, 0xE0 + 0x28, 0x130);
    word(&mut expected, 0xE0 + 0x38, 0x1000);

    assert_eq!(registration_data_with_classes(&input(), &[control, empty]), expected);
}

#[test]
fn which_values_a_class_records_depends_on_its_flags() {
    // (flags, misc status, toolbox bitmap, default icon)
    let cases = [
        (class_flags::CONTROL, 0x0807_0605, 30000, 0),
        (class_flags::DOCUMENT_OBJECT, 0x0807_0605, 0, 7),
        (class_flags::CONTROL | class_flags::NOT_PUBLIC, 0, 0, 0),
        (class_flags::DOCUMENT_OBJECT | class_flags::NOT_PUBLIC, 0, 0, 7),
        (0, 0, 0, 0),
    ];
    for (flags, misc_status, bitmap, icon) in cases {
        let data = registration_data_with_classes(
            &input(),
            &[ClassRegistration { flags, ..plain(b"C") }],
        );
        let mut expected = registration_data_with_classes(&input(), &[ClassRegistration { flags: 0, ..plain(b"C") }]);
        dword(&mut expected, 0x40 + 0x34, misc_status);
        word(&mut expected, 0x40 + 0x38, flags);
        word(&mut expected, 0x40 + 0x3A, bitmap);
        word(&mut expected, 0x40 + 0x3C, icon);
        assert_eq!(data, expected, "flags {flags:#x}");
    }
}
