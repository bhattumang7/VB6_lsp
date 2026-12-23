use vb6_make::program::{class_flags, ClassRegistration};

#[test]
fn a_plain_multi_use_class_has_every_registration_value() {
    let interfaces = [[0x33; 16]];
    let sources = [[0x44; 16], [0x55; 16]];
    let class = ClassRegistration::plain_multi_use(
        b"Thing",
        Some(b"Does things"),
        [0x22; 16],
        &interfaces,
        &sources,
        0x0201,
    );
    assert_eq!(
        class,
        ClassRegistration {
            name: b"Thing",
            description: Some(b"Does things"),
            creation: 2,
            extra: 0x0000_0201,
            class_id: [0x22; 16],
            interfaces: &[[0x33; 16]],
            source_interfaces: &[[0x44; 16], [0x55; 16]],
            misc_status: 0,
            flags: 0x1000,
            toolbox_bitmap: 0,
            default_icon: 0,
            licence: None,
        }
    );
    assert_eq!(class.flags, class_flags::PROGRAMMABLE);
}

#[test]
fn the_last_module_position_fills_only_the_low_half() {
    let class = ClassRegistration::plain_multi_use(b"A", None, [0; 16], &[], &[], u16::MAX);
    assert_eq!(class.extra, 0x0000_FFFF);
}

#[test]
fn a_class_without_a_description_or_sources_keeps_them_empty() {
    let class = ClassRegistration::plain_multi_use(b"A", None, [0; 16], &[], &[], 0);
    assert_eq!(
        class,
        ClassRegistration {
            name: b"A",
            description: None,
            creation: 2,
            extra: 0,
            class_id: [0; 16],
            interfaces: &[],
            source_interfaces: &[],
            misc_status: 0,
            flags: 0x1000,
            toolbox_bitmap: 0,
            default_icon: 0,
            licence: None,
        }
    );
}
