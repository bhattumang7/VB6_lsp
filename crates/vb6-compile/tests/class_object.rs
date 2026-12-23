use vb6_codegen::module_data::{DataItem, DataKind};
use vb6_compile::{class_descriptor_flags, instance_layout, ClassFacts, ModuleOption};
use vb6_image::{ArenaId, PrivateObject, Ref};

fn at(record: usize) -> Ref {
    Ref {
        arena: ArenaId(record),
        record,
        offset: 0,
    }
}

fn facts() -> ClassFacts {
    ClassFacts {
        link: at(1),
        coclass: at(2),
        interface: at(3),
        events: at(4),
        source_name: at(5),
        module_name: b"Class1".to_vec(),
        storage: 0x40,
    }
}

#[test]
fn a_class_without_members_has_one_interface_and_itself_as_event_source() {
    let mut data = vec![0xAB; 0x78];
    let optional = facts().optional_info(&mut data, Vec::new(), [None, None]);

    let mut expected = vec![0xAB; 0x38];
    expected.resize(0x78, 0);
    expected[0x38] = 1;
    expected[0x48] = 1;
    expected[0x58] = 1;
    expected[0x64] = 0x0C;
    expected[0x66] = 0x10;
    assert_eq!(data, expected);

    assert_eq!(optional.link_3c, Some(at(1)));
    assert_eq!(optional.list_44, vec![Some(at(2))]);
    assert_eq!(optional.interfaces, vec![Some(at(3))]);
    assert_eq!(optional.source_interfaces, vec![]);
    assert_eq!(optional.resource_name, b"Class1");
    assert_eq!(optional.event_links, vec![]);
    assert_eq!(optional.event_link_name, None);
    assert_eq!(optional.data_symbol.offset, 0x48);
    assert_eq!(optional.data_symbol.name, None);

    assert_eq!(optional.controls.len(), 1);
    let source = &optional.controls[0];
    assert_eq!(
        source.data,
        [
            0x40, 0, 2, 0, // flags, event count
            0xFF, 0xFF, 0xFF, 0xFF, // 0x04
            0, 0, 0, 0, // identifier link
            0xFF, 0xFF, 0xFF, 0xFF, // 0x0C
            0, 0, 0, 0, // 0x10, 0x12
            0, 0, 0, 0, // 0x14
            0, 0, 0, 0, // handler table link
            0, 0, 0, 0, // 0x1C
            0, 0, 0, 0, // name link
            0xFF, 0xFF, 0xFF, 0xFF, // 0x24
        ]
    );
    assert_eq!(source.guid, Some(at(4)));
    assert_eq!(source.table, Vec::<u8>::new());
    assert_eq!(source.name, Some(at(5)));
    assert_eq!(source.events, vec![None, None]);
}

#[test]
fn the_descriptor_flags_of_a_class_follow_its_compare_option() {
    for (option, flags) in [
        (ModuleOption::Neither, 0x0011_8003),
        (ModuleOption::TextCompare, 0x0011_8043),
        (ModuleOption::DatabaseCompare, 0x0011_8103),
    ] {
        assert_eq!(class_descriptor_flags(option, false), flags, "{option:?}");
    }
}

#[test]
#[should_panic(expected = "the record has its optional part")]
fn a_record_without_the_optional_part_is_refused() {
    facts().optional_info(&mut [0; 0x38], Vec::new(), [None, None]);
}

#[test]
fn the_private_object_of_a_class_without_members() {
    let private = private_object(false, &[], 0);

    let mut expected = [0; 0x40];
    expected[0x08..0x0C].copy_from_slice(&[0xFF; 4]);
    expected[0x38] = 0x3C;
    expected[0x3C] = 4;
    assert_eq!(private.data, expected);
    assert_eq!(private.info, at(7));
    assert_eq!(private.link_2c, None);
    assert!(private.variables.is_empty());
    assert!(private.methods.is_empty());
    assert!(private.events.is_empty());
    assert!(private.links_28.is_empty());
}

#[test]
fn the_private_object_says_whether_the_class_is_creatable() {
    let mut expected = private_object(false, &[], 0).data;
    expected[0x3D] = 1;
    assert_eq!(private_object(true, &[], 0).data, expected);
}

fn private_object(creatable: bool, items: &[DataItem], variables: u16) -> PrivateObject {
    let instance = instance_layout(items).unwrap();
    let variables = (0..variables).map(|_| None).collect();
    ClassFacts::private_object(at(7), creatable, &instance, variables, Vec::new())
}

#[test]
fn the_private_object_counts_variables_that_have_no_description() {
    let long = DataItem { kind: DataKind::Long, is_public: false };
    let private = private_object(false, &[long.clone(), long], 2);

    let mut expected = [0; 0x40];
    expected[0x08..0x0C].copy_from_slice(&[0xFF; 4]);
    expected[0x10] = 2;
    expected[0x38] = 0x44;
    expected[0x3C] = 4;
    assert_eq!(private.data, expected);
    assert_eq!(private.variables.len(), 2);
    assert!(private.variables.iter().all(Option::is_none));
}

#[test]
fn the_handlers_of_a_class_are_in_its_event_sink_and_its_entries_in_its_table() {
    let mut data = vec![0; 0x78];
    let entries = vec![Some(at(8)), Some(at(9))];
    let optional = facts().optional_info(&mut data, entries.clone(), [Some(at(10)), Some(at(11))]);

    assert_eq!(data[0x60..0x64], [2, 0, 0, 0]);
    assert_eq!(optional.event_links, entries);
    assert_eq!(optional.controls[0].events, vec![Some(at(10)), Some(at(11))]);
}
