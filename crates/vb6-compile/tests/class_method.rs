use vb6_compile::{
    method_description, method_places, method_stub, public_type, sink_entry, table_entry,
    ClassEvent, ClassProcedure, MethodParameter, MethodPlace, ProcedureKind, PublicMember,
    PublicType,
};
use vb6_image::{ArenaId, Body, ProcCode, Ref};
use vb6_object::ObjectBuilder;
use vb6_sema::sema::VbaType;

fn ty(vba: VbaType) -> PublicType {
    public_type(&vba).unwrap()
}

fn sub(name: &str, public: bool, parameters: Vec<MethodParameter>) -> ClassProcedure {
    let (kind, result) = (ProcedureKind::Sub, None);
    ClassProcedure { name: name.to_owned(), public, handles: None, kind, result, parameters }
}

fn parameter(name: &str, vba: VbaType, by_value: bool) -> MethodParameter {
    MethodParameter { name: name.to_owned(), ty: ty(vba), by_value, optional: false, default: None }
}

fn variable(name: &str, vba: VbaType, position: u16) -> PublicMember {
    PublicMember { name: name.to_owned(), ty: ty(vba), position, offset: 0x34, class: None }
}

fn at(record: usize) -> Ref {
    Ref { arena: ArenaId(0), record, offset: 0 }
}

#[test]
fn public_procedures_follow_the_variables_and_the_others_come_last() {
    let variables = [variable("Count", VbaType::Long, 0), variable("Value", VbaType::Variant, 1)];
    let subs = [
        sub("Hidden", false, Vec::new()),
        sub("First", true, Vec::new()),
        sub("Other", false, Vec::new()),
        sub("Second", true, Vec::new()),
    ];
    let places = method_places(&variables, &subs).unwrap();

    // Eight bytes of functions for the `Long` and twelve for the `Variant` from 0x1C.
    let slots: Vec<u16> = places.iter().map(|place| place.slot).collect();
    assert_eq!(slots, [0x38, 0x30, 0x3C, 0x34]);
    let ids: Vec<i32> = places.iter().map(|place| place.id).collect();
    assert_eq!(ids, [0x6003_0000, 0x6003_0001, 0x6003_0002, 0x6003_0003]);
}

#[test]
fn an_object_variable_takes_three_entries_ahead_of_the_procedures() {
    let variables = [variable("Item", VbaType::Object, 0)];
    let subs = [sub("Hidden", false, Vec::new()), sub("Go", true, Vec::new())];
    let places = method_places(&variables, &subs).unwrap();
    assert_eq!(
        places,
        [
            MethodPlace { id: 0x6003_0000, slot: 0x2C },
            MethodPlace { id: 0x6003_0001, slot: 0x28 },
        ]
    );
}

#[test]
fn an_object_parameter_has_its_element_marked_when_passed_by_reference() {
    let parameters = vec![
        parameter("a", VbaType::Object, true),
        parameter("b", VbaType::Object, false),
    ];
    let place = MethodPlace { id: 0x6003_0000, slot: 0x1C };
    let method = method_description(&sub("Go", true, parameters), place, &[at(1), at(2)]).unwrap();

    let mut expected = vec![0; 0x20];
    expected[0x00] = 2 << 2;
    expected[0x02] = 0x1D;
    expected[0x04..0x06].copy_from_slice(&[0xFF, 0xFF]);
    expected[0x0C..0x10].copy_from_slice(&[0x00, 0x00, 0x03, 0x60]);
    expected.extend([0x1E, 0x1B, 0x3B]);
    assert_eq!(method.data, expected);
    assert_eq!(method.parameters, [Some(at(1)), Some(at(2))]);
    assert!(method.element_links.is_empty());
}

#[test]
fn a_private_procedure_of_a_class_without_variables_takes_the_first_entry() {
    let places = method_places(&[], &[sub("Class_Initialize", false, Vec::new())]).unwrap();
    assert_eq!(places, [MethodPlace { id: 0x6003_0000, slot: 0x1C }]);
}

#[test]
fn the_description_of_a_public_sub_without_parameters() {
    let place = MethodPlace { id: 0x6003_0001, slot: 0x20 };
    let method = method_description(&sub("Go", true, Vec::new()), place, &[]).unwrap();

    let mut expected = vec![0; 0x21];
    expected[0x02] = 0x21; // the entry's place, and that it is public
    expected[0x04..0x06].copy_from_slice(&[0xFF, 0xFF]);
    expected[0x0C..0x10].copy_from_slice(&[0x01, 0x00, 0x03, 0x60]);
    expected[0x20] = 0x1E;
    assert_eq!(method.data, expected);
    assert_eq!(method.constants, None);
    assert_eq!(method.parameters, []);
    assert_eq!(method.link_14, None);
    assert_eq!(method.link_18, None);
    assert!(method.element_links.is_empty());
}

#[test]
fn parameters_have_one_element_each_marked_when_passed_by_reference() {
    let types = [
        (VbaType::Byte, 0x05),
        (VbaType::Boolean, 0x03),
        (VbaType::Integer, 0x06),
        (VbaType::Long, 0x08),
        (VbaType::Single, 0x0A),
        (VbaType::Double, 0x0B),
        (VbaType::Date, 0x0C),
        (VbaType::Currency, 0x0D),
        (VbaType::Variant, 0x0F),
        (VbaType::String, 0x10),
    ];
    for by_value in [true, false] {
        let parameters = types
            .iter()
            .enumerate()
            .map(|(i, (vba, _))| parameter(&format!("p{i}"), vba.clone(), by_value))
            .collect();
        let names: Vec<Ref> = (0..types.len()).map(at).collect();
        let place = MethodPlace { id: 0x6003_0000, slot: 0x1C };
        let method = method_description(&sub("Go", true, parameters), place, &names).unwrap();

        let flag = if by_value { 0 } else { 0x20 };
        let mut expected = vec![0; 0x21];
        expected[0x00] = 10 << 2;
        expected[0x02] = 0x1D;
        expected[0x04..0x06].copy_from_slice(&[0xFF, 0xFF]);
        expected[0x0C..0x10].copy_from_slice(&[0, 0, 3, 0x60]);
        expected[0x20] = 0x1E;
        expected.extend(types.iter().map(|(_, element)| element | flag));
        assert_eq!(method.data, expected, "by value: {by_value}");
        assert_eq!(method.parameters, names.iter().copied().map(Some).collect::<Vec<_>>());
    }
}

#[test]
fn a_private_sub_has_no_description() {
    let place = MethodPlace { id: 0x6003_0000, slot: 0x1C };
    assert!(method_description(&sub("Go", false, Vec::new()), place, &[]).is_none());
}

#[test]
#[should_panic(expected = "one name per parameter")]
fn a_parameter_without_a_name_record_is_refused() {
    let parameters = vec![parameter("a", VbaType::Long, true)];
    let place = MethodPlace { id: 0x6003_0000, slot: 0x1C };
    method_description(&sub("Go", true, parameters), place, &[]);
}

#[test]
fn a_stub_takes_nothing_from_its_object_unless_it_handles_an_event_of_the_class() {
    let section = ObjectBuilder::new(b"MSVBVM60.DLL").add_section(vb6_object::SectionFlags(1));
    let code = ProcCode { section, code_len: 8 };
    for (handles, adjustment) in [
        (None, 0),
        (Some(ClassEvent::Initialize), 0xFFFF),
        (Some(ClassEvent::Terminate), 0xFFFF),
    ] {
        let mut procedure = sub("Go", false, Vec::new());
        procedure.handles = handles;
        let record = method_stub(b"Class1", b"Go", &procedure, code);

        assert_eq!(record.name.as_deref(), Some(&b"?Go@Class1@@AAGXXZ"[..]));
        let Body::MethodStub { len, proc, slot } = record.body else {
            panic!("a method stub");
        };
        assert_eq!((len, proc.section, proc.code_len, slot), (25, section, 8, adjustment));
    }
}

#[test]
fn the_table_points_past_the_adjustment_and_the_sink_at_it() {
    assert_eq!(table_entry(at(3)), Ref { offset: 11, ..at(3) });
    assert_eq!(sink_entry(at(3)), Ref { offset: 4, ..at(3) });
}

#[test]
fn a_result_is_one_more_parameter_without_a_name() {
    for (kind, first) in [(ProcedureKind::Function, 2 << 2), (ProcedureKind::PropertyGet, 2 << 2 | 1)]
    {
        let procedure = ClassProcedure {
            kind,
            result: Some(ty(VbaType::Variant)),
            ..sub("Go", true, vec![parameter("i", VbaType::Long, true)])
        };
        let place = MethodPlace { id: 0x6003_0000, slot: 0x1C };
        let method = method_description(&procedure, place, &[at(1)]).unwrap();

        let mut expected = vec![0; 0x20];
        expected[0x00] = first;
        expected[0x01] = 1;
        expected[0x02] = 0x1D;
        expected[0x04..0x06].copy_from_slice(&[0xFF, 0xFF]);
        expected[0x0C..0x10].copy_from_slice(&[0, 0, 3, 0x60]);
        expected.extend([0x1E, 0x08, 0x2F]);
        assert_eq!(method.data, expected, "{kind:?}");
        assert_eq!(method.parameters, [Some(at(1)), None]);
        assert!(method.element_links.is_empty());
    }
}
