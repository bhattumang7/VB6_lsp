//! Records holding members that are released or converted, and arrays of such records.

mod common;

use common::*;
use vb6_compile::*;

/// The `.text` section of a module of `text`.
fn text_section(text: &str) -> Section {
    let source = parse("Module1", text);
    let object = read(&compile(project(vec![source.module()])).unwrap());
    let section = object.sections.into_iter().find(|s| s.name == ".text");
    section.expect("a text section")
}

/// The one place `expected` stands at, comparing every byte but the four of each pointer.
fn find(section: &Section, expected: &[u8], pointers: &[usize]) -> usize {
    let places: Vec<usize> = (0..=section.data.len() - expected.len())
        .filter(|&at| {
            (0..expected.len()).all(|i| {
                pointers.iter().any(|&p| (p..p + 4).contains(&i))
                    || section.data[at + i] == expected[i]
            })
        })
        .collect();
    assert_eq!(places.len(), 1, "{expected:02x?} in {:02x?}", section.data);
    places[0]
}

/// The offset in the section that the pointer at `at` leads to.
fn pointee(section: &Section, at: usize) -> usize {
    let (_, target, kind) = section
        .relocations
        .iter()
        .find(|(offset, ..)| *offset as usize == at)
        .expect("a relocation");
    assert_eq!(*kind, 6);
    let addend = u32::from_le_bytes(section.data[at..at + 4].try_into().unwrap()) as usize;
    let base = match target.split_once('+') {
        Some((".text", base)) => usize::from_str_radix(base.trim_start_matches("0x"), 16).unwrap(),
        None if target == ".text" => 0,
        _ => panic!("{target}"),
    };
    base + addend
}

/// The pointers of the section between `from` and `from + len`, relative to `from`.
fn pointers(section: &Section, from: usize, len: usize) -> Vec<usize> {
    let mut all: Vec<usize> = section
        .relocations
        .iter()
        .map(|(offset, ..)| *offset as usize)
        .filter(|offset| (from..from + len).contains(offset))
        .map(|offset| offset - from)
        .collect();
    all.sort_unstable();
    all
}

/// Places a table, and checks the pointers it holds are exactly those at `at`.
fn table(section: &Section, expected: &str, at: &[usize]) -> usize {
    let expected = hex(expected);
    let found = find(section, &expected, at);
    assert_eq!(pointers(section, found, expected.len()), at);
    found
}

/// The table of a module whose one record variable `v` needs an entry with `flags`, and takes
/// `size` bytes of module data; returns where it stands.
fn record_variable(section: &Section, size: u8, flags: &str) -> usize {
    let text = format!(
        "28 00 {size:02x} 00 00 00 01 00 00 00 00 00 | 00 00 {flags} 00 00 ff ff \
         | 00 00 00 00 | 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00"
    );
    table(section, &text, &[0x14])
}

#[test]
fn strings_variants_and_objects_are_listed_in_the_layout() {
    let section = text_section(
        "Type T\n    s As String\n    n As Integer\n    v As Variant\n    o As Object\n\
         End Type\nDim v As T\n",
    );
    let layout = table(
        &section,
        "1e 00 1c 00 00 00 03 00 1c 00 04 2c \
         | 00 00 01 04 01 00 | 08 00 02 04 09 00 | 18 00 03 04 19 00",
        &[],
    );
    let variable = record_variable(&section, 0x20, "69 20");
    assert_eq!(pointee(&section, variable + 0x14), layout);
}

#[test]
fn a_fixed_length_string_numbers_itself_and_every_later_member() {
    let section = text_section(
        "Type T\n    a As Long\n    f As String * 3\n    b As Long\n    s As String\n\
         End Type\nDim v As T\n",
    );
    let layout = table(
        &section,
        "26 00 14 00 00 00 03 00 10 00 04 3c \
         | 04 00 0a 24 05 00 04 00 03 00 \
         | 0c 00 0b 24 04 00 08 00 \
         | 10 00 01 24 0d 00 0c 00",
        &[],
    );
    let variable = record_variable(&section, 0x18, "69 20");
    assert_eq!(pointee(&section, variable + 0x14), layout);
}

#[test]
fn every_numeric_type_is_listed_with_its_size_once_numbered() {
    let section = text_section(
        "Type T\n    f As String * 1\n    a As Byte\n    b As Boolean\n    c As Integer\n\
             d As Single\n    e As Double\n    g As Currency\n    h As Date\nEnd Type\nDim v As T\n",
    );
    table(
        &section,
        "4e 00 24 00 00 00 08 00 24 00 04 34 \
         | 00 00 0a 24 01 00 00 00 01 00 \
         | 02 00 0b 24 01 00 01 00 \
         | 04 00 0b 24 02 00 02 00 \
         | 06 00 0b 24 02 00 04 00 \
         | 08 00 0b 24 04 00 08 00 \
         | 0c 00 0b 24 08 00 0c 00 \
         | 14 00 0b 24 08 00 14 00 \
         | 1c 00 0b 24 08 00 1c 00",
        &[],
    );
}

#[test]
fn a_nested_record_points_at_its_own_layout() {
    let section = text_section(
        "Type Inner\n    s As String\nEnd Type\nType Outer\n    n As Long\n    i As Inner\n\
         End Type\nDim v As Outer\n",
    );
    let inner = table(&section, "12 00 04 00 00 00 01 00 04 00 04 2c | 00 00 01 04 01 00", &[]);
    let outer = table(
        &section,
        "28 00 08 00 00 00 01 00 08 00 04 3c | 04 00 69 24 05 00 04 00 00 00 00 00 \
         00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00",
        &[0x14],
    );
    assert_eq!(pointee(&section, outer + 0x14), inner);
    let variable = record_variable(&section, 0x0C, "69 20");
    assert_eq!(pointee(&section, variable + 0x14), outer);
}

#[test]
fn a_nested_record_with_nothing_to_release_records_its_size_once_numbered() {
    let section = text_section(
        "Type P\n    x As Long\n    y As Long\nEnd Type\nType Q\n    f As String * 1\n\
             p As P\nEnd Type\nDim v As Q\n",
    );
    let layout = table(
        &section,
        "32 00 0c 00 00 00 02 00 0c 00 04 34 \
         | 00 00 0a 24 01 00 00 00 01 00 \
         | 04 00 09 24 08 00 04 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00",
        &[],
    );
    let variable = record_variable(&section, 0x10, "49 20");
    assert_eq!(pointee(&section, variable + 0x14), layout);
}

#[test]
fn dynamic_array_members_name_their_elements() {
    let section = text_section(
        "Type T\n    a() As String\n    b() As String * 7\n    c() As Long\nEnd Type\nDim v As T\n",
    );
    let layout = table(
        &section,
        "2e 00 0c 00 00 00 03 00 0c 00 04 3c \
         | 00 00 05 05 01 00 00 00 01 00 \
         | 04 00 05 25 05 00 04 00 0a 20 00 00 07 00 \
         | 08 00 05 25 09 00 08 00 0b 20",
        &[],
    );
    let variable = record_variable(&section, 0x10, "69 20");
    assert_eq!(pointee(&section, variable + 0x14), layout);
}

#[test]
fn fixed_array_members_carry_their_descriptors() {
    let section = text_section(
        "Type T\n    s As String\n    a(1) As Long\n    w(2 To 3) As String\nEnd Type\nDim v As T\n",
    );
    let layout = table(
        &section,
        "6a 00 14 00 02 00 03 00 14 00 04 2c \
         | 00 00 01 04 01 00 \
         | 04 00 05 04 05 00 00 00 00 00 00 00 00 00 00 00 \
           01 00 96 00 04 00 00 00 00 00 00 00 00 00 00 00 02 00 00 00 00 00 00 00 03 00 00 00 \
         | 0c 00 05 04 0d 00 00 00 01 00 00 00 00 00 00 00 \
           01 00 96 01 04 00 00 00 00 00 00 00 00 00 00 00 02 00 00 00 02 00 00 00 08 00 00 00",
        &[],
    );
    let variable = record_variable(&section, 0x18, "69 20");
    assert_eq!(pointee(&section, variable + 0x14), layout);
}

#[test]
fn a_dynamic_array_of_records_points_at_their_layout() {
    let section =
        text_section("Type T\n    s As String\nEnd Type\nDim a() As T\n");
    let layout = table(&section, "12 00 04 00 00 00 01 00 04 00 04 2c | 00 00 01 04 01 00", &[]);
    let variable = table(
        &section,
        "2c 00 08 00 00 00 01 00 00 00 00 00 | 00 00 05 21 00 00 ff ff 69 20 00 00 \
         00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00",
        &[0x18],
    );
    assert_eq!(pointee(&section, variable + 0x18), layout);
}

#[test]
fn a_record_local_is_listed_with_its_layout() {
    let section = text_section(
        "Type T\n    s As String\nEnd Type\nSub S()\n    Dim v As T\nEnd Sub\n",
    );
    let layout = table(&section, "12 00 04 00 00 00 01 00 04 00 04 2c | 00 00 01 04 01 00", &[]);
    let frame = table(
        &section,
        "28 00 00 00 00 00 01 00 00 00 00 00 | 78 ff 69 20 00 00 ff ff \
         00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00",
        &[0x14],
    );
    assert_eq!(pointee(&section, frame + 0x14), layout);
}

#[test]
fn a_record_that_releases_nothing_has_no_entry() {
    let section = text_section(
        "Type T\n    x As Long\n    a(3) As Integer\nEnd Type\nDim v As T\n",
    );
    table(&section, "0c 00 10 00 00 00 00 00 00 00 00 00", &[]);
}

#[test]
fn a_member_array_of_two_dimensions_lists_the_last_one_first() {
    let section = text_section(
        "Type T\n    s As String\n    a(1, 2 To 4) As Long\n    z As String\nEnd Type\nDim v As T\n",
    );
    let layout = table(
        &section,
        "4c 00 20 00 01 00 03 00 20 00 04 2c \
         | 00 00 01 04 01 00 \
         | 04 00 05 04 05 00 00 00 00 00 00 00 00 00 00 00 \
           02 00 96 00 04 00 00 00 00 00 00 00 00 00 00 00 \
           03 00 00 00 02 00 00 00 02 00 00 00 00 00 00 00 03 00 00 00 \
         | 1c 00 01 04 1d 00",
        &[],
    );
    let variable = record_variable(&section, 0x24, "69 20");
    assert_eq!(pointee(&section, variable + 0x14), layout);
}

#[test]
fn a_member_array_of_fixed_length_strings_numbers_the_record() {
    let section = text_section(
        "Type T\n    a(1 To 2) As String * 5\n    s As String\nEnd Type\nDim v As T\n",
    );
    let layout = table(
        &section,
        "40 00 18 00 01 00 02 00 10 00 04 3c \
         | 00 00 05 24 01 00 00 00 0a 20 00 00 05 00 00 00 \
           01 00 96 00 0a 00 00 00 00 00 00 00 00 00 00 00 02 00 00 00 01 00 00 00 20 00 00 00 \
         | 14 00 01 24 0d 00 0c 00",
        &[],
    );
    let variable = record_variable(&section, 0x1C, "69 20");
    assert_eq!(pointee(&section, variable + 0x14), layout);
}

#[test]
fn every_declared_record_has_a_layout_whether_used_or_not() {
    let section = text_section(
        "Type Unused\n    s As String\nEnd Type\nType Plain\n    n As Long\nEnd Type\n\
         Sub S()\nEnd Sub\n",
    );
    let strings = table(&section, "12 00 04 00 00 00 01 00 04 00 04 2c | 00 00 01 04 01 00", &[]);
    let plain = table(&section, "0c 00 04 00 00 00 00 00 04 00 04 04", &[]);
    assert!(strings < plain, "layouts stand in declaration order");
}

#[test]
fn an_unused_record_that_cannot_be_described_is_refused() {
    let source = parse(
        "Module1",
        "Type U\n    x As Long\nEnd Type\nType T\n    a(9999) As Long\n    b(9999) As Long\nEnd Type\n",
    );
    let name = source.bound().type_decls[1].sym_id;
    let expected = Unsupported::VariableType {
        module: "Module1".to_owned(),
        vba_type: vb6_sema::sema::VbaType::UserDefined(name),
    };
    match compile(project(vec![source.module()])) {
        Err(CompileError::Unsupported(part)) => assert_eq!(part, expected),
        other => panic!("{other:?}"),
    }
}

#[test]
fn an_enumeration_member_of_a_numbered_layout_names_no_size() {
    let section = text_section(
        "Enum E\n    one\nEnd Enum\nType T\n    f As String * 1\n    e As E\nEnd Type\n\
         Dim v As T\n",
    );
    let layout = table(
        &section,
        "1e 00 08 00 00 00 02 00 08 00 04 34 \
         | 00 00 0a 24 01 00 00 00 01 00 \
         | 04 00 0b 24 ff ff 04 00",
        &[],
    );
    let variable = record_variable(&section, 0x0C, "49 20");
    assert_eq!(pointee(&section, variable + 0x14), layout);
}

#[test]
fn an_enumeration_member_before_the_numbering_one_is_not_listed() {
    let section = text_section(
        "Enum E\n    one\nEnd Enum\nType T\n    e As E\n    f As String * 1\nEnd Type\n",
    );
    table(
        &section,
        "16 00 08 00 00 00 01 00 08 00 04 34 | 04 00 0a 24 05 00 04 00 01 00",
        &[],
    );
}

/// The object file of two modules built from these texts.
fn two_modules(first: &str, second: &str) -> Result<Vec<u8>, CompileError> {
    let first = parse("Module1", first);
    let second = parse("Module2", second);
    compile(project(vec![first.module(), second.module()]))
}

fn text_of(object: Vec<u8>) -> Section {
    let section = read(&object).sections.into_iter().find(|s| s.name == ".text");
    section.expect("a text section")
}

#[test]
fn members_take_record_and_enumeration_types_of_an_earlier_module() {
    let types = "Public Enum E\n    one\nEnd Enum\nPublic Type Inner\n    s As String\nEnd Type\n";
    for (record, enumeration) in
        [("Inner", "E"), ("Module1.Inner", "Module1.E"), ("Project1.Inner", "Project1.E")]
    {
        let user = format!(
            "Type Outer\n    i As {record}\nEnd Type\n\
             Type Numbered\n    f As String * 1\n    e As {enumeration}\nEnd Type\n"
        );
        let section = text_of(two_modules(types, &user).unwrap());
        let inner = table(&section, "12 00 04 00 00 00 01 00 04 00 04 2c | 00 00 01 04 01 00", &[]);
        let outer = table(
            &section,
            "28 00 04 00 00 00 01 00 04 00 04 3c | 00 00 69 24 01 00 00 00 \
             | 00 00 00 00 | 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00 00",
            &[0x14],
        );
        assert_eq!(pointee(&section, outer + 0x14), inner, "{record}");
        table(
            &section,
            "1e 00 08 00 00 00 02 00 08 00 04 34 \
             | 00 00 0a 24 01 00 00 00 01 00 \
             | 04 00 0b 24 ff ff 04 00",
            &[],
        );
    }
}

#[test]
fn a_type_name_standing_for_two_types_in_one_module_is_refused() {
    let result = two_modules(
        "Public Type T\n    s As String\nEnd Type\n",
        "Private Type T\n    n As Long\nEnd Type\nType U\n    a As T\n    b As Module1.T\n\
         End Type\n",
    );
    match result {
        Err(CompileError::Unsupported(part)) => assert_eq!(
            part,
            Unsupported::TypeName { module: "Module2".to_owned(), name: "t".to_owned() }
        ),
        other => panic!("{other:?}"),
    }
}

/// `IID_IDispatch`.
const DISPATCH: [u8; 16] = [0, 4, 2, 0, 0, 0, 0, 0, 0xC0, 0, 0, 0, 0, 0, 0, 0x46];

/// Where the one copy of the interface of `Object` stands.
fn dispatch_interface(section: &Section) -> usize {
    find(section, &DISPATCH, &[])
}

#[test]
fn arrays_of_objects_share_the_interface_their_descriptors_name() {
    let section = text_section("Dim a(1) As Object\nDim b(2 To 4) As Object\n");
    let found = table(
        &section,
        "64 00 54 00 02 00 02 00 00 00 00 00 \
         | 10 00 05 00 00 00 00 00 03 00 00 00 00 00 00 00 \
         | 01 00 56 04 04 00 00 00 00 00 00 00 00 00 00 00 02 00 00 00 00 00 00 00 | 00 00 00 00 \
         | 38 00 05 00 00 00 00 00 03 00 00 00 00 00 00 00 \
         | 01 00 56 04 04 00 00 00 00 00 00 00 00 00 00 00 03 00 00 00 02 00 00 00 | 00 00 00 00",
        &[0x34, 0x60],
    );
    let interface = dispatch_interface(&section);
    assert_eq!(pointee(&section, found + 0x34), interface);
    assert_eq!(pointee(&section, found + 0x60), interface);
}

#[test]
fn an_array_of_objects_of_two_dimensions_names_its_interface_after_both_bounds() {
    let section = text_section("Dim a(1, 2) As Object\n");
    let found = table(
        &section,
        "40 00 34 00 01 00 01 00 00 00 00 00 \
         | 10 00 05 00 00 00 00 00 03 00 00 00 00 00 00 00 \
         | 02 00 56 04 04 00 00 00 00 00 00 00 00 00 00 00 \
         | 03 00 00 00 00 00 00 00 02 00 00 00 00 00 00 00 | 00 00 00 00",
        &[0x3c],
    );
    assert_eq!(pointee(&section, found + 0x3c), dispatch_interface(&section));
}

#[test]
fn a_record_member_array_of_objects_names_the_interface() {
    let section = text_section("Type T\n    a(1) As Object\nEnd Type\n");
    let found = table(
        &section,
        "38 00 08 00 01 00 01 00 08 00 04 0c \
         | 00 00 05 04 01 00 00 00 03 00 00 00 00 00 00 00 \
         | 01 00 56 04 04 00 00 00 00 00 00 00 00 00 00 00 02 00 00 00 00 00 00 00 | 00 00 00 00",
        &[0x34],
    );
    assert_eq!(pointee(&section, found + 0x34), dispatch_interface(&section));
}

#[test]
fn a_record_member_array_of_records_is_described_by_their_size() {
    let section = text_section(
        "Type U\n    x As Long\nEnd Type\nType T\n    a(1) As U\nEnd Type\n",
    );
    table(
        &section,
        "34 00 08 00 01 00 01 00 08 00 04 04 \
         | 00 00 05 04 01 00 00 00 00 00 00 00 00 00 00 00 \
         | 01 00 16 00 04 00 00 00 00 00 00 00 00 00 00 00 02 00 00 00 00 00 00 00",
        &[],
    );
}
