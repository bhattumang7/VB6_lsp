use super::*;

fn text(value: &str) -> Constant {
    Constant::Str(value.to_string())
}

fn used(offset: u32, index: u16) -> ConstantUse {
    ConstantUse { offset, index }
}

/// `op <operand>` for each constant.
fn code_naming(constants: &[Constant]) -> Code {
    let mut code = Code::new();
    for constant in constants {
        code.push(0xaa);
        code.push_constant(constant.clone());
    }
    code
}

#[test]
fn operands_are_numbered_in_code_order_whatever_order_they_were_built_in() {
    let later = code_naming(&[text("b")]);
    let earlier = code_naming(&[text("a")]);
    let mut code = Code::new();
    code.append(&earlier);
    code.extend(later);
    let mut table = ConstantTable::default();
    let (bytes, uses) = table.number(code);
    assert_eq!(bytes, vec![0xaa, 0, 0, 0xaa, 1, 0]);
    assert_eq!(uses, vec![used(1, 0), used(4, 1)]);
    assert_eq!(table.into_entries(), vec![text("a"), text("b")]);
}

#[test]
fn equal_constants_share_an_entry_across_procedures_and_kinds_stay_apart() {
    let mut table = ConstantTable::default();
    let first = code_naming(&[Constant::Procedure(0), text("a"), Constant::Procedure(0)]);
    let (bytes, uses) = table.number(first);
    assert_eq!(bytes, vec![0xaa, 0, 0, 0xaa, 1, 0, 0xaa, 0, 0]);
    assert_eq!(uses, vec![used(1, 0), used(4, 1), used(7, 0)]);
    let second = code_naming(&[
        Constant::ClassDescriptor(7),
        Constant::Interface(7),
        text("a"),
        Constant::Descriptor(0),
        Constant::Descriptor(0),
    ]);
    let (bytes, uses) = table.number(second);
    assert_eq!(bytes, vec![0xaa, 2, 0, 0xaa, 3, 0, 0xaa, 1, 0, 0xaa, 4, 0, 0xaa, 4, 0]);
    assert_eq!(uses, vec![used(1, 2), used(4, 3), used(7, 1), used(10, 4), used(13, 4)]);
    assert_eq!(
        table.into_entries(),
        vec![
            Constant::Procedure(0),
            text("a"),
            Constant::ClassDescriptor(7),
            Constant::Interface(7),
            Constant::Descriptor(0),
        ]
    );
}

#[test]
fn a_slice_keeps_the_operands_that_start_in_it() {
    let code = code_naming(&[text("a"), text("b"), text("c")]);
    let mut table = ConstantTable::default();
    let (bytes, uses) = table.number(code.slice(3..6));
    assert_eq!(bytes, vec![0xaa, 0, 0]);
    assert_eq!(uses, vec![used(1, 0)]);
    assert_eq!(table.into_entries(), vec![text("b")]);
}

#[test]
fn the_table_holds_0x8000_entries() {
    let mut table = ConstantTable::default();
    for value in 0..0x8000 {
        assert_eq!(table.intern(Constant::Descriptor(value)), value as u16);
    }
    assert_eq!(table.intern(Constant::Descriptor(5)), 5);
}

#[test]
fn an_entry_past_the_limit_is_reported() {
    let mut table = ConstantTable::default();
    for value in 0..0x8000 {
        table.intern(Constant::Descriptor(value));
    }
    assert!(!table.overflowed());
    // An entry already there takes no new place.
    assert_eq!(table.intern(Constant::Descriptor(0x7fff)), 0x7fff);
    assert!(!table.overflowed());
    table.intern(Constant::Descriptor(0x8000));
    assert!(table.overflowed());
}
