use super::*;

#[test]
fn argument_type_code_index_0x13_is_zero() {
    assert_eq!(crate::tables::RT_ARG_COERCE_TYPE_CODE[0x13], 0x14);
    assert_eq!(argument_type_code(0x13), 0);
}

#[test]
fn argument_type_code_reads_the_table() {
    assert_eq!(argument_type_code(0x00), 0x05);
    assert_eq!(argument_type_code(0x08), 0x16);
    assert_eq!(argument_type_code(0x1f), 0x07);
}

#[test]
fn type_code_of_integer_string_and_object_arguments() {
    assert_eq!(type_code_for_parameter(&VbaType::Integer), Some(0));
    assert_eq!(type_code_for_parameter(&VbaType::String), Some(0));
    assert_eq!(type_code_for_parameter(&VbaType::Object), Some(0));
    assert_eq!(type_code_for_parameter(&VbaType::Long), None);
}

#[test]
fn no_coercion_when_types_already_match() {
    assert_eq!(types_already_match(1, 6), Some(true));
}

#[test]
fn plain_integer_reference_is_not_wrapped() {
    assert!(!needs_wrapper(0x60, 1));
}

#[test]
fn integer_type_needs_no_normalizing() {
    assert_eq!(type_needs_no_normalizing(6), Some(true));
    assert_eq!(type_needs_no_normalizing(2), None);
    assert_eq!(type_needs_no_normalizing(10), None);
}

#[test]
fn property_access_args_by_type_class() {
    assert_eq!(property_access_args(9), Some((1, 0)));
    assert_eq!(property_access_args(0x1d), None);
    assert_eq!(property_access_args(0), Some((2, 0)));
    assert_eq!(property_access_args(5), Some((2, 0)));
}

#[test]
fn only_library_members_need_a_member_check() {
    assert_eq!(member_check_is_clear(2), None);
    assert_eq!(member_check_is_clear(0), Some(true));
    assert_eq!(member_check_is_clear(5), Some(true));
}

#[test]
fn plain_local_is_not_a_dispatch_member() {
    assert_eq!(is_dispatch_member(0), Some(false));
    assert_eq!(is_dispatch_member(2), None);
}

#[test]
fn object_byval_let_adds_nothing_after_normalizing() {
    assert!(object_byval_let_is_noop());
}

#[test]
fn plain_object_variable_is_unchanged() {
    assert!(object_variable_needs_no_normalizing());
}

#[test]
fn matching_byref_types_bind_directly() {
    assert_eq!(
        byref_binds_directly(6, 6, true, 0x10),
        Some(true)
    );
    assert_eq!(
        byref_binds_directly(0x10, 0x10, true, 0x10),
        Some(true)
    );
    assert_eq!(
        byref_binds_directly(6, 0x10, true, 0x10),
        None
    );
    assert_eq!(
        byref_binds_directly(6, 6, false, 0x10),
        None
    );
    assert_eq!(
        byref_binds_directly(6, 6, true, 0),
        None
    );
}

#[test]
fn dereference_node_keeps_the_source_operand() {
    let (opcode, type_tag, word1_high16, aux, points_back) =
        dereference_node_shape(0, 0x0380008c);
    assert_eq!(opcode, 0x11);
    assert_eq!(type_tag, 0x17);
    assert_eq!(word1_high16, 0);
    assert_eq!(aux, [3, 0x0380008c]);
    assert!(points_back);
}

#[test]
fn dereference_node_emits_nothing() {
    assert_eq!(is_unemitted_dereference(0x11), Some(true));
    assert_eq!(is_unemitted_dereference(0x60), None);
}

#[test]
fn argument_class_of_each_type_and_passing_mode() {
    assert_eq!(argument_class(&VbaType::Integer, false), Some(7));
    assert_eq!(argument_class(&VbaType::String, false), Some(7));
    assert_eq!(argument_class(&VbaType::Integer, true), Some(4));
    assert_eq!(argument_class(&VbaType::Object, true), Some(9));
    assert_eq!(argument_class(&VbaType::Variant, false), Some(7));
    assert_eq!(argument_class(&VbaType::Variant, true), Some(4));
    assert_eq!(argument_class(&VbaType::String, true), None);
    assert_eq!(argument_class(&VbaType::Object, false), None);
    assert_eq!(argument_class(&VbaType::Long, false), None);
}

#[test]
fn plain_variant_variable_is_unchanged() {
    assert_eq!(
        variant_needs_no_normalizing(0x60, 0),
        Some(true)
    );
    assert_eq!(variant_needs_no_normalizing(0xf, 0), None);
    assert_eq!(variant_needs_no_normalizing(0x6b, 0), None);
    assert_eq!(variant_needs_no_normalizing(0x6a, 0), None);
    assert_eq!(
        variant_needs_no_normalizing(0x60, 0x20),
        None
    );
}
