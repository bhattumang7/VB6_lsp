use vb6_compile::{form_descriptor_flags, ModuleOption};

#[test]
fn the_descriptor_flags_of_a_form_follow_its_compare_option() {
    for (option, flags) in [
        (ModuleOption::Neither, 0x0001_8003),
        (ModuleOption::TextCompare, 0x0001_8043),
        (ModuleOption::DatabaseCompare, 0x0001_8103),
    ] {
        assert_eq!(form_descriptor_flags(option), flags, "{option:?}");
    }
}
