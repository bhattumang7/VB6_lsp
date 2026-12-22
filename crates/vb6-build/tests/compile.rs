use vb6_build::{
    c2_command_line, code_generation_flags, intermediate_files, intermediate_number_base,
    intermediate_prefix, BuildOptions, C2SwitchesTooLong, CompileJob, EmitError,
    IntermediateEmitter, IntermediateJob, MissingEmitter, Optimization,
};

fn line(options: &BuildOptions) -> Result<Vec<u8>, C2SwitchesTooLong> {
    c2_command_line(&CompileJob {
        options,
        intermediate_prefix: b"C:\\t\\VB000007",
        source: b"Module1.bas",
        object: b"C:\\o\\Module1.OBJ",
    })
}

const PLAIN: &str = "C2   -il \"C:\\t\\VB000007\" -f \"Module1.bas\" -W 3 -Gy -G5 -Gs4096 -dos -Zl -Fo\"C:\\o\\Module1.OBJ\" -QIfdiv -ML -basic";

#[test]
fn default_switches() {
    assert_eq!(line(&BuildOptions::default()), Ok(PLAIN.into()));
}

#[test]
fn pentium_pro_selects_g6() {
    let options = BuildOptions {
        favor_pentium_pro: true,
        ..Default::default()
    };
    assert_eq!(line(&options), Ok(PLAIN.replace("-G5", "-G6").into_bytes()));
}

#[test]
fn debug_information_adds_zi_before_qifdiv() {
    let options = BuildOptions {
        debug_info: true,
        ..Default::default()
    };
    assert_eq!(
        line(&options),
        Ok(PLAIN.replace(" -QIfdiv", " -Zi -QIfdiv").into_bytes())
    );
}

#[test]
fn removing_the_division_check_drops_qifdiv() {
    let options = BuildOptions {
        remove_fdiv_check: true,
        ..Default::default()
    };
    assert_eq!(
        line(&options),
        Ok(PLAIN.replace(" -QIfdiv", "").into_bytes())
    );
}

#[test]
fn listing_goes_beside_the_intermediate_files() {
    let options = BuildOptions {
        assembly_listing: true,
        ..Default::default()
    };
    assert_eq!(
        line(&options),
        Ok(format!("{PLAIN} -FAaas -Fa \"C:\\t\\VB000007.asm\"").into_bytes())
    );
}

#[test]
fn every_switch_in_order_after_the_extra_ones() {
    let options = BuildOptions {
        c2_switches: b"-X -Y".to_vec(),
        favor_pentium_pro: true,
        debug_info: true,
        remove_fdiv_check: false,
        assembly_listing: true,
        ..Default::default()
    };
    assert_eq!(
        line(&options),
        Ok(b"C2 -X -Y  -il \"C:\\t\\VB000007\" -f \"Module1.bas\" -W 3 -Gy -G6 -Gs4096 -dos -Zl -Fo\"C:\\o\\Module1.OBJ\" -Zi -QIfdiv -ML -basic -FAaas -Fa \"C:\\t\\VB000007.asm\"".to_vec())
    );
}

#[test]
fn options_without_a_switch_leave_the_line_alone() {
    let options = BuildOptions {
        optimization: Optimization::None,
        no_aliasing: true,
        remove_bounds_checks: true,
        remove_overflow_checks: true,
        remove_float_checks: true,
        unrounded_float: true,
        multithreaded: true,
        dll: true,
        console: true,
        keep_temporary_files: true,
        ..Default::default()
    };
    assert_eq!(line(&options), Ok(PLAIN.into()));
}

#[test]
fn line_is_cut_at_999_bytes() {
    let options = BuildOptions {
        c2_switches: vec![b'x'; 960],
        ..Default::default()
    };
    let full = [b"C2 ".as_slice(), &[b'x'; 960], &PLAIN.as_bytes()[3..]].concat();
    assert_eq!(line(&options), Ok(full[..999].to_vec()));
}

#[test]
fn extra_switches_may_fill_the_buffer_but_not_overflow_it() {
    let options = BuildOptions {
        c2_switches: vec![b'x'; 995],
        ..Default::default()
    };
    let expected = [b"C2 ".as_slice(), &[b'x'; 995], b" "].concat();
    assert_eq!(expected.len(), 999);
    assert_eq!(line(&options), Ok(expected));

    let options = BuildOptions {
        c2_switches: vec![b'x'; 996],
        ..Default::default()
    };
    assert_eq!(line(&options), Err(C2SwitchesTooLong));
}

#[test]
fn flag_word_has_one_bit_per_option() {
    let none = BuildOptions {
        optimization: Optimization::None,
        ..Default::default()
    };
    assert_eq!(code_generation_flags(&none), 0);
    type Set = fn(&mut BuildOptions);
    let cases: [(Set, u32); 11] = [
        (|o| o.assembly_listing = true, 0x1),
        (|o| o.debug_info = true, 0x2),
        (|o| o.optimization = Optimization::Small, 0x4),
        (|o| o.no_aliasing = true, 0x8),
        (|o| o.optimization = Optimization::Fast, 0x14),
        (|o| o.remove_overflow_checks = true, 0x20),
        (|o| o.remove_float_checks = true, 0x40),
        (|o| o.favor_pentium_pro = true, 0x80),
        (|o| o.remove_fdiv_check = true, 0x100),
        (|o| o.multithreaded = true, 0x200),
        (|o| o.unrounded_float = true, 0x400),
    ];
    for (set, bits) in cases {
        let mut options = none.clone();
        set(&mut options);
        assert_eq!(code_generation_flags(&options), bits);
    }
}

#[test]
fn options_outside_code_generation_set_no_flag() {
    let options = BuildOptions {
        optimization: Optimization::None,
        native: true,
        dll: true,
        console: true,
        keep_temporary_files: true,
        remove_bounds_checks: true,
        ..Default::default()
    };
    assert_eq!(code_generation_flags(&options), 0);
}

#[test]
fn number_base_mixes_ticks_and_process_with_wrapping() {
    assert_eq!(intermediate_number_base(1, 1), 0x35ab + 0x1b5);
    assert_eq!(intermediate_number_base(0, 0), 0);
    let wrapped = (u64::from(u32::MAX) * 0x1b5 + u64::from(u32::MAX) * 0x35ab) as u32;
    assert_eq!(
        intermediate_number_base(u32::MAX, u32::MAX),
        wrapped % 0xdebad
    );
}

#[test]
fn prefix_adds_one_separator_and_six_digits() {
    assert_eq!(intermediate_prefix(b"C:\\t\\", 7), b"C:\\t\\VB000007");
    assert_eq!(intermediate_prefix(b"C:\\t", 977_836), b"C:\\t\\VB977836");
}

#[test]
fn five_intermediate_files() {
    assert_eq!(
        intermediate_files(b"p\\VB1"),
        ["p\\VB1GL", "p\\VB1SY", "p\\VB1EX", "p\\VB1IN", "p\\VB1DB"].map(|s| s.as_bytes().to_vec())
    );
}

#[test]
#[should_panic(expected = "intermediate files")]
fn the_content_writer_is_not_there_yet() {
    let files = intermediate_files(b"p");
    let _: Result<(), EmitError> = MissingEmitter.emit(&IntermediateJob {
        module_index: 0,
        files: &files,
        source: b"a",
        object: b"b",
        flags: 0,
    });
}
