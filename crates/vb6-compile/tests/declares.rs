//! The records of `Declare` statements.

mod common;

use common::*;
use vb6_compile::{
    compile_project_with_classes, ClassIdentity, ClassModule, CompileError, Unsupported,
};

fn compiled(modules: &[(&'static str, &str)]) -> Result<Object, CompileError> {
    let sources: Vec<Source> = modules.iter().map(|(name, text)| parse(name, text)).collect();
    compile(project(sources.iter().map(Source::module).collect())).map(|bytes| read(&bytes))
}

fn refusal(modules: &[(&'static str, &str)]) -> Unsupported {
    match compiled(modules) {
        Err(CompileError::Unsupported(part)) => part,
        Err(other) => panic!("{other:?}"),
        Ok(_) => panic!("compiled"),
    }
}

/// The relocations of the code section that start inside `range`.
fn pointers(object: &Object, range: std::ops::Range<u32>) -> Vec<(u32, &str)> {
    let mut all = relocations(object.section(".text"));
    all.retain(|(at, _)| range.contains(at));
    all
}

fn spelling(name: &str) -> Unsupported {
    Unsupported::DeclareSpelling { name: name.to_owned() }
}

#[test]
fn imports_by_name_and_ordinal_have_records_without_being_called() {
    let object = compiled(&[(
        "Module1",
        "Declare Sub Beep Lib \"kernel32\" ()\n\
         Declare Function Tick Lib \"kernel32\" Alias \"#5\" () As Long\n\
         Declare Sub Other Lib \"kernel32\" Alias \"Beep\" ()\n\
         Sub S()\nEnd Sub\n",
    )])
    .unwrap();
    let text = object.section(".text");

    // The external table: the latest record first. `Other` imports what `Beep` does.
    assert_eq!(text.data[0x18..0x28], hex("07 00 00 00 00 00 00 00  07 00 00 00 00 00 00 00"));
    assert_eq!(pointers(&object, 0x18..0x28), [(0x1C, ".text+0x164"), (0x24, ".text+0x130")]);
    // Four slots, three of them `Declare` statements.
    assert_eq!(text.data[0x48..0x4A], hex("04 00"));
    let expected = joined(&[
        // The library and the function name, each a length, the bytes and a zero.
        (0x00, hex("09 00 00 00 | 6b 65 72 6e 65 6c 33 32 00 00 00 00")),
        (0x10, hex("05 00 00 00 | 42 65 65 70 00 00 00 00")),
        // Library, name, ordinal, flags (bound to the stub), cache, then the stub.
        (0x1C, hex("00 00 00 00  00 00 00 00  00 00 04 00  00 00 00 00  00 00 00 00")),
        (0x30, vec![0; 4]),
        (0x34, hex("a1 00 00 00 00 0b c0 74 02 ff e0 68 00 00 00 00")),
        (0x44, hex("b8 00 00 00 00 ff d0 ff e0 00 00 00")),
        // Ordinal 5: no name, the flag of an import by ordinal.
        (0x50, hex("00 00 00 00  00 00 00 00  05 00 06 00  00 00 00 00  00 00 00 00")),
        (0x64, vec![0; 4]),
        (0x68, hex("a1 00 00 00 00 0b c0 74 02 ff e0 68 00 00 00 00")),
        (0x78, hex("b8 00 00 00 00 ff d0 ff e0 00 00 00")),
    ]);
    assert_eq!(text.data[0x114..0x198], expected[..]);
    assert_eq!(
        pointers(&object, 0x114..0x198),
        [
            (0x130, ".text+0x118"),
            (0x134, ".text+0x128"),
            (0x13C, ".bss+0x2c4"),
            (0x149, ".bss+0x2cc"),
            (0x154, ".text+0x130"),
            (0x159, ".text+0x0"),
            (0x164, ".text+0x118"),
            (0x170, ".bss+0x2d0"),
            (0x17D, ".bss+0x2d8"),
            (0x188, ".text+0x164"),
            (0x18D, ".text+0x0"),
        ]
    );
    // The count of external records.
    assert_eq!(text.data[0x3DC..0x3E0], hex("02 00 00 00"));
}

#[test]
fn modules_share_the_records_of_equal_imports() {
    let one = compiled(&[("Module1", "Private Declare Sub Beep Lib \"kernel32\" ()\n")]).unwrap();
    let two = compiled(&[
        ("Module1", "Private Declare Sub Beep Lib \"kernel32\" ()\n"),
        ("Module2", "Private Declare Sub Beep Lib \"kernel32\" Alias \"Beep\" ()\n"),
    ])
    .unwrap();
    let stubs = |object: &Object| {
        let data = &object.section(".text").data;
        data.windows(5).filter(|part| *part == hex("a1 00 00 00 00")).count()
    };
    assert_eq!((stubs(&one), stubs(&two)), (1, 1));
}

#[test]
fn an_alias_is_kept_as_written_whatever_the_declared_name() {
    let object = compiled(&[(
        "Module1",
        "Declare Sub Sound Lib \"kernel32\" Alias \"beep\" ()\nSub Beep()\nEnd Sub\n",
    )])
    .unwrap();
    let data = &object.section(".text").data;
    assert!(data.windows(9).any(|part| part == hex("05 00 00 00 62 65 65 70 00")));
}

#[test]
fn a_name_written_with_two_spellings_is_refused() {
    let declare = |lib: &str| format!("Private Declare Sub Beep Lib \"{lib}\" ()\n");
    let (lower, upper) = (declare("user32"), declare("User32"));
    assert_eq!(refusal(&[("Module1", &lower), ("Module2", &upper)]), spelling("User32"));
    // A variable, a module and the project named as the library but for letter case.
    let variable = format!("{lower}Dim User32 As Long\n");
    assert_eq!(refusal(&[("Module1", &variable)]), spelling("user32"));
    assert_eq!(refusal(&[("Module1", &declare("module1"))]), spelling("module1"));
    assert_eq!(refusal(&[("Module1", &declare("PROJECT1"))]), spelling("PROJECT1"));
}

/// The relocation targets of one import's records, by the offset from its library text; the
/// places in uninitialised data are named by their section.
fn import_pointers(object: &Object, start: u32) -> Vec<(u32, &str)> {
    pointers(object, start..start + 0x50)
        .into_iter()
        .map(|(at, target)| {
            (at - start, if target.starts_with(".bss+") { ".bss" } else { target })
        })
        .collect()
}

/// Checks that the program of `text` holds the records of one import of `name` from `kernel32`
/// by name, `name` being its counted and filled bytes.
fn check_imports_name(text: &str, name: &str) {
    let object = compiled(&[("Module1", text)]).unwrap();
    let library = hex("09 00 00 00 6b 65 72 6e 65 6c 33 32 00 00 00 00");
    let data = &object.section(".text").data;
    let found: Vec<usize> =
        (0..data.len()).filter(|&at| data[at..].starts_with(&library)).collect();
    assert_eq!(found.len(), 1, "{text}");
    let start = found[0];
    let expected = joined(&[
        (0x00, library),
        (0x10, hex(name)),
        (0x1C, hex("00 00 00 00  00 00 00 00  00 00 04 00  00 00 00 00  00 00 00 00")),
        (0x30, vec![0; 4]),
        (0x34, hex("a1 00 00 00 00 0b c0 74 02 ff e0 68 00 00 00 00")),
        (0x44, hex("b8 00 00 00 00 ff d0 ff e0 00 00 00")),
    ]);
    assert_eq!(data[start..start + 0x50], expected[..], "{text}");
    let start = start as u32;
    let target = |offset: u32| format!(".text+{:#x}", start + offset);
    let (library, function, record) = (target(4), target(0x14), target(0x1C));
    let pointers = import_pointers(&object, start);
    assert_eq!(
        pointers,
        [
            (0x1C, library.as_str()),
            (0x20, function.as_str()),
            (0x28, ".bss"),
            (0x35, ".bss"),
            (0x40, record.as_str()),
            (0x45, ".text+0x0"),
        ],
        "{text}"
    );
}

#[test]
fn a_name_declared_again_later_in_other_case_is_imported_as_its_declare_spells_it() {
    let declare = "Declare Sub Beep Lib \"kernel32\" ()\n";
    for later in [
        "Sub S()\n    Dim BEEP As Long\nEnd Sub\n",
        "Sub S(ByVal BEEP As Long)\nEnd Sub\n",
    ] {
        check_imports_name(&format!("{declare}{later}"), "05 00 00 00 42 65 65 70 00 00 00 00");
    }
}

/// A parameter of the statement itself is on its line, and settles how the name is spelled there.
#[test]
fn a_parameter_of_the_declare_spells_the_name_it_imports() {
    check_imports_name(
        "Declare Sub Beep Lib \"kernel32\" (ByVal bEEP As Long)\n",
        "05 00 00 00 62 45 45 50 00 00 00 00",
    );
}

#[test]
fn an_alias_is_imported_whatever_spells_the_name() {
    for (alias, name) in [
        ("Beep", "05 00 00 00 42 65 65 70 00 00 00 00"),
        ("bEEp", "05 00 00 00 62 45 45 70 00 00 00 00"),
    ] {
        check_imports_name(
            &format!(
                "Declare Sub Beep Lib \"kernel32\" Alias \"{alias}\" (ByVal BEEP As Long)\n\
                 Sub S()\n    Dim beeP As Long\nEnd Sub\n"
            ),
            name,
        );
    }
}

/// Export names differ by letter case, so these are two imports of one library.
#[test]
fn declares_of_names_that_differ_in_letter_case_are_two_imports() {
    let object = compiled(&[
        ("Module1", "Private Declare Sub Beep Lib \"kernel32\" ()\n"),
        ("Module2", "Private Declare Sub BEEP Lib \"kernel32\" ()\n"),
    ])
    .unwrap();
    let names = [
        hex("05 00 00 00 42 65 65 70 00 00 00 00"),
        hex("05 00 00 00 42 45 45 50 00 00 00 00"),
    ];
    assert_eq!(occurrences(&object, &names), [1, 1]);
    assert_eq!(occurrences(&object, &[hex("a1 00 00 00 00")]), [2]);
}

#[test]
fn the_highest_ordinal_and_the_lowest() {
    for (alias, ordinal) in [("#0", "00 00"), ("#32767", "ff 7f")] {
        let text = format!("Declare Sub S Lib \"a\" Alias \"{alias}\" ()\n");
        let object = compiled(&[("Module1", &text)]).unwrap();
        let data = &object.section(".text").data;
        let header = joined(&[(0, vec![0; 8]), (8, hex(ordinal)), (10, hex("06 00"))]);
        assert!(data.windows(12).any(|part| part == header), "{alias}");
    }
}

#[test]
fn an_ordinal_that_is_not_written_in_decimal_is_refused() {
    let refused = Unsupported::DeclareOrdinal {
        module: "Module1".to_owned(),
        alias: "#&H10".to_owned(),
    };
    assert_eq!(refusal(&[("Module1", "Declare Sub S Lib \"a\" Alias \"#&H10\" ()\n")]), refused);
}

#[test]
fn a_library_name_that_is_missing_or_too_long_is_refused() {
    let refused = Unsupported::DeclareText { module: "Module1".to_owned() };
    for library in [String::new(), "a".repeat(256)] {
        let text = format!("Declare Sub S Lib \"{library}\" ()\n");
        assert_eq!(refusal(&[("Module1", &text)]), refused);
    }
    let longest = format!("Declare Sub S Lib \"{}\" ()\n", "a".repeat(255));
    assert!(compiled(&[("Module1", &longest)]).is_ok());
}

/// Where the records of the imports are, in the order they are made, from the table that lists
/// the latest first.
fn import_records(object: &Object, table: std::ops::Range<u32>) -> Vec<u32> {
    let address = |target: &str| {
        let offset = target.strip_prefix(".text+0x").expect("a place in the code section");
        u32::from_str_radix(offset, 16).unwrap()
    };
    let mut records: Vec<u32> =
        pointers(object, table).into_iter().map(|(_, target)| address(target)).collect();
    records.reverse();
    records
}

/// How many times the code section holds each of `codes`.
fn occurrences(object: &Object, codes: &[Vec<u8>]) -> Vec<usize> {
    let data = &object.section(".text").data;
    codes.iter().map(|code| data.windows(code.len()).filter(|part| part == code).count()).collect()
}

#[test]
fn declares_of_one_import_are_one_constant_that_calls_reach() {
    let object = compiled(&[
        ("Module1", "Declare Sub Nap Lib \"kernel32\" Alias \"Sleep\" (ByVal ms As Long)\n"),
        (
            "Module2",
            "Private Declare Sub Sleep Lib \"kernel32\" (ByVal ms As Long)\n\
             Private Declare Sub Beep Lib \"kernel32\" ()\n\
             Sub S()\n    Sleep 1\n    Nap 2\n    Beep\nEnd Sub\n\
             Sub T()\n    Beep\n    Nap 3\nEnd Sub\n",
        ),
    ])
    .unwrap();

    // `Sleep` and `Nap` are constant 0, so `Beep`, the third the code names, is constant 1.
    let codes = [
        hex("f5 01 00 00 00 0a 00 00 04 00 3c \
             f5 02 00 00 00 0a 00 00 04 00 3c \
             0a 01 00 00 00 3c 14"),
        hex("0a 01 00 00 00 3c f5 03 00 00 00 0a 00 00 04 00 3c 14"),
    ];
    assert_eq!(occurrences(&object, &codes), [1, 1]);

    // Each entry holds the address of the stub within its import's record.
    let records = import_records(&object, 0x18..0x28);
    assert_eq!(records.len(), 2);
    let stubs: Vec<String> =
        records.iter().map(|record| format!(".text+{:#x}", record + 0x18)).collect();
    let entries: Vec<(u32, &str)> = relocations(object.section(".text"))
        .into_iter()
        .filter(|(_, target)| stubs.iter().any(|stub| stub == target))
        .collect();
    let targets: Vec<&str> = entries.iter().map(|&(_, target)| target).collect();
    assert_eq!(targets, stubs);
    assert_eq!(entries[1].0, entries[0].0 + 4);
}

/// The relocations of the code section that point inside `range`, as (where, target).
fn pointed_at(object: &Object, range: std::ops::Range<u32>) -> Vec<(u32, u32)> {
    relocations(object.section(".text"))
        .into_iter()
        .filter_map(|(at, target)| {
            let offset = u32::from_str_radix(target.strip_prefix(".text+0x")?, 16).ok()?;
            range.contains(&offset).then_some((at, offset))
        })
        .collect()
}

/// Where the code section holds the literal `text`, at its characters.
fn literal(object: &Object, text: &str) -> u32 {
    let mut bytes = (2 * text.len() as u32).to_le_bytes().to_vec();
    bytes.extend(text.encode_utf16().flat_map(u16::to_le_bytes));
    bytes.extend([0, 0]);
    let data = &object.section(".text").data;
    let found: Vec<usize> = (0..data.len()).filter(|&at| data[at..].starts_with(&bytes)).collect();
    assert_eq!(found.len(), 1, "{text}");
    found[0] as u32 + 4
}

/// The first call of a `Declare` of a module listed later records all that module declares,
/// between the literal the caller's code names ahead of the call and the one after it.
#[test]
fn a_call_of_a_declare_of_a_later_module_records_that_module_there() {
    let object = compiled(&[
        (
            "Module1",
            "Dim a As String\nSub S()\n    a = \"one\"\n    Beep\n    a = \"two\"\n\
             \x20   Beep\nEnd Sub\n",
        ),
        (
            "Module2",
            "Declare Sub Beep Lib \"kernel32\" ()\n\
             Declare Sub Sleep Lib \"kernel32\" (ByVal ms As Long)\n\
             Dim b As String\nDim c As String\n",
        ),
    ])
    .unwrap();

    let expected = joined(&[
        // The caller's variables, then its first literal.
        (0x00, hex("10 00 08 00 00 00 01 00 00 00 00 00 00 00 01 00")),
        (0x10, hex("06 00 00 00 | 6f 00 6e 00 65 00 00 00")),
        // Both `Declare`s of the later module, the one nothing calls too.
        (0x1C, hex("09 00 00 00 | 6b 65 72 6e 65 6c 33 32 00 00 00 00")),
        (0x2C, hex("05 00 00 00 | 42 65 65 70 00 00 00 00")),
        (0x38, hex("00 00 00 00  00 00 00 00  00 00 04 00  00 00 00 00  00 00 00 00")),
        (0x4C, vec![0; 4]),
        (0x50, hex("a1 00 00 00 00 0b c0 74 02 ff e0 68 00 00 00 00")),
        (0x60, hex("b8 00 00 00 00 ff d0 ff e0 00 00 00")),
        (0x6C, hex("06 00 00 00 | 53 6c 65 65 70 00 00 00")),
        (0x78, hex("00 00 00 00  00 00 00 00  00 00 04 00  00 00 00 00  00 00 00 00")),
        (0x8C, vec![0; 4]),
        (0x90, hex("a1 00 00 00 00 0b c0 74 02 ff e0 68 00 00 00 00")),
        (0xA0, hex("b8 00 00 00 00 ff d0 ff e0 00 00 00")),
        // The later module's variables.
        (0xAC, hex("14 00 0c 00 00 00 02 00 00 00 00 00 00 00 01 00 04 00 01 00")),
        // The caller's second literal.
        (0xC0, hex("06 00 00 00 | 74 00 77 00 6f 00 00 00")),
    ]);
    assert_eq!(object.section(".text").data[0x18C..0x258], expected[..]);
    assert_eq!(
        pointed_at(&object, 0x18C..0x258),
        [
            // The list of the project's `Declare` records, the latest first.
            (0x1C, 0x204),
            (0x24, 0x1C4),
            // The caller's constants: "one", the stub of `Beep`, "two".
            (0xA0, 0x1A0),
            (0xA4, 0x1DC),
            (0xA8, 0x250),
            // Each module's data.
            (0x118, 0x18C),
            (0x148, 0x238),
            // `Beep`: library and name, then its stub's record.
            (0x1C4, 0x1AC),
            (0x1C8, 0x1BC),
            (0x1E8, 0x1C4),
            // `Sleep`.
            (0x204, 0x1AC),
            (0x208, 0x1FC),
            (0x228, 0x204),
        ]
    );
}

const CALLER: &str = "Dim a As String\nSub S()\n    a = \"one\"\n    Beep\n    a = \"two\"\nEnd Sub\n";
const BETWEEN: &str = "Sub T()\n    Dim s As String\n    s = \"mid\"\nEnd Sub\n\
                       Sub W()\n    Dim s As String\n    s = \"mid\"\nEnd Sub\n";
const DECLARING: &str = "Declare Sub Beep Lib \"kernel32\" ()\n\
                         Sub U()\n    Dim s As String\n    s = \"end\"\nEnd Sub\n";

/// Where the descriptor of each procedure is, in the order its module's stubs stand.
fn descriptors(object: &Object) -> Vec<u32> {
    let relocations = relocations(object.section(".text"));
    procedure_stubs(object)
        .into_iter()
        .map(|stub| {
            let (_, target) = relocations.iter().find(|(at, _)| *at == stub + 1).unwrap();
            u32::from_str_radix(target.strip_prefix(".text+0x").unwrap(), 16).unwrap()
        })
        .collect()
}

/// The module called into is defined ahead of those listed between it and the caller, so its
/// sections are made ahead of theirs, which decides where sections of one size land; the code
/// of each is still compiled in the order listed.
#[test]
fn a_module_defined_by_a_call_comes_ahead_of_those_listed_between() {
    let modules = [("Module1", CALLER), ("Module2", BETWEEN), ("Module3", DECLARING)];
    let object = compiled(&modules).unwrap();
    assert!(literal(&object, "two") < literal(&object, "mid"));
    assert!(literal(&object, "mid") < literal(&object, "end"));
    // The stubs stand as those of `U`, `S`, `T` and `W`. The code of `T`, `U` and `W` is of
    // one size; with `U`'s section made ahead of the other two it lands after them.
    let [u, _, t, w] = descriptors(&object)[..] else { panic!("four procedures") };
    assert!(w < t && t < u, "{w:#x} {t:#x} {u:#x}");
}

/// Modules are defined in the order their `Declare`s are first called.
#[test]
fn later_modules_are_recorded_in_the_order_of_the_calls_that_need_them() {
    let caller = "Sub S()\n    Nap\n    Beep\n    Nap\nEnd Sub\n";
    let beep = "Declare Sub Beep Lib \"first\" ()\n";
    let nap = "Declare Sub Nap Lib \"second\" ()\n";
    let object =
        compiled(&[("Module1", caller), ("Module2", beep), ("Module3", nap)]).unwrap();
    let data = &object.section(".text").data;
    let place = |text: &[u8]| data.windows(text.len()).position(|part| part == text).unwrap();
    assert!(place(b"second\0") < place(b"first\0"));
}

/// A module between that the declaring module names would be defined first: not implemented
/// unless an earlier call has defined it.
#[test]
fn a_declaring_module_that_names_a_module_between_is_refused() {
    let between = "Public Const N As Long = 1\nDeclare Sub Nap Lib \"kernel32\" ()\n";
    let declaring = "Private Const M As Long = N\nDeclare Sub Beep Lib \"kernel32\" ()\n";
    let refused = Unsupported::ModuleOrder { module: "Module1".to_owned() };
    let caller = "Sub S()\n    Beep\nEnd Sub\n";
    let modules = [("Module1", caller), ("Module2", between), ("Module3", declaring)];
    assert_eq!(refusal(&modules), refused);
    let caller = "Sub S()\n    Nap\n    Beep\nEnd Sub\n";
    let modules = [("Module1", caller), ("Module2", between), ("Module3", declaring)];
    assert!(compiled(&modules).is_ok());
}

/// A class between would change places with the declaring module: not implemented.
#[test]
fn a_call_past_a_class_module_is_refused() {
    let caller = "Sub S()\n    Beep\nEnd Sub\n";
    let declaring = "Declare Sub Beep Lib \"kernel32\" ()\n";
    let class = "Attribute VB_Name = \"Class1\"\nAttribute VB_GlobalNameSpace = False\n\
                 Attribute VB_Creatable = True\nAttribute VB_PredeclaredId = False\n\
                 Attribute VB_Exposed = False\nOption Explicit\n";
    let with_class = |modules: [(&'static str, &str); 3], at: usize| {
        let sources: Vec<Source> =
            modules.iter().map(|(name, text)| parse(name, text)).collect();
        let identity = ClassIdentity { build_id: [1; 16], interface_id: [2; 16] };
        let classes = [ClassModule { module: at, identity, has_qualified_procedures: false }];
        let project = project(sources.iter().map(Source::module).collect());
        compile_project_with_classes(project, &classes, start, b"a.obj", 0x1234_5678)
    };
    let between = [("Module1", caller), ("Class1", class), ("Module2", declaring)];
    let refused = Unsupported::ModuleOrder { module: "Module1".to_owned() };
    assert!(matches!(
        with_class(between, 1),
        Err(CompileError::Unsupported(part)) if part == refused
    ));
    let after = [("Module1", caller), ("Module2", declaring), ("Class1", class)];
    assert!(with_class(after, 2).is_ok());
}

/// Where what the caller's variables need recorded stands against the later module's records
/// is not implemented.
#[test]
fn a_caller_whose_locals_need_records_is_refused() {
    let caller = "Sub S()\n    Dim x(3) As Object\n    Beep\nEnd Sub\n";
    let declaring = "Declare Sub Beep Lib \"kernel32\" ()\n";
    let refused = Unsupported::ModuleOrder { module: "Module1".to_owned() };
    assert_eq!(refusal(&[("Module1", caller), ("Module2", declaring)]), refused);
    assert!(compiled(&[("Module1", declaring), ("Module2", caller)]).is_ok());
}

/// Where the stubs of the procedures with code are, in the order their records are made.
fn procedure_stubs(object: &Object) -> Vec<u32> {
    let data = &object.section(".text").data;
    let start = hex("ba 00 00 00 00 b9");
    data.windows(start.len())
        .enumerate()
        .filter_map(|(at, part)| (part == start).then_some(at as u32))
        .collect()
}

/// The places that hold the address of `target` in the code section.
fn pointers_to(object: &Object, target: u32) -> usize {
    let target = format!(".text+{target:#x}");
    relocations(object.section(".text")).iter().filter(|(_, name)| *name == target).count()
}

#[test]
fn a_call_after_a_declare_reaches_the_procedure_it_names() {
    let object = compiled(&[(
        "Module1",
        "Declare Sub Beep Lib \"kernel32\" ()\n\
         Declare Sub Sleep Lib \"kernel32\" (ByVal ms As Long)\n\
         Sub Main()\nHelper\nEnd Sub\n\
         Sub Helper()\nEnd Sub\n\
         Sub Last()\nEnd Sub\n",
    )])
    .unwrap();
    let stubs = procedure_stubs(&object);
    assert_eq!(stubs.len(), 3);
    let reached: Vec<usize> = stubs.iter().map(|&stub| pointers_to(&object, stub)).collect();
    assert_eq!(reached, [0, 1, 0]);
}

#[test]
fn a_call_into_a_module_with_a_declare_reaches_the_procedure_it_names() {
    let object = compiled(&[
        ("Module1", "Sub Main()\nHelper\nEnd Sub\n"),
        (
            "Module2",
            "Private Declare Sub Beep Lib \"kernel32\" ()\nSub Helper()\nEnd Sub\nSub Last()\nEnd Sub\n",
        ),
    ])
    .unwrap();
    // In order: Main of Module1, then Helper and Last of Module2.
    let stubs = procedure_stubs(&object);
    assert_eq!(stubs.len(), 3);
    let reached: Vec<usize> = stubs.iter().map(|&stub| pointers_to(&object, stub)).collect();
    assert_eq!(reached, [0, 1, 0]);
}

/// The first call of a procedure of a module listed later makes that module's records there
/// too, between the literal named ahead of the call and the one after it.
#[test]
fn a_call_of_a_procedure_of_a_later_module_records_that_module_there() {
    for (callee, call) in [("Sub T()\nEnd Sub\n", "T"), ("Function T() As Long\nEnd Function\n", "x = T()")] {
        let caller = format!(
            "Dim a As String\nSub S()\n    Dim x As Long\n    a = \"one\"\n    {call}\n\
             \x20   a = \"two\"\nEnd Sub\n"
        );
        let declaring = format!("Dim b As String\nDim c As String\n{callee}");
        let sources = [parse("Module1", &caller), parse("Module2", &declaring)];
        let project = project(sources.iter().map(Source::module).collect());
        let object = read(&compile(project).unwrap());
        let start = literal(&object, "one") - 0x14;
        let expected = joined(&[
            (0x00, hex("10 00 08 00 00 00 01 00 00 00 00 00 00 00 01 00")),
            (0x10, hex("06 00 00 00 | 6f 00 6e 00 65 00 00 00")),
            (0x1C, hex("14 00 0c 00 00 00 02 00 00 00 00 00 00 00 01 00 04 00 01 00")),
            (0x30, hex("06 00 00 00 | 74 00 77 00 6f 00 00 00")),
        ]);
        let range = start as usize..start as usize + expected.len();
        assert_eq!(object.section(".text").data[range], expected[..], "{call}");
    }
}

/// A later module defined by a call of one of its procedures comes ahead of those listed
/// between, as with a `Declare`.
#[test]
fn a_module_defined_by_a_procedure_call_comes_ahead_of_those_listed_between() {
    let caller = CALLER.replace("Beep", "U");
    let modules = [("Module1", caller.as_str()), ("Module2", BETWEEN), ("Module3", DECLARING)];
    let sources: Vec<Source> = modules.iter().map(|(name, text)| parse(name, text)).collect();
    let project = project(sources.iter().map(Source::module).collect());
    let object = read(&compile(project).unwrap());
    let [u, _, t, w] = descriptors(&object)[..] else { panic!("four procedures") };
    assert!(w < t && t < u, "{w:#x} {t:#x} {u:#x}");
}

/// A later module whose declarations name a module still to be defined, listed before it or
/// after it, is not defined by a procedure call either.
#[test]
fn a_call_into_a_module_that_names_one_still_to_be_defined_is_refused() {
    let named = "Public Const N As Long = 1\n";
    let declaring = "Private Const M As Long = N\nSub T()\nEnd Sub\n";
    let caller = "Sub S()\n    T\nEnd Sub\n";
    let refused = Unsupported::ModuleOrder { module: "Module1".to_owned() };
    let between = [("Module1", caller), ("Module2", named), ("Module3", declaring)];
    assert_eq!(refusal(&between), refused);
    let after = [("Module1", caller), ("Module2", declaring), ("Module3", named)];
    let refused = Unsupported::ModuleOrder { module: "Module2".to_owned() };
    assert_eq!(refusal(&after), refused);
}

/// Records for the caller's variables matter only beside records the call makes: two modules
/// with no variables share one record of their data.
#[test]
fn a_call_that_makes_no_record_leaves_the_callers_locals_alone() {
    let caller = "Sub S()\n    Dim x(3) As Object\n    T\nEnd Sub\n";
    let empty = "Sub T()\nEnd Sub\n";
    assert!(compiled(&[("Module1", caller), ("Module2", empty)]).is_ok());
    let declaring = "Dim b As String\nSub T()\nEnd Sub\n";
    let refused = Unsupported::ModuleOrder { module: "Module1".to_owned() };
    assert_eq!(refusal(&[("Module1", caller), ("Module2", declaring)]), refused);
    assert!(compiled(&[("Module1", declaring), ("Module2", caller)]).is_ok());
}
