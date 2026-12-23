//! The records of `Declare` statements.

mod common;

use common::*;
use vb6_compile::{CompileError, Unsupported};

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
    // The declared name is what is imported only without an `Alias`.
    let other = "Private Declare Sub Beep Lib \"kernel32\" ()\n";
    let local = "Sub S()\n    Dim beep As Long\nEnd Sub\n";
    assert_eq!(refusal(&[("Module1", other), ("Module2", local)]), spelling("Beep"));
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

#[test]
fn a_call_of_a_declare_of_a_module_listed_later_is_refused() {
    let caller = "Sub S()\n    Beep\nEnd Sub\n";
    let declaring = "Declare Sub Beep Lib \"kernel32\" ()\n";
    let refused = Unsupported::ModuleOrder { module: "Module1".to_owned() };
    assert_eq!(refusal(&[("Module1", caller), ("Module2", declaring)]), refused);
    // Also when an earlier module has already recorded the same import.
    let same = "Private Declare Sub Beep Lib \"kernel32\" ()\n";
    let both = format!("{same}{}", "Sub R()\nEnd Sub\n");
    let refused = Unsupported::ModuleOrder { module: "Module2".to_owned() };
    assert_eq!(
        refusal(&[("Module1", &both), ("Module2", caller), ("Module3", declaring)]),
        refused
    );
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
