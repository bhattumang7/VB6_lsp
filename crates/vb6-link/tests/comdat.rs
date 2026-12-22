//! Sections that are dropped when unused or provided twice.

mod common;

use common::*;
use vb6_link::{link, LinkError, LinkOptions};

/// `main` refers to `_used`; `_unused` has an associated section, as `_used` has.
fn program() -> Obj {
    let mut a = Obj::new();
    let text = a.section(".text", TEXT, &[0; 4]);
    a.external("_main", 0, text);
    let (unused, _) = a.comdat(".text", &[0x11], 2, "_unused");
    a.associative(".data", &[0x22], unused);
    let (used, symbol) = a.comdat(".text", &[0x33], 2, "_used");
    a.associative(".data", &[0x44], used);
    a.relocation(text, 0, symbol, DIR32);
    a
}

#[test]
fn unreferenced_comdat_sections_and_their_associates_are_dropped() {
    let image = link(&options(), &[program().input("a.obj")]).unwrap();
    let mut code = words(&[0x40_1010]);
    code.resize(0x10, 0xCC);
    code.push(0x33);
    let mut expected = text_only(vec![(0, 1)], code);
    expected.sizes = [0x1000, 0x1000, 0];
    expected.base_of_data = 0x2000;
    expected.image_size = 0x3000;
    expected.sections.push(Sec {
        name: ".data",
        size: 1,
        rva: 0x2000,
        raw: 0x1000,
        pointer: 0x2000,
        flags: DATA_OUT,
        data: vec![0x44],
    });
    assert_image(&image, &expected);
}

#[test]
fn everything_is_kept_without_the_removal() {
    let options = LinkOptions {
        remove_unreferenced: false,
        ..options()
    };
    let image = link(&options, &[program().input("a.obj")]).unwrap();
    let mut code = words(&[0x40_1020]);
    code.resize(0x10, 0xCC);
    code.push(0x11);
    code.resize(0x20, 0xCC);
    code.push(0x33);
    let mut expected = text_only(vec![(0, 1)], code);
    expected.sizes = [0x1000, 0x1000, 0];
    expected.base_of_data = 0x2000;
    expected.image_size = 0x3000;
    // The two associated bytes are each four byte aligned.
    let data = vec![0x22, 0, 0, 0, 0x44];
    expected.sections.push(Sec {
        name: ".data",
        size: 5,
        rva: 0x2000,
        raw: 0x1000,
        pointer: 0x2000,
        flags: DATA_OUT,
        data,
    });
    assert_image(&image, &expected);
}

/// Two objects that both provide `_f`; the first also has `main`, which refers to it.
fn twice(selection: u8, first: &[u8], second: &[u8]) -> Result<Vec<u8>, LinkError> {
    let mut a = Obj::new();
    let text = a.section(".text", TEXT, &[0; 4]);
    a.external("_main", 0, text);
    let (_, f) = a.comdat(".text", first, selection, "_f");
    a.relocation(text, 0, f, DIR32);
    let mut b = Obj::new();
    let (copy, _) = b.comdat(".text", second, selection, "_f");
    b.associative(".data", &[9], copy);
    link(&options(), &[a.input("a.obj"), b.input("b.obj")])
}

#[test]
fn the_first_of_two_copies_is_kept() {
    let mut code = words(&[0x40_1010]);
    code.resize(0x10, 0xCC);
    code.push(1);
    let expected = text_only(vec![(0, 2)], code);
    for (selection, second) in [(2, &[2u8, 2][..]), (3, &[2]), (4, &[1]), (6, &[2])] {
        assert_image(&twice(selection, &[1], second).unwrap(), &expected);
    }
}

#[test]
fn copies_that_may_not_be_combined() {
    let duplicate = LinkError::DuplicateSymbol {
        symbol: "_f".into(),
        first: "a.obj".into(),
        second: "b.obj".into(),
    };
    assert_eq!(twice(1, &[1], &[1]), Err(duplicate.clone()));
    assert_eq!(twice(3, &[1], &[1, 1]), Err(duplicate.clone()));
    assert_eq!(twice(4, &[1], &[2]), Err(duplicate));
}

#[test]
#[should_panic(expected = "replace a COMDAT section by a larger one")]
fn a_larger_copy() {
    let _ = twice(6, &[1], &[1, 1]);
}

#[test]
#[should_panic(expected = "fold identical COMDAT sections")]
fn identical_sections() {
    let mut a = Obj::new();
    let text = a.section(".text", TEXT, &[0; 8]);
    a.external("_main", 0, text);
    let (_, f) = a.comdat(".text", &[0xC3], 2, "_f");
    let (_, g) = a.comdat(".text", &[0xC3], 2, "_g");
    a.relocation(text, 0, f, DIR32);
    a.relocation(text, 4, g, DIR32);
    let _ = link(&options(), &[a.input("a.obj")]);
}

#[test]
#[should_panic(expected = "different selections")]
fn copies_that_ask_for_different_selections() {
    let mut a = Obj::new();
    let text = a.section(".text", TEXT, &[0; 4]);
    a.external("_main", 0, text);
    a.comdat(".text", &[1], 2, "_f");
    let mut b = Obj::new();
    b.comdat(".text", &[1], 1, "_f");
    let _ = link(&options(), &[a.input("a.obj"), b.input("b.obj")]);
}
