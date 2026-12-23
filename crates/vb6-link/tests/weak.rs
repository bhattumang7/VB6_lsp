//! Weak externals: a name that takes the definition of another unless one is found for it.

mod common;

use common::*;
use vb6_link::{link, Input, LinkError, Unresolved};

const NO_LIBRARY: u32 = 1;
const LIBRARY: u32 = 2;
const ALIAS: u32 = 3;

/// `main`: the address of `_w`, then four bytes that `_d` names. `_w` is declared with `_d`
/// as its default once for each of `searches`.
fn program(searches: &[u32]) -> Obj {
    let mut a = Obj::new();
    let text = a.section(".text", TEXT, &[0, 0, 0, 0, 0xD0, 0, 0, 0]);
    a.external("_main", 0, text);
    let default = a.external("_d", 4, text);
    for &search in searches {
        let weak = a.weak("_w", default, search);
        if search == searches[0] {
            a.relocation(text, 0, weak, DIR32);
        }
    }
    a
}

/// A member made by tool 7 that defines each of `names` at its start.
fn member(names: &[&str]) -> Obj {
    let mut o = Obj::made_by(7);
    let text = o.section(".text", TEXT, &[0xEE; 4]);
    for name in names {
        o.external(name, 0, text);
    }
    o
}

fn library_of(names: &[&str]) -> Input {
    library("w.lib", &[("w.obj", names, member(names))], true)
}

fn refers_to(name: &str) -> Input {
    let mut o = Obj::new();
    let data = o.section(".text", TEXT, &[0; 4]);
    let symbol = o.undefined(name);
    o.relocation(data, 0, symbol, DIR32);
    o.input("r.obj")
}

/// The program alone, with `_w` at `address`.
fn alone(address: u32) -> Image {
    let mut code = words(&[address]);
    code.extend([0xD0, 0, 0, 0]);
    text_only(vec![(0, 1)], code)
}

/// The program and the library member after it, with `_w` at `address`.
fn with_member(address: u32) -> Image {
    let mut code = words(&[address]);
    code.extend([0xD0, 0, 0, 0]);
    code.resize(0x10, 0xCC);
    code.extend([0xEE; 4]);
    text_only(vec![(7, 1), (0, 1)], code)
}

fn check(inputs: &[Input], expected: &Image) {
    assert_image(&link(&options(), inputs).unwrap(), expected);
}

fn unresolved(symbol: &str, object: &str) -> Unresolved {
    Unresolved {
        symbol: symbol.into(),
        object: object.into(),
    }
}

#[test]
fn the_default_stands_in() {
    for search in [NO_LIBRARY, LIBRARY, ALIAS] {
        let a = program(&[search]).input("a.obj");
        check(&[a, library_of(&["_other"])], &alone(0x40_1004));
    }
}

#[test]
fn only_a_library_search_loads_a_definition() {
    let inputs = |search| [program(&[search]).input("a.obj"), library_of(&["_w"])];
    check(&inputs(LIBRARY), &with_member(0x40_1010));
    check(&inputs(NO_LIBRARY), &alone(0x40_1004));
    check(&inputs(ALIAS), &alone(0x40_1004));
}

#[test]
fn a_definition_wins() {
    for search in [NO_LIBRARY, LIBRARY, ALIAS] {
        let mut b = Obj::made_by(7);
        let text = b.section(".text", TEXT, &[0xEE; 4]);
        b.external("_w", 0, text);
        let inputs = [program(&[search]).input("a.obj"), b.input("b.obj")];
        check(&inputs, &with_member(0x40_1010));
    }
}

/// `main`, `r.obj` which refers to `_w`, then the member if one is loaded.
fn referred(address: u32, loaded: bool) -> Image {
    let mut code = words(&[address]);
    code.extend([0xD0, 0, 0, 0]);
    code.resize(0x10, 0xCC);
    code.extend(words(&[address]));
    let mut tools = vec![(0, 2)];
    if loaded {
        code.resize(0x20, 0xCC);
        code.extend([0xEE; 4]);
        tools = vec![(7, 1), (0, 2)];
    }
    text_only(tools, code)
}

#[test]
fn a_later_reference_cancels_all_but_an_alias() {
    let inputs = |search| {
        [
            program(&[search]).input("a.obj"),
            refers_to("_w"),
            library_of(&["_w"]),
        ]
    };
    check(&inputs(NO_LIBRARY), &referred(0x40_1020, true));
    check(&inputs(LIBRARY), &referred(0x40_1020, true));
    check(&inputs(ALIAS), &referred(0x40_1004, false));
}

#[test]
fn a_declaration_after_a_reference_does_not_count() {
    let inputs = [refers_to("_w"), program(&[NO_LIBRARY]).input("a.obj")];
    assert_eq!(
        link(&options(), &inputs),
        Err(LinkError::Unresolved(vec![
            unresolved("_w", "r.obj"),
            unresolved("_w", "a.obj"),
        ]))
    );
}

#[test]
fn only_a_later_alias_overrides_a_declaration() {
    for (later, address) in [(ALIAS, 0x40_1010), (NO_LIBRARY, 0x40_1004)] {
        let mut b = Obj::made_by(7);
        let text = b.section(".text", TEXT, &[0xEE; 4]);
        let other = b.external("_e", 0, text);
        b.weak("_w", other, later);
        let inputs = [program(&[NO_LIBRARY]).input("a.obj"), b.input("b.obj")];
        check(&inputs, &with_member(address));
    }
}

#[test]
fn the_default_may_come_from_a_library() {
    let mut a = Obj::new();
    let text = a.section(".text", TEXT, &[0, 0, 0, 0, 0xD0, 0, 0, 0]);
    a.external("_main", 0, text);
    let default = a.undefined("_e");
    let weak = a.weak("_w", default, NO_LIBRARY);
    a.relocation(text, 0, weak, DIR32);
    check(
        &[a.input("a.obj"), library_of(&["_e", "_w"])],
        &with_member(0x40_1010),
    );
}

#[test]
fn a_definition_after_the_default_was_taken_is_a_second_one() {
    // `_w` is settled before the member is loaded for `_x`.
    let mut b = Obj::new();
    let text = b.section(".text", TEXT, &[0; 4]);
    let symbol = b.undefined("_x");
    b.relocation(text, 0, symbol, DIR32);
    let inputs = [
        program(&[NO_LIBRARY]).input("a.obj"),
        b.input("b.obj"),
        library_of(&["_x", "_w"]),
    ];
    assert_eq!(
        link(&options(), &inputs),
        Err(LinkError::DuplicateSymbol {
            symbol: "_w".into(),
            first: "a.obj".into(),
            second: "w.obj".into(),
        })
    );
}

#[test]
fn an_unknown_kind_is_an_ordinary_reference() {
    let inputs = [program(&[4]).input("a.obj"), library_of(&["_w"])];
    check(&inputs, &with_member(0x40_1010));
}

#[test]
fn a_weak_external_without_its_record() {
    let mut a = Obj::new();
    let text = a.section(".text", TEXT, &[0xC3]);
    a.external("_main", 0, text);
    a.symbol("_w", 0, 0, 105);
    assert_eq!(
        link(&options(), &[a.input("a.obj")]),
        Err(LinkError::Malformed {
            object: "a.obj".into(),
            reason: "bad weak external",
        })
    );
}
