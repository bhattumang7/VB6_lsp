//! Members of libraries are loaded when they define a name that is wanted.

mod common;

use common::*;
use vb6_link::{link, Input, LinkError};

/// A program that refers to each of `names` with an absolute address.
fn caller(names: &[&str]) -> Input {
    let mut a = Obj::new();
    let data = vec![0; 4 * names.len()];
    let text = a.section(".text", TEXT, &data);
    a.external("_main", 0, text);
    for (n, name) in names.iter().enumerate() {
        let symbol = a.undefined(name);
        a.relocation(text, 4 * n as u32, symbol, DIR32);
    }
    a.input("main.obj")
}

/// An object made by tool `id` that defines `name` and refers to `uses`.
fn defines(id: u32, name: &str, byte: u8, uses: Option<&str>) -> Obj {
    let mut o = Obj::made_by(id);
    let text = o.section(".text", TEXT, &[byte, 0, 0, 0, 0]);
    o.external(name, 0, text);
    if let Some(uses) = uses {
        let symbol = o.undefined(uses);
        o.relocation(text, 1, symbol, DIR32);
    }
    o
}

/// `main`, then the members at sixteen byte steps: `_f`, which refers to `_g`, and `_g`.
fn expected() -> Image {
    let mut code = words(&[0x40_1010]);
    code.resize(0x10, 0xCC);
    code.push(1);
    code.extend(words(&[0x40_1020]));
    code.resize(0x20, 0xCC);
    code.extend([2, 0, 0, 0, 0]);
    text_only(vec![(8, 1), (7, 1), (0, 1)], code)
}

#[test]
fn members_are_loaded_on_demand() {
    let members: [(&str, &[&str], Obj); 3] = [
        ("unused.obj", &["_h"], defines(9, "_h", 3, None)),
        // Found only once the first member loaded refers to it.
        ("g.obj", &["_g"], defines(8, "_g", 2, None)),
        (
            "a_very_long_member_name.obj",
            &["_f"],
            defines(7, "_f", 1, Some("_g")),
        ),
    ];
    for both_indexes in [false, true] {
        let inputs = [library("x.lib", &members, both_indexes), caller(&["_f"])];
        assert_image(&link(&options(), &inputs).unwrap(), &expected());
    }
}

#[test]
fn an_earlier_library_is_searched_again() {
    let first: [(&str, &[&str], Obj); 1] = [("g.obj", &["_g"], defines(8, "_g", 2, None))];
    let second: [(&str, &[&str], Obj); 1] = [("f.obj", &["_f"], defines(7, "_f", 1, Some("_g")))];
    let inputs = [
        caller(&["_f"]),
        library("g.lib", &first, true),
        library("f.lib", &second, true),
    ];
    assert_image(&link(&options(), &inputs).unwrap(), &expected());
}

#[test]
fn an_object_wins_over_a_library_and_an_empty_library_adds_nothing() {
    let members: [(&str, &[&str], Obj); 1] = [("f.obj", &["_main"], defines(7, "_main", 1, None))];
    let empty = Input {
        name: "e.lib".into(),
        data: b"!<arch>\n".to_vec(),
    };
    let mut a = Obj::new();
    let text = a.section(".text", TEXT, &[0xC3]);
    a.external("_main", 0, text);
    let image = link(
        &options(),
        &[library("x.lib", &members, true), empty, a.input("main.obj")],
    )
    .unwrap();
    assert_image(&image, &text_only(vec![(0, 1)], vec![0xC3]));
}

fn failure(data: Vec<u8>) -> LinkError {
    link(
        &options(),
        &[
            caller(&["_f"]),
            Input {
                name: "x.lib".into(),
                data,
            },
        ],
    )
    .unwrap_err()
}

fn bad(reason: &'static str) -> LinkError {
    LinkError::Malformed {
        object: "x.lib".into(),
        reason,
    }
}

fn archive(members: &[(&str, &[u8])]) -> Vec<u8> {
    let mut data = b"!<arch>\n".to_vec();
    for (name, content) in members {
        data.extend(format!("{name:<48}{:<10}`\n", content.len()).bytes());
        data.extend(*content);
        if content.len() % 2 != 0 {
            data.push(b'\n');
        }
    }
    data
}

#[test]
fn damaged_libraries() {
    assert_eq!(
        failure(b"!<arch>\nshort".to_vec()),
        bad("bad member header")
    );
    let mut data = archive(&[("/", &[0; 4])]);
    data[56] = b'x';
    assert_eq!(failure(data), bad("bad member size"));
    let mut data = archive(&[("/", &[0; 4])]);
    data.pop();
    assert_eq!(failure(data), bad("truncated member"));
    assert_eq!(
        failure(archive(&[("a.obj/", &[0; 4])])),
        bad("no symbol index")
    );
    assert_eq!(failure(archive(&[("/", &[0, 0])])), bad("bad symbol index"));
    // One member, one symbol of member number two.
    let mut second = words(&[1, 0, 1]);
    second.extend(shorts(&[2]));
    second.extend(b"_f\0");
    assert_eq!(
        failure(archive(&[("/", &[0; 4]), ("/", &second)])),
        bad("bad symbol index")
    );
    // The index points past the end.
    let mut first = 1u32.to_be_bytes().to_vec();
    first.extend(1000u32.to_be_bytes());
    first.extend(b"_f\0");
    assert_eq!(failure(archive(&[("/", &first)])), bad("bad member header"));
    // A long name that is not in the table.
    first[4..8].copy_from_slice(&80u32.to_be_bytes());
    assert_eq!(
        failure(archive(&[("/", &first), ("/5", &[0; 4])])),
        bad("bad member name")
    );
}
