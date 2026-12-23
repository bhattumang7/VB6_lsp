//! Every name the libraries each project sees have.

use std::collections::HashSet;

use vb6_engine::session::Library;

fn names(library: &str) -> Vec<String> {
    let found = Library::bundled().into_iter().find(|l| l.name == library);
    found.expect("a bundled library").names
}

#[test]
fn each_library_lists_its_names_once() {
    for (library, count) in [("VBA", 390), ("VB", 602), ("VBRUN", 755), ("stdole", 106)] {
        let names = names(library);
        assert_eq!(names.len(), count, "{library}");
        let keys: HashSet<String> = names.iter().map(|n| n.to_lowercase()).collect();
        assert_eq!(keys.len(), count, "{library}");
    }
}

#[test]
fn types_and_constants_are_among_the_names() {
    use vb6_engine::session::LibraryMemberKind::Constant;
    for library in Library::bundled() {
        let names: HashSet<&str> = library.names.iter().map(String::as_str).collect();
        for ty in &library.types {
            assert!(names.contains(ty.name.as_str()), "{}.{}", library.name, ty.name);
            for member in ty.members.iter().filter(|m| m.kind == Constant) {
                assert!(names.contains(member.name.as_str()), "{}.{}.{}", library.name, ty.name, member.name);
            }
        }
    }
}

#[test]
fn hidden_and_restricted_names_are_listed_and_parameters_and_the_library_are_not() {
    let vba = names("VBA");
    for name in ["_NewEnum", "MsgBox", "vbCrLf", "Collection"] {
        assert!(vba.iter().any(|n| n == name), "{name}");
    }
    for name in ["VBA", "Prompt", "Buttons"] {
        assert!(!vba.iter().any(|n| n == name), "{name}");
    }
}

#[test]
fn the_global_object_brings_the_names_of_the_interface_it_derives_from() {
    let inherited = ["AddRef", "QueryInterface", "Release"];
    let has = |library: &str| inherited.map(|name| names(library).iter().any(|n| n == name));
    assert_eq!(has("VB"), [true; 3]);
    assert_eq!(has("stdole"), [true; 3]);
    assert_eq!(has("VBA"), [false; 3]);
}

#[test]
fn names_survive_json_and_none_are_written_for_a_library_without() {
    let with = Library { name: "L".into(), types: vec![], names: vec!["Abc".into()] };
    let without = Library { name: "M".into(), ..Default::default() };
    let text = Library::to_json(&[with.clone(), without.clone()]).unwrap();
    assert_eq!(text, r#"[{"name":"L","types":[],"names":["Abc"]},{"name":"M","types":[]}]"#);
    assert_eq!(Library::from_json(&text).unwrap(), [with, without]);
}
