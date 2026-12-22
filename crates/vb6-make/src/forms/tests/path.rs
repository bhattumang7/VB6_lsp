use super::full_path;

/// The full path of `name` for a form in `directory`, drive C: being at `C:\now\then`
/// and drive D: at its root.
fn at(directory: &str, name: &str) -> Option<String> {
    let drives = ["C:\\now\\then".to_string(), "D:\\".to_string()];
    full_path(name, directory, &drives, 1252).unwrap()
}

fn assert_paths(directory: &str, cases: &[(&str, Option<&str>)]) {
    for (name, expected) in cases {
        assert_eq!(at(directory, name).as_deref(), *expected, "{directory} {name}");
    }
}

#[test]
fn a_plain_name_is_below_the_folder_of_the_form() {
    assert_paths(
        "C:\\work",
        &[
            ("a.frx", Some("C:\\work\\a.frx")),
            ("", Some("C:\\work")),
            ("sub\\a.frx", Some("C:\\work\\sub\\a.frx")),
            ("sub/a.frx", Some("C:\\work\\sub\\a.frx")),
            (".\\a.frx", Some("C:\\work\\a.frx")),
            ("sub\\..\\a.frx", Some("C:\\work\\a.frx")),
            ("..\\a.frx", Some("C:\\a.frx")),
            ("..", Some("C:\\")),
            ("sub\\", Some("C:\\work\\sub")),
            ("a.frx.", Some("C:\\work\\a.frx.")),
            ("...\\..a\\.b", Some("C:\\work\\...\\..a\\.b")),
            ("ab:c", Some("C:\\work\\ab:c")),
            // Two separators in a row, and a folder above the root.
            ("\\a.frx", None),
            ("//s/a.frx", None),
            ("sub\\\\a.frx", None),
            ("..\\..\\a.frx", None),
        ],
    );
    assert_paths("C:\\", &[("a.frx", Some("C:\\a.frx"))]);
}

#[test]
fn a_name_with_a_drive_stands_alone() {
    assert_paths(
        "C:\\work",
        &[
            ("E:\\a.frx", Some("E:\\a.frx")),
            ("e:/x/./a.frx", Some("e:\\x\\a.frx")),
            ("C:a.frx", Some("C:\\now\\then\\a.frx")),
            ("c:..\\a.frx", Some("c:\\now\\a.frx")),
            ("D:a.frx", Some("D:\\a.frx")),
            // A drive the system does not have, and a drive that is no letter.
            ("Q:a.frx", None),
            ("1:\\a.frx", None),
            ("E:\\..", None),
        ],
    );
}

#[test]
fn a_server_and_its_share_are_the_root() {
    assert_paths(
        "C:\\work",
        &[
            ("\\\\s\\sh\\a.frx", Some("\\\\s\\sh\\a.frx")),
            ("\\\\s/sh\\x\\..\\a.frx", Some("\\\\s\\sh\\a.frx")),
            ("\\\\s\\sh", Some("\\\\s\\sh")),
            ("\\\\s\\sh\\", Some("\\\\s\\sh")),
            ("\\\\s", Some("\\\\s")),
            ("\\\\", None),
            ("\\\\\\sh", None),
            ("\\\\s\\\\a", None),
            ("\\\\s\\sh\\..", None),
        ],
    );
    assert_paths("\\\\s\\sh\\work", &[("..\\a.frx", Some("\\\\s\\sh\\a.frx"))]);
}

#[test]
fn a_full_path_holds_so_many_bytes() {
    let name = "n".repeat(251);
    assert_eq!(at("C:\\work", &name), Some(format!("C:\\work\\{name}")));
    assert_eq!(at("C:\\work", &"n".repeat(252)), None);
}
