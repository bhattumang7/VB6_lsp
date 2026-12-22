use vb6_build::{object_file_name, ObjectNameError};

fn name(
    file: &[u8],
    dir: &[u8],
    taken: &[&[u8]],
) -> (Result<Vec<u8>, ObjectNameError>, Vec<Vec<u8>>) {
    let mut asked = Vec::new();
    let result = object_file_name(file, dir, |path| {
        asked.push(path.to_vec());
        taken.contains(&path)
    });
    (result, asked)
}

#[test]
fn replaces_the_extension_with_obj() {
    let (result, asked) = name(b"Form1.frm", b"C:\\out\\", &[]);
    assert_eq!(result, Ok(b"C:\\out\\Form1.OBJ".to_vec()));
    assert_eq!(asked, [b"C:\\out\\Form1.OBJ".to_vec()]);
}

#[test]
fn strips_only_the_last_extension() {
    let (result, _) = name(b"a.b.cls", b"C:\\out\\", &[]);
    assert_eq!(result, Ok(b"C:\\out\\a.b.OBJ".to_vec()));
}

#[test]
fn keeps_a_name_without_extension() {
    let (result, _) = name(b"noext", b"C:\\x.y\\", &[]);
    assert_eq!(result, Ok(b"C:\\x.y\\noext.OBJ".to_vec()));
}

#[test]
fn numbers_taken_names_from_one() {
    let (result, asked) = name(b"m.bas", b"d\\", &[b"d\\m.OBJ", b"d\\m1.OBJ"]);
    assert_eq!(result, Ok(b"d\\m2.OBJ".to_vec()));
    assert_eq!(
        asked,
        [
            b"d\\m.OBJ".to_vec(),
            b"d\\m1.OBJ".to_vec(),
            b"d\\m2.OBJ".to_vec()
        ]
    );
}

#[test]
fn gives_up_after_a_thousand_names() {
    let mut asked = 0;
    let result = object_file_name(b"m.bas", b"d\\", |_| {
        asked += 1;
        true
    });
    assert_eq!(result, Err(ObjectNameError::Exhausted));
    assert_eq!(asked, 1000);
}

#[test]
fn a_path_without_a_file_name_is_refused() {
    let (result, asked) = name(b"", b"C:\\out\\", &[]);
    assert_eq!(result, Err(ObjectNameError::NoFileName));
    assert!(asked.is_empty());
}

#[test]
fn directory_and_stem_may_take_252_bytes_together() {
    let dir = [b'd'; 200];
    let fits = [[b'f'; 52].as_slice(), b".frm"].concat();
    let (result, _) = name(&fits, &dir, &[]);
    assert_eq!(result, Ok([&dir[..], &[b'f'; 52], b".OBJ"].concat()));

    let too_long = [[b'f'; 53].as_slice(), b".frm"].concat();
    let (result, asked) = name(&too_long, &dir, &[]);
    assert_eq!(result, Err(ObjectNameError::TooLong));
    assert!(asked.is_empty());
}
