use vb6_formats::res::{ResourceId, ResourceType};
use vb6_make::user_resources::{user_resources, ResourceFileError};

enum Name<'a> {
    Number(u16),
    Text(&'a str),
}
use Name::{Number, Text};

fn record(kind: Name, name: Name, language: u16, data: &[u8]) -> Vec<u8> {
    let mut ids = Vec::new();
    for id in [kind, name] {
        match id {
            Number(n) => ids.extend([0xffff, n].iter().flat_map(|v: &u16| v.to_le_bytes())),
            Text(t) => ids.extend(t.encode_utf16().chain([0]).flat_map(u16::to_le_bytes)),
        }
    }
    while !ids.len().is_multiple_of(4) {
        ids.push(0);
    }
    let mut out = (data.len() as u32).to_le_bytes().to_vec();
    out.extend((8 + ids.len() as u32 + 16).to_le_bytes());
    out.extend(ids);
    out.extend([0, 0, 0, 0, 0x30, 0x10]);
    out.extend(language.to_le_bytes());
    out.extend([0; 8]);
    out.extend(data);
    while !out.len().is_multiple_of(4) {
        out.push(0);
    }
    out
}

fn file(records: &[Vec<u8>]) -> Vec<u8> {
    let mut out = record(Number(0), Number(0), 0, &[]);
    out.extend(records.concat());
    out
}

#[test]
fn records_in_file_order_without_the_empty_ones() {
    let data = file(&[
        record(Number(10), Number(101), 0x409, b"abc"),
        record(Text("CUSTOM"), Text("Ünit€"), 0, b"wxyz"),
        record(Number(0), Number(0), 0, b"skipped"),
        record(Number(0), Number(7), 1, b""),
    ]);
    let found: Vec<_> = user_resources(&data)
        .unwrap()
        .into_iter()
        .map(|r| (r.resource_type, r.name, r.language_id, r.data))
        .collect();
    assert_eq!(
        found,
        vec![
            (ResourceType::RcData, ResourceId::Id(101), 0x409, b"abc".to_vec()),
            (ResourceType::Named("CUSTOM".into()), ResourceId::Name("Ünit€".into()), 0, b"wxyz".to_vec()),
            (ResourceType::Custom(0), ResourceId::Id(7), 1, Vec::new()),
        ]
    );
}

#[test]
fn the_last_record_needs_no_padding() {
    let mut data = file(&[record(Number(10), Number(1), 0, b"a")]);
    data.truncate(data.len() - 3);
    assert_eq!(user_resources(&data).unwrap()[0].data, b"a".to_vec());
}

#[test]
fn damaged_files() {
    let error = |data: &[u8]| user_resources(data).unwrap_err();
    let invalid = ResourceFileError::InvalidFormat;
    assert_eq!(error(&[]), ResourceFileError::Empty);
    assert_eq!(error(&[0, 0, 0, 0]), invalid);
    assert_eq!(error(&[1, 0, 0, 0, 0x20, 0, 0, 0]), invalid);
    assert_eq!(error(&[0, 0, 0, 0, 0x20, 0, 0, 0]), invalid);

    let good = file(&[record(Number(10), Number(1), 0, b"abcd")]);
    let damaged = |at: usize, value: u8| {
        let mut data = good.clone();
        data[at] = value;
        error(&data)
    };
    // Second record: size, header size, data version.
    assert_eq!(damaged(32, 5), invalid);
    assert_eq!(damaged(36, 0x1f), invalid);
    assert_eq!(damaged(36, 0x24), invalid);
    assert_eq!(damaged(48, 1), invalid);
    assert_eq!(error(&good[..good.len() - 8]), invalid);
    // Bytes left over that cannot be a record.
    let mut trailing = good.clone();
    trailing.extend([0; 8]);
    assert_eq!(error(&trailing), invalid);
    // A name that never ends.
    let mut open = good[..32].to_vec();
    open.extend([4, 0, 0, 0, 0x20, 0, 0, 0, b'A', 0, b'B', 0]);
    assert_eq!(error(&open), invalid);
}

#[test]
#[should_panic(expected = "outside the system code page")]
fn a_name_outside_the_code_page_is_not_handled() {
    let data = file(&[record(Number(10), Text("\u{4e00}"), 0, b"")]);
    let _ = user_resources(&data);
}
