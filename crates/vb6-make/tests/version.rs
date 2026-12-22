use std::path::Path;

use vb6_formats::res::{ResourceId, ResourceType};
use vb6_make::settings::VersionNumbers;
use vb6_make::version::{version_resource, VersionDetails};

fn utf16z(text: &str) -> Vec<u8> {
    text.encode_utf16().chain([0]).flat_map(u16::to_le_bytes).collect()
}

fn pad(out: &mut Vec<u8>) {
    while !out.len().is_multiple_of(4) {
        out.push(0);
    }
}

fn header(length: u16, value_length: u16, value_type: u16, key: &str) -> Vec<u8> {
    let mut out: Vec<u8> = [length, value_length, value_type].iter().flat_map(|v| v.to_le_bytes()).collect();
    out.extend(utf16z(key));
    pad(&mut out);
    out
}

fn entry(length: u16, value_bytes: u16, name: &str, value: &str) -> Vec<u8> {
    let mut out = header(length, value_bytes, 1, name);
    out.extend(utf16z(value));
    pad(&mut out);
    assert_eq!(out.len(), usize::from(length), "{name}");
    out
}

/// The whole resource from the parts that vary.
fn expected(
    file_version: u32,
    revision: u32,
    file_type: u32,
    language: u16,
    table: &str,
    entries: &[Vec<u8>],
) -> Vec<u8> {
    let strings = entries.concat();
    let n = strings.len() as u16;
    let mut out = header(0xdc + n, 0x34, 0, "VS_VERSION_INFO");
    for value in [
        0xfeef_04bd, 0x0001_0000, file_version, revision, file_version, revision, 0, 0, 4, file_type, 0, 0, 0,
    ] {
        out.extend(u32::to_le_bytes(value));
    }
    out.extend(header(0x44, 0, 0, "VarFileInfo"));
    out.extend(header(0x24, 4, 0, "Translation"));
    out.extend(language.to_le_bytes());
    out.extend(1200u16.to_le_bytes());
    assert_eq!(out.len(), 0xa0);
    out.extend(header(0x3c + n, 0, 1, "StringFileInfo"));
    out.extend(header(0x18 + n, 0, 1, table));
    assert_eq!(out.len(), 0xdc);
    out.extend(strings);
    out
}

#[test]
fn a_program_with_only_the_fixed_strings() {
    let strings: [String; 6] = Default::default();
    let resource = version_resource(&VersionDetails {
        numbers: VersionNumbers { major: 1, minor: 2, revision: 0, auto_increment: true },
        strings: &strings,
        title: "My App",
        output: Path::new(r"C:\o\Prog.exe"),
        in_process: false,
        self_registering: false,
        language_id: 0x409,
    });
    assert_eq!(resource.resource_type, ResourceType::Version);
    assert_eq!(resource.name, ResourceId::Id(1));
    assert_eq!(resource.language_id, 0x409);
    let entries = [
        entry(48, 14, "ProductName", "My App"),
        entry(44, 10, "FileVersion", "1.02"),
        entry(48, 10, "ProductVersion", "1.02"),
        entry(44, 10, "InternalName", "Prog"),
        entry(60, 18, "OriginalFilename", "Prog.exe"),
    ];
    assert_eq!(resource.data, expected(0x0001_0002, 0, 1, 0x409, "040904B0", &entries));
}

#[test]
fn a_self_registering_library_with_every_string() {
    let strings = ["c", "n", "d", "r", "t", "p"].map(String::from);
    let resource = version_resource(&VersionDetails {
        numbers: VersionNumbers { major: 12, minor: 3, revision: 45, auto_increment: false },
        strings: &strings,
        title: "unused",
        output: Path::new(r"C:\o\L.dll"),
        in_process: true,
        self_registering: true,
        language_id: 0x40c,
    });
    let entries = [
        entry(28, 4, "Comments", "c"),
        entry(36, 4, "CompanyName", "n"),
        entry(44, 4, "FileDescription", "d"),
        entry(40, 4, "LegalCopyright", "r"),
        entry(44, 4, "LegalTrademarks", "t"),
        entry(36, 4, "ProductName", "p"),
        entry(56, 22, "FileVersion", "12.03.0045"),
        entry(60, 22, "ProductVersion", "12.03.0045"),
        entry(36, 4, "InternalName", "L"),
        entry(52, 12, "OriginalFilename", "L.dll"),
        entry(44, 2, "OLESelfRegister", ""),
    ];
    assert_eq!(resource.language_id, 0x40c);
    assert_eq!(resource.data, expected(0x000c_0003, 45, 2, 0x40c, "040C04B0", &entries));
}
