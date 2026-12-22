//! The version resource.

use std::path::Path;

use vb6_formats::res::{ResourceEntry, ResourceId, ResourceType};

use crate::settings::VersionNumbers;

/// What the version resource records.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct VersionDetails<'a> {
    pub numbers: VersionNumbers,
    /// Comments, company name, file description, copyright, trademarks, product name.
    pub strings: &'a [String; 6],
    /// Stands in for an empty product name.
    pub title: &'a str,
    /// The program being built.
    pub output: &'a Path,
    pub in_process: bool,
    /// The program can register itself: it has a public object.
    pub self_registering: bool,
    /// The language of the product's user interface.
    pub language_id: u16,
}

const STRING_NAMES: [&str; 6] =
    ["Comments", "CompanyName", "FileDescription", "LegalCopyright", "LegalTrademarks", "ProductName"];
const UNICODE_CODE_PAGE: u16 = 1200;
const FILE_TYPE_APPLICATION: u32 = 1;
const FILE_TYPE_LIBRARY: u32 = 2;
const PLATFORM_WIN32: u32 = 4;

fn words(out: &mut Vec<u8>, values: &[u16]) {
    out.extend(values.iter().flat_map(|v| v.to_le_bytes()));
}

fn utf16z(text: &str) -> Vec<u16> {
    text.encode_utf16().chain([0]).collect()
}

fn aligned(length: usize) -> usize {
    (length + 3) & !3
}

/// A block header: length, value length, type, key, then padding to four bytes.
fn block(out: &mut Vec<u8>, length: u16, value_length: u16, value_type: u16, key: &str) {
    words(out, &[length, value_length, value_type]);
    words(out, &utf16z(key));
    out.resize(aligned(out.len()), 0);
}

/// One name and value of the string table.
fn string_entry(name: &str, value: &str) -> Vec<u8> {
    let name = utf16z(name);
    let value = utf16z(value);
    let value_offset = aligned(6 + name.len() * 2);
    let size = value_offset + aligned(value.len() * 2);
    let mut out = Vec::with_capacity(size);
    words(&mut out, &[size as u16, (value.len() * 2) as u16, 1]);
    words(&mut out, &name);
    out.resize(value_offset, 0);
    words(&mut out, &value);
    out.resize(size, 0);
    out
}

/// The version resource: name 1, in the product's language.
pub fn version_resource(details: &VersionDetails) -> ResourceEntry {
    let VersionNumbers { major, minor, revision, .. } = details.numbers;
    let number_text = if revision > 0 {
        format!("{major}.{minor:02}.{revision:04}")
    } else {
        format!("{major}.{minor:02}")
    };
    let stem = details.output.file_stem().unwrap_or_default().to_string_lossy();
    let file_name = details.output.file_name().unwrap_or_default().to_string_lossy();

    let mut entries = Vec::new();
    for (index, (name, value)) in STRING_NAMES.iter().zip(details.strings).enumerate() {
        if !value.is_empty() {
            entries.push(string_entry(name, value));
        } else if index == 5 {
            entries.push(string_entry(name, details.title));
        }
    }
    entries.push(string_entry("FileVersion", &number_text));
    entries.push(string_entry("ProductVersion", &number_text));
    entries.push(string_entry("InternalName", &stem));
    entries.push(string_entry("OriginalFilename", &file_name));
    if details.self_registering {
        entries.push(string_entry("OLESelfRegister", ""));
    }
    // Block lengths are 16 bits wide and wrap.
    let strings_length = entries.iter().fold(0u16, |sum, e| sum.wrapping_add(e.len() as u16));

    let file_version = major.wrapping_shl(16).wrapping_add(minor);
    let file_type = if details.in_process { FILE_TYPE_LIBRARY } else { FILE_TYPE_APPLICATION };
    let fixed: [u32; 13] = [
        0xfeef_04bd,
        0x0001_0000,
        file_version,
        revision,
        file_version,
        revision,
        0,
        0,
        PLATFORM_WIN32,
        file_type,
        0,
        0,
        0,
    ];

    let mut data = Vec::new();
    block(&mut data, 0xdcu16.wrapping_add(strings_length), 0x34, 0, "VS_VERSION_INFO");
    data.extend(fixed.iter().flat_map(|v| v.to_le_bytes()));
    block(&mut data, 0x44, 0, 0, "VarFileInfo");
    block(&mut data, 0x24, 4, 0, "Translation");
    words(&mut data, &[details.language_id, UNICODE_CODE_PAGE]);
    block(&mut data, 0x3cu16.wrapping_add(strings_length), 0, 1, "StringFileInfo");
    let table = format!("{:04X}{:04X}", details.language_id, UNICODE_CODE_PAGE);
    block(&mut data, 0x18u16.wrapping_add(strings_length), 0, 1, &table);
    data.extend(entries.concat());

    ResourceEntry::new(ResourceType::Version, ResourceId::Id(1), details.language_id, data)
}
