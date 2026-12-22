//! The file the registry names for a referenced library.

use std::path::PathBuf;

use vb6_typelib::TypeLibraryRequest;

/// The library a `Reference=` value of the form
/// `*\G{guid}#major.minor#lcid#path#description` asks for, without files.
pub(super) fn request(value: &str) -> Option<TypeLibraryRequest> {
    let (guid, rest) = value.strip_prefix("*\\G")?.split_once('#')?;
    let mut fields = rest.splitn(4, '#');
    let (major, minor) = fields.next()?.split_once('.')?;
    let lcid = fields.next()?;
    let description = fields.nth(1).unwrap_or("");
    Some(TypeLibraryRequest {
        guid: guid.to_string(),
        major: u16::from_str_radix(major, 16).ok()?,
        minor: u16::from_str_radix(minor, 16).ok()?,
        lcid: u32::from_str_radix(lcid, 16).ok()?,
        paths: Vec::<PathBuf>::new(),
        description: description.to_string(),
    })
}

/// The `win32` file (else `win16`) of the registered library, in the 32-bit
/// view of the registry.
#[cfg(windows)]
pub(super) fn win32_file(request: &TypeLibraryRequest) -> Option<String> {
    use vb6_typelib::locate::{
        language_candidates, parse_version_key, select_version, version_key, RegisteredVersion,
    };
    use windows_registry::{Key, CLASSES_ROOT};

    const KEY_WOW64_32KEY: u32 = 0x0200;
    let open = |path: &str| -> Option<Key> {
        CLASSES_ROOT.options().read().access(KEY_WOW64_32KEY).open(path).ok()
    };
    let names = |key: &Key| -> Vec<String> { key.keys().map(|keys| keys.collect()).unwrap_or_default() };

    let library = format!("TypeLib\\{}", request.guid);
    let versions: Vec<RegisteredVersion> =
        names(&open(&library)?).iter().filter_map(|name| parse_version_key(name)).collect();
    let version = select_version(&versions, request.major, request.minor)?;
    let version = format!("{library}\\{}", version_key(version));
    let languages = names(&open(&version)?);
    language_candidates(request.lcid, &languages).into_iter().find_map(|language| {
        ["win32", "win16"].into_iter().find_map(|platform| {
            open(&format!("{version}\\{language}\\{platform}"))?.get_string("").ok()
        })
    })
}

#[cfg(not(windows))]
pub(super) fn win32_file(_: &TypeLibraryRequest) -> Option<String> {
    None
}
