//! What a build takes from the machine it runs on.

use std::ffi::{c_void, OsString};
use std::fmt;
use std::os::windows::ffi::{OsStrExt, OsStringExt};
use std::path::{Path, PathBuf};
use std::ptr::{null, null_mut};
use std::time::{SystemTime, UNIX_EPOCH};

use encoding_rs::Encoding;

use crate::build::ImportSearch;
use crate::program::Language;
use crate::settings::Edition;

/// Names the directory VB6 is installed in, when it is not the directory of
/// this program.
pub const DIRECTORY_VARIABLE: &str = "VB6_DIRECTORY";
/// Names the licensed edition: `learning`, `professional` or `enterprise`.
pub const EDITION_VARIABLE: &str = "VB6_EDITION";

/// The file of the installation that holds the default application icon.
pub const PRODUCT_FILE: &str = "VB6.EXE";
/// The file of the installation that holds the strings of its language.
pub const LANGUAGE_FILE: &str = "VB6IDE.DLL";

const ICON_TYPE: usize = 0x100;
const ICON_NAME: usize = 1;
const STRING_ENVIRONMENT_LANGUAGE: u32 = 0x7d1;
const STRING_LIBRARY: u32 = 0xfc;
const STRING_LIBRARY_LANGUAGE: u32 = 0xfd;
const STRING_SECONDARY_LIBRARY: u32 = 0xfe;
const STRING_SECONDARY_LANGUAGE: u32 = 0xff;
const STRING_OVERRIDE_VALUE: u32 = 0x832;
const STRING_OVERRIDE_LANGUAGE_VALUE: u32 = 0x841;
/// The language of the environment when its strings do not say.
const NEUTRAL_LANGUAGE: u32 = 0x400;
const USER_KEY: &[u8] = b"Software\\Microsoft\\Visual Basic\\6.0\0";

/// Why something a build takes from the machine cannot be had.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum SystemError {
    /// The edition variable is not set.
    EditionNotNamed,
    /// The edition variable names no edition.
    UnknownEdition(String),
    /// This program's own path cannot be told.
    NoProgramDirectory,
    /// A file of the installation is missing or cannot be read.
    Installation(PathBuf),
    /// The installation has no default application icon.
    NoDefaultIcon(PathBuf),
    /// The system code page is not one a build can use.
    CodePage(u32),
    /// A system directory cannot be told.
    NoSystemDirectory,
}

impl fmt::Display for SystemError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            SystemError::EditionNotNamed => write!(
                f,
                "set {EDITION_VARIABLE} to the licensed edition: learning, professional or enterprise"
            ),
            SystemError::UnknownEdition(name) => write!(f, "{EDITION_VARIABLE} names no edition: {name}"),
            SystemError::NoProgramDirectory => {
                write!(f, "set {DIRECTORY_VARIABLE} to the directory VB6 is installed in")
            }
            SystemError::Installation(path) => write!(
                f,
                "cannot read {}; set {DIRECTORY_VARIABLE} to the directory VB6 is installed in",
                path.display()
            ),
            SystemError::NoDefaultIcon(path) => write!(f, "no default icon in {}", path.display()),
            SystemError::CodePage(id) => write!(f, "not supported: system code page {id}"),
            SystemError::NoSystemDirectory => f.write_str("cannot find the system directories"),
        }
    }
}

impl std::error::Error for SystemError {}

#[link(name = "kernel32")]
extern "system" {
    fn GetCommandLineA() -> *const u8;
    fn GetACP() -> u32;
    fn GetUserDefaultLCID() -> u32;
    fn GetSystemDirectoryW(buffer: *mut u16, size: u32) -> u32;
    fn GetSystemWow64DirectoryW(buffer: *mut u16, size: u32) -> u32;
    fn GetWindowsDirectoryW(buffer: *mut u16, size: u32) -> u32;
    fn LoadLibraryExW(name: *const u16, file: *mut c_void, flags: u32) -> *mut c_void;
    fn FreeLibrary(module: *mut c_void) -> i32;
    fn FindResourceA(module: *mut c_void, name: usize, kind: usize) -> *mut c_void;
    fn LoadResource(module: *mut c_void, resource: *mut c_void) -> *mut c_void;
    fn LockResource(data: *mut c_void) -> *const u8;
    fn SizeofResource(module: *mut c_void, resource: *mut c_void) -> u32;
}

#[link(name = "user32")]
extern "system" {
    fn LoadStringA(module: *mut c_void, id: u32, buffer: *mut u8, size: i32) -> i32;
}

#[link(name = "ole32")]
extern "system" {
    fn CoCreateGuid(guid: *mut [u8; 16]) -> i32;
}

#[link(name = "advapi32")]
extern "system" {
    fn RegOpenKeyExA(key: isize, name: *const u8, options: u32, access: u32, result: *mut isize) -> i32;
    fn RegQueryValueExA(
        key: isize,
        name: *const u8,
        reserved: *const u32,
        kind: *mut u32,
        data: *mut u8,
        size: *mut u32,
    ) -> i32;
    fn RegCloseKey(key: isize) -> i32;
}

/// What follows the program's name on a command line.
pub fn arguments_of(line: &[u8]) -> &[u8] {
    let end = match line.strip_prefix(b"\"") {
        Some(rest) => rest.iter().position(|&b| b == b'"').map_or(line.len(), |at| at + 2),
        None => line.iter().position(|&b| b <= b' ').unwrap_or(line.len()),
    };
    let rest = &line[end..];
    let start = rest.iter().position(|&b| b > b' ').unwrap_or(rest.len());
    &rest[start..]
}

/// The arguments this program was started with, as the system code page has them.
pub fn arguments() -> Vec<u8> {
    // SAFETY: the system's command line is a terminated string that lives as
    // long as the process.
    let line = unsafe {
        let start = GetCommandLineA();
        let length = (0..).take_while(|&at| *start.add(at) != 0).count();
        std::slice::from_raw_parts(start, length)
    };
    arguments_of(line).to_vec()
}

/// The edition a value of the edition variable names.
pub fn edition_named(value: Option<&str>) -> Result<Edition, SystemError> {
    let value = value.ok_or(SystemError::EditionNotNamed)?;
    [
        ("learning", Edition::Learning),
        ("professional", Edition::Professional),
        ("enterprise", Edition::Enterprise),
    ]
    .into_iter()
    .find(|(name, _)| value.eq_ignore_ascii_case(name))
    .map(|(_, edition)| edition)
    .ok_or_else(|| SystemError::UnknownEdition(value.to_owned()))
}

pub fn edition() -> Result<Edition, SystemError> {
    let value = std::env::var_os(EDITION_VARIABLE);
    edition_named(value.as_deref().map(|v| v.to_string_lossy()).as_deref())
}

/// The directory VB6 is installed in.
pub fn installation_directory() -> Result<PathBuf, SystemError> {
    if let Some(directory) = std::env::var_os(DIRECTORY_VARIABLE).filter(|v| !v.is_empty()) {
        return std::path::absolute(directory).map_err(|_| SystemError::NoProgramDirectory);
    }
    let program = std::env::current_exe().map_err(|_| SystemError::NoProgramDirectory)?;
    program.parent().map(Path::to_path_buf).ok_or(SystemError::NoProgramDirectory)
}

/// The system code page and its identifier.
pub fn code_page() -> Result<(&'static Encoding, u16), SystemError> {
    // SAFETY: takes nothing and only returns a number.
    let id = unsafe { GetACP() };
    let encoding = match id {
        874 => encoding_rs::WINDOWS_874,
        932 => encoding_rs::SHIFT_JIS,
        936 => encoding_rs::GBK,
        949 => encoding_rs::EUC_KR,
        950 => encoding_rs::BIG5,
        1250 => encoding_rs::WINDOWS_1250,
        1251 => encoding_rs::WINDOWS_1251,
        1252 => encoding_rs::WINDOWS_1252,
        1253 => encoding_rs::WINDOWS_1253,
        1254 => encoding_rs::WINDOWS_1254,
        1255 => encoding_rs::WINDOWS_1255,
        1256 => encoding_rs::WINDOWS_1256,
        1257 => encoding_rs::WINDOWS_1257,
        1258 => encoding_rs::WINDOWS_1258,
        _ => return Err(SystemError::CodePage(id)),
    };
    Ok((encoding, id as u16))
}

/// The default locale of the user.
pub fn user_locale() -> u32 {
    // SAFETY: takes nothing and only returns a number.
    unsafe { GetUserDefaultLCID() }
}

/// A new identifier, if one can be made.
pub fn new_identifier() -> Option<[u8; 16]> {
    let mut identifier = [0; 16];
    // SAFETY: the buffer has the size of an identifier.
    let status = unsafe { CoCreateGuid(&mut identifier) };
    (status >= 0).then_some(identifier)
}

/// Seconds since 1970, as a program's time stamp holds them.
pub fn timestamp() -> u32 {
    SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map_or(0, |elapsed| elapsed.as_secs() as u32)
}

/// A file of the installation opened for its resources.
struct Resources(*mut c_void);

impl Resources {
    fn open(path: &Path) -> Result<Self, SystemError> {
        /// Loaded as data, so that nothing in it runs.
        const AS_DATA: u32 = 0x2;
        let name: Vec<u16> = path.as_os_str().encode_wide().chain([0]).collect();
        // SAFETY: the name is terminated.
        let module = unsafe { LoadLibraryExW(name.as_ptr(), null_mut(), AS_DATA) };
        if module.is_null() {
            return Err(SystemError::Installation(path.to_path_buf()));
        }
        Ok(Resources(module))
    }

    /// A string resource, cut to what a buffer of `size` bytes holds with its
    /// terminator. A missing string is empty.
    fn string(&self, id: u32, size: usize) -> Vec<u8> {
        let mut buffer = vec![0; size];
        // SAFETY: the length passed is the buffer's.
        let length = unsafe { LoadStringA(self.0, id, buffer.as_mut_ptr(), size as i32) };
        buffer.truncate(usize::try_from(length).unwrap_or(0));
        buffer
    }

    fn numbered(&self, kind: usize, name: usize) -> Option<Vec<u8>> {
        // SAFETY: the pointers come from the calls before them, and the data
        // stays while the module is loaded.
        unsafe {
            let resource = FindResourceA(self.0, name, kind);
            if resource.is_null() {
                return None;
            }
            let data = LoadResource(self.0, resource);
            if data.is_null() {
                return None;
            }
            let bytes = LockResource(data);
            if bytes.is_null() {
                return None;
            }
            let size = SizeofResource(self.0, resource) as usize;
            Some(std::slice::from_raw_parts(bytes, size).to_vec())
        }
    }
}

impl Drop for Resources {
    fn drop(&mut self) {
        // SAFETY: the module was loaded by `open` and is freed once.
        unsafe { FreeLibrary(self.0) };
    }
}

/// The default application icon, as the content of an icon file.
pub fn default_icon(directory: &Path) -> Result<Vec<u8>, SystemError> {
    let path = directory.join(PRODUCT_FILE);
    Resources::open(&path)?
        .numbered(ICON_TYPE, ICON_NAME)
        .ok_or(SystemError::NoDefaultIcon(path))
}

/// The number a hexadecimal text starts with.
pub fn hexadecimal(text: &[u8]) -> u32 {
    let text = text.trim_ascii_start();
    let (negative, text) = match text {
        [b'-', rest @ ..] => (true, rest),
        [b'+', rest @ ..] => (false, rest),
        _ => (false, text),
    };
    let text = match text {
        [b'0', b'x' | b'X', rest @ ..] => rest,
        _ => text,
    };
    let value = text
        .iter()
        .map_while(|&b| (b as char).to_digit(16))
        .fold(0u32, |value, digit| value.wrapping_mul(16).wrapping_add(digit));
    if negative {
        value.wrapping_neg()
    } else {
        value
    }
}

/// The number a decimal text starts with.
pub fn decimal(text: &[u8]) -> u32 {
    let text = text.trim_ascii_start();
    let (negative, text) = match text {
        [b'-', rest @ ..] => (true, rest),
        [b'+', rest @ ..] => (false, rest),
        _ => (false, text),
    };
    let value = text
        .iter()
        .map_while(|&b| (b as char).to_digit(10))
        .fold(0u32, |value, digit| value.wrapping_mul(10).wrapping_add(digit));
    if negative {
        value.wrapping_neg()
    } else {
        value
    }
}

/// A value of the user's settings and the length it has, if it can be read into
/// `size` bytes.
fn user_value(name: &[u8], size: usize) -> Option<(Vec<u8>, usize)> {
    const CURRENT_USER: isize = 0x8000_0001u32 as i32 as isize;
    const READ: u32 = 0x2_0019;
    let name: Vec<u8> = name.iter().copied().chain([0]).collect();
    let mut key = 0;
    // SAFETY: the names are terminated, and the length passed is the buffer's.
    unsafe {
        if RegOpenKeyExA(CURRENT_USER, USER_KEY.as_ptr(), 0, READ, &mut key) != 0 {
            return None;
        }
        let mut data = vec![0; size];
        let mut length = size as u32;
        let status =
            RegQueryValueExA(key, name.as_ptr(), null(), null_mut(), data.as_mut_ptr(), &mut length);
        RegCloseKey(key);
        (status == 0).then_some((data, length as usize))
    }
}

/// The languages of the installation and of the user's settings, and the
/// language of the development environment.
pub fn languages(directory: &Path) -> Result<(Language, u16), SystemError> {
    let strings = Resources::open(&directory.join(LANGUAGE_FILE))?;
    let environment = strings.string(STRING_ENVIRONMENT_LANGUAGE, 8);
    let environment = if environment.is_empty() { NEUTRAL_LANGUAGE } else { hexadecimal(&environment) };
    let registry_override = user_value(&strings.string(STRING_OVERRIDE_VALUE, 0x28), 14)
        .and_then(|(mut data, length)| {
            // A value of one byte is an empty one.
            (length != 1).then(|| {
                data.truncate(length);
                data
            })
        });
    let override_id = user_value(&strings.string(STRING_OVERRIDE_LANGUAGE_VALUE, 0x28), 0x28)
        .map_or(0x409, |(data, _)| decimal(&data));
    let language = Language {
        library: strings.string(STRING_LIBRARY, 0x28),
        id: hexadecimal(&strings.string(STRING_LIBRARY_LANGUAGE, 0x28)),
        secondary_library: strings.string(STRING_SECONDARY_LIBRARY, 0x28),
        secondary_id: hexadecimal(&strings.string(STRING_SECONDARY_LANGUAGE, 0x28)),
        registry_override,
        override_id,
    };
    Ok((language, environment as u16))
}

fn directory_of(query: unsafe extern "system" fn(*mut u16, u32) -> u32) -> Option<PathBuf> {
    let mut buffer = [0; 0x8000];
    // SAFETY: the length passed is the buffer's.
    let length = unsafe { query(buffer.as_mut_ptr(), buffer.len() as u32) } as usize;
    (length > 0 && length < buffer.len())
        .then(|| PathBuf::from(OsString::from_wide(&buffer[..length])))
}

/// A directory as a 32-bit program sees it: the native system directory stands
/// for the one with the 32-bit libraries.
pub fn as_32_bit(directory: &Path, native: &Path, libraries: &Path) -> PathBuf {
    let mut parts = directory.components();
    let inside = native.components().all(|wanted| {
        parts
            .next()
            .is_some_and(|part| part.as_os_str().eq_ignore_ascii_case(wanted.as_os_str()))
    });
    if !inside {
        return directory.to_path_buf();
    }
    let rest = parts.as_path();
    if rest.as_os_str().is_empty() {
        libraries.to_path_buf()
    } else {
        libraries.join(rest)
    }
}

/// Where a 32-bit program in the installation directory finds its libraries.
pub fn import_search(
    directory: &Path,
    code_page: &'static Encoding,
) -> Result<ImportSearch, SystemError> {
    let missing = SystemError::NoSystemDirectory;
    let windows = directory_of(GetWindowsDirectoryW).ok_or(missing.clone())?;
    let native = directory_of(GetSystemDirectoryW).ok_or(missing.clone())?;
    // A system without a second directory has only 32-bit libraries.
    let libraries = directory_of(GetSystemWow64DirectoryW).unwrap_or_else(|| native.clone());
    let current = std::env::current_dir().map_err(|_| missing)?;
    let mut directories = vec![
        directory.to_path_buf(),
        libraries.clone(),
        windows.join("System"),
        windows,
        current.clone(),
    ];
    if let Some(path) = std::env::var_os("PATH") {
        directories.extend(
            std::env::split_paths(&path)
                .filter(|entry| !entry.as_os_str().is_empty())
                .map(|entry| as_32_bit(&entry, &native, &libraries)),
        );
    }
    Ok(ImportSearch { current, directories, code_page })
}
