use std::io;

use crate::{Ansi, FullPath, Tool, ToolError};

/// The effects a build has on the machine.
pub trait BuildHost {
    fn full_path(&mut self, path: &[u8]) -> io::Result<FullPath>;
    fn exists(&mut self, path: &[u8]) -> bool;
    fn is_directory(&mut self, path: &[u8]) -> bool;
    fn temp_dir(&mut self) -> io::Result<Ansi>;
    fn current_dir(&mut self) -> io::Result<Ansi>;
    fn process_id(&mut self) -> u32;
    fn tick_count(&mut self) -> u32;
    fn run_tool(
        &mut self,
        tool: Tool,
        search_path: &[u8],
        command_line: &[u8],
    ) -> Result<(), ToolError>;
    fn delete_file(&mut self, path: &[u8]) -> io::Result<()>;
    /// Binds the finished image to the libraries it imports, if the system can.
    fn bind_image(&mut self, path: &[u8]);
}

#[cfg(windows)]
pub use system::SystemHost;

#[cfg(windows)]
mod system {
    use std::ffi::{c_char, c_void, CString, OsString};
    use std::io;
    use std::os::windows::ffi::{OsStrExt, OsStringExt};

    use super::BuildHost;
    use crate::launch::{os_string, to_ansi};
    use crate::{Ansi, FullPath, Tool, ToolError};

    type BindImage = unsafe extern "system" fn(*const c_char, *const u8, *const u8) -> i32;

    #[link(name = "kernel32")]
    extern "system" {
        fn GetTickCount() -> u32;
        fn LoadLibraryA(name: *const c_char) -> *mut c_void;
        fn GetProcAddress(module: *mut c_void, name: *const c_char) -> Option<BindImage>;
        fn FreeLibrary(module: *mut c_void) -> i32;
    }

    /// The machine the build runs on.
    #[derive(Debug, Default)]
    pub struct SystemHost;

    impl BuildHost for SystemHost {
        fn full_path(&mut self, path: &[u8]) -> io::Result<FullPath> {
            let full = std::path::absolute(os_string(path))?;
            // Split before converting: in the ANSI code page a `\` byte can be
            // the second half of a character.
            let wide: Vec<u16> = full.as_os_str().encode_wide().collect();
            let cut = wide
                .iter()
                .rposition(|&c| c == u16::from(b'\\'))
                .map_or(0, |i| i + 1);
            let ansi = |part: &[u16]| to_ansi(&OsString::from_wide(part));
            Ok(FullPath {
                directory: ansi(&wide[..cut]),
                file: ansi(&wide[cut..]),
            })
        }

        fn exists(&mut self, path: &[u8]) -> bool {
            std::fs::symlink_metadata(os_string(path)).is_ok()
        }

        fn is_directory(&mut self, path: &[u8]) -> bool {
            std::fs::metadata(os_string(path)).is_ok_and(|m| m.is_dir())
        }

        fn temp_dir(&mut self) -> io::Result<Ansi> {
            Ok(to_ansi(std::env::temp_dir().as_os_str()))
        }

        fn current_dir(&mut self) -> io::Result<Ansi> {
            Ok(to_ansi(std::env::current_dir()?.as_os_str()))
        }

        fn process_id(&mut self) -> u32 {
            std::process::id()
        }

        fn tick_count(&mut self) -> u32 {
            // SAFETY: takes no arguments and cannot fail.
            unsafe { GetTickCount() }
        }

        fn run_tool(
            &mut self,
            tool: Tool,
            search_path: &[u8],
            command_line: &[u8],
        ) -> Result<(), ToolError> {
            crate::run_tool(tool, search_path, command_line)
        }

        fn delete_file(&mut self, path: &[u8]) -> io::Result<()> {
            std::fs::remove_file(os_string(path))
        }

        fn bind_image(&mut self, path: &[u8]) {
            let Ok(path) = CString::new(path) else {
                return;
            };
            // SAFETY: the names are terminated strings, the function is called
            // with the signature of `BindImage`, and the library outlives it.
            unsafe {
                let library = LoadLibraryA(c"imagehlp.dll".as_ptr());
                if library.is_null() {
                    return;
                }
                if let Some(bind) = GetProcAddress(library, c"BindImage".as_ptr()) {
                    bind(path.as_ptr(), std::ptr::null(), std::ptr::null());
                }
                FreeLibrary(library);
            }
        }
    }
}
