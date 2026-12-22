use crate::Ansi;

/// How the native code generator trades size for speed.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum Optimization {
    #[default]
    Fast,
    Small,
    None,
}

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct Version {
    pub major: u16,
    pub minor: u16,
}

/// Everything that decides what the build tools are asked to do.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct BuildOptions {
    /// Compile to native code; otherwise the program holds p-code only.
    pub native: bool,
    pub dll: bool,
    pub console: bool,
    pub debug_info: bool,
    pub keep_temporary_files: bool,
    pub assembly_listing: bool,

    pub optimization: Optimization,
    pub favor_pentium_pro: bool,
    pub no_aliasing: bool,
    pub remove_bounds_checks: bool,
    pub remove_overflow_checks: bool,
    pub remove_float_checks: bool,
    pub remove_fdiv_check: bool,
    pub unrounded_float: bool,
    pub multithreaded: bool,

    pub version: Version,
    pub subsystem_version: Version,
    pub base_address: u32,
    pub output_path: Ansi,
    /// Directories searched for the tools, separated by `;`.
    pub tool_dir: Ansi,
    /// Extra switches placed first on the code generator's command line.
    pub c2_switches: Ansi,
    /// Extra switches placed last on the linker's command line.
    pub link_switches: Ansi,
    /// Where the program's type library is also written as a file of its own.
    pub type_library_path: Option<Ansi>,
    /// Library of native runtime support, linked into native builds only.
    pub runtime_library: Option<Ansi>,
}
