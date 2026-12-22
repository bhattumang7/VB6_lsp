use crate::{Ansi, BuildOptions, Optimization};

/// Name used for a module that cannot report a source file name.
pub const DEFAULT_SOURCE_NAME: &[u8] = b"noname.bas";

/// Extensions of the files handed to the code generator, in creation and
/// deletion order.
pub const INTERMEDIATE_EXTENSIONS: [&[u8]; 5] = [b"GL", b"SY", b"EX", b"IN", b"DB"];

/// The command line buffer of the code generator, including its terminator.
const C2_BUFFER: usize = 1000;

/// Packs the options that steer code generation into one word.
pub fn code_generation_flags(options: &BuildOptions) -> u32 {
    let optimize = options.optimization != Optimization::None;
    let fast = options.optimization == Optimization::Fast;
    [
        options.assembly_listing,
        options.debug_info,
        optimize,
        options.no_aliasing,
        fast,
        options.remove_overflow_checks,
        options.remove_float_checks,
        options.favor_pentium_pro,
        options.remove_fdiv_check,
        options.multithreaded,
        options.unrounded_float,
    ]
    .iter()
    .enumerate()
    .fold(0, |word, (bit, &set)| word | (u32::from(set) << bit))
}

/// First intermediate file number of a build; module `n` uses this plus `n`.
pub fn intermediate_number_base(process_id: u32, tick_count: u32) -> u32 {
    tick_count
        .wrapping_mul(0x1b5)
        .wrapping_add(process_id.wrapping_mul(0x35ab))
        % 0xdebad
}

/// Path shared by one module's intermediate files, which add an extension
/// directly to it. `dir` is the temporary directory.
pub fn intermediate_prefix(dir: &[u8], number: u32) -> Ansi {
    let mut prefix = dir.to_vec();
    if prefix.last() != Some(&b'\\') {
        prefix.push(b'\\');
    }
    prefix.extend_from_slice(format!("VB{number:06}").as_bytes());
    prefix
}

pub fn intermediate_files(prefix: &[u8]) -> [Ansi; 5] {
    INTERMEDIATE_EXTENSIONS.map(|extension| [prefix, extension].concat())
}

/// One module's run of the code generator.
#[derive(Clone, Copy, Debug)]
pub struct CompileJob<'a> {
    pub options: &'a BuildOptions,
    pub intermediate_prefix: &'a [u8],
    /// The module's source file name.
    pub source: &'a [u8],
    pub object: &'a [u8],
}

/// The extra switches leave no room for a command line at all.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct C2SwitchesTooLong;

/// The code generator's command line. Everything after the extra switches is
/// cut off where the line reaches 999 bytes.
pub fn c2_command_line(job: &CompileJob<'_>) -> Result<Ansi, C2SwitchesTooLong> {
    let options = job.options;
    let mut line = [b"C2 ".as_slice(), &options.c2_switches, b" "].concat();
    if line.len() >= C2_BUFFER {
        return Err(C2SwitchesTooLong);
    }

    let mut add = |parts: &[&[u8]]| {
        for part in parts {
            line.extend_from_slice(part);
        }
    };
    add(&[b" -il \"", job.intermediate_prefix, b"\""]);
    add(&[b" -f \"", job.source, b"\""]);
    add(&[b" -W 3", b" -Gy"]);
    add(&[if options.favor_pentium_pro {
        b" -G6"
    } else {
        b" -G5"
    }]);
    add(&[b" -Gs4096", b" -dos", b" -Zl"]);
    add(&[b" -Fo\"", job.object, b"\""]);
    if options.debug_info {
        add(&[b" -Zi"]);
    }
    if !options.remove_fdiv_check {
        add(&[b" -QIfdiv"]);
    }
    add(&[b" -ML", b" -basic"]);
    if options.assembly_listing {
        add(&[
            b" -FAaas",
            b" -Fa \"",
            job.intermediate_prefix,
            b".asm",
            b"\"",
        ]);
    }
    line.truncate(C2_BUFFER - 1);
    Ok(line)
}

/// What an emitter is asked to write for one module.
#[derive(Debug)]
pub struct IntermediateJob<'a> {
    pub module_index: u16,
    pub files: &'a [Ansi; 5],
    pub source: &'a [u8],
    pub object: &'a [u8],
    /// The word made by [`code_generation_flags`].
    pub flags: u32,
}

/// Why the intermediate files of a module could not be written. The stage
/// decides whether they stay on disk.
#[derive(Clone, Debug, PartialEq, Eq)]
pub enum EmitError {
    /// Creating the files or their headers failed: they are removed.
    Open(String),
    /// Compiling a procedure failed: they are closed and left behind.
    Compile(String),
    /// Writing the closing records failed: they are removed.
    Finish(String),
}

/// Writes the code generator's input files.
pub trait IntermediateEmitter {
    fn emit(&mut self, job: &IntermediateJob<'_>) -> Result<(), EmitError>;
}

/// Stands where the writer of the intermediate file contents belongs.
pub struct MissingEmitter;

impl IntermediateEmitter for MissingEmitter {
    fn emit(&mut self, _job: &IntermediateJob<'_>) -> Result<(), EmitError> {
        unimplemented!(
            "write the GL, SY, EX, IN and DB intermediate files of a module for the code generator"
        )
    }
}
