//! Native code: the intermediate files handed to the native back end.
//!
//! A module is described by [`Module`]; [`write_module`] turns it into the
//! globals (`GL`), symbols (`SY`), code (`EX`), initializers (`IN`) and debug
//! (`DB`) files, and [`NativeEmitter`] puts them on disk for a build.

mod debug_types;
mod declarations;
mod expression;
mod paths;
mod procedure;
mod sort;
mod statement;
pub mod stream;
mod tree;
mod writer;

use std::fs::File;
use std::io::Write;

use vb6_build::{EmitError, IntermediateEmitter, IntermediateJob};

pub use tree::*;
pub use writer::IntermediateFiles;

use declarations::{Declaration, Target};
use writer::{Deferred, Writer};

/// The build options that change what is written.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct Flags {
    pub debug_info: bool,
    pub optimize: bool,
    pub no_aliasing: bool,
    pub fast_code: bool,
    pub remove_overflow_checks: bool,
    pub remove_float_checks: bool,
    pub multithreaded: bool,
    pub unrounded_float: bool,
}

impl Flags {
    /// Unpacks the word made by [`vb6_build::code_generation_flags`].
    pub fn from_word(word: u32) -> Self {
        let bit = |n: u32| word & (1 << n) != 0;
        Flags {
            debug_info: bit(1),
            optimize: bit(2),
            no_aliasing: bit(3),
            fast_code: bit(4),
            remove_overflow_checks: bit(5),
            remove_float_checks: bit(6),
            multithreaded: bit(9),
            unrounded_float: bit(10),
        }
    }

    /// The option word at the head of a procedure's code.
    fn procedure_word(self, resumes: bool, conditional_jumps: bool, handler: bool) -> u32 {
        let mut word = 0;
        if self.fast_code {
            word |= 0x80_0000;
        }
        if self.no_aliasing {
            word |= 0x200_0000;
        }
        if !self.remove_float_checks {
            word |= 0x400;
        }
        if !self.unrounded_float {
            word |= 0x4_0000;
        }
        if self.optimize {
            if !resumes && !conditional_jumps {
                word |= 0x20_0000;
                if !handler {
                    word |= 0x200;
                }
            }
            word |= 0x800;
        }
        if word & 0x20_0000 == 0 {
            word |= 0x8000_0000;
        }
        word
    }
}

/// Builds the five files of a module. `source` is its source file name.
///
/// # Panics
///
/// When the module contradicts itself: an index out of range, a symbol used as
/// something it is not, or a part that its procedure needs is missing.
pub fn write_module(module: &Module, flags: Flags, source: &[u8]) -> IntermediateFiles {
    generate(module, flags, source).0
}

/// The files and how long each was once the last procedure had been written.
fn generate(module: &Module, flags: Flags, source: &[u8]) -> (IntermediateFiles, [usize; 5]) {
    let mut writer = Writer::new(module, flags);

    let globals = &mut writer.out.globals;
    globals.byte(0x11);
    globals.word(0x386);
    globals.dword(0x0130_ba96);
    let count_at = globals.position();
    globals.dword(0xbeef_face);
    globals.byte(5);
    globals.signed(2);
    globals.word(6);
    globals.word(0);
    globals.word(0);
    if flags.debug_info {
        let debug = &mut writer.out.debug;
        debug.byte(0x0c);
        debug.byte(1);
        debug.byte(0x0a);
        debug.signed(0);
        debug.byte(3);
        debug.compact(4);
        debug.dword(2);
    }
    let source_number = writer.allocate();
    writer.out.globals.byte(0x12);
    writer.out.globals.id(source_number);
    writer.out.globals.name(source);
    let section = writer.allocate();
    writer.out.globals.byte(9);
    writer.out.globals.id(section);
    writer.out.globals.name(b".text$1");
    writer.out.globals.byte(0);
    writer.out.globals.byte(0);

    for procedure in &module.procedures {
        writer.procedure(procedure, source_number, section);
    }
    let compiled = writer.out.streams().map(|stream| stream.bytes().len());

    // Newest reference first.
    for deferred in writer.deferred.clone().into_iter().rev() {
        match deferred {
            Deferred::Symbol(id) => match module.symbols[id.0].kind {
                SymbolKind::Variable(_) => {
                    writer.variable(Target::Globals, id, Declaration::EXTERNAL)
                }
                SymbolKind::Procedure(_) => writer.external_procedure(id),
                SymbolKind::Label(_) => {}
            },
            Deferred::Name(id) => writer.external_name(id),
        }
    }
    let count = writer.next_number();
    writer.out.globals.patch_dword(count_at, count);
    writer.out.globals.byte(0x0a);
    writer.out.globals.signed(0);
    writer.out.globals.byte(0);
    writer.out.globals.byte(0);

    if flags.debug_info {
        for record in writer.types.records() {
            writer.out.debug.byte(0x0b);
            writer.out.debug.compact(record.len() as i32 - 2);
            writer.out.debug.raw(&record[2..]);
        }
        writer.out.debug.byte(7);
    }
    (writer.out, compiled)
}

impl IntermediateFiles {
    /// In creation order.
    fn streams(&self) -> [&stream::Stream; 5] {
        [
            &self.globals,
            &self.symbols,
            &self.code,
            &self.initializers,
            &self.debug,
        ]
    }
}

/// Size of the blocks a file is written in as it grows.
const BLOCK: usize = 0x1000;

/// Writes one file. A block that filled up while procedures were being
/// written fails as a compile error; anything later as a finishing error.
fn write_stream(out: &mut impl Write, bytes: &[u8], compiled: usize) -> Result<(), EmitError> {
    for (index, block) in bytes.chunks(BLOCK).enumerate() {
        out.write_all(block).map_err(|error| {
            let text = error.to_string();
            if (index + 1) * BLOCK <= compiled {
                EmitError::Compile(text)
            } else {
                EmitError::Finish(text)
            }
        })?;
    }
    Ok(())
}

/// Writes the intermediate files of the modules of a build.
#[derive(Clone, Debug, Default)]
pub struct NativeEmitter {
    /// Indexed by the job's module index.
    pub modules: Vec<Module>,
}

impl IntermediateEmitter for NativeEmitter {
    fn emit(&mut self, job: &IntermediateJob<'_>) -> Result<(), EmitError> {
        let index = usize::from(job.module_index);
        let module = self
            .modules
            .get(index)
            .ok_or_else(|| EmitError::Open(format!("there is no module {index}")))?;

        let mut files = Vec::with_capacity(job.files.len());
        for path in job.files {
            let file = File::create(paths::os_path(path))
                .map_err(|error| EmitError::Open(error.to_string()))?;
            files.push(file);
        }
        let (out, compiled) = generate(module, Flags::from_word(job.flags), job.source);
        for ((file, stream), compiled) in files.iter_mut().zip(out.streams()).zip(compiled) {
            write_stream(file, stream.bytes(), compiled)?;
        }
        Ok(())
    }
}

#[cfg(test)]
#[path = "tests/write_tests.rs"]
mod write_tests;
