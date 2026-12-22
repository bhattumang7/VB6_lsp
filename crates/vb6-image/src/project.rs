//! The tables of the project as a whole, the root record, and each module's deferred tables.

use vb6_object::SectionId;

use crate::encode::{at, target, uninitialized, ADDRESS};
use crate::{ArenaId, Arenas, Emitter, ImageError, ImageSink, ProcDescriptor, Ref};

/// The size of the root record.
pub const PROJECT_HEADER_LEN: usize = 0x23C;
const HEADER_VERSION: u32 = 500;
const DATA: u32 = 1;
const NAMED_DATA: u32 = 0x21;

/// The sections made before any module is compiled.
#[derive(Debug, Clone, Copy)]
pub struct ProjectSections {
    /// For the arena holding the object table.
    pub project: SectionId,
    /// For the arena holding the project information.
    pub project_info: SectionId,
}

/// What a module still has to put in the program once the project tables are written.
#[derive(Debug)]
pub struct ModuleOutput {
    pub arena: ArenaId,
    pub second_arena: Option<ArenaId>,
    /// One section per procedure, with its descriptor; used for p-code only.
    pub procedures: Vec<(SectionId, Option<ProcDescriptor>)>,
}

/// The root record's section and the fields of it that the project tables determine. The linking
/// step supplies the rest of the record.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ProjectHeader {
    pub section: SectionId,
    pub external_count: u32,
}

impl ProjectHeader {
    pub fn write_into(&self, record: &mut [u8; PROJECT_HEADER_LEN]) {
        record[..4].copy_from_slice(&HEADER_VERSION.to_le_bytes());
        record[0x238..].copy_from_slice(&self.external_count.to_le_bytes());
    }
}

impl Emitter {
    /// Adds the two project sections, ahead of every module's.
    pub fn begin_project(sink: &mut dyn ImageSink) -> ProjectSections {
        ProjectSections { project: sink.add_section(NAMED_DATA), project_info: sink.add_section(DATA) }
    }

    fn set_arena(&mut self, sink: &mut dyn ImageSink, arenas: &Arenas, id: ArenaId) -> Result<(), ImageError> {
        let bytes = self.emit_arena(sink, arenas, id)?;
        sink.set_data(arenas.arena(id)?.section, &bytes)?;
        Ok(())
    }

    /// Writes a module's remaining tables and procedure descriptors.
    pub fn finish_module(
        &mut self,
        sink: &mut dyn ImageSink,
        arenas: &Arenas,
        module: &ModuleOutput,
    ) -> Result<(), ImageError> {
        self.set_arena(sink, arenas, module.arena)?;
        if let Some(second) = module.second_arena {
            self.set_arena(sink, arenas, second)?;
        }
        if self.native {
            return Ok(());
        }
        for (section, procedure) in &module.procedures {
            let bytes = match procedure {
                Some(procedure) => procedure.emit(self, sink, arenas, *section)?,
                None => Vec::new(),
            };
            sink.set_data(*section, &bytes)?;
        }
        Ok(())
    }

    /// Writes the project tables, the external table and the root record, then finishes the
    /// modules. `object_table` is what the root record points at.
    pub fn finish_project(
        mut self,
        sink: &mut dyn ImageSink,
        arenas: &Arenas,
        project: ArenaId,
        project_info: ArenaId,
        object_table: Ref,
        modules: &[ModuleOutput],
    ) -> Result<ProjectHeader, ImageError> {
        self.set_arena(sink, arenas, project)?;
        self.set_arena(sink, arenas, project_info)?;

        // The external table lists the latest record first: its type, then a pointer to it.
        let externals = sink.add_section(NAMED_DATA);
        let listed: Vec<(u32, Ref)> = self.externals.iter().rev().map(|e| (e.kind, e.record)).collect();
        let mut bytes = Vec::with_capacity(8 * listed.len());
        for (kind, _) in &listed {
            bytes.extend_from_slice(&kind.to_le_bytes());
            bytes.extend_from_slice(&[0; 4]);
        }
        sink.set_data(externals, &bytes)?;
        for (i, (_, record)) in (0u32..).zip(&listed) {
            sink.add_fixup(at(externals, 8 * i + 4), target(arenas, *record, self.native)?, ADDRESS)?;
        }

        let root = sink.add_section(NAMED_DATA);
        sink.add_fixup(at(root, 4), target(arenas, object_table, self.native)?, ADDRESS)?;
        sink.add_fixup(at(root, 0x234), at(externals, 0), ADDRESS)?;
        sink.add_import_fixup(at(root, 0x1C), None, b"__vbaExceptHandler", ADDRESS)?;
        sink.add_fixup(at(root, 0x18), uninitialized(0), ADDRESS)?;
        sink.add_symbol_fixup(at(root, 0x0C), b"VB@BTXT", ADDRESS)?;
        sink.add_symbol_fixup(at(root, 0x10), b"VB@ETXT", ADDRESS)?;
        if self.native {
            sink.add_symbol_fixup(at(root, 0x20), b"__adjust_fdiv", ADDRESS)?;
        }
        let header = ProjectHeader { section: root, external_count: listed.len() as u32 };
        for module in modules {
            self.finish_module(sink, arenas, module)?;
        }
        Ok(header)
    }
}
