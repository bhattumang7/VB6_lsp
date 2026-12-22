use std::fmt;
use std::io;

use crate::{
    c2_command_line, code_generation_flags, intermediate_files, intermediate_number_base,
    intermediate_prefix, link_command_line, object_file_name, Ansi, BuildHost, BuildOptions,
    C2SwitchesTooLong, CompileJob, EmitError, FullPath, IntermediateEmitter, IntermediateJob,
    ObjectNameError, ProgramWriter, Tool, ToolError, DEFAULT_SOURCE_NAME,
};

/// A module to be compiled to native code.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct ModuleSource {
    /// `None` when the module cannot report a file name.
    pub source_name: Option<Ansi>,
}

#[derive(Debug)]
pub enum BuildError {
    Path(io::Error),
    ObjectName(ObjectNameError),
    Emit(EmitError),
    Switches(C2SwitchesTooLong),
    Tool(ToolError),
    Object(String),
    TypeLibrary(String),
}

impl fmt::Display for BuildError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            BuildError::Path(error) => error.fmt(f),
            BuildError::ObjectName(_) => f.write_str("cannot name an object file"),
            BuildError::Emit(
                EmitError::Open(text) | EmitError::Compile(text) | EmitError::Finish(text),
            ) => f.write_str(text),
            BuildError::Switches(_) => f.write_str("the code generator switches are too long"),
            BuildError::Tool(error) => error.fmt(f),
            BuildError::Object(text) | BuildError::TypeLibrary(text) => f.write_str(text),
        }
    }
}

impl std::error::Error for BuildError {}

/// One build of a program: the module objects made so far and the options.
///
/// A session ends with [`link`](Self::link) or [`abort`](Self::abort), both of
/// which remove the module objects unless temporary files are kept.
#[derive(Debug)]
pub struct BuildSession {
    options: BuildOptions,
    objects: Vec<Ansi>,
}

impl BuildSession {
    pub fn new(options: BuildOptions) -> Self {
        BuildSession {
            options,
            objects: Vec::new(),
        }
    }

    /// The module objects waiting to be linked.
    pub fn objects(&self) -> &[Ansi] {
        &self.objects
    }

    /// Compiles each module to an object file beside the output. Does nothing
    /// for a p-code build. After a failure the caller must [`abort`](Self::abort).
    pub fn compile_modules(
        &mut self,
        host: &mut dyn BuildHost,
        emitter: &mut dyn IntermediateEmitter,
        modules: &[ModuleSource],
    ) -> Result<(), BuildError> {
        if !self.options.native {
            return Ok(());
        }
        let mut temp = host.temp_dir().map_err(BuildError::Path)?;
        if !host.is_directory(&temp) {
            temp = host.current_dir().map_err(BuildError::Path)?;
        }
        let process_id = host.process_id();
        let base = intermediate_number_base(process_id, host.tick_count());
        let output_dir = self.output(host)?.directory;

        for (index, module) in (0..=u16::MAX).zip(modules) {
            let prefix = intermediate_prefix(&temp, base + u32::from(index));
            let source = module.source_name.as_deref().unwrap_or(DEFAULT_SOURCE_NAME);
            let full_source = host.full_path(source).map_err(BuildError::Path)?;
            let object = object_file_name(&full_source.file, &output_dir, |path| host.exists(path))
                .map_err(BuildError::ObjectName)?;
            self.compile_module(host, emitter, index, &prefix, source, &object)?;
            self.objects.push(object);
        }
        Ok(())
    }

    fn compile_module(
        &self,
        host: &mut dyn BuildHost,
        emitter: &mut dyn IntermediateEmitter,
        module_index: u16,
        prefix: &[u8],
        source: &[u8],
        object: &[u8],
    ) -> Result<(), BuildError> {
        let files = intermediate_files(prefix);
        let emitted = emitter.emit(&IntermediateJob {
            module_index,
            files: &files,
            source,
            object,
            flags: code_generation_flags(&self.options),
        });
        if let Err(error) = emitted {
            if matches!(error, EmitError::Open(_) | EmitError::Finish(_)) {
                delete_all(host, &files);
            }
            return Err(BuildError::Emit(error));
        }
        let line = c2_command_line(&CompileJob {
            options: &self.options,
            intermediate_prefix: prefix,
            source,
            object,
        })
        .map_err(BuildError::Switches)?;
        let run = host.run_tool(Tool::CodeGenerator, &self.options.tool_dir, &line);
        if !self.options.keep_temporary_files {
            delete_all(host, &files);
        }
        run.map_err(BuildError::Tool)
    }

    /// Writes the program's own object, links, and binds the image. Temporary
    /// files are removed whether or not this succeeds.
    pub fn link(
        self,
        host: &mut dyn BuildHost,
        writer: &mut dyn ProgramWriter,
    ) -> Result<(), BuildError> {
        let mut program_object = None;
        let result = self.run_link(host, writer, &mut program_object);
        let keep = self.options.keep_temporary_files;
        self.abort(host);
        if let (false, Some(object)) = (keep, program_object) {
            // A file that cannot be removed does not fail the build.
            let _ = host.delete_file(&object);
        }
        result
    }

    fn run_link(
        &self,
        host: &mut dyn BuildHost,
        writer: &mut dyn ProgramWriter,
        program_object: &mut Option<Ansi>,
    ) -> Result<(), BuildError> {
        let options = &self.options;
        let output = self.output(host)?;
        let named = object_file_name(&output.file, &output.directory, |path| host.exists(path));
        let object = program_object.insert(named.map_err(BuildError::ObjectName)?);
        writer.write_object(object).map_err(BuildError::Object)?;
        if let Some(path) = &options.type_library_path {
            writer
                .write_type_library(path)
                .map_err(BuildError::TypeLibrary)?;
        }
        let line = link_command_line(options, &self.objects, object);
        host.run_tool(Tool::Linker, &options.tool_dir, &line)
            .map_err(BuildError::Tool)?;
        host.bind_image(&options.output_path);
        Ok(())
    }

    /// Ends the build without linking.
    pub fn abort(self, host: &mut dyn BuildHost) {
        if !self.options.keep_temporary_files {
            delete_all(host, &self.objects);
        }
    }

    fn output(&self, host: &mut dyn BuildHost) -> Result<FullPath, BuildError> {
        host.full_path(&self.options.output_path)
            .map_err(BuildError::Path)
    }
}

fn delete_all(host: &mut dyn BuildHost, files: &[Ansi]) {
    for file in files {
        // A file that cannot be removed does not fail the build.
        let _ = host.delete_file(file);
    }
}
