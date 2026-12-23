//! The link step: the program and the files the linker writes beside it.

use std::path::PathBuf;

use vb6_formats::vbp::ProjectType;
use vb6_link::{export_file, import_library, Input, LinkError, LinkOptions, Subsystem, Version};

use crate::options::BuildOptions;
use crate::settings::is_in_process;

/// The symbol a program starts at.
const ENTRY_SYMBOL: &str = "__vbaS";

/// A file the build writes.
#[derive(Debug, PartialEq, Eq)]
pub(super) struct OutputFile {
    pub path: PathBuf,
    pub data: Vec<u8>,
}

/// Links the object file of the project. The files are in the order they are to be
/// written: the import library and the export file of a program that exports symbols,
/// named like the program up to its last `.`, and then the program.
pub(super) fn link_program(
    kind: ProjectType,
    options: &BuildOptions,
    object_name: String,
    object: Vec<u8>,
    timestamp: u32,
) -> Result<Vec<OutputFile>, LinkError> {
    let output_name = options.output.file_name().unwrap_or_default().to_string_lossy().into_owned();
    let base_name = output_name.rsplit_once('.').map_or(&*output_name, |(base, _)| base).to_owned();
    let link = LinkOptions {
        entry: ENTRY_SYMBOL.to_owned(),
        output_name,
        base_address: options.base_address,
        subsystem: Subsystem::Windows,
        subsystem_version: Version { major: options.subsystem_version.0, minor: options.subsystem_version.1 },
        version: Version { major: options.image_version.0, minor: options.image_version.1 },
        dll: is_in_process(kind),
        debug_info: false,
        remove_unreferenced: true,
        merges: vec![(".rdata".to_owned(), ".text".to_owned())],
        timestamp,
    };
    let inputs = [Input { name: object_name, data: object }];
    let beside = |extension: &str| options.output.with_file_name(format!("{base_name}.{extension}"));
    let mut files = Vec::new();
    if let Some(data) = import_library(&link, &inputs)? {
        files.push(OutputFile { path: beside("lib"), data });
    }
    if let Some(data) = export_file(&link, &inputs)? {
        files.push(OutputFile { path: beside("exp"), data });
    }
    files.push(OutputFile { path: options.output.clone(), data: vb6_link::link(&link, &inputs)? });
    Ok(files)
}

#[cfg(test)]
#[path = "tests/link_program.rs"]
mod tests;
