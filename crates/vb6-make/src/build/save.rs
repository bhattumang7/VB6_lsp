//! The project file a build saves to keep its next revision number.

use std::fs;
use std::io;
use std::path::Path;

use vb6_formats::vbp::CompatibilityMode;
use vb6_typelib::load_library;

use super::project::{Module, Project};
use super::{BuildError, BuildInput, Unsupported};
use crate::options::{output_path, BuildEnvironment};
use crate::project_writer::{full_path, reference_line, relative_path, DebugStartup, Part, SavedProject, SavedSection};
use crate::settings::{leading_number, ProjectSettings, Startup};

mod registry;

fn refuse(part: Unsupported, name: impl Into<String>) -> BuildError {
    BuildError::Unsupported { part, name: name.into() }
}

/// The settings the project is saved with, as they are before the build. Its
/// parts hold the references; [`with_modules`] adds the rest.
pub(super) fn saved_project(
    input: &BuildInput,
    project: &Project,
    settings: &ProjectSettings,
) -> Result<SavedProject, BuildError> {
    let text = &project.text;
    let kind = project.file.project_type;
    let directory = input.project_path.parent().unwrap_or(Path::new("")).to_string_lossy().into_owned();
    let value = |key: &str| text.value(key);
    let number = |key: &str| value(key).map(leading_number);
    let flag_unless_absent = |key: &str| number(key).is_none_or(|n| n != 0);

    if input.conditional_constants.is_some() || value("CondComp").is_some_and(|v| !v.is_empty()) {
        return Err(refuse(Unsupported::SavedConstants, ""));
    }
    let name = value("Name").filter(|v| !v.is_empty()).ok_or_else(|| refuse(Unsupported::SavedName, ""))?;
    let compatible = value("CompatibleEXE32");
    // Any other number than 1 or 2 is no compatibility, and a build that asks
    // for a component it can read, or for one that is missing, has ended by now.
    let compatible_mode = match project.file.compatibility.mode {
        CompatibilityMode::NoCompatibility => 0,
        CompatibilityMode::Project => 1,
        CompatibilityMode::Binary => 2,
    };
    let relative = |path: &str, part: Unsupported| -> Result<String, BuildError> {
        let full = full_path(path, &directory).map_err(|_| refuse(part, path))?;
        Ok(relative_path(&full, &directory))
    };
    let compatible_exe = compatible
        .filter(|v| !v.is_empty())
        .map(|path| relative(path, Unsupported::SavedCompatibility))
        .transpose()?;

    let references = text
        .entries()
        .filter(|(key, _)| key.eq_ignore_ascii_case("Reference"))
        .map(|(_, value)| reference(value, &directory))
        .collect::<Result<Vec<_>, _>>()?;

    // A name given on the command line becomes the project's own.
    let (exe_name, path) = if input.environment.requested_output.is_none() && settings.exe_name.is_empty() {
        (String::new(), String::new())
    } else {
        let environment = BuildEnvironment { output_directory: None, ..input.environment.clone() };
        let output = output_path(kind, &input.project_path, settings, &environment)
            .map_err(|error| BuildError::Write { path: input.project_path.clone(), error })?;
        let name = output.file_name().unwrap_or_default().to_string_lossy().into_owned();
        let parent = output.parent().unwrap_or(Path::new("")).to_string_lossy().into_owned();
        let same = parent.trim_end_matches('\\').to_lowercase() == directory.trim_end_matches('\\').to_lowercase();
        (name, if same { String::new() } else { relative_path(&parent, &directory) })
    };

    let component = value("DebugStartupComponent");
    let debug_startup = match number("DebugStartupOption") {
        Some(0) => DebugStartup::Wait,
        Some(1) => match component {
            // The module's name is filled in once the modules are read.
            Some(component) => DebugStartup::Part(component.to_string()),
            None => return Err(refuse(Unsupported::SavedDebugStartup, "")),
        },
        Some(option @ 2..=3) => {
            DebugStartup::Target { option: option as u8, target: component.map(str::to_string) }
        }
        _ => DebugStartup::Unset,
    };

    let string = |key: &str| value(key).unwrap_or("").to_string();
    let s = &settings.switches;
    Ok(SavedProject {
        kind,
        parts: references,
        // Only a form of the project can give the icon.
        icon_form: None,
        // Without forms, anything but no startup object is `Sub Main`.
        startup: match settings.startup {
            Startup::Nothing => None,
            Startup::SubMain | Startup::Form(_) => Some("Sub Main".to_string()),
        },
        help_file: string("HelpFile"),
        require_license_key: settings.require_license_key,
        upgrade_controls: value("NoControlUpgrade").is_none(),
        title: settings.title.clone(),
        exe_name,
        path,
        command_line: string("Command32"),
        name: name.to_string(),
        help_context: number("HelpContextID").unwrap_or(0),
        description: string("Description"),
        compatible_mode,
        compatible_exe,
        version_compatible: false,
        major: settings.version.major,
        minor: settings.version.minor,
        revision: settings.version.revision,
        auto_increment: settings.version.auto_increment,
        server_support_files: settings.server_support_files,
        dll_base_address: settings.dll_base_address,
        version_strings: settings.version_strings.clone(),
        constants: String::new(),
        p_code: !settings.native_code,
        optimization: number("OptimizationType").unwrap_or(0),
        switches: [
            s.favor_pentium_pro,
            s.code_view_debug_info,
            s.no_aliasing,
            s.bounds_check,
            s.overflow_check,
            s.floating_point_check,
            s.fdiv_check,
            s.unrounded_fp,
        ],
        automation_start: number("StartMode") == Some(1),
        unattended: settings.unattended,
        retained: settings.retained,
        thread_per_object: settings.thread_per_object,
        max_threads: settings.max_threads,
        threading_model: u32::from(settings.apartment_threaded),
        remove_unused_control_info: flag_unless_absent("RemoveUnusedControlInfo"),
        debug_startup,
        use_existing_browser: flag_unless_absent("UseExistingBrowser"),
        sections: text
            .sections()
            .map(|(name, entries)| SavedSection { name: name.to_string(), entries: entries.to_vec() })
            .collect(),
    })
}

/// The line a reference is saved as.
fn reference(value: &str, directory: &str) -> Result<Part, BuildError> {
    let failed = || refuse(Unsupported::SavedReference, value);
    let registered = match registry::request(value) {
        Some(mut request) => {
            // The library the registry names, if it loads.
            let registered = registry::win32_file(&request).filter(|_| load_library(&request).is_ok());
            if registered.as_deref().is_some_and(|file| file.contains('%')) {
                return Err(failed());
            }
            if registered.is_none() {
                let path = value.split('#').nth(3).unwrap_or("");
                request.paths = vec![full_path(path, directory).map_err(|_| failed())?.into()];
                load_library(&request).map_err(|_| failed())?;
            }
            registered
        }
        None => None,
    };
    reference_line(value, directory, &|_, _, _, _| registered.clone())
        .map(Part::Reference)
        .map_err(|_| failed())
}

/// Adds the project's files to the settings to save: the modules and related
/// documents in the project file's order, then the resource file.
pub(super) fn with_modules(mut saved: SavedProject, project: &Project, modules: &[Module]) -> SavedProject {
    let directory = project.file_directory.to_string_lossy().into_owned();
    let relative = |path: &str| {
        full_path(path, &directory).map_or_else(|_| path.to_string(), |full| relative_path(&full, &directory))
    };
    let mut members = modules.iter();
    for (key, value) in project.text.entries() {
        if key.eq_ignore_ascii_case("Module") || key.eq_ignore_ascii_case("Class") {
            if let Some(module) = members.next() {
                let path = relative(&module.path.to_string_lossy());
                let name = module.name.clone();
                saved.parts.push(match module.class {
                    true => Part::Class { name, path },
                    false => Part::Module { name, path },
                });
            }
        } else if key.eq_ignore_ascii_case("RelatedDoc") {
            saved.parts.push(Part::RelatedDocument(relative(value)));
        }
    }
    if let Some(path) = project.text.value("ResFile32").filter(|v| !v.is_empty()) {
        saved.parts.push(Part::ResourceFile(relative(path)));
    }
    if let DebugStartup::Part(component) = &saved.debug_startup {
        let found = modules.iter().find(|m| m.name.eq_ignore_ascii_case(component));
        saved.debug_startup =
            found.map_or(DebugStartup::Unset, |module| DebugStartup::Part(module.name.clone()));
    }
    saved
}

/// Writes the project file, with the revision raised after a successful build.
pub(super) fn save(input: &BuildInput, mut saved: SavedProject, succeeded: bool) -> io::Result<()> {
    if fs::metadata(&input.project_path)?.permissions().readonly() {
        return Ok(());
    }
    // A revision of 9999 stays.
    if succeeded && saved.revision != 9999 {
        saved.revision += 1;
    }
    let bytes = saved.write(&|text| input.code_page.encode(text).0.into_owned());
    fs::write(&input.project_path, bytes)
}
