//! The project file and the modules it names.

use std::collections::HashMap;
use std::fs;
use std::path::{Path, PathBuf};

use encoding_rs::Encoding;
use vb6_compile::{is_startup_procedure, ProcedureKind};
use vb6_formats::vbp::{TypeLibReference, VbpFile, VbpReading};
use vb6_sema::frontend::ast::{ExprArena, ExprNode, NodeId, NodeSpans, ProcKind};
use vb6_sema::frontend::parser::{ModuleKind, Parser};
use vb6_sema::frontend::scanner::ScannerContext;
use vb6_sema::sema::{bind, BoundModule};
use vb6_syntax::frontend::cond_compile::{parse_cond_comp_args, CcValue};
use vb6_syntax::frontend::deep_stack::on_deep_stack;

use super::{BuildError, BuildInput, Unsupported};
use crate::project_file::ProjectText;
use crate::settings::{Edition, ProjectSettings};

pub(super) struct Project {
    pub file: VbpFile,
    /// The directory of the project file.
    pub file_directory: PathBuf,
    pub text: ProjectText,
}

pub(super) struct Module {
    pub name: String,
    pub context: ScannerContext,
    pub arena: ExprArena,
    pub top: Vec<NodeId>,
    pub spans: NodeSpans,
    /// Which declarations are written `Public` or `Private`, by symbol.
    pub visibility: HashMap<u32, bool>,
    /// The module bound on its own, which is enough to see what it declares.
    pub declarations: BoundModule,
    /// A procedure of the module is written `Friend`.
    pub friend_procedures: bool,
    /// A procedure of the module is written `Static`.
    pub static_procedures: bool,
    /// The number its descriptor records as the module's methods.
    pub method_count: u32,
    pub class: bool,
    /// Where the module's file is.
    pub path: PathBuf,
}

/// The standard and class modules of a project, parsed, in the order the
/// project file lists them.
pub(super) struct Modules {
    pub modules: Vec<Module>,
    /// The errors of the first module that has any. They are reported when the
    /// program is compiled, after every reason not to start on it.
    pub errors: Option<BuildError>,
}

/// The methods a standard module records: its `Sub`, `Function` and `Property`
/// procedures and its `Declare` statements, whatever their visibility. The
/// number is kept in 16 bits.
fn method_count(arena: &ExprArena, top: &[NodeId]) -> u32 {
    fn count(arena: &ExprArena, nodes: &[NodeId]) -> u32 {
        nodes
            .iter()
            .map(|&node| match arena.get(node) {
                ExprNode::ProcDecl { .. } | ExprNode::DeclareDecl { .. } => 1,
                ExprNode::Block { stmts } => count(arena, stmts),
                _ => 0,
            })
            .sum()
    }
    count(arena, top) & 0xFFFF
}

fn read(path: &Path, code_page: &'static Encoding) -> Result<String, BuildError> {
    let bytes = fs::read(path).map_err(|error| BuildError::Read { path: path.into(), error })?;
    Ok(code_page.decode_with_bom_removal(&bytes).0.into_owned())
}

fn refuse(part: Unsupported, name: impl Into<String>) -> Result<(), BuildError> {
    Err(BuildError::Unsupported { part, name: name.into() })
}

/// The settings of a class module's header, with the values a class that only
/// its own project can use has.
const CLASS_SETTINGS: [(&str, &str); 5] = [
    ("MultiUse", "-1"),
    ("Persistable", "0"),
    ("DataBindingBehavior", "0"),
    ("DataSourceBehavior", "0"),
    ("MTSTransactionMode", "0"),
];

/// The source of a class module with the lines of its header left empty, so that
/// every other line keeps its number. `None` if the header is missing, unfinished
/// or holds anything but [`CLASS_SETTINGS`].
fn without_class_header(source: &str) -> Option<String> {
    let mut lines = source.lines();
    let mut next = || lines.next().map(str::trim);
    if !next()?.eq_ignore_ascii_case("VERSION 1.0 CLASS") || !next()?.eq_ignore_ascii_case("BEGIN") {
        return None;
    }
    let mut header_lines = 3;
    loop {
        let line = next()?;
        if line.eq_ignore_ascii_case("END") {
            break;
        }
        header_lines += 1;
        let (key, rest) = line.split_once('=')?;
        let value = rest.split('\'').next()?.trim();
        let known = CLASS_SETTINGS
            .iter()
            .any(|&(name, expected)| name.eq_ignore_ascii_case(key.trim()) && expected == value);
        if !known {
            return None;
        }
    }
    let mut body = "\n".repeat(header_lines);
    for line in source.lines().skip(header_lines) {
        body.push_str(line);
        body.push('\n');
    }
    Some(body)
}

/// The name a module's source gives it.
fn declared_name(source: &str) -> Option<&str> {
    source.lines().find_map(|line| {
        let rest = line.strip_prefix("Attribute VB_Name")?;
        rest.trim_start().strip_prefix('=')?.trim().strip_prefix('"')?.strip_suffix('"')
    })
}

impl Project {
    pub fn open(input: &BuildInput) -> Result<Self, BuildError> {
        let path = &input.project_path;
        let text = read(path, input.code_page)?;
        let file = VbpFile::parse_content_in(path, &text, VbpReading::Build, input.code_page)
            .map_err(|error| BuildError::Read {
                path: path.clone(),
                error: std::io::Error::other(error),
            })?;
        if let Some(error) = file.errors.first() {
            return Err(BuildError::Read {
                path: path.clone(),
                error: std::io::Error::other(error.clone()),
            });
        }
        let text = ProjectText::of(&file);
        let file_directory = path.parent().unwrap_or(Path::new("")).to_path_buf();
        Ok(Project { file, file_directory, text })
    }

    pub fn directory_path(&self, project_path: &Path, name: &str) -> PathBuf {
        project_path.parent().unwrap_or(Path::new("")).join(name)
    }

    /// Refuses what the build does not make, before anything is compiled.
    pub fn check_parts(&self, settings: &ProjectSettings, edition: Edition) -> Result<(), BuildError> {
        let file = &self.file;
        let kinds = [
            (Unsupported::Form, &file.forms),
            (Unsupported::UserControl, &file.user_controls),
            (Unsupported::PropertyPage, &file.property_pages),
            (Unsupported::UserDocument, &file.user_documents),
            (Unsupported::Designer, &file.designers),
        ];
        for (part, members) in kinds {
            if let Some(member) = members.first() {
                let path = member.relative_path.to_string_lossy();
                let name = if member.name.is_empty() { path.into_owned() } else { member.name.clone() };
                return refuse(part, name);
            }
        }
        if let Some(object) = file.objects.first() {
            return refuse(Unsupported::Component, object.filename.clone());
        }
        for reference in &file.references {
            if let TypeLibReference::Subproject { path, .. } = reference {
                return refuse(Unsupported::ProjectReference, path.to_string_lossy());
            }
        }
        if settings.native_code && edition.compiles_native_code() {
            return refuse(Unsupported::NativeCode, "");
        }
        if settings.link_switches.as_deref().is_some_and(|s| !s.is_empty()) {
            return refuse(Unsupported::LinkSwitches, "");
        }
        Ok(())
    }

    /// The constants every module is compiled with. Those of the command line
    /// replace the project's, unless they cannot be read.
    fn constants(&self, input: &BuildInput) -> Result<Vec<(String, CcValue)>, BuildError> {
        let requested = input.conditional_constants.as_deref().map(parse_cond_comp_args);
        if let Some(Ok(constants)) = requested {
            return Ok(constants);
        }
        let own = self.text.value("CondComp").unwrap_or("");
        parse_cond_comp_args(own).map_err(|_| BuildError::ConditionalConstants)
    }

    pub fn modules(
        &self,
        input: &BuildInput,
        _settings: &ProjectSettings,
    ) -> Result<Modules, BuildError> {
        let constants = self.constants(input)?;
        let mut first_errors = None;
        let mut members: Vec<_> = self
            .file
            .modules
            .iter()
            .map(|member| (member, false))
            .chain(self.file.classes.iter().map(|member| (member, true)))
            .collect();
        members.sort_by_key(|(member, _)| member.line);
        let modules = members
            .into_iter()
            .map(|(member, class)| {
                let mut source = read(&member.absolute_path, input.code_page)?;
                if class {
                    source = without_class_header(&source).ok_or_else(|| BuildError::Unsupported {
                        part: Unsupported::ClassHeader,
                        name: member.name.clone(),
                    })?;
                }
                let name = declared_name(&source).unwrap_or(&member.name).to_owned();
                let mut context = ScannerContext::new(1, 1, input.lcid);
                context.intern_keywords();
                let mut arena = ExprArena::new();
                let kind = if class { ModuleKind::Class } else { ModuleKind::Standard };
                let mut parser = Parser::with_module_kind(&mut context, source.as_bytes(), kind);
                parser.set_conditional_constants(constants.clone());
                let top = parser.parse_module(&mut arena);
                let errors = parser.diagnostics.items().to_vec();
                let spans = std::mem::take(&mut parser.node_spans);
                let visibility = std::mem::take(&mut parser.decl_public);
                let friend_procedures = !parser.decl_friend.is_empty();
                let static_procedures = !parser.decl_static.is_empty();
                drop(parser);
                if !errors.is_empty() && first_errors.is_none() {
                    first_errors = Some(BuildError::Source { module: name.clone(), errors });
                }
                // Names are checked by the compiler, which sees every module.
                let declarations = on_deep_stack(|| bind(&context, &arena, &top, &spans, &visibility));
                let method_count = method_count(&arena, &top);
                let path = member.absolute_path.clone();
                Ok(Module {
                    name,
                    context,
                    arena,
                    top,
                    spans,
                    visibility,
                    friend_procedures,
                    static_procedures,
                    declarations,
                    method_count,
                    class,
                    path,
                })
            })
            .collect::<Result<_, BuildError>>()?;
        Ok(Modules { modules, errors: first_errors })
    }
}

/// What one module declares under the name `Main`.
enum Named {
    /// A variable or a constant, with its spelling.
    Value(String),
    /// A `Sub` or a `Function`, with its spelling.
    Procedure { spelling: String, starts: bool, declared: bool },
}

fn is_main_name(name: &str) -> bool {
    is_startup_procedure(name, ProcedureKind::Sub, 0)
}

/// What a module declares as `Main`, whether it is `Public` or `Private`.
fn named_main(module: &Module) -> Result<Option<Named>, BuildError> {
    let spelled = |sym: u32| module.context.sym_name(sym as usize);
    let mut values = module.declarations.module_vars.iter().map(|v| spelled(v.sym_id));
    if let Some(value) = values.find(|name| is_main_name(name)) {
        return Ok(Some(Named::Value(value.to_owned())));
    }
    let mut procedure = None;
    let mut property = false;
    for found in module.declarations.procs.iter().filter(|p| is_main_name(spelled(p.sym_id))) {
        let spelling = spelled(found.sym_id).to_owned();
        match found.kind {
            ProcKind::Sub | ProcKind::Function => {
                if procedure.is_some() {
                    return Err(BuildError::AmbiguousName(spelling));
                }
                procedure = Some(Named::Procedure {
                    spelling,
                    starts: found.kind == ProcKind::Sub && found.params.is_empty(),
                    // A `Declare` statement has no body.
                    declared: found.body == u32::MAX,
                });
            }
            ProcKind::PropGet | ProcKind::PropLet | ProcKind::PropSet => property = true,
        }
    }
    if procedure.is_none() && property {
        return Err(BuildError::InvalidUseOfProperty);
    }
    Ok(procedure)
}

/// The module whose `Sub Main` a program starts with, or `None` if it has none.
///
/// `Main` must not name a module or the project. Every standard module is then
/// looked through, in order: only one of them may declare the name, and it
/// starts the program if that is a `Sub` without parameters.
pub(super) fn startup(project_name: &str, modules: &[Module]) -> Result<Option<String>, BuildError> {
    if let Some(class) = modules.iter().find(|m| m.class && is_main_name(&m.name)) {
        let name = class.name.clone();
        return Err(BuildError::Unsupported { part: Unsupported::ClassNamedMain, name });
    }
    if is_main_name(project_name) || modules.iter().any(|m| is_main_name(&m.name)) {
        return Err(BuildError::MainNameTaken);
    }
    let mut found: Option<(Named, &str)> = None;
    for module in modules {
        let Some(named) = named_main(module)? else {
            continue;
        };
        if found.is_some() {
            let (Named::Value(spelling) | Named::Procedure { spelling, .. }) = named;
            return Err(BuildError::AmbiguousName(spelling));
        }
        found = Some((named, &module.name));
    }
    match found {
        Some((Named::Value(_), _)) => Err(BuildError::MainNameTaken),
        Some((Named::Procedure { declared: true, starts: true, .. }, module)) => {
            Err(BuildError::Unsupported { part: Unsupported::DeclaredSubMain, name: module.into() })
        }
        Some((Named::Procedure { starts: true, .. }, module)) => Ok(Some(module.to_owned())),
        Some((Named::Procedure { .. }, _)) | None => Ok(None),
    }
}

#[cfg(test)]
#[path = "tests/method_count.rs"]
mod method_count_tests;
