//! The project file and the modules it names.

use std::collections::HashMap;
use std::fs;
use std::path::{Path, PathBuf};

use encoding_rs::Encoding;
use vb6_compile::{is_startup_procedure, ProcedureKind};
use vb6_formats::vbp::{TypeLibReference, VbpFile};
use vb6_sema::frontend::ast::{ExprArena, ExprNode, NodeId, NodeSpans, ProcKind};
use vb6_sema::frontend::parser::Parser;
use vb6_sema::frontend::scanner::ScannerContext;
use vb6_sema::sema::{bind, BoundModule};
use vb6_syntax::frontend::cond_compile::{parse_cond_comp_args, CcValue};

use super::{BuildError, BuildInput, Unsupported};
use crate::project_file::ProjectText;
use crate::settings::{Edition, ProjectSettings};

pub(super) struct Project {
    pub file: VbpFile,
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
    /// The number its descriptor records as the module's methods.
    pub method_count: u32,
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
        let file = VbpFile::parse_content(path, &text).map_err(|error| BuildError::Read {
            path: path.clone(),
            error: std::io::Error::other(error),
        })?;
        let text = ProjectText::parse(&text).map_err(BuildError::ProjectFile)?;
        Ok(Project { file, text })
    }

    pub fn directory_path(&self, project_path: &Path, name: &str) -> PathBuf {
        project_path.parent().unwrap_or(Path::new("")).join(name)
    }

    /// Refuses what the build does not make, before anything is compiled.
    pub fn check_parts(&self, settings: &ProjectSettings, edition: Edition) -> Result<(), BuildError> {
        let file = &self.file;
        let kinds = [
            (Unsupported::Form, &file.forms),
            (Unsupported::Class, &file.classes),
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
        if settings.version.auto_increment {
            return refuse(Unsupported::AutoIncrement, "");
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
    ) -> Result<Vec<Module>, BuildError> {
        let constants = self.constants(input)?;
        self.file
            .modules
            .iter()
            .map(|member| {
                let source = read(&member.absolute_path, input.code_page)?;
                let name = declared_name(&source).unwrap_or(&member.name).to_owned();
                let mut context = ScannerContext::new(1, 1, input.lcid);
                context.intern_keywords();
                let mut arena = ExprArena::new();
                let mut parser = Parser::new(&mut context, source.as_bytes());
                parser.set_conditional_constants(constants.clone());
                let top = parser.parse_module(&mut arena);
                let errors: Vec<(u32, u32)> =
                    parser.diagnostics.items().iter().map(|d| (d.code, d.span.start)).collect();
                let spans = std::mem::take(&mut parser.node_spans);
                let visibility = std::mem::take(&mut parser.decl_public);
                drop(parser);
                if !errors.is_empty() {
                    return Err(BuildError::Source { module: name, errors });
                }
                // Names are checked by the compiler, which sees every module.
                let declarations = bind(&context, &arena, &top, &spans, &visibility);
                let method_count = method_count(&arena, &top);
                Ok(Module { name, context, arena, top, spans, visibility, declarations, method_count })
            })
            .collect()
    }
}

/// The module and spelling of the `Sub Main` a program can start with.
pub(super) fn startup(modules: &[Module]) -> Result<Option<String>, BuildError> {
    let mut found = None;
    for module in modules {
        for procedure in &module.declarations.procs {
            let name = module.context.sym_name(procedure.sym_id as usize);
            let kind = match procedure.kind {
                ProcKind::Sub => ProcedureKind::Sub,
                ProcKind::Function => ProcedureKind::Function,
                ProcKind::PropGet => ProcedureKind::PropertyGet,
                ProcKind::PropLet => ProcedureKind::PropertyLet,
                ProcKind::PropSet => ProcedureKind::PropertySet,
            };
            if !is_startup_procedure(name, kind, procedure.params.len()) {
                continue;
            }
            if !procedure.is_public || found.is_some() {
                refuse(Unsupported::SubMain, module.name.clone())?;
            }
            found = Some(module.name.clone());
        }
    }
    Ok(found)
}

#[cfg(test)]
#[path = "tests/method_count.rs"]
mod method_count_tests;
