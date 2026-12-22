//! Calls to procedures of other standard modules and access to their variables.

use vb6_codegen::{
    lower_module, lower_module_in_project, Constant, ConstantUse, LowerError, ModuleCode, ProcCode,
};
use vb6_sema::frontend::ast::{ExprArena, NodeId, NodeSpans, ProcKind};
use vb6_sema::frontend::parser::Parser;
use vb6_sema::frontend::scanner::ScannerContext;
use vb6_sema::sema::{
    bind, bind_in_project, Access, Arity, BoundModule, ExternalDecl, MemberHit, MemberLookup,
    NameResolution, ProjectScope, Qualifier, SemType, TypeName, VbaType,
};

struct Source {
    name: &'static str,
    standard: bool,
    ctx: ScannerContext,
    arena: ExprArena,
    top: Vec<NodeId>,
    spans: NodeSpans,
    visibility: std::collections::HashMap<u32, bool>,
    bound: BoundModule,
}

impl Source {
    fn parse(name: &'static str, standard: bool, text: &str) -> Self {
        let mut ctx = ScannerContext::new(1, 1, 0x0409);
        ctx.intern_keywords();
        let mut arena = ExprArena::new();
        let mut parser = Parser::new(&mut ctx, text.as_bytes());
        let top = parser.parse_module(&mut arena);
        assert!(parser.diagnostics.is_empty(), "source has diagnostics: {text}");
        let spans = std::mem::take(&mut parser.node_spans);
        let visibility = std::mem::take(&mut parser.decl_public);
        drop(parser);
        let bound = bind(&ctx, &arena, &top, &spans, &visibility);
        Source { name, standard, ctx, arena, top, spans, visibility, bound }
    }

    fn named(&self, sym_id: u32, name: &str) -> bool {
        self.ctx.sym_name(sym_id as usize).eq_ignore_ascii_case(name)
    }
}

/// Modules seen by one another through their public declarations.
struct Scope<'a>(&'a [Source]);

fn sem(ty: &VbaType) -> SemType {
    match ty {
        VbaType::Variant | VbaType::Object => SemType::LateBound,
        other => SemType::Value(other.clone()),
    }
}

impl Scope<'_> {
    fn member(&self, module: usize, name: &str) -> Option<MemberHit> {
        let source = &self.0[module];
        let hit = |decl, sem, callable| {
            Some(MemberHit {
                resolution: NameResolution::External { module, decl },
                sem,
                callable,
            })
        };
        if let Some(vi) =
            source.bound.module_vars.iter().position(|v| v.is_public && source.named(v.sym_id, name))
        {
            let var = &source.bound.module_vars[vi];
            return hit(ExternalDecl::Var(vi), sem(&var.vba_type), None);
        }
        let pi = source.bound.procs.iter().position(|p| {
            p.is_public
                && source.named(p.sym_id, name)
                && matches!(p.kind, ProcKind::Sub | ProcKind::Function)
        })?;
        let proc = &source.bound.procs[pi];
        hit(ExternalDecl::Proc(pi), sem(&proc.ret_type), Some(Arity::Known(proc.params.len())))
    }
}

impl ProjectScope for Scope<'_> {
    fn sem_of_type_name(&self, _: usize, ty: &TypeName) -> SemType {
        SemType::Unknown(ty.name.clone())
    }
    fn resolve_type_decl(&self, _: usize, _: &TypeName) -> NameResolution {
        NameResolution::Unresolved
    }
    fn resolve_qualifier(&self, _: usize, _: &str) -> NameResolution {
        NameResolution::Unresolved
    }
    fn type_name(&self, _: &SemType) -> String {
        String::new()
    }
    fn self_type(&self, _: usize) -> SemType {
        SemType::Unresolved
    }
    fn lookup_module_scope(&self, _: usize, _: &str, _: Access) -> Option<MemberHit> {
        None
    }
    fn lookup_global(&self, from: usize, name: &str) -> Option<MemberHit> {
        if name.eq_ignore_ascii_case("Project1") {
            return Some(MemberHit {
                resolution: NameResolution::Project,
                sem: SemType::Namespace(Qualifier::Project),
                callable: None,
            });
        }
        if let Some(module) = self.0.iter().position(|s| s.name.eq_ignore_ascii_case(name)) {
            return Some(MemberHit {
                resolution: NameResolution::Module(module),
                sem: SemType::Namespace(Qualifier::Module(module)),
                callable: None,
            });
        }
        (0..self.0.len()).filter(|&m| m != from).find_map(|m| self.member(m, name))
    }
    fn lookup_member(&self, _: usize, base: &SemType, name: &str, _: Access) -> MemberLookup {
        match base {
            SemType::Namespace(Qualifier::Module(module)) => {
                self.member(*module, name).map_or(MemberLookup::NoSuchMember, MemberLookup::Found)
            }
            SemType::Namespace(Qualifier::Project) => {
                let module = self.0.iter().position(|s| s.name.eq_ignore_ascii_case(name));
                let found = match module {
                    Some(module) => Some(MemberHit {
                        resolution: NameResolution::Module(module),
                        sem: SemType::Namespace(Qualifier::Module(module)),
                        callable: None,
                    }),
                    None => (0..self.0.len()).find_map(|m| self.member(m, name)),
                };
                found.map_or(MemberLookup::NoSuchMember, MemberLookup::Found)
            }
            _ => MemberLookup::NoSuchMember,
        }
    }
    fn default_member(&self, _: usize, _: &SemType) -> Option<MemberHit> {
        None
    }
}

/// Bind the modules against one another and lower module `index`.
fn lower_in(sources: &[(&'static str, bool, &str)], index: usize) -> Result<ModuleCode, LowerError> {
    let modules: Vec<Source> =
        sources.iter().map(|&(name, standard, text)| Source::parse(name, standard, text)).collect();
    let scope = Scope(&modules);
    let bound: Vec<BoundModule> = modules
        .iter()
        .enumerate()
        .map(|(i, m)| bind_in_project(&m.ctx, &m.arena, &m.top, &m.spans, &m.visibility, i, &scope))
        .collect();
    let standard: Vec<Option<&BoundModule>> =
        modules.iter().zip(&bound).map(|(m, b)| m.standard.then_some(b)).collect();
    lower_module_in_project(&standard, index, &modules[index].arena, 0x0008)
}

/// The first of two standard modules is the one lowered.
fn lower(main: &str, other: &str) -> Result<ModuleCode, LowerError> {
    lower_in(&[("Main", true, main), ("Other", true, other)], 0)
}

fn proc(code: &[u8], constants: &[(u32, u16)]) -> ProcCode {
    ProcCode {
        code: code.to_vec(),
        constants: constants.iter().map(|&(offset, index)| ConstantUse { offset, index }).collect(),
    }
}

fn called(proc_idx: usize) -> Constant {
    Constant::ModuleProcedure { module: 1, proc_idx }
}

fn variable(var_idx: usize) -> Constant {
    Constant::ModuleVariable { module: 1, var_idx }
}

#[test]
fn every_spelling_of_a_sub_call_names_the_other_module() {
    let module = lower(
        "Sub S()\nPing\nCall Ping\nOther.Ping\nCall Other.Ping\nEnd Sub\n",
        "Public Sub Pong()\nEnd Sub\nPublic Sub Ping()\nEnd Sub\n",
    )
    .expect("lowers");
    assert_eq!(module.constants, [called(1)]);
    assert_eq!(
        module.procs,
        [proc(
            &[0x0a, 0, 0, 0, 0, 0x0a, 0, 0, 0, 0, 0x0a, 0, 0, 0, 0, 0x0a, 0, 0, 0, 0, 0x14],
            &[(1, 0), (6, 0), (11, 0), (16, 0)],
        )]
    );
}

#[test]
fn arguments_follow_the_parameters_of_the_other_module() {
    let module = lower(
        concat!(
            "Sub S()\n",
            "Dim n As Long\n",
            "Take n, 2\n",
            "Call Other.Take(n, 3)\n",
            "End Sub\n",
        ),
        "Public Sub Take(a As Long, ByVal b As Integer)\nEnd Sub\n",
    )
    .expect("lowers");
    assert_eq!(module.constants, [called(0)]);
    // Last argument first; a ByRef argument is the variable's address.
    assert_eq!(
        module.procs,
        [proc(
            &[
                0xf4, 2, 0x04, 0x78, 0xff, 0x0a, 0, 0, 8, 0, //
                0xf4, 3, 0x04, 0x78, 0xff, 0x0a, 0, 0, 8, 0, //
                0x14
            ],
            &[(6, 0), (16, 0)],
        )]
    );
}

#[test]
fn a_function_of_another_module_gives_its_declared_type() {
    let module = lower(
        concat!(
            "Sub S()\n",
            "Dim n As Long\n",
            "n = Twice(1)\n",
            "n = Other.Twice(2) + n\n",
            "End Sub\n",
        ),
        "Public Function Twice(ByVal a As Integer) As Long\nEnd Function\n",
    )
    .expect("lowers");
    assert_eq!(module.constants, [called(0)]);
    assert_eq!(
        module.procs,
        [proc(
            &[
                0xf4, 1, 0x5e, 0, 0, 4, 0, 0x71, 0x78, 0xff, //
                0xf4, 2, 0x5e, 0, 0, 4, 0, 0x6c, 0x78, 0xff, 0xaa, 0x71, 0x78, 0xff, //
                0x14
            ],
            &[(3, 0), (13, 0)],
        )]
    );
}

#[test]
fn a_public_variable_of_another_module_is_named_by_one_operand() {
    let module = lower(
        "Sub S()\ncount = 1\nOther.count = Other.count\nsmall = 2\nEnd Sub\n",
        "Public count As Long\nPublic small As Integer\n",
    )
    .expect("lowers");
    assert_eq!(module.constants, [variable(0), variable(1)]);
    assert_eq!(
        module.procs,
        [proc(
            &[
                0xf5, 1, 0, 0, 0, 0x7b, 0, 0, // store
                0x76, 0, 0, 0x7b, 0, 0, // load, store
                0xf4, 2, 0x7a, 1, 0, // store
                0x14
            ],
            &[(6, 0), (9, 0), (12, 0), (17, 1)],
        )]
    );
}

#[test]
fn the_address_of_another_modules_string_is_taken_for_a_variant_source() {
    let module = lower(
        "Public Sub S()\nDim t As String\nt = Other.fx\nEnd Sub\n",
        "Public fx As String * 4\n",
    )
    .expect("lowers");
    assert_eq!(module.constants, [variable(0)]);
    assert_eq!(
        module.procs,
        [proc(&[0x05, 0, 0, 0x33, 4, 0, 0x31, 0x78, 0xff, 0x14], &[(1, 0)])]
    );
}

#[test]
fn a_variant_of_another_module_receives_a_temporary() {
    let module = lower("Sub S()\nv = 7\nEnd Sub\n", "Public v As Variant\n").expect("lowers");
    assert_eq!(module.constants, [variable(0)]);
    assert_eq!(
        module.procs,
        [proc(&[0x28, 0x6c, 0xff, 7, 0, 0xfd, 0xb6, 0, 0, 0x14], &[(7, 0)])]
    );
}

#[test]
fn a_public_constant_of_another_module_is_folded() {
    let module = lower(
        "Sub S()\nDim n As Long\nn = Limit\nn = Other.Limit\nEnd Sub\n",
        "Public Const Limit As Long = 5\n",
    )
    .expect("lowers");
    assert_eq!(module.constants, []);
    assert_eq!(
        module.procs,
        [proc(
            &[0xf5, 5, 0, 0, 0, 0x71, 0x78, 0xff, 0xf5, 5, 0, 0, 0, 0x71, 0x78, 0xff, 0x14],
            &[]
        )]
    );
}

#[test]
fn a_constant_qualified_by_the_project_is_folded() {
    for constant in ["Other.Limit", "Project1.Limit", "Project1.Other.Limit"] {
        let module = lower(
            &format!("Sub S()\nDim n As Integer\nn = {constant}\nEnd Sub\n"),
            "Public Const Limit As Integer = 7\n",
        )
        .expect("lowers");
        assert_eq!(module.constants, [], "{constant}");
        assert_eq!(
            module.procs,
            [proc(&[0xf4, 7, 0x70, 0x7a, 0xff, 0x14], &[])],
            "{constant}"
        );
    }
}

#[test]
fn qualifying_with_the_modules_own_name_stays_in_the_module() {
    let module = lower(
        "Public total As Long\nSub S()\nMain.total = 1\nMain.T\nEnd Sub\nPublic Sub T()\nEnd Sub\n",
        "",
    )
    .expect("lowers");
    assert_eq!(module.constants, [Constant::Procedure(1)]);
    assert_eq!(
        module.procs[0],
        proc(&[0xf5, 1, 0, 0, 0, 0x99, 8, 0, 0, 0, 0x0a, 0, 0, 0, 0, 0x14], &[(11, 0)])
    );
}

#[test]
fn entries_are_shared_by_procedures_and_numbered_by_first_use() {
    let module = lower(
        "Sub A()\nHelp\nx = 1\nEnd Sub\nSub B()\nx = 2\nHelp\nLocalOne\nEnd Sub\nSub LocalOne()\nEnd Sub\n",
        "Public x As Long\nPublic Sub Help()\nEnd Sub\n",
    )
    .expect("lowers");
    assert_eq!(module.constants, [called(0), variable(0), Constant::Procedure(2)]);
    assert_eq!(module.procs[0].constants, proc(&[], &[(1, 0), (11, 1)]).constants);
    assert_eq!(module.procs[1].constants, proc(&[], &[(6, 1), (9, 0), (14, 2)]).constants);
}

#[test]
fn a_procedure_of_a_module_that_is_not_standard_is_not_called_directly() {
    let result = lower_in(
        &[
            ("Main", true, "Sub S()\nPing\nEnd Sub\n"),
            ("Form1", false, "Public Sub Ping()\nEnd Sub\n"),
        ],
        0,
    );
    assert_eq!(result, Err(LowerError::UnsupportedNode));
}

#[test]
fn a_declare_of_another_module_is_not_lowered() {
    let result = lower(
        "Sub S()\nBeep\nEnd Sub\n",
        "Public Declare Sub Beep Lib \"kernel32\" ()\n",
    );
    assert_eq!(result, Err(LowerError::UnsupportedNode));
}

#[test]
fn a_module_lowered_alone_cannot_reach_another() {
    let modules =
        [Source::parse("Main", true, "Sub S()\nPing\nEnd Sub\n"), Source::parse("Other", true, "Public Sub Ping()\nEnd Sub\n")];
    let m = &modules[0];
    let bound =
        bind_in_project(&m.ctx, &m.arena, &m.top, &m.spans, &m.visibility, 0, &Scope(&modules));
    assert_eq!(lower_module(&bound, &m.arena, 0x0008), Err(LowerError::UnsupportedNode));
}

#[test]
fn an_object_variable_of_another_module_is_set_and_loaded() {
    let module = lower(
        "Sub S()\nDim o As Object\nSet Other.it = Nothing\nSet o = it\nEnd Sub\n",
        "Public it As Object\n",
    )
    .expect("lowers");
    assert_eq!(module.constants, [variable(0)]);
    assert_eq!(
        module.procs,
        [proc(
            &[0xfc, 0x63, 0xfd, 0xb8, 0, 0, 0x76, 0, 0, 0xfc, 0xf8, 0x78, 0xff, 0x14],
            &[(4, 0), (7, 0)],
        )]
    );
}
