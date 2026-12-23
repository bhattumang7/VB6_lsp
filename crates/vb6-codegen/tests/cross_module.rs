//! Calls to procedures of other standard modules and access to their variables.

mod common;

use vb6_codegen::{
    lower_class_module_in_project, lower_module, lower_module_in_project, ClassPlaces, Constant, ConstantUse, LowerErrorKind,
    ModuleCode, ProcCode, ProcedureFrame,
};
use vb6_codegen::module_data::{DataItem, DataKind};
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
    fn enum_member(&self, module: usize, enum_idx: usize, name: &str) -> Option<MemberHit> {
        let source = &self.0[module];
        let members = &source.bound.enum_decls[enum_idx].members;
        let member_idx = members.iter().position(|m| source.named(m.sym_id, name))?;
        let decl = ExternalDecl::EnumMember { enum_idx, member_idx };
        Some(MemberHit {
            resolution: NameResolution::External { module, decl },
            sem: SemType::Value(VbaType::Long),
            callable: None,
        })
    }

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
            // A record variable is typed by the declaration of its record.
            let record = match var.vba_type {
                VbaType::UserDefined(sym) => {
                    source.bound.type_decls.iter().position(|t| t.sym_id == sym)
                }
                _ => None,
            };
            let typed = record.map_or_else(|| sem(&var.vba_type), |idx| SemType::Udt { module, idx });
            return hit(ExternalDecl::Var(vi), typed, None);
        }
        let enumeration = source
            .bound
            .enum_decls
            .iter()
            .position(|e| e.is_public && source.named(e.sym_id, name));
        if let Some(idx) = enumeration {
            return Some(MemberHit {
                resolution: NameResolution::External { module, decl: ExternalDecl::Enum(idx) },
                sem: SemType::Namespace(Qualifier::Enum { module, idx }),
                callable: None,
            });
        }
        if let Some(found) = (0..source.bound.enum_decls.len())
            .filter(|&idx| source.bound.enum_decls[idx].is_public)
            .find_map(|idx| self.enum_member(module, idx, name))
        {
            return Some(found);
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

impl Scope<'_> {
    /// The `Type` or `Enum` a name stands for: the module's own before the
    /// public ones of the others.
    fn type_decl(&self, from: usize, ty: &TypeName) -> Option<(usize, ExternalDecl)> {
        let found = |module: usize| {
            let source = &self.0[module];
            let visible = |public: bool| public || module == from;
            let record = source
                .bound
                .type_decls
                .iter()
                .position(|t| visible(t.is_public) && source.named(t.sym_id, &ty.name))
                .map(ExternalDecl::Type);
            record
                .or_else(|| {
                    let enums = &source.bound.enum_decls;
                    enums
                        .iter()
                        .position(|e| visible(e.is_public) && source.named(e.sym_id, &ty.name))
                        .map(ExternalDecl::Enum)
                })
                .map(|decl| (module, decl))
        };
        match &ty.qualifier {
            Some(name) => found(self.0.iter().position(|s| s.name.eq_ignore_ascii_case(name))?),
            None => found(from).or_else(|| (0..self.0.len()).find_map(found)),
        }
    }
}

impl ProjectScope for Scope<'_> {
    fn sem_of_type_name(&self, from: usize, ty: &TypeName) -> SemType {
        match self.type_decl(from, ty) {
            Some((module, ExternalDecl::Type(idx))) => SemType::Udt { module, idx },
            _ => SemType::Unknown(ty.name.clone()),
        }
    }
    fn resolve_type_decl(&self, from: usize, ty: &TypeName) -> NameResolution {
        self.type_decl(from, ty).map_or(NameResolution::Unresolved, |(module, decl)| {
            NameResolution::External { module, decl }
        })
    }
    fn resolve_qualifier(&self, _: usize, qualifier: &str) -> NameResolution {
        self.0
            .iter()
            .position(|s| s.name.eq_ignore_ascii_case(qualifier))
            .map_or(NameResolution::Unresolved, NameResolution::Module)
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
            SemType::Namespace(Qualifier::Enum { module, idx }) => self
                .enum_member(*module, *idx, name)
                .map_or(MemberLookup::NoSuchMember, MemberLookup::Found),
            SemType::Udt { module, idx } => {
                let source = &self.0[*module];
                let members = &source.bound.type_decls[*idx].members;
                let Some(member_idx) = members.iter().position(|m| source.named(m.sym_id, name))
                else {
                    return MemberLookup::NoSuchMember;
                };
                MemberLookup::Found(MemberHit {
                    resolution: NameResolution::External {
                        module: *module,
                        decl: ExternalDecl::TypeMember { type_idx: *idx, member_idx },
                    },
                    sem: sem(&members[member_idx].vba_type),
                    callable: None,
                })
            }
            _ => MemberLookup::NoSuchMember,
        }
    }
    fn default_member(&self, _: usize, _: &SemType) -> Option<MemberHit> {
        None
    }
}

/// Bind the modules against one another and lower module `index`.
fn lower_in(sources: &[(&'static str, bool, &str)], index: usize) -> Result<ModuleCode, LowerErrorKind> {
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
        .map_err(|error| error.kind)
}

/// The first of two standard modules is the one lowered.
fn lower(main: &str, other: &str) -> Result<ModuleCode, LowerErrorKind> {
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
    assert_eq!(result, Err(LowerErrorKind::UnsupportedNode));
}

#[test]
fn a_declare_of_another_module_is_called_by_its_declaration() {
    let module = lower(
        "Sub S()\nBeep\nEnd Sub\n",
        "Public Declare Sub Beep Lib \"kernel32\" ()\n",
    )
    .expect("lowers");
    assert_eq!(module.constants, [Constant::Declare { module: Some(1), proc_idx: 0 }]);
    assert_eq!(module.procs, [proc(&common::bytes("0a 00 00 00 00 3c 14"), &[(1, 0)])]);
}

#[test]
fn byval_at_a_byref_parameter_of_another_module_is_refused() {
    let result = lower(
        "Sub S()\nDim l As Long\nPing ByVal l\nEnd Sub\n",
        "Public Sub Ping(a As Long)\nEnd Sub\n",
    );
    assert_eq!(result.err(), Some(LowerErrorKind::UnsupportedNode));
}

#[test]
fn a_declare_of_another_module_takes_a_value_for_a_marked_byref_parameter() {
    let module = lower(
        "Sub S()\nBeep ByVal 5&\nEnd Sub\n",
        "Public Declare Sub Beep Lib \"kernel32\" (a As Long)\n",
    )
    .expect("lowers");
    assert_eq!(module.constants, [Constant::Declare { module: Some(1), proc_idx: 0 }]);
    assert_eq!(module.procs, [proc(&common::bytes("f5 05 00 00 00 0a 00 00 04 00 3c 14"), &[(6, 0)])]);
}

#[test]
fn a_module_lowered_alone_cannot_reach_another() {
    let modules =
        [Source::parse("Main", true, "Sub S()\nPing\nEnd Sub\n"), Source::parse("Other", true, "Public Sub Ping()\nEnd Sub\n")];
    let m = &modules[0];
    let bound =
        bind_in_project(&m.ctx, &m.arena, &m.top, &m.spans, &m.visibility, 0, &Scope(&modules));
    let kind = lower_module(&bound, &m.arena, 0x0008).map_err(|error| error.kind);
    assert_eq!(kind, Err(LowerErrorKind::UnsupportedNode));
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

/// The record every test below uses, its members named after nothing in the
/// module lowered.
const RECORD: &str = "Public Type Rec\nCount As Integer\nTotal As Long\nEnd Type\n";

const USE_LOCAL_RECORD: &str = concat!(
    "Sub S()\n",
    "Dim r As Rec\n",
    "Dim n As Long\n",
    "r.Total = 7\n",
    "n = r.Total\n",
    "r.Count = 2\n",
    "End Sub\n",
);

#[test]
fn a_local_of_another_modules_record_type_lowers_as_one_of_its_own() {
    let own = lower_module_alone(&format!("{RECORD}{USE_LOCAL_RECORD}"));
    let other = lower(USE_LOCAL_RECORD, RECORD).expect("lowers");
    let qualified = lower(&USE_LOCAL_RECORD.replace("As Rec", "As Other.Rec"), RECORD)
        .expect("lowers");
    // `r.Total = 7`, `n = r.Total`, `r.Count = 2`.
    let code = [
        0xf5, 7, 0, 0, 0, 0x71, 0x78, 0xff, //
        0x6c, 0x78, 0xff, 0x71, 0x70, 0xff, //
        0xf4, 2, 0x70, 0x74, 0xff, //
        0x14,
    ];
    let placed = |m: &ModuleCode| {
        let ProcedureFrame::Laid(frame) = &m.frames[0] else { panic!("no frame") };
        (frame.frame_low, frame.locals.iter().map(|l| l.offset).collect::<Vec<_>>())
    };
    for module in [&own, &other, &qualified] {
        assert_eq!(module.procs, [proc(&code, &[])]);
        assert_eq!(placed(module), (-144, vec![-140, -144]));
    }
}

#[test]
fn every_type_of_field_of_another_modules_record_lowers_as_one_of_its_own() {
    // The code reading the field into a variable of its type; `None` where a
    // record with such a field is refused, its own module's included.
    let cases: [(&str, Option<&[u8]>); 11] = [
        ("Byte", Some(&[0xfc, 0xe0, 0x78, 0xff, 0xfc, 0xf0, 0x76, 0xff, 0x14])),
        ("Boolean", Some(&[0x6b, 0x78, 0xff, 0x70, 0x76, 0xff, 0x14])),
        ("Integer", Some(&[0x6b, 0x78, 0xff, 0x70, 0x76, 0xff, 0x14])),
        ("Long", Some(&[0x6c, 0x78, 0xff, 0x71, 0x74, 0xff, 0x14])),
        ("Single", Some(&[0x6e, 0x78, 0xff, 0x73, 0x74, 0xff, 0x14])),
        ("Double", Some(&[0x6f, 0x74, 0xff, 0x74, 0x6c, 0xff, 0x14])),
        ("Currency", Some(&[0x6d, 0x74, 0xff, 0x72, 0x6c, 0xff, 0x14])),
        ("Date", Some(&[0x6f, 0x74, 0xff, 0x74, 0x6c, 0xff, 0x14])),
        ("String", Some(&[0x6c, 0x78, 0xff, 0x43, 0x74, 0xff, 0x14])),
        ("Object", None),
        ("Variant", None),
    ];
    for (ty, code) in cases {
        let declared = format!("Public Type Rec\nF As {ty}\nEnd Type\n");
        let used = format!("Sub S()\nDim r As Rec\nDim v As {ty}\nv = r.F\nEnd Sub\n");
        let source = Source::parse("Main", true, &format!("{declared}{used}"));
        let own = lower_module(&source.bound, &source.arena, 0x0008).map_err(|e| e.kind);
        let other = lower(&used, &declared);
        match code {
            Some(code) => {
                assert_eq!(own.expect(ty).procs, [proc(code, &[])], "{ty}");
                assert_eq!(other.expect(ty).procs, [proc(code, &[])], "{ty}");
            }
            None => assert_eq!(other.err(), own.err(), "{ty}"),
        }
    }
}

#[test]
fn a_module_variable_of_another_modules_record_or_enumeration_type_is_laid_out() {
    let declared = concat!(
        "Public Type Inner\nB As Byte\nD As Double\nEnd Type\n",
        "Public Enum Colour\nRed\nEnd Enum\n",
        "Public Type Outer\nI As Inner\nC As Colour\nEnd Type\n",
    );
    let used = "Dim o As Outer\nDim c As Colour\n";
    let other = lower(used, declared).expect("lowers");
    let own = lower_module_alone(&format!("{declared}{used}"));
    let kinds: Vec<DataKind> = other.data.variables.iter().map(|v| v.kind.clone()).collect();
    assert_eq!(
        kinds,
        [
            DataKind::Record(vec![
                DataKind::Record(vec![DataKind::Byte, DataKind::Double]),
                DataKind::Long,
            ]),
            DataKind::Long,
        ]
    );
    let placed = |m: &ModuleCode| -> Vec<(u16, DataKind)> {
        m.data.variables.iter().map(|v| (v.offset, v.kind.clone())).collect()
    };
    assert_eq!(placed(&other), placed(&own));
    assert_eq!(other.data.size, 24);
}

#[test]
fn one_name_written_for_two_record_types_is_refused() {
    let result = lower_in(
        &[
            ("Main", true, "Dim a As Other.Rec\nDim b As Third.Rec\n"),
            ("Other", true, RECORD),
            ("Third", true, RECORD),
        ],
        0,
    );
    assert_eq!(result.err(), Some(LowerErrorKind::UnsupportedNode));
}

fn lower_module_alone(text: &str) -> ModuleCode {
    let source = Source::parse("Main", true, text);
    lower_module(&source.bound, &source.arena, 0x0008).expect("lowers")
}

#[test]
fn an_element_of_another_modules_array() {
    let module = lower(
        "Sub S()\nDim n As Long\nn = a(1)\nn = Other.a(2)\nEnd Sub\n",
        "Public a(3) As Long\n",
    )
    .expect("lowers");
    assert_eq!(module.constants, [variable(0)]);
    assert_eq!(
        module.procs,
        [proc(
            &[
                0xf5, 1, 0, 0, 0, 5, 0, 0, 0x9e, 0x71, 0x78, 0xff, // n = a(1)
                0xf5, 2, 0, 0, 0, 5, 0, 0, 0x9e, 0x71, 0x78, 0xff, // n = Other.a(2)
                0x14
            ],
            &[(6, 0), (18, 0)],
        )]
    );
}

#[test]
fn a_public_variable_of_another_module_is_passed_byref_by_its_address() {
    let module = lower(
        "Sub S()\nTake Other.count\nEnd Sub\nSub Take(a As Long)\nEnd Sub\n",
        "Public count As Long\n",
    )
    .expect("lowers");
    assert_eq!(module.constants, [variable(0), Constant::Procedure(1)]);
    assert_eq!(
        module.procs[0],
        proc(&[0x05, 0, 0, 0x0a, 1, 0, 4, 0, 0x14], &[(1, 0), (4, 1)])
    );
}

#[test]
fn another_modules_record_is_passed_to_its_procedure_and_read_through_the_parameter() {
    let taking = format!("{RECORD}Public Sub Take(x As Rec)\nEnd Sub\n");
    let module = lower("Sub S()\nDim r As Rec\nTake r\nEnd Sub\n", &taking).expect("lowers");
    assert_eq!(module.constants, [called(0)]);
    assert_eq!(module.procs, [proc(&[0x04, 0x74, 0xff, 0x0a, 0, 0, 4, 0, 0x14], &[(4, 0)])]);

    let module = lower("Sub S(p As Rec)\nDim n As Long\nn = p.Total\nTake p\nEnd Sub\n", &taking)
        .expect("lowers");
    assert_eq!(
        module.procs,
        [proc(
            &[0x94, 0x0c, 0, 4, 0, 0x71, 0x78, 0xff, 0x6c, 0x0c, 0, 0x0a, 0, 0, 4, 0, 0x14],
            &[(12, 0)],
        )]
    );
}

#[test]
fn a_parameter_of_another_modules_enumeration_is_a_long() {
    let taking = "Public Enum Colour\nRed\nEnd Enum\nPublic Sub Take(x As Colour)\nEnd Sub\n";
    let used = "Sub S(c As Colour)\nDim n As Long\nn = c\nTake c\nTake n\nEnd Sub\n";
    let long = "Sub S(c As Long)\nDim n As Long\nn = c\nTake c\nTake n\nEnd Sub\n";
    let module = lower(used, taking).expect("lowers");
    assert_eq!(module.constants, [called(0)]);
    assert_eq!(
        module.procs,
        [proc(
            &[
                0x80, 0x0c, 0, 0x71, 0x78, 0xff, 0x6c, 0x0c, 0, 0x0a, 0, 0, 4, 0, 0x04, 0x78,
                0xff, 0x0a, 0, 0, 4, 0, 0x14,
            ],
            &[(10, 0), (18, 0)],
        )]
    );
    assert_eq!(module.procs, lower(long, taking).expect("lowers").procs);
}

/// The code of the first procedure of `main`, lowered beside the other module.
#[track_caller]
fn first_code(main: &str, other: &str) -> Vec<u8> {
    lower(main, other).expect("lowers").procs[0].code.to_vec()
}

#[test]
fn members_of_another_modules_enumeration_are_long_constants() {
    let other = "Public Enum Colour\nred\ngreen = 5\nEnd Enum\n";
    let main = "Sub S()\nDim n As Long\nn = green\nn = Colour.green\nn = Other.green\n\
                n = Other.Colour.green\nn = Project1.Other.green\nEnd Sub\n";
    let each = [0xf5, 5, 0, 0, 0, 0x71, 0x78, 0xff];
    assert_eq!(first_code(main, other), [each.repeat(5), vec![0x14]].concat());
}

#[test]
fn members_of_this_modules_enumeration_can_be_qualified() {
    let main = "Enum Colour\nred\ngreen = 5\nEnd Enum\nEnum Light\ngreen = 7\nEnd Enum\n\
                Sub S()\nDim n As Long\nn = Colour.green\nn = Light.green\nEnd Sub\n";
    assert_eq!(
        first_code(main, ""),
        [0xf5, 5, 0, 0, 0, 0x71, 0x78, 0xff, 0xf5, 7, 0, 0, 0, 0x71, 0x78, 0xff, 0x14]
    );
}

#[test]
fn an_unqualified_name_two_modules_declare_is_ambiguous() {
    let main = "Sub S()\nDim n As Long\nn = green\nEnd Sub\n";
    let first = "Public Enum Colour\ngreen = 5\nEnd Enum\n";
    let second = "Public Enum Light\nGreen = 7\nEnd Enum\n";
    let sources = [("Main", true, main), ("First", true, first), ("Second", true, second)];
    assert_eq!(lower_in(&sources, 0).err(), Some(LowerErrorKind::AmbiguousName));
    // A qualified name, and this module's own member, are not.
    let qualified = "Sub S()\nDim n As Long\nn = Second.green\nn = Colour.green\nEnd Sub\n";
    let sources = [("Main", true, qualified), ("First", true, first), ("Second", true, second)];
    assert_eq!(
        lower_in(&sources, 0).expect("lowers").procs[0].code.to_vec(),
        [0xf5, 7, 0, 0, 0, 0x71, 0x78, 0xff, 0xf5, 5, 0, 0, 0, 0x71, 0x78, 0xff, 0x14]
    );
    let own = "Enum Own\ngreen = 1\nEnd Enum\nSub S()\nDim n As Long\nn = green\nEnd Sub\n";
    let sources = [("Main", true, own), ("First", true, first), ("Second", true, second)];
    assert_eq!(
        lower_in(&sources, 0).expect("lowers").procs[0].code.to_vec(),
        [0xf5, 1, 0, 0, 0, 0x71, 0x78, 0xff, 0x14]
    );
}

/// A public record variable with a field of each type, after another variable.
const SHARED_RECORD: &str = concat!(
    "Public Type Rec\na As Integer\nb As Long\nd As String\ne As Byte\nc As Double\n",
    "v As Variant\nk As Currency\nq As Boolean\nx As Single\ny As Date\nEnd Type\n",
    "Public pad As Long\nPublic m As Rec\n",
);

/// The code of `body`, which reaches `m` of the other module: the record's
/// address is taken by naming the variable, and the field is found from it.
#[track_caller]
fn shared_field(body: &str, code: &str, entries: &[Constant], uses: &[(u32, u16)]) {
    let main = format!(
        "Sub S()\nDim n As Long, i As Integer, y As Double, s As String, v As Variant\n{body}\n\
         End Sub\nSub H(x As Long)\nEnd Sub\nSub HS(x As String)\nEnd Sub\n\
         Sub HV(x As Variant)\nEnd Sub\nSub HB(x As Byte)\nEnd Sub\n"
    );
    let module = lower(&main, SHARED_RECORD).expect("lowers");
    assert_eq!(module.constants, entries, "{body}");
    assert_eq!(module.procs[0], proc(&common::bytes(code), uses), "{body}");
}

#[test]
fn a_field_of_another_modules_record_variable_is_read() {
    let m = [variable(1)];
    for (body, code) in [
        ("n = m.b", "22 00 00 8a 04 00 71 78 ff 14"),
        ("n = Other.m.b", "22 00 00 8a 04 00 71 78 ff 14"),
        ("s = m.d", "22 00 00 8a 08 00 43 68 ff 14"),
        ("i = m.e", "22 00 00 fd 70 0c 00 fc 14 70 76 ff 14"),
        ("y = m.c", "22 00 00 8d 10 00 74 6c ff 14"),
        ("y = m.v", "22 00 00 06 18 00 42 74 6c ff 14"),
        ("i = Len(m.d)", "22 00 00 8a 08 00 4a e4 70 76 ff 14"),
    ] {
        shared_field(body, code, &m, &[(1, 0)]);
    }
    shared_field(
        "n = m.b + m.a",
        "22 00 00 8a 04 00 22 00 00 89 00 00 e7 aa 71 78 ff 14",
        &m,
        &[(1, 0), (7, 0)],
    );
    shared_field(
        "If m.a > 1 Then i = 1",
        "22 00 00 89 00 00 f4 01 da 1c 11 00 f4 01 70 76 ff 14",
        &m,
        &[(1, 0)],
    );
}

/// The value is pushed first, then the record is named.
#[test]
fn a_field_of_another_modules_record_variable_is_stored() {
    let m = [variable(1)];
    for (body, code, at) in [
        ("m.b = n", "6c 78 ff 22 00 00 8f 04 00 14", 4),
        ("Other.m.b = n", "6c 78 ff 22 00 00 8f 04 00 14", 4),
        ("m.a = i", "6b 76 ff 22 00 00 8e 00 00 14", 4),
        ("m.d = s", "6c 68 ff 22 00 00 fd 91 08 00 14", 4),
        ("m.e = 2", "f4 02 fc 0d 22 00 00 fd 80 0c 00 14", 5),
        ("m.c = y", "6f 6c ff 22 00 00 92 10 00 14", 4),
    ] {
        shared_field(body, code, &m, &[(at, 0)]);
    }
    shared_field(
        "m.d = s & s",
        "6c 68 ff 6c 68 ff 2a 23 54 ff 22 00 00 fd 91 08 00 2f 54 ff 14",
        &m,
        &[(11, 0)],
    );
    shared_field("m.v = n", "6c 78 ff fd 69 48 ff 22 00 00 fd 86 18 00 14", &m, &[(8, 0)]);
    shared_field("m.v = v", "04 58 ff 22 00 00 fd 90 18 00 14", &m, &[(4, 0)]);
    shared_field(
        "m.v = \"a\"",
        "3a 48 ff 00 00 22 01 00 fd 90 18 00 14",
        &[Constant::Str("a".into()), variable(1)],
        &[(3, 0), (6, 1)],
    );
}

#[test]
fn a_field_of_another_modules_record_variable_is_loaded_and_stored_by_its_type() {
    let m = [variable(1)];
    for (body, code) in [
        ("m.k = m.k", "22 00 00 8b 28 00 22 00 00 90 28 00 14"),
        ("m.q = m.q", "22 00 00 89 30 00 22 00 00 8e 30 00 14"),
        ("m.x = m.x", "22 00 00 8c 34 00 22 00 00 91 34 00 14"),
        ("m.y = m.y", "22 00 00 8d 38 00 22 00 00 92 38 00 14"),
        ("m.a = m.a", "22 00 00 89 00 00 22 00 00 8e 00 00 14"),
    ] {
        shared_field(body, code, &m, &[(1, 0), (7, 0)]);
    }
}

#[test]
fn a_field_of_another_modules_record_variable_is_passed_by_its_address() {
    for (body, offset, callee) in [
        ("H m.b", "04", 1),
        ("H Other.m.b", "04", 1),
        ("HS m.d", "08", 2),
        ("HV m.v", "18", 3),
        ("HB m.e", "0c", 4),
    ] {
        shared_field(
            body,
            &format!("22 00 00 06 {offset} 00 0a 01 00 04 00 14"),
            &[variable(1), Constant::Procedure(callee)],
            &[(1, 0), (7, 1)],
        );
    }
}

/// The record's name is one of the declaring module's, so a module that does
/// not mention the type can still pass the variable on.
#[test]
fn another_modules_record_variable_is_passed_whole_by_its_address() {
    let main = "Sub S()\nOther.Take m\nEnd Sub\n";
    let other = format!("{SHARED_RECORD}Public Sub Take(r As Rec)\nEnd Sub\n");
    let module = lower(main, &other).expect("lowers");
    assert_eq!(module.constants, [variable(1), Constant::ModuleProcedure { module: 1, proc_idx: 0 }]);
    assert_eq!(module.procs, [proc(&common::bytes("05 00 00 0a 01 00 04 00 14"), &[(1, 0), (4, 1)])]);
}

/// A `Variant` field is copied, added and passed by value as a variable is,
/// its address taken from the record's.
#[test]
fn a_variant_field_of_another_modules_record_variable_is_used_as_a_variable_is() {
    let m = [variable(1)];
    shared_field("v = m.v", "22 00 00 06 18 00 fd 00 58 ff 14", &m, &[(1, 0)]);
}

/// A record named through its own module is not bound yet; it is refused
/// rather than read as something else.
#[test]
fn a_field_of_a_record_named_through_its_own_module_is_refused() {
    let declared = format!("{RECORD}Dim m As Rec\nSub S()\nDim n As Long\n");
    for body in ["n = Main.m.Total", "Main.m.Total = n"] {
        let source = format!("{declared}{body}\nEnd Sub\n");
        assert_eq!(lower(&source, "").err(), Some(LowerErrorKind::Unresolved), "{body}");
    }
}

#[test]
fn a_class_calls_and_reads_a_standard_module_as_any_module_does() {
    let main = Source::parse("Thing", false, "Private n As Long\nSub S()\nG v + n\nEnd Sub\n");
    let other = Source::parse(
        "Other",
        true,
        "Public v As Long\nPublic Sub G(ByVal p As Long)\nEnd Sub\n",
    );
    let modules = [main, other];
    let bound: Vec<BoundModule> = modules
        .iter()
        .enumerate()
        .map(|(i, m)| {
            bind_in_project(&m.ctx, &m.arena, &m.top, &m.spans, &m.visibility, i, &Scope(&modules))
        })
        .collect();
    let project: Vec<Option<&BoundModule>> = bound.iter().map(Some).collect();
    let layout = |_: &[DataItem]| Ok(vec![(0, 0x34)]);
    let class = ClassPlaces { instance_layout: &layout, method_slots: &[Some(0x1c)] };
    let module = lower_class_module_in_project(&project, 0, &modules[0].arena, class).unwrap();
    assert_eq!(module.constants, [variable(0), called(0)]);
    assert_eq!(
        module.procs,
        [proc(
            &common::bytes("76 00 00 94 08 00 34 00 aa 0a 01 00 04 00 13"),
            &[(1, 0), (10, 1)]
        )]
    );
}

#[test]
fn a_property_of_the_module_is_assigned_by_calling_its_let() {
    let main = "Sub S()\nP = 5\nEnd Sub\nProperty Let P(ByVal v As Long)\nEnd Property\n";
    let module = lower(main, "Sub T()\nEnd Sub\n").expect("lowers");
    assert_eq!(
        module.procs[0],
        proc(&common::bytes("f5 05 00 00 00 0a 00 00 04 00 14"), &[(6, 0)])
    );
    assert_eq!(module.constants, [Constant::Procedure(1)]);
}

#[test]
fn a_property_of_another_module_is_not_assigned() {
    let main = "Sub S()\nOther.P = 5\nEnd Sub\n";
    let other = "Public Property Let P(ByVal v As Long)\nEnd Property\n";
    assert_eq!(lower(main, other).map(|module| module.procs.len()), Err(LowerErrorKind::UnsupportedNode));
}

/// The procedures of a call of `Ping`, a `Sub` of the other module with the
/// parameter list `parameters`, written as `call`.
fn ping(parameters: &str, call: &str) -> Result<Vec<ProcCode>, LowerErrorKind> {
    let main = format!("Sub S()\n{call}\nEnd Sub\n");
    let other = format!("Public Enum E\neOne = 3\nEnd Enum\nPublic Sub Ping({parameters})\nEnd Sub\n");
    lower(&main, &other).map(|module| module.procs)
}

#[test]
fn an_omitted_argument_of_another_module_is_zero_or_empty_of_its_type() {
    for (parameter, expected) in [
        ("ByVal a As Long", "f5 00 00 00 00 0a 00 00 04 00 14"),
        ("ByVal a As Integer", "f4 00 0a 00 00 04 00 14"),
        ("ByVal a As String", "f5 00 00 00 00 0a 00 00 04 00 14"),
        ("ByVal a As Variant", "27 6c ff 25 0a 00 00 10 00 14"),
    ] {
        let procs = ping(&format!("Optional {parameter}"), "Ping");
        assert_eq!(procs, Ok(vec![proc(&common::bytes(expected), &[(common::bytes(expected).len() as u32 - 5, 0)])]), "{parameter}");
    }
}

#[test]
fn an_omitted_argument_of_another_module_takes_the_declared_default() {
    let cases = [
        ("a As Integer = 5", "5"),
        ("ByVal a As Long = -5", "-5"),
        ("a As Long = 1 + 4", "5"),
        ("ByVal a As Double = 1.5", "1.5"),
        ("a As Double = 1.5", "1.5"),
        ("ByVal a As Boolean = 1", "True"),
        ("ByVal a As String = \"x\"", "\"x\""),
        ("a As String = \"x\"", "\"x\""),
        ("ByVal a As E = eOne", "3&"),
    ];
    for (parameter, argument) in cases {
        let parameters = format!("Optional {parameter}");
        let omitted = ping(&parameters, "Ping");
        assert!(omitted.is_ok(), "{parameter}: {omitted:?}");
        // An `Enum` parameter takes the written number as the `Long` it is.
        let written = match parameter.contains(" E =") {
            true => ping("Optional ByVal a As Long", &format!("Ping {argument}")),
            false => ping(&parameters, &format!("Ping {argument}")),
        };
        assert_eq!(omitted, written, "{parameter}");
    }
    // A default of another type is a constant of the parameter's type.
    for (parameter, expected, operand) in [
        ("ByVal a As Byte = 5", "f4 05 0a 00 00 04 00 14", 3),
        ("ByVal a As Integer = 7&", "f4 07 0a 00 00 04 00 14", 3),
    ] {
        assert_eq!(
            ping(&format!("Optional {parameter}"), "Ping"),
            Ok(vec![proc(&common::bytes(expected), &[(operand, 0)])]),
            "{parameter}"
        );
    }
    assert_eq!(
        ping("Optional ByVal a As Long = 5, Optional ByVal b As Long = 6", "Ping , 7"),
        Ok(vec![proc(&common::bytes("f5 07 00 00 00 f5 05 00 00 00 0a 00 00 08 00 14"), &[(11, 0)])])
    );
}

#[test]
fn a_default_of_another_module_that_cannot_be_passed_is_refused() {
    for (parameter, error) in [
        // The expression of a `Variant`'s default cannot be read here.
        ("a As Variant = 5", LowerErrorKind::UnsupportedType),
        // Not worked out where it is declared.
        ("a As Long = Unknown", LowerErrorKind::UnsupportedNode),
        ("a As Object = Nothing", LowerErrorKind::UnsupportedType),
    ] {
        assert_eq!(ping(&format!("Optional {parameter}"), "Ping"), Err(error), "{parameter}");
    }
}

/// A fixed-size array of another module is stored into through its address,
/// named by one operand, however the name is written.
#[test]
fn an_element_of_another_modules_fixed_array_is_stored() {
    for statement in ["values(1) = 2", "Other.values(1) = 2"] {
        let module = lower(
            &format!("Sub S()\n{statement}\nEnd Sub\n"),
            "Public values(3) As Long\n",
        )
        .expect(statement);
        assert_eq!(module.constants, [variable(0)], "{statement}");
        // The value, the index, the array's address and the store.
        let code = [0xf5, 2, 0, 0, 0, 0xf5, 1, 0, 0, 0, 0x05, 0, 0, 0xa3, 0x14];
        assert_eq!(module.procs, [proc(&code, &[(11, 0)])], "{statement}");
    }
}

/// A dynamic array of another module is named by what its variable holds, which
/// is loaded.
#[test]
fn an_element_of_another_modules_dynamic_array_loads_the_array_first() {
    for (statement, code) in [
        ("values(1) = 2", [0xf5, 2, 0, 0, 0, 0xf5, 1, 0, 0, 0, 0x76, 0, 0, 0xa3, 0x14]),
        ("Other.values(1) = 2", [0xf5, 2, 0, 0, 0, 0xf5, 1, 0, 0, 0, 0x76, 0, 0, 0xa3, 0x14]),
    ] {
        let module = lower(&format!("Sub S()\n{statement}\nEnd Sub\n"), "Public values() As Long\n")
            .expect(statement);
        assert_eq!(module.constants, [variable(0)], "{statement}");
        assert_eq!(module.procs, [proc(&code, &[(11, 0)])], "{statement}");
    }
}

#[test]
fn an_element_of_another_modules_dynamic_array_is_read_from_the_loaded_array() {
    let module = lower("Sub S()\nDim n As Long\nn = values(1)\nEnd Sub\n", "Public values() As Long\n")
        .expect("load");
    assert_eq!(module.constants, [variable(0)]);
    let code = common::bytes("f5 01 00 00 00 76 00 00 9e 71 78 ff 14");
    assert_eq!(module.procs, [proc(&code, &[(6, 0)])]);
}

/// The array is locked while the callee holds the element's address.
#[test]
fn an_element_of_another_modules_dynamic_array_is_locked_when_passed_by_reference() {
    let module = lower(
        "Sub R(x As Long)\nEnd Sub\nSub S()\nR values(1)\nEnd Sub\n",
        "Public values() As Long\n",
    )
    .expect("ByRef");
    let code = common::bytes("f5 01 00 00 00 76 00 00 2e 78 ff 40 0a 01 00 04 00 2d 78 ff 14");
    assert_eq!(module.procs[1], proc(&code, &[(6, 0), (13, 1)]));
}

#[test]
fn another_modules_dynamic_array_is_walked_from_the_loaded_array() {
    let module = lower("Sub S()\nDim v\nFor Each v In values\nNext\nEnd Sub\n", "Public values() As Long\n")
        .expect("For Each");
    assert_eq!(module.constants, [variable(0)]);
    let code = common::bytes(
        "76 00 00 04 6c ff fe 76 64 ff 03 00 19 00 04 6c ff fe 77 64 ff 03 00 0e 00 14",
    );
    assert_eq!(module.procs, [proc(&code, &[(1, 0)])]);
}

#[test]
fn another_modules_dynamic_array_is_erased_through_its_address() {
    let module = lower("Sub S()\nErase values\nEnd Sub\n", "Public values() As Long\n").expect("Erase");
    assert_eq!(module.constants, [variable(0)]);
    assert_eq!(module.procs, [proc(&common::bytes("05 00 00 5a 14"), &[(1, 0)])]);
}

#[test]
fn another_modules_array_is_bounded_from_the_loaded_array_or_its_address() {
    for (declaration, code) in [
        ("Public values() As Long\n", "76 00 00 f4 01 fc cb 71 78 ff 14"),
        ("Public values(3) As Long\n", "05 00 00 f4 01 fc cb 71 78 ff 14"),
        ("Public values As Variant\n", "05 00 00 fc 35 49 f4 01 fc cb 71 78 ff 14"),
    ] {
        let module = lower("Sub S()\nDim n As Long\nn = UBound(values)\nEnd Sub\n", declaration)
            .expect(declaration);
        assert_eq!(module.constants, [variable(0)], "{declaration}");
        assert_eq!(module.procs, [proc(&common::bytes(code), &[(1, 0)])], "{declaration}");
    }
}
