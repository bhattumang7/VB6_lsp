//! Constants declared outside the module: in another module or in a library.

use std::collections::BTreeMap;

use vb6_sema::sema::{
    bind, bind_in_project, Access, BoundModule, ConstantValue, KnownConstant, MemberHit,
    MemberLookup, NameResolution, ParamDefault, ProjectScope, Qualifier, SemType, TypeName, VbaType,
};
use vb6_sema::sema::symbol::ExternalDecl;
use vb6_syntax::frontend::ast::{AstLit, ExprArena, ExprNode, NodeId};
use vb6_syntax::frontend::parser::{ModuleKind, Parser};
use vb6_syntax::frontend::scanner::ScannerContext;

const DEFS: &str = "Public Const Seven As Integer = 7
Public Const Big = 100000
Public Const Name = \"n\"
Public Const Half = 0.5
Public Const Yes As Boolean = True
Public Const Loose As Variant = 5
Public Const Open_ = Unknown
Public notConstant As Long
Public Enum Colour
    Red = 3
    Blue
End Enum
";

/// The project: module 1, `Defs`, declares [`DEFS`]; library 0, `Lib`, has the constants
/// `libText` and `libNone`.
struct Project {
    names: Vec<(String, ExternalDecl)>,
    defs: BoundModule,
}

impl Project {
    fn new() -> Project {
        let (ctx, _, defs) = module(DEFS, None);
        let mut names = Vec::new();
        for (i, var) in defs.module_vars.iter().enumerate() {
            names.push((ctx.sym_name(var.sym_id as usize).to_lowercase(), ExternalDecl::Var(i)));
        }
        for (i, member) in defs.enum_decls[0].members.iter().enumerate() {
            names.push((member.name.to_lowercase(), ExternalDecl::EnumMember { enum_idx: 0, member_idx: i }));
        }
        Project { names, defs }
    }

    fn hit(resolution: NameResolution, sem: SemType) -> Option<MemberHit> {
        Some(MemberHit { resolution, sem, callable: None })
    }

    fn declared(&self, name: &str) -> Option<MemberHit> {
        let (_, decl) = self.names.iter().find(|(own, _)| own == name)?;
        Self::hit(NameResolution::External { module: 1, decl: *decl }, SemType::Value(VbaType::Long))
    }

    fn library(name: &str) -> Option<MemberHit> {
        let member = ["libtext", "libnone"].iter().position(|own| *own == name)?;
        Self::hit(NameResolution::LibraryMember { lib: 0, ty: 0, member }, SemType::Value(VbaType::String))
    }
}

impl ProjectScope for Project {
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
        SemType::LateBound
    }
    fn lookup_module_scope(&self, _: usize, _: &str, _: Access) -> Option<MemberHit> {
        None
    }
    fn lookup_global(&self, _: usize, name: &str) -> Option<MemberHit> {
        match name {
            "defs" => Self::hit(NameResolution::Module(1), SemType::Namespace(Qualifier::Module(1))),
            "lib" => Self::hit(NameResolution::Library(0), SemType::Namespace(Qualifier::Library(0))),
            _ => self.declared(name).or_else(|| Self::library(name)),
        }
    }
    fn lookup_member(&self, _: usize, base: &SemType, name: &str, _: Access) -> MemberLookup {
        let found = match base {
            SemType::Namespace(Qualifier::Module(1)) if name == "colour" => {
                let sem = SemType::Namespace(Qualifier::Enum { module: 1, idx: 0 });
                Self::hit(NameResolution::External { module: 1, decl: ExternalDecl::Enum(0) }, sem)
            }
            SemType::Namespace(Qualifier::Module(1) | Qualifier::Enum { .. }) => self.declared(name),
            SemType::Namespace(Qualifier::Library(0)) => Self::library(name),
            _ => None,
        };
        found.map_or(MemberLookup::NoSuchMember, MemberLookup::Found)
    }
    fn default_member(&self, _: usize, _: &SemType) -> Option<MemberHit> {
        None
    }
    fn constant(&self, declaration: &NameResolution) -> Option<KnownConstant> {
        match declaration {
            NameResolution::External { module: 1, decl } => self.defs.constant(decl),
            NameResolution::LibraryMember { member: 0, .. } => Some(known(VbaType::String, text("t"))),
            NameResolution::LibraryMember { member: 1, .. } => {
                Some(KnownConstant { vba_type: VbaType::String, value: ConstantValue::NoString })
            }
            _ => None,
        }
    }
}

fn text(s: &str) -> AstLit {
    AstLit::Str(s.into())
}

fn known(vba_type: VbaType, literal: AstLit) -> KnownConstant {
    KnownConstant { vba_type, value: ConstantValue::Literal(literal) }
}

fn module(src: &str, project: Option<&Project>) -> (ScannerContext, ExprArena, BoundModule) {
    let mut ctx = ScannerContext::new(1, 1, 0x0409);
    ctx.intern_keywords();
    let mut arena = ExprArena::new();
    let mut parser = Parser::with_module_kind(&mut ctx, src.as_bytes(), ModuleKind::Standard);
    let top = parser.parse_module(&mut arena);
    let spans = std::mem::take(&mut parser.node_spans);
    let vis = std::mem::take(&mut parser.decl_public);
    drop(parser);
    let bound = match project {
        Some(project) => bind_in_project(&ctx, &arena, &top, &spans, &vis, 0, project),
        None => bind(&ctx, &arena, &top, &spans, &vis),
    };
    (ctx, arena, bound)
}

/// The constants the names in `src` stand for, by the last name of each.
fn outside(src: &str) -> BTreeMap<String, KnownConstant> {
    let (ctx, arena, bound) = module(src, Some(&Project::new()));
    bound
        .outside_constants
        .iter()
        .map(|(node, constant)| {
            let sym = match arena.get(NodeId(*node)) {
                ExprNode::NameRef { sym, .. } => *sym,
                ExprNode::MemberAccess { member, .. } => *member,
                _ => panic!("node {node} is no name"),
            };
            (ctx.sym_name(sym as usize).to_lowercase(), constant.clone())
        })
        .collect()
}

#[test]
fn each_name_of_an_outside_constant_has_its_value() {
    let expected: BTreeMap<String, KnownConstant> = [
        ("seven", known(VbaType::Integer, AstLit::Int(7))),
        ("big", known(VbaType::Long, AstLit::Long(100_000))),
        ("name", known(VbaType::String, text("n"))),
        ("half", known(VbaType::Double, AstLit::Double(0.5))),
        ("yes", known(VbaType::Boolean, AstLit::Bool(true))),
        ("red", known(VbaType::Long, AstLit::Long(3))),
        ("blue", known(VbaType::Long, AstLit::Long(4))),
        ("libtext", known(VbaType::String, text("t"))),
        ("libnone", KnownConstant { vba_type: VbaType::String, value: ConstantValue::NoString }),
    ]
    .map(|(name, constant)| (name.to_string(), constant))
    .into();
    let bare = "Sub S()\nx = Seven\nx = Big\nx = Name\nx = Half\nx = Yes\nx = Red\nx = Blue\nx = libText\nx = libNone\n\
                x = Loose\nx = Open_\nx = notConstant\nEnd Sub\n";
    assert_eq!(outside(bare), expected);
    let qualified = "Sub S()\nx = Defs.Seven\nx = Defs.Big\nx = Defs.Name\nx = Defs.Half\nx = Defs.Yes\n\
                     x = Defs.Colour.Red\nx = Defs.Blue\nx = Lib.libText\nx = Lib.libNone\n\
                     x = Defs.Loose\nx = Defs.Open_\nx = Defs.notConstant\nEnd Sub\n";
    assert_eq!(outside(qualified), expected);
}

#[test]
fn a_name_of_the_module_itself_is_not_an_outside_constant() {
    let src = "Const Seven = 1\nSub S(Big)\nDim Half\nx = Seven\nx = Big\nx = Half\nEnd Sub\n";
    assert_eq!(outside(src), BTreeMap::new());
}

/// The type and value of the first constant of `src`.
fn first(src: &str) -> (VbaType, Option<i64>, Option<AstLit>) {
    let (_, _, bound) = module(src, Some(&Project::new()));
    let var = &bound.module_vars[0];
    (var.vba_type.clone(), var.const_value, var.const_lit.clone())
}

#[test]
fn a_constant_is_made_from_outside_constants() {
    assert_eq!(first("Const c = Seven + 1\n"), (VbaType::Integer, Some(8), None));
    assert_eq!(first("Const c = Seven + Big\n"), (VbaType::Long, Some(100_007), None));
    assert_eq!(first("Const c = Defs.Blue * 2\n"), (VbaType::Long, Some(8), None));
    assert_eq!(first("Const c = Defs.Colour.Red\n"), (VbaType::Long, Some(3), None));
    assert_eq!(first("Const c = Name & Lib.libText\n"), (VbaType::String, None, Some(text("nt"))));
    // Not worked out: no string at all, and a value whose type is not kept.
    for src in ["Const c = libNone\n", "Const c = \"a\" & libNone\n", "Const c = Loose\n", "Const c = Open_\n"] {
        assert_eq!(first(src), (VbaType::Variant, None, None), "{src}");
    }
}

#[test]
fn a_name_the_module_declares_later_is_its_own() {
    assert_eq!(first("Const c = Seven\nConst Seven = 1\n"), (VbaType::Variant, None, None));
    assert_eq!(first("Const c = Red\nEnum E\nRed = 9\nEnd Enum\n"), (VbaType::Variant, None, None));
}

#[test]
fn a_default_uses_outside_constants() {
    let src = "Sub S(Optional a As Double = Seven, Optional b = Defs.Red, Optional c As String = libText, Optional d As String = libNone)\nEnd Sub\n";
    let (_, _, bound) = module(src, Some(&Project::new()));
    let defaults: Vec<_> = bound.procs[0].params.iter().map(|p| p.default.clone()).collect();
    let value = |vba_type, value| Some(ParamDefault::Value { vba_type, value });
    assert_eq!(
        defaults,
        [
            value(VbaType::Double, AstLit::Double(7.0)),
            value(VbaType::Long, AstLit::Long(3)),
            value(VbaType::String, text("t")),
            Some(ParamDefault::Unevaluated),
        ]
    );
}

#[test]
fn a_bound_or_length_uses_outside_constants() {
    let src = "Dim a(Seven, 1 To Defs.Blue) As String * Seven\nSub S()\nDim b(Red) As Long\nEnd Sub\n";
    let (_, _, bound) = module(src, Some(&Project::new()));
    let shape = |var: &vb6_sema::sema::BoundVar| {
        let bounds: Vec<_> = var.array_bounds.iter().flatten().map(|b| (b.lower, b.upper)).collect();
        (var.fixed_string_len, bounds, var.unevaluated)
    };
    assert_eq!(shape(&bound.module_vars[0]), (Some(7), vec![(0, 7), (1, 4)], false));
    assert_eq!(shape(&bound.procs[0].locals[0]), (None, vec![(0, 3)], false));
}

#[test]
fn a_qualified_library_constant_has_its_type() {
    let (_, arena, bound) = module("Sub S()\nx = Lib.libText\nx = Lib.libNone\nEnd Sub\n", Some(&Project::new()));
    let types: Vec<_> = bound
        .outside_constants
        .keys()
        .filter(|node| matches!(arena.get(NodeId(**node)), ExprNode::MemberAccess { .. }))
        .map(|node| bound.types.get(node).cloned())
        .collect();
    assert_eq!(types, [Some(VbaType::String), Some(VbaType::String)]);
}
