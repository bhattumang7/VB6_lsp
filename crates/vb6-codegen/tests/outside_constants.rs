//! Constants and `Enum` members that another module or a referenced library
//! declares, used inside procedures.

mod common;

use common::bytes;
use vb6_codegen::{lower_module_in_project, Constant, LowerErrorKind, ModuleCode};
use vb6_sema::frontend::ast::{AstLit, ExprArena, NodeId, NodeSpans};
use vb6_sema::frontend::parser::Parser;
use vb6_sema::frontend::scanner::ScannerContext;
use vb6_sema::sema::{
    bind, bind_in_project, Access, BoundModule, ConstantValue, ExternalDecl, KnownConstant,
    MemberHit, MemberLookup, NameResolution, ProjectScope, Qualifier, SemType, TypeName, VbaType,
};

struct Source {
    ctx: ScannerContext,
    arena: ExprArena,
    top: Vec<NodeId>,
    spans: NodeSpans,
    visibility: std::collections::HashMap<u32, bool>,
    bound: BoundModule,
}

impl Source {
    fn parse(text: &str) -> Self {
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
        Source { ctx, arena, top, spans, visibility, bound }
    }
}

/// The names of the library `VBA`, with their types and values.
fn library() -> Vec<(&'static str, VbaType, ConstantValue)> {
    let literal = |name, ty, value| (name, ty, ConstantValue::Literal(value));
    vec![
        literal("vbText", VbaType::String, AstLit::Str("ab".into())),
        literal("vbByte", VbaType::Byte, AstLit::Int(7)),
        literal("vbWhole", VbaType::Integer, AstLit::Int(5)),
        literal("vbLong", VbaType::Long, AstLit::Long(70000)),
        literal("vbYes", VbaType::Boolean, AstLit::Bool(true)),
        literal("vbHalf", VbaType::Double, AstLit::Double(0.5)),
        literal("vbMoney", VbaType::Currency, AstLit::Currency(12_500)),
        ("vbNullString", VbaType::String, ConstantValue::NoString),
    ]
}

/// What the module `Other` declares.
const OTHER: &str = "Public Const otherLong As Long = 9\nPublic Enum E\nred\ngreen = 3\nEnd Enum\n";

/// The same names declared by the lowered module itself.
const OWN: &str = "Const vbText As String = \"ab\"\nConst vbByte As Byte = 7\n\
                   Const vbWhole As Integer = 5\nConst vbLong As Long = 70000\n\
                   Const vbYes As Boolean = True\nConst vbHalf As Double = 0.5\n\
                   Const vbMoney As Currency = 1.25\nConst otherLong As Long = 9\n\
                   Const green As Long = 3\n";

struct Scope(Source);

impl Scope {
    fn library_hit(&self, name: &str) -> Option<MemberHit> {
        let found = library();
        let member = found.iter().position(|c| c.0.eq_ignore_ascii_case(name))?;
        Some(MemberHit {
            resolution: NameResolution::LibraryMember { lib: 0, ty: 0, member },
            sem: SemType::Value(found[member].1.clone()),
            callable: None,
        })
    }
}

impl ProjectScope for Scope {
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
    fn lookup_global(&self, _: usize, name: &str) -> Option<MemberHit> {
        if name.eq_ignore_ascii_case("VBA") {
            return Some(MemberHit {
                resolution: NameResolution::Library(0),
                sem: SemType::Namespace(Qualifier::Library(0)),
                callable: None,
            });
        }
        let other = &self.0;
        let named = |sym: u32| other.ctx.sym_name(sym as usize).eq_ignore_ascii_case(name);
        let external = |decl, ty| {
            Some(MemberHit {
                resolution: NameResolution::External { module: 1, decl },
                sem: SemType::Value(ty),
                callable: None,
            })
        };
        if let Some(index) = other.bound.module_vars.iter().position(|v| named(v.sym_id)) {
            return external(ExternalDecl::Var(index), other.bound.module_vars[index].vba_type.clone());
        }
        for (enum_idx, decl) in other.bound.enum_decls.iter().enumerate() {
            if let Some(member_idx) = decl.members.iter().position(|m| named(m.sym_id)) {
                return external(ExternalDecl::EnumMember { enum_idx, member_idx }, VbaType::Long);
            }
        }
        self.library_hit(name)
    }
    fn lookup_member(&self, _: usize, base: &SemType, name: &str, _: Access) -> MemberLookup {
        match base {
            SemType::Namespace(Qualifier::Library(_)) => {
                self.library_hit(name).map_or(MemberLookup::NoSuchMember, MemberLookup::Found)
            }
            _ => MemberLookup::NoSuchMember,
        }
    }
    fn default_member(&self, _: usize, _: &SemType) -> Option<MemberHit> {
        None
    }
    fn constant(&self, declaration: &NameResolution) -> Option<KnownConstant> {
        match *declaration {
            NameResolution::External { decl, .. } => self.0.bound.constant(&decl),
            NameResolution::LibraryMember { member, .. } => {
                let (_, vba_type, value) = library().swap_remove(member);
                Some(KnownConstant { vba_type, value })
            }
            _ => None,
        }
    }
}

fn lower(text: &str) -> Result<ModuleCode, LowerErrorKind> {
    let main = Source::parse(text);
    let scope = Scope(Source::parse(OTHER));
    let bound = bind_in_project(
        &main.ctx, &main.arena, &main.top, &main.spans, &main.visibility, 0, &scope,
    );
    lower_module_in_project(&[Some(&bound), Some(&scope.0.bound)], 0, &main.arena, 0x0008)
        .map_err(|error| error.kind)
}

/// The code of the last procedure.
#[track_caller]
fn code(module: &ModuleCode) -> Vec<u8> {
    module.procs.last().expect("a procedure").code.to_vec()
}

/// `body` compiles to the same code and constants with the names declared
/// elsewhere as with the module's own constants of their types and values.
#[track_caller]
fn same_as_own(body: &str) -> ModuleCode {
    let outside = lower(body).expect("outside constants lower");
    let own = lower(&format!("{OWN}{body}")).expect("own constants lower");
    assert_eq!(outside.procs, own.procs, "{body}");
    assert_eq!(outside.constants, own.constants, "{body}");
    outside
}

#[test]
fn values_of_every_type_in_assignments() {
    let module = same_as_own(
        "Sub S()\nDim s As String, y As Byte, i As Integer, n As Long, b As Boolean\n\
         Dim d As Double, c As Currency\ns = vbText\ny = vbByte\ni = vbWhole\nn = vbLong\n\
         b = vbYes\nd = vbHalf\nc = vbMoney\nn = otherLong\nn = green\nEnd Sub\n",
    );
    assert_eq!(module.constants, [Constant::Str("ab".into())]);
}

#[test]
fn a_string_constant_is_a_pooled_string_and_a_number_is_a_literal() {
    let module = lower("Sub S()\nDim s As String, n As Long\ns = vbText\nn = vbLong\nEnd Sub\n")
        .expect("lowers");
    let literal = lower("Sub S()\nDim s As String, n As Long\ns = \"ab\"\nn = 70000\nEnd Sub\n")
        .expect("lowers");
    assert_eq!(module.procs, literal.procs);
    assert_eq!(module.constants, literal.constants);
}

#[test]
fn a_constant_qualified_by_its_library_is_the_constant() {
    for (declaration, name) in [
        ("Dim x As String", "vbText"),
        ("Dim x As Long", "vbWhole"),
        ("Dim x As String", "vbNullString"),
    ] {
        let module = |value: &str| {
            lower(&format!("Sub S()\n{declaration}\nx = {value}\nEnd Sub\n")).expect("lowers")
        };
        let (qualified, plain) = (module(&format!("VBA.{name}")), module(name));
        assert_eq!(qualified.procs, plain.procs, "{name}");
        assert_eq!(qualified.constants, plain.constants, "{name}");
    }
}

#[test]
fn values_in_expressions_cases_and_loop_bounds() {
    same_as_own(
        "Sub S()\nDim n As Long, s As String, b As Boolean\nn = green + otherLong\nn = -vbWhole\n\
         s = s & vbText\nb = (s = vbText)\nIf n > vbLong Then n = green\n\
         Select Case n\nCase green\nCase vbWhole To otherLong\nCase Is > vbLong\nEnd Select\n\
         Select Case s\nCase vbText\nEnd Select\n\
         For n = green To otherLong Step vbWhole\nNext\nEnd Sub\n",
    );
}

#[test]
fn values_as_arguments_by_value_and_by_reference() {
    same_as_own(
        "Sub S()\nF vbLong, vbText, vbWhole, vbText\nF (green), (vbText), vbByte, vbText\n\
         End Sub\nSub F(a As Long, b As String, ByVal c As Long, ByVal d As String)\nEnd Sub\n",
    );
}

#[test]
fn values_as_variants_and_converted() {
    same_as_own(
        "Sub S()\nDim v As Variant, d As Double, s As String\nv = vbText\nv = vbLong\n\
         d = vbWhole\ns = green\nG vbText\nEnd Sub\nSub G(ByVal v As Variant)\nEnd Sub\n",
    );
}

#[test]
fn defaults_naming_an_outside_constant() {
    same_as_own(
        "Sub S()\nF\nEnd Sub\nSub F(Optional ByVal a As Long = otherLong)\nEnd Sub\n",
    );
}

#[test]
fn no_string_is_assigned_as_a_zero_in_place_of_a_pooled_string() {
    let module = lower("Sub S()\nDim s As String\ns = vbNullString\nEnd Sub\n").expect("lowers");
    assert_eq!(code(&module), bytes("f5 00 00 00 00 43 78 ff 14"));
    assert_eq!(module.constants, []);
}

#[test]
fn no_string_goes_to_a_declared_procedure_as_it_is() {
    const DECLARE: &str = "Declare Sub P Lib \"k\" (ByVal s As String)\n";
    for call in ["P vbNullString", "Call P(vbNullString)", "P (vbNullString)"] {
        let module = lower(&format!("{DECLARE}Sub S()\n{call}\nEnd Sub\n")).expect(call);
        assert_eq!(code(&module), bytes("f5 00 00 00 00 0a 00 00 04 00 3c 14"), "{call}");
        assert_eq!(module.constants, [Constant::Declare { module: None, proc_idx: 0 }], "{call}");
    }
}

#[test]
fn no_string_given_to_as_any_with_by_val() {
    let module = lower(
        "Declare Sub P Lib \"k\" (s As Any)\nSub S()\nP ByVal vbNullString\nEnd Sub\n",
    )
    .expect("lowers");
    assert_eq!(code(&module), bytes("f5 00 00 00 00 0a 00 00 04 00 3c 14"));
    assert_eq!(module.constants, [Constant::Declare { module: None, proc_idx: 0 }]);
}

#[test]
fn no_string_takes_the_place_of_a_pooled_string_in_the_other_string_uses() {
    for (body, expected) in [
        // By value and by reference to a procedure of the module.
        (
            "Sub S()\nF vbNullString\nEnd Sub\nSub F(ByVal s As String)\nEnd Sub\n",
            "f5 00 00 00 00 0a 00 00 04 00 14",
        ),
        (
            "Sub S()\nF vbNullString\nEnd Sub\nSub F(s As String)\nEnd Sub\n",
            "f5 00 00 00 00 43 78 ff 04 78 ff 0a 00 00 04 00 2f 78 ff 14",
        ),
        // Compared and joined.
        (
            "Sub S()\nDim s As String, b As Boolean\nb = (s = vbNullString)\nEnd Sub\n",
            "6c 78 ff f5 00 00 00 00 fb 30 70 76 ff 14",
        ),
        (
            "Sub S()\nDim s As String\ns = s & vbNullString\nEnd Sub\n",
            "6c 78 ff f5 00 00 00 00 2a 31 78 ff 14",
        ),
    ] {
        let module = lower(body).expect(body);
        assert_eq!(module.procs[0].code.to_vec(), bytes(expected), "{body}");
        let pooled = module.constants.iter().any(|c| matches!(c, Constant::Str(_)));
        assert!(!pooled, "{body}");
    }
}

#[test]
fn no_string_is_refused_where_it_is_not_a_string() {
    for body in [
        "Dim v As Variant\nv = vbNullString",
        "Dim n As Long\nn = vbNullString",
        "Dim n As Long\nn = vbNullString + 1",
        "Dim s As String, v As Variant\nv = s & vbNullString\nv = vbNullString",
        "G vbNullString",
        "Dim n As Long\nn = Len(vbNullString)",
    ] {
        let source = format!("Sub S()\n{body}\nEnd Sub\nSub G(ByVal v As Variant)\nEnd Sub\n");
        assert_eq!(lower(&source).err(), Some(LowerErrorKind::UnsupportedNode), "{body}");
    }
}

#[test]
fn a_constant_cannot_be_assigned() {
    assert!(lower("Sub S()\nvbText = \"a\"\nEnd Sub\n").is_err());
}

#[test]
fn no_string_is_refused_for_a_declared_by_ref_string_and_a_variant_default() {
    for source in [
        "Declare Sub P Lib \"k\" (s As String)\nSub S()\nP vbNullString\nEnd Sub\n",
        "Sub S()\nF\nEnd Sub\nSub F(Optional ByVal v As Variant = vbNullString)\nEnd Sub\n",
    ] {
        assert_eq!(lower(source).err(), Some(LowerErrorKind::UnsupportedNode), "{source}");
    }
}
