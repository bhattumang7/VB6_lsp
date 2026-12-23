//! Symbol table entries produced by the binder.

use crate::frontend::ast::{AstLit, ProcKind, Span};
use crate::frontend::diagnostics::Diagnostics;
use crate::sema::project::{ConstantValue, KnownConstant};
use crate::sema::types::VbaType;

/// Flags describing how a parameter is passed.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub struct ParamFlags {
    /// Parameter is declared with `ByVal` (copy semantics).
    pub by_val: bool,
    /// Parameter is declared with `ByRef` (reference semantics; VBA default).
    pub by_ref: bool,
    /// Parameter is `Optional`.
    pub optional: bool,
    /// Parameter is a dynamic array (`name()`).
    pub is_array: bool,
    /// Parameter is `ParamArray`.
    pub param_array: bool,
}

impl ParamFlags {
    pub fn from_bits(flags: u16) -> Self {
        ParamFlags {
            optional:    flags & 0x01 != 0,
            by_val:      flags & 0x02 != 0,
            by_ref:      flags & 0x04 != 0,
            is_array:    flags & 0x08 != 0,
            param_array: flags & 0x20 != 0,
        }
    }
}

/// The default an `Optional` parameter is declared with.
#[derive(Debug, Clone, PartialEq)]
pub enum ParamDefault {
    /// The value, converted to the parameter's type (`Long` for an `Enum`). A
    /// `Variant` or object parameter keeps the value in its own type.
    Value {
        /// The type of the value.
        vba_type: VbaType,
        /// The value; a `Byte` is written as an `Integer`.
        value: AstLit,
    },
    /// `Nothing`.
    Nothing,
    /// A default is written but could not be worked out here: it uses a name
    /// this module does not declare, or depends on the locale.
    Unevaluated,
}

/// Where the procedure of a `Declare` comes from, as written.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct BoundImport {
    /// The text after `Lib`.
    pub library: Box<str>,
    /// The text after `Alias`; `#` and a number for a procedure imported by
    /// ordinal. Without one the procedure is imported by `name`.
    pub alias: Option<Box<str>>,
    /// The name of the procedure as its `Declare` spells it, whatever the
    /// spelling the name has in the end.
    pub name: Box<str>,
}

/// A bound procedure parameter.
#[derive(Debug, Clone)]
pub struct BoundParam {
    /// Interned name index (scanner sym_id).
    pub sym_id: u32,
    /// Declared type (Variant if no `As` clause).
    pub vba_type: VbaType,
    pub flags: ParamFlags,
    /// The default written for an `Optional` parameter, if one is.
    pub default: Option<ParamDefault>,
    /// Source span of the parameter-name identifier (for LSP go-to-definition).
    pub name_span: Span,
}

/// A bound variable (module-level or local).
#[derive(Debug, Clone)]
pub struct BoundVar {
    /// Interned name index (scanner sym_id).
    pub sym_id: u32,
    /// Declared type (Variant if no `As` clause).
    pub vba_type: VbaType,
    /// True for `Const` declarations.
    pub is_const: bool,
    /// For a `Const` whose initializer folds to an integer, its value (so the
    /// code generator can emit a folded literal at each use site). `None` for
    /// non-const declarations and consts whose value is not an integer constant.
    pub const_value: Option<i64>,
    /// For a `Const` whose initializer is a non-integer literal (String, Double,
    /// Single, Currency, Date, Boolean), the literal itself — so the code generator
    /// can fold it at each use site. Integer-valued consts use `const_value`; this
    /// is `None` for those and for non-const declarations.
    pub const_lit: Option<crate::frontend::ast::AstLit>,
    /// For a fixed-length string (`As String * n`), the declared length `n`. The
    /// type stays [`VbaType::String`] (a 4-byte pointer slot) but the assignment
    /// copy is length-aware, so the code generator needs the length.
    pub fixed_string_len: Option<u16>,
    /// For a fixed-size array, the number of declared dimensions (the SAFEARRAY
    /// descriptor size and the element-access opcode depend on it). `None` for
    /// non-arrays and dynamic (`Dim a()`) arrays.
    pub array_dims: Option<u16>,
    /// The bounds of a fixed-size array, one per dimension, with `Option Base`
    /// applied. `None` for other declarations and when `unevaluated` is set.
    pub array_bounds: Option<Vec<ArrayBound>>,
    /// A string length or array bound of the declaration is not an integer
    /// literal and has not been evaluated.
    pub unevaluated: bool,
    /// Declared `WithEvents`.
    pub with_events: bool,
    /// True for `Static` locals.
    pub is_static: bool,
    /// True if declared with `Public` or `Global`.
    pub is_public: bool,
    /// True for the `As New ClassName` form (auto-instantiate on first null
    /// access) — distinct from a plain `As ClassName` of the same type, which
    /// reads via a different p-code access pattern (no lazy-create).
    pub is_new: bool,
    /// Source span of the variable-name identifier (for LSP go-to-definition).
    pub name_span: Span,
}

/// A known EXTERNAL class module's ordered member list, supplied by the
/// caller (a project/fixture-level compiler that has already bound the
/// class's own module) for cross-module member resolution — `Dim o As New
/// ClassName` / `o.Field`. Sema has no concept of a "class module" or a
/// project beyond this: a class's `Public` fields bind exactly like a
/// Standard module's (`BoundModule::module_vars`); this struct is just that
/// declaration-ordered list, handed back in for a DIFFERENT module's
/// `resolve_member_type` to consult.
///
/// `members` MUST be in strict source-declaration order across every kind
/// (fields, property accessors, procedures) — VB6's class vtable-slot
/// numbering is a single running counter over the whole class's declaration
/// sequence, not per-kind (verified against VB6: a
/// `Property Let` declared before its own `Property Get` gets the earlier
/// slot; a Sub/Function declared between two fields still advances the counter
/// positionally; a non-exposed `Private` member is absent from this list and
/// advances nothing). See `resolve_class_field`'s slot-numbering rule.
#[derive(Debug, Clone, Default)]
pub struct ExternalClass {
    pub members: Vec<ClassMemberSlot>,
}

/// Which accessor an explicit `Property` declaration is.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum AccessorKind {
    Get,
    Let,
    Set,
}

/// One class-member declaration that consumes one or more class vtable
/// dispatch slots, in the order it appears in the class's source. Vtable
/// layout is assigned by walking `ExternalClass::members` in order and
/// summing each entry's slot width (see `resolve_class_field`).
#[derive(Debug, Clone)]
pub enum ClassMemberSlot {
    /// A `Public` field. Synthesizes an implicit `Get`+`Let` (value type,
    /// two slots) or `Get`+`Let`+`Set` (object/Variant type, three slots) —
    /// verified: the middle `Let` slot exists for an object/Variant
    /// field even though a caller only ever calls `Get` or `Set` on it.
    Field {
        name: String,
        vba_type: VbaType,
        /// True for an object/reference-assignable type (Object or a class
        /// type) or Variant — these synthesize a `Set` accessor too.
        is_object: bool,
    },
    /// One explicit `Property Get`/`Let`/`Set` accessor (one slot). Multiple
    /// entries with the same `name` (possibly non-contiguous in the list —
    /// VB6 does not require a property's accessors to be declared together)
    /// together form one logical property.
    PropertyAccessor {
        name: String,
        vba_type: VbaType,
        kind: AccessorKind,
    },
    /// A `Public Sub`/`Function` declaration (one slot), called through the
    /// vtable like a Property accessor but with its own argument-staging
    /// convention (each argument — including ByVal — is staged into its own
    /// addressable temp before the call, right-to-left).
    Method {
        name: String,
        /// Return type (`Variant` for a `Sub`, matching `BoundProc::ret_type`'s
        /// convention for an untyped Function — a `Sub` is never used as a
        /// value so this is only consulted when calling a `Function`).
        /// `None` for a `Sub`.
        ret_type: Option<VbaType>,
        /// Each parameter's declared type and `ByVal`-ness (`true` = ByVal,
        /// `false` = ByRef/default). Optional/ParamArray/array parameters are
        /// out of scope, matching the intra-module call path's own
        /// exact-arg-count restriction.
        params: Vec<(VbaType, bool)>,
    },
}

/// The bounds of one array dimension.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ArrayBound {
    pub lower: i64,
    pub upper: i64,
}

/// A member of a user-defined `Type ... End Type`.
#[derive(Debug, Clone)]
pub struct BoundTypeMember {
    pub sym_id: u32,
    pub vba_type: VbaType,
    /// As [`BoundVar::fixed_string_len`].
    pub fixed_string_len: Option<u16>,
    /// As [`BoundVar::array_dims`].
    pub array_dims: Option<u16>,
    /// As [`BoundVar::array_bounds`].
    pub array_bounds: Option<Vec<ArrayBound>>,
    /// As [`BoundVar::unevaluated`].
    pub unevaluated: bool,
    /// Source span of the member-name identifier (for LSP go-to-definition).
    pub name_span: Span,
}

/// A bound `Type ... End Type` declaration.
#[derive(Debug, Clone)]
pub struct BoundTypeDecl {
    pub sym_id: u32,
    pub members: Vec<BoundTypeMember>,
    pub is_public: bool,
    /// Source span of the type-name identifier (for LSP go-to-definition).
    pub name_span: Span,
}

/// A member of an `Enum ... End Enum`.
#[derive(Debug, Clone)]
pub struct BoundEnumMember {
    pub sym_id: u32,
    /// The member's name, which is compared across modules.
    pub name: String,
    /// The member's `Long` value, or `None` if it cannot be worked out here.
    pub value: Option<i32>,
    /// Source span of the member-name identifier (for LSP go-to-definition).
    pub name_span: Span,
}

/// A bound `Enum ... End Enum` declaration.
#[derive(Debug, Clone)]
pub struct BoundEnumDecl {
    pub sym_id: u32,
    pub members: Vec<BoundEnumMember>,
    pub is_public: bool,
    /// Source span of the enum-name identifier (for LSP go-to-definition).
    pub name_span: Span,
}

/// A bound procedure (Sub, Function, or Property).
#[derive(Debug, Clone)]
pub struct BoundProc {
    pub sym_id: u32,
    pub kind: ProcKind,
    pub params: Vec<BoundParam>,
    /// Return type (Variant for Subs and untyped Functions).
    pub ret_type: VbaType,
    /// Local variable declarations found in the body.
    pub locals: Vec<BoundVar>,
    /// NodeId of the body block node.
    pub body: u32,
    pub is_public: bool,
    /// For a `Declare`, the library and name it is imported by.
    pub import: Option<BoundImport>,
    /// Source span of the procedure-name identifier (for LSP go-to-definition).
    pub name_span: Span,
}

/// Resolution of a single name-reference occurrence.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum NameResolution {
    /// Resolved to a local variable in procedure `proc_idx`, local `local_idx`.
    Local { proc_idx: usize, local_idx: usize },
    /// Resolved to a parameter in procedure `proc_idx`, param `param_idx`.
    Param { proc_idx: usize, param_idx: usize },
    /// Resolved to a module-level variable at `var_idx`.
    ModuleVar(usize),
    /// Resolved to a module-level procedure at `proc_idx`.
    Proc(usize),
    /// Resolved to an enum member.
    EnumMember { enum_idx: usize, member_idx: usize },
    /// Name matches a known VB6 built-in.
    Builtin,
    /// Resolved to a public declaration in another module of the project.
    ///
    /// Produced by the project-level cross-module resolution pass (the session
    /// layer), not by single-module [`bind`](crate::sema::bind), which leaves
    /// such names [`Unresolved`](NameResolution::Unresolved).
    External { module: usize, decl: ExternalDecl },
    /// A name that stands for a module of the project (`modUtil.DoThing`).
    Module(usize),
    /// A name that stands for the project itself (`Project1.modUtil`).
    Project,
    /// A name that stands for a loaded external library (`ADODB.Connection`);
    /// the index is into the host's library table.
    Library(usize),
    /// A library's global object (`App`, `Screen`) or a library type named in
    /// a type position: type `ty` of library `lib`.
    LibraryType { lib: usize, ty: usize },
    /// Member `member` of type `ty` of library `lib` (indices into the host's
    /// library table, so the identity stays small and copyable).
    LibraryMember { lib: usize, ty: usize, member: usize },
    /// Could not be resolved (unresolved forward reference or external name).
    Unresolved,
}

/// Which kind of public declaration an [`NameResolution::External`] points at,
/// and its index within that module's corresponding `BoundModule` vector.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ExternalDecl {
    /// Index into the module's `procs`.
    Proc(usize),
    /// Index into the module's `module_vars`.
    Var(usize),
    /// Index into the module's `type_decls`.
    Type(usize),
    /// Index into the module's `enum_decls`.
    Enum(usize),
    /// A member of a public enum (enum members are project-scoped constants).
    EnumMember { enum_idx: usize, member_idx: usize },
    /// Field `member_idx` of the type declaration at `type_idx`.
    TypeMember { type_idx: usize, member_idx: usize },
    /// Control `idx` of a form or other designer module (control arrays are one
    /// control).
    Control(usize),
}

/// A single-argument intrinsic emitted as a dedicated, argument-type-indexed
/// opcode (`Len`/`Abs`/`Sgn`/`Int`/`Fix`).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum UnaryIntrinsic {
    Len,
    Abs,
    Sgn,
    Int,
    Fix,
}

/// How a single argument of a String-returning runtime call ([`BuiltinCall::RuntimeString`])
/// is passed.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum RuntimeArg {
    /// Pushed by value, coerced to this type (e.g. `Chr`'s `Long` argument, or the
    /// start position of `Left`/`Mid`).
    ByVal(VbaType),
    /// Boxed into a hidden 16-byte temp tagged with the argument's runtime VARTYPE
    /// (e.g. the String argument of `UCase`/`Left`/`Mid`, or the Variant argument
    /// of `Str`/`Hex`/`Oct`). The argument must be a simple variable reference.
    Boxed,
    /// An omitted Optional Variant parameter: no source argument is supplied. The
    /// compiler materialises a hidden Missing variant temp (VT_ERROR /
    /// DISP_E_PARAMNOTFOUND) and passes it by address. The temp is freed alongside
    /// the result temp.
    MissingVariant,
}

/// How a built-in (intrinsic) call is emitted by the code generator.
#[derive(Debug, Clone, PartialEq)]
pub enum BuiltinCall {
    /// A type-conversion intrinsic (`CInt`/`CLng`/`CStr`/…): its single argument
    /// is converted to the given type, reusing the assignment-conversion opcodes.
    Convert(VbaType),
    /// A dedicated-opcode unary intrinsic; the opcode is selected by the argument
    /// type at lowering time.
    Unary(UnaryIntrinsic),
    /// A single-argument runtime-library call with a numeric result (`Asc`, `Sqr`,
    /// `Val`): emitted as a runtime call whose opcode is selected by the result
    /// type. `arg` is the argument type (for the size-based push), `ret` the result.
    RuntimeNumeric { arg: VbaType, ret: VbaType },
    /// A runtime-library string function written without `$` (`Chr`/`Space`/
    /// `UCase`/`Left`), whose result is a `Variant`.
    RuntimeVariant { args: Vec<RuntimeArg> },
    /// A runtime-library call returning a String (`Chr$`/`Space$`/`UCase$`/`Left$`/
    /// `Mid`/`Str`/…). Each parameter is pushed either by value or boxed into a
    /// hidden 16-byte temp (see [`RuntimeArg`]); the result is produced into a final
    /// hidden string temp and moved to the target. `args` describes the
    /// passing mode of each parameter, in source order.
    RuntimeString { args: Vec<RuntimeArg> },
    /// `InStr` in its 2- or 3-argument form, returning a Long. Emitted as a
    /// dedicated opcode with four operands pushed in order — start (Long), string1,
    /// string2, compare-mode (Long) — where an omitted leading start defaults to
    /// literal 1 and the compare-mode defaults to literal 0 (`Option Compare
    /// Binary`). `three_arg` is true when an explicit start is supplied.
    Instr { three_arg: bool },
}

/// A declared type name as written in source, lowercased: `As Foo` is
/// `{ qualifier: None, name: "foo" }`, `As Proj.Foo` is
/// `{ qualifier: Some("proj"), name: "foo" }`. It is module-independent, so a
/// project can resolve it from the declaring module's point of view.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct TypeName {
    pub qualifier: Option<String>,
    pub name: String,
}

/// The type names behind a module's declarations that other modules can reach,
/// index-aligned with `BoundModule::{module_vars, procs, type_decls}`. An entry
/// is `None` when the declared type is not a named (user) type.
#[derive(Debug, Default, Clone, PartialEq, Eq)]
pub struct DeclTypeNames {
    pub module_vars: Vec<Option<TypeName>>,
    /// Return type of each procedure (`Property Get` / `Function`).
    pub proc_rets: Vec<Option<TypeName>>,
    /// Per procedure, the type name of each parameter.
    pub proc_params: Vec<Vec<Option<TypeName>>>,
    /// Per type declaration, the type name of each member.
    pub type_members: Vec<Vec<Option<TypeName>>>,
}

/// How a module's `Option Compare` has strings compared. The values are those
/// of the matching `vbCompareMethod` constants.
#[derive(Debug, Default, Clone, Copy, PartialEq, Eq)]
pub enum CompareMode {
    #[default]
    Binary = 0,
    Text = 1,
    Database = 2,
}

/// The fully-bound representation of one VBA module.
#[derive(Debug, Default, Clone)]
pub struct BoundModule {
    /// Source positions of the nodes that have one, as the parser recorded them.
    pub node_spans: crate::frontend::ast::NodeSpans,
    /// All procedures in declaration order.
    pub procs: Vec<BoundProc>,
    /// Module-level variable declarations.
    pub module_vars: Vec<BoundVar>,
    /// User-defined type declarations.
    pub type_decls: Vec<BoundTypeDecl>,
    /// Enum declarations.
    pub enum_decls: Vec<BoundEnumDecl>,
    /// Name resolution for each `NameRef` node, keyed by `NodeId.0`.
    pub resolutions: std::collections::HashMap<u32, NameResolution>,
    /// Inferred type for each expression node, keyed by `NodeId.0`.
    pub types: std::collections::HashMap<u32, VbaType>,
    /// Classification of each intrinsic (built-in) call, keyed by the `Call`
    /// node's `NodeId.0`. Lets the code generator emit the right form for a
    /// built-in without a name table.
    pub builtins: std::collections::HashMap<u32, BuiltinCall>,
    /// The type and value of each name, or member of a module or library, that stands for a
    /// constant or `Enum` member declared outside this module, keyed by its `NodeId.0`. Filled
    /// only by [`bind_in_project`](crate::sema::bind_in_project); a node without an entry is no
    /// such constant, or one whose value is not known.
    pub outside_constants: std::collections::HashMap<u32, crate::sema::project::KnownConstant>,
    /// Semantic diagnostics detectable from this module alone (e.g. duplicate
    /// declaration in scope). Project-scoped diagnostics (e.g. "Variable not
    /// defined", which requires cross-module knowledge) are added by the session
    /// after cross-module resolution.
    pub diagnostics: Diagnostics,
    /// The module's `Option Compare`.
    pub option_compare: CompareMode,
    /// True if the module declares `Option Explicit` (drives the project-level
    /// undeclared-variable check).
    pub option_explicit: bool,
    /// Type-sym → matched external class (see [`ExternalClass`]), for every
    /// `UserType` reference the binder resolved against `bind_with_classes`'s
    /// `classes` table. Lets codegen recognize a `VbaType::UserDefined(sym)`
    /// declaration as a class instance (not a same-module UDT) by sym_id,
    /// with no scanner/interner access of its own.
    pub class_field_info: std::collections::HashMap<u32, ExternalClass>,
    /// Fully-resolved vtable dispatch info for each class-member
    /// `MemberAccess` node whose base resolves to a known external class
    /// instance, keyed by the `MemberAccess` node's OWN `NodeId.0` — not the
    /// member name's sym_id, which repeats across every occurrence of that
    /// name in source. Codegen has no scanner/interner to re-derive which
    /// class member a sym_id names, so sema resolves each access SITE
    /// individually here (by walking the matched `ExternalClass::members` in
    /// declaration order and summing slot widths — see [`ResolvedClassMember`]).
    pub class_member_slots: std::collections::HashMap<u32, ResolvedClassMember>,
    /// What each type name stands for in a project, by the sym
    /// `VbaType::UserDefined` holds; `None` for a name that stands for more
    /// than one declaration. Empty for a module bound alone.
    pub project_types: std::collections::HashMap<u32, Option<(usize, ExternalDecl)>>,
    /// Named types behind the module's declarations (see [`DeclTypeNames`]).
    pub decl_types: DeclTypeNames,
    /// `Attribute VB_Name = "…"`, as written.
    pub vb_name: Option<String>,
    /// `Attribute VB_PredeclaredId = True`: the class name is also a default
    /// instance (always set for forms and other designers).
    pub predeclared_id: bool,
    /// `Attribute VB_GlobalNameSpace = True`: the class's public members are
    /// project-global names.
    pub global_namespace: bool,
    /// Lowercase name of the member marked `VB_UserMemId = 0` /
    /// `VB_VarUserMemId = 0`: the class's default member.
    pub default_member: Option<String>,
    /// Static type of each expression node, keyed by `NodeId.0`. Filled only by
    /// [`bind_in_project`](crate::sema::bind_in_project).
    pub sem_types: std::collections::HashMap<u32, crate::sema::project::SemType>,
    /// Why each `MemberAccess` node (and each `ReDim` of a member array) is or
    /// is not resolved, keyed by `NodeId.0`. Filled only by
    /// [`bind_in_project`](crate::sema::bind_in_project).
    pub member_status: std::collections::HashMap<u32, crate::sema::project::MemberStatus>,
}

impl BoundModule {
    /// The type and value of the constant or `Enum` member at `declaration`, if its value is
    /// known. The type of the value inside a `Variant` is not kept.
    pub fn constant(&self, declaration: &ExternalDecl) -> Option<KnownConstant> {
        let (vba_type, literal) = match *declaration {
            ExternalDecl::Var(index) => {
                let var = self.module_vars.get(index).filter(|v| v.is_const && v.vba_type != VbaType::Variant)?;
                let literal = match (var.const_value, &var.const_lit) {
                    (Some(value), _) if var.vba_type == VbaType::Long => AstLit::Long(i32::try_from(value).ok()?),
                    (Some(value), _) => AstLit::Int(i32::try_from(value).ok()?),
                    (None, literal) => literal.clone()?,
                };
                (var.vba_type.clone(), literal)
            }
            ExternalDecl::EnumMember { enum_idx, member_idx } => {
                let member = self.enum_decls.get(enum_idx)?.members.get(member_idx)?;
                (VbaType::Long, AstLit::Long(member.value?))
            }
            _ => return None,
        };
        Some(KnownConstant { vba_type, value: ConstantValue::Literal(literal) })
    }
}

/// Fully-resolved class-member vtable dispatch info for one `MemberAccess`
/// access site (see `BoundModule::class_member_slots`).
#[derive(Debug, Clone)]
pub struct ResolvedClassMember {
    /// Vtable byte offset of the `Get` accessor, when the member has one.
    pub get_slot: Option<u16>,
    /// Vtable byte offset of the `Let` accessor, when the member has one.
    pub let_slot: Option<u16>,
    /// Vtable byte offset of the `Set` accessor, when the member has one.
    pub set_slot: Option<u16>,
    /// Vtable byte offset of a `Sub`/`Function` method, when the member is one.
    pub method_slot: Option<u16>,
    /// The method's return type and each parameter's `(type, is_by_val)`, set
    /// only when `method_slot` is `Some` — codegen has no scanner/interner to
    /// re-derive this from the member name, so sema hands it over directly
    /// (mirrors how the slot itself is resolved once here, not per use).
    pub method_ret_type: Option<VbaType>,
    pub method_params: Vec<(VbaType, bool)>,
    /// True for an explicit `Property` accessor; false for a plain field. A
    /// property's `Let`/`Set` call stages its argument into a temp frame
    /// slot first (`0x59 <offset>`); a field's store does not.
    pub is_property: bool,
}
