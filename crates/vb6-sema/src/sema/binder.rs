//! VB6 binder (semantic analysis / name resolution).
//!
//! Takes the parser output (a flat `Vec<NodeId>` of top-level AST nodes) and
//! produces a [`BoundModule`] that:
//!
//! 1. Lists all declared procedures, module-level variables, type declarations,
//!    and enum declarations.
//! 2. Records a [`NameResolution`] for every `NameRef` node in the AST.
//! 3. Annotates every expression node with an inferred [`VbaType`].

use std::collections::{HashMap, HashSet};

// ── Semantic error codes ─────────────────────────────────────────────────────
//
// Each code is also a string-resource ID: the message text is looked up by the
// numeric code, so the code value equals the resource ID for its message.

/// `0x9caf` = 40111 = "Variable not defined"
///
/// Emitted when the RequireDeclaration flag (`Option Explicit`) is set and a
/// name is used without a declaration.
pub const ERR_VARIABLE_NOT_DEFINED: u16 = 0x9caf;
/// "Assignment to constant not permitted" (57082).
pub const ERR_ASSIGNMENT_TO_CONSTANT: u16 = 0xdefa;

/// "Expected array" (40074): `Erase` or `ReDim` of a variable declared with a
/// non-array type.
pub const ERR_EXPECTED_ARRAY: u16 = 40074;
/// "Range has no values" (40109): a `Case lo To hi` whose bounds are reversed.
pub const ERR_RANGE_HAS_NO_VALUES: u16 = 40109;
/// "Named argument already specified" (40128).
pub const ERR_NAMED_ARGUMENT_ALREADY_SPECIFIED: u16 = 40128;
/// "Invalid or unqualified reference" (40136): `.member` outside a `With`.
pub const ERR_INVALID_OR_UNQUALIFIED_REFERENCE: u16 = 40136;
/// "Event not found" (57150): `RaiseEvent` of an event the module does not
/// declare.
pub const ERR_EVENT_NOT_FOUND: u16 = 57150;
/// "Too many local, nonstatic variables" (57028): the locals of a procedure do not fit its
/// frame.
pub const ERR_TOO_MANY_LOCALS: u16 = 57028;
/// Most bytes the nonstatic locals of a procedure may take.
const MAX_FRAME_BYTES: usize = 32636;
/// The longest fixed-length string whose characters are in the frame.
const LONGEST_INLINE_STRING: u16 = 64;
/// "User-defined type may not be passed ByVal" (40140).
pub const ERR_UDT_PASSED_BYVAL: u16 = 40140;
/// "Can't assign to read-only property" (57094).
pub const ERR_READ_ONLY_PROPERTY: u16 = 57094;
/// "Wrong number of arguments or invalid property assignment" (450).
pub const ERR_WRONG_NUMBER_OF_ARGUMENTS: u16 = 450;
/// "Argument not optional" (449).
pub const ERR_ARGUMENT_NOT_OPTIONAL: u16 = 449;
/// "Named argument not found" (448).
pub const ERR_NAMED_ARGUMENT_NOT_FOUND: u16 = 448;
/// "For Each control variable must be Variant or Object" (40119).
pub const ERR_FOR_EACH_VARIABLE_TYPE: u16 = 40119;
/// "For Each control variable on arrays must be Variant" (40137).
pub const ERR_FOR_EACH_ARRAY_VARIABLE: u16 = 40137;
/// "For Each may only iterate over a collection object or an array" (40139).
pub const ERR_FOR_EACH_SOURCE: u16 = 40139;
/// "Invalid ReDim" (40149): `ReDim` of a constant.
pub const ERR_INVALID_REDIM: u16 = 40149;

/// `0x9c9f` = 40095 = "Duplicate declaration in current scope"
///
/// Emitted when a name is inserted into a symbol or type table that already
/// holds an active entry for that key.
pub const ERR_DUPLICATE_DECLARATION: u16 = 0x9c9f;

/// `0x23` = 35 = "Sub or Function not defined"
///
/// Emitted for an unresolved name in *call* position — the call-binding sibling
/// of the `0x9caf` variable branch. Unlike `0x9caf`, this is **not** gated on
/// the RequireDeclaration bit: an undefined call is always an error, regardless
/// of `Option Explicit`.
pub const ERR_SUB_OR_FUNCTION_NOT_DEFINED: u16 = 0x23;

/// `461` = "Method or data member not found"
///
/// Emitted for `obj.Member` when the static type of `obj` is a class (or
/// user-defined type) of the project and it has no member of that name
/// reachable from the use site.
pub const ERR_METHOD_OR_DATA_MEMBER_NOT_FOUND: u16 = 461;

use crate::frontend::ast::{AstLit, ExprArena, ExprNode, FileIoKind, NodeId, NodeSpans, ProcKind, Span};
use crate::frontend::diagnostics::Diagnostics;
use crate::frontend::scanner::ScannerContext;
use crate::sema::builtins::is_builtin;
use crate::frontend::const_eval::Context;
use crate::sema::constants::{Constant, Constants};
use crate::sema::project::{
    Access, Arity, KnownConstant, MemberHit, MemberLookup, MemberStatus, ProjectScope, Qualifier, SemType,
};
use crate::sema::symbol::{
    ArrayBound,
    AccessorKind, BoundEnumDecl, BoundEnumMember, BoundImport, BoundModule, BoundParam, BoundProc,
    ParamDefault,
    BoundTypeDecl, BoundTypeMember, BoundVar, BuiltinCall, ClassMemberSlot, CompareMode, DeclTypeNames,
    ExternalClass, ExternalDecl, NameResolution, ParamFlags, ResolvedClassMember, RuntimeArg,
    TypeName, UnaryIntrinsic,
};
use crate::sema::types::VbaType;

mod assignment_targets;
mod by_val_arguments;
mod name_uses;
pub use assignment_targets::{ERR_ASSIGNMENT_TO_ARRAY, ERR_ASSIGNMENT_TO_FUNCTION, ERR_VARIABLE_REQUIRED};
pub use name_uses::ERR_TYPE_CHARACTER_MISMATCH;

// ── Public entry point ────────────────────────────────────────────────────────

/// Bind a parsed module, resolving names and annotating types.
///
/// `ctx` — the scanner context (provides name→sym_id lookup).
/// `arena` — the expression arena produced by the parser.
/// `top_nodes` — the top-level node list from `Parser::parse_module`.
/// `spans` — the parser's node-span side table (declaration-name spans, used to
///   populate `name_span` on the bound declarations for LSP go-to-definition).
/// `visibility` — the parser's explicit-visibility table (`Parser::decl_public`);
///   declarations absent from it take the VB6 default (procedures/types/enums are
///   Public, module variables/constants are Private).
pub fn bind(
    ctx: &ScannerContext,
    arena: &ExprArena,
    top_nodes: &[NodeId],
    spans: &NodeSpans,
    visibility: &HashMap<u32, bool>,
) -> BoundModule {
    let empty = HashMap::new();
    bind_with_classes(ctx, arena, top_nodes, spans, visibility, &empty)
}

/// Like [`bind`], but with cross-module class member resolution: `classes`
/// maps a class's name (lowercase) to its already-bound Public field list
/// (see [`ExternalClass`]) — the caller (a project/fixture-level compiler)
/// binds the class's own module first, then passes its field list in here so
/// `Dim o As New ClassName` / `o.Field` in THIS module resolves `o.Field`'s
/// type instead of falling back to `Variant`. Sema itself has no "class
/// module" or "project" concept beyond this lookup table.
pub fn bind_with_classes(
    ctx: &ScannerContext,
    arena: &ExprArena,
    top_nodes: &[NodeId],
    spans: &NodeSpans,
    visibility: &HashMap<u32, bool>,
    classes: &HashMap<String, ExternalClass>,
) -> BoundModule {
    let mut b = Binder::new(ctx, arena, spans, visibility, classes, None);
    b.bind_top_level(top_nodes);
    b.finish()
}

/// Like [`bind`], but with the project around the module: `module` is this
/// module's index in the host's project and `scope` answers for every other
/// module and any external library. Beyond what [`bind`] records, this
/// resolves project-wide names and member accesses (`obj.Member`) against the
/// declared type of the base, records the static type of every expression in
/// `sem_types`, and accounts for each member access in `member_status`.
pub fn bind_in_project(
    ctx: &ScannerContext,
    arena: &ExprArena,
    top_nodes: &[NodeId],
    spans: &NodeSpans,
    visibility: &HashMap<u32, bool>,
    module: usize,
    scope: &dyn ProjectScope,
) -> BoundModule {
    let empty = HashMap::new();
    let mut b = Binder::new(ctx, arena, spans, visibility, &empty, Some((scope, module)));
    b.bind_top_level(top_nodes);
    b.finish()
}

/// Member-access coverage invariant for [`bind_in_project`]: every
/// `MemberAccess` node (and every `ReDim` of a member array) in `arena` must
/// have a status in `member_status`: resolved, or unresolved for a stated
/// reason. Returns the node ids that have none (empty = invariant holds).
pub fn unaccounted_member_accesses(
    arena: &ExprArena,
    member_status: &HashMap<u32, MemberStatus>,
) -> Vec<NodeId> {
    (0..arena.len() as u32)
        .filter(|i| match arena.get(NodeId(*i)) {
            ExprNode::MemberAccess { .. } => true,
            ExprNode::ReDimItem { base, .. } => base.is_some(),
            _ => false,
        })
        .filter(|i| !member_status.contains_key(i))
        .map(NodeId)
        .collect()
}

/// Resolution-coverage invariant: every `NameRef` node allocated in `arena` must
/// have an entry in `resolutions`. A `NameRef` that does not is a use site the
/// binder never reached — either the parser orphaned it (allocated but not
/// attached to the tree) or a tree-walk missed a child. For well-formed source
/// this must return empty; it is the structural backstop for the whole class of
/// "go-to-definition silently finds nothing" bugs.
///
/// Returns the offending `NameRef` node ids (empty = invariant holds).
pub fn unbound_namerefs(
    arena: &ExprArena,
    resolutions: &HashMap<u32, NameResolution>,
) -> Vec<NodeId> {
    // The qualified tail of a type name (`Proj.Class`) is a type-position name,
    // not a value use: it is not bound as a variable.
    let type_tails: std::collections::HashSet<u32> = (0..arena.len() as u32)
        .filter_map(|i| match arena.get(NodeId(i)) {
            ExprNode::UserType { child: Some(c), .. } => Some(c.0),
            _ => None,
        })
        .collect();
    (0..arena.len() as u32)
        .filter(|i| matches!(arena.get(NodeId(*i)), ExprNode::NameRef { .. }))
        .filter(|i| !type_tails.contains(i))
        .filter(|i| !resolutions.contains_key(i))
        .map(NodeId)
        .collect()
}

/// What a pre-pass over a procedure body found out about its candidate locals.
/// The parts of a declaration's shape that need its syntax.
#[derive(Default)]
struct DeclaredShape {
    fixed_string_len: Option<u16>,
    array_dims: Option<u16>,
    array_bounds: Option<Vec<ArrayBound>>,
    unevaluated: bool,
}

#[derive(Default)]
struct InferenceScan {
    /// Values `Set` into each local.
    sets: HashMap<usize, Vec<NodeId>>,
    /// Values `Let` into each local.
    lets: HashMap<usize, Vec<NodeId>>,
    /// Locals something else may store into.
    blocked: std::collections::HashSet<usize>,
}

/// What the `Set` statements of a procedure say about a `Variant`/`Object` local.
#[derive(Debug, Clone, PartialEq)]
enum Inference {
    /// Every `Set` assigns an object of this one type.
    Single(SemType),
    /// The `Set`s assign objects of these different types, in order first seen.
    Ambiguous(Vec<SemType>),
}

// ── Internal binder state ─────────────────────────────────────────────────────

/// What the named type of an `Optional` parameter is.
enum NamedParam {
    Enum,
    Object,
}

struct Binder<'a> {
    ctx: &'a ScannerContext,
    arena: &'a ExprArena,
    spans: &'a NodeSpans,
    visibility: &'a HashMap<u32, bool>,
    /// Known external classes (name lowercase → Public field list), for
    /// cross-module member resolution. See [`bind_with_classes`].
    known_classes: &'a HashMap<String, ExternalClass>,
    /// Type-sym -> matched external class, recorded as `extract_type` resolves
    /// each `UserType` reference against `known_classes` (interior mutability:
    /// `extract_type` is called with `&self` from many non-`&mut` contexts).
    /// Exposed on `BoundModule` so codegen (no scanner/interner of its own)
    /// can recognize a `VbaType::UserDefined(sym)` local as a class instance
    /// by sym_id, without a name-text lookup.
    class_field_info: std::cell::RefCell<HashMap<u32, ExternalClass>>,
    /// Resolved vtable dispatch slots per class-member `MemberAccess` node,
    /// recorded as a side effect of `resolve_member_type` (interior
    /// mutability for the same reason as `class_field_info`). See
    /// `BoundModule::class_member_slots`.
    class_member_slots: std::cell::RefCell<HashMap<u32, ResolvedClassMember>>,
    /// See `BoundModule::project_types`.
    project_types: HashMap<u32, Option<(usize, ExternalDecl)>>,

    procs:       Vec<BoundProc>,
    /// Parameter `ArgList` node per proc (aligned with `procs`), kept so the
    /// body pass can bind `Optional` default-value expressions, which live in the
    /// parameter list rather than the body block.
    proc_param_nodes: Vec<Option<NodeId>>,
    /// The bodies of the procedures declared `Static`.
    static_bodies: std::collections::HashSet<u32>,
    /// Return type-spec node per proc (aligned with `procs`), bound with the
    /// parameters so a named return type is a use of that type.
    proc_ret_nodes: Vec<Option<NodeId>>,
    module_vars: Vec<BoundVar>,
    type_decls:  Vec<BoundTypeDecl>,
    enum_decls:  Vec<BoundEnumDecl>,

    resolutions: HashMap<u32, NameResolution>,
    types:       HashMap<u32, VbaType>,
    builtins:    HashMap<u32, BuiltinCall>,

    /// `DefType` letter-range map: first character of an untyped name → inferred VbaType.
    deftype_map: HashMap<char, VbaType>,

    diagnostics:     Diagnostics,
    option_explicit: bool,
    option_compare: CompareMode,
    /// The lower bound `Option Base` gives dimensions that name none.
    option_base: i64,

    decl_types: DeclTypeNames,
    vb_name: Option<String>,
    predeclared_id: bool,
    global_namespace: bool,
    default_member: Option<String>,

    /// Diagnostics held when the body being bound was started: a second pass
    /// over the body drops what the first one reported.
    proc_diag_mark: usize,
    /// The project and this module's index in it; `None` for a plain [`bind`].
    project: Option<(&'a dyn ProjectScope, usize)>,
    sem_types: HashMap<u32, SemType>,
    /// Frame bytes the declared locals of the procedure being bound take, when all are known and
    /// fit.
    frame_bytes_used: Option<usize>,
    member_status: HashMap<u32, MemberStatus>,
    /// See [`BoundModule::outside_constants`].
    outside_constants: HashMap<u32, KnownConstant>,
    /// The names the module declares, known before any declaration is read.
    own_names: HashSet<String>,
    /// Accessor a member use needs, keyed by the `MemberAccess` / `NameRef`
    /// node: set from the enclosing statement before the node is bound.
    access_ctx: HashMap<u32, Access>,
    /// The names among them that must be variables (`For i`, `Input #1, i`).
    variable_required: std::collections::HashSet<u32>,
    /// Nodes that resolved to a procedure, with its declared parameter count.
    callable: HashMap<u32, Arity>,
    /// Static types of the `With` objects in force, innermost last.
    with_stack: Vec<SemType>,
    /// Number of `With` bodies enclosing the node being bound.
    with_depth: u32,
    /// Lower-cased names of the events this module declares.
    event_names: std::collections::HashSet<String>,
    /// Declared type names of each procedure's parameters, aligned with `procs`.
    param_names: Vec<Vec<Option<TypeName>>>,
    /// The inferred type of procedure locals of the procedure being bound,
    /// by local index (project mode, second pass of a procedure only).
    inference: HashMap<usize, Inference>,
    /// Nodes whose static type came from an inferred local, directly or
    /// through members of it.
    inferred_nodes: std::collections::HashSet<u32>,
    /// Reads of an ambiguous local, with the candidate type names.
    ambiguous_nodes: HashMap<u32, Vec<String>>,
    /// Static types of declarations (project mode only).
    var_sem: Vec<SemType>,
    ret_sem: Vec<SemType>,
    param_sem: Vec<Vec<SemType>>,
    local_sem: Vec<Vec<SemType>>,
}

impl<'a> Binder<'a> {
    fn new(
        ctx: &'a ScannerContext,
        arena: &'a ExprArena,
        spans: &'a NodeSpans,
        visibility: &'a HashMap<u32, bool>,
        known_classes: &'a HashMap<String, ExternalClass>,
        project: Option<(&'a dyn ProjectScope, usize)>,
    ) -> Self {
        Self {
            ctx,
            arena,
            spans,
            visibility,
            known_classes,
            class_field_info: std::cell::RefCell::new(HashMap::new()),
            class_member_slots: std::cell::RefCell::new(HashMap::new()),
            project_types: HashMap::new(),
            procs:       Vec::new(),
            proc_param_nodes: Vec::new(),
            proc_ret_nodes: Vec::new(),
            module_vars: Vec::new(),
            type_decls:  Vec::new(),
            enum_decls:  Vec::new(),
            resolutions: HashMap::new(),
            types:       HashMap::new(),
            builtins:    HashMap::new(),
            deftype_map: HashMap::new(),
            diagnostics:     Diagnostics::new(),
            option_explicit: false,
            option_compare: CompareMode::Binary,
            option_base: 0,
            decl_types: DeclTypeNames::default(),
            vb_name: None,
            predeclared_id: false,
            global_namespace: false,
            default_member: None,
            proc_diag_mark: 0,
            project,
            sem_types: HashMap::new(),
            frame_bytes_used: None,
            member_status: HashMap::new(),
            outside_constants: HashMap::new(),
            own_names: HashSet::new(),
            access_ctx: HashMap::new(),
            callable: HashMap::new(),
            with_stack: Vec::new(),
            with_depth: 0,
            event_names: std::collections::HashSet::new(),
            param_names: Vec::new(),
            inference: HashMap::new(),
            inferred_nodes: std::collections::HashSet::new(),
            variable_required: std::collections::HashSet::new(),
            static_bodies: std::collections::HashSet::new(),
            ambiguous_nodes: HashMap::new(),
            var_sem: Vec::new(),
            ret_sem: Vec::new(),
            param_sem: Vec::new(),
            local_sem: Vec::new(),
        }
    }

    fn finish(self) -> BoundModule {
        BoundModule {
            procs:       self.procs,
            module_vars: self.module_vars,
            type_decls:  self.type_decls,
            enum_decls:  self.enum_decls,
            resolutions: self.resolutions,
            types:       self.types,
            builtins:    self.builtins,
            diagnostics:     self.diagnostics,
            option_explicit: self.option_explicit,
            node_spans:      self.spans.clone(),
            option_compare: self.option_compare,
            class_field_info: self.class_field_info.into_inner(),
            class_member_slots: self.class_member_slots.into_inner(),
            project_types: self.project_types,
            decl_types: self.decl_types,
            vb_name: self.vb_name,
            predeclared_id: self.predeclared_id,
            global_namespace: self.global_namespace,
            default_member: self.default_member,
            sem_types: self.sem_types,
            member_status: self.member_status,
            outside_constants: self.outside_constants,
        }
    }

    // ── Name helpers ──────────────────────────────────────────────────────────

    /// Visibility of the declaration at `id`: the parser's explicit modifier if
    /// present, otherwise `default` (the VB6 default for that declaration kind).
    fn vis(&self, id: NodeId, default: bool) -> bool {
        self.visibility.get(&id.0).copied().unwrap_or(default)
    }

    /// Return the lowercase name for a sym_id, or "" if not found.
    fn name_of(&self, sym_id: u32) -> String {
        if sym_id == 0 {
            return String::new();
        }
        self.ctx
            .symbol(sym_id as usize)
            .name
            .to_ascii_lowercase()
    }

    // ── Type extraction from AST nodes ────────────────────────────────────────

    /// Extract the `VbaType` from a type-spec node (`None` = absent → Variant).
    /// The type of the declaration of `sym`: the one written, or the one `Def` statements give its
    /// first letter.
    fn declared_type_of(&self, sym: u32, type_node: Option<NodeId>) -> VbaType {
        match type_node {
            Some(_) => self.extract_type(type_node),
            None => self.type_by_letter(sym),
        }
    }

    /// The type a name takes from its first letter.
    fn type_by_letter(&self, sym: u32) -> VbaType {
        let name = self.name_of(sym);
        name.chars().next().and_then(|letter| self.deftype_map.get(&letter)).cloned().unwrap_or_default()
    }

    fn extract_type(&self, type_node: Option<NodeId>) -> VbaType {
        let Some(type_node_id) = type_node else {
            return VbaType::Variant;
        };
        match self.arena.get(type_node_id) {
            ExprNode::BuiltinType { kind } => VbaType::from_kind(*kind),
            ExprNode::StringType { .. }   => VbaType::String,
            ExprNode::AnyType             => VbaType::Any,
            ExprNode::ArrayType { elem } => {
                VbaType::Array(Box::new(self.extract_type(Some(*elem))))
            }
            ExprNode::UserType { name, child } => {
                // A qualified name (`Project.Class`, `Module.Type`) names the
                // type by its last part; the qualifier only selects where to
                // look.
                let name = match child.map(|c| self.arena.get(c)) {
                    Some(ExprNode::NameRef { sym, .. }) => sym,
                    _ => name,
                };
                // If `name` matches a known external class (not a same-module
                // `Type` declaration — those stay resolved via `type_decls`),
                // record its field list keyed by this type sym so codegen
                // (which has no scanner/interner to resolve sym -> name
                // itself) can look the class up directly by sym_id, without
                // redoing the name-text lookup `resolve_member_type` does.
                if let Some(class) = self.known_classes.get(&self.name_of(*name)) {
                    self.class_field_info
                        .borrow_mut()
                        .insert(*name, class.clone());
                }
                VbaType::UserDefined(*name)
            }
            // User-defined-type *references* (`Dim x As MyType`) are emitted by
            // the recursive-descent parser as `UserType` and resolved above. The
            // raw 0xb3 `TypeSpec`/`UdtTypeSpec` nodes (built only by
            // `make_type_spec_node`/`make_udt_type_node`) are the low-level VB6
            // node form; for the UDT flag they carry no name field (`type_kind`
            // is 0, the name lives in the declaration's field-type table, not
            // here), so `Variant` is the correct conservative result rather than
            // a fabricated symbol.
            ExprNode::TypeSpec { type_kind, type_flags, .. } => {
                if type_flags & 0x8000 != 0 {
                    VbaType::Variant
                } else {
                    VbaType::from_kind(*type_kind)
                }
            }
            ExprNode::UdtTypeSpec { .. } => VbaType::Variant,
            _ => VbaType::Variant,
        }
    }

    /// The named (user) type a type-spec node declares, lowercased, or `None`
    /// for a built-in type or no type.
    fn type_name_of(&self, type_node: Option<NodeId>) -> Option<TypeName> {
        let mut node = type_node?;
        while let ExprNode::ArrayType { elem } = self.arena.get(node) {
            node = *elem;
        }
        let ExprNode::UserType { name, child } = self.arena.get(node) else {
            return None;
        };
        let first = self.name_of(*name);
        if first.is_empty() {
            return None;
        }
        match child.map(|c| self.arena.get(c)) {
            Some(ExprNode::NameRef { sym, .. }) => {
                let last = self.name_of(*sym);
                (!last.is_empty()).then_some(TypeName { qualifier: Some(first), name: last })
            }
            _ => Some(TypeName { qualifier: None, name: first }),
        }
    }

    /// The type names of a `Type` block's members, aligned with
    /// [`collect_type_decl`](Self::collect_type_decl)'s member list.
    fn type_member_names(&self, member_nodes: &[NodeId]) -> Vec<Option<TypeName>> {
        member_nodes
            .iter()
            .filter_map(|&id| match self.arena.get(id) {
                ExprNode::DimItem { type_node, .. } => Some(self.type_name_of(*type_node)),
                _ => None,
            })
            .collect()
    }

    // ── Top-level pass ────────────────────────────────────────────────────────

    fn bind_top_level(&mut self, top_nodes: &[NodeId]) {
        for &id in top_nodes {
            self.note_own_names(id);
        }

        // Pass 1: collect all declarations.
        for &id in top_nodes {
            self.collect_top_decl(id);
        }

        if self.project.is_some() {
            self.compute_declaration_types();
        }
        self.evaluate_defaults();

        // Pass 2: bind module-level declaration expressions in module scope —
        // array bounds (`Dim a(1 To MAX)`), `Const`/enum values, and type-member
        // bounds. These live outside any procedure body, so the body pass below
        // never reaches them.
        for &id in top_nodes {
            self.bind_module_node(id);
        }

        // Pass 3: bind procedures (resolve names + annotate types).
        // We iterate by index so we can mutate self.resolutions/types.
        let proc_count = self.procs.len();
        for proc_idx in 0..proc_count {
            // Parameter defaults bind in proc scope even for body-less `Declare`s.
            if let Some(params) = self.proc_param_nodes[proc_idx] {
                self.bind_node(Some(proc_idx), params);
            }
            if let Some(ret) = self.proc_ret_nodes[proc_idx] {
                self.bind_node(Some(proc_idx), ret);
            }
            let body = self.procs[proc_idx].body;
            if body != u32::MAX {
                self.bind_proc_body(proc_idx, NodeId(body));
            }
        }

        // Pass 4: module-local semantic diagnostics (locals are now collected).
        self.check_duplicate_declarations();
        self.check_byval_user_types();
        self.check_name_uses();
        self.check_assignment_targets();
        self.check_by_val_arguments();
        if let Some((project, _)) = self.project {
            self.outside_constants = self
                .resolutions
                .iter()
                .filter_map(|(node, resolution)| Some((*node, project.constant(resolution)?)))
                .collect();
        }
    }

    /// The names a top-level declaration declares; the members of an `Enum` are names too.
    fn note_own_names(&mut self, id: NodeId) {
        let (name, nested): (Option<u32>, &[NodeId]) = match self.arena.get(id) {
            ExprNode::Block { stmts } => (None, stmts),
            ExprNode::EnumDecl { name, members } => (Some(*name), members),
            ExprNode::DimItem { name, .. }
            | ExprNode::ProcDecl { name, .. }
            | ExprNode::DeclareDecl { name, .. }
            | ExprNode::TypeDecl { name, .. } => (Some(*name), &[]),
            _ => return,
        };
        for &nested in nested {
            self.note_own_names(nested);
        }
        if let Some(name) = name {
            let name = self.name_of(name);
            self.own_names.insert(name);
        }
    }

    /// Work out the defaults of the `Optional` parameters, which can use every
    /// constant and enumeration of the module.
    fn evaluate_defaults(&mut self) {
        for proc_idx in 0..self.procs.len() {
            let Some(ExprNode::ArgList { args }) = self.proc_param_nodes[proc_idx].map(|p| self.arena.get(p)) else {
                continue;
            };
            for (param_idx, &node) in args.iter().enumerate() {
                if let ExprNode::ParamDef { default: Some(init), .. } = self.arena.get(node) {
                    let default = self.default_of_param(proc_idx, param_idx, *init);
                    self.procs[proc_idx].params[param_idx].default = Some(default);
                }
            }
        }
    }

    fn default_of_param(&self, proc_idx: usize, param_idx: usize, init: NodeId) -> ParamDefault {
        let evaluated = |ty: Option<&VbaType>| {
            self.with_constants(&[], Context::Other, |names| names.default(init, ty))
        };
        match &self.procs[proc_idx].params[param_idx].vba_type {
            VbaType::Array(_) => ParamDefault::Unevaluated,
            VbaType::Variant | VbaType::Object => evaluated(None),
            ty @ VbaType::UserDefined(_) => {
                let written = self.param_names[proc_idx][param_idx].as_ref();
                match self.named_param_kind(ty, written) {
                    Some(NamedParam::Enum) => evaluated(Some(&VbaType::Long)),
                    Some(NamedParam::Object) => evaluated(None),
                    // Only an object can be `Nothing`, whatever its type is.
                    None => match evaluated(None) {
                        ParamDefault::Nothing => ParamDefault::Nothing,
                        _ => ParamDefault::Unevaluated,
                    },
                }
            }
            ty => evaluated(Some(ty)),
        }
    }

    /// What the named type of a parameter is, if that is known here.
    fn named_param_kind(&self, ty: &VbaType, written: Option<&TypeName>) -> Option<NamedParam> {
        let written = written?;
        let own = written.qualifier.is_none()
            && self.enum_decls.iter().any(|e| self.name_of(e.sym_id) == written.name);
        if own {
            return Some(NamedParam::Enum);
        }
        self.project?;
        match self.sem_of_declared(ty, Some(written)) {
            SemType::Value(VbaType::Long) => Some(NamedParam::Enum),
            SemType::Class { .. } | SemType::Lib { .. } => Some(NamedParam::Object),
            _ => None,
        }
    }

    /// A user-defined type cannot be passed `ByVal`.
    fn check_byval_user_types(&mut self) {
        let udts: Vec<u32> = self.type_decls.iter().map(|t| t.sym_id).collect();
        let found: Vec<Span> = self
            .procs
            .iter()
            .flat_map(|proc| proc.params.iter())
            .filter(|param| {
                param.flags.by_val
                    && matches!(&param.vba_type, VbaType::UserDefined(sym) if udts.contains(sym))
            })
            .map(|param| param.name_span)
            .collect();
        for span in found {
            self.diagnostics.push(ERR_UDT_PASSED_BYVAL as u32, span);
        }
    }

    /// Bind a top-level node's expressions in module scope, skipping procedures
    /// and `Declare`s (their bodies/params are bound in proc scope by pass 3).
    fn bind_module_node(&mut self, id: NodeId) {
        match self.arena.get(id) {
            ExprNode::ProcDecl { .. } | ExprNode::DeclareDecl { .. } => {}
            ExprNode::Block { stmts } => {
                let stmts = stmts.clone();
                for s in stmts {
                    self.bind_module_node(s);
                }
            }
            _ => self.bind_node(None, id),
        }
    }

    /// Emit `ERR_DUPLICATE_DECLARATION` for names declared twice in one scope.
    ///
    /// Module scope: module-level variables, procedures, types, and enums.
    /// For procedures, Property Get/Let/Set accessors with the same name are
    /// **not** duplicates of each other (VB6 allows one of each kind), but two
    /// `Property Get` with the same name, or a `Sub`+`Property Get` with the
    /// same name, are errors.
    fn check_duplicate_declarations(&mut self) {
        let mut dups: Vec<Span> = Vec::new();
        self.dups_module_vars(&mut dups);
        self.dups_procs(&mut dups);
        self.dups_types_and_enums(&mut dups);
        self.dups_proc_scopes(&mut dups);
        self.dups_cross_kind(&mut dups);
        for span in dups {
            self.diagnostics.push(ERR_DUPLICATE_DECLARATION as u32, span);
        }
    }

    /// Module-level variables declared twice.
    fn dups_module_vars(&self, dups: &mut Vec<Span>) {
        let mut seen: HashSet<String> = HashSet::new();
        for v in &self.module_vars {
            self.record_dup(&mut seen, v.sym_id, v.name_span, dups);
        }
    }

    /// Procedures — with Property accessor grouping.
    ///
    /// Group procs by lowercase name. Within each group, at most one of each
    /// Property accessor kind (Get/Let/Set) is allowed; any non-Property proc
    /// mixed with a Property, or two procs of the same non-Property kind, is
    /// a duplicate.
    fn dups_procs(&self, dups: &mut Vec<Span>) {
        // accessor_seen[name] = bitfield: bit0=Get, bit1=Let, bit2=Set, bit3=non-property
        let mut accessor_seen: HashMap<String, u8> = HashMap::new();
        for p in &self.procs {
            let name = self.name_of(p.sym_id);
            if name.is_empty() {
                continue;
            }
            let bit = match p.kind {
                ProcKind::PropGet => 0b0001,
                ProcKind::PropLet => 0b0010,
                ProcKind::PropSet => 0b0100,
                _ => 0b1000, // Sub or Function
            };
            let entry = accessor_seen.entry(name).or_insert(0);
            if accessor_clash(*entry, bit) {
                dups.push(p.name_span);
            } else {
                *entry |= bit;
            }
        }
    }

    /// Type and enum names share one module type-name space.
    fn dups_types_and_enums(&self, dups: &mut Vec<Span>) {
        let mut type_names: HashSet<String> = HashSet::new();
        for t in &self.type_decls {
            self.record_dup(&mut type_names, t.sym_id, t.name_span, dups);
        }
        for e in &self.enum_decls {
            self.record_dup(&mut type_names, e.sym_id, e.name_span, dups);
        }
    }

    /// Procedure scope: parameters and locals share one scope.
    fn dups_proc_scopes(&self, dups: &mut Vec<Span>) {
        for p in &self.procs {
            let mut pseen: HashSet<String> = HashSet::new();
            for param in &p.params {
                self.record_dup(&mut pseen, param.sym_id, param.name_span, dups);
            }
            for local in &p.locals {
                self.record_dup(&mut pseen, local.sym_id, local.name_span, dups);
            }
        }
    }

    /// Module-level names of different kinds share one namespace.
    ///
    /// Variables and constants, procedures and enum members cannot reuse
    /// each other's names. Enum members of different enums may share a
    /// name, since they are qualified by their enum.
    fn dups_cross_kind(&self, dups: &mut Vec<Span>) {
        // (name, position, span, class) with class 0 = variable,
        // 1 = procedure, 2 = enum member.
        let mut entries: Vec<(String, u32, Span, u8)> = Vec::new();
        for v in &self.module_vars {
            entries.push((self.name_of(v.sym_id), v.name_span.start, v.name_span, 0));
        }
        for p in &self.procs {
            entries.push((self.name_of(p.sym_id), p.name_span.start, p.name_span, 1));
        }
        for e in &self.enum_decls {
            for m in &e.members {
                entries.push((self.name_of(m.sym_id), m.name_span.start, m.name_span, 2));
            }
        }
        entries.sort_by_key(|e| e.1);
        let mut first_class: HashMap<String, u8> = HashMap::new();
        for (name, _, span, class) in entries {
            if name.is_empty() {
                continue;
            }
            match first_class.get(&name) {
                None => {
                    first_class.insert(name, class);
                }
                Some(&first) if first != class => dups.push(span),
                Some(_) => {}
            }
        }
    }

    /// Record `name_span` as a duplicate if this scope's `seen` set already holds
    /// the (non-empty) name; otherwise insert it. Shared by module and proc scopes.
    fn record_dup(
        &self,
        seen: &mut HashSet<String>,
        sym_id: u32,
        name_span: Span,
        dups: &mut Vec<Span>,
    ) {
        let name = self.name_of(sym_id);
        if name.is_empty() {
            return;
        }
        if !seen.insert(name) {
            dups.push(name_span);
        }
    }

    // ── Declaration collection ────────────────────────────────────────────────

    fn collect_top_decl(&mut self, id: NodeId) {
        match self.arena.get(id) {
            ExprNode::ProcDecl { kind, name, params, ret_type, body, is_static } => {
                if *is_static {
                    self.static_bodies.insert(body.0);
                }
                self.collect_top_proc(id, *kind, *name, *params, *ret_type, *body);
            }
            ExprNode::Block { stmts } => {
                let stmts = stmts.clone();
                for sid in stmts {
                    self.collect_top_decl(sid);
                }
            }
            ExprNode::DimItem { name, .. } => {
                self.collect_top_var(id, *name);
            }
            ExprNode::TypeDecl { name, members } => {
                let sym_id = *name;
                let members_clone = members.clone();
                let name_span = self.spans.get(id);
                let is_public = self.vis(id, true); // types default Public
                let decl = self.collect_type_decl(sym_id, &members_clone, name_span, is_public);
                let names = self.type_member_names(&members_clone);
                self.decl_types.type_members.push(names);
                self.type_decls.push(decl);
            }
            ExprNode::EnumDecl { name, members } => {
                let sym_id = *name;
                let members_clone = members.clone();
                let name_span = self.spans.get(id);
                let is_public = self.vis(id, true); // enums default Public
                self.collect_enum_decl(sym_id, &members_clone, name_span, is_public);
            }
            ExprNode::DeclareDecl { kind, name, lib, alias, params, ret_type } => {
                // A `Declare` (external API) is a callable procedure with no body.
                // Collecting it lets calls resolve (so they are not falsely
                // flagged "Sub or Function not defined"). `body = u32::MAX` marks
                // the missing body; the body-binding pass skips it.
                self.collect_top_proc(id, *kind, *name, *params, *ret_type, NodeId(u32::MAX));
                let text = |node: NodeId| match self.arena.get(node) {
                    ExprNode::Literal { lit: AstLit::Str(text) } => Some(text.clone()),
                    _ => None,
                };
                let import = text(*lib).map(|library| BoundImport {
                    library,
                    alias: alias.and_then(text),
                    name: self.spans.import_name(id).unwrap_or_default().into(),
                });
                if let Some(declared) = self.procs.last_mut() {
                    declared.import = import;
                }
            }
            ExprNode::OptionExplicit => {
                self.option_explicit = true;
            }
            ExprNode::OptionCompare { mode } => {
                self.option_compare = match mode {
                    1 => CompareMode::Text,
                    2 => CompareMode::Database,
                    _ => CompareMode::Binary,
                };
            }
            ExprNode::OptionBase { value } => {
                self.option_base = i64::from(*value);
            }
            ExprNode::DefType { type_kw, ranges } => {
                let ty = deftype_kw_to_vbatype(*type_kw);
                let ranges = ranges.clone();
                for (lo_sym, hi_sym) in &ranges {
                    let lo = self.name_of(*lo_sym).chars().next().unwrap_or('a');
                    let hi = self.name_of(*hi_sym).chars().next().unwrap_or(lo);
                    // The letters of a range can be given in either order.
                    for ch in lo.min(hi)..=lo.max(hi) {
                        self.deftype_map.insert(ch, ty.clone());
                    }
                }
            }
            ExprNode::EventDecl { name, .. } => {
                let name = self.name_of(*name).to_ascii_lowercase();
                self.event_names.insert(name);
            }
            // Ignored at module level: Implements, empty Block, Generic
            _ => {}
        }
    }

    /// Collect a module-level procedure (`ProcDecl` or bodyless `Declare`).
    /// `body_id` is `NodeId(u32::MAX)` for `Declare`. Procedures, including
    /// `Declare`s, default to Public.
    fn collect_top_proc(
        &mut self,
        id: NodeId,
        kind: ProcKind,
        sym_id: u32,
        params_id: Option<NodeId>,
        ret_type_id: Option<NodeId>,
        body_id: NodeId,
    ) {
        let proc = self.collect_proc(id, sym_id, kind, params_id, ret_type_id, body_id);
        let ret_name = self.type_name_of(ret_type_id);
        self.decl_types.proc_rets.push(ret_name);
        let names = self.param_type_names(params_id);
        self.decl_types.proc_params.push(names.clone());
        self.param_names.push(names);
        self.procs.push(proc);
        self.proc_param_nodes.push(params_id);
        self.proc_ret_nodes.push(ret_type_id);
    }

    /// Collect a module-level variable (`Dim`/`Const` item). Module `Dim`/`Const`
    /// default to Private; array bounds wrap the element type in `Array`.
    ///
    /// A module-level `Const`'s value is folded here the SAME way a
    /// procedure-level one is (`collect_locals`'s own `const_value`/
    /// `const_lit` derivation) — this used to unconditionally leave both
    /// `None` regardless of `is_const`, silently discarding the `init`
    /// expression entirely (the old signature didn't even take one). The
    /// code generator's `NameResolution::ModuleVar` path had no fallback for
    /// this: it read a module-level `Const` back as an ordinary global
    /// variable (a bogus load through an unused frame slot, wrong bytes) —
    /// verified broken (`c21_module_const`) before this
    /// fix.
    fn collect_top_var(&mut self, id: NodeId, sym_id: u32) {
        let ExprNode::DimItem { is_const, is_new, with_events, bounds, type_node, init, .. } =
            self.arena.get(id)
        else {
            return;
        };
        let (is_const, is_new, with_events, bounds, type_node, init) =
            (*is_const, *is_new, *with_events, *bounds, *type_node, *init);
        let shape = self.declared_shape(&[], type_node, bounds);
        let declared = type_node.map(|_| self.extract_type(type_node));
        let constant = match init {
            Some(value) if is_const => self.constant(&[], value, declared.as_ref()),
            _ => Default::default(),
        };
        let const_value = constant.number;
        let const_lit = constant.literal;
        let var = BoundVar {
            sym_id,
            vba_type: match constant.vba_type {
                Some(ty) => ty,
                None if is_const && type_node.is_none() => VbaType::Variant,
                None => self.declared_type_of(sym_id, type_node),
            },
            is_const,
            const_value,
            const_lit,
            fixed_string_len: shape.fixed_string_len,
            array_dims: shape.array_dims,
            array_bounds: shape.array_bounds,
            unevaluated: shape.unevaluated,
            with_events,
            is_static: false,
            is_public: self.vis(id, false),
            is_new,
            name_span: self.spans.get(id),
        };
        let var = if bounds.is_some() {
            BoundVar { vba_type: as_array(var.vba_type), ..var }
        } else {
            var
        };
        let type_name = self.type_name_of(type_node);
        self.decl_types.module_vars.push(type_name);
        self.module_vars.push(var);
    }

    fn collect_proc(
        &self,
        id: NodeId,
        sym_id: u32,
        kind: ProcKind,
        params_id: Option<NodeId>,
        ret_type_id: Option<NodeId>,
        body_id: NodeId,
    ) -> BoundProc {
        let name_span = self.spans.get(id);
        let is_public = self.vis(id, true);
        let ret_type = match kind {
            ProcKind::Function | ProcKind::PropGet => self.declared_type_of(sym_id, ret_type_id),
            ProcKind::Sub | ProcKind::PropLet | ProcKind::PropSet => self.extract_type(ret_type_id),
        };
        let params = match params_id {
            Some(p) => self.collect_params(p),
            None => Vec::new(),
        };
        BoundProc {
            sym_id,
            kind,
            params,
            ret_type,
            locals: Vec::new(),  // filled in during body pass
            body: body_id.0,
            is_public,
            import: None,
            name_span,
        }
    }

    fn collect_params(&self, params_node_id: NodeId) -> Vec<BoundParam> {
        match self.arena.get(params_node_id) {
            ExprNode::ArgList { args } => {
                let args = args.clone();
                args.iter().map(|&id| self.collect_param(id)).collect()
            }
            _ => Vec::new(),
        }
    }

    /// The declared type name of each parameter, aligned with
    /// [`collect_params`](Self::collect_params).
    fn param_type_names(&self, params_id: Option<NodeId>) -> Vec<Option<TypeName>> {
        let Some(ExprNode::ArgList { args }) = params_id.map(|p| self.arena.get(p)) else {
            return Vec::new();
        };
        args.iter()
            .map(|&a| match self.arena.get(a) {
                ExprNode::ParamDef { type_node, .. } => self.type_name_of(*type_node),
                _ => None,
            })
            .collect()
    }

    fn collect_param(&self, id: NodeId) -> BoundParam {
        match self.arena.get(id) {
            ExprNode::ParamDef { flags, name, type_node, .. } => BoundParam {
                sym_id:   *name,
                vba_type: {
                    // The elements of a ParamArray are Variants whatever their name.
                    let t = if ParamFlags::from_bits(*flags).param_array {
                        self.extract_type(*type_node)
                    } else {
                        self.declared_type_of(*name, *type_node)
                    };
                    if flags & 0x08 != 0 { VbaType::Array(Box::new(t)) } else { t }
                },
                flags: ParamFlags::from_bits(*flags),
                default: None, // filled in once every constant is known
                name_span: self.spans.get(id),
            },
            _ => BoundParam {
                sym_id:   0,
                vba_type: VbaType::Variant,
                flags:    ParamFlags::default(),
                default:  None,
                name_span: Span::DUMMY,
            },
        }
    }

    fn collect_type_decl(&self, sym_id: u32, member_nodes: &[NodeId], name_span: Span, is_public: bool) -> BoundTypeDecl {
        let members = member_nodes
            .iter()
            .filter_map(|&id| match self.arena.get(id) {
                ExprNode::DimItem { name, type_node, bounds, .. } => {
                    let shape = self.declared_shape(&[], *type_node, *bounds);
                    Some(BoundTypeMember {
                        sym_id: *name,
                        vba_type: {
                            let t = self.extract_type(*type_node);
                            if bounds.is_some() { as_array(t) } else { t }
                        },
                        fixed_string_len: shape.fixed_string_len,
                        array_dims: shape.array_dims,
                        array_bounds: shape.array_bounds,
                        unevaluated: shape.unevaluated,
                        name_span: self.spans.get(id),
                    })
                }
                _ => None,
            })
            .collect();
        BoundTypeDecl { sym_id, members, is_public, name_span }
    }

    fn collect_enum_decl(&mut self, sym_id: u32, member_nodes: &[NodeId], name_span: Span, is_public: bool) {
        let index = self.enum_decls.len();
        self.enum_decls.push(BoundEnumDecl { sym_id, members: Vec::new(), is_public, name_span });
        // A member without an expression takes the value after the one before
        // it, wrapping around at the ends of `Long`.
        let mut next = Some(0i32);
        for &id in member_nodes {
            let ExprNode::DimItem { name, init, .. } = self.arena.get(id) else { continue };
            let value = match init {
                Some(init) => self.enum_value(*init),
                None => next,
            };
            next = value.map(|v| v.wrapping_add(1));
            let member = BoundEnumMember {
                sym_id: *name,
                name: self.name_of(*name),
                value,
                name_span: self.spans.get(id),
            };
            self.enum_decls[index].members.push(member);
        }
    }

    /// Attempt to constant-fold an expression to i64.  Returns None if the
    /// expression is not a simple integer/long literal.
    fn eval_const_i64(&self, id: NodeId) -> Option<i64> {
        match self.arena.get(id) {
            ExprNode::Literal { lit } => match lit {
                crate::frontend::ast::AstLit::Int(n)  => Some(*n as i64),
                crate::frontend::ast::AstLit::Long(n) => Some(*n as i64),
                _ => None,
            },
            ExprNode::UnOp { op: crate::frontend::ast::UnOpKind::Neg, operand } => {
                self.eval_const_i64(*operand).map(|v| -v)
            }
            ExprNode::Paren { inner } => self.eval_const_i64(*inner),
            _ => None,
        }
    }

    /// The value of the constant declared with the expression `init`, which can
    /// use `locals` and the module's names.
    fn constant(&self, locals: &[BoundVar], init: NodeId, declared: Option<&VbaType>) -> Constant {
        self.with_constants(locals, Context::ConstValue, |names| names.value(init, declared))
    }

    /// The value of an `Enum` member written as the expression `init`.
    fn enum_value(&self, init: NodeId) -> Option<i32> {
        self.with_constants(&[], Context::Other, |names| names.whole(init))
    }

    fn with_constants<T>(
        &self,
        locals: &[BoundVar],
        context: Context,
        read: impl FnOnce(&Constants<'_>) -> T,
    ) -> T {
        let spelling = |sym| self.name_of(sym);
        read(&Constants {
            arena: self.arena,
            locals,
            module_vars: &self.module_vars,
            enums: &self.enum_decls,
            context,
            compare: self.option_compare,
            spelling: &spelling,
            project: self.project,
            own_names: &self.own_names,
        })
    }

    // ── Procedure body binding ────────────────────────────────────────────────

    fn bind_proc_body(&mut self, proc_idx: usize, body_id: NodeId) {
        // Collect local variables from the body first.
        let mut locals: Vec<BoundVar> = Vec::new();
        // A Function / Property Get exposes its own name as an implicit
        // return-value local at frame slot 0, typed as the return type. Injecting
        // it as local index 0 makes `F = …` / reads of `F` resolve as a normal
        // local (and the code generator allocates the return slot before the
        // user locals).
        let mut local_names: Vec<Option<TypeName>> = Vec::new();
        let (kind, ret_type, sym_id, name_span) = {
            let p = &self.procs[proc_idx];
            (p.kind, p.ret_type.clone(), p.sym_id, p.name_span)
        };
        if matches!(kind, ProcKind::Function | ProcKind::PropGet) {
            locals.push(BoundVar {
                sym_id,
                vba_type: ret_type,
                is_const: false,
                const_value: None,
                const_lit: None,
                fixed_string_len: None,
                array_dims: None,
                array_bounds: None,
                unevaluated: false,
                with_events: false,
                is_static: false,
                is_public: false,
                is_new: false,
                name_span,
            });
            local_names.push(self.decl_types.proc_rets.get(proc_idx).cloned().flatten());
        }
        self.proc_diag_mark = self.diagnostics.len();
        let own = locals.len();
        self.collect_locals(proc_idx, body_id, &mut locals, &mut local_names);
        if self.static_bodies.contains(&body_id.0) {
            // Every variable declared in a `Static` procedure is static; its result is not.
            for local in locals.iter_mut().skip(own).filter(|local| !local.is_const) {
                local.is_static = true;
            }
        }
        self.check_frame_size(&locals);
        if self.project.is_some() {
            let sems = locals
                .iter()
                .zip(&local_names)
                .map(|(l, n)| self.sem_of_declared(&l.vba_type, n.as_ref()))
                .collect();
            self.local_sem[proc_idx] = sems;
        }
        self.procs[proc_idx].locals = locals;

        // Bind all name references in the body. (`Optional` parameter defaults
        // are bound separately by the caller, since they live in the parameter
        // list rather than the body block.)
        self.bind_node(Some(proc_idx), body_id);
        if self.project.is_some() {
            self.infer_and_rebind(proc_idx, body_id);
        }
        self.check_hidden_slots(body_id);
    }

    /// Procedure-local object-type inference. For each local of type `Variant`
    /// or `Object` that is only ever set by `Set` statements and never stored
    /// into or passed by reference otherwise, the types assigned by those
    /// `Set`s are the local's type: one type is an inference, several are an
    /// ambiguity. The body is bound again with that knowledge, so member
    /// accesses on the local resolve (or are reported ambiguous).
    fn infer_and_rebind(&mut self, proc_idx: usize, body_id: NodeId) {
        let candidates = self.inference_candidates(proc_idx);
        if candidates.is_empty() {
            return;
        }
        let mut scan = InferenceScan::default();
        self.scan_for_inference(body_id, &candidates, &mut scan);
        let table = self.build_inference_table(&scan);
        if table.is_empty() {
            return;
        }
        // Forget everything the first pass recorded for this body and bind it
        // again with the inferred types in force.
        self.forget_body_state(body_id);
        self.diagnostics.truncate(self.proc_diag_mark);
        self.inference = table;
        self.bind_node(Some(proc_idx), body_id);
        self.inference.clear();
    }

    /// Candidates by lowercase name. The implicit return slot is excluded.
    fn inference_candidates(&self, proc_idx: usize) -> HashMap<String, usize> {
        let proc_name = self.name_of(self.procs[proc_idx].sym_id);
        let mut candidates: HashMap<String, usize> = HashMap::new();
        for (i, l) in self.procs[proc_idx].locals.iter().enumerate() {
            let n = self.name_of(l.sym_id);
            let loose = matches!(l.vba_type, VbaType::Variant | VbaType::Object);
            if loose && !l.is_const && n != proc_name {
                candidates.entry(n).or_insert(i);
            }
        }
        candidates
    }

    /// The inference (single or ambiguous) for each candidate local the scan
    /// shows is only ever set by `Set` statements of known object types.
    fn build_inference_table(&self, scan: &InferenceScan) -> HashMap<usize, Inference> {
        let mut table: HashMap<usize, Inference> = HashMap::new();
        for (&local, values) in &scan.sets {
            if scan.blocked.contains(&local) || values.is_empty() {
                continue;
            }
            // A value-typed `Let` is harmless; a `Let` of anything else may
            // copy an object in.
            let lets_unknown = scan.lets.get(&local).is_some_and(|vs| {
                vs.iter().any(|v| !matches!(self.sem_of_node(*v), SemType::Value(_)))
            });
            if lets_unknown {
                continue;
            }
            if let Some(entry) = self.inference_for_values(values) {
                table.insert(local, entry);
            }
        }
        table
    }

    /// The distinct object types of `values`; `None` when any value is not of
    /// a known object type or there are none.
    fn inference_for_values(&self, values: &[NodeId]) -> Option<Inference> {
        let mut types: Vec<SemType> = Vec::new();
        for v in values {
            match self.sem_of_node(*v) {
                t @ (SemType::Class { .. } | SemType::Lib { .. }) => {
                    if !types.contains(&t) {
                        types.push(t);
                    }
                }
                _ => return None,
            }
        }
        match types.len() {
            0 => None,
            1 => Some(Inference::Single(types.remove(0))),
            _ => Some(Inference::Ambiguous(types)),
        }
    }

    /// Drop every per-node result recorded for the nodes under `body_id`.
    fn forget_body_state(&mut self, body_id: NodeId) {
        let mut ids: Vec<u32> = Vec::new();
        self.collect_ids(body_id, &mut ids);
        for id in &ids {
            self.resolutions.remove(id);
            self.types.remove(id);
            self.builtins.remove(id);
            self.sem_types.remove(id);
            self.member_status.remove(id);
            self.callable.remove(id);
            self.class_member_slots.borrow_mut().remove(id);
        }
    }

    fn collect_ids(&self, id: NodeId, out: &mut Vec<u32>) {
        out.push(id.0);
        if let ExprNode::ForRange { loop_var, range, step } = self.arena.get(id) {
            for raw in [*loop_var, *range, *step] {
                if raw != 0 {
                    self.collect_ids(NodeId(raw), out);
                }
            }
            return;
        }
        let mut kids: Vec<NodeId> = Vec::new();
        self.arena.get(id).for_each_child(&mut |c| kids.push(c));
        for c in kids {
            self.collect_ids(c, out);
        }
    }

    /// Record, for every candidate local, the values `Set` into it and
    /// whether anything else could change what it holds.
    fn scan_for_inference(
        &self,
        id: NodeId,
        candidates: &HashMap<String, usize>,
        scan: &mut InferenceScan,
    ) {
        self.scan_node_effects(id, candidates, scan);
        let mut kids: Vec<NodeId> = Vec::new();
        self.arena.get(id).for_each_child(&mut |c| kids.push(c));
        for c in kids {
            self.scan_for_inference(c, candidates, scan);
        }
    }

    /// The candidate local `n` names, if it is a bare name of one.
    fn candidate_local(&self, n: NodeId, candidates: &HashMap<String, usize>) -> Option<usize> {
        match self.arena.get(n) {
            ExprNode::NameRef { sym, .. } => candidates.get(&self.name_of(*sym)).copied(),
            _ => None,
        }
    }

    /// `Set target = value`: record the value for a candidate target.
    fn scan_set_assign(
        &self,
        target: NodeId,
        value: NodeId,
        candidates: &HashMap<String, usize>,
        scan: &mut InferenceScan,
    ) {
        let Some(l) = self.candidate_local(target, candidates) else { return };
        // `Set x = Nothing` says nothing about the type.
        if !matches!(self.arena.get(value), ExprNode::Nothing) {
            scan.sets.entry(l).or_default().push(value);
        }
    }

    /// What the node itself (not its children) does to the candidate locals.
    fn scan_node_effects(
        &self,
        id: NodeId,
        candidates: &HashMap<String, usize>,
        scan: &mut InferenceScan,
    ) {
        match self.arena.get(id) {
            ExprNode::SetAssign { target, value } => {
                self.scan_set_assign(*target, *value, candidates, scan);
            }
            ExprNode::Assign { target, value } => {
                if let Some(l) = self.candidate_local(*target, candidates) {
                    scan.lets.entry(l).or_default().push(*value);
                }
            }
            ExprNode::ForEach { var, .. } => {
                if let Some(l) = self.candidate_local(*var, candidates) {
                    scan.blocked.insert(l);
                }
            }
            ExprNode::FileIoStmt { kind, args, .. } => {
                if matches!(kind, FileIoKind::Input | FileIoKind::LineInput | FileIoKind::Get) {
                    for l in args.iter().filter_map(|a| self.candidate_local(*a, candidates)) {
                        scan.blocked.insert(l);
                    }
                }
            }
            ExprNode::ReDimItem { base: None, name, .. } => {
                if let Some(l) = candidates.get(&self.name_of(*name)) {
                    scan.blocked.insert(*l);
                }
            }
            ExprNode::Call { func, args } | ExprNode::CallStmt { callee: func, args } => {
                self.scan_call_arguments(*func, *args, candidates, scan);
            }
            ExprNode::RaiseEvent { args, .. } => {
                self.scan_call_arguments(id, *args, candidates, scan);
            }
            _ => {}
        }
    }

    /// A candidate local handed to a procedure as a bare argument may be
    /// reassigned through the reference, unless the callee is a built-in or a
    /// procedure of this module whose parameter is `ByVal`.
    fn scan_call_arguments(
        &self,
        func: NodeId,
        args: NodeId,
        candidates: &HashMap<String, usize>,
        scan: &mut InferenceScan,
    ) {
        let ExprNode::ArgList { args } = self.arena.get(args) else { return };
        let callee_name = match self.arena.get(func) {
            ExprNode::NameRef { sym, .. } => Some(self.name_of(*sym)),
            _ => None,
        };
        let access = self.access_ctx.get(&func.0).copied().unwrap_or(Access::Get);
        let own = callee_name
            .as_ref()
            .and_then(|n| self.pick_proc(n, access, false))
            .map(|idx| &self.procs[idx]);
        let builtin = match (&callee_name, own) {
            (Some(n), None) => {
                is_builtin(n)
                    && !self.module_vars.iter().any(|v| self.name_of(v.sym_id) == *n)
            }
            _ => false,
        };
        for (i, a) in args.iter().enumerate() {
            let mut node = *a;
            let mut param = own.and_then(|p| p.params.get(i));
            if let ExprNode::NamedArg { name, value } = self.arena.get(node) {
                node = *value;
                let named = self.name_of(*name);
                param = own.and_then(|p| p.params.iter().find(|prm| self.name_of(prm.sym_id) == named));
            }
            let ExprNode::NameRef { sym, .. } = self.arena.get(node) else { continue };
            let Some(&l) = candidates.get(&self.name_of(*sym)) else { continue };
            let by_val = param.is_some_and(|prm| prm.flags.by_val);
            if !(builtin || by_val) {
                scan.blocked.insert(l);
            }
        }
    }

    /// Whether `name` is already a declaration visible to a `ReDim` in
    /// procedure `proc_idx`: a local collected so far, a parameter, the
    /// procedure's own name, a module-level variable, or (in a project) a
    /// public variable of another module.
    fn is_declared_for_redim(&self, proc_idx: usize, name: u32, collected: &[BoundVar]) -> bool {
        let text = self.name_of(name);
        if text.is_empty() {
            return true;
        }
        let same = |sym: u32| self.name_of(sym) == text;
        let proc = &self.procs[proc_idx];
        if collected.iter().any(|l| same(l.sym_id))
            || proc.params.iter().any(|p| same(p.sym_id))
            || same(proc.sym_id)
            || self.module_vars.iter().any(|v| same(v.sym_id))
        {
            return true;
        }
        match self.project {
            Some((project, module)) => matches!(
                project.lookup_global(module, &text),
                Some(MemberHit {
                    resolution: NameResolution::External { decl: ExternalDecl::Var(_), .. },
                    ..
                })
            ),
            None => false,
        }
    }

    /// Collect every `DimItem` in a procedure body subtree as a local variable.
    ///
    /// VB6 locals are procedure-scoped regardless of nesting (no block scope), so
    /// every `DimItem` anywhere under the body is a local. Descent goes through
    /// [`ExprNode::for_each_child`] — the same single source of truth the binder
    /// uses — so a local declared inside any statement form (even one added
    /// later) is collected, never silently resolved to the wrong scope. A proc
    /// body contains no nested procedure declarations, so a full descent is safe.
    /// The frame bytes a nonstatic local takes: 2 for Byte, Boolean and Integer, 4 for Long,
    /// Single, String, Object and a dynamic array, 8 for Double, Currency and Date, 16 for
    /// Variant, 2 per character of a fixed-length string of up to 64 characters and 4 for a
    /// longer one, whose text is elsewhere, and 24 plus 8 per dimension for a fixed-size array. `None` for a type whose size is not known.
    fn frame_bytes(local: &BoundVar) -> Option<usize> {
        if local.is_static || local.is_const {
            return Some(0);
        }
        Some(match &local.vba_type {
            VbaType::Array(_) => match local.array_dims {
                Some(dims) => 24 + 8 * dims as usize,
                None => 4,
            },
            VbaType::String => match local.fixed_string_len {
                Some(length) if length <= LONGEST_INLINE_STRING => 2 * length as usize,
                _ => 4,
            },
            VbaType::Byte | VbaType::Boolean | VbaType::Integer => 2,
            VbaType::Long | VbaType::Single | VbaType::Object => 4,
            VbaType::Double | VbaType::Currency | VbaType::Date => 8,
            VbaType::Variant => 16,
            _ => return None,
        })
    }

    /// Reports the local whose frame bytes take the procedure's frame past its limit. A
    /// procedure with a local of unknown size is not checked.
    fn check_frame_size(&mut self, locals: &[BoundVar]) {
        self.frame_bytes_used = None;
        let mut total = 0usize;
        for local in locals {
            let Some(bytes) = Self::frame_bytes(local) else { return };
            total += bytes;
            if total > MAX_FRAME_BYTES {
                self.diagnostics.push(ERR_TOO_MANY_LOCALS as u32, local.name_span);
                return;
            }
        }
        self.frame_bytes_used = Some(total);
    }

    /// The frame bytes of a loop variable or `Select Case` subject of this type, for the types
    /// whose size is known.
    fn scalar_frame_bytes(ty: &VbaType, loop_variable: bool) -> Option<usize> {
        match ty {
            VbaType::Integer => Some(2),
            VbaType::Long | VbaType::String => Some(4),
            VbaType::Single if loop_variable => Some(4),
            VbaType::Double | VbaType::Currency => Some(8),
            _ => None,
        }
    }

    /// The hidden slots of the statements of a procedure take frame space too: a `For` two
    /// copies of its variable's type (limit and step), a `For Each` and a `With` 4 bytes, a
    /// `Select Case` one copy of its subject's type. The statement that passes the limit is
    /// reported. A procedure with a statement of unknown size is not checked further.
    fn check_hidden_slots(&mut self, body_id: NodeId) {
        let Some(mut total) = self.frame_bytes_used else { return };
        // Source order: a node's children are visited before its later siblings.
        let order = self.preorder_nodes(body_id);
        // A call's `ParamArray` arguments are boxed in 16-byte temporaries, which later
        // statements reuse: only the largest call counts.
        let mut call_temps = self.largest_statement_temps(&order);
        for id in order {
            if let Some(temps) = self.param_array_temps(id) {
                if temps > call_temps.0 {
                    call_temps = (temps, Some(id));
                }
            }
            let hidden = match self.hidden_slot_bytes(id) {
                HiddenSlot::NotASlot => continue,
                HiddenSlot::Unknown => return,
                HiddenSlot::Bytes(bytes) => bytes,
            };
            total += hidden;
            if total > MAX_FRAME_BYTES {
                let span = self.spans.get(id);
                self.diagnostics.push(ERR_TOO_MANY_LOCALS as u32, span);
                return;
            }
        }
        if let (temps, Some(call)) = call_temps {
            if total + temps > MAX_FRAME_BYTES {
                let span = self.spans.get(call);
                self.diagnostics.push(ERR_TOO_MANY_LOCALS as u32, span);
            }
        }
    }

    /// Every node under `root` in source order.
    fn preorder_nodes(&self, root: NodeId) -> Vec<NodeId> {
        let mut stack = vec![root];
        let mut order: Vec<NodeId> = Vec::new();
        while let Some(id) = stack.pop() {
            order.push(id);
            let mut kids: Vec<NodeId> = Vec::new();
            self.arena.get(id).for_each_child(&mut |c| kids.push(c));
            stack.extend(kids.into_iter().rev());
        }
        order
    }

    /// The largest temporary space any one statement needs (and that statement).
    /// The result of every operation on a Variant is a 16-byte temporary, and all
    /// of one statement's are alive together.
    fn largest_statement_temps(&self, order: &[NodeId]) -> (usize, Option<NodeId>) {
        let mut call_temps: (usize, Option<NodeId>) = (0, None);
        for &id in order {
            let ExprNode::Block { stmts } = self.arena.get(id) else { continue };
            for &stmt in stmts {
                let temps = self.statement_temp_bytes(stmt);
                if temps > call_temps.0 {
                    call_temps = (temps, Some(stmt));
                }
            }
        }
        call_temps
    }

    /// Temporary bytes one statement needs: 16 per Variant operation result and
    /// 32 per boxed Integer literal argument or Boolean joined by `&`.
    fn statement_temp_bytes(&self, stmt: NodeId) -> usize {
        let mut count = 0usize;
        let mut booleans = 0usize;
        let mut walk = vec![stmt];
        while let Some(n) = walk.pop() {
            if matches!(self.arena.get(n), ExprNode::Block { .. }) {
                continue;
            }
            if matches!(self.arena.get(n), ExprNode::BinOp { .. })
                && self.types.get(&n.0) == Some(&VbaType::Variant)
            {
                count += 1;
            }
            booleans += self.boxed_int_literal_args(n);
            booleans += usize::from(self.cat_joins_boolean(n));
            self.arena.get(n).for_each_child(&mut |c| walk.push(c));
        }
        16 * count + 32 * booleans
    }

    /// The callee (a procedure of this module) and argument nodes of a call node.
    fn resolved_proc_call(&self, n: NodeId) -> Option<(usize, &Vec<NodeId>)> {
        let (ExprNode::CallStmt { callee: func, args } | ExprNode::Call { func, args }) =
            self.arena.get(n)
        else {
            return None;
        };
        match (self.resolutions.get(&func.0), self.arena.get(*args)) {
            (Some(NameResolution::Proc(callee)), ExprNode::ArgList { args }) => {
                Some((*callee, args))
            }
            _ => None,
        }
    }

    /// An Integer literal passed by reference to a Variant parameter is boxed in a
    /// 32-byte temporary; passed by value, or as a variable, it needs none. Counts
    /// those arguments of call node `n`.
    fn boxed_int_literal_args(&self, n: NodeId) -> usize {
        let Some((callee, args)) = self.resolved_proc_call(n) else { return 0 };
        self.procs[callee]
            .params
            .iter()
            .zip(args)
            .filter(|(param, arg)| {
                param.vba_type == VbaType::Variant
                    && !param.flags.by_val
                    && !param.flags.param_array
                    && matches!(
                        self.arena.get(**arg),
                        ExprNode::Literal { lit: crate::frontend::ast::AstLit::Int(_) }
                    )
            })
            .count()
    }

    /// A `&` that joins a Boolean converts it to text in a 32-byte temporary.
    fn cat_joins_boolean(&self, n: NodeId) -> bool {
        let ExprNode::BinOp { op: crate::frontend::ast::BinOpKind::Cat, lhs, rhs } =
            self.arena.get(n)
        else {
            return false;
        };
        self.is_boolean_operand(*lhs) || self.is_boolean_operand(*rhs)
    }

    /// Whether the operand (looking through parentheses) is of type Boolean.
    fn is_boolean_operand(&self, mut operand: NodeId) -> bool {
        loop {
            if self.types.get(&operand.0) == Some(&VbaType::Boolean) {
                return true;
            }
            match self.arena.get(operand) {
                ExprNode::Paren { inner } => operand = *inner,
                _ => return false,
            }
        }
    }

    /// The temporaries a call to a procedure with a `ParamArray` needs.
    fn param_array_temps(&self, id: NodeId) -> Option<usize> {
        let (callee, args) = self.resolved_proc_call(id)?;
        let params = &self.procs[callee].params;
        if params.last().is_some_and(|p| p.flags.param_array) {
            Some(16 * args.len().saturating_sub(params.len() - 1))
        } else {
            None
        }
    }

    /// The hidden frame bytes a statement node takes, if it is one that does.
    fn hidden_slot_bytes(&self, id: NodeId) -> HiddenSlot {
        let (ty_node, loop_variable, copies) = match self.arena.get(id) {
            ExprNode::For { var, .. } => (*var, true, 2),
            ExprNode::ForEach { .. } | ExprNode::With { .. } => {
                return HiddenSlot::Bytes(4);
            }
            ExprNode::SelectCase { subject, .. } => (*subject, false, 1),
            _ => return HiddenSlot::NotASlot,
        };
        let Some(ty) = self.types.get(&ty_node.0) else { return HiddenSlot::Unknown };
        match Self::scalar_frame_bytes(ty, loop_variable) {
            Some(bytes) => HiddenSlot::Bytes(copies * bytes),
            None => HiddenSlot::Unknown,
        }
    }

    fn collect_locals(
        &self,
        proc_idx: usize,
        id: NodeId,
        out: &mut Vec<BoundVar>,
        names: &mut Vec<Option<TypeName>>,
    ) {
        self.collect_redim_local(proc_idx, id, out, names);
        self.collect_dim_local(id, out, names);
        let mut kids: Vec<NodeId> = Vec::new();
        self.arena.get(id).for_each_child(&mut |c| kids.push(c));
        for c in kids {
            self.collect_locals(proc_idx, c, out, names);
        }
    }

    /// The number of dimensions of an array bounds list, if it has any.
    fn array_dims_of(&self, bounds: Option<NodeId>) -> Option<u16> {
        bounds.and_then(|b| match self.arena.get(b) {
            ExprNode::ArgList { args } if !args.is_empty() => Some(args.len() as u16),
            _ => None,
        })
    }

    /// The string length and array bounds a declaration spells out, which can use
    /// the constants declared before it: `locals` and those of the module.
    fn declared_shape(
        &self,
        locals: &[BoundVar],
        type_node: Option<NodeId>,
        bounds: Option<NodeId>,
    ) -> DeclaredShape {
        let whole = |node: NodeId| {
            self.with_constants(locals, Context::Other, |names| names.whole(node)).map(i64::from)
        };
        let mut shape = DeclaredShape::default();
        if let Some(ExprNode::StringType { fixed_len: Some(len) }) =
            type_node.map(|node| self.arena.get(node))
        {
            shape.fixed_string_len =
                whole(*len).and_then(|n| u16::try_from(n).ok());
            shape.unevaluated = shape.fixed_string_len.is_none();
        }
        shape.array_dims = self.array_dims_of(bounds);
        if let (Some(_), Some(ExprNode::ArgList { args })) =
            (shape.array_dims, bounds.map(|node| self.arena.get(node)))
        {
            shape.array_bounds = args
                .iter()
                .map(|&dimension| {
                    let (lower, upper) = match self.arena.get(dimension) {
                        ExprNode::RangeTo { lo, hi } => {
                            (whole(*lo)?, whole(*hi)?)
                        }
                        _ => (self.option_base, whole(dimension)?),
                    };
                    Some(ArrayBound { lower, upper })
                })
                .collect();
            shape.unevaluated |= shape.array_bounds.is_none();
        }
        shape
    }

    /// `ReDim a(n)` of a name that is not declared at procedure or module
    /// level declares a local dynamic array at that statement.
    fn collect_redim_local(
        &self,
        proc_idx: usize,
        id: NodeId,
        out: &mut Vec<BoundVar>,
        names: &mut Vec<Option<TypeName>>,
    ) {
        let ExprNode::ReDimItem { base: None, name, bounds, type_node, .. } = self.arena.get(id)
        else {
            return;
        };
        if self.is_declared_for_redim(proc_idx, *name, out) {
            return;
        }
        let elem = self.declared_type_of(*name, *type_node);
        // The bounds of a `ReDim` are run-time expressions; only their number
        // belongs to the declaration.
        out.push(BoundVar {
            sym_id: *name,
            vba_type: as_array(elem),
            is_const: false,
            const_value: None,
            const_lit: None,
            fixed_string_len: None,
            array_dims: self.array_dims_of(*bounds),
            array_bounds: None,
            unevaluated: false,
            with_events: false,
            is_static: false,
            is_public: false,
            is_new: false,
            name_span: self.spans.get(id),
        });
        names.push(self.type_name_of(*type_node));
    }

    /// A `Dim`/`Static`/`Const` item declares a local at that statement.
    fn collect_dim_local(
        &self,
        id: NodeId,
        out: &mut Vec<BoundVar>,
        names: &mut Vec<Option<TypeName>>,
    ) {
        let ExprNode::DimItem { name, is_const, is_static, is_new, type_node, bounds, init, .. } =
            self.arena.get(id)
        else {
            return;
        };
        let declared = type_node.map(|_| self.extract_type(*type_node));
        let constant = match init {
            Some(value) if *is_const => self.constant(out, *value, declared.as_ref()),
            _ => Default::default(),
        };
        let t = match constant.vba_type {
            Some(ty) => ty,
            None if *is_const && type_node.is_none() => VbaType::Variant,
            None => self.declared_type_of(*name, *type_node),
        };
        let vba_type = if bounds.is_some() { as_array(t) } else { t };
        let const_value = constant.number;
        let const_lit = constant.literal;
        let shape = self.declared_shape(out, *type_node, *bounds);
        out.push(BoundVar {
            sym_id: *name, vba_type,
            is_const: *is_const, const_value, const_lit,
            fixed_string_len: shape.fixed_string_len,
            array_dims: shape.array_dims,
            array_bounds: shape.array_bounds,
            unevaluated: shape.unevaluated,
            with_events: false,
            is_static: *is_static, is_public: false, is_new: *is_new,
            name_span: self.spans.get(id),
        });
        names.push(self.type_name_of(*type_node));
    }

    // ── Name-binding / type-annotation walker ─────────────────────────────────
    //
    // Traversal and analysis are deliberately separated:
    //
    //   * `bind_node` is the *only* place recursion happens. It descends into a
    //     node's children through [`ExprNode::for_each_child`] — the single,
    //     derive-generated source of truth for child edges — so no child can be
    //     silently skipped (a field added to a node is traversed automatically).
    //   * `bind_local` does only *node-local* work (resolve a name, compute a
    //     type) and never recurses.
    //
    // The descent is post-order: every child is fully bound before its parent's
    // `bind_local` runs, so type/resolution computations that read child results
    // (e.g. `Call` return type, `BinOp` operand types) see them ready.

    fn bind_node(&mut self, scope: Option<usize>, id: NodeId) {
        // A type name is not a value use: its qualified tail is never bound as
        // a variable.
        if let ExprNode::UserType { name, child } = self.arena.get(id) {
            let (name, child) = (*name, *child);
            if self.project.is_some() {
                self.resolve_type_position(id, name, child);
            }
            return;
        }
        // ForRange stores its sub-nodes as raw u32 (not NodeId), so the derive-generated
        // for_each_child doesn't visit them. Descend manually before bind_local.
        if let ExprNode::ForRange { loop_var, range, step } = self.arena.get(id) {
            let (lv, r, s) = (*loop_var, *range, *step);
            self.bind_node(scope, NodeId(lv));
            self.bind_node(scope, NodeId(r));
            if s != 0 { self.bind_node(scope, NodeId(s)); }
            self.bind_local(scope, id);
            return;
        }
        if self.project.is_some() {
            // `With obj`: the object is bound first, then it is the base of
            // every leading-dot member in the body.
            if let ExprNode::With { obj, body } = self.arena.get(id) {
                let (obj, body) = (*obj, *body);
                self.bind_node(scope, obj);
                let sem = self.sem_of_node(obj);
                self.with_stack.push(sem);
                self.with_depth += 1;
                self.bind_node(scope, body);
                self.with_depth -= 1;
                self.with_stack.pop();
                self.bind_local(scope, id);
                return;
            }
        } else if let ExprNode::With { obj, body } = self.arena.get(id) {
            let (obj, body) = (*obj, *body);
            self.bind_node(scope, obj);
            self.with_depth += 1;
            self.bind_node(scope, body);
            self.with_depth -= 1;
            self.bind_local(scope, id);
            return;
        }
        self.mark_assignment_targets(id);
        let mut kids: Vec<NodeId> = Vec::new();
        self.arena.get(id).for_each_child(&mut |c| kids.push(c));
        for c in kids {
            self.bind_node(scope, c);
        }
        self.bind_local(scope, id);
    }

    /// Record, before the children of an assigning statement are bound, which
    /// accessor each assigned member needs: `Let` for a value assignment,
    /// `Set` for `Set … =`. Only the outermost member of a target is marked
    /// (`a.b.c = 1` assigns `c`; `a` and `b` are read), and an indexed
    /// property target (`o.Item(1) = x`) marks the member being indexed.
    fn mark_assignment_targets(&mut self, id: NodeId) {
        for (target, access) in self.assignment_targets(id) {
            let mut node = target;
            if let ExprNode::Call { func, .. } = self.arena.get(node) {
                node = *func;
            }
            if matches!(
                self.arena.get(node),
                ExprNode::MemberAccess { .. } | ExprNode::NameRef { .. }
            ) {
                self.access_ctx.insert(node.0, access);
                if self.stores_into_variable(id) {
                    self.variable_required.insert(node.0);
                }
            }
        }
    }

    /// The targets a statement assigns, with the accessor each needs.
    fn assignment_targets(&self, id: NodeId) -> Vec<(NodeId, Access)> {
        let mut mark: Vec<(NodeId, Access)> = Vec::new();
        match self.arena.get(id) {
            ExprNode::Assign { target, .. } | ExprNode::RangeAssign { target, .. } => {
                mark.push((*target, Access::Let));
            }
            ExprNode::SetAssign { target, .. } => mark.push((*target, Access::Set)),
            ExprNode::MidAssign { args, .. } => {
                if let ExprNode::ArgList { args } = self.arena.get(*args) {
                    mark.extend(args.first().map(|first| (*first, Access::Let)));
                }
            }
            ExprNode::For { var, .. } | ExprNode::ForEach { var, .. } => {
                mark.push((*var, Access::Let));
            }
            ExprNode::FileIoStmt { kind, args, .. } => match kind {
                FileIoKind::Input | FileIoKind::LineInput => {
                    mark.extend(args.iter().map(|a| (*a, Access::Let)));
                }
                FileIoKind::Get => {
                    mark.extend(args.last().map(|last| (*last, Access::Let)));
                }
                _ => {}
            },
            _ => {}
        }
        mark
    }

    /// Node-local binding for `id`, assuming its children are already bound.
    /// Performs name resolution and type annotation only — no recursion.
    /// `scope` is `None` at module level, `Some(proc_idx)` inside a procedure.
    fn bind_local(&mut self, scope: Option<usize>, id: NodeId) {
        match self.arena.get(id) {
            ExprNode::Literal { lit } => {
                let t = lit_type(lit);
                self.types.insert(id.0, t);
            }
            ExprNode::Me | ExprNode::Nothing => self.bind_me_or_nothing(id),
            ExprNode::WithContext => self.bind_with_context(id),
            // Name reference — the core of the binder.
            ExprNode::NameRef { sym, suffix } => self.bind_name_ref(scope, id, *sym, *suffix),
            ExprNode::Paren { inner } => self.bind_paren(id, *inner),
            ExprNode::BinOp { op, lhs, rhs } => {
                let t = binop_type(
                    *op,
                    self.types.get(&lhs.0).unwrap_or(&VbaType::Variant),
                    self.types.get(&rhs.0).unwrap_or(&VbaType::Variant),
                );
                self.types.insert(id.0, t);
            }
            ExprNode::UnOp { op, operand } => {
                let t = self.types.get(&operand.0).cloned().unwrap_or_default();
                let t = super::operators::unary_type(*op, &t);
                self.types.insert(id.0, t);
            }
            ExprNode::Block { stmts } => {
                // A bare name that is a procedure is a call with no arguments.
                for st in stmts.clone() {
                    self.check_call_argument_nodes(st, Vec::new());
                }
            }
            ExprNode::Assign { value, .. } => {
                let value = *value;
                self.check_call_argument_nodes(value, Vec::new());
            }
            ExprNode::CallStmt { callee, args } => {
                let (callee, args) = (*callee, *args);
                self.call_of_own_name(callee);
                self.check_call_arguments(callee, args);
            }
            ExprNode::Call { func, args } => self.bind_call(id, *func, *args),
            ExprNode::MemberAccess { base, member, bang, .. } => {
                self.bind_member_access(id, *base, *member, *bang);
            }
            ExprNode::ReDimItem { base, name, .. } => self.bind_redim_item(scope, id, *base, *name),
            // A function pointer is a Long-sized address in VB6.
            ExprNode::AddressOf { .. } => {
                self.types.insert(id.0, VbaType::Long);
            }
            ExprNode::TypeOf { .. } => {
                self.types.insert(id.0, VbaType::Boolean);
            }
            ExprNode::New { type_spec } => self.bind_new(id, *type_spec),
            ExprNode::RangeTo { .. } | ExprNode::Generic { .. } => {
                self.types.insert(id.0, VbaType::Variant);
            }
            ExprNode::Implements { library, name } => self.bind_implements(id, *library, *name),
            ExprNode::Attribute { target, name, values } => {
                let (target, name, first) = (*target, *name, values.first().copied());
                self.record_attribute(target, name, first);
            }
            ExprNode::ForEach { var, collection, .. } => self.check_for_each(*var, *collection),
            ExprNode::CaseBlock { test, .. } => self.check_case_block(*test),
            ExprNode::RaiseEvent { name, qualifier, .. } => {
                self.check_raise_event(id, *name, *qualifier);
            }
            ExprNode::Erase { vars } => {
                for v in vars.clone() {
                    self.check_array_operand(v);
                }
            }
            ExprNode::ArgList { args } => self.check_named_arguments(args),

            // Everything else carries no node-local type/resolution work; its
            // children (if any) were already bound by the generic descent.
            _ => {}
        }
    }

    /// `Me` and `Nothing` are Objects; `Me` also has the module's own type.
    fn bind_me_or_nothing(&mut self, id: NodeId) {
        self.types.insert(id.0, VbaType::Object);
        if let (Some((project, module)), ExprNode::Me) = (self.project, self.arena.get(id)) {
            self.sem_types.insert(id.0, project.self_type(module));
        }
    }

    /// A leading-dot reference needs an enclosing `With`; its type is the
    /// `With` object's.
    fn bind_with_context(&mut self, id: NodeId) {
        if self.with_depth == 0 {
            let span = self.spans.get(id);
            self.diagnostics.push(ERR_INVALID_OR_UNQUALIFIED_REFERENCE as u32, span);
        }
        if self.project.is_some() {
            let sem = self.with_stack.last().cloned().unwrap_or(SemType::Unresolved);
            self.sem_types.insert(id.0, sem);
        }
    }

    /// A parenthesised expression has its operand's type.
    fn bind_paren(&mut self, id: NodeId, inner: NodeId) {
        let t = self.types.get(&inner.0).cloned().unwrap_or_default();
        self.types.insert(id.0, t);
        if self.project.is_some() {
            let sem = self.sem_of_node(inner);
            self.sem_types.insert(id.0, sem);
        }
    }

    /// `New T` has the type `T`.
    fn bind_new(&mut self, id: NodeId, type_spec: NodeId) {
        let t = self.extract_type(Some(type_spec));
        self.types.insert(id.0, t);
        if self.project.is_some() {
            let sem = self.sem_of_type_node(Some(type_spec));
            self.sem_types.insert(id.0, sem);
        }
    }

    /// `Implements X` resolves `X` to a type declaration.
    fn bind_implements(&mut self, id: NodeId, library: Option<u32>, name: u32) {
        let Some((project, module)) = self.project else { return };
        let tn = TypeName {
            qualifier: library.map(|l| self.name_of(l)),
            name: self.name_of(name),
        };
        let res = project.resolve_type_decl(module, &tn);
        if res != NameResolution::Unresolved {
            self.resolutions.insert(id.0, res);
        }
    }

    /// Resolve and type a name reference, and check assignments to it.
    fn bind_name_ref(
        &mut self,
        scope: Option<usize>,
        id: NodeId,
        sym_id: u32,
        suffix: crate::frontend::token::TypeSuffix,
    ) {
        let dollar = suffix == crate::frontend::token::TypeSuffix::String;
        let (res, sem) = self.resolve_name_ref(scope, id, sym_id, dollar);
        let ty = self.name_ref_type(scope, &res, sem.as_ref(), sym_id);
        self.check_name_ref_assignment(scope, id, &res);
        self.resolutions.insert(id.0, res);
        self.types.insert(id.0, ty);
        if let Some(sem) = sem {
            self.sem_types.insert(id.0, sem);
        }
    }

    /// The resolution of a name reference, with its semantic type in a project.
    fn resolve_name_ref(
        &mut self,
        scope: Option<usize>,
        id: NodeId,
        sym_id: u32,
        dollar: bool,
    ) -> (NameResolution, Option<SemType>) {
        let access = self.access_ctx.get(&id.0).copied().unwrap_or(Access::Get);
        if self.project.is_none() {
            return (self.resolve(scope, sym_id, access), None);
        }
        let (res, mut sem, params) = self.resolve_in_project(scope, sym_id, access, dollar);
        if let Some(arity) = params {
            self.callable.insert(id.0, arity);
        }
        self.apply_local_inference(id, &res, access, &mut sem);
        (res, Some(sem))
    }

    /// A `Variant`/`Object` local with an inferred type: a read takes that
    /// type, or is reported ambiguous when several were assigned.
    fn apply_local_inference(
        &mut self,
        id: NodeId,
        res: &NameResolution,
        access: Access,
        sem: &mut SemType,
    ) {
        let NameResolution::Local { local_idx, .. } = res else { return };
        if access != Access::Get {
            return;
        }
        match self.inference.get(local_idx) {
            Some(Inference::Single(t)) => {
                *sem = t.clone();
                self.inferred_nodes.insert(id.0);
            }
            Some(Inference::Ambiguous(cands)) => {
                let names = cands.iter().map(|c| self.type_name_of_sem(c)).collect();
                self.ambiguous_nodes.insert(id.0, names);
            }
            None => {}
        }
    }

    /// The plain type of a resolved name reference.
    fn name_ref_type(
        &self,
        scope: Option<usize>,
        res: &NameResolution,
        sem: Option<&SemType>,
        sym_id: u32,
    ) -> VbaType {
        let mut ty = self.type_of_resolution(scope, res);
        if let Some(SemType::Value(v)) = sem {
            ty = v.clone();
        }
        // An undeclared name has the type of its first letter; declarations already do.
        if ty == VbaType::Variant && *res == NameResolution::Unresolved {
            ty = self.type_by_letter(sym_id);
        }
        ty
    }

    /// A constant, an enum member, or a read-only property is not assignable.
    fn check_name_ref_assignment(&mut self, scope: Option<usize>, id: NodeId, res: &NameResolution) {
        let access = self.access_ctx.get(&id.0).copied().unwrap_or(Access::Get);
        // Where a variable is required, anything else is that error.
        if matches!(access, Access::Get) || self.variable_required.contains(&id.0) {
            return;
        }
        if self.names_a_constant(res) && !self.used_before_declared(id, res) {
            let span = self.spans.get(id);
            self.diagnostics.push(ERR_ASSIGNMENT_TO_CONSTANT as u32, span);
        }
        // A property with only a `Get` accessor cannot be assigned
        // (outside its own body, where the name is the return value).
        if let NameResolution::Proc(pi) = res {
            if self.procs[*pi].kind == ProcKind::PropGet
                && scope != Some(*pi)
                && !self.has_property_writer(*pi)
            {
                let span = self.spans.get(id);
                self.diagnostics.push(ERR_READ_ONLY_PROPERTY as u32, span);
            }
        }
    }

    /// Check a call's arguments and type its result.
    /// Inside a `Function` or `Property Get` its name is the result variable,
    /// except where it is called: there it is the procedure itself.
    fn call_of_own_name(&mut self, func: NodeId) {
        if let Some(&NameResolution::Local { proc_idx, local_idx: 0 }) =
            self.resolutions.get(&func.0)
        {
            let has_result = self
                .procs
                .get(proc_idx)
                .is_some_and(|p| matches!(p.kind, ProcKind::Function | ProcKind::PropGet));
            if has_result {
                // An assignment to a property with arguments calls its `Let` or `Set`.
                let access = self.access_ctx.get(&func.0).copied().unwrap_or(Access::Get);
                let name = self.name_of(self.procs[proc_idx].sym_id);
                let called = match access {
                    Access::Get => proc_idx,
                    Access::Let | Access::Set => self.pick_proc(&name, access, false).unwrap_or(proc_idx),
                };
                self.resolutions.insert(func.0, NameResolution::Proc(called));
            }
        }
    }

    fn bind_call(&mut self, id: NodeId, func: NodeId, args: NodeId) {
        self.call_of_own_name(func);
        self.check_call_arguments(func, args);
        // Indexing an array variable gives an element of it; with no
        // indices the name stands for the whole array.
        let element = match (self.types.get(&func.0), self.resolutions.get(&func.0)) {
            (_, Some(NameResolution::Proc(_))) => None,
            (Some(VbaType::Array(element)), _) => Some((**element).clone()),
            _ => None,
        };
        let indexed = matches!(self.arena.get(args), ExprNode::ArgList { args } if !args.is_empty());
        let procedure = matches!(
            self.resolutions.get(&func.0),
            Some(NameResolution::External { decl: ExternalDecl::Proc(_), .. })
        );
        let ret = match element {
            Some(element) if indexed => element,
            Some(element) if !procedure => VbaType::Array(Box::new(element)),
            _ => self.call_return_type(id, func),
        };
        if self.project.is_some() {
            let sem = self.call_sem(id, &ret);
            self.sem_types.insert(id.0, sem);
            if self.inferred_nodes.contains(&func.0) {
                self.inferred_nodes.insert(id.0);
            }
        }
        self.types.insert(id.0, ret);
    }

    /// Return type: the resolution of `func` if it names a proc; a
    /// type-conversion intrinsic returns (and is classified as) its
    /// target type.
    fn call_return_type(&mut self, id: NodeId, func: NodeId) -> VbaType {
        // A procedure of another module, by name or `Module.name`: the
        // result type is the one its own module declares.
        if let Some(NameResolution::External { decl: ExternalDecl::Proc(_), .. }) =
            self.resolutions.get(&func.0)
        {
            return match self.sem_types.get(&func.0) {
                Some(SemType::Value(ty)) => ty.clone(),
                _ => VbaType::Variant,
            };
        }
        let ExprNode::NameRef { sym, .. } = self.arena.get(func) else {
            return VbaType::Variant;
        };
        let sym = *sym;
        let dollar = matches!(
            self.arena.get(func),
            ExprNode::NameRef { suffix: crate::frontend::token::TypeSuffix::String, .. }
        );
        match self.resolutions.get(&func.0).cloned() {
            Some(NameResolution::Proc(pi)) => {
                self.procs.get(pi).map(|p| p.ret_type.clone()).unwrap_or_default()
            }
            Some(NameResolution::Builtin) => self.builtin_call_type(id, sym, dollar),
            _ => VbaType::Variant,
        }
    }

    /// The argument nodes of the call node `id`.
    fn call_arg_nodes(&self, id: NodeId) -> Option<&Vec<NodeId>> {
        let ExprNode::Call { args, .. } = self.arena.get(id) else { return None };
        match self.arena.get(*args) {
            ExprNode::ArgList { args } => Some(args),
            _ => None,
        }
    }

    /// Type of the call's first argument (already typed bottom-up), for
    /// intrinsics whose result follows it.
    fn call_first_arg_type(&self, id: NodeId) -> Option<VbaType> {
        let a = self.call_arg_nodes(id)?.first()?;
        self.types.get(&a.0).cloned()
    }

    /// Classify a call to a built-in function and give its result type.
    fn builtin_call_type(&mut self, id: NodeId, sym: u32, dollar: bool) -> VbaType {
        let mut name = self.name_of(sym).to_ascii_lowercase();
        // `Mid$` and `String$` are single words; in `Chr$` the `$` is a suffix.
        let dollar = dollar || name.ends_with('$');
        if name.ends_with('$') {
            name.pop();
        }
        let arg_count = self.call_arg_nodes(id).map_or(0, |a| a.len());
        if name == "lbound" || name == "ubound" {
            return VbaType::Long;
        }
        if let Some(t) = conversion_intrinsic_type(&name) {
            self.builtins.insert(id.0, BuiltinCall::Convert(t.clone()));
            return t;
        }
        if let Some(k) = unary_intrinsic(&name) {
            self.builtins.insert(id.0, BuiltinCall::Unary(k));
            return match k {
                UnaryIntrinsic::Len => VbaType::Long,
                UnaryIntrinsic::Sgn => VbaType::Integer,
                // Abs/Int/Fix return their argument type, a `Boolean` as an
                // `Integer` and a `String` as a `Double`.
                _ => match self.call_first_arg_type(id).unwrap_or(VbaType::Variant) {
                    VbaType::Boolean => VbaType::Integer,
                    VbaType::String => VbaType::Double,
                    other => other,
                },
            };
        }
        if let Some((a, r)) = runtime_numeric_intrinsic(&name, self.call_first_arg_type(id)) {
            self.builtins.insert(id.0, BuiltinCall::RuntimeNumeric { arg: a, ret: r.clone() });
            return r;
        }
        if let Some(args) = runtime_string_intrinsic(&name, arg_count, dollar) {
            return if dollar {
                self.builtins.insert(id.0, BuiltinCall::RuntimeString { args });
                VbaType::String
            } else {
                self.builtins.insert(id.0, BuiltinCall::RuntimeVariant { args });
                VbaType::Variant
            };
        }
        if name == "instr" && (arg_count == 2 || arg_count == 3) {
            self.builtins.insert(id.0, BuiltinCall::Instr { three_arg: arg_count == 3 });
            return VbaType::Long;
        }
        VbaType::Variant
    }

    /// Resolve a member access, and give it its type.
    fn bind_member_access(&mut self, id: NodeId, base_id: NodeId, member_sym: u32, bang: bool) {
        let access = self.access_ctx.get(&id.0).copied().unwrap_or(Access::Get);
        if self.project.is_some() {
            self.resolve_member_site(id, base_id, member_sym, bang, access);
        } else if !bang && matches!(self.arena.get(base_id), ExprNode::Me) {
            if let Some(res) = self.resolve_me_member(member_sym, access) {
                self.resolutions.insert(id.0, res);
            }
        }
        // `Module.name` and `Project.name` have the type the module declares.
        let qualified = matches!(
            self.resolutions.get(&base_id.0),
            Some(NameResolution::Module(_) | NameResolution::Project)
        );
        // A field of another module's record, and a member of an enumeration,
        // are known only to the project; so is a constant of a library.
        let field = matches!(
            self.resolutions.get(&id.0),
            Some(NameResolution::External {
                decl: ExternalDecl::TypeMember { .. } | ExternalDecl::EnumMember { .. },
                ..
            })
        ) || self.is_library_constant(id);
        let ty = match self.sem_types.get(&id.0) {
            Some(SemType::Value(ty)) if qualified || field => ty.clone(),
            _ => self.resolve_member_type(id, base_id, member_sym),
        };
        self.types.insert(id.0, ty);
    }

    /// Whether the member access `id` names a constant of a library.
    fn is_library_constant(&self, id: NodeId) -> bool {
        let Some(member @ NameResolution::LibraryMember { .. }) = self.resolutions.get(&id.0) else {
            return false;
        };
        self.project.is_some_and(|(project, _)| project.constant(member).is_some())
    }

    /// `ReDim` of a name or of a member of an object (project binding only).
    fn bind_redim_item(&mut self, scope: Option<usize>, id: NodeId, base: Option<NodeId>, name: u32) {
        if self.project.is_none() {
            return;
        }
        match base {
            // `ReDim a(n)`: a use of the array variable.
            None => self.bind_redim_array_use(scope, id, name),
            // `ReDim o.Items(n)`: a member of the base object.
            Some(b) => self.resolve_member_site(id, b, name, false, Access::Let),
        }
    }

    fn bind_redim_array_use(&mut self, scope: Option<usize>, id: NodeId, name: u32) {
        let (res, sem, _) = self.resolve_in_project(scope, name, Access::Let, false);
        // The `ReDim` that declares the array is the declaration, not a use of it.
        let declares = matches!(
            (&res, scope),
            (NameResolution::Local { proc_idx, local_idx }, Some(_))
                if self.procs[*proc_idx].locals[*local_idx].name_span == self.spans.get(id)
        );
        if !declares {
            self.check_redim_target(id, &res);
            if res != NameResolution::Unresolved {
                self.resolutions.insert(id.0, res);
            }
        }
        self.sem_types.insert(id.0, sem);
    }

    /// A constant cannot be re-dimensioned, nor a variable that is not an array.
    fn check_redim_target(&mut self, id: NodeId, res: &NameResolution) {
        let code = if self.names_a_constant(res) {
            ERR_INVALID_REDIM
        } else if self.is_scalar_variable(res) {
            ERR_EXPECTED_ARRAY
        } else {
            return;
        };
        let span = self.spans.get(id);
        self.diagnostics.push(code as u32, span);
    }

    /// `For Each` needs an array or collection source and a Variant/Object
    /// (or array element) variable.
    fn check_for_each(&mut self, var: NodeId, collection: NodeId) {
        if self.needs_a_variable(var) {
            return;
        }
        let var_ty = self.types.get(&var.0).cloned().unwrap_or_default();
        let src_ty = self.types.get(&collection.0).cloned().unwrap_or_default();
        if self.is_scalar_variable_node(var, &var_ty) {
            let code = if matches!(src_ty, VbaType::Array(_)) {
                ERR_FOR_EACH_ARRAY_VARIABLE
            } else {
                ERR_FOR_EACH_VARIABLE_TYPE
            };
            let span = self.spans.get(var);
            self.diagnostics.push(code as u32, span);
        } else if is_scalar_type(&src_ty) {
            let span = self.spans.get(collection);
            self.diagnostics.push(ERR_FOR_EACH_SOURCE as u32, span);
        }
    }

    /// Whether `var` is a name of a scalar-typed local, parameter or module variable.
    fn is_scalar_variable_node(&self, var: NodeId, var_ty: &VbaType) -> bool {
        matches!(self.arena.get(var), ExprNode::NameRef { .. })
            && is_scalar_type(var_ty)
            && self.resolutions.get(&var.0).is_some_and(|r| {
                matches!(
                    r,
                    NameResolution::Local { .. }
                        | NameResolution::Param { .. }
                        | NameResolution::ModuleVar(_)
                )
            })
    }

    /// A `Case lo To hi` whose bounds are reversed has no values.
    fn check_case_block(&mut self, test: NodeId) {
        let items = match self.arena.get(test) {
            ExprNode::ArgList { args } => args.clone(),
            _ => Vec::new(),
        };
        for item in items {
            let ExprNode::RangeTo { lo, hi } = self.arena.get(item) else { continue };
            if let (Some(a), Some(b)) = (self.eval_const_i64(*lo), self.eval_const_i64(*hi)) {
                if a > b {
                    let span = self.spans.get(item);
                    self.diagnostics.push(ERR_RANGE_HAS_NO_VALUES as u32, span);
                }
            }
        }
    }

    /// `RaiseEvent` of an event this module does not declare.
    fn check_raise_event(&mut self, id: NodeId, name: u32, qualifier: Option<NodeId>) {
        let lower = self.name_of(name).to_ascii_lowercase();
        // A qualified event belongs to the qualifier, not to this module.
        if qualifier.is_none() && !self.event_names.contains(&lower) {
            let span = self.spans.get(id);
            self.diagnostics.push(ERR_EVENT_NOT_FOUND as u32, span);
        }
    }

    /// A named argument may be given once.
    fn check_named_arguments(&mut self, args: &[NodeId]) {
        let mut seen: Vec<u32> = Vec::new();
        for &a in args {
            let ExprNode::NamedArg { name, .. } = self.arena.get(a) else { continue };
            if seen.contains(name) {
                let span = self.spans.get(a);
                self.diagnostics.push(ERR_NAMED_ARGUMENT_ALREADY_SPECIFIED as u32, span);
            } else {
                seen.push(*name);
            }
        }
    }

    /// Record the module facts a metadata line carries: the module name, the
    /// default-instance and global-namespace flags, and the default member.
    fn record_attribute(&mut self, target: Option<u32>, name: u32, first: Option<NodeId>) {
        let lit = first.and_then(|v| match self.arena.get(v) {
            ExprNode::Literal { lit } => Some(lit.clone()),
            _ => None,
        });
        use crate::frontend::ast::AstLit;
        match (self.name_of(name).as_str(), target, lit) {
            ("vb_name", None, Some(AstLit::Str(s))) => self.vb_name = Some(s.to_string()),
            ("vb_predeclaredid", None, Some(AstLit::Bool(b))) => self.predeclared_id = b,
            ("vb_globalnamespace", None, Some(AstLit::Bool(b))) => self.global_namespace = b,
            ("vb_usermemid" | "vb_varusermemid", Some(t), Some(AstLit::Int(0) | AstLit::Long(0))) => {
                let member = self.name_of(t);
                if !member.is_empty() {
                    self.default_member = Some(member);
                }
            }
            _ => {}
        }
    }

    // ── Name resolution ───────────────────────────────────────────────────────

    /// Resolve `sym_id` in `scope` (`None` = module scope, used for module-level
    /// declaration expressions such as array bounds and `Const`/enum values).
    fn resolve(&self, scope: Option<usize>, sym_id: u32, access: Access) -> NameResolution {
        let name = self.name_of(sym_id);
        if name.is_empty() {
            return NameResolution::Unresolved;
        }

        // Scope chain, innermost first. Each step returns `Some` on a hit; the
        // first hit wins, matching VB6's lookup order.
        self.resolve_in_proc(scope, &name, access)
            .or_else(|| self.resolve_module_var(&name))
            .or_else(|| self.pick_proc(&name, access, false).map(NameResolution::Proc))
            .or_else(|| self.resolve_enum_member(&name))
            .or_else(|| self.resolve_builtin(&name))
            .unwrap_or(NameResolution::Unresolved)
    }

    /// Procedure scope: locals, parameters, then the return variable (the proc's
    /// own name). `None` at module scope, which has no enclosing procedure.
    fn resolve_in_proc(&self, scope: Option<usize>, name: &str, access: Access) -> Option<NameResolution> {
        let proc_idx = scope?;
        let proc = &self.procs[proc_idx];

        // 1. Local variables (innermost scope first)
        for (li, local) in proc.locals.iter().enumerate() {
            if self.name_of(local.sym_id) == name {
                return Some(NameResolution::Local { proc_idx, local_idx: li });
            }
        }

        // 2. Parameters
        for (pi, param) in proc.params.iter().enumerate() {
            if self.name_of(param.sym_id) == name {
                return Some(NameResolution::Param { proc_idx, param_idx: pi });
            }
        }

        // 3. The procedure's own name; of a property, the accessor the use needs.
        if self.name_of(proc.sym_id) == name {
            return self.pick_proc(name, access, false).map(NameResolution::Proc);
        }

        None
    }

    /// 4. Module-level variables.
    fn resolve_module_var(&self, name: &str) -> Option<NameResolution> {
        self.module_vars
            .iter()
            .position(|var| self.name_of(var.sym_id) == name)
            .map(NameResolution::ModuleVar)
    }

    /// `Me.member`: a member of this module's own public interface (public or
    /// Friend variables and procedures). Private members are not reachable
    /// through `Me`.
    fn resolve_me_member(&self, member_sym: u32, access: Access) -> Option<NameResolution> {
        let name = self.name_of(member_sym);
        if name.is_empty() {
            return None;
        }
        self.module_vars
            .iter()
            .position(|v| v.is_public && self.name_of(v.sym_id) == name)
            .map(NameResolution::ModuleVar)
            .or_else(|| self.pick_proc(&name, access, true).map(NameResolution::Proc))
    }

    /// The procedure named `name` that serves `access`: among the accessors of
    /// a property, `Get` for a read, `Let` / `Set` for an assignment. A
    /// `Function` or `Sub` serves a read. With no accessor of the wanted kind,
    /// the first declaration of that name is returned, so a bare use still
    /// resolves; `public_only` restricts to public / Friend members.
    fn pick_proc(&self, name: &str, access: Access, public_only: bool) -> Option<usize> {
        let named: Vec<usize> = self
            .procs
            .iter()
            .enumerate()
            .filter(|(_, p)| (!public_only || p.is_public) && self.name_of(p.sym_id) == name)
            .map(|(i, _)| i)
            .collect();
        let wanted = |k: ProcKind| match access {
            Access::Get => matches!(k, ProcKind::Sub | ProcKind::Function | ProcKind::PropGet),
            Access::Let => k == ProcKind::PropLet,
            Access::Set => k == ProcKind::PropSet,
        };
        named
            .iter()
            .copied()
            .find(|&i| wanted(self.procs[i].kind))
            .or_else(|| named.first().copied())
    }

    /// 6. Enum members.
    fn resolve_enum_member(&self, name: &str) -> Option<NameResolution> {
        for (ei, e) in self.enum_decls.iter().enumerate() {
            for (mi, m) in e.members.iter().enumerate() {
                if self.name_of(m.sym_id) == name {
                    return Some(NameResolution::EnumMember { enum_idx: ei, member_idx: mi });
                }
            }
        }
        None
    }

    /// 7. Known built-ins.
    fn resolve_builtin(&self, name: &str) -> Option<NameResolution> {
        is_builtin(name).then_some(NameResolution::Builtin)
    }

    // ── Project-mode typing and resolution ────────────────────────────────────

    /// Static type of a declared type: `vba_type` is the declared `VbaType`,
    /// `name` the named type behind it (if any).
    fn sem_of_declared(&self, vba_type: &VbaType, name: Option<&TypeName>) -> SemType {
        match vba_type {
            VbaType::Array(inner) => SemType::Array(Box::new(self.sem_of_declared(inner, name))),
            VbaType::Variant | VbaType::Object | VbaType::Any => SemType::LateBound,
            VbaType::UserDefined(sym) => match (self.project, name) {
                (Some((project, module)), Some(tn)) => project.sem_of_type_name(module, tn),
                _ => SemType::Unknown(self.name_of(*sym)),
            },
            other => SemType::Value(other.clone()),
        }
    }

    /// Static type named by a type-spec node (`New T`, `TypeOf … Is T`).
    fn sem_of_type_node(&self, type_node: Option<NodeId>) -> SemType {
        let ty = self.extract_type(type_node);
        let name = self.type_name_of(type_node);
        self.sem_of_declared(&ty, name.as_ref())
    }

    /// Record what a type name in a declaration (`As Foo`, `As Proj.Foo`,
    /// `New Foo`) refers to, so that the type's uses are references: the
    /// `UserType` node (spanning the first name) takes the type, or the
    /// qualifier when qualified, and the qualified tail takes the type.
    fn resolve_type_position(&mut self, id: NodeId, name_sym: u32, child: Option<NodeId>) {
        let Some((project, module)) = self.project else { return };
        let first = self.name_of(name_sym);
        if first.is_empty() {
            return;
        }
        let tail = child.and_then(|c| match self.arena.get(c) {
            ExprNode::NameRef { sym, .. } => Some((c, self.name_of(*sym))),
            _ => None,
        });
        match tail {
            Some((tail_id, last)) => {
                let q = project.resolve_qualifier(module, &first);
                if q != NameResolution::Unresolved {
                    self.resolutions.insert(id.0, q);
                }
                if !last.is_empty() {
                    let tn = TypeName { qualifier: Some(first), name: last };
                    let r = project.resolve_type_decl(module, &tn);
                    if let Some(ExprNode::NameRef { sym, .. }) = child.map(|c| self.arena.get(c)) {
                        self.record_project_type(*sym, &r);
                    }
                    if r != NameResolution::Unresolved {
                        self.resolutions.insert(tail_id.0, r);
                    }
                }
            }
            None => {
                let r = project.resolve_type_decl(module, &TypeName { qualifier: None, name: first });
                self.record_project_type(name_sym, &r);
                if r != NameResolution::Unresolved {
                    self.resolutions.insert(id.0, r);
                }
            }
        }
    }

    /// Note which declaration the type name `sym` stands for. A name written
    /// for two different declarations (`A.T` and `B.T`) stands for neither.
    fn record_project_type(&mut self, sym: u32, resolution: &NameResolution) {
        let NameResolution::External { module, decl } = *resolution else { return };
        let entry = self.project_types.entry(sym).or_insert(Some((module, decl)));
        if *entry != Some((module, decl)) {
            *entry = None;
        }
    }

    /// Compute the static type of every module-level declaration, once the
    /// module's declarations are collected.
    fn compute_declaration_types(&mut self) {
        let var_sem = self
            .module_vars
            .iter()
            .enumerate()
            .map(|(i, v)| {
                self.sem_of_declared(&v.vba_type, self.decl_types.module_vars.get(i).and_then(|n| n.as_ref()))
            })
            .collect();
        let ret_sem = self
            .procs
            .iter()
            .enumerate()
            .map(|(i, p)| {
                self.sem_of_declared(&p.ret_type, self.decl_types.proc_rets.get(i).and_then(|n| n.as_ref()))
            })
            .collect();
        let param_sem = self
            .procs
            .iter()
            .enumerate()
            .map(|(i, p)| {
                p.params
                    .iter()
                    .enumerate()
                    .map(|(j, prm)| {
                        let name = self.param_names.get(i).and_then(|n| n.get(j)).and_then(|n| n.as_ref());
                        self.sem_of_declared(&prm.vba_type, name)
                    })
                    .collect()
            })
            .collect();
        self.var_sem = var_sem;
        self.ret_sem = ret_sem;
        self.param_sem = param_sem;
        self.local_sem = vec![Vec::new(); self.procs.len()];
    }

    /// The static type recorded for `id`, falling back to the value type the
    /// untyped table carries (literals, operators).
    fn sem_of_node(&self, id: NodeId) -> SemType {
        if let Some(sem) = self.sem_types.get(&id.0) {
            return sem.clone();
        }
        match self.types.get(&id.0) {
            Some(VbaType::Variant | VbaType::Object | VbaType::Any) | None => SemType::LateBound,
            Some(VbaType::UserDefined(_)) => SemType::Unresolved,
            Some(VbaType::Array(_)) => SemType::Unresolved,
            Some(other) => SemType::Value(other.clone()),
        }
    }

    /// Resolve a bare name in project mode. Returns the resolution, the static
    /// type of the name and, when it is a procedure, its parameter count.
    ///
    /// Scope chain, innermost first: locals, parameters, the procedure's own
    /// name, module variables, procedures, the module's own scope (controls),
    /// enum members, enum names, project-wide names, then built-ins.
    fn resolve_in_project(
        &self,
        scope: Option<usize>,
        sym_id: u32,
        access: Access,
        dollar: bool,
    ) -> (NameResolution, SemType, Option<Arity>) {
        let unresolved = (NameResolution::Unresolved, SemType::Unresolved, None);
        let name = self.name_of(sym_id);
        let Some((project, module)) = self.project else { return unresolved };
        if name.is_empty() {
            return unresolved;
        }
        scope
            .and_then(|proc_idx| self.resolve_in_proc_scope(proc_idx, &name, access))
            .or_else(|| self.resolve_module_var_sem(&name))
            .or_else(|| self.resolve_proc_sem(&name, access))
            .or_else(|| {
                project
                    .lookup_module_scope(module, &name, access)
                    .map(|hit| (hit.resolution, hit.sem, hit.callable))
            })
            .or_else(|| {
                self.resolve_enum_member(&name)
                    .map(|res| (res, SemType::Value(VbaType::Long), None))
            })
            .or_else(|| self.resolve_enum_name(module, &name))
            // `Left$(…)` is the `String` form of `Left`.
            .or_else(|| {
                dollar
                    .then(|| project.lookup_global(module, &format!("{name}$")))
                    .flatten()
                    .map(|hit| (hit.resolution, hit.sem, hit.callable))
            })
            .or_else(|| {
                project
                    .lookup_global(module, &name)
                    .map(|hit| (hit.resolution, hit.sem, hit.callable))
            })
            .or_else(|| {
                is_builtin(&name).then(|| {
                    (NameResolution::Builtin, SemType::LibraryNotLoaded("VBA".to_string()), None)
                })
            })
            .unwrap_or(unresolved)
    }

    /// Procedure scope in project mode: locals, parameters, then the
    /// procedure's own name (the return variable).
    fn resolve_in_proc_scope(
        &self,
        proc_idx: usize,
        name: &str,
        access: Access,
    ) -> Option<(NameResolution, SemType, Option<Arity>)> {
        let proc = &self.procs[proc_idx];
        if let Some(li) = proc.locals.iter().position(|l| self.name_of(l.sym_id) == name) {
            let sem = self.local_sem[proc_idx].get(li).cloned().unwrap_or(SemType::LateBound);
            return Some((NameResolution::Local { proc_idx, local_idx: li }, sem, None));
        }
        if let Some(pi) = proc.params.iter().position(|p| self.name_of(p.sym_id) == name) {
            let sem = self.param_sem[proc_idx].get(pi).cloned().unwrap_or(SemType::LateBound);
            return Some((NameResolution::Param { proc_idx, param_idx: pi }, sem, None));
        }
        if self.name_of(proc.sym_id) == name {
            return self.resolve_proc_sem(name, access);
        }
        None
    }

    /// A module-level variable of this module, with its static type.
    fn resolve_module_var_sem(
        &self,
        name: &str,
    ) -> Option<(NameResolution, SemType, Option<Arity>)> {
        let vi = self.module_vars.iter().position(|v| self.name_of(v.sym_id) == name)?;
        Some((NameResolution::ModuleVar(vi), self.var_sem[vi].clone(), None))
    }

    /// A procedure of this module, with its result type and parameter count.
    fn resolve_proc_sem(
        &self,
        name: &str,
        access: Access,
    ) -> Option<(NameResolution, SemType, Option<Arity>)> {
        let pi = self.pick_proc(name, access, false)?;
        let arity = Arity::Known(self.procs[pi].params.len());
        Some((NameResolution::Proc(pi), self.ret_sem[pi].clone(), Some(arity)))
    }

    /// The name of an enum declared in this module, used as a qualifier.
    fn resolve_enum_name(
        &self,
        module: usize,
        name: &str,
    ) -> Option<(NameResolution, SemType, Option<Arity>)> {
        let idx = self.enum_decls.iter().position(|e| self.name_of(e.sym_id) == name)?;
        Some((
            NameResolution::External { module, decl: ExternalDecl::Enum(idx) },
            SemType::Namespace(Qualifier::Enum { module, idx }),
            None,
        ))
    }

    /// Resolve `base.member` (or `base!member`, or `ReDim base.member(…)`) at
    /// `site`: record the declaration it names, its static type, and a status
    /// that accounts for the site either way. Reports "Method or data member
    /// not found" when the base's class is known and has no such member.
    fn resolve_member_site(
        &mut self,
        site: NodeId,
        base: NodeId,
        member_sym: u32,
        bang: bool,
        access: Access,
    ) {
        if self.project.is_none() {
            return;
        }
        let name = self.name_of(member_sym);
        let base_sem = self.sem_of_node(base);
        let base_inferred = self.inferred_nodes.contains(&base.0);
        let ambiguous = self.ambiguous_nodes.get(&base.0).cloned();
        let (status, result) = if let (false, Some(cands)) = (bang, ambiguous) {
            (MemberStatus::Ambiguous(cands), SemType::LateBound)
        } else if bang {
            (MemberStatus::Bang, SemType::LateBound)
        } else if name.is_empty() {
            (MemberStatus::BaseUnresolved, SemType::Unresolved)
        } else {
            self.member_status_of_base(site, base_sem, &name, access, base_inferred)
        };
        self.member_status.insert(site.0, status);
        self.sem_types.insert(site.0, result);
    }

    /// The status of a named member access on a base of static type `base_sem`,
    /// with the member's static type.
    fn member_status_of_base(
        &mut self,
        site: NodeId,
        base_sem: SemType,
        name: &str,
        access: Access,
        base_inferred: bool,
    ) -> (MemberStatus, SemType) {
        match base_sem {
            SemType::LateBound => (MemberStatus::LateBound, SemType::LateBound),
            SemType::Unresolved => (MemberStatus::BaseUnresolved, SemType::Unresolved),
            // A member of a value whose type is not in the project is a
            // value of unknown type for the same reason, so a chain
            // reports where the knowledge ran out.
            SemType::Unknown(n) => (MemberStatus::UnknownType(n.clone()), SemType::Unknown(n)),
            SemType::LibraryNotLoaded(n) => {
                (MemberStatus::LibraryNotLoaded(n.clone()), SemType::LibraryNotLoaded(n))
            }
            SemType::Value(_) | SemType::Array(_) => {
                (MemberStatus::NotAnObject, SemType::Unresolved)
            }
            ref ty @ (SemType::Udt { .. }
            | SemType::Class { .. }
            | SemType::Lib { .. }
            | SemType::Namespace(_)) => self.lookup_member_site(site, ty, name, access, base_inferred),
        }
    }

    /// Look the member up in the project and record what the site resolves to.
    fn lookup_member_site(
        &mut self,
        site: NodeId,
        ty: &SemType,
        name: &str,
        access: Access,
        base_inferred: bool,
    ) -> (MemberStatus, SemType) {
        let Some((project, module)) = self.project else {
            return (MemberStatus::BaseUnresolved, SemType::Unresolved);
        };
        match project.lookup_member(module, ty, name, access) {
            MemberLookup::Found(MemberHit { resolution, sem, callable }) => {
                if let Some(arity) = callable {
                    self.callable.insert(site.0, arity);
                }
                self.resolutions.insert(site.0, resolution);
                if base_inferred {
                    self.inferred_nodes.insert(site.0);
                    (MemberStatus::Inferred, sem)
                } else {
                    (MemberStatus::Resolved, sem)
                }
            }
            MemberLookup::NoSuchMember => {
                let span = self.spans.get(site);
                self.diagnostics.push(ERR_METHOD_OR_DATA_MEMBER_NOT_FOUND as u32, span);
                (MemberStatus::NoSuchMember, SemType::Unresolved)
            }
            MemberLookup::MissingAccessor(a) => (MemberStatus::MissingAccessor(a), SemType::Unresolved),
            MemberLookup::LibraryNotLoaded(n) => {
                (MemberStatus::LibraryNotLoaded(n), SemType::Unresolved)
            }
            MemberLookup::LateBound => (MemberStatus::LateBound, SemType::LateBound),
        }
    }

    /// How the project writes the type `ty`.
    fn type_name_of_sem(&self, ty: &SemType) -> String {
        match self.project {
            Some((project, _)) => project.type_name(ty),
            None => String::new(),
        }
    }

    /// Static type of the call or index expression `id`. `builtin_ret` is the
    /// value type already derived for a built-in callee.
    fn call_sem(&self, id: NodeId, builtin_ret: &VbaType) -> SemType {
        let ExprNode::Call { func, args } = self.arena.get(id) else { return SemType::Unresolved };
        let arg_count = match self.arena.get(*args) {
            ExprNode::ArgList { args } => args.len(),
            _ => 0,
        };
        if matches!(self.resolutions.get(&func.0), Some(NameResolution::Builtin)) {
            return match builtin_ret {
                VbaType::Variant | VbaType::Object | VbaType::Any => SemType::LateBound,
                other => SemType::Value(other.clone()),
            };
        }
        let callee = self.sem_of_node(*func);
        match self.callable.get(&func.0) {
            // A procedure: the call's value is its declared result. A
            // procedure without parameters that returns an array (or an
            // object with a default member) is indexed by the arguments.
            Some(Arity::Known(0)) if arg_count > 0 => self.index_sem(callee, arg_count),
            Some(_) => callee,
            None => self.index_sem(callee, arg_count),
        }
    }

    /// The value of indexing `callee` with `arg_count` arguments: an array's
    /// element, or what the object's default member gives.
    fn index_sem(&self, callee: SemType, arg_count: usize) -> SemType {
        match callee {
            SemType::Array(elem) => *elem,
            other => self.default_member_sem(&other, arg_count),
        }
    }

    /// The value of calling or indexing a value of type `ty` through its
    /// default member.
    fn default_member_sem(&self, ty: &SemType, arg_count: usize) -> SemType {
        if self.project.is_none() {
            return SemType::Unresolved;
        }
        match ty {
            SemType::Class { .. } | SemType::Lib { .. } => self.default_member_chain(ty, arg_count),
            // Indexing or calling a value of a type outside the project
            // yields a value of that same unknown kind.
            SemType::LateBound | SemType::Unknown(_) | SemType::LibraryNotLoaded(_) => ty.clone(),
            _ => SemType::Unresolved,
        }
    }

    /// `rs(0)` is `rs.Fields(0)`: when the default member takes no arguments, the
    /// arguments index the object it returns, through that object's default member.
    fn default_member_chain(&self, ty: &SemType, arg_count: usize) -> SemType {
        let Some((project, module)) = self.project else { return SemType::Unresolved };
        let mut current = ty.clone();
        let mut result = SemType::Unresolved;
        for _ in 0..4 {
            let Some(hit) = project.default_member(module, &current) else {
                return result;
            };
            result = hit.sem.clone();
            let takes_no_arguments = matches!(hit.callable, Some(Arity::Known(0)));
            if arg_count == 0 || !takes_no_arguments
                || !matches!(result, SemType::Class { .. } | SemType::Lib { .. })
            {
                break;
            }
            current = result.clone();
        }
        result
    }

    /// Whether `res` names a declared constant or an enum member.
    /// Check the arguments of a call to a `Sub` or `Function` of this module
    /// against its parameter list: too many positional arguments, a required
    /// parameter left without an argument, or a named argument that names no
    /// parameter.
    fn check_call_arguments(&mut self, func: NodeId, args: NodeId) {
        let arg_nodes = match self.arena.get(args) {
            ExprNode::ArgList { args } => args.clone(),
            _ => return,
        };
        self.check_call_argument_nodes(func, arg_nodes);
    }

    fn check_call_argument_nodes(&mut self, func: NodeId, arg_nodes: Vec<NodeId>) {
        let Some(pi) = self.checked_callee(func) else { return };
        let params = self.procs[pi].params.clone();
        let has_param_array = params.last().is_some_and(|p| p.flags.param_array);
        let slots = if has_param_array { params.len() - 1 } else { params.len() };
        let call_span = self.spans.get(func);
        let mut errors: Vec<(u16, Span)> = Vec::new();
        let (positional_filled, named) =
            self.scan_call_args(&arg_nodes, &params[..slots], &mut errors);
        errors.extend(self.arity_error(
            pi,
            &params[..slots],
            has_param_array,
            &positional_filled,
            &named,
            call_span,
        ));
        for (code, span) in errors {
            self.diagnostics.push(code as u32, span);
        }
    }

    /// The `Sub` or `Function` of this module a call target names, if its
    /// arguments are to be checked.
    fn checked_callee(&self, func: NodeId) -> Option<usize> {
        if !matches!(self.arena.get(func), ExprNode::NameRef { .. }) {
            return None;
        }
        let Some(NameResolution::Proc(pi)) = self.resolutions.get(&func.0).cloned() else {
            return None;
        };
        matches!(self.procs[pi].kind, ProcKind::Sub | ProcKind::Function).then_some(pi)
    }

    /// Walk the arguments: whether each positional one is filled, the names of
    /// the named ones, and an error for each named argument no parameter has.
    fn scan_call_args(
        &self,
        arg_nodes: &[NodeId],
        slot_params: &[BoundParam],
        errors: &mut Vec<(u16, Span)>,
    ) -> (Vec<bool>, Vec<String>) {
        let mut positional_filled: Vec<bool> = Vec::new();
        let mut named: Vec<String> = Vec::new();
        for &a in arg_nodes {
            match self.arena.get(a) {
                ExprNode::NamedArg { name, .. } => {
                    let wanted = self.name_of(*name).to_ascii_lowercase();
                    let known = slot_params
                        .iter()
                        .any(|p| self.name_of(p.sym_id).to_ascii_lowercase() == wanted);
                    if !known {
                        errors.push((ERR_NAMED_ARGUMENT_NOT_FOUND, self.spans.get(a)));
                    }
                    named.push(wanted);
                }
                ExprNode::MissingArg => positional_filled.push(false),
                _ => positional_filled.push(true),
            }
        }
        (positional_filled, named)
    }

    /// The argument-count error of a call, if any: too many positional
    /// arguments, or a required parameter left without an argument.
    fn arity_error(
        &self,
        pi: usize,
        slot_params: &[BoundParam],
        has_param_array: bool,
        positional_filled: &[bool],
        named: &[String],
        call_span: Span,
    ) -> Option<(u16, Span)> {
        // The extra arguments of a function that returns an object, a
        // Variant or an array index its result (`Items("k")`), so only a Sub
        // or a function with a scalar result has a fixed argument count.
        let result_takes_arguments = self.procs[pi].kind == ProcKind::Function
            && matches!(
                self.procs[pi].ret_type,
                VbaType::Variant | VbaType::Object | VbaType::Array(_) | VbaType::UserDefined(_)
            );
        if positional_filled.len() > slot_params.len() && !has_param_array {
            return (!result_takes_arguments).then_some((ERR_WRONG_NUMBER_OF_ARGUMENTS, call_span));
        }
        let missing = slot_params.iter().enumerate().any(|(i, p)| {
            !p.flags.optional
                && !positional_filled.get(i).copied().unwrap_or(false)
                && !named.contains(&self.name_of(p.sym_id).to_ascii_lowercase())
        });
        missing.then_some((ERR_ARGUMENT_NOT_OPTIONAL, call_span))
    }

    /// True when the property whose `Get` is procedure `pi` also has a `Let`
    /// or `Set` accessor.
    fn has_property_writer(&self, pi: usize) -> bool {
        let name = self.name_of(self.procs[pi].sym_id);
        self.procs.iter().any(|p| {
            matches!(p.kind, ProcKind::PropLet | ProcKind::PropSet) && self.name_of(p.sym_id) == name
        })
    }

    /// `Erase` / `ReDim` need an array: report a plain name whose declared
    /// type is a scalar (a `Variant` may hold an array, so it is accepted).
    fn check_array_operand(&mut self, id: NodeId) {
        if !matches!(self.arena.get(id), ExprNode::NameRef { .. }) {
            return;
        }
        let Some(res) = self.resolutions.get(&id.0).cloned() else { return };
        if self.is_scalar_variable(&res) {
            let span = self.spans.get(id);
            self.diagnostics.push(ERR_EXPECTED_ARRAY as u32, span);
        }
    }

    /// True when `res` is a variable or parameter declared with a type that
    /// can never hold an array.
    fn is_scalar_variable(&self, res: &NameResolution) -> bool {
        match res {
            NameResolution::Local { .. } | NameResolution::Param { .. } | NameResolution::ModuleVar(_) => {
                !matches!(self.type_of_resolution(None, res), VbaType::Variant | VbaType::Array(_))
            }
            _ => false,
        }
    }

    fn names_a_constant(&self, res: &NameResolution) -> bool {
        match res {
            NameResolution::Local { proc_idx, local_idx } => self
                .procs
                .get(*proc_idx)
                .and_then(|p| p.locals.get(*local_idx))
                .is_some_and(|v| v.is_const),
            NameResolution::ModuleVar(vi) => {
                self.module_vars.get(*vi).is_some_and(|v| v.is_const)
            }
            NameResolution::EnumMember { .. } => true,
            _ => false,
        }
    }

    fn type_of_resolution(&self, _scope: Option<usize>, res: &NameResolution) -> VbaType {
        match res {
            NameResolution::Local { proc_idx: pi, local_idx: li } => {
                self.procs.get(*pi)
                    .and_then(|p| p.locals.get(*li))
                    .map(|v| v.vba_type.clone())
                    .unwrap_or_default()
            }
            NameResolution::Param { proc_idx: pi, param_idx: pi2 } => {
                self.procs.get(*pi)
                    .and_then(|p| p.params.get(*pi2))
                    .map(|param| param.vba_type.clone())
                    .unwrap_or_default()
            }
            NameResolution::ModuleVar(vi) => {
                self.module_vars.get(*vi)
                    .map(|v| v.vba_type.clone())
                    .unwrap_or_default()
            }
            NameResolution::Proc(pi) => {
                self.procs.get(*pi)
                    .map(|p| p.ret_type.clone())
                    .unwrap_or_default()
            }
            NameResolution::EnumMember { .. } => VbaType::Long,
            // `External` is produced only by the project-level cross-module pass,
            // never by single-module bind; its type is computed there.
            NameResolution::Builtin
            | NameResolution::External { .. }
            | NameResolution::Module(_)
            | NameResolution::Project
            | NameResolution::Library(_)
            | NameResolution::LibraryType { .. }
            | NameResolution::LibraryMember { .. }
            | NameResolution::Unresolved => VbaType::Variant,
        }
    }

    /// Resolve the type of `base.member_sym` by looking up the UDT whose sym_id
    /// matches `base`'s resolved type. Returns `Variant` when the type or member
    /// is unknown (e.g. the base is `Object`, or the type isn't a local UDT).
    ///
    /// As a side effect, when `base` is a known external class instance, also
    /// resolves this access SITE's (`node_id`'s) vtable dispatch slots into
    /// `class_member_slots` — see `BoundModule::class_member_slots`.
    fn resolve_member_type(&self, node_id: NodeId, base: NodeId, member_sym: u32) -> VbaType {
        let base_ty = self.types.get(&base.0).unwrap_or(&VbaType::Variant);
        let VbaType::UserDefined(type_sym) = base_ty else {
            return VbaType::Variant;
        };
        let member_name = self.name_of(member_sym);
        if member_name.is_empty() {
            return VbaType::Variant;
        }
        // Find the UDT declaration in this module whose name matches.
        if let Some(decl) = self.type_decls.iter().find(|d| d.sym_id == *type_sym) {
            return decl
                .members
                .iter()
                .find(|mem| self.name_of(mem.sym_id) == member_name)
                .map_or(VbaType::Variant, |mem| mem.vba_type.clone());
        }
        self.external_member_type(node_id, *type_sym, &member_name)
    }

    /// Not a same-module UDT — try a known external class (Dim o As New
    /// ClassName; o.Field), matched by name text (cross-module, so sym_ids
    /// aren't comparable — see `bind_with_classes`).
    fn external_member_type(&self, node_id: NodeId, type_sym: u32, member_name: &str) -> VbaType {
        let type_name = self.name_of(type_sym);
        let Some(class) = self.known_classes.get(&type_name) else {
            return VbaType::Variant;
        };
        if let Some(resolved) = resolve_class_member_slots(class, member_name) {
            self.class_member_slots
                .borrow_mut()
                .insert(node_id.0, resolved);
        }
        class
            .members
            .iter()
            .find_map(|member| class_member_type(member, member_name))
            .unwrap_or(VbaType::Variant)
    }
}

/// The type a class member of the given name gives when accessed.
fn class_member_type(member: &ClassMemberSlot, member_name: &str) -> Option<VbaType> {
    match member {
        ClassMemberSlot::Field { name, vba_type, .. }
        | ClassMemberSlot::PropertyAccessor { name, vba_type, .. }
            if name.eq_ignore_ascii_case(member_name) =>
        {
            Some(vba_type.clone())
        }
        ClassMemberSlot::Method { name, ret_type, .. } if name.eq_ignore_ascii_case(member_name) => {
            Some(ret_type.clone().unwrap_or(VbaType::Variant))
        }
        _ => None,
    }
}

/// The class vtable's fixed IDispatch prefix width: 7 standard COM methods
/// (QueryInterface, AddRef, Release, GetTypeInfoCount, GetTypeInfo,
/// GetIDsOfNames, Invoke) × 4 bytes. A class's first member's own dispatch
/// slots start here: it is the base of the first member's slots.
const IDISPATCH_PREFIX: u16 = 0x1c;

/// Resolve `member_name`'s vtable dispatch slots within `class`, by walking
/// `class.members` in declaration order and assigning each entry its slot
/// width at stride 4 from the base `0x1c` (see `ExternalClass::members`'s
/// ordering invariant): a scalar field takes a Get and a Let slot, an
/// object-typed field additionally a Set slot, a single property accessor or
/// a `Sub`/`Function` one slot each; non-exposed (`Private`) members are not
/// in the list and consume no slot. This closed form reproduces the VB6
/// compiler's `0x0d <slot>` operands. Returns `None` if no member of that name
/// exists.
fn resolve_class_member_slots(
    class: &ExternalClass,
    member_name: &str,
) -> Option<ResolvedClassMember> {
    let mut next = IDISPATCH_PREFIX;
    let mut out = ResolvedClassMember {
        get_slot: None,
        let_slot: None,
        set_slot: None,
        method_slot: None,
        method_ret_type: None,
        method_params: Vec::new(),
        is_property: false,
    };
    let mut found = false;
    for member in &class.members {
        found |= assign_member_slots(&mut out, &mut next, member, member_name);
    }
    found.then_some(out)
}

/// The next vtable slot, at stride 4.
fn take_slot(next: &mut u16) -> u16 {
    let slot = *next;
    *next += 4;
    slot
}

/// Give `member` its slots from `next`; when it is the member named
/// `member_name`, record them in `out`. Returns whether it is that member.
fn assign_member_slots(
    out: &mut ResolvedClassMember,
    next: &mut u16,
    member: &ClassMemberSlot,
    member_name: &str,
) -> bool {
    match member {
        ClassMemberSlot::Field { name, is_object, .. } => {
            let g = take_slot(next);
            let l = take_slot(next);
            let s = is_object.then(|| take_slot(next));
            if !name.eq_ignore_ascii_case(member_name) {
                return false;
            }
            out.get_slot = Some(g);
            out.let_slot = Some(l);
            out.set_slot = s;
            out.is_property = false;
            true
        }
        ClassMemberSlot::PropertyAccessor { name, kind, .. } => {
            let slot = take_slot(next);
            if !name.eq_ignore_ascii_case(member_name) {
                return false;
            }
            match kind {
                AccessorKind::Get => out.get_slot = Some(slot),
                AccessorKind::Let => out.let_slot = Some(slot),
                AccessorKind::Set => out.set_slot = Some(slot),
            }
            out.is_property = true;
            true
        }
        ClassMemberSlot::Method { name, ret_type, params } => {
            let slot = take_slot(next);
            if !name.eq_ignore_ascii_case(member_name) {
                return false;
            }
            out.method_slot = Some(slot);
            out.method_ret_type = ret_type.clone();
            out.method_params = params.clone();
            true
        }
    }
}

// ── Type inference helpers ────────────────────────────────────────────────────

/// The frame space a statement's hidden slots take.
enum HiddenSlot {
    /// The node has no hidden slot.
    NotASlot,
    /// The slot's size is not known.
    Unknown,
    Bytes(usize),
}

/// Whether adding accessor kind `bit` to the kinds already `seen` for a name
/// is a duplicate (bit3 = Sub/Function, bits 0-2 = Property Get/Let/Set).
fn accessor_clash(seen: u8, bit: u8) -> bool {
    const NON_PROPERTY: u8 = 0b1000;
    const PROPERTY_MASK: u8 = 0b0111;
    if seen & bit != 0 {
        return true;
    }
    if bit == NON_PROPERTY {
        seen & PROPERTY_MASK != 0
    } else {
        seen & NON_PROPERTY != 0
    }
}

/// `t` as the type of a declaration with array bounds: an array of `t`, unless
/// the declared type is already an array (`Dim a(3) As Long()` is one array).
/// True for the intrinsic value types that can never be an object or array.
fn is_scalar_type(t: &VbaType) -> bool {
    matches!(
        t,
        VbaType::Integer
            | VbaType::Long
            | VbaType::Single
            | VbaType::Double
            | VbaType::Currency
            | VbaType::Date
            | VbaType::String
            | VbaType::Boolean
            | VbaType::Decimal
            | VbaType::Byte
    )
}

fn as_array(t: VbaType) -> VbaType {
    match t {
        VbaType::Array(_) => t,
        other => VbaType::Array(Box::new(other)),
    }
}

fn lit_type(lit: &crate::frontend::ast::AstLit) -> VbaType {
    use crate::frontend::ast::AstLit::*;
    match lit {
        Int(_)      => VbaType::Integer,
        Long(_)     => VbaType::Long,
        Single(_)   => VbaType::Single,
        Double(_)   => VbaType::Double,
        Currency(_) => VbaType::Currency,
        Str(_)      => VbaType::String,
        Date(_)     => VbaType::Date,
        Bool(_)     => VbaType::Boolean,
        Empty       => VbaType::Variant,
        Null        => VbaType::Variant,
    }
}

/// Target type of a conversion function.
fn conversion_intrinsic_type(name_lower: &str) -> Option<VbaType> {
    Some(match name_lower {
        "cint" => VbaType::Integer,
        "clng" => VbaType::Long,
        "cbyte" => VbaType::Byte,
        "csng" => VbaType::Single,
        "cdbl" => VbaType::Double,
        "ccur" => VbaType::Currency,
        "cstr" => VbaType::String,
        "cbool" => VbaType::Boolean,
        "cdate" => VbaType::Date,
        "cvar" => VbaType::Variant,
        _ => return None,
    })
}

/// Classify a single-argument numeric-result runtime-library intrinsic by name,
/// returning `(argument type, result type)`. `Asc` takes a String → Integer; `Sqr`
/// a Double → Double; `Val` a String → Double. Other runtime intrinsics (string-
/// returning / multi-argument) are not classified here and are gated.
fn runtime_numeric_intrinsic(name_lower: &str, arg: Option<VbaType>) -> Option<(VbaType, VbaType)> {
    match name_lower {
        "asc" => Some((VbaType::String, VbaType::Integer)),
        "sqr" => Some((arg.unwrap_or(VbaType::Double), VbaType::Double)),
        "val" => Some((VbaType::String, VbaType::Double)),
        _ => None,
    }
}

/// Classify a runtime-library string function by name and argument count,
/// returning the passing mode of each parameter (in source order). Each
/// parameter is either pushed by value ([`RuntimeArg::ByVal`]) or boxed into a
/// hidden 16-byte temp ([`RuntimeArg::Boxed`]).
///
/// The `$` form declares its string parameters as `String`; the plain form
/// declares them as `Variant`.
fn runtime_string_intrinsic(
    name_lower: &str,
    arg_count: usize,
    dollar: bool,
) -> Option<Vec<RuntimeArg>> {
    use RuntimeArg::{Boxed, ByVal, MissingVariant};
    let text = || if dollar { ByVal(VbaType::String) } else { Boxed };
    Some(match (name_lower, arg_count) {
        ("chr" | "space", 1) => vec![ByVal(VbaType::Long)],
        ("ucase" | "lcase" | "trim" | "ltrim" | "rtrim", 1) => vec![text()],
        ("str" | "hex" | "oct", 1) => vec![Boxed],
        ("left" | "right", 2) => vec![text(), ByVal(VbaType::Long)],
        ("string", 2) => vec![ByVal(VbaType::Long), Boxed],
        // With `Mid`'s optional length omitted a Missing variant is passed.
        ("mid", 3) => vec![text(), ByVal(VbaType::Long), Boxed],
        ("mid", 2) => vec![text(), ByVal(VbaType::Long), MissingVariant],
        _ => return None,
    })
}

/// Classify a single-argument dedicated-opcode intrinsic by name.
fn unary_intrinsic(name_lower: &str) -> Option<UnaryIntrinsic> {
    Some(match name_lower {
        "len" => UnaryIntrinsic::Len,
        "abs" => UnaryIntrinsic::Abs,
        "sgn" => UnaryIntrinsic::Sgn,
        "int" => UnaryIntrinsic::Int,
        "fix" => UnaryIntrinsic::Fix,
        _ => return None,
    })
}

fn binop_type(
    op: crate::frontend::ast::BinOpKind,
    lhs: &VbaType,
    rhs: &VbaType,
) -> VbaType {
    use crate::frontend::ast::BinOpKind as B;
    // A `Variant` made from operands that are not `Variant`s keeps the type the
    // operator has in the language.
    match super::operators::operator_types(op, lhs, rhs) {
        Some(types) if types.result != VbaType::Variant => return types.result,
        _ => {}
    }
    // Operand types that do not go together, or are objects, records or arrays.
    match op {
        // Comparison ops return Boolean.
        B::Eq | B::Ne | B::Lt | B::Gt | B::Le | B::Ge
        | B::Like | B::Is
            => VbaType::Boolean,
        // And/Or/Xor/Eqv/Imp are bitwise: the back-end selects their opcode from the
        // bound node's *own* type tag on
        // the same arithmetic dispatch path as Add/Sub/Mul (RT_DISPATCH_FLAG bit
        // 0x10 clear → RT_TYPE_OFFSET[node.type_tag]). The node therefore carries
        // the operand-promoted type, not Boolean (Long Xor Long → Long).
        B::And | B::Or | B::Xor | B::Eqv | B::Imp | B::Not => numeric_promote(lhs, rhs),
        // String concatenation always returns String
        B::Cat => VbaType::String,
        // Integer division and modulo round each operand to an integer type and
        // return that promoted integer type: Byte\Byte → Byte, Integer\Integer →
        // Integer, Long\Long → Long. Floating-point / Currency / Date / Variant
        // operands are rounded to Long.
        B::IDiv | B::Mod => match numeric_promote(lhs, rhs) {
            t @ (VbaType::Byte | VbaType::Integer | VbaType::Long | VbaType::Boolean) => t,
            _ => VbaType::Long,
        },
        // Exponentiation always computes and returns Double, regardless of operand
        // type (unlike the other arithmetic ops, which promote to the operands'
        // common type).
        B::Pow => VbaType::Double,
        // Arithmetic: numeric promotion. Date operands are computed in Double (the
        // OLE serial is widened; the Date result type is restored on store), so an
        // arithmetic expression never has type Date.
        B::Add | B::Sub | B::Mul | B::Div => {
            match numeric_promote(lhs, rhs) {
                VbaType::Date => VbaType::Double,
                // Floating division (`/`) of Currency is performed in Double; the
                // result is Double (other Currency arithmetic stays Currency).
                VbaType::Currency if matches!(op, B::Div) => VbaType::Double,
                other => other,
            }
        }
    }
}

/// Map a `DefType` keyword value (the numeric `Kw` discriminant) to its `VbaType`.
/// Kw values: DefBool=49, DefByte=50, DefCur=51, DefDate=52, DefDec=53, DefDbl=54,
///            DefInt=55, DefLng=56, DefObj=57, DefSng=58, DefStr=59, DefVar=60.
fn deftype_kw_to_vbatype(kw: u16) -> VbaType {
    match kw {
        49 => VbaType::Boolean,
        50 => VbaType::Byte,
        51 => VbaType::Currency,
        52 => VbaType::Date,
        53 => VbaType::Decimal,
        54 => VbaType::Double,
        55 => VbaType::Integer,
        56 => VbaType::Long,
        57 => VbaType::Object,
        58 => VbaType::Single,
        59 => VbaType::String,
        _  => VbaType::Variant, // DefVar (60) and unknown
    }
}

fn numeric_promote(a: &VbaType, b: &VbaType) -> VbaType {
    // VB6 numeric promotion order (lowest to highest):
    // Boolean < Integer < Long < Single < Double < Currency < Variant
    let rank = |t: &VbaType| -> u8 {
        match t {
            VbaType::Boolean  => 0,
            VbaType::Byte     => 1,
            VbaType::Integer  => 2,
            VbaType::Long     => 3,
            VbaType::Single   => 4,
            VbaType::Double   => 5,
            VbaType::Currency => 6,
            VbaType::Date     => 5,
            _                 => 7,
        }
    };
    if rank(a) >= rank(b) { a.clone() } else { b.clone() }
}
