//! Semantic analysis: name resolution, type annotation, symbol tables.
//!
//! Entry point: [`bind`].

pub mod binder;
pub mod builtins;
mod constants;
pub mod operators;
pub mod project;
pub mod symbol;
pub mod types;

pub use binder::{
    bind, bind_in_project, bind_with_classes, unaccounted_member_accesses, unbound_namerefs,
};
pub use project::{
    Access, Arity, ConstantValue, KnownConstant, MemberHit, MemberLookup, MemberStatus, Passing, ProjectScope, Qualifier, SemType,
};
pub use symbol::{
    AccessorKind, BoundEnumDecl, BoundEnumMember, BoundImport, BoundModule, BoundParam, BoundProc,
    ArrayBound, BoundTypeDecl, BoundTypeMember, BoundVar, BuiltinCall, ClassMemberSlot, CompareMode, DeclTypeNames,
    ExternalClass, ExternalDecl, NameResolution, ParamDefault, ParamFlags, ResolvedClassMember, RuntimeArg, TypeName,
    UnaryIntrinsic,
};
pub use operators::{operator_types, unary_type, OperatorTypes};
pub use types::VbaType;
