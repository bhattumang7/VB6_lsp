//! VB6 P-code back-end.
//!
//! Goal: given our parser's AST, emit the P-code byte stream VB6 produces for
//! it, driven by the opcode/operand tables in [`tables`].
//! Fidelity rule: every opcode value, operand width, and write order matches the
//! VB6 P-code format. A not-yet-implemented path is a `todo!()`/`unimplemented!()`
//! describing what it must emit, never a guessed constant.
//!
//! ## Pipeline
//! ```text
//! our ExprArena (parser AST)
//!   -> lower to the raw 40-byte node graph
//!   -> bind + slot-alloc + rewrite
//!   -> emit
//!   -> p-code bytes (+ per-proc descriptor)
//! ```
//!
//! ## Buffer model
//! The main P-code output stream is a dense byte buffer: each instruction is a
//! 1-byte opcode followed by type-specific operands at their natural width —
//! 2-byte signed frame offsets (i16 LE) for loads/stores, 4-byte or 8-byte
//! payloads for numeric literals.  No word-boundary alignment is enforced.
//! See [`buffer::PcodeStream`].

pub mod bind;
pub mod binder;
pub mod bridge;
pub mod buffer;
mod constants;
pub mod decl;
pub mod emit;
pub mod heap;
pub mod lower;
pub mod module_data;
pub mod node;
pub mod proc_binder;
pub mod resolver;
pub mod sym_record;
pub mod tables;
pub mod typenode;

pub use bind::{DeclError, GlobalFrame, GlobalVar, LocalVar, ParamFrame, ParamVar, ProcFrame, PROC_PARAM_BASE};
pub use buffer::PcodeStream;
pub use constants::{Constant, ConstantUse};
pub use emit::{Emitter, RefDescriptor, SymbolContext};
pub use heap::{HeapContext, NIL};
pub use lower::{
    lower_class_module_in_project, lower_module_in_project, ClassPlaces, InstancePlacements,
    lower_proc, lower_proc_with_classes, lower_module, lower_module_with_classes,
    FrameInfo, FrameVariable, LineLabel, LowerError, LowerErrorKind, ModuleCode, ProcCode, TemporaryKind, TemporaryList,
    ProcedureFrame, ModuleData, ModuleVariable, StaticData, StaticVariable,
};
pub use node::{NodeArena, NodeRef, RawNode};
pub use proc_binder::ProcBinder;
pub use resolver::init_expr_descriptor;
pub use sym_record::{CalleeTypeInfo, MemberRecord};
