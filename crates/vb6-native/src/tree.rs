//! What is written for one module: its symbols, debug types and the typed
//! statement and expression trees of its procedures, after all name binding
//! and statement lowering.

/// Index into [`Module::symbols`].
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub struct SymbolId(pub usize);

/// Index into [`Module::externals`].
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub struct ExternalId(pub usize);

/// Index into [`Module::types`].
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub struct TypeId(pub usize);

/// Names a loop so that `Exit Do` and `Exit For` can leave it.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub struct LoopId(pub u32);

/// The code of a value's type.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct Class(pub u8);

impl Class {
    pub const VOID: Class = Class(2);
    pub const BOOLEAN: Class = Class(3);
    pub const BYTE: Class = Class(5);
    pub const INTEGER: Class = Class(6);
    pub const LONG: Class = Class(8);
    pub const SINGLE: Class = Class(10);
    pub const DOUBLE: Class = Class(11);
    pub const DATE: Class = Class(12);
    pub const CURRENCY: Class = Class(13);
    pub const VARIANT: Class = Class(15);
    pub const STRING: Class = Class(16);
    pub const FIXED_STRING: Class = Class(17);
    pub const ARRAY: Class = Class(18);
    pub const RECORD: Class = Class(20);
    pub const OBJECT: Class = Class(23);
    pub const ENUM: Class = Class(26);
}

/// A type as the code generator sees it: its class and its size in bytes.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct ValueType {
    pub class: Class,
    pub size: u32,
}

impl ValueType {
    pub const fn new(class: Class, size: u32) -> Self {
        ValueType { class, size }
    }
}

#[derive(Clone, Debug, Default, PartialEq)]
pub struct Module {
    /// Source file lines that precede the first line of code.
    pub line_offset: u32,
    pub symbols: Vec<Symbol>,
    pub externals: Vec<ExternalName>,
    pub types: Vec<TypeDef>,
    pub procedures: Vec<Procedure>,
}

/// A name as written into the files.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct SymbolName {
    /// The source name, or the decorated link name when `decorated`.
    pub text: Vec<u8>,
    /// A decorated name loses one leading underscore when written. Only names
    /// belonging to a procedure's own scope are written undecorated.
    pub decorated: bool,
}

#[derive(Clone, Debug, PartialEq)]
pub struct Symbol {
    pub name: SymbolName,
    /// Defined outside the procedures being compiled, so the globals file has
    /// to declare it: module data, data of other modules, and procedures that
    /// are only referenced. Never set for locals or for procedures compiled
    /// in this module.
    pub declare_in_globals: bool,
    pub kind: SymbolKind,
}

#[derive(Clone, Debug, PartialEq)]
pub enum SymbolKind {
    Variable(Variable),
    Procedure(Signature),
    Label(Label),
}

#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct Variable {
    /// The type as stored (a string descriptor for string-like storage).
    pub ty: ValueType,
    pub debug_type: Option<TypeId>,
    /// Belongs to a procedure: a parameter, local or result variable.
    pub procedure_scoped: bool,
    /// Holds a reference to the value rather than the value.
    pub by_reference: bool,
    /// Visible with the wider of the two linkages (and, in debug records,
    /// as a private member when it is a record field).
    pub shared: bool,
    /// Data that is a fixed instance of a record.
    pub record_instance: bool,
    /// The source name starts with an underscore.
    pub underscore_name: bool,
}

#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct Signature {
    /// `None` for a `Sub`.
    pub return_type: Option<ValueType>,
    /// A method of an object: the machine result is a status code.
    pub object_method: bool,
    /// The type library calling convention number.
    pub calling_convention: u8,
    /// Sets the 0x10000 procedure flag (a forward declaration).
    pub forward_declared: bool,
    /// Bound to an object instance.
    pub instance_bound: bool,
    /// Its parameter list is not the plain default form.
    pub special_form: bool,
}

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct Label {
    /// The line number recorded with the label's code address; 0 for none.
    pub address_number: u16,
    /// The number that statements following this label report.
    pub statement_number: Option<u16>,
}

/// A link symbol referred to by name only.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct ExternalName {
    /// The decorated name including its prefix character, which is dropped.
    pub decorated: Vec<u8>,
    /// Set on the name of the module's own record when it has a debug type.
    pub module_type: Option<TypeId>,
}

/// A type described in the debug file.
#[derive(Clone, Debug, PartialEq)]
pub enum TypeDef {
    /// Any type fully given by its class.
    Scalar(Class),
    FixedString {
        length: u32,
    },
    /// An array whose storage is inline: one record per dimension.
    FixedArray {
        element: TypeId,
        element_size: u32,
        counts: Vec<u32>,
    },
    /// A dynamic array held as a pointer to its descriptor.
    ArrayPointer {
        element: TypeId,
    },
    /// An array descriptor; rank 0 means the rank is unknown.
    ArrayDescriptor {
        element: TypeId,
        rank: u32,
    },
    Record {
        name: Vec<u8>,
        size: u32,
        members: Vec<Member>,
    },
    Pointer {
        target: TypeId,
        target_class: Class,
        /// An object reference of class 22 rather than 23.
        marked: bool,
    },
    Enumeration {
        name: Vec<u8>,
        members: Vec<(Vec<u8>, i32)>,
    },
}

#[derive(Clone, Debug, PartialEq)]
pub struct Member {
    pub name: Vec<u8>,
    pub debug_type: TypeId,
    pub offset: i32,
    pub shared: bool,
}

#[derive(Clone, Debug, PartialEq)]
pub struct Procedure {
    pub symbol: SymbolId,
    /// Zero-based source line of the header.
    pub line: u16,
    /// Every parameter in declaration order.
    pub parameters: Vec<Parameter>,
    /// Frame variables in declaration order. Static variables, by-reference
    /// aliases and constants are not listed.
    pub locals: Vec<Local>,
    /// The variable through which a record or other large result is returned.
    pub result_pointer: Option<SymbolId>,
    /// A method that must report failures as a status code rather than raise.
    pub returns_status: bool,
    /// The procedure sets frame flag 0x80.
    pub frame_flag_80: bool,
    /// Instance references are tracked across the frame (class event code).
    pub tracks_instance: bool,
    pub body: Vec<Stmt>,
    pub exit: Exit,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct Parameter {
    pub symbol: SymbolId,
    /// Not declared or listed, though still counted.
    pub hidden: bool,
    pub by_value: bool,
    /// Takes one stack slot whatever its size.
    pub single_slot: bool,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct Local {
    pub symbol: SymbolId,
    /// The type needs explicit zeroing when the frame is not zeroed for it.
    pub zero_fill: bool,
}

/// The single exit point of a procedure and everything run there.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Exit {
    pub header: Header,
    /// The variable holding a plain function's result.
    pub result: Option<SymbolId>,
    /// An object method's hidden result parameter.
    pub hidden_result: Option<SymbolId>,
    /// Cleanup run in the outermost protected region.
    pub cleanup: Option<Expr>,
    /// Cleanup run last in the inner region.
    pub release: Option<Expr>,
    /// Cleanup run first in the inner region; when `release` exists too it is
    /// guarded by the frame's state.
    pub error_release: Option<Expr>,
    /// Run when numbered lines exist.
    pub line_number_cleanup: Option<Expr>,
    /// Run after the body, outside overflow-unchecked builds.
    pub overflow_check: Option<Expr>,
    /// Address of per-thread static data, computed on entry.
    pub static_base: Option<Expr>,
    /// Copies an object method's result out through the hidden parameter.
    pub result_copy: Option<Expr>,
}

/// Position data common to all statements.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct Header {
    /// Zero-based source line.
    pub line: u16,
    /// Gets no statement number (statements made by lowering).
    pub unnumbered: bool,
}

#[derive(Clone, Debug, PartialEq)]
pub struct Stmt {
    pub header: Header,
    pub kind: StmtKind,
}

#[derive(Clone, Debug, PartialEq)]
pub enum StmtKind {
    /// A statement with no code of its own.
    Marker,
    /// An executable statement with an optional expression.
    Expression(Option<Expr>),
    /// A line label or line number.
    Label(SymbolId),
    GoTo(SymbolId),
    /// Goes to `target` when the condition is false.
    GoToUnless {
        condition: Expr,
        target: SymbolId,
    },
    /// Block `If`; the arms are its `ElseIf` and `Else` parts.
    If {
        condition: Expr,
        body: Vec<Stmt>,
        arms: Vec<IfArm>,
        end: Header,
    },
    /// A counted loop: initialise, test, body, step, test.
    For {
        id: LoopId,
        init: Box<Expr>,
        step: Box<Expr>,
        condition: Box<Expr>,
        body: Vec<Stmt>,
        end: Header,
    },
    /// A loop whose start and advance are runtime calls answering "go on".
    RuntimeFor {
        id: LoopId,
        init: Box<Expr>,
        prepare: Option<Box<Expr>>,
        advance: Box<Expr>,
        body: Vec<Stmt>,
        end: Header,
    },
    /// A loop tested at the top.
    While {
        id: LoopId,
        condition: Expr,
        body: Vec<Stmt>,
        end: Header,
    },
    /// A loop with no test of its own.
    Do {
        id: LoopId,
        body: Vec<Stmt>,
        end: Header,
    },
    /// A loop repeated while the condition, tested at the bottom, holds.
    LoopWhile {
        id: LoopId,
        condition: Expr,
        body: Vec<Stmt>,
        end: Header,
    },
    /// `Select Case` on constants, compiled to a table. At least one arm.
    Switch {
        selector: Expr,
        arms: Vec<SwitchArm>,
        end: Header,
    },
    /// `Exit Do` or `Exit For`.
    ExitLoop {
        id: LoopId,
        before: Option<Expr>,
    },
    /// `Exit Sub`, `Exit Function` or `Exit Property`.
    ExitProcedure {
        before: Option<Expr>,
    },
    /// A call statement.
    Call(Expr),
    /// `On Error`. `call` registers the change with the runtime.
    OnError {
        call: Expr,
        target: Option<SymbolId>,
        resume_next: bool,
        clear: bool,
        /// The third form bit (0x40); no handler address is set up otherwise.
        reset: bool,
    },
    Resume {
        call: Expr,
        target: Option<SymbolId>,
        next: bool,
    },
}

#[derive(Clone, Debug, PartialEq)]
pub struct IfArm {
    pub header: Header,
    /// `None` for `Else`.
    pub condition: Option<Expr>,
    pub body: Vec<Stmt>,
}

#[derive(Clone, Debug, PartialEq)]
pub struct SwitchArm {
    pub header: Header,
    pub is_else: bool,
    /// The reachable constants of the arm; ignored for `Case Else`.
    pub values: Vec<i32>,
    pub body: Vec<Stmt>,
}

#[derive(Clone, Debug, PartialEq)]
pub struct Expr {
    /// The node's own class, which selects some instruction forms.
    pub class: Class,
    /// The type of the value.
    pub ty: ValueType,
    /// Set on operators whose result has to be checked for overflow.
    pub overflow_checked: bool,
    pub kind: ExprKind,
}

impl Expr {
    pub fn new(ty: ValueType, kind: ExprKind) -> Self {
        Expr {
            class: ty.class,
            ty,
            overflow_checked: false,
            kind,
        }
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum UnaryOp {
    Not,
    Negate,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum BinaryOp {
    Add,
    Subtract,
    Multiply,
    Divide,
    /// Internal operator written as 0x0A.
    Operator0A,
    /// Internal operator written as 0x09.
    Operator09,
    Modulo,
    IntegerDivide,
    Or,
    Xor,
    And,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum CompareOp {
    Equal,
    NotEqual,
    LessOrEqual,
    GreaterOrEqual,
    Less,
    Greater,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum SequenceKind {
    /// The left side is run as a statement of its own.
    Statement,
    /// Both sides are part of one expression.
    Value,
    /// As `Statement`, and may also stand where an address is wanted.
    Address,
}

#[derive(Clone, Debug, PartialEq)]
pub enum ExprKind {
    /// An integer constant.
    Integer(i32),
    /// A 64-bit integer or currency constant.
    Wide(u64),
    Float(f64),
    /// The address of a constant held under a link symbol.
    Constant(ExternalId),
    /// The address of data under a link symbol; unlike `Constant` it may
    /// stand where an address is wanted.
    Data {
        name: ExternalId,
        /// Offset by the per-thread static base.
        thread_relative: bool,
    },
    /// The null reference.
    Null,
    /// Produces no code.
    Empty,
    Variable {
        symbol: SymbolId,
        thread_relative: bool,
    },
    /// The field at `offset` from the address `base`.
    Member {
        base: Box<Expr>,
        offset: i32,
    },
    /// Reads a temporary variable and clears it.
    MoveOut {
        symbol: SymbolId,
        /// Applies only where the node stands for an address.
        thread_relative: bool,
    },
    AddressOf(Box<Expr>),
    Load(Box<Expr>),
    Convert(Box<Expr>),
    Abs(Box<Expr>),
    Unary {
        op: UnaryOp,
        operand: Box<Expr>,
    },
    /// `short_circuit` matters only where the node is a condition.
    Binary {
        op: BinaryOp,
        left: Box<Expr>,
        right: Box<Expr>,
        short_circuit: bool,
    },
    Imp(Box<Expr>, Box<Expr>),
    Eqv(Box<Expr>, Box<Expr>),
    Compare {
        op: CompareOp,
        left: Box<Expr>,
        right: Box<Expr>,
    },
    Store {
        place: Box<Expr>,
        value: Box<Expr>,
    },
    /// A store that names no type.
    UntypedStore {
        place: Box<Expr>,
        value: Box<Expr>,
    },
    Sequence {
        kind: SequenceKind,
        left: Box<Expr>,
        right: Box<Expr>,
    },
    /// The element at a byte offset computed at run time.
    Indexed {
        base: Box<Expr>,
        offset: Box<Expr>,
        untyped: bool,
    },
    /// Chooses between two values; a missing one is zero.
    Conditional {
        condition: Box<Expr>,
        then: Option<Box<Expr>>,
        otherwise: Option<Box<Expr>>,
    },
    Call(Box<Call>),
}

/// A call. The expression's type is the returned type.
#[derive(Clone, Debug, PartialEq)]
pub struct Call {
    pub target: CallTarget,
    /// In source order.
    pub arguments: Vec<Expr>,
    /// Passes the result through runtime helper 0x177. Not used for helpers.
    pub through_helper: bool,
}

#[derive(Clone, Debug, PartialEq)]
pub enum CallTarget {
    Direct(SymbolId),
    /// Through the table of `object` at byte `offset`.
    Virtual {
        method: SymbolId,
        object: Box<Expr>,
        offset: i16,
    },
    /// A known method of `object`.
    Method {
        method: SymbolId,
        object: Box<Expr>,
    },
    /// A numbered routine of the code generator.
    Helper(u32),
}
