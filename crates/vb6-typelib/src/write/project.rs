//! What the compiler supplies about a project.

/// A GUID in the order it is stored in a file.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Guid(pub [u8; 16]);

impl Guid {
    /// The GUID written `AAAAAAAA-BBBB-CCCC-DDDD-EEEEEEEEEEEE`, from that value.
    pub const fn from_u128(value: u128) -> Guid {
        let b = value.to_be_bytes();
        Guid([b[3], b[2], b[1], b[0], b[5], b[4], b[7], b[6], b[8], b[9], b[10], b[11], b[12], b[13], b[14], b[15]])
    }
}

/// A type of another library.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ImportedType {
    pub library: Guid,
    pub major: u16,
    pub minor: u16,
    pub lcid: u32,
    pub file: String,
    pub type_guid: Guid,
    pub kind: ImportedKind,
    pub shape: TypeShape,
}

/// Where a type of another library is in it and how it is laid out there.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct TypeShape {
    /// Its place among the types of its library.
    pub index: u32,
    /// The size and alignment of a value of the type.
    pub size: u32,
    pub alignment: u16,
    pub flags: u16,
    /// What an interface, or the interface side of a dual one, gives to those derived from it.
    pub interface: Option<InterfaceShape>,
}

#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct InterfaceShape {
    /// How many interfaces it derives from, and how many functions they have.
    pub depth: u16,
    pub inherited: u16,
    /// Its own functions.
    pub functions: u16,
    pub table_size: u16,
    /// The member ids of its members and of everything it derives from.
    pub member_ids: Vec<i32>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ImportedKind {
    Enum,
    Record,
    Interface,
    DispatchInterface,
    Class,
    /// An alias; `of_variant` when it stands for `Variant`.
    Alias { of_variant: bool },
}

/// A type as a member signature names it. `R` is how a named type is referred to.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum TypeDesc<R> {
    /// A plain automation type (`VT_*`).
    Simple(u16),
    Pointer(Box<TypeDesc<R>>),
    SafeArray(Box<TypeDesc<R>>),
    /// A fixed-size array: element type and (elements, lower bound) of each dimension.
    FixedArray(Box<TypeDesc<R>>, Vec<(u32, i32)>),
    Named(R),
}

/// A named type a signature uses.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum NamedType {
    /// A public class of this project: its default interface is referred to.
    Class(String),
    /// A public `Enum` of this project.
    Enum(String),
    /// A public `Type` of this project.
    Record(String),
    /// A type of another library. A coclass is named by its default interface, a dual
    /// dispinterface by its dual interface and a type of a control's wrapper library by the
    /// control library's own type.
    Imported(ImportedType),
    /// An alias in another library whose underlying type holds an object.
    ObjectAlias(ImportedType),
    /// A form, control or other object the development environment itself describes; it is
    /// published as `Object`.
    HostObject,
}

pub type ProjectType = TypeDesc<NamedType>;

/// The value of an `Optional` parameter's default or of an enum member. A default is given in the
/// type of its parameter; a `Variant` parameter keeps the type of the expression written.
#[derive(Debug, Clone, PartialEq)]
pub enum Value {
    /// `= Empty`, which a type library cannot hold.
    Empty,
    /// `= Null`, which a type library cannot hold.
    Null,
    /// A `Date`, as its number of days.
    Date(f64),
    /// `VT_*` tag and the integer it holds.
    Integer(u16, i64),
    Single(f32),
    Double(f64),
    String(String),
    /// A decimal or a file time, which no declaration writes but the library of an earlier
    /// component may hold. The decimal is the 16 bytes stored.
    Decimal([u8; 16]),
    FileTime(u64),
}

/// A parameter, or a function's result, with its `PARAMFLAG_*` bits.
#[derive(Debug, Clone, PartialEq)]
pub struct Element<R> {
    pub ty: TypeDesc<R>,
    pub flags: u16,
    pub default: Option<Value>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum InvokeKind {
    Method = 1,
    PropertyGet = 2,
    PropertyLet = 4,
    PropertySet = 8,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum FunctionKind {
    Virtual = 0,
    PureVirtual = 1,
    NonVirtual = 2,
    Static = 3,
    Dispatch = 4,
}

/// The compiler's signature of one member.
#[derive(Debug, Clone, PartialEq)]
pub struct Member {
    pub name: String,
    pub id: i32,
    pub kind: FunctionKind,
    pub invoke: InvokeKind,
    pub calling_convention: u8,
    /// Each parameter with its name.
    pub params: Vec<(String, Element<NamedType>)>,
    pub optional_params: i16,
    pub vtable_offset: u16,
    pub result: Element<NamedType>,
    /// `FUNCFLAG_*` bits.
    pub flags: u16,
    pub doc_string: Option<String>,
    pub help_context: u32,
}

/// A `Public` variable of a class. `getter` is the signature of its read accessor, whose last
/// parameter is a pointer to the variable's type.
#[derive(Debug, Clone, PartialEq)]
pub struct PublicVariable {
    pub getter: Member,
}

/// A procedure of a class; only public ones are published.
#[derive(Debug, Clone, PartialEq)]
pub struct Procedure {
    pub public: bool,
    pub member: Member,
}

/// An interface whose members a class's default interface repeats.
#[derive(Debug, Clone, PartialEq)]
pub struct BaseInterface {
    /// It is `IDispatch` itself: what it derives from is not followed.
    pub is_dispatch_root: bool,
    /// It is a dual interface.
    pub dual: bool,
    pub members: Vec<Member>,
    /// The interfaces it derives from (for a class: its default, non-source one), in order.
    pub bases: Vec<BaseInterface>,
}

/// The events a class declares.
#[derive(Debug, Clone, PartialEq)]
pub struct EventSet {
    pub id: Guid,
    pub events: Vec<Member>,
}

#[derive(Debug, Clone, PartialEq)]
pub enum UserTypeBody {
    /// Names and values.
    Enum(Vec<(String, i32)>),
    /// Names and types.
    Record(Vec<(String, ProjectType)>),
}

/// A `Public Enum` or `Public Type` of a public class.
#[derive(Debug, Clone, PartialEq)]
pub struct UserType {
    pub name: String,
    /// The GUID it already has; a new one is taken otherwise.
    pub id: Option<Guid>,
    pub body: UserTypeBody,
}

/// What an earlier version of the library recorded for a class that stays compatible with it.
#[derive(Debug, Clone, PartialEq)]
pub struct Compatibility {
    /// Where its default interface stood among the library's types.
    pub position: u32,
    /// Interface GUIDs of earlier versions that must keep naming the interface.
    pub old_interface_ids: Vec<Guid>,
}

/// The `Instancing` property of a class.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Instancing {
    Private,
    PublicNotCreatable,
    SingleUse,
    GlobalSingleUse,
    MultiUse,
    GlobalMultiUse,
}

/// The `DataBindingBehavior` property of a class.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DataBinding {
    None,
    Simple,
    Complex,
}

/// The `MTSTransactionMode` property of a class, other than 0 (not a transaction server object).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Transaction {
    /// 1, `NoTransactions`.
    NotSupported = 1,
    /// 2, `RequiresTransaction`.
    Required = 2,
    /// 3, `UsesTransaction`.
    Supported = 3,
    /// 4, `RequiresNewTransaction`.
    RequiresNew = 4,
}

/// The properties of a class module.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct ClassSettings {
    pub instancing: Instancing,
    /// Takes effect only in a class that can be created.
    pub persistable: bool,
    pub data_binding: DataBinding,
    /// `DataSourceBehavior` is `vbDataSource`.
    pub data_source: bool,
    pub transaction: Option<Transaction>,
}

/// What kind of object module this is, with the settings that shape its published types.
/// Forms and standard modules are never published.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ModuleKind {
    Class(ClassSettings),
    UserControl {
        public: bool,
        /// The project requires a licence key.
        licensed: bool,
    },
    PropertyPage {
        public: bool,
    },
    UserDocument {
        public: bool,
    },
    Designer {
        public: bool,
        creatable: bool,
    },
}

/// An object module of the project.
#[derive(Debug, Clone, PartialEq)]
pub struct Class {
    pub name: String,
    pub kind: ModuleKind,
    pub doc_string: Option<String>,
    pub help_context: u32,
    pub version: (u16, u16),
    pub class_id: Guid,
    pub interface_id: Guid,
    pub compatibility: Option<Compatibility>,
    /// Whether the members of `bases` are repeated in the default interface. VB6 turns this off
    /// for every kind of object module it creates.
    pub repeat_base_members: bool,
    pub bases: Vec<BaseInterface>,
    pub variables: Vec<PublicVariable>,
    /// `Public WithEvents` variables. Their accessors follow those of `variables`, and they get
    /// no `Let` accessor for any named type.
    pub with_events_variables: Vec<PublicVariable>,
    pub procedures: Vec<Procedure>,
    pub events: Option<EventSet>,
    /// Interfaces named by `Implements`, in the order the class lists them.
    pub implements: Vec<NamedType>,
    /// Public enums and types in declaration order.
    pub types: Vec<UserType>,
}

#[derive(Debug, Clone, PartialEq)]
pub struct Project {
    pub name: String,
    pub doc_string: Option<String>,
    pub help_context: u32,
    pub help_file: Option<String>,
    pub version: (u16, u16),
    pub library_id: Guid,
    /// `LIBFLAG_*` bits.
    pub library_flags: u16,
    /// The project builds controls.
    pub control_project: bool,
    /// A compatible class takes one earlier position instead of two.
    pub single_position_per_class: bool,
    /// The object modules in project order.
    pub classes: Vec<Class>,
}
