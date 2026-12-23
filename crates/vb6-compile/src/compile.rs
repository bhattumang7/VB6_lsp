//! A project of standard modules and class modules, from its bound modules to the bytes
//! of its object file.

use std::collections::{BTreeSet, HashMap};
use std::fmt;

use encoding_rs::Encoding;
use vb6_codegen::{
    lower_class_module_in_project, lower_module_in_project, module_data::{DataItem, LayoutError}, ClassPlaces,
    Constant as Operand, FrameInfo, FrameVariable, LowerError, ModuleCode,
    ModuleVariable, ProcCode as Lowered, StaticVariable, ProcedureFrame, TemporaryKind,
    TemporaryList,
};
use vb6_image::{
    ArenaId, Arenas, Body, Emitter, ImageError, ModuleOutput, ProcCode, Record, Ref, TypeArena,
    PROJECT_HEADER_LEN,
};
use vb6_object::{ObjectBuilder, ObjectError, SectionFlags, SectionId};
use vb6_sema::frontend::ast::{AstLit, ExprArena, ExprNode, NodeId, NodeSpans, ProcKind, UnOpKind};
use vb6_sema::frontend::scanner::ScannerContext;
use vb6_sema::sema::{
    bind, bind_in_project, BoundModule, BoundProc, BoundVar, CompareMode, ExternalClass, ExternalDecl, NameResolution,
    VbaType,
};
use vb6_syntax::frontend::deep_stack::on_deep_stack;
use vb6_syntax::frontend::diagnostics::Diagnostic;

use crate::class_attributes::{check_class, ClassAttributes};
use crate::class_declarations;
use crate::libraries::{Libraries, ReferencedLibrary};
use crate::class_method::sink_entry;
use crate::class_procedures::{stub_and_entry, ClassMethods};
use crate::member_type::{member_classes, project_names};
use crate::class_object::{CLASS_STORAGE, CONSTANT_TABLE};
use crate::public_variable::{
    accessors, description, entries as member_entries, member_places, public_type, ClassTarget,
    Creation, PublicMember,
};
use crate::scope::{Declarations, StandardModules};
use crate::declare::{check_spellings, declarations, import, DeclareRecords};
use crate::variable::{ClassNames, Declared, KindError, Kinds, NamedTypes, TypedModule};
use crate::{
    instance_layout, order_locals, procedure_stub, ClassFacts, ClassIdentity, ClassModule,
    ConstantEntry, ConstantTable, InstanceLayout, LineNumber, ModuleDataRecords, ModuleEntry, ModuleOption, ModuleStatics,
    Procedure, ProcedureError, ProcedureKind, ProjectFacts, ProjectTables, Slot,
    SlotKind, StandardModule, StringLiterals,
};

const RUNTIME_LIBRARY: &[u8] = b"MSVBVM60.DLL";
/// Flags of the section holding a module's records.
const NAMED_DATA: u32 = 0x21;
/// Flags of a procedure's section.
const DATA: u32 = 1;
/// The bytes of uninitialised storage every module has besides its data.
const MODULE_STORAGE: u32 = 8;
/// Where the root record holds the size of the program's uninitialised storage.
const UNINITIALIZED_SIZE: std::ops::Range<usize> = 0x14..0x18;
/// The flag of a procedure descriptor that the object information counts.
const COUNTED_PROCEDURE: u16 = 8;
/// The member number of a temporary: none, which the numbered form of an entry records as this.
const TEMPORARY_NUMBER: u16 = 0x0FFF;
/// The word the code of a module puts before the offset of one of the module's own variables.
const OWN_DATA_WORD: u16 = 8;
/// The descriptor flags of `Option Compare Text` and `Option Compare Database`.
const COMPARES_TEXT: u16 = 2;
const COMPARES_DATABASE: u16 = 4;

/// One parsed module and what the project says about it. The symbols are those of
/// `context`, and the nodes those of `arena`.
pub struct ModuleSource<'a> {
    pub name: &'a str,
    pub context: &'a ScannerContext,
    pub arena: &'a ExprArena,
    /// The module's top-level nodes.
    pub top: &'a [NodeId],
    pub spans: &'a NodeSpans,
    /// Which declarations are written `Public` or `Private`, by symbol.
    pub visibility: &'a HashMap<u32, bool>,
    pub method_count: u32,
}

/// A project.
pub struct ProjectSource<'a> {
    pub facts: ProjectFacts,
    /// The code page of every name in the program.
    pub code_page: &'static Encoding,
    /// The number of that code page, recorded in every module's descriptor.
    pub code_page_id: u16,
    /// The root record; the fields the project tables determine are filled in.
    pub header: [u8; PROJECT_HEADER_LEN],
    pub modules: Vec<ModuleSource<'a>>,
    /// What the project references besides the libraries every project has, the one whose
    /// names come first ahead of the others.
    pub references: Vec<ReferencedLibrary>,
}

/// A part of a project that cannot be compiled.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Unsupported {
    /// A class module that declares something that is not implemented for a class, or a
    /// `WithEvents` variable.
    ClassMember { module: String },
    /// A `Public` variable of a class module of a type that is not implemented for one, or
    /// that cannot be `Public` there.
    PublicClassVariable { module: String, name: String },
    /// A private variable of a public class of a type that is not implemented for one.
    PublicClassPrivateVariable { module: String, name: String },
    /// A public class that declares variables and has a `DefType` statement.
    PublicClassDefType { module: String },
    /// A class whose instances would take more than the language allows.
    InstanceTooLarge { module: String },
    /// A class module with an attribute, or a value of one, that its class cannot have.
    ClassAttribute { module: String, attribute: String },
    /// A `Declare` whose `Alias` begins with `#` and is not a plain ordinal from 0 to 32767.
    DeclareOrdinal { module: String, alias: String },
    /// A `Declare` with no library name, or with a name longer than is supported.
    DeclareText { module: String },
    /// A library name of a `Declare` that is also written with other letter case.
    DeclareSpelling { name: String },
    /// A variable of a type whose frame or data entry cannot be described.
    VariableType { module: String, vba_type: VbaType },
    /// A fixed-size array whose elements take more than the language allows.
    ArrayTooLarge { module: String },
    /// One name standing for different types in one module, by being written with and without a
    /// qualifier: the declarations are not told apart.
    TypeName { module: String, name: String },
    /// A module whose declarations name a `Type`, `Enum`, constant or class of a module listed
    /// after it:
    /// the order the two then take in the program is not implemented. So too for a call into a
    /// later module where that module's declarations name another still to be defined, a class
    /// module is listed between, or the caller's local variables need records of their own.
    ModuleOrder { module: String },
    /// A constant of a kind there is no record for.
    Constant { module: String, constant: Operand },
    /// A name with characters the project's code page does not have.
    Name { name: String },
}

#[derive(Debug)]
pub enum CompileError {
    /// The module's names do not bind.
    Binding {
        module: String,
        diagnostics: Vec<Diagnostic>,
    },
    Lower {
        module: String,
        error: LowerError,
    },
    Unsupported(Unsupported),
    /// A name that stands for more than one public declaration of the project.
    AmbiguousName {
        module: String,
        name: String,
    },
    Procedure(ProcedureError),
    Image(ImageError),
    Object(ObjectError),
}

impl fmt::Display for CompileError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            CompileError::Binding { module, diagnostics } => {
                write!(f, "{module}: {diagnostics:?}")
            }
            CompileError::Lower { module, error } => write!(f, "{module}: {error:?}"),
            CompileError::Unsupported(part) => write!(f, "not supported: {part:?}"),
            CompileError::AmbiguousName { module, name } => {
                write!(f, "{module}: ambiguous name detected: {name}")
            }
            CompileError::Procedure(error) => error.fmt(f),
            CompileError::Image(error) => error.fmt(f),
            CompileError::Object(error) => error.fmt(f),
        }
    }
}

impl std::error::Error for CompileError {}

impl From<Unsupported> for CompileError {
    fn from(part: Unsupported) -> Self {
        CompileError::Unsupported(part)
    }
}

impl From<ProcedureError> for CompileError {
    fn from(error: ProcedureError) -> Self {
        CompileError::Procedure(error)
    }
}

impl From<ImageError> for CompileError {
    fn from(error: ImageError) -> Self {
        CompileError::Image(error)
    }
}

impl From<ObjectError> for CompileError {
    fn from(error: ObjectError) -> Self {
        CompileError::Object(error)
    }
}

pub(crate) fn encode(name: &str, code_page: &'static Encoding) -> Result<Vec<u8>, CompileError> {
    let (bytes, _, lossy) = code_page.encode(name);
    if lossy {
        return Err(Unsupported::Name { name: name.to_owned() }.into());
    }
    Ok(bytes.into_owned())
}

/// The entry of a variable of a standard module or of one of its procedures, which has no
/// member number.
fn slot(offset: i16, kind: SlotKind) -> Slot {
    Slot { offset, number: None, number_hidden: false, kind }
}

/// The records shared by the whole project.
struct Shared {
    arenas: Arenas,
    project: ArenaId,
    literals: StringLiterals,
    data: ModuleDataRecords,
    declares: DeclareRecords,
    /// The record of each `Declare`, by its module and its index among the procedures there.
    declared: HashMap<(usize, usize), Ref>,
    /// The modules defined ahead of their turn and not yet come to.
    early: HashMap<usize, Definitions>,
}

/// A standard module's sections and data, made from its declarations.
struct Definitions {
    sections: ModuleSections,
    data: Ref,
}

/// The sections of a module, which are made in the order modules are defined.
struct ModuleSections {
    module: SectionId,
    /// A class's second section.
    private: Option<SectionId>,
    /// One for each procedure with code.
    procedures: Vec<SectionId>,
}

impl ModuleSections {
    fn add(builder: &mut ObjectBuilder, bound: &BoundModule, class: bool) -> Self {
        let module = builder.add_section(SectionFlags(NAMED_DATA));
        let private = class.then(|| builder.add_section(SectionFlags(DATA)));
        let with_code = bound.procs.iter().filter(|proc| proc.body != u32::MAX);
        let procedures = with_code.map(|_| builder.add_section(SectionFlags(DATA))).collect();
        ModuleSections { module, private, procedures }
    }
}

/// Describes the record types a module declares.
fn declare_types(
    shared: &mut Shared,
    source: &ModuleSource,
    typed: &[TypedModule],
    index: usize,
) -> Result<(), CompileError> {
    let mut kinds =
        Kinds { modules: typed, index, arenas: &mut shared.arenas, tables: &mut shared.data };
    kinds
        .declare_types()
        .map_err(|(error, name)| kind_error(source, error, &VbaType::UserDefined(name)))
}

/// Makes the records of a module's `Declare`s. A `Declare` has them whether or not anything
/// calls it.
fn declare_records(
    shared: &mut Shared,
    source: &ModuleSource,
    bound: &BoundModule,
    index: usize,
    code_page: &'static encoding_rs::Encoding,
) -> Result<(), CompileError> {
    for node in declarations(source.arena, source.top) {
        let ExprNode::DeclareDecl { name, .. } = *source.arena.get(node) else {
            unreachable!("a Declare statement");
        };
        let procedure = bound.procs.iter().position(|proc| proc.sym_id == name);
        let procedure = procedure.expect("a Declare is one of the module's procedures");
        let import = import(source, node, code_page)?;
        let record = shared.declares.intern(&mut shared.arenas, import);
        shared.declared.insert((index, procedure), record);
    }
    Ok(())
}

/// Defines the standard module `declaring` while the code of module `caller`, listed ahead of
/// it, is compiled: a call of one of its procedures or `Declare`s needs its definitions.
fn define_early(
    builder: &mut ObjectBuilder,
    shared: &mut Shared,
    sources: &[ModuleSource],
    typed: &[TypedModule],
    modules: &[Laid],
    (caller, declaring): (usize, usize),
    code_page: &'static encoding_rs::Encoding,
) -> Result<(), CompileError> {
    let source = &sources[declaring];
    let bound = typed[declaring].bound;
    // The other modules still to be defined. One that the declaring module's declarations name
    // would be defined first, and a class listed between would change places with the declaring
    // module: neither is implemented.
    let waits = |module: usize| {
        module > caller && module != declaring && !shared.early.contains_key(&module)
    };
    let class_waits = (0..declaring).any(|module| waits(module) && modules[module].class.is_some());
    if class_waits || declarations_name_a_module(source, bound, &waits) {
        let module = sources[caller].name.to_owned();
        return Err(Unsupported::ModuleOrder { module }.into());
    }
    let sections = ModuleSections::add(builder, bound, false);
    declare_types(shared, source, typed, declaring)?;
    declare_records(shared, source, bound, declaring, code_page)?;
    let code = &modules[declaring].code;
    let data = module_data(shared, source, typed, declaring, &data_places(code), code.data.size)?;
    shared.early.insert(declaring, Definitions { sections, data });
    Ok(())
}

/// The record of a module's data: what releasing its variables takes.
fn module_data(
    shared: &mut Shared,
    source: &ModuleSource,
    typed: &[TypedModule],
    index: usize,
    places: &[(usize, u16)],
    size: u16,
) -> Result<Ref, CompileError> {
    let mut kinds =
        Kinds { modules: typed, index, arenas: &mut shared.arenas, tables: &mut shared.data };
    let variables = variables(source, typed[index].bound, places, &mut kinds)?;
    Ok(shared.data.intern(&mut shared.arenas, size, &variables)?)
}

fn record_count(arenas: &Arenas) -> usize {
    arenas.0.iter().map(|arena| arena.records.len()).sum()
}

/// Whether the variables of the module's procedures need any records.
fn locals_need_records(
    source: &ModuleSource,
    typed: &[TypedModule],
    code: &ModuleCode,
    codes: &[Vec<u8>],
    place: &Place,
    arenas: &Arenas,
) -> Result<bool, CompileError> {
    // The records are made apart from the program's, and only counted.
    let mut scratch = Arenas::default();
    let ids: Vec<ArenaId> = arenas
        .0
        .iter()
        .map(|arena| scratch.push(TypeArena { section: arena.section, records: Vec::new() }))
        .collect();
    let mut tables = ModuleDataRecords::new(ids[0]);
    let index = usize::from(place.index);
    let mut kinds = Kinds { modules: typed, index, arenas: &mut scratch, tables: &mut tables };
    procedures(source, typed[index].bound, code, codes.to_vec(), place, &mut kinds)?;
    Ok(record_count(&scratch) != 0)
}

/// Whether an expression outside the procedure bodies of a module names something that a
/// module `wanted` accepts declares.
fn declarations_name_a_module(
    source: &ModuleSource,
    bound: &BoundModule,
    wanted: &dyn Fn(usize) -> bool,
) -> bool {
    let mut pending = source.top.to_vec();
    while let Some(node) = pending.pop() {
        if let Some(NameResolution::External { module, .. }) = bound.resolutions.get(&node.0) {
            if wanted(*module) {
                return true;
            }
        }
        match source.arena.get(node) {
            ExprNode::ProcDecl { params, ret_type, .. } => {
                pending.extend(params.iter().chain(ret_type));
            }
            other => other.for_each_child(&mut |child| pending.push(child)),
        }
    }
    false
}

/// The number a module attribute gives: an integer literal, possibly negated.
pub fn attribute_number(arena: &ExprArena, node: NodeId) -> Option<i32> {
    let number = |node| match arena.get(node) {
        ExprNode::Literal { lit: AstLit::Int(value) | AstLit::Long(value) } => Some(*value),
        _ => None,
    };
    match arena.get(node) {
        ExprNode::UnOp { op: UnOpKind::Neg, operand } => number(*operand).map(i32::wrapping_neg),
        _ => number(node),
    }
}

/// The value of a yes-or-no attribute: `True`, `False`, or a whole number that may have a
/// minus sign, which is yes unless it is zero.
pub fn attribute_flag(arena: &ExprArena, node: NodeId) -> Option<bool> {
    match arena.get(node) {
        ExprNode::Literal { lit: AstLit::Bool(value) } => Some(*value),
        _ => attribute_number(arena, node).map(|value| value != 0),
    }
}

/// Compiles a project of standard modules into an object file.
///
/// `program` adds what starts the program, the entry point among it. It is given the section of
/// the project's root record, which the start-up data points at.
pub fn compile_project(
    project: ProjectSource,
    program: impl FnOnce(&mut ObjectBuilder, SectionId) -> Result<(), ObjectError> + Send,
    file_name: &[u8],
    timestamp: u32,
) -> Result<Vec<u8>, CompileError> {
    compile_project_with_classes(project, &[], program, file_name, timestamp)
}

/// [`compile_project`] for a project in which the modules named by `classes` are class modules.
/// A class module may declare variables, and a private one without `Public` variables
/// procedures.
pub fn compile_project_with_classes(
    project: ProjectSource,
    classes: &[ClassModule],
    program: impl FnOnce(&mut ObjectBuilder, SectionId) -> Result<(), ObjectError> + Send,
    file_name: &[u8],
    timestamp: u32,
) -> Result<Vec<u8>, CompileError> {
    on_deep_stack(|| compile_modules(project, classes, program, file_name, timestamp))
}

/// Compiles the project on the stack of the caller.
fn compile_modules(
    project: ProjectSource,
    classes: &[ClassModule],
    program: impl FnOnce(&mut ObjectBuilder, SectionId) -> Result<(), ObjectError>,
    file_name: &[u8],
    timestamp: u32,
) -> Result<Vec<u8>, CompileError> {
    let checked = classes
        .iter()
        .map(|class| {
            let module = &project.modules[class.module];
            let attributes = check_class(module, project.facts.table_option)?;
            let qualified = class.has_qualified_procedures;
            Ok((class.module, Class { identity: class.identity, attributes, qualified }))
        })
        .collect::<Result<HashMap<_, _>, CompileError>>()?;
    let code_page = project.code_page;
    let code_page_id = project.code_page_id;
    let locale = project.facts.second_lcid;
    let names = project
        .modules
        .iter()
        .map(|module| encode(module.name, code_page))
        .collect::<Result<Vec<_>, _>>()?;
    let (project_name, _) = code_page.decode_without_bom_handling(&project.facts.name);
    let Bindings { mut bound, named, classes: class_names } =
        bind_modules(
            &project_name,
            &project.modules,
            &Libraries::new(&project.references),
            checked.keys().copied().collect(),
        )?;
    // A variable of a class that is declared with a class of the project is held as an object.
    let mut classes_in_order: Vec<usize> = checked.keys().copied().collect();
    classes_in_order.sort_unstable();
    for index in classes_in_order {
        let module = &project.modules[index];
        let references = class_references(module.context, &bound[index], &class_names[index]);
        if references.iter().any(|reference| reference.class > index) {
            let module = module.name.to_owned();
            return Err(Unsupported::ModuleOrder { module }.into());
        }
        let types: Vec<u32> = references
            .iter()
            .filter_map(|reference| match bound[index].module_vars[reference.var_idx].vba_type {
                VbaType::UserDefined(written) => Some(written),
                _ => None,
            })
            .chain(member_classes(module.context, &bound[index], &class_names[index]))
            .collect();
        for written in types {
            let class = ExternalClass { members: Vec::new() };
            bound[index].class_field_info.insert(written, class);
        }
    }
    let typed: Vec<TypedModule> = bound
        .iter()
        .zip(&project.modules)
        .zip(&named)
        .zip(&class_names)
        .map(|(((bound, module), named), classes)| TypedModule {
            bound,
            context: module.context,
            named,
            classes,
        })
        .collect();

    check_spellings(&project_name, &project.modules)?;

    let mut builder = ObjectBuilder::new(RUNTIME_LIBRARY);
    builder.set_code_page(code_page);
    let sections = Emitter::begin_project(&mut builder);
    let mut arenas = Arenas::default();
    let first = arenas.push(TypeArena { section: sections.project, records: Vec::new() });
    let second = arenas.push(TypeArena { section: sections.project_info, records: Vec::new() });
    let mut tables = ProjectTables::begin(&mut arenas, first, second, project.facts, &names);
    let mut shared = Shared {
        arenas,
        project: first,
        literals: StringLiterals::new(first),
        data: ModuleDataRecords::new(first),
        declares: DeclareRecords::new(first),
        declared: HashMap::new(),
        early: HashMap::new(),
    };

    let standard: Vec<Option<&BoundModule>> = bound.iter().map(Some).collect();
    // Every module's code and storage is known before any module's records are made, since a
    // module's constants point into the others.
    let mut lowered = Vec::new();
    let mut next_arena = shared.arenas.0.len();
    for (index, module) in project.modules.iter().enumerate() {
        let class = checked.get(&index).copied();
        let methods = match class {
            Some(class) => {
                let names = project_names(&typed[index], &project.modules);
                let methods = ClassMethods::of(module, &bound[index], class.qualified, &names)?;
                // A class of a module that comes later has no records to point to yet.
                if methods.classes().any(|name| later(&project.modules, index, name)) {
                    let module = module.name.to_owned();
                    return Err(Unsupported::ModuleOrder { module }.into());
                }
                methods
            }
            None => ClassMethods::default(),
        };
        let code = if methods.subs.is_empty() {
            lower_module_in_project(&standard, index, module.arena, OWN_DATA_WORD)
        } else {
            let places = ClassPlaces {
                instance_layout: &|items| instance_layout(items).map(|layout| layout.placements),
                method_slots: &methods.slots(),
            };
            lower_class_module_in_project(&standard, index, module.arena, places)
        }
        .map_err(|error| CompileError::Lower { module: module.name.to_owned(), error })?;
        let data_base = builder.reserve_uninitialized(match class {
            Some(_) => CLASS_STORAGE,
            None => MODULE_STORAGE,
        });
        // A class has no data of its own: what it declares belongs to its instances.
        let storage = match class {
            Some(_) => 0,
            None => builder.reserve_uninitialized(code.data.size.into()),
        };
        // The `Static` locals' storage follows, being sized once the procedures are compiled.
        let statics = (code.statics.size != 0)
            .then(|| builder.reserve_uninitialized(code.statics.size.into()));
        let arena = ArenaId(next_arena);
        // A class has a second arena, for its private object.
        next_arena += if class.is_some() { 2 } else { 1 };
        // The object information is the first record; the stubs follow it.
        let mut made = 0;
        let stubs = bound[index]
            .procs
            .iter()
            .map(|proc| {
                (proc.body != u32::MAX).then(|| {
                    made += 1;
                    made
                })
            })
            .collect();
        lowered.push(Laid { arena, data_base, storage, statics, code, class, methods, stubs });
    }

    let mut entries = Vec::new();
    let mut outputs = Vec::new();
    for (index, name) in (0u16..).zip(&names) {
        let place = Place {
            index,
            name,
            object_table: tables.object_table(),
            descriptor: tables.descriptor(index),
            code_page,
            code_page_id,
            locale,
        };
        let (entry, output) = compile_module(
            &mut builder,
            &mut shared,
            &mut tables,
            &project.modules,
            &typed,
            &lowered,
            &place,
        )?;
        entries.push(entry);
        outputs.push(output);
    }
    let object_table = tables.object_table();
    // The names interned by `tables` are all in place, so the records can be filled.
    tables.finish(&mut shared.arenas, &entries);
    let header = Emitter::new(false).finish_project(
        &mut builder,
        &shared.arenas,
        shared.project,
        second,
        object_table,
        &outputs,
    )?;
    program(&mut builder, header.section)?;
    let mut record = project.header;
    header.write_into(&mut record);
    // The program's own storage is included, so this comes after everything has reserved its share.
    record[UNINITIALIZED_SIZE].copy_from_slice(&builder.reserve_uninitialized(0).to_le_bytes());
    builder.set_data(header.section, &record)?;
    Ok(builder.write(file_name, timestamp)?)
}

/// What binding the project gives, one item per module in each list.
struct Bindings {
    bound: Vec<BoundModule>,
    named: Vec<NamedTypes>,
    classes: Vec<ClassNames>,
}

/// Binds every module against the declarations of all of them.
fn bind_modules(
    project_name: &str,
    modules: &[ModuleSource],
    libraries: &Libraries,
    classes: BTreeSet<usize>,
) -> Result<Bindings, CompileError> {
    let mut declarations: Vec<Declarations> = modules
        .iter()
        .map(|m| Declarations {
            name: m.name,
            context: m.context,
            bound: bind(m.context, m.arena, m.top, m.spans, m.visibility),
        })
        .collect();
    // A constant made from one of another module has its value only when that one is known,
    // so the modules are bound again for as long as more values become known.
    let (scope, bound) = loop {
        let scope = StandardModules {
            project_name,
            modules: declarations,
            libraries,
            classes: classes.clone(),
            forward_types: Default::default(),
            class_types: std::cell::RefCell::new(vec![ClassNames::new(); modules.len()]),
            named_types: std::cell::RefCell::new(vec![NamedTypes::new(); modules.len()]),
            ambiguous_types: Default::default(),
            ambiguous_names: Default::default(),
        };
        let bound: Vec<BoundModule> = modules
            .iter()
            .enumerate()
            .map(|(index, m)| {
                bind_in_project(m.context, m.arena, m.top, m.spans, m.visibility, index, &scope)
            })
            .collect();
        let before = scope.modules.iter().map(|m| known_constants(&m.bound)).sum::<usize>();
        if bound.iter().map(known_constants).sum::<usize>() <= before {
            break (scope, bound);
        }
        declarations = scope
            .modules
            .into_iter()
            .zip(bound)
            .map(|(declarations, bound)| Declarations { bound, ..declarations })
            .collect();
    };
    if let Some((module, bound)) =
        modules.iter().zip(&bound).find(|(_, bound)| !bound.diagnostics.is_empty())
    {
        let diagnostics = bound.diagnostics.items().to_vec();
        return Err(CompileError::Binding { module: module.name.to_owned(), diagnostics });
    }
    let later = bound.iter().zip(modules).enumerate().find(|(index, (bound, module))| {
        declarations_name_a_module(module, bound, &|named| named > *index)
    });
    if let Some((index, _)) = later {
        scope.forward_types.borrow_mut().insert(index);
    }
    if let Some(&index) = scope.forward_types.borrow().first() {
        let module = modules[index].name.to_owned();
        return Err(Unsupported::ModuleOrder { module }.into());
    }
    if let Some((index, name)) = scope.ambiguous_names.borrow().first() {
        let (module, name) = (modules[*index].name.to_owned(), name.clone());
        return Err(CompileError::AmbiguousName { module, name });
    }
    if let Some((index, name)) = scope.ambiguous_types.borrow().first() {
        let (module, name) = (modules[*index].name.to_owned(), name.clone());
        return Err(Unsupported::TypeName { module, name }.into());
    }
    let named = scope.named_types.into_inner();
    Ok(Bindings { bound, named, classes: scope.class_types.into_inner() })
}

/// How many constants and `Enum` members of the module have a known value.
fn known_constants(bound: &BoundModule) -> usize {
    let variables = (0..bound.module_vars.len()).map(ExternalDecl::Var);
    let members = bound.enum_decls.iter().enumerate().flat_map(|(enum_idx, e)| {
        (0..e.members.len())
            .map(move |member_idx| ExternalDecl::EnumMember { enum_idx, member_idx })
    });
    variables.chain(members).filter(|decl| bound.constant(decl).is_some()).count()
}

/// A module's code and the places it has in the object file.
struct Laid {
    code: ModuleCode,
    /// The arena of its records: the object information, then a stub per procedure.
    arena: ArenaId,
    data_base: u32,
    /// Where its data starts in uninitialised storage.
    storage: u32,
    /// Where the storage of its `Static` locals starts, if it has any. It follows the module's
    /// data and comes before the next module's.
    statics: Option<u32>,
    /// Set for a class module.
    class: Option<Class>,
    /// The procedures of a class.
    methods: ClassMethods,
    /// The record of each procedure's stub. A `Declare` has no code, so it has none.
    stubs: Vec<Option<usize>>,
}

#[derive(Clone, Copy)]
struct Class {
    identity: ClassIdentity,
    attributes: ClassAttributes,
    /// A procedure of it is written `Friend` or `Static`.
    qualified: bool,
}

impl Laid {
    fn stub(&self, procedure: usize) -> Ref {
        let record = self.stubs[procedure].expect("only a procedure with code is called");
        Ref { arena: self.arena, record, offset: 0 }
    }
}

/// Where a module stands in its project.
struct Place<'a> {
    index: u16,
    /// In the project's code page.
    name: &'a [u8],
    object_table: Ref,
    descriptor: Ref,
    code_page: &'static Encoding,
    code_page_id: u16,
    locale: u32,
}

/// Where the object information counts the classes its variables make.
const CREATED_CLASSES: std::ops::Range<usize> = 0x2C..0x2E;

fn compile_module(
    builder: &mut ObjectBuilder,
    shared: &mut Shared,
    tables: &mut ProjectTables,
    sources: &[ModuleSource],
    typed: &[TypedModule],
    modules: &[Laid],
    place: &Place,
) -> Result<(ModuleEntry, ModuleOutput), CompileError> {
    let names = &mut tables.names;
    let index = usize::from(place.index);
    let source = &sources[index];
    let bound = typed[index].bound;
    let own = &modules[usize::from(place.index)];
    let code = &own.code;

    let early = shared.early.remove(&index);
    let (sections, early_data) = match early {
        Some(early) => (early.sections, Some(early.data)),
        None => (ModuleSections::add(builder, bound, own.class.is_some()), None),
    };
    let section = sections.module;
    let arena = shared.arenas.push(TypeArena { section, records: Vec::new() });
    assert_eq!(arena.0, own.arena.0, "one arena per module, in order");
    let private = sections
        .private
        .map(|section| shared.arenas.push(TypeArena { section, records: Vec::new() }));
    // The object information comes first in the module's records; the stubs follow it.
    let info = Ref { arena, record: 0, offset: 0 };
    // The classes that `As New` variables make are the first constants of a class.
    let references = match own.class {
        Some(_) => class_references(source.context, bound, typed[index].classes),
        None => Vec::new(),
    };
    let created: Vec<Ref> = references
        .iter()
        .filter(|reference| reference.creating)
        .map(|reference| object_info_of(&modules[reference.class]))
        .collect();
    let mut constants = ConstantTable::new();
    let creations: Vec<u16> = created.iter().map(|&class| constants.intern(class)).collect();
    let (compare_flags, option) = match bound.option_compare {
        CompareMode::Binary => (0, ModuleOption::Neither),
        CompareMode::Text => (COMPARES_TEXT, ModuleOption::TextCompare),
        CompareMode::Database => (COMPARES_DATABASE, ModuleOption::DatabaseCompare),
    };
    if early_data.is_none() {
        declare_types(shared, source, typed, index)?;
    }
    let class = own.class.map(|class| {
        let (arenas, data) = (&mut shared.arenas, &mut shared.data);
        let facts =
            ClassFacts::intern(arenas, data, names, &class.identity, place.name, own.data_base);
        (facts, class.attributes)
    });
    if own.class.is_some_and(|class| class.attributes.public) {
        let names = project_names(&typed[index], sources);
        class_declarations::declarations(source, bound, &names)?;
    }
    // A class's variables are in its instances, everything else's in the module's data.
    let (instance, places, size) = match class {
        Some(_) => {
            let mut creations = creations.iter();
            let targets = references
                .iter()
                .map(|reference| {
                    let creation = reference.creating.then(|| Creation {
                        constant: *creations.next().expect("an entry for each creation"),
                        table: Ref { offset: CONSTANT_TABLE, ..info },
                    });
                    let object_info = object_info_of(&modules[reference.class]);
                    (reference.var_idx, ClassTarget { object_info, creation })
                })
                .collect();
            let ClassVariables { layout, places, public } =
                class_instance(source, bound, typed[index].named, &targets, code)?;
            let size = layout.size;
            (Some((layout, public)), places, size)
        }
        None => (None, data_places(code), code.data.size),
    };
    if early_data.is_none() {
        declare_records(shared, source, bound, index, place.code_page)?;
    }
    // A class's public variables are described before its data entries are recorded. Their
    // names are converted first, so that a name that cannot be leaves no records.
    let members: Vec<PublicMember> =
        instance.iter().flat_map(|(_, public)| public.iter().flatten().cloned()).collect();
    let mut spelled = Vec::with_capacity(members.len());
    for member in &members {
        spelled.push(names.intern(&mut shared.arenas, &encode(&member.name, place.code_page)?));
    }
    // The names of a class's `Public` procedures are made along with those of its variables.
    let method_names = own.methods.intern_names(
        &mut shared.arenas,
        names,
        &mut tables.parameter_names,
        place.code_page,
    )?;
    let data = match early_data {
        Some(data) => data,
        None => module_data(shared, source, typed, index, &places, size)?,
    };
    // Where the classes `As New` variables make stand among the constants of code that has
    // some of its own is not implemented.
    if !creations.is_empty() && !code.constants.is_empty() {
        let module = source.name.to_owned();
        return Err(Unsupported::ClassMember { module }.into());
    }
    // What the module declares has its records ahead of what its procedures' code refers to.
    let interface = class.as_ref().map(|(facts, _)| facts.interface);
    let mut records_defined_early = false;
    let mut define = |shared: &mut Shared, declaring: usize| {
        // A module up to this one, or already defined, has nothing left to make.
        if declaring <= index || shared.early.contains_key(&declaring) {
            return Ok(());
        }
        let before = record_count(&shared.arenas);
        let pair = (index, declaring);
        define_early(builder, shared, sources, typed, modules, pair, place.code_page)?;
        records_defined_early |= record_count(&shared.arenas) != before;
        Ok(())
    };
    let codes =
        enter_constants(&mut constants, shared, source, modules, index, interface, &mut define)?;
    // Whether what a procedure's variables need recorded stands ahead of the definitions made
    // during the calls after it, or behind them, is not implemented.
    if records_defined_early
        && locals_need_records(source, typed, code, &codes, place, &shared.arenas)?
    {
        let module = source.name.to_owned();
        return Err(Unsupported::ModuleOrder { module }.into());
    }
    let mut kinds =
        Kinds { modules: typed, index, arenas: &mut shared.arenas, tables: &mut shared.data };
    let procedures = procedures(source, bound, code, codes, place, &mut kinds)?
        .into_iter()
        .enumerate()
        .map(|(index, mut procedure)| {
            // A class with a `Declare` is refused, so its procedures and their code go by the same index.
            procedure.flags |= compare_flags | own.methods.handler_flags(index);
            Ok((procedure.flags, procedure.assemble(info)?))
        })
        .collect::<Result<Vec<_>, ProcedureError>>()?;

    let statics = match own.statics {
        Some(storage) => {
            let (arenas, tables) = (&mut shared.arenas, &mut shared.data);
            let mut kinds = Kinds { modules: typed, index, arenas, tables };
            let variables = static_variables(source, bound, code, &mut kinds)?;
            let data = shared.data.intern(&mut shared.arenas, code.statics.size, &variables)?;
            Some(ModuleStatics { data, storage })
        }
        None => None,
    };

    let mut slots = Vec::new();
    let mut records = Vec::new();
    let mut outputs = Vec::new();
    let mut flagged = 0;
    // The stubs of a class's `Public` variables are ahead of those of its procedures, and so
    // are their places in its function table.
    let mut entries = Vec::new();
    let mut descriptions = Vec::new();
    if let Some((_, public)) = &instance {
        let mut described = members.iter().zip(member_places(&members)).zip(spelled);
        for variable in public {
            descriptions.push(variable.as_ref().map(|_| {
                let ((member, place), name) =
                    described.next().expect("every public variable was listed");
                // The object information goes ahead of these records.
                let record = Ref { arena, record: records.len() + 1, offset: 0 };
                records.push(accessors(member));
                entries.extend(member_entries(member, record).map(Some));
                description(member, place, name)
            }));
        }
    }
    // Where in a class's function table each procedure's entry goes.
    let mut table = Vec::new();
    // The handlers of `Initialize` and `Terminate`.
    let mut handlers = [None, None];
    let mut procedures = procedures.into_iter();
    let mut procedure_sections = sections.procedures.into_iter();
    for (proc, lowered) in bound.procs.iter().zip(&code.procs) {
        // A `Declare` takes its place among the procedures and has no code.
        if proc.body == u32::MAX {
            slots.push(None);
            continue;
        }
        let (flags, descriptor) = procedures.next().expect("a procedure for each body");
        let section = procedure_sections.next().expect("a section for each body");
        let code_len = u16::try_from(lowered.code.len().next_multiple_of(4))
            .map_err(|_| ProcedureError::TooLarge)?;
        let code = ProcCode { section, code_len };
        let spelled = encode(source.context.sym_name(proc.sym_id as usize), place.code_page)?;
        if own.class.is_some() {
            let method = slots.len();
            // The object information goes ahead of these records.
            let at = Ref { arena, record: records.len() + 1, offset: 0 };
            let sub = &own.methods.subs[method];
            let (record, entry) = stub_and_entry(place.name, &spelled, sub, code, at);
            records.push(record);
            table.push((own.methods.places[method].slot, entry));
            if let Some(event) = sub.handles {
                handlers[event as usize] = Some(sink_entry(at));
            }
        } else {
            records.push(procedure_stub(place.name, &spelled, kind(proc), place.code_page, code));
        }
        slots.push(Some(code));
        outputs.push((section, Some(descriptor)));
        flagged += u16::from(flags & COUNTED_PROCEDURE != 0);
    }
    let object_info = StandardModule {
        index: place.index,
        object_table: place.object_table,
        descriptor: place.descriptor,
        data_base: own.data_base,
        slots,
        flagged_procedures: flagged,
        constants: &constants,
    }
    .object_info();
    let object_info = match (&class, private, &instance) {
        (Some((class, attributes)), Some(private), Some((layout, _))) => {
            let at = Ref { arena: private, record: 0, offset: 0 };
            table.sort_by_key(|&(slot, _)| slot);
            entries.extend(table.into_iter().map(|(_, entry)| Some(entry)));
            let methods = own.methods.descriptions(&method_names, &|name| {
                let class = sources.iter().position(|module| module.name == name);
                object_info_of(&modules[class.expect("a class of the project")])
            });
            let object =
                ClassFacts::private_object(info, attributes.creatable, layout, descriptions, methods);
            let body = Body::PrivateObject(Box::new(object));
            shared.arenas.0[private.0].records = vec![Record { name: None, body }];
            let mut object_info = class.object_info(object_info, at, entries, handlers);
            let Body::ObjectInfo(facts) = &mut object_info.body else {
                unreachable!("an object information record");
            };
            // How many of the first constants are classes that variables make.
            let distinct = creations.iter().max().map_or(0, |last| last + 1);
            facts.data[CREATED_CLASSES].copy_from_slice(&distinct.to_le_bytes());
            object_info
        }
        _ => object_info,
    };
    records.insert(0, object_info);
    // The number of procedures fits, or their places would not have been found.
    let method_count = own.methods.subs.len() as u32;
    if own.class.is_some() {
        tables.set_method_names(place.index, method_names.procedures);
    }
    shared.arenas.0[arena.0].records = records;

    let entry = ModuleEntry {
        info,
        data,
        storage: own.storage,
        statics,
        method_count: if class.is_some() { method_count } else { source.method_count },
        word_24: place.code_page_id.into(),
        option,
        class: class.is_some(),
        public: own.class.is_some_and(|class| class.attributes.public),
    };
    Ok((entry, ModuleOutput { arena, second_arena: private, procedures: outputs }))
}

/// Enters each of the code's operands in the module's constant table, and gives the code of
/// each procedure with its operands numbered by that table: operands the code tells apart,
/// as two `Declare`s of one import, can name one entry.
fn enter_constants(
    table: &mut ConstantTable,
    shared: &mut Shared,
    source: &ModuleSource,
    modules: &[Laid],
    index: usize,
    interface: Option<Ref>,
    define: &mut dyn FnMut(&mut Shared, usize) -> Result<(), CompileError>,
) -> Result<Vec<Vec<u8>>, CompileError> {
    let own = &modules[index];
    let code = &own.code;
    let mut entries = Vec::with_capacity(code.constants.len());
    for constant in &code.constants {
        entries.push(match constant {
            Operand::Str(value) => shared.literals.intern(&mut shared.arenas, value).into(),
            // A class calls its procedures through its function table, not by their stubs.
            Operand::Procedure(index) if own.class.is_none() => own.stub(*index).into(),
            // The first call of a procedure or `Declare` of a module listed later defines
            // that module there and then, so its records stand among the caller's literals.
            Operand::ModuleProcedure { module, proc_idx } => {
                define(shared, *module)?;
                modules[*module].stub(*proc_idx).into()
            }
            Operand::ModuleVariable { module, var_idx } => {
                let other = &modules[*module];
                let variable = other.code.data.variables.iter().find(|v| v.var_idx == *var_idx);
                let variable = variable.expect("a variable that is named is laid out");
                ConstantEntry::Storage(other.storage + u32::from(variable.offset))
            }
            Operand::Declare { module, proc_idx } => {
                let declaring = module.unwrap_or(index);
                define(shared, declaring)?;
                shared.declared[&(declaring, *proc_idx)].into()
            }
            // A class names its own procedures by its default interface.
            Operand::OwnInterface if interface.is_some() => {
                interface.expect("checked by the guard").into()
            }
            other => {
                let module = source.name.to_owned();
                let constant = other.clone();
                return Err(Unsupported::Constant { module, constant }.into());
            }
        });
    }
    // Every use is entered, in code order: the table's capacity depends on the uses.
    let numbered = |procedure: &Lowered| {
        let mut bytes = procedure.code.clone();
        for used in &procedure.constants {
            let entry = table.intern(entries[usize::from(used.index)]);
            let at = used.offset as usize;
            bytes[at..at + 2].copy_from_slice(&entry.to_le_bytes());
        }
        bytes
    };
    Ok(code.procs.iter().map(numbered).collect())
}

pub(crate) fn kind(proc: &BoundProc) -> ProcedureKind {
    match proc.kind {
        ProcKind::Sub => ProcedureKind::Sub,
        ProcKind::Function => ProcedureKind::Function,
        ProcKind::PropGet => ProcedureKind::PropertyGet,
        ProcKind::PropLet => ProcedureKind::PropertyLet,
        ProcKind::PropSet => ProcedureKind::PropertySet,
    }
}

fn procedures(
    source: &ModuleSource,
    bound: &BoundModule,
    code: &ModuleCode,
    codes: Vec<Vec<u8>>,
    place: &Place,
    kinds: &mut Kinds,
) -> Result<Vec<Procedure>, CompileError> {
    let procs = bound.procs.iter().zip(codes).zip(&code.frames);
    procs
        .enumerate()
        .filter_map(|(index, ((_, bytes), frame))| match frame {
            ProcedureFrame::Laid(info) => Some((index, bytes, info)),
            ProcedureFrame::External => None,
        })
        .map(|(index, bytes, info)| {
            Ok(Procedure {
                code: bytes,
                parameters_end: info.parameters_end,
                frame_low: info.frame_low,
                result: info
                    .result
                    .as_ref()
                    .map(|r| frame_slot(source, bound, index, r, kinds))
                    .transpose()?,
                locals: locals(source, bound, index, info, place, kinds)?,
                temporaries: temporaries(&info.temporaries, true),
                statement_temporaries: temporaries(&info.temporaries, false),
                line_numbers: info
                    .line_labels
                    .iter()
                    .map(|label| LineNumber { code_offset: label.code_offset, line: label.line })
                    .collect(),
                wide_operands: info.wide_operands.clone(),
                ..Procedure::default()
            })
        })
        .collect()
}

/// The entries of the temporaries that own what they hold: those kept for the whole procedure, or
/// those one statement is done with. Each table lists strings, then objects, then variants.
fn temporaries(lists: &[TemporaryList], held: bool) -> Vec<Slot> {
    let mut lists: Vec<_> = lists.iter().filter(|list| list.held == held).collect();
    lists.sort_by_key(|list| list.kind);
    lists
        .into_iter()
        .filter_map(|list| {
            let kind = match list.kind {
                TemporaryKind::String => SlotKind::Text,
                TemporaryKind::Object => SlotKind::Object,
                TemporaryKind::Variant => SlotKind::Variant,
                TemporaryKind::PlainVariant
                | TemporaryKind::Short
                | TemporaryKind::Long
                | TemporaryKind::Eight => return None,
            };
            Some(list.offsets.iter().map(move |&offset| Slot {
                offset,
                number: Some(TEMPORARY_NUMBER),
                number_hidden: false,
                kind: kind.clone(),
            }))
        })
        .flatten()
        .collect()
}

/// The frame entries of a procedure's locals, in the order they are listed in.
fn locals(
    source: &ModuleSource,
    bound: &BoundModule,
    procedure: usize,
    info: &FrameInfo,
    place: &Place,
    kinds: &mut Kinds,
) -> Result<Vec<Slot>, CompileError> {
    let name = |local: &FrameVariable| source.context.sym_name(local.sym_id as usize);
    order_locals(info.locals.iter().collect(), |local| name(local), place.locale, place.code_page)
        .into_iter()
        .map(|local| frame_slot(source, bound, procedure, local, kinds))
        .collect()
}

/// The frame entry of one variable.
fn frame_slot(
    source: &ModuleSource,
    bound: &BoundModule,
    procedure: usize,
    variable: &FrameVariable,
    kinds: &mut Kinds,
) -> Result<Slot, CompileError> {
    let declared = Declared {
        vba_type: &variable.vba_type,
        fixed_length: variable.fixed_string_len,
        dimensions: variable.array_dims,
        bounds: bound.procs[procedure].locals[variable.local_idx].array_bounds.as_deref(),
    };
    Ok(slot(variable.offset, release_kind(source, kinds, &declared)?))
}

fn release_kind(
    source: &ModuleSource,
    kinds: &mut Kinds,
    declared: &Declared,
) -> Result<SlotKind, CompileError> {
    kinds.slot_kind(declared).map_err(|error| kind_error(source, error, declared.vba_type))
}

fn kind_error(source: &ModuleSource, error: KindError, vba_type: &VbaType) -> CompileError {
    let module = source.name.to_owned();
    match error {
        KindError::ArrayTooLarge => Unsupported::ArrayTooLarge { module },
        KindError::Unsupported => {
            Unsupported::VariableType { module, vba_type: vba_type.clone() }
        }
    }
    .into()
}

/// The entries of the module's variables, in declaration order.
fn variables(
    source: &ModuleSource,
    bound: &BoundModule,
    places: &[(usize, u16)],
    kinds: &mut Kinds,
) -> Result<Vec<Slot>, CompileError> {
    places
        .iter()
        .map(|&(var_idx, offset)| data_slot(source, &bound.module_vars[var_idx], offset, kinds))
        .collect()
}

/// Each module variable and its offset in the module's data, in declaration order.
fn data_places(code: &ModuleCode) -> Vec<(usize, u16)> {
    let mut places: Vec<_> =
        code.data.variables.iter().map(|variable| (variable.var_idx, variable.offset)).collect();
    places.sort_by_key(|&(var_idx, _)| var_idx);
    places
}

/// The variables of a class.
/// A `Public` variable of a class that is declared with a class of the project.
struct ClassReference {
    var_idx: usize,
    /// The module of the class it is declared with.
    class: usize,
    /// Declared `As New`.
    creating: bool,
}

/// The `Public` variables of a class declared with a class of the project, in declaration order.
fn class_references(
    context: &ScannerContext,
    bound: &BoundModule,
    classes: &ClassNames,
) -> Vec<ClassReference> {
    bound
        .module_vars
        .iter()
        .enumerate()
        .filter(|(_, var)| {
            var.is_public && var.array_dims.is_none() && var.fixed_string_len.is_none()
        })
        .filter_map(|(var_idx, var)| {
            let VbaType::UserDefined(written) = var.vba_type else {
                return None;
            };
            let written = context.sym_name(written as usize).to_lowercase();
            let class = *classes.get(&written)?;
            Some(ClassReference { var_idx, class, creating: var.is_new })
        })
        .collect()
}

/// Whether the module `name` comes after module `index`.
fn later(modules: &[ModuleSource], index: usize, name: &str) -> bool {
    modules.iter().skip(index + 1).any(|module| module.name == name)
}

/// The object information record of a module.
fn object_info_of(module: &Laid) -> Ref {
    Ref { arena: module.arena, record: 0, offset: 0 }
}

struct ClassVariables {
    layout: InstanceLayout,
    places: Vec<(usize, u16)>,
    /// One item per variable in declaration order, set for those that are `Public`.
    public: Vec<Option<PublicMember>>,
}

/// The layout of an instance of a class, and each of its variables with its offset there, in
/// declaration order.
///
fn class_instance(
    source: &ModuleSource,
    bound: &BoundModule,
    named: &NamedTypes,
    classes: &HashMap<usize, ClassTarget>,
    code: &ModuleCode,
) -> Result<ClassVariables, CompileError> {
    let mut declared: Vec<&ModuleVariable> = code.data.variables.iter().collect();
    declared.sort_by_key(|variable| variable.var_idx);
    let public_types = declared
        .iter()
        .map(|v| {
            let var = &bound.module_vars[v.var_idx];
            if !var.is_public {
                // Only `Public` variables of a class are compiled with a class type.
                return match var.vba_type {
                    VbaType::UserDefined(written) if bound.class_field_info.contains_key(&written) => {
                        Err(Unsupported::ClassMember { module: source.name.to_owned() }.into())
                    }
                    _ => Ok(None),
                };
            }
            let fixed = var.array_dims.is_some() || var.fixed_string_len.is_some();
            let name = source.context.sym_name(var.sym_id as usize);
            if let Some(&class) = classes.get(&v.var_idx) {
                return Ok(Some((name, class.public_type(), Some(class))));
            }
            let ty = match var.vba_type {
                VbaType::UserDefined(written) if !bound.class_field_info.contains_key(&written) => {
                    let written = source.context.sym_name(written as usize).to_lowercase();
                    match named.get(&written) {
                        Some((_, ExternalDecl::Enum(_))) => &VbaType::Long,
                        _ => &var.vba_type,
                    }
                }
                _ => &var.vba_type,
            };
            public_type(ty).filter(|_| !fixed).map(|ty| Some((name, ty, None))).ok_or_else(|| {
                let (module, name) = (source.name.to_owned(), name.to_owned());
                CompileError::from(Unsupported::PublicClassVariable { module, name })
            })
        })
        .collect::<Result<Vec<_>, _>>()?;
    let items: Vec<DataItem> = declared
        .iter()
        .map(|variable| DataItem {
            kind: variable.kind.clone(),
            is_public: bound.module_vars[variable.var_idx].is_public,
        })
        .collect();
    let layout = instance_layout(&items).map_err(|error| match error {
        LayoutError::TooLarge => Unsupported::InstanceTooLarge { module: source.name.to_owned() },
        LayoutError::Empty => {
            unreachable!("the module's data, laid out before, holds every variable")
        }
    })?;
    let mut places: Vec<_> =
        layout.placements.iter().map(|&(i, offset)| (declared[i].var_idx, offset)).collect();
    places.sort_by_key(|&(var_idx, _)| var_idx);
    // `places` and `public_types` are both in declaration order.
    let public = public_types
        .iter()
        .zip(&places)
        .enumerate()
        .map(|(position, (public, &(_, offset)))| {
            // The variables fit in an instance, so their positions fit.
            let position = position as u16;
            public.map(|(name, ty, class)| {
                PublicMember { name: name.to_owned(), ty, position, offset, class }
            })
        })
        .collect();
    Ok(ClassVariables { layout, places, public })
}

/// The entries of the module's `Static` locals, in the order of their places.
fn static_variables(
    source: &ModuleSource,
    bound: &BoundModule,
    code: &ModuleCode,
    kinds: &mut Kinds,
) -> Result<Vec<Slot>, CompileError> {
    let mut laid: Vec<&StaticVariable> = code.statics.variables.iter().collect();
    laid.sort_by_key(|variable| variable.offset);
    laid.into_iter()
        .map(|variable| {
            let var = &bound.procs[variable.proc_idx].locals[variable.local_idx];
            data_slot(source, var, variable.offset, kinds)
        })
        .collect()
}

/// The entry of a variable at `offset` of one of the module's blocks of data.
fn data_slot(
    source: &ModuleSource,
    var: &BoundVar,
    offset: u16,
    kinds: &mut Kinds,
) -> Result<Slot, CompileError> {
    let declared = Declared {
        vba_type: &var.vba_type,
        fixed_length: var.fixed_string_len,
        dimensions: var.array_dims,
        bounds: var.array_bounds.as_deref(),
    };
    // The entry holds the offset as a 16-bit pattern.
    Ok(slot(offset as i16, release_kind(source, kinds, &declared)?))
}

#[cfg(test)]
#[path = "tests/temporaries.rs"]
mod temporary_tests;
