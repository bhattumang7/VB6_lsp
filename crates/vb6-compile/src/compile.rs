//! A project of standard modules, from its bound modules to the bytes of its object file.

use std::fmt;

use encoding_rs::Encoding;
use vb6_codegen::module_data::DataKind;
use vb6_codegen::{
    lower_module, Constant as Operand, FrameInfo, FrameVariable, LowerError, ModuleCode,
    ModuleVariable, ProcCode as Lowered, ProcedureFrame,
};
use vb6_image::{
    ArenaId, Arenas, Emitter, ImageError, ModuleOutput, ProcCode, Ref, TypeArena,
    PROJECT_HEADER_LEN,
};
use vb6_object::{ObjectBuilder, ObjectError, SectionFlags, SectionId};
use vb6_sema::frontend::ast::{ExprArena, ExprNode, NodeId, ProcKind};
use vb6_sema::frontend::scanner::ScannerContext;
use vb6_sema::sema::{BoundModule, BoundProc, VbaType};

use crate::{
    order_locals, procedure_stub, ConstantTable, LineNumber, ModuleDataRecords, ModuleEntry,
    ModuleOption, Procedure, ProcedureError, ProcedureKind, ProjectFacts, ProjectTables, Slot,
    SlotKind, StandardModule, StringLiterals,
};

const RUNTIME_LIBRARY: &[u8] = b"MSVBVM60.DLL";
/// Flags of the section holding a module's records.
const NAMED_DATA: u32 = 0x21;
/// Flags of a procedure's section.
const DATA: u32 = 1;
/// The bytes of uninitialised storage every module has besides its data.
const MODULE_STORAGE: u32 = 8;
/// The flag of a procedure descriptor that the object information counts.
const COUNTED_PROCEDURE: u16 = 8;

/// One standard module and what the project says about it. The names in `bound` are those of
/// `context`, and its expression nodes are those of `arena`.
pub struct ModuleSource<'a> {
    pub name: &'a str,
    pub bound: &'a BoundModule,
    pub arena: &'a ExprArena,
    pub context: &'a ScannerContext,
    /// The word the module's code addresses the module's data through.
    pub descriptor_word: u16,
    /// The member numbers of the module's variables, indexed like `bound.module_vars`. Only
    /// variables that have to be released need one.
    pub variable_numbers: Vec<Option<u16>>,
    /// The member numbers of each procedure's locals, indexed by procedure and then by local.
    /// Only locals that have to be released need one.
    pub local_numbers: Vec<Vec<Option<u16>>>,
    pub method_count: u32,
}

/// A project of standard modules.
pub struct ProjectSource<'a> {
    pub facts: ProjectFacts,
    /// The code page of every name in the program.
    pub code_page: &'static Encoding,
    /// The number of that code page, recorded in every module's descriptor.
    pub code_page_id: u16,
    /// The root record; the fields the project tables determine are filled in.
    pub header: [u8; PROJECT_HEADER_LEN],
    pub modules: Vec<ModuleSource<'a>>,
}

/// A part of a project that cannot be compiled.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Unsupported {
    /// A `Declare` statement.
    Declare { module: String },
    /// A `Function` or `Property Get`.
    Result { module: String, procedure: String },
    /// A procedure whose frame holds temporaries.
    Temporaries { module: String, procedure: String },
    /// A variable of a type whose frame or data entry cannot be described.
    VariableType { module: String, vba_type: VbaType },
    /// A variable that has to be released and for which no member number was given.
    MemberNumber { module: String },
    /// `Option Compare Text`: there is no code for text comparison.
    TextCompare { module: String },
    /// A `Static` local.
    Static { module: String },
    /// A constant of a kind there is no record for.
    Constant { module: String, constant: Operand },
    /// A name with characters the project's code page does not have.
    Name { name: String },
}

#[derive(Debug)]
pub enum CompileError {
    Lower { module: String, error: LowerError },
    Unsupported(Unsupported),
    Procedure(ProcedureError),
    Image(ImageError),
    Object(ObjectError),
}

impl fmt::Display for CompileError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            CompileError::Lower { module, error } => write!(f, "{module}: {error:?}"),
            CompileError::Unsupported(part) => write!(f, "not supported: {part:?}"),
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

fn encode(name: &str, code_page: &'static Encoding) -> Result<Vec<u8>, CompileError> {
    let (bytes, _, lossy) = code_page.encode(name);
    if lossy {
        return Err(Unsupported::Name { name: name.to_owned() }.into());
    }
    Ok(bytes.into_owned())
}

/// What releasing a variable of a type takes, as far as the type alone says.
fn slot_kind(vba_type: &VbaType, fixed_length: Option<u16>, array: bool) -> Option<SlotKind> {
    if array || fixed_length.is_some() {
        return None;
    }
    match vba_type {
        VbaType::Byte
        | VbaType::Boolean
        | VbaType::Integer
        | VbaType::Long
        | VbaType::Single
        | VbaType::Double
        | VbaType::Currency
        | VbaType::Date => Some(SlotKind::Plain),
        VbaType::String => Some(SlotKind::Text),
        VbaType::Variant => Some(SlotKind::Variant),
        VbaType::Object => Some(SlotKind::Object),
        VbaType::Decimal | VbaType::Any | VbaType::UserDefined(_) | VbaType::Array(_) => None,
    }
}

fn slot(offset: i16, number: Option<u16>, kind: SlotKind) -> Slot {
    Slot { offset, number, number_hidden: false, kind }
}

/// The records shared by the whole project.
struct Shared {
    arenas: Arenas,
    project: ArenaId,
    literals: StringLiterals,
    data: ModuleDataRecords,
}

/// Compiles a project into an object file.
///
/// `program` adds what starts the program, the entry point among it. It is given the section of
/// the project's root record, which the start-up data points at.
pub fn compile_project(
    project: ProjectSource,
    program: impl FnOnce(&mut ObjectBuilder, SectionId) -> Result<(), ObjectError>,
    file_name: &[u8],
    timestamp: u32,
) -> Result<Vec<u8>, CompileError> {
    let code_page = project.code_page;
    let code_page_id = project.code_page_id;
    let locale = project.facts.lcid;
    let names = project
        .modules
        .iter()
        .map(|module| encode(module.name, code_page))
        .collect::<Result<Vec<_>, _>>()?;

    let mut builder = ObjectBuilder::new(RUNTIME_LIBRARY);
    builder.set_code_page(code_page);
    let sections = Emitter::begin_project(&mut builder);
    let mut arenas = Arenas::default();
    let first = arenas.push(TypeArena { section: sections.project, records: Vec::new() });
    let second = arenas.push(TypeArena { section: sections.project_info, records: Vec::new() });
    let tables = ProjectTables::begin(&mut arenas, first, second, project.facts, &names);
    let mut shared = Shared {
        arenas,
        project: first,
        literals: StringLiterals::new(first),
        data: ModuleDataRecords::new(first),
    };

    let mut entries = Vec::new();
    let mut outputs = Vec::new();
    for (index, (module, name)) in (0u16..).zip(project.modules.iter().zip(&names)) {
        let place = Place {
            index,
            name,
            object_table: tables.object_table(),
            descriptor: tables.descriptor(index),
            code_page,
            code_page_id,
            locale,
        };
        let (entry, output) = compile_module(&mut builder, &mut shared, module, &place)?;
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
    let mut record = project.header;
    header.write_into(&mut record);
    builder.set_data(header.section, &record)?;
    program(&mut builder, header.section)?;
    Ok(builder.write(file_name, timestamp)?)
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

fn compile_module(
    builder: &mut ObjectBuilder,
    shared: &mut Shared,
    source: &ModuleSource,
    place: &Place,
) -> Result<(ModuleEntry, ModuleOutput), CompileError> {
    let module = || source.name.to_owned();
    if source.bound.procs.iter().any(|proc| proc.body == u32::MAX) {
        return Err(Unsupported::Declare { module: module() }.into());
    }
    if compares_text(source.arena) {
        return Err(Unsupported::TextCompare { module: module() }.into());
    }
    let code = lower_module(source.bound, source.arena, source.descriptor_word)
        .map_err(|error| CompileError::Lower { module: module(), error })?;

    let section = builder.add_section(SectionFlags(NAMED_DATA));
    let arena = shared.arenas.push(TypeArena { section, records: Vec::new() });
    // The object information comes first in the module's records; the stubs follow it.
    let info = Ref { arena, record: 0, offset: 0 };
    let stubs: Vec<Ref> =
        (1..=code.procs.len()).map(|record| Ref { arena, record, offset: 0 }).collect();
    let constants = constant_table(shared, source, &code, &stubs)?;
    let procedures = procedures(source, &code, place)?
        .iter()
        .map(|procedure| Ok((procedure.flags, procedure.assemble(info)?)))
        .collect::<Result<Vec<_>, ProcedureError>>()?;

    if code.statics.size != 0 {
        return Err(Unsupported::Static { module: module() }.into());
    }
    let size = code.data.size;
    let data = shared.data.intern(&mut shared.arenas, size, &variables(source, &code)?)?;
    let data_base = builder.reserve_uninitialized(MODULE_STORAGE);
    let storage = builder.reserve_uninitialized(size.into());

    let mut slots = Vec::new();
    let mut records = Vec::new();
    let mut outputs = Vec::new();
    let mut flagged = 0;
    for ((flags, descriptor), (proc, lowered)) in
        procedures.into_iter().zip(source.bound.procs.iter().zip(&code.procs))
    {
        let section = builder.add_section(SectionFlags(DATA));
        let code_len = u16::try_from(lowered.code.len().next_multiple_of(4))
            .map_err(|_| ProcedureError::TooLarge)?;
        let code = ProcCode { section, code_len };
        let spelled = encode(source.context.sym_name(proc.sym_id as usize), place.code_page)?;
        records.push(procedure_stub(place.name, &spelled, kind(proc), place.code_page, code));
        slots.push(Some(code));
        outputs.push((section, Some(descriptor)));
        flagged += u16::from(flags & COUNTED_PROCEDURE != 0);
    }
    let object_info = StandardModule {
        index: place.index,
        object_table: place.object_table,
        descriptor: place.descriptor,
        data_base,
        slots,
        flagged_procedures: flagged,
        constants: &constants,
    }
    .object_info();
    records.insert(0, object_info);
    shared.arenas.0[arena.0].records = records;

    let entry = ModuleEntry {
        info,
        data,
        storage,
        method_count: source.method_count,
        word_24: place.code_page_id.into(),
        option: ModuleOption::Neither,
    };
    Ok((entry, ModuleOutput { arena, second_arena: None, procedures: outputs }))
}

fn compares_text(arena: &ExprArena) -> bool {
    (0..arena.len() as u32)
        .any(|node| matches!(arena.get(NodeId(node)), ExprNode::OptionCompare { mode: 1 }))
}

/// The module's constant table, with a record for every entry of the code's operands.
fn constant_table(
    shared: &mut Shared,
    source: &ModuleSource,
    code: &ModuleCode,
    stubs: &[Ref],
) -> Result<ConstantTable, CompileError> {
    let mut records = Vec::with_capacity(code.constants.len());
    for constant in &code.constants {
        records.push(match constant {
            Operand::Str(value) => shared.literals.intern(&mut shared.arenas, value),
            Operand::Procedure(index) => stubs[*index],
            other => {
                let module = source.name.to_owned();
                let constant = other.clone();
                return Err(Unsupported::Constant { module, constant }.into());
            }
        });
    }
    // Every use is entered, in code order: the table's capacity depends on the uses.
    let mut table = ConstantTable::new();
    for used in code.procs.iter().flat_map(|procedure: &Lowered| &procedure.constants) {
        let index = table.intern(records[usize::from(used.index)]);
        assert_eq!(index, used.index, "operands are numbered in order of first use");
    }
    Ok(table)
}

fn kind(proc: &BoundProc) -> ProcedureKind {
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
    code: &ModuleCode,
    place: &Place,
) -> Result<Vec<Procedure>, CompileError> {
    let procs = source.bound.procs.iter().zip(&code.procs).zip(&code.frames);
    procs
        .enumerate()
        .map(|(index, ((proc, lowered), frame))| {
            let module = source.name.to_owned();
            let procedure = source.context.sym_name(proc.sym_id as usize).to_owned();
            let info = match frame {
                ProcedureFrame::Laid(info) => info,
                ProcedureFrame::External => return Err(Unsupported::Declare { module }.into()),
                ProcedureFrame::ResultNotLaidOut => {
                    return Err(Unsupported::Result { module, procedure }.into())
                }
            };
            if info.unlisted_temporaries {
                return Err(Unsupported::Temporaries { module, procedure }.into());
            }
            Ok(Procedure {
                code: lowered.code.clone(),
                parameters_end: info.parameters_end,
                frame_low: info.frame_low,
                locals: locals(source, index, info, place)?,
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

/// The frame entries of a procedure's locals, in the order they are listed in.
fn locals(
    source: &ModuleSource,
    procedure: usize,
    info: &FrameInfo,
    place: &Place,
) -> Result<Vec<Slot>, CompileError> {
    let name = |local: &FrameVariable| source.context.sym_name(local.sym_id as usize);
    let numbers = source.local_numbers.get(procedure);
    order_locals(info.locals.iter().collect(), |local| name(local), place.locale, place.code_page)
        .into_iter()
        .map(|local| {
            let module = || source.name.to_owned();
            let array = local.array_dims.is_some();
            let kind = slot_kind(&local.vba_type, local.fixed_string_len, array).ok_or_else(|| {
                let vba_type = local.vba_type.clone();
                Unsupported::VariableType { module: module(), vba_type }
            })?;
            let numbers = numbers.map_or(&[][..], Vec::as_slice);
            let number = member_number(source, numbers, local.local_idx, &kind)?;
            Ok(slot(local.offset, number, kind))
        })
        .collect()
}

fn member_number(
    source: &ModuleSource,
    numbers: &[Option<u16>],
    index: usize,
    kind: &SlotKind,
) -> Result<Option<u16>, Unsupported> {
    match numbers.get(index) {
        Some(&number) => Ok(number),
        None if *kind == SlotKind::Plain => Ok(None),
        None => Err(Unsupported::MemberNumber { module: source.name.to_owned() }),
    }
}

/// What releasing a module variable takes.
fn data_slot_kind(kind: &DataKind) -> Option<SlotKind> {
    match kind {
        DataKind::Byte
        | DataKind::Boolean
        | DataKind::Integer
        | DataKind::Long
        | DataKind::Single
        | DataKind::Double
        | DataKind::Currency
        | DataKind::Date => Some(SlotKind::Plain),
        DataKind::String => Some(SlotKind::Text),
        DataKind::Variant => Some(SlotKind::Variant),
        DataKind::Object => Some(SlotKind::Object),
        DataKind::Decimal
        | DataKind::FixedString(_)
        | DataKind::DynamicArray
        | DataKind::FixedArray { .. }
        | DataKind::InlineArray { .. }
        | DataKind::Record(_) => None,
    }
}

/// The entries of the module's variables, in declaration order.
fn variables(source: &ModuleSource, code: &ModuleCode) -> Result<Vec<Slot>, CompileError> {
    let mut declared: Vec<&ModuleVariable> = code.data.variables.iter().collect();
    declared.sort_by_key(|variable| variable.var_idx);
    declared
        .into_iter()
        .map(|variable| {
            let kind = data_slot_kind(&variable.kind).ok_or_else(|| Unsupported::VariableType {
                module: source.name.to_owned(),
                vba_type: source.bound.module_vars[variable.var_idx].vba_type.clone(),
            })?;
            let number = member_number(source, &source.variable_numbers, variable.var_idx, &kind)?;
            // The entry holds the offset as a 16-bit pattern.
            Ok(slot(variable.offset as i16, number, kind))
        })
        .collect()
}
