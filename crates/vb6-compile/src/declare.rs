//! The records of a project's `Declare` statements.

use std::collections::HashMap;

use vb6_image::{ArenaId, Arenas, Body, CopyKind, Declare, Record, Ref};
use vb6_syntax::frontend::ast::{AstLit, ExprArena, ExprNode, NodeId};

use crate::compile::{encode, ModuleSource};
use crate::{CompileError, Unsupported};

/// The bytes of a record and of the entry stub that follows it.
const RECORD_LEN: usize = 0x34;
/// Where a record holds the ordinal and the flag word, and the flag of an import by ordinal.
const ORDINAL: usize = 0x08;
const FLAGS: usize = 0x0A;
const BY_ORDINAL: u16 = 2;
/// The most bytes of a library and of a function name.
const LIBRARY_LIMIT: usize = 255;
const FUNCTION_LIMIT: usize = 1023;

/// What a `Declare` imports from its library.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
enum Function {
    Name(Vec<u8>),
    Ordinal(u16),
}

/// One `Declare` statement, its text in the project's code page.
#[derive(Debug)]
pub(crate) struct DeclaredImport {
    library: Vec<u8>,
    function: Function,
}

/// The `Declare` statements of a module in the order they are written.
pub(crate) fn declarations<'a>(arena: &'a ExprArena, top: &[NodeId]) -> Vec<&'a ExprNode> {
    fn collect<'a>(arena: &'a ExprArena, nodes: &[NodeId], found: &mut Vec<&'a ExprNode>) {
        for &node in nodes {
            match arena.get(node) {
                node @ ExprNode::DeclareDecl { .. } => found.push(node),
                ExprNode::Block { stmts } => collect(arena, stmts, found),
                _ => {}
            }
        }
    }
    let mut found = Vec::new();
    collect(arena, top, &mut found);
    found
}

fn text(arena: &ExprArena, node: NodeId) -> Option<&str> {
    match arena.get(node) {
        ExprNode::Literal { lit: AstLit::Str(text) } => Some(text),
        _ => None,
    }
}

/// Refuses a project in which a library name, or the name of a function declared without an
/// `Alias`, is also written with other letter case: which spelling the program then holds is not
/// implemented.
pub(crate) fn check_spellings(
    project_name: &str,
    modules: &[ModuleSource],
) -> Result<(), CompileError> {
    let mut written: Vec<&str> = Vec::new();
    for module in modules {
        for node in declarations(module.arena, module.top) {
            let ExprNode::DeclareDecl { name, lib, alias, .. } = *node else { continue };
            let name = module.context.sym_name(name as usize);
            written.extend(text(module.arena, lib));
            if alias.and_then(|alias| text(module.arena, alias)).is_none_or(|alias| alias == name) {
                written.push(name);
            }
        }
    }
    let Some(context) = modules.first().map(|module| module.context) else { return Ok(()) };
    let mut spellings: HashMap<String, &str> = HashMap::new();
    for &name in &written {
        if *spellings.entry(context.name_key(name)).or_insert(name) != name {
            return Err(Unsupported::DeclareSpelling { name: name.to_owned() }.into());
        }
    }
    if spellings.is_empty() {
        return Ok(());
    }
    let others = modules.iter().flat_map(|module| {
        let symbols = 0..module.context.symbol_count();
        symbols.map(|id| module.context.sym_name(id)).chain([module.name])
    });
    for other in others.chain([project_name]) {
        match spellings.get(&context.name_key(other)) {
            Some(&name) if name != other => {
                return Err(Unsupported::DeclareSpelling { name: name.to_owned() }.into());
            }
            _ => {}
        }
    }
    Ok(())
}

/// What one `Declare` statement imports.
pub(crate) fn import(
    source: &ModuleSource,
    node: &ExprNode,
    code_page: &'static encoding_rs::Encoding,
) -> Result<DeclaredImport, CompileError> {
    let module = || source.name.to_owned();
    let ExprNode::DeclareDecl { name, lib, alias, .. } = *node else {
        unreachable!("a Declare statement");
    };
    let name = source.context.sym_name(name as usize);
    let library = text(source.arena, lib).unwrap_or_default();
    let library = encode(library, code_page)?;
    let written = alias.and_then(|alias| text(source.arena, alias)).unwrap_or(name);
    let function = match written.strip_prefix('#') {
        Some(digits) => {
            let ordinal = digits
                .bytes()
                .all(|byte| byte.is_ascii_digit())
                .then(|| digits.parse::<i16>().ok())
                .flatten()
                .ok_or_else(|| Unsupported::DeclareOrdinal {
                    module: module(),
                    alias: written.to_owned(),
                })?;
            Function::Ordinal(ordinal.unsigned_abs())
        }
        None => Function::Name(encode(written, code_page)?),
    };
    let too_long = matches!(&function, Function::Name(name) if name.len() > FUNCTION_LIMIT);
    if library.is_empty() || library.len() > LIBRARY_LIMIT || too_long {
        return Err(Unsupported::DeclareText { module: module() }.into());
    }
    Ok(DeclaredImport { library, function })
}

/// The `Declare` records of a project, all in one arena: one for each function of a library,
/// and one for each text they name.
#[derive(Debug)]
pub(crate) struct DeclareRecords {
    arena: ArenaId,
    texts: HashMap<Vec<u8>, usize>,
    records: HashMap<(Vec<u8>, Function), usize>,
}

impl DeclareRecords {
    pub fn new(arena: ArenaId) -> Self {
        DeclareRecords { arena, texts: HashMap::new(), records: HashMap::new() }
    }

    /// Appends the records of `import` that are not yet there.
    pub fn intern(&mut self, arenas: &mut Arenas, import: DeclaredImport) -> Ref {
        let key = (import.library, import.function);
        let arena = self.arena;
        if let Some(&record) = self.records.get(&key) {
            return Ref { arena, record, offset: 0 };
        }
        let library = self.text(arenas, &key.0);
        let mut data = vec![0; RECORD_LEN];
        let function = match &key.1 {
            Function::Name(name) => Some(self.text(arenas, name)),
            Function::Ordinal(ordinal) => {
                data[ORDINAL..ORDINAL + 2].copy_from_slice(&ordinal.to_le_bytes());
                data[FLAGS..FLAGS + 2].copy_from_slice(&BY_ORDINAL.to_le_bytes());
                None
            }
        };
        let body = Body::Declare(Declare::Dynamic { data, library: Some(library), function });
        let records = &mut arenas.0[arena.0].records;
        records.push(Record { name: None, body });
        let record = records.len() - 1;
        self.records.insert(key, record);
        Ref { arena, record, offset: 0 }
    }

    /// Byte count with the terminating zero, the bytes and the zero, filled to a multiple of four.
    fn text(&mut self, arenas: &mut Arenas, value: &[u8]) -> Ref {
        let arena = self.arena;
        let record = *self.texts.entry(value.to_vec()).or_insert_with(|| {
            let length = u32::try_from(value.len() + 1).expect("a name is shorter than 4 GiB");
            let mut data = length.to_le_bytes().to_vec();
            data.extend(value);
            data.push(0);
            data.resize(data.len().next_multiple_of(4), 0);
            let records = &mut arenas.0[arena.0].records;
            records.push(Record { name: None, body: Body::Copy { kind: CopyKind::Type12, data } });
            records.len() - 1
        });
        Ref { arena, record, offset: 0 }
    }
}
