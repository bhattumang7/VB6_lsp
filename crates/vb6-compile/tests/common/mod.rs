//! Compiles source text and reads the object file back.

#![allow(dead_code)]

use std::collections::HashMap;
use vb6_compile::*;
use vb6_image::PROJECT_HEADER_LEN;
use vb6_object::{Anchor, ObjectBuilder, ObjectError, SectionFlags, SectionId};
use vb6_sema::frontend::ast::{ExprArena, NodeId, NodeSpans};
use vb6_sema::frontend::parser::{ModuleKind, Parser};
use vb6_sema::frontend::scanner::ScannerContext;
use vb6_sema::sema::{bind, BoundModule};

pub struct Source {
    pub name: &'static str,
    pub context: ScannerContext,
    pub arena: ExprArena,
    pub top: Vec<NodeId>,
    pub spans: NodeSpans,
    pub visibility: HashMap<u32, bool>,
}

pub fn parse(name: &'static str, text: &str) -> Source {
    parse_bytes(name, text.as_bytes())
}

/// [`parse`] of text already in the project's code page.
pub fn parse_bytes(name: &'static str, text: &[u8]) -> Source {
    parse_as(ModuleKind::Standard, name, text)
}

/// [`parse_bytes`] of a module of the given kind.
pub fn parse_as(kind: ModuleKind, name: &'static str, text: &[u8]) -> Source {
    let mut context = ScannerContext::new(1, 1, 0x0409);
    context.intern_keywords();
    let mut arena = ExprArena::new();
    let mut parser = Parser::with_module_kind(&mut context, text, kind);
    let top = parser.parse_module(&mut arena);
    assert!(parser.diagnostics.is_empty(), "source has diagnostics: {}", String::from_utf8_lossy(text));
    let spans = std::mem::take(&mut parser.node_spans);
    let visibility = std::mem::take(&mut parser.decl_public);
    drop(parser);
    Source { name, context, arena, top, spans, visibility }
}

impl Source {
    /// The module bound on its own.
    pub fn bound(&self) -> BoundModule {
        bind(&self.context, &self.arena, &self.top, &self.spans, &self.visibility)
    }

    pub fn module(&self) -> ModuleSource<'_> {
        ModuleSource {
            name: self.name,
            context: &self.context,
            arena: &self.arena,
            top: &self.top,
            spans: &self.spans,
            visibility: &self.visibility,
            method_count: 0,
        }
    }
}

pub fn project(modules: Vec<ModuleSource<'_>>) -> ProjectSource<'_> {
    ProjectSource {
        facts: ProjectFacts {
            name: b"Project1".to_vec(),
            lcid: 0x409,
            second_lcid: 0x409,
            ..Default::default()
        },
        code_page: encoding_rs::WINDOWS_1252,
        code_page_id: 1252,
        header: [0; PROJECT_HEADER_LEN],
        modules,
        references: Vec::new(),
    }
}

/// The least a program step adds: a section where the program starts.
pub fn start(object: &mut ObjectBuilder, _root: SectionId) -> Result<(), ObjectError> {
    let section = object.add_section(SectionFlags(0x31));
    object.set_data(section, &[0xC3, 0, 0, 0])?;
    object.set_entry(Anchor { section, offset: 0 });
    Ok(())
}

pub fn compile(project: ProjectSource<'_>) -> Result<Vec<u8>, CompileError> {
    compile_project(project, start, b"a.obj", 0x1234_5678)
}

fn word(bytes: &[u8], at: usize) -> u32 {
    u32::from_le_bytes(bytes[at..at + 4].try_into().unwrap())
}

fn short(bytes: &[u8], at: usize) -> u16 {
    u16::from_le_bytes(bytes[at..at + 2].try_into().unwrap())
}

pub struct Section {
    pub name: String,
    pub data: Vec<u8>,
    /// Size from the header; differs from the data's length for uninitialised storage.
    pub size: u32,
    /// (offset, target, type). A target is a symbol's name, or `section+offset` for an unnamed
    /// place; the bytes under the relocation hold what is added to it.
    pub relocations: Vec<(u32, String, u16)>,
}

pub struct Object {
    pub sections: Vec<Section>,
    /// (name, section, value) of the symbols that are not section symbols or unnamed places.
    pub symbols: Vec<(String, String, u32)>,
}

pub fn read(object: &[u8]) -> Object {
    let count = usize::from(short(object, 2));
    let table = word(object, 8) as usize;
    let symbols = word(object, 12) as usize;
    let strings = table + 18 * symbols;
    let header = |index: usize| &object[20 + 40 * index..60 + 40 * index];
    let section_name = |number: u16| match number {
        0 => "undefined".to_owned(),
        0xFFFF => "absolute".to_owned(),
        n => text(&header(usize::from(n) - 1)[..8]),
    };
    let mut targets = vec![String::new(); symbols];
    let mut listed = Vec::new();
    let mut index = 0;
    while index < symbols {
        let record = &object[table + 18 * index..table + 18 * index + 18];
        let name = if word(record, 0) == 0 {
            text(&object[strings + word(record, 4) as usize..])
        } else {
            text(&record[..8])
        };
        let (value, section, class, aux) =
            (word(record, 8), short(record, 12), record[16], record[17]);
        if class == 3 && name.starts_with("$V") {
            targets[index] = format!("{}+{value:#x}", section_name(section));
        } else {
            targets[index] = name.clone();
            if aux == 0 && name != "@comp.id" {
                listed.push((name, section_name(section), value));
            }
        }
        index += 1 + usize::from(aux);
    }
    let sections = (0..count)
        .map(|i| {
            let h = header(i);
            let (size, data, relocations, count) =
                (word(h, 16), word(h, 20) as usize, word(h, 24) as usize, short(h, 32));
            Section {
                name: text(&h[..8]),
                data: if data == 0 {
                    Vec::new()
                } else {
                    object[data..data + size as usize].to_vec()
                },
                size,
                relocations: (0..usize::from(count))
                    .map(|r| {
                        let at = relocations + 10 * r;
                        let target = targets[word(object, at + 4) as usize].clone();
                        (word(object, at), target, short(object, at + 8))
                    })
                    .collect(),
            }
        })
        .collect();
    Object { sections, symbols: listed }
}

fn text(bytes: &[u8]) -> String {
    let end = bytes.iter().position(|&b| b == 0).unwrap_or(bytes.len());
    String::from_utf8_lossy(&bytes[..end]).into_owned()
}

impl Object {
    pub fn section(&self, name: &str) -> &Section {
        self.sections.iter().find(|s| s.name == name).expect("section")
    }

    pub fn dump(&self) {
        for section in &self.sections {
            println!("== {} size {}", section.name, section.size);
            for (i, row) in section.data.chunks(16).enumerate() {
                let row: Vec<String> = row.iter().map(|b| format!("{b:02x}")).collect();
                println!("{:04x}: {}", 16 * i, row.join(" "));
            }
            for (at, to, kind) in &section.relocations {
                println!("  reloc {at:#x} -> {to} ({kind})");
            }
        }
        for symbol in &self.symbols {
            println!("symbol {symbol:?}");
        }
    }
}

/// The bytes written in hexadecimal, with `|` and line breaks ignored.
pub fn hex(text: &str) -> Vec<u8> {
    text.split_whitespace()
        .filter(|part| *part != "|")
        .map(|part| u8::from_str_radix(part, 16).unwrap())
        .collect()
}

/// Lays `parts` out at their offsets; the parts must follow one another without gaps.
pub fn joined(parts: &[(usize, Vec<u8>)]) -> Vec<u8> {
    let mut all = Vec::new();
    for (at, part) in parts {
        assert_eq!(all.len(), *at, "part at {at:#x}");
        all.extend_from_slice(part);
    }
    all
}

/// The relocations of a section in offset order.
pub fn relocations(section: &Section) -> Vec<(u32, &str)> {
    let mut all: Vec<(u32, &str)> = section
        .relocations
        .iter()
        .map(|(at, target, kind)| {
            assert_eq!(*kind, 6, "an absolute address");
            (*at, target.as_str())
        })
        .collect();
    all.sort_unstable();
    all
}
