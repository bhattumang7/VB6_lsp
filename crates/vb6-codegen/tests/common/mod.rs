//! Parsing, binding and lowering a single standard module.

#![allow(dead_code)]

use vb6_codegen::{lower_module, LowerErrorKind, ModuleCode};
use vb6_sema::frontend::ast::{ExprArena, Span};
use vb6_sema::frontend::parser::Parser;
use vb6_sema::frontend::scanner::ScannerContext;
use vb6_sema::sema::bind_with_classes;

pub struct Lowered {
    pub ctx: ScannerContext,
    pub result: Result<ModuleCode, LowerErrorKind>,
    /// Where the error is, when lowering refused.
    pub error_span: Option<Span>,
}

impl Lowered {
    pub fn name(&mut self, name: &str) -> u32 {
        self.ctx.intern_ident(name).expect("name") as u32
    }

    pub fn module(&self) -> &ModuleCode {
        self.result.as_ref().expect("lowers")
    }
}

pub fn lower(source: &str) -> Lowered {
    let mut ctx = ScannerContext::new(1, 1, 0x0409);
    ctx.intern_keywords();
    let mut arena = ExprArena::new();
    let mut parser = Parser::new(&mut ctx, source.as_bytes());
    let top = parser.parse_module(&mut arena);
    assert!(parser.diagnostics.is_empty(), "source has diagnostics: {source}");
    let spans = std::mem::take(&mut parser.node_spans);
    let visibility = std::mem::take(&mut parser.decl_public);
    drop(parser);
    let module = bind_with_classes(&ctx, &arena, &top, &spans, &visibility, &Default::default());
    let result = lower_module(&module, &arena, 0x0008);
    let error_span = result.as_ref().err().and_then(|error| error.span);
    Lowered { ctx, result: result.map_err(|error| error.kind), error_span }
}

pub fn bytes(text: &str) -> Vec<u8> {
    text.split_whitespace().map(|b| u8::from_str_radix(b, 16).unwrap()).collect()
}
