//! What is returned with each procedure's code for its descriptor.

use vb6_codegen::{
    TemporaryKind, TemporaryList, 
    lower_module, FrameInfo, FrameVariable, LineLabel, LowerErrorKind, ModuleCode, ProcedureFrame,
};
use vb6_sema::frontend::ast::ExprArena;
use vb6_sema::frontend::parser::Parser;
use vb6_sema::frontend::scanner::ScannerContext;
use vb6_sema::sema::{bind_with_classes, VbaType};

struct Lowered {
    ctx: ScannerContext,
    result: Result<ModuleCode, LowerErrorKind>,
}

impl Lowered {
    fn name(&mut self, name: &str) -> u32 {
        self.ctx.intern_ident(name).expect("name") as u32
    }

    fn module(&self) -> &ModuleCode {
        self.result.as_ref().expect("lowers")
    }
}

fn lower(source: &str) -> Lowered {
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
    Lowered { ctx, result: result.map_err(|error| error.kind) }
}

fn bytes(text: &str) -> Vec<u8> {
    text.split_whitespace().map(|b| u8::from_str_radix(b, 16).unwrap()).collect()
}

fn plain(local_idx: usize, sym_id: u32, offset: i16, vba_type: VbaType) -> FrameVariable {
    FrameVariable {
        local_idx,
        sym_id,
        offset,
        vba_type,
        fixed_string_len: None,
        array_dims: None,
        is_new: false,
    }
}

fn list(kind: TemporaryKind, held: bool, offsets: &[i16]) -> TemporaryList {
    TemporaryList { kind, held, offsets: offsets.to_vec() }
}

fn empty_frame() -> FrameInfo {
    FrameInfo {
        result: None,
        parameters_end: 0x0C,
        frame_low: -0x84,
        locals: Vec::new(),
        temporaries: Vec::new(),
        line_labels: Vec::new(),
        wide_operands: Vec::new(),
    }
}

#[test]
fn procedure_without_parameters_or_locals() {
    let lowered = lower("Sub S()\nEnd Sub\n");
    assert_eq!(lowered.module().frames, [ProcedureFrame::Laid(empty_frame())]);
    assert_eq!(lowered.module().procs[0].code, bytes("14"));
}

#[test]
fn parameters_end_counts_addresses_and_values() {
    // Addresses take 4 bytes whatever they point at; values at least 4.
    let lowered = lower(
        "Sub S(d As Double, v As Variant, ByVal i As Integer, ByVal e As Double, ByVal w As Variant)\nEnd Sub\n",
    );
    let expected = FrameInfo { parameters_end: 12 + 4 + 4 + 4 + 8 + 16, ..empty_frame() };
    assert_eq!(lowered.module().frames, [ProcedureFrame::Laid(expected)]);
}

#[test]
fn locals_are_listed_in_declaration_order_without_static_and_const_ones() {
    let mut lowered = lower(
        "Sub S()\nDim i As Integer\nConst c = 1\nStatic s As Long\nDim t As String\n\
         Dim f As String * 3\nDim a(5) As Long\nDim d() As Double\nEnd Sub\n",
    );
    let names: Vec<u32> = ["i", "t", "f", "a", "d"].map(|n| lowered.name(n)).to_vec();
    let locals = vec![
        plain(0, names[0], -134, VbaType::Integer),
        plain(3, names[1], -140, VbaType::String),
        FrameVariable {
            fixed_string_len: Some(3),
            ..plain(4, names[2], -146, VbaType::String)
        },
        FrameVariable {
            array_dims: Some(1),
            ..plain(5, names[3], -172, VbaType::Array(Box::new(VbaType::Long)))
        },
        plain(6, names[4], -180, VbaType::Array(Box::new(VbaType::Double))),
    ];
    let expected = FrameInfo { frame_low: -180, locals, ..empty_frame() };
    assert_eq!(lowered.module().frames, [ProcedureFrame::Laid(expected)]);
}

#[test]
fn numeric_labels_are_held_last_mentioned_first() {
    let lowered = lower("Sub S()\nGoTo 30\n20:\n30:\nGoTo 20\nEnd Sub\n");
    assert_eq!(
        lowered.module().procs[0].code,
        bytes("00 02 00 05 1e 07 00 00 05 1e 07 00 00 00 14")
    );
    let expected = FrameInfo {
        line_labels: vec![
            LineLabel { line: 20, code_offset: 7 },
            LineLabel { line: 30, code_offset: 7 },
        ],
        ..empty_frame()
    };
    assert_eq!(lowered.module().frames, [ProcedureFrame::Laid(expected)]);
}

#[test]
fn line_number_beyond_16_bits_is_refused() {
    let lowered = lower("Sub S()\n70000:\nEnd Sub\n");
    assert_eq!(lowered.result, Err(LowerErrorKind::LineNumberOutOfRange));
}

/// `x = x + x + ...` with `terms` operands, after a numeric label, then `x = 1`.
fn long_statement(terms: usize) -> Lowered {
    let sum = vec!["x"; terms].join(" + ");
    lower(&format!("Sub S()\nDim x As Long\n10:\nx = {sum}\nx = 1\nEnd Sub\n"))
}

/// The code of `long_statement` with the given first statement marker.
fn long_statement_code(terms: usize, marker: [u8; 2]) -> Vec<u8> {
    let mut code = vec![0x00, 0x02, marker[0], marker[1], 0x6c, 0x78, 0xff];
    for _ in 1..terms {
        code.extend_from_slice(&[0x6c, 0x78, 0xff, 0xaa]);
    }
    code.extend_from_slice(&bytes("71 78 ff 00 0a f5 01 00 00 00 71 78 ff 00 00 14"));
    code
}

#[test]
fn marker_distance_in_a_byte_stays_in_the_marker() {
    let mut lowered = long_statement(62);
    let x = lowered.name("x");
    assert_eq!(lowered.module().procs[0].code, long_statement_code(62, [0x00, 0xfc]));
    let expected = FrameInfo {
        frame_low: -136,
        locals: vec![plain(0, x, -136, VbaType::Long)],
        line_labels: vec![LineLabel { line: 10, code_offset: 2 }],
        ..empty_frame()
    };
    assert_eq!(lowered.module().frames, [ProcedureFrame::Laid(expected)]);
}

#[test]
fn marker_distance_beyond_a_byte_becomes_a_wide_value() {
    let mut lowered = long_statement(63);
    let x = lowered.name("x");
    assert_eq!(lowered.module().procs[0].code, long_statement_code(63, [0x02, 0x00]));
    let expected = FrameInfo {
        frame_low: -136,
        locals: vec![plain(0, x, -136, VbaType::Long)],
        line_labels: vec![LineLabel { line: 10, code_offset: 2 }],
        wide_operands: vec![256],
        ..empty_frame()
    };
    assert_eq!(lowered.module().frames, [ProcedureFrame::Laid(expected)]);
}

#[test]
fn a_temporary_is_listed_by_what_it_holds() {
    let mut lowered = lower("Sub S()\nDim v As Variant\nv = 1\nEnd Sub\n");
    let v = lowered.name("v");
    let expected = FrameInfo {
        frame_low: -164,
        locals: vec![plain(0, v, -148, VbaType::Variant)],
        temporaries: vec![list(TemporaryKind::PlainVariant, false, &[-164])],
        ..empty_frame()
    };
    assert_eq!(lowered.module().frames, [ProcedureFrame::Laid(expected)]);
}

#[test]
fn functions_and_declares() {
    let mut lowered = lower(
        "Declare Sub Beep Lib \"kernel32\" ()\nFunction F() As Long\nEnd Function\n\
         Property Get P() As Integer\nDim n As Long\nEnd Property\n",
    );
    let [f, p, n] = ["F", "P", "n"].map(|name| lowered.name(name));
    let first = FrameInfo {
        result: Some(plain(0, f, -136, VbaType::Long)),
        frame_low: -136,
        ..empty_frame()
    };
    let second = FrameInfo {
        result: Some(plain(0, p, -134, VbaType::Integer)),
        frame_low: -140,
        locals: vec![plain(1, n, -140, VbaType::Long)],
        ..empty_frame()
    };
    assert_eq!(
        lowered.module().frames,
        [ProcedureFrame::External, ProcedureFrame::Laid(first), ProcedureFrame::Laid(second)]
    );
}
